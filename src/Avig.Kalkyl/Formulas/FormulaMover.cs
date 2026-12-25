using System.Text;

namespace Avig.Kalkyl.Formulas;

/// <summary>
/// How references change when rows or columns are inserted or deleted on a sheet, as Excel
/// changes them: a reference after the insertion moves along, absolute or not; an area that the
/// insertion falls inside grows; a cell that is deleted becomes #REF!, and an area loses the rows
/// or columns that are deleted, becoming #REF! when none are left.
/// </summary>
internal static class FormulaMover
{
    /// <summary>What a <see cref="Change.Cleared"/> takes away from the file's sheet part.</summary>
    internal enum ClearKind
    {
        None,
        ConditionalFormats,
        DataValidation,
        Notes,
        Hyperlinks,
    }

    /// <summary>The ranges left of <paramref name="range"/> after <paramref name="removed"/> is taken out: none, itself, or up to four pieces around the hole.</summary>
    public static List<CellRange> Subtract(CellRange range, CellRange removed)
    {
        if (removed.First.Row > range.Last.Row || removed.Last.Row < range.First.Row || removed.First.Column > range.Last.Column || removed.Last.Column < range.First.Column)
        {
            return [range];
        }

        List<CellRange> pieces = [];
        int top = Math.Max(range.First.Row, removed.First.Row);
        int bottom = Math.Min(range.Last.Row, removed.Last.Row);

        if (range.First.Row < removed.First.Row)
        {
            pieces.Add(new CellRange(range.First, new CellAddress(removed.First.Row - 1, range.Last.Column)));
        }

        if (range.First.Column < removed.First.Column)
        {
            pieces.Add(new CellRange(new CellAddress(top, range.First.Column), new CellAddress(bottom, removed.First.Column - 1)));
        }

        if (range.Last.Column > removed.Last.Column)
        {
            pieces.Add(new CellRange(new CellAddress(top, removed.Last.Column + 1), new CellAddress(bottom, range.Last.Column)));
        }

        if (range.Last.Row > removed.Last.Row)
        {
            pieces.Add(new CellRange(new CellAddress(removed.Last.Row + 1, range.First.Column), range.Last));
        }

        return pieces;
    }

    /// <summary>A change of the rows (or columns) of a sheet: <paramref name="Count"/> inserted at <paramref name="At"/>, or deleted from it when negative.</summary>
    internal readonly record struct Change(string Sheet, bool Rows, int At, int Count)
    {
        /// <summary>
        /// For a sort (Count 0, which moves no reference): where each row of <see cref="Within"/>
        /// went. Only what sits on a cell (notes, comments, links) follows; formulas, ranges,
        /// validation and conditional formats stay, as in Excel.
        /// </summary>
        public IReadOnlyDictionary<int, int>? Sorted { get; init; }

        /// <summary>The sorted range of a sort.</summary>
        public CellRange Within { get; init; }

        /// <summary>
        /// For something taken away (Count 0, which moves no reference): the range, and what of the
        /// file's goes there (conditional formats, data validation, notes and threads, links).
        /// </summary>
        public (CellRange Range, ClearKind Kind)? Cleared { get; init; }

        /// <summary>
        /// For a picture, chart or shape of the file moved or taken away (Count 0): its name, and the
        /// cells it now covers, or null when it goes.
        /// </summary>
        public (string Name, CellRange? Area)? DrawingEdit { get; init; }

        /// <summary>For a chart of the file changed (Count 0): the change, made to its part in turn with the others.</summary>
        public Internal.ChartEdit? ChartEdit { get; init; }

        /// <summary>For a conditional format or data validation of the file changed or taken away (Count 0): the change, made in turn with the others.</summary>
        public Internal.RuleEdit? RuleEdit { get; init; }

        /// <summary>For a sparkline group of the file changed or taken away (Count 0): the change, made in turn with the others.</summary>
        public Internal.SparklineEdit? SparklineEdit { get; init; }

        public int Limit
        {
            get
            {
                if (Rows == true)
                {
                    return CellAddress.MaxRows;
                }

                return CellAddress.MaxColumns;
            }
        }
    }

    /// <summary>
    /// The formula after the change; the same string when no reference in it changes.
    /// <paramref name="formulaSheet"/> is the sheet the formula is on, which references without a
    /// sheet name point to; null for a defined name that belongs to no sheet.
    /// </summary>
    public static string Move(string formula, string? formulaSheet, Change change)
    {
        Result<List<Token>> tokenized = FormulaLexer.Tokenize(formula);

        if (tokenized.IsSuccess(out List<Token>? tokens) == false)
        {
            return formula;
        }

        int offset = 0;

        if (formula.StartsWith('=') == true)
        {
            offset = 1;
        }

        StringBuilder builder = new();
        int copied = offset;
        bool changed = false;

        for (int index = 0; index < tokens.Count; index++)
        {
            Token token = tokens[index];

            if (token.Kind != TokenKind.Reference || token.Reference is not ReferenceToken reference)
            {
                continue;
            }

            string? sheet = reference.Sheet ?? formulaSheet;

            if (sheet is null || string.Equals(sheet, change.Sheet, StringComparison.OrdinalIgnoreCase) == false)
            {
                continue;
            }

            if (TryMove(reference, change, out ReferenceToken moved) == true && moved == reference)
            {
                continue;
            }

            bool afterColon = token.Start > offset && formula[token.Start - 1] == ':';
            builder.Append(formula, copied, token.Start - copied);
            copied = token.Start + token.Text.Length;
            changed = true;

            if (TryMove(reference, change, out moved) == true)
            {
                builder.Append(moved.Format(afterColon));

                continue;
            }

            if (reference.Sheet is not null)
            {
                builder.Append(FormulaLexer.QuoteSheet(reference.Sheet, afterColon)).Append('!');
            }

            builder.Append("#REF!");

            // A1# whose anchor is deleted is #REF!; #REF!# would not parse.
            if (index + 1 < tokens.Count && tokens[index + 1].Kind == TokenKind.Operator && tokens[index + 1].Text == "#")
            {
                copied = tokens[index + 1].Start + 1;
            }
        }

        if (changed == false)
        {
            return formula;
        }

        builder.Append(formula, copied, formula.Length - copied);

        return builder.ToString();
    }

    /// <summary>A reference after the change, or false when it is deleted.</summary>
    public static bool TryMove(ReferenceToken reference, Change change, out ReferenceToken moved)
    {
        moved = reference;

        // Whole columns do not move with rows, nor whole rows with columns.
        if ((change.Rows == true && reference.Kind == ReferenceKind.Columns) || (change.Rows == false && reference.Kind == ReferenceKind.Rows))
        {
            return true;
        }

        int first = reference.FirstColumn;
        int last = reference.LastColumn;

        if (change.Rows == true)
        {
            first = reference.FirstRow;
            last = reference.LastRow;
        }

        if (TryMoveSpan(first, last, change, out int newFirst, out int newLast) == false)
        {
            return false;
        }

        if (change.Rows == true)
        {
            moved = reference with { FirstRow = newFirst, LastRow = newLast };
        }
        else
        {
            moved = reference with { FirstColumn = newFirst, LastColumn = newLast };
        }

        return true;
    }

    /// <summary>A span of rows (or columns) after the change, or false when every one of them is deleted or pushed off the sheet.</summary>
    public static bool TryMoveSpan(int first, int last, Change change, out int newFirst, out int newLast)
    {
        newFirst = first;
        newLast = last;

        if (change.Count > 0)
        {
            if (first >= change.At)
            {
                newFirst = first + change.Count;
            }

            if (last >= change.At)
            {
                newLast = last + change.Count;
            }

            // An area that reaches the last row keeps reaching it; a cell pushed off the sheet is gone.
            if (newFirst >= change.Limit)
            {
                return false;
            }

            newLast = Math.Min(newLast, change.Limit - 1);

            return true;
        }

        int count = -change.Count;
        int end = change.At + count - 1;

        if (first >= change.At && last <= end)
        {
            return false;
        }

        if (first > end)
        {
            newFirst = first - count;
        }
        else if (first >= change.At)
        {
            newFirst = change.At;
        }

        if (last > end)
        {
            newLast = last - count;
        }
        else if (last >= change.At)
        {
            newLast = change.At - 1;
        }

        return true;
    }

    /// <summary>The first cell of a range that a deletion leaves, where it is before the deletion.</summary>
    public static CellAddress FirstLeft(CellRange range, Change change)
    {
        int row = range.First.Row;
        int column = range.First.Column;

        if (change.Count < 0 && change.Rows == true && row >= change.At && row < change.At - change.Count)
        {
            row = Math.Min(change.At - change.Count, range.Last.Row);
        }
        else if (change.Count < 0 && change.Rows == false && column >= change.At && column < change.At - change.Count)
        {
            column = Math.Min(change.At - change.Count, range.Last.Column);
        }

        return new CellAddress(row, column);
    }

    /// <summary>A formula written for one cell, written for another: its relative references are as far from it.</summary>
    public static string Rewritten(string formula, CellAddress from, CellAddress to)
    {
        if (from == to || FormulaShifter.Shift(formula, to.Row - from.Row, to.Column - from.Column).IsSuccess(out string? shifted) == false)
        {
            return formula;
        }

        return shifted;
    }

    /// <summary>A single row (or column) index after the change, or false when it is deleted or pushed off the sheet.</summary>
    public static bool TryMoveIndex(int index, Change change, out int moved)
    {
        bool kept = TryMoveSpan(index, index, change, out moved, out int last);

        return kept == true && moved == last;
    }

    /// <summary>A range after the change, or false when it is deleted.</summary>
    public static bool TryMoveRange(CellRange range, Change change, out CellRange moved)
    {
        moved = range;
        int first = range.First.Column;
        int last = range.Last.Column;

        if (change.Rows == true)
        {
            first = range.First.Row;
            last = range.Last.Row;
        }

        if (TryMoveSpan(first, last, change, out int newFirst, out int newLast) == false)
        {
            return false;
        }

        if (change.Rows == true)
        {
            moved = new CellRange(new CellAddress(newFirst, range.First.Column), new CellAddress(newLast, range.Last.Column));
        }
        else
        {
            moved = new CellRange(new CellAddress(range.First.Row, newFirst), new CellAddress(range.Last.Row, newLast));
        }

        return true;
    }

    /// <summary>Where a cell went in a sort; the same cell when the change is not one or the cell is outside the sorted range.</summary>
    public static CellAddress SortCell(CellAddress cell, Change change)
    {
        if (change.Sorted is not null && change.Within.Contains(cell) == true && change.Sorted.TryGetValue(cell.Row, out int row) == true)
        {
            return new CellAddress(row, cell.Column);
        }

        return cell;
    }

    /// <summary>A cell after the change, or false when it is deleted.</summary>
    public static bool TryMoveCell(CellAddress cell, Change change, out CellAddress moved)
    {
        moved = cell;
        int index = cell.Column;

        if (change.Rows == true)
        {
            index = cell.Row;
        }

        if (TryMoveIndex(index, change, out int newIndex) == false)
        {
            return false;
        }

        if (change.Rows == true)
        {
            moved = new CellAddress(newIndex, cell.Column);
        }
        else
        {
            moved = new CellAddress(cell.Row, newIndex);
        }

        return true;
    }
}
