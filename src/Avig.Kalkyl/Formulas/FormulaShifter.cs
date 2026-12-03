using System.Text;

namespace Avig.Kalkyl.Formulas;

/// <summary>
/// Moves the relative references in a formula, as Excel does when a formula is copied to
/// another cell. Used for shared formulas: Excel stores the formula once, in the first cell,
/// and the other cells only refer to it.
/// </summary>
internal static class FormulaShifter
{
    /// <summary>
    /// The formula as it becomes when moved <paramref name="rows"/> rows and
    /// <paramref name="columns"/> columns. A reference that ends up outside the sheet becomes #REF!.
    /// </summary>
    public static Result<string> Shift(string formula, int rows, int columns)
    {
        Result<List<Token>> tokenized = FormulaLexer.Tokenize(formula);

        if (tokenized.IsSuccess(out List<Token>? tokens) == false)
        {
            return Result<string>.Invalid(tokenized.Error!);
        }

        return Shift(formula, tokens, rows, columns);
    }

    /// <summary>
    /// As <see cref="Shift(string, int, int)"/>, with the formula already tokenized: a shared
    /// formula is moved to every cell that shares it, and tokenizing it again for each cell was
    /// most of the time it took to open a sheet of them.
    /// </summary>
    public static string Shift(string formula, IReadOnlyList<Token> tokens, int rows, int columns)
    {
        string source = formula;
        int offset = 0;

        if (source.StartsWith('=') == true)
        {
            offset = 1;
        }

        StringBuilder builder = new();
        int copied = offset;

        for (int index = 0; index < tokens.Count; index++)
        {
            Token token = tokens[index];

            if (token.Kind != TokenKind.Reference || token.Reference is null)
            {
                continue;
            }

            builder.Append(source, copied, token.Start - copied);
            // A sheet name straight after a colon is quoted: A1:Data!B2 would read as the 3D
            // reference 'A1:Data'!B2 the next time, where A1:'Data'!B2 is the area from A1 to Data!B2.
            bool afterColon = token.Start > offset && source[token.Start - 1] == ':';
            string shifted = ShiftReference(token.Reference, rows, columns, afterColon);
            builder.Append(shifted);
            copied = token.Start + token.Text.Length;

            // A1# moved off the sheet is #REF!, as Excel writes a spill reference whose anchor is
            // gone; #REF!# would not parse.
            bool spill = index + 1 < tokens.Count && tokens[index + 1].Kind == TokenKind.Operator && tokens[index + 1].Text == "#";

            if (spill == true && shifted.EndsWith("#REF!", StringComparison.Ordinal) == true)
            {
                copied = tokens[index + 1].Start + 1;
            }
        }

        builder.Append(source, copied, source.Length - copied);

        return builder.ToString();
    }

    private static string ShiftReference(ReferenceToken reference, int rows, int columns, bool quoteSheet)
    {
        int firstRow = Move(reference.FirstRow, reference.FirstRowAbsolute, rows);
        int lastRow = Move(reference.LastRow, reference.LastRowAbsolute, rows);
        int firstColumn = Move(reference.FirstColumn, reference.FirstColumnAbsolute, columns);
        int lastColumn = Move(reference.LastColumn, reference.LastColumnAbsolute, columns);
        bool rowsOutside = reference.Kind != ReferenceKind.Columns && (Outside(firstRow, CellAddress.MaxRows) || Outside(lastRow, CellAddress.MaxRows));
        bool columnsOutside = reference.Kind != ReferenceKind.Rows && (Outside(firstColumn, CellAddress.MaxColumns) || Outside(lastColumn, CellAddress.MaxColumns));

        if (rowsOutside == true || columnsOutside == true)
        {
            if (reference.Sheet is not null)
            {
                return FormulaLexer.QuoteSheet(reference.Sheet, quoteSheet) + "!#REF!";
            }

            return "#REF!";
        }

        ReferenceToken moved = reference with
        {
            FirstRow = firstRow,
            LastRow = lastRow,
            FirstColumn = firstColumn,
            LastColumn = lastColumn,
        };

        return moved.Format(quoteSheet);
    }

    private static int Move(int value, bool absolute, int delta)
    {
        if (absolute == true || value < 0)
        {
            return value;
        }

        return value + delta;
    }

    private static bool Outside(int value, int count)
    {
        return value < 0 || value >= count;
    }
}
