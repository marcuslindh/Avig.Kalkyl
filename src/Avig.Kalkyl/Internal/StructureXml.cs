using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// Moves what an opened file keeps outside the model when rows or columns were inserted or deleted
/// (<see cref="Worksheet.InsertRows"/> and the rest), as Excel moves it: merged cells, conditional
/// formats, data validations and links in the sheet part (their ref and sqref, and the formulas of
/// the rules), the x14 rules and sparklines in its extension list, the notes (comments part and the
/// anchors in the VML drawing), the anchors of pictures, charts and shapes in its drawing, its tables,
/// and the series formulas of every chart. A range that loses all its cells goes, as in Excel.
/// </summary>
internal static partial class StructureXml
{
    /// <summary>Lists that go when they are left empty, with the element they list.</summary>
    private static readonly Dictionary<string, string> Lists = new(StringComparer.Ordinal)
    {
        ["mergeCells"] = "mergeCell",
        ["hyperlinks"] = "hyperlink",
        ["dataValidations"] = "dataValidation",
        ["conditionalFormattings"] = "conditionalFormatting",
        ["sparklines"] = "sparkline",
        ["sparklineGroups"] = "sparklineGroup",
        ["protectedRanges"] = "protectedRange",
        ["ignoredErrors"] = "ignoredError",
    };

    /// <summary>
    /// Moves an element of a sheet part (mergeCells, conditionalFormatting, dataValidations,
    /// hyperlinks, extLst …) through the changes. False when nothing of it is left.
    /// </summary>
    public static bool MoveSheetElement(XElement element, string sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        if (changes.Count == 0)
        {
            return true;
        }

        // A change to one of the file's rules is made between the moves before and after it.
        if (changes.Any(change => IsEditFor(change, sheet)) == true)
        {
            List<FormulaMover.Change> run = [];

            foreach (FormulaMover.Change change in changes)
            {
                if (IsEditFor(change, sheet) == false)
                {
                    run.Add(change);

                    continue;
                }

                if ((run.Count > 0 && MoveSheetElement(element, sheet, run) == false) || ApplyEdit(change, element) == false || RemoveEmptyLists(element) == false)
                {
                    return false;
                }

                run.Clear();
            }

            return run.Count == 0 || MoveSheetElement(element, sheet, run);
        }

        List<XElement> gone = [];
        AlignReplies(element);

        if (element.Name.LocalName == "autoFilter")
        {
            MoveFilterColumns(element, sheet, changes);
        }

        HashSet<XElement> ruleFormulas = [];

        foreach (XElement rule in element.DescendantsAndSelf().Where(item => item.Name.LocalName is "conditionalFormatting" or "dataValidation"))
        {
            MoveRuleFormulas(rule, sheet, changes, ruleFormulas);
        }

        foreach (XElement item in element.DescendantsAndSelf().ToList())
        {
            string local = item.Name.LocalName;

            // A link and a comment thread sit on their cell, and a sort takes them along; the other ranges stay.
            bool onCell = local is "hyperlink" or "threadedComment";
            FormulaMover.ClearKind kind = KindOf(local);

            foreach (XAttribute attribute in item.Attributes().Where(attribute => attribute.Name.LocalName is "ref" or "sqref" && attribute.Name.NamespaceName.Length == 0).ToList())
            {
                string moved = MoveRanges(attribute.Value, sheet, changes, onCell, kind);

                // A merge of one cell is no merge.
                if (moved.Length == 0 || (local == "mergeCell" && moved.Contains(':', StringComparison.Ordinal) == false))
                {
                    gone.Add(item);
                }
                else
                {
                    attribute.Value = moved;
                }
            }

            if (local == "sqref" && item.HasElements == false)
            {
                string moved = MoveRanges(item.Value, sheet, changes, false, KindOf(item.Parent?.Name.LocalName ?? string.Empty));

                if (moved.Length == 0 && item.Parent is XElement owner)
                {
                    gone.Add(owner);
                }
                else
                {
                    item.Value = moved;
                }
            }
            else if (local is "formula" or "formula1" or "formula2" or "f" && item.HasElements == false && ruleFormulas.Contains(item) == false)
            {
                item.Value = MoveFormula(item.Value, sheet, changes);
            }
        }

        foreach (XElement item in gone)
        {
            if (ReferenceEquals(item, element) == true)
            {
                return false;
            }

            item.Remove();
        }

        return RemoveEmptyLists(element);
    }

    /// <summary>
    /// Moves the formulas of a rule, which are written for the first of its cells. When that one is deleted or cleared
    /// the formulas are first written for the one that is then the first, as Excel does: otherwise what they say about
    /// the rule's own cell would be a reference to a deleted one.
    /// </summary>
    private static void MoveRuleFormulas(XElement rule, string sheet, IReadOnlyList<FormulaMover.Change> changes, HashSet<XElement> done)
    {
        List<XElement> formulas = [.. rule.Descendants().Where(item => item.Name.LocalName is "formula" or "formula1" or "formula2" or "f" && item.HasElements == false)];
        List<CellRange> pieces = [];

        foreach (string part in (RuleEdit.RangesOf(rule) ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (CellRange.TryParse(part.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange range) == true)
            {
                pieces.Add(range);
            }
        }

        if (formulas.Count == 0 || pieces.Count == 0)
        {
            return;
        }

        FormulaMover.ClearKind kind = KindOf(rule.Name.LocalName);

        foreach (FormulaMover.Change change in changes)
        {
            CellAddress first = pieces[0].First;
            CellAddress origin = first;

            if (string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true)
            {
                List<CellRange> next = [];

                foreach (CellRange piece in pieces)
                {
                    int before = next.Count;
                    CellAddress left = FormulaMover.FirstLeft(piece, change);

                    if (change.Cleared is (CellRange cleared, FormulaMover.ClearKind clearedKind) && clearedKind == kind && kind != FormulaMover.ClearKind.None)
                    {
                        next.AddRange(FormulaMover.Subtract(piece, cleared));
                        left = next.Skip(before).Select(range => range.First).FirstOrDefault();
                    }
                    else if (FormulaMover.TryMoveRange(piece, change, out CellRange moved) == true)
                    {
                        next.Add(moved);
                    }

                    if (before == 0 && next.Count > 0)
                    {
                        origin = left;
                    }
                }

                // Nothing is left of the rule: it goes, and its formulas with it.
                if (next.Count == 0)
                {
                    return;
                }

                pieces = next;
            }

            foreach (XElement formula in formulas)
            {
                formula.Value = FormulaMover.Move(FormulaMover.Rewritten(formula.Value, first, origin), sheet, change);
            }
        }

        done.UnionWith(formulas);
    }

    /// <summary>The columns of a filter are numbered from its first one: one put in before them gives them another number, and one taken away has no criteria.</summary>
    private static void MoveFilterColumns(XElement filter, string sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        if (CellRange.TryParse((string?)filter.Attribute("ref"), out CellRange range) == false)
        {
            return;
        }

        foreach (XElement column in filter.Elements().Where(child => child.Name.LocalName == "filterColumn").ToList())
        {
            int first = range.First.Column;
            int last = range.Last.Column;
            int index = first + Reading.XmlParts.Number(column.Attribute("colId"), 0);
            bool kept = true;

            foreach (FormulaMover.Change change in changes.Where(change => change.Rows == false && change.Count != 0 && string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true))
            {
                CellRange columns = new(new CellAddress(0, first), new CellAddress(0, last));

                if (FormulaMover.TryMoveIndex(index, change, out int moved) == false || FormulaMover.TryMoveRange(columns, change, out CellRange now) == false)
                {
                    kept = false;

                    break;
                }

                index = moved;
                first = now.First.Column;
                last = now.Last.Column;
            }

            if (kept == true)
            {
                column.SetAttributeValue("colId", SheetXml.Text(index - first));
            }
            else
            {
                column.Remove();
            }
        }
    }

    /// <summary>
    /// Puts each reply on the cell of its comment. In a damaged file it can be on another one, and would stay as a thread of
    /// its own when the comment is deleted with its cell.
    /// </summary>
    private static void AlignReplies(XElement element)
    {
        Dictionary<string, string> cells = new(StringComparer.OrdinalIgnoreCase);

        foreach (XElement comment in element.Elements().Where(item => item.Name.LocalName == "threadedComment" && item.Attribute("ref") is not null))
        {
            if ((string?)comment.Attribute("parentId") is string parent && cells.TryGetValue(parent, out string? cell) == true)
            {
                comment.SetAttributeValue("ref", cell);
            }
            else if ((string?)comment.Attribute("id") is string id)
            {
                cells[id] = comment.Attribute("ref")!.Value;
            }
        }
    }

    /// <summary>Whether a change is an edit of one of the sheet's rules or sparkline groups, made in turn with the moves.</summary>
    private static bool IsEditFor(FormulaMover.Change change, string sheet)
    {
        return RuleEdit.IsFor(change, sheet) == true || SparklineEdit.IsFor(change, sheet) == true;
    }

    private static bool ApplyEdit(FormulaMover.Change change, XElement element)
    {
        if (change.SparklineEdit is SparklineEdit sparklines)
        {
            return sparklines.Apply(element);
        }

        return change.RuleEdit!.Apply(element);
    }

    /// <summary>What a clear of the file's sheet part takes of an element: by its local name (also the x14 ones).</summary>
    private static FormulaMover.ClearKind KindOf(string local)
    {
        return local switch
        {
            "conditionalFormatting" => FormulaMover.ClearKind.ConditionalFormats,
            "dataValidation" => FormulaMover.ClearKind.DataValidation,
            "hyperlink" => FormulaMover.ClearKind.Hyperlinks,
            "threadedComment" => FormulaMover.ClearKind.Notes,
            _ => FormulaMover.ClearKind.None,
        };
    }

    /// <summary>A formula after every change; references without a sheet point to <paramref name="sheet"/> (null in a chart, whose formulas name their sheets).</summary>
    public static string MoveFormula(string formula, string? sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        foreach (FormulaMover.Change change in changes)
        {
            formula = FormulaMover.Move(formula, sheet, change);
        }

        return formula;
    }

    /// <summary>A list of ranges (A1:B2 C3) after the changes to <paramref name="sheet"/>, without those that are deleted; empty when none is left.</summary>
    public static string MoveRanges(string ranges, string sheet, IReadOnlyList<FormulaMover.Change> changes, bool onCell = false, FormulaMover.ClearKind kind = FormulaMover.ClearKind.None)
    {
        StringBuilder moved = new();

        foreach (string part in ranges.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (CellRange.TryParse(part.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange range) == false)
            {
                Append(moved, part);

                continue;
            }

            // A clear can cut a range into pieces, so each part becomes a list.
            List<CellRange> pieces = [range];

            foreach (FormulaMover.Change change in changes.Where(change => string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true))
            {
                List<CellRange> next = [];

                foreach (CellRange piece in pieces)
                {
                    if (change.Cleared is (CellRange cleared, FormulaMover.ClearKind clearedKind) && clearedKind == kind && kind != FormulaMover.ClearKind.None)
                    {
                        next.AddRange(FormulaMover.Subtract(piece, cleared));

                        continue;
                    }

                    if (FormulaMover.TryMoveRange(piece, change, out CellRange movedPiece) == false)
                    {
                        continue;
                    }

                    if (onCell == true && movedPiece.First == movedPiece.Last)
                    {
                        CellAddress sorted = FormulaMover.SortCell(movedPiece.First, change);
                        movedPiece = new CellRange(sorted, sorted);
                    }

                    next.Add(movedPiece);
                }

                pieces = next;
            }

            foreach (CellRange piece in pieces)
            {
                string result = piece.ToString();

                if (piece.First == piece.Last && (part.Contains(':', StringComparison.Ordinal) == false || pieces.Count > 1))
                {
                    result = piece.First.ToString();
                }

                Append(moved, result);
            }
        }

        return moved.ToString();
    }

    private static void Append(StringBuilder ranges, string range)
    {
        if (ranges.Length > 0)
        {
            ranges.Append(' ');
        }

        ranges.Append(range);
    }

    /// <summary>The comments of a sheet: each comment's cell moves, and a comment on a deleted cell goes.</summary>
    public static void MoveComments(XElement comments, string sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        foreach (XElement comment in comments.Descendants().Where(element => element.Name.LocalName == "comment").ToList())
        {
            if (comment.Attribute("ref") is not XAttribute reference || CellAddress.TryParse(reference.Value, out CellAddress cell) == false)
            {
                continue;
            }

            if (TryMoveCell(cell, sheet, changes, out CellAddress moved) == false)
            {
                comment.Remove();
            }
            else
            {
                reference.Value = moved.ToString();
            }
        }
    }

    /// <summary>
    /// A sheet's VML drawing: each shape's x:Row and x:Column (the note's cell) and x:Anchor (where
    /// the box is drawn) move; a note whose cell is deleted goes. VML is not always well-formed XML,
    /// so it is changed as text.
    /// </summary>
    public static string MoveVml(string vml, string sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        return ShapePattern().Replace(vml, match =>
        {
            string shape = match.Value;
            Match row = RowPattern().Match(shape);
            Match column = ColumnPattern().Match(shape);
            (int Rows, int Columns)? shift = null;

            if (int.TryParse(row.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int rowIndex) == true && rowIndex < CellAddress.MaxRows
                && int.TryParse(column.Groups[1].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int columnIndex) == true && columnIndex < CellAddress.MaxColumns)
            {
                CellAddress cell = new(rowIndex, columnIndex);

                if (TryMoveCell(cell, sheet, changes, out CellAddress moved) == false)
                {
                    return string.Empty;
                }

                shape = RowPattern().Replace(shape, "<x:Row>" + SheetXml.Text(moved.Row) + "</x:Row>", 1);
                shape = ColumnPattern().Replace(shape, "<x:Column>" + SheetXml.Text(moved.Column) + "</x:Column>", 1);
                shift = (moved.Row - cell.Row, moved.Column - cell.Column);
            }

            return AnchorPattern().Replace(shape, anchor =>
            {
                string[] parts = anchor.Groups[1].Value.Split(',');

                if (parts.Length != 8 || parts.Any(part => int.TryParse(part.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out _) == false) == true)
                {
                    return anchor.Value;
                }

                // LeftColumn, LeftOffset, TopRow, TopOffset, RightColumn, RightOffset, BottomRow, BottomOffset; offsets in pixels.
                int[] values = [.. parts.Select(part => int.Parse(part.Trim(), CultureInfo.InvariantCulture))];

                if (shift is (int rows, int columns))
                {
                    // A note's box goes with its cell and keeps its size, as Excel moves it.
                    values[0] = Math.Max(0, values[0] + columns);
                    values[4] = Math.Max(0, values[4] + columns);
                    values[2] = Math.Max(0, values[2] + rows);
                    values[6] = Math.Max(0, values[6] + rows);
                }
                else
                {
                    (int left, long leftOffset, int right, long rightOffset) = MoveSpan(values[0], values[1], values[4], values[5], sheet, changes, false);
                    (int top, long topOffset, int bottom, long bottomOffset) = MoveSpan(values[2], values[3], values[6], values[7], sheet, changes, true);
                    values = [left, (int)leftOffset, top, (int)topOffset, right, (int)rightOffset, bottom, (int)bottomOffset];
                }

                return anchor.Value.Replace(anchor.Groups[1].Value, string.Join(", ", values.Select(value => SheetXml.Text(value))), StringComparison.Ordinal);
            });
        });
    }

    /// <summary>
    /// A drawing part (xdr:wsDr): the cells each anchor starts and ends at move; an anchor whose cells
    /// are all deleted shrinks to nothing where they were, as Excel leaves it. Absolute anchors and
    /// those Excel does not move with cells (editAs="absolute") stay.
    /// </summary>
    public static void MoveDrawing(XElement drawing, string sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        // The moves and the drawings moved or taken away, in the order they were made.
        List<FormulaMover.Change> batch = [];

        foreach (FormulaMover.Change change in changes)
        {
            if (change.DrawingEdit is not { } edit)
            {
                batch.Add(change);

                continue;
            }

            MoveDrawingBy(drawing, sheet, batch);
            batch.Clear();

            if (string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true)
            {
                EditDrawing(drawing, edit.Name, edit.Area);
            }
        }

        MoveDrawingBy(drawing, sheet, batch);
    }

    /// <summary>The name of what an anchor holds (its cNvPr), looking inside mc:AlternateContent; empty when it has none.</summary>
    public static string AnchorName(XElement anchor)
    {
        XElement? content = anchor.Elements().FirstOrDefault(element => element.Name.LocalName is not ("from" or "to" or "pos" or "ext" or "clientData"));

        if (content is not null && content.Name.LocalName == "AlternateContent")
        {
            content = content.Elements().FirstOrDefault()?.Elements().FirstOrDefault();
        }

        return (string?)content?.Descendants().FirstOrDefault(element => element.Name.LocalName == "cNvPr")?.Attribute("name") ?? string.Empty;
    }

    /// <summary>What an anchor holds: graphicFrame (a chart or a slicer), pic, sp, cxnSp or grpSp, looking inside mc:AlternateContent.</summary>
    public static XElement? AnchorContent(XElement anchor)
    {
        XElement? content = anchor.Elements().FirstOrDefault(element => element.Name.LocalName is not ("from" or "to" or "pos" or "ext" or "clientData"));

        if (content is not null && content.Name.LocalName == "AlternateContent")
        {
            content = content.Elements().FirstOrDefault()?.Elements().FirstOrDefault();
        }

        return content;
    }

    /// <summary>The anchors with the name taken away (no area) or drawn over the area: from its first cell to the corner after its last.</summary>
    private static void EditDrawing(XElement drawing, string name, CellRange? area)
    {
        foreach (XElement anchor in drawing.Elements().Where(anchor => anchor.Name.LocalName is "twoCellAnchor" or "oneCellAnchor" or "absoluteAnchor" && string.Equals(AnchorName(anchor), name, StringComparison.OrdinalIgnoreCase) == true).ToList())
        {
            if (area is not CellRange cells)
            {
                anchor.Remove();

                continue;
            }

            SetMarker(Child(anchor, "from"), cells.First.Column, cells.First.Row);
            SetMarker(Child(anchor, "to"), cells.Last.Column + 1, cells.Last.Row + 1);
        }
    }

    private static void SetMarker(XElement? marker, int column, int row)
    {
        if (marker is null)
        {
            return;
        }

        foreach ((string name, int value) in new[] { ("col", column), ("colOff", 0), ("row", row), ("rowOff", 0) })
        {
            if (Child(marker, name) is XElement element)
            {
                element.Value = SheetXml.Text(value);
            }
        }
    }

    private static void MoveDrawingBy(XElement drawing, string sheet, List<FormulaMover.Change> changes)
    {
        if (changes.Count == 0)
        {
            return;
        }

        foreach (XElement anchor in drawing.Elements())
        {
            if (anchor.Name.LocalName is not ("twoCellAnchor" or "oneCellAnchor") || (string?)anchor.Attribute("editAs") == "absolute")
            {
                continue;
            }

            XElement? from = Child(anchor, "from");
            XElement? to = Child(anchor, "to");

            if (from is null)
            {
                continue;
            }

            foreach ((string name, bool rows) in new[] { ("row", true), ("col", false) })
            {
                XElement? first = Child(from, name);
                XElement? firstOffset = Child(from, name + "Off");
                XElement? last = null;
                XElement? lastOffset = null;

                if (to is not null)
                {
                    last = Child(to, name);
                    lastOffset = Child(to, name + "Off");
                }

                if (first is null || int.TryParse(first.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int start) == false)
                {
                    continue;
                }

                int end = start;

                if (last is not null && int.TryParse(last.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) == true)
                {
                    end = parsed;
                }

                long startOffset = Offset(firstOffset);
                long endOffset = Offset(lastOffset);

                // A one-cell anchor and editAs="oneCell" keep their size: only the start moves.
                bool keepsSize = to is null || (string?)anchor.Attribute("editAs") == "oneCell";
                // One that ends exactly where a row or column begins does not reach into it: cells put in there do not stretch it.
                bool atEdge = endOffset == 0 && end > start;

                if (atEdge == true)
                {
                    end--;
                    endOffset = long.MaxValue;
                }

                (int newStart, long newStartOffset, int newEnd, long newEndOffset) = MoveSpan(start, startOffset, end, endOffset, sheet, changes, rows);

                if (atEdge == true)
                {
                    end++;
                    endOffset = 0;

                    if (newEndOffset == long.MaxValue)
                    {
                        newEnd++;
                        newEndOffset = 0;
                    }
                }

                if (keepsSize == true)
                {
                    newEnd = newStart + (end - start);
                    newEndOffset = endOffset;
                }

                first.Value = SheetXml.Text(newStart);
                SetOffset(firstOffset, newStartOffset);

                if (last is not null)
                {
                    last.Value = SheetXml.Text(newEnd);
                    SetOffset(lastOffset, newEndOffset);
                }
            }
        }
    }

    /// <summary>A table part: its ref, its filter's and its sort's move with the rows.</summary>
    public static void MoveTable(XElement table, string sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        foreach (XElement item in table.DescendantsAndSelf().Where(item => item.Name.LocalName is "table" or "autoFilter" or "sortState" or "sortCondition"))
        {
            if (item.Attribute("ref") is XAttribute reference)
            {
                string moved = MoveRanges(reference.Value, sheet, changes);

                if (moved.Length > 0)
                {
                    reference.Value = moved;
                }
            }
        }
    }

    /// <summary>
    /// The series formulas (c:f) of a chart part moved by the changes, and the changes made to the
    /// part itself (<see cref="FormulaMover.Change.ChartEdit"/>, when <paramref name="part"/> names it)
    /// in turn: a reference set by a change moves only with the changes after it.
    /// </summary>
    public static void MoveChart(XContainer chart, IReadOnlyList<FormulaMover.Change> changes, string? part = null)
    {
        List<FormulaMover.Change> pending = [];
        XElement? root = chart as XElement ?? (chart as XDocument)?.Root;

        foreach (FormulaMover.Change change in changes)
        {
            if (change.ChartEdit is not ChartEdit edit)
            {
                pending.Add(change);

                continue;
            }

            if (root is not null && part is not null && string.Equals(edit.Part, part, StringComparison.OrdinalIgnoreCase) == true)
            {
                MoveChartFormulas(chart, pending);
                pending.Clear();
                ChartParts.Apply(root, edit);
            }
        }

        MoveChartFormulas(chart, pending);
    }

    private static void MoveChartFormulas(XContainer chart, List<FormulaMover.Change> changes)
    {
        if (changes.Count == 0)
        {
            return;
        }

        foreach (XElement formula in chart.Descendants().Where(element => element.Name.LocalName == "f" && element.HasElements == false).ToList())
        {
            formula.Value = MoveFormula(formula.Value, null, changes);
        }
    }

    public static bool TryMoveCell(CellAddress cell, string sheet, IReadOnlyList<FormulaMover.Change> changes, out CellAddress moved)
    {
        moved = cell;

        foreach (FormulaMover.Change change in changes.Where(change => string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true))
        {
            if (FormulaMover.TryMoveCell(moved, change, out moved) == false)
            {
                return false;
            }

            moved = FormulaMover.SortCell(moved, change);

            // A note or a thread taken away: its comment and its VML box go (TryMoveCell is for those alone).
            if (change.Cleared is (CellRange cleared, FormulaMover.ClearKind.Notes) && cleared.Contains(moved) == true)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>
    /// Where something drawn over cells starts and ends after the changes, in cells and offsets
    /// within them: rows or columns before it push it, those inside it stretch or shrink it, and
    /// when all its cells are deleted it shrinks to nothing at the first one after them.
    /// </summary>
    private static (int Start, long StartOffset, int End, long EndOffset) MoveSpan(int start, long startOffset, int end, long endOffset, string sheet, IReadOnlyList<FormulaMover.Change> changes, bool rows)
    {
        foreach (FormulaMover.Change change in changes.Where(change => change.Rows == rows && string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true))
        {
            bool startKept = FormulaMover.TryMoveIndex(start, change, out int newStart);
            bool endKept = FormulaMover.TryMoveIndex(end, change, out int newEnd);

            if (startKept == false)
            {
                // The start was deleted: it moves to the first row after the deleted ones, at its top.
                newStart = change.At;
                startOffset = 0;
            }

            if (endKept == false)
            {
                newEnd = change.At;
                endOffset = 0;
            }

            if (newEnd < newStart || (newEnd == newStart && endOffset < startOffset))
            {
                newEnd = newStart;
                endOffset = startOffset;
            }

            start = Math.Min(newStart, change.Limit - 1);
            end = Math.Min(newEnd, change.Limit - 1);
        }

        return (start, startOffset, end, endOffset);
    }

    private static bool RemoveEmptyLists(XElement element)
    {
        foreach (XElement list in element.DescendantsAndSelf().Where(item => Lists.ContainsKey(item.Name.LocalName) == true).ToList())
        {
            int count = list.Elements().Count(child => child.Name.LocalName == Lists[list.Name.LocalName]);

            if (count == 0)
            {
                if (ReferenceEquals(list, element) == true)
                {
                    return false;
                }

                list.Remove();

                continue;
            }

            if (list.Attribute("count") is XAttribute counted)
            {
                counted.Value = SheetXml.Text(count);
            }
        }

        // An x14 group of sparklines with none left, and an extension with nothing in it, go too.
        foreach (XElement group in element.DescendantsAndSelf().Where(item => item.Name.LocalName == "sparklineGroup" && Child(item, "sparklines") is null).ToList())
        {
            XElement? groups = group.Parent;
            group.Remove();

            if (groups?.HasElements == false)
            {
                groups.Remove();
            }
        }

        foreach (XElement extension in element.DescendantsAndSelf().Where(item => item.Name.LocalName == "ext" && item.HasElements == false).ToList())
        {
            extension.Remove();
        }

        return true;
    }

    private static XElement? Child(XElement element, string name)
    {
        return element.Elements().FirstOrDefault(child => child.Name.LocalName == name);
    }

    private static long Offset(XElement? element)
    {
        if (element is not null && long.TryParse(element.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long offset) == true)
        {
            return offset;
        }

        return 0;
    }

    private static void SetOffset(XElement? element, long offset)
    {
        if (element is not null)
        {
            element.Value = offset.ToString(CultureInfo.InvariantCulture);
        }
    }

    [GeneratedRegex(@"<v:shape\b.*?</v:shape>", RegexOptions.Singleline)]
    private static partial Regex ShapePattern();

    [GeneratedRegex(@"<x:Row>\s*(\d+)\s*</x:Row>")]
    private static partial Regex RowPattern();

    [GeneratedRegex(@"<x:Column>\s*(\d+)\s*</x:Column>")]
    private static partial Regex ColumnPattern();

    [GeneratedRegex(@"<x:Anchor>([^<]*)</x:Anchor>")]
    private static partial Regex AnchorPattern();
}
