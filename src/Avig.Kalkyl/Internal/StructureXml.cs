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

        List<XElement> gone = [];

        foreach (XElement item in element.DescendantsAndSelf().ToList())
        {
            string local = item.Name.LocalName;

            foreach (XAttribute attribute in item.Attributes().Where(attribute => attribute.Name.LocalName is "ref" or "sqref" && attribute.Name.NamespaceName.Length == 0).ToList())
            {
                string moved = MoveRanges(attribute.Value, sheet, changes);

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
                string moved = MoveRanges(item.Value, sheet, changes);

                if (moved.Length == 0 && item.Parent is XElement owner)
                {
                    gone.Add(owner);
                }
                else
                {
                    item.Value = moved;
                }
            }
            else if (local is "formula" or "formula1" or "formula2" or "f" && item.HasElements == false)
            {
                item.Value = MoveFormula(item.Value, sheet, changes);
            }
            else if (local == "hyperlink" && item.Attribute("location") is XAttribute location)
            {
                location.Value = MoveFormula(location.Value, sheet, changes);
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
    public static string MoveRanges(string ranges, string sheet, IReadOnlyList<FormulaMover.Change> changes)
    {
        StringBuilder moved = new();

        foreach (string part in ranges.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            string result = part;

            if (CellRange.TryParse(part.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange range) == true)
            {
                bool kept = true;

                foreach (FormulaMover.Change change in changes.Where(change => string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true))
                {
                    if (FormulaMover.TryMoveRange(range, change, out range) == false)
                    {
                        kept = false;

                        break;
                    }
                }

                if (kept == false)
                {
                    continue;
                }

                result = range.ToString();

                if (range.First == range.Last && part.Contains(':', StringComparison.Ordinal) == false)
                {
                    result = range.First.ToString();
                }
            }

            if (moved.Length > 0)
            {
                moved.Append(' ');
            }

            moved.Append(result);
        }

        return moved.ToString();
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

            if (row.Success == true && column.Success == true)
            {
                CellAddress cell = new(int.Parse(row.Groups[1].Value, CultureInfo.InvariantCulture), int.Parse(column.Groups[1].Value, CultureInfo.InvariantCulture));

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
                (int newStart, long newStartOffset, int newEnd, long newEndOffset) = MoveSpan(start, startOffset, end, endOffset, sheet, changes, rows);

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

    /// <summary>The series formulas (c:f) of a chart part.</summary>
    public static void MoveChart(XContainer chart, IReadOnlyList<FormulaMover.Change> changes)
    {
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
            group.Remove();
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
