using System.Xml;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The merged cells of a sheet, as Excel's mergeCells: blocks of at least two cells that do not
/// overlap. Shared by the streaming writer and the document model.
/// </summary>
internal sealed class MergeSet
{
    private readonly List<CellRange> ranges = [];

    public IReadOnlyList<CellRange> Ranges => ranges;

    /// <summary>Adds a block; Invalid when it is one cell or overlaps a block already merged, which Excel refuses too.</summary>
    public Result Add(CellRange range)
    {
        if (range.First == range.Last)
        {
            return Result.Invalid($"{range} is one cell; merging takes at least two.");
        }

        foreach (CellRange merged in ranges)
        {
            if (Overlaps(merged, range) == true)
            {
                return Result.Invalid($"{range} overlaps the merged cells {merged}; unmerge them first.");
            }
        }

        ranges.Add(range);

        return Result.Success();
    }

    /// <summary>A block read from a file, taken as it is.</summary>
    public void Load(CellRange range)
    {
        ranges.Add(range);
    }

    /// <summary>Removes every block that overlaps the range; true when there was one.</summary>
    public bool Remove(CellRange range)
    {
        return ranges.RemoveAll(merged => Overlaps(merged, range) == true) > 0;
    }

    /// <summary>The blocks after rows or columns are inserted or deleted: an insertion inside one widens it, and one left with a single cell or none goes.</summary>
    public bool Move(FormulaMover.Change change)
    {
        bool changed = false;

        for (int index = ranges.Count - 1; index >= 0; index--)
        {
            if (FormulaMover.TryMoveRange(ranges[index], change, out CellRange moved) == false || moved.First == moved.Last)
            {
                ranges.RemoveAt(index);
                changed = true;
            }
            else if (moved != ranges[index])
            {
                ranges[index] = moved;
                changed = true;
            }
        }

        return changed;
    }

    public async Task WriteAsync(XmlWriter xml)
    {
        if (ranges.Count == 0)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, "mergeCells", null);
        await xml.WriteAttributeStringAsync(null, "count", null, SheetXml.Text(ranges.Count));

        foreach (CellRange range in ranges)
        {
            await xml.WriteStartElementAsync(null, "mergeCell", null);
            await xml.WriteAttributeStringAsync(null, "ref", null, range.ToString());
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    public static bool Overlaps(CellRange first, CellRange second)
    {
        return first.First.Row <= second.Last.Row && second.First.Row <= first.Last.Row && first.First.Column <= second.Last.Column && second.First.Column <= first.Last.Column;
    }
}
