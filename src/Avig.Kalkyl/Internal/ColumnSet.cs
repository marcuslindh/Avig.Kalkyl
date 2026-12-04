using System.Globalization;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// A sheet's column settings as the runs of &lt;col&gt; elements Excel writes: width, hidden,
/// outline level and collapsed, and whatever else a file had on them (style, bestFit), which is
/// kept. Shared by the streaming writer and the document model. Setting something on one column
/// splits its run so that the rest keeps its settings.
/// </summary>
internal sealed class ColumnSet
{
    private List<ColumnRange> ranges;

    public ColumnSet(IEnumerable<ColumnRange> ranges)
    {
        this.ranges = [.. ranges];
    }

    public IReadOnlyList<ColumnRange> Ranges => ranges;

    public void SetWidth(int first, int last, double? width)
    {
        Change(first, last, range => range with { Width = width });
    }

    public double? GetWidth(int column)
    {
        return Find(column)?.Width;
    }

    /// <summary>Sets an attribute (hidden, outlineLevel, collapsed) on the columns, or removes it when the value is null.</summary>
    public void SetAttribute(int first, int last, string name, string? value)
    {
        Change(first, last, range =>
        {
            List<KeyValuePair<string, string>> attributes = [.. range.OtherAttributes.Where(pair => pair.Key != name)];

            if (value is not null)
            {
                attributes.Add(new KeyValuePair<string, string>(name, value));
            }

            return range with { OtherAttributes = attributes };
        });
    }

    public string GetAttribute(int column, string name)
    {
        ColumnRange? range = Find(column);

        if (range is null)
        {
            return string.Empty;
        }

        return range.OtherAttributes.FirstOrDefault(pair => pair.Key == name).Value ?? string.Empty;
    }

    public int GetOutlineLevel(int column)
    {
        int.TryParse(GetAttribute(column, "outlineLevel"), NumberStyles.None, CultureInfo.InvariantCulture, out int level);

        return level;
    }

    /// <summary>The deepest outline level of any column, for sheetFormatPr.</summary>
    public int MaxOutlineLevel()
    {
        int deepest = 0;

        foreach (ColumnRange range in ranges)
        {
            if (int.TryParse(range.OtherAttributes.FirstOrDefault(pair => pair.Key == "outlineLevel").Value, NumberStyles.None, CultureInfo.InvariantCulture, out int level) == true)
            {
                deepest = Math.Max(deepest, level);
            }
        }

        return deepest;
    }

    /// <summary>The runs after columns are inserted or deleted: those after move, an insertion inside a run widens it, a deleted run goes.</summary>
    public void Move(Formulas.FormulaMover.Change change)
    {
        List<ColumnRange> moved = [];

        foreach (ColumnRange range in ranges)
        {
            if (Formulas.FormulaMover.TryMoveSpan(range.First, range.Last, change, out int first, out int last) == true)
            {
                moved.Add(range with { First = first, Last = last });
            }
        }

        ranges = moved;
    }

    private ColumnRange? Find(int column)
    {
        ColumnRange? found = null;

        foreach (ColumnRange range in ranges)
        {
            if (column >= range.First && column <= range.Last)
            {
                found = range;
            }
        }

        return found;
    }

    /// <summary>Applies a change to every column from first to last, splitting runs at the ends and filling gaps with new runs.</summary>
    private void Change(int first, int last, Func<ColumnRange, ColumnRange> change)
    {
        List<ColumnRange> updated = [];

        foreach (ColumnRange range in ranges)
        {
            if (range.Last < first || range.First > last)
            {
                updated.Add(range);

                continue;
            }

            if (range.First < first)
            {
                updated.Add(range with { Last = first - 1 });
            }

            updated.Add(change(range with { First = Math.Max(range.First, first), Last = Math.Min(range.Last, last) }));

            if (range.Last > last)
            {
                updated.Add(range with { First = last + 1 });
            }
        }

        // The columns in the span that no run covered get runs of their own.
        int column = first;

        foreach (ColumnRange covered in updated.Where(range => range.Last >= first && range.First <= last).OrderBy(range => range.First).ToList())
        {
            if (covered.First > column)
            {
                updated.Add(change(new ColumnRange(column, covered.First - 1, null, [])));
            }

            column = Math.Max(column, covered.Last + 1);
        }

        if (column <= last)
        {
            updated.Add(change(new ColumnRange(column, last, null, [])));
        }

        // A run with nothing left on it is not written.
        ranges = [.. updated.Where(range => range.Width is not null || range.OtherAttributes.Count > 0).OrderBy(range => range.First)];
    }
}
