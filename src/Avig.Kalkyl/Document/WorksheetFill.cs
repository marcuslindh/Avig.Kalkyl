using System.Globalization;

namespace Avig.Kalkyl;

/// <summary>Excel's fill handle: AutoFill from a range of example cells.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// Fills a range from the example cells at its start (or end), as dragging Excel's fill handle
    /// does (Range.AutoFill with the default type). Each column (or row, when filling sideways) is
    /// filled on its own, and its example cells are split into runs of the same kind:
    /// <list type="bullet">
    /// <item>numbers continue their best-fit straight line (1, 2, 4 gives 5.33); a lone number is copied, or counts up by 1 when the column has other runs;</item>
    /// <item>dates continue by the same number of months (31 Jan, 28 Feb gives 31 Mar) or days; a lone date counts up by a day;</item>
    /// <item>text ending in a number counts on (<c>Item 1</c>, <c>Week 52</c>, <c>Q01</c>), by the step of its run;</item>
    /// <item>day and month names of <see cref="Workbook.Culture"/> go round their list, keeping their case;</item>
    /// <item>formulas are copied with their relative references moved; anything else is copied.</item>
    /// </list>
    /// Runs whose steps are uneven, other than numbers, are copied as they are, as in Excel. The styles
    /// of the example cells repeat with them. Recalculate afterwards.
    /// </summary>
    /// <param name="source">The example cells.</param>
    /// <param name="destination">The whole range to fill: the source and the cells after it (or before it) in one direction.</param>
    /// <returns>Success, or Invalid when the destination does not extend the source in one direction.</returns>
    public Result AutoFill(CellRange source, CellRange destination)
    {
        bool sameColumns = source.First.Column == destination.First.Column && source.Last.Column == destination.Last.Column;
        bool sameRows = source.First.Row == destination.First.Row && source.Last.Row == destination.Last.Row;
        bool down = sameColumns == true && source.First.Row == destination.First.Row && destination.Last.Row >= source.Last.Row;
        bool up = sameColumns == true && source.Last.Row == destination.Last.Row && destination.First.Row <= source.First.Row;
        bool right = sameRows == true && source.First.Column == destination.First.Column && destination.Last.Column >= source.Last.Column;
        bool left = sameRows == true && source.Last.Column == destination.Last.Column && destination.First.Column <= source.First.Column;

        if (down == false && up == false && right == false && left == false)
        {
            return Result.Invalid($"The range {destination} does not extend {source} in one direction; give the source and the cells to fill after or before it.");
        }

        bool vertical = down == true || up == true;
        int period;
        int lines;

        if (vertical == true)
        {
            period = source.RowCount;
            lines = source.ColumnCount;
        }
        else
        {
            period = source.ColumnCount;
            lines = source.RowCount;
        }

        List<string[]> lists = NameLists(Workbook.Culture);

        for (int line = 0; line < lines; line++)
        {
            List<FillItem> items = [];

            for (int position = 0; position < period; position++)
            {
                (int row, int column) = Place(source, vertical, line, position);
                CellEntry? entry = null;

                if (TryGetEntry(row, column, out CellEntry? found) == true && found.SpillAnchor is null)
                {
                    entry = found;
                }

                items.Add(Classify(entry, lists));
            }

            List<FillRun> runs = Runs(items);
            int start;
            int end;

            if (vertical == true)
            {
                start = destination.First.Row - source.First.Row;
                end = destination.Last.Row - source.First.Row;
            }
            else
            {
                start = destination.First.Column - source.First.Column;
                end = destination.Last.Column - source.First.Column;
            }

            for (int offset = start; offset <= end; offset++)
            {
                if (offset >= 0 && offset < period)
                {
                    continue;
                }

                int position = ((offset % period) + period) % period;
                int cycle = (int)Math.Floor((double)offset / period);
                (int sourceRow, int sourceColumn) = Place(source, vertical, line, position);
                (int row, int column) = Place(source, vertical, line, offset);
                FillRun run = runs.First(candidate => position >= candidate.Start && position < candidate.Start + candidate.Items.Count);
                FillItem item = items[position];

                if (item.Entry is null)
                {
                    Clear(row, column);

                    continue;
                }

                if (item.Kind == FillKind.Formula)
                {
                    PutCopy(row, column, CopyOf(item.Entry, row - sourceRow, column - sourceColumn));

                    continue;
                }

                CellValue value = Continued(run, position - run.Start, cycle, runs.Count, lists);
                PutCopy(row, column, new CellEntry(Cell.Create(value, null, item.Entry.Cell.Style), null, item.Entry.StyleIndex, item.Entry.StyleFromFile));
            }
        }

        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>As <see cref="AutoFill(CellRange, CellRange)"/>, with the ranges in A1 notation, such as <c>A1:A2</c> and <c>A1:A12</c>.</summary>
    /// <param name="source">The example cells.</param>
    /// <param name="destination">The whole range to fill.</param>
    /// <returns>As <see cref="AutoFill(CellRange, CellRange)"/>.</returns>
    public Result AutoFill(string source, string destination)
    {
        return AutoFill(ParseRange(source), ParseRange(destination));
    }

    /// <summary>The cell at a position along a line of the fill; the position may be before or after the source.</summary>
    private static (int Row, int Column) Place(CellRange source, bool vertical, int line, int position)
    {
        if (vertical == true)
        {
            return (source.First.Row + position, source.First.Column + line);
        }

        return (source.First.Row + line, source.First.Column + position);
    }

    /// <summary>
    /// The day and month names Excel goes round: the culture's names and their first three letters,
    /// which is what Excel's lists have in English and Swedish (Sun, Jan; sön, maj), where .NET has
    /// other abbreviations (mars, juni). The full names come first, as Excel takes <c>maj</c> as a
    /// month name and continues with <c>juni</c>.
    /// </summary>
    private static List<string[]> NameLists(CultureInfo culture)
    {
        DateTimeFormatInfo format = culture.DateTimeFormat;
        string[] days = format.DayNames;
        string[] months = format.MonthNames[..12];
        List<string[]> lists = [];

        foreach (string[] names in new[] { days, [.. days.Select(Short)], months, [.. months.Select(Short)] })
        {
            if (names.All(name => name.Length > 0) == true && names.Distinct(StringComparer.OrdinalIgnoreCase).Count() == names.Length)
            {
                lists.Add(names);
            }
        }

        return lists;
    }

    private static string Short(string name)
    {
        if (name.Length <= 3)
        {
            return name;
        }

        return name[..3];
    }

    private static FillItem Classify(CellEntry? entry, List<string[]> lists)
    {
        if (entry is null || (entry.Cell.Value.IsEmpty == true && entry.Cell.Formula is null))
        {
            return new FillItem(entry, FillKind.Other);
        }

        Cell cell = entry.Cell;

        if (cell.Formula is not null)
        {
            return new FillItem(entry, FillKind.Formula);
        }

        if (cell.Value.TryGetDate(out DateTime date) == true)
        {
            return new FillItem(entry, FillKind.Date) { Date = date };
        }

        if (cell.Value.TryGetNumber(out double number) == true)
        {
            return new FillItem(entry, FillKind.Number) { Number = number };
        }

        if (cell.Value.TryGetText(out string? text) == false || cell.RichText is not null)
        {
            return new FillItem(entry, FillKind.Other);
        }

        for (int list = 0; list < lists.Count; list++)
        {
            int index = Array.FindIndex(lists[list], name => string.Equals(name, text, StringComparison.OrdinalIgnoreCase) == true);

            if (index >= 0)
            {
                return new FillItem(entry, FillKind.Name) { List = list, Number = index, Text = text };
            }
        }

        int digits = 0;

        while (digits < text.Length && char.IsAsciiDigit(text[text.Length - 1 - digits]) == true)
        {
            digits++;
        }

        // Excel counts on only from a number at the end, of at most 15 digits.
        if (digits > 0 && digits <= 15)
        {
            string prefix = text[..^digits];

            return new FillItem(entry, FillKind.Numbered) { Prefix = prefix, Number = double.Parse(text[^digits..], CultureInfo.InvariantCulture), Digits = digits };
        }

        return new FillItem(entry, FillKind.Other);
    }

    /// <summary>The example cells split into runs: numbers, dates, texts with the same words before their number, names of one list. Every other cell is a run of its own.</summary>
    private static List<FillRun> Runs(List<FillItem> items)
    {
        List<FillRun> runs = [];

        for (int index = 0; index < items.Count; index++)
        {
            FillItem item = items[index];
            FillRun? last = null;

            if (runs.Count > 0)
            {
                last = runs[^1];
            }

            if (last is not null && SameRun(last.Items[^1], item) == true)
            {
                last.Items.Add(item);
            }
            else
            {
                runs.Add(new FillRun(index, [item]));
            }
        }

        return runs;
    }

    private static bool SameRun(FillItem previous, FillItem item)
    {
        if (previous.Kind != item.Kind)
        {
            return false;
        }

        switch (item.Kind)
        {
            case FillKind.Number:
            case FillKind.Date:
                return true;

            case FillKind.Numbered:
                return string.Equals(previous.Prefix, item.Prefix, StringComparison.Ordinal) == true;

            case FillKind.Name:
                return previous.List == item.List;

            default:
                return false;
        }
    }

    /// <summary>The value an example cell gives a number of periods away (negative before the source).</summary>
    private static CellValue Continued(FillRun run, int index, int cycle, int runCount, List<string[]> lists)
    {
        FillItem item = run.Items[index];
        int length = run.Items.Count;
        double at = ((double)cycle * length) + index;

        switch (item.Kind)
        {
            case FillKind.Number when length == 1 && runCount == 1:
                return item.Entry!.Cell.Value;

            case FillKind.Number when length == 1:
                return CellValue.Number(item.Number + cycle);

            case FillKind.Number:
                return CellValue.Number(Trend(run, at));

            case FillKind.Date:
                return ContinuedDate(run, item, at, cycle);

            case FillKind.Numbered:
                if (TryStep(run, out double step) == false)
                {
                    return item.Entry!.Cell.Value;
                }

                double counted = Math.Abs(run.Items[0].Number + (step * at));
                string number = counted.ToString("F0", CultureInfo.InvariantCulture).PadLeft(item.Digits, '0');

                return CellValue.Text(item.Prefix + number);

            case FillKind.Name:
                if (TryStep(run, out double nameStep) == false)
                {
                    return item.Entry!.Cell.Value;
                }

                string[] list = lists[item.List];
                int position = (int)((((run.Items[0].Number + (nameStep * at)) % list.Length) + list.Length) % list.Length);

                return CellValue.Text(WithCase(list[position], item.Text));

            default:
                return item.Entry!.Cell.Value;
        }
    }

    /// <summary>A run of dates continued: by months when each date is the first moved by whole months, else by an even number of days; uneven dates are copied.</summary>
    private static CellValue ContinuedDate(FillRun run, FillItem item, double at, int cycle)
    {
        DateTime first = run.Items[0].Date;

        if (run.Items.Count == 1)
        {
            return CellValue.Date(first.AddDays(cycle));
        }

        int months = ((run.Items[1].Date.Year - first.Year) * 12) + run.Items[1].Date.Month - first.Month;
        bool byMonths = months != 0;

        for (int index = 1; index < run.Items.Count && byMonths == true; index++)
        {
            byMonths = run.Items[index].Date == first.AddMonths(months * index);
        }

        if (byMonths == true)
        {
            return CellValue.Date(first.AddMonths((int)(months * at)));
        }

        double days = (run.Items[1].Date - first).TotalDays;

        for (int index = 1; index < run.Items.Count; index++)
        {
            if ((run.Items[index].Date - first).TotalDays != days * index)
            {
                return item.Entry!.Cell.Value;
            }
        }

        return CellValue.Date(first.AddDays(days * at));
    }

    /// <summary>The run's even step, which a run of one cell has as 1.</summary>
    private static bool TryStep(FillRun run, out double step)
    {
        step = 1;

        if (run.Items.Count == 1)
        {
            return true;
        }

        step = run.Items[1].Number - run.Items[0].Number;

        for (int index = 2; index < run.Items.Count; index++)
        {
            if (run.Items[index].Number - run.Items[0].Number != step * index)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>The least-squares straight line through the run's numbers, at a position.</summary>
    private static double Trend(FillRun run, double at)
    {
        int count = run.Items.Count;
        double meanX = (count - 1) / 2.0;
        double meanY = run.Items.Average(item => item.Number);
        double covariance = 0;
        double variance = 0;

        for (int index = 0; index < count; index++)
        {
            covariance += (index - meanX) * (run.Items[index].Number - meanY);
            variance += (index - meanX) * (index - meanX);
        }

        return meanY + (covariance / variance * (at - meanX));
    }

    /// <summary>A name in the case of the example: all capitals, a capital first, or small letters.</summary>
    private static string WithCase(string name, string example)
    {
        if (example.Length > 1 && example.Any(char.IsLetter) == true && example.Where(char.IsLetter).All(char.IsUpper) == true)
        {
            return name.ToUpperInvariant();
        }

        if (example.Length > 0 && char.IsUpper(example[0]) == true)
        {
            return char.ToUpperInvariant(name[0]) + name[1..].ToLowerInvariant();
        }

        return name.ToLowerInvariant();
    }

    private enum FillKind
    {
        Other,
        Formula,
        Number,
        Date,
        Numbered,
        Name,
    }

    private sealed record FillItem(CellEntry? Entry, FillKind Kind)
    {
        public double Number { get; init; }

        public DateTime Date { get; init; }

        public string Prefix { get; init; } = string.Empty;

        public int Digits { get; init; }

        public int List { get; init; }

        public string Text { get; init; } = string.Empty;
    }

    private sealed record FillRun(int Start, List<FillItem> Items);
}
