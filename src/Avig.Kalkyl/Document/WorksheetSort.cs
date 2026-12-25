using System.Globalization;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <content>Sorting and filtering.</content>
public sealed partial class Worksheet
{
    private readonly SortedDictionary<int, FilterCriteria> filters = [];
    private readonly HashSet<int> filteredRows = [];

    /// <summary>The criteria of the filtered columns (0-based on the sheet), written in the sheet's filter.</summary>
    internal IReadOnlyDictionary<int, FilterCriteria> FilterColumns => filters;

    /// <summary>
    /// Sorts the rows of a range, as Data, Sort does: by the first key, then by the next where the
    /// first is equal, and so on, keeping the order of rows that are equal in every key. Smallest
    /// first puts numbers and dates before text (A to Z without regard to case), then FALSE and TRUE,
    /// then errors; largest first turns that round; blank cells go last either way, as in Excel.
    /// Cells move with their styles, and the relative references of formulas move with them as in a
    /// copy. Formulas are sorted by their last calculated values: recalculate first, and again after.
    /// Notes, comment threads and links on cells in the range move with them, those of an opened file
    /// too; data validation and conditional formats stay on their cells, as in Excel.
    /// </summary>
    /// <param name="range">The rows to sort, without a heading row.</param>
    /// <param name="keys">The columns to sort by, 0-based on the sheet and inside the range; none sorts by the range's first column, smallest first.</param>
    /// <returns>Success, or Invalid when the range holds merged cells or an array formula.</returns>
    public Result Sort(CellRange range, params SortKey[] keys)
    {
        ArgumentNullException.ThrowIfNull(keys);

        if (keys.Length == 0)
        {
            keys = [new SortKey(range.First.Column)];
        }

        foreach (SortKey key in keys)
        {
            if (key.Column < range.First.Column || key.Column > range.Last.Column)
            {
                throw new ArgumentOutOfRangeException(nameof(keys), key.Column, $"A sort key is a column of {range}.");
            }
        }

        if (merges.Ranges.Any(block => MergeSet.Overlaps(block, range) == true) == true)
        {
            CellRange merged = merges.Ranges.First(block => MergeSet.Overlaps(block, range) == true);

            return Result.Invalid($"{range} holds the merged cells {merged}, which Excel does not sort either; unmerge them first.");
        }

        List<int> rowNumbers = [.. Enumerable.Range(range.First.Row, range.Last.Row - range.First.Row + 1)];
        Dictionary<int, List<(int Column, CellEntry Entry)>> cells = [];

        foreach (int row in rowNumbers)
        {
            List<(int Column, CellEntry Entry)> found = [];

            if (rows.TryGetValue(row, out RowEntry? entry) == true)
            {
                foreach ((int column, CellEntry cell) in entry.Cells)
                {
                    if (column < range.First.Column || column > range.Last.Column)
                    {
                        continue;
                    }

                    if (cell.SpillAnchor is not null || arrayFormulas.Contains((row, column)) == true)
                    {
                        return Result.Invalid($"{range} holds an array formula at {new CellAddress(row, column)}, which cannot be sorted.");
                    }

                    found.Add((column, cell));
                }
            }

            cells[row] = found;
        }

        CompareInfo compare = Workbook.Culture.CompareInfo;
        List<int> order = [.. rowNumbers.OrderBy(row => row, Comparer<int>.Create((left, right) => CompareRows(left, right, keys, compare)))];

        foreach (int row in rowNumbers)
        {
            if (rows.TryGetValue(row, out RowEntry? entry) == false)
            {
                continue;
            }

            foreach ((int column, _) in cells[row])
            {
                entry.Cells.Remove(column);
            }
        }

        Dictionary<int, int> moved = [];

        for (int index = 0; index < order.Count; index++)
        {
            int from = order[index];
            int to = rowNumbers[index];
            moved[from] = to;

            foreach ((int column, CellEntry entry) in cells[from])
            {
                Load(to, column, CopyOf(entry, to - from, 0));
                Workbook.MarkChanged(this, to, column);
            }
        }

        extras.MoveCellsWithin(range, cell => new CellAddress(moved[cell.Row], cell.Column));

        // The file's notes, comment threads and links follow too: in the model now, in the file's parts when it is saved.
        FormulaMover.Change sort = new(Name, true, 0, 0) { Sorted = moved, Within = range };

        for (int index = 0; index < LoadedNotes.Count; index++)
        {
            LoadedNotes[index] = LoadedNotes[index] with { Cell = FormulaMover.SortCell(LoadedNotes[index].Cell, sort) };
        }

        for (int index = 0; index < LoadedComments.Count; index++)
        {
            LoadedComments[index] = LoadedComments[index] with { Cell = FormulaMover.SortCell(LoadedComments[index].Cell, sort) };
        }

        if (Source is not null)
        {
            Workbook.StructureChanges.Add((this, sort));
        }

        columnCount = -1;
        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>As <see cref="Sort(CellRange, SortKey[])"/>, for a range in A1 notation.</summary>
    /// <param name="range">The rows to sort, such as <c>A2:D50</c>.</param>
    /// <param name="keys">The columns to sort by.</param>
    /// <returns>As <see cref="Sort(CellRange, SortKey[])"/>.</returns>
    public Result Sort(string range, params SortKey[] keys)
    {
        return Sort(ParseRange(range), keys);
    }

    /// <summary>
    /// Filters the sheet's rows by a column, as choosing values in a filter button does: turns
    /// <see cref="AutoFilter"/> on, and hides the rows below the heading row whose cells in this column
    /// do not pass, together with the other filtered columns' criteria. Cells are compared as they
    /// show (numbers in their format); formulas by their last calculated values. The rows are hidden
    /// now: filter again after the data changes. The first call replaces the filter an opened file has on the sheet.
    /// </summary>
    /// <param name="column">The column, 0-based, inside the filter (from A to the last column with a cell).</param>
    /// <param name="criteria">What the column shows.</param>
    /// <returns>Success, Invalid when the sheet has no data or the column is outside it, or Conflict when it has a table, which has a filter of its own.</returns>
    public Result Filter(int column, FilterCriteria criteria)
    {
        ArgumentNullException.ThrowIfNull(criteria);

        if (RowCount < 2 || column < 0 || column >= ColumnCount)
        {
            return Result.Invalid($"Column {CellAddress.ColumnName(column)} is not inside the sheet's data (A1 to {CellAddress.ColumnName(Math.Max(0, ColumnCount - 1))}{RowCount}); a filter needs a heading row and data under it.");
        }

        Result covered = CheckFilterCoversNoTable();

        if (covered.IsFailure(out _, out _) == true)
        {
            return covered;
        }

        ShowRowsOfFileFilter();
        AutoFilter = true;
        filters[column] = criteria;
        ApplyFilters();

        return Result.Success();
    }

    /// <summary>
    /// Takes the criteria away from every column and shows the rows the filters hid, also those of a filter an
    /// opened file has on the sheet. <see cref="AutoFilter"/> stays on.
    /// </summary>
    public void ClearFilters()
    {
        ShowRowsOfFileFilter();
        filters.Clear();

        // The file's own filter keeps its cells: only its criteria are left out when the sheet is saved.
        if (FileFilterRange is null || FilterChanged == true)
        {
            ApplyFilters();
        }
    }

    /// <summary>
    /// Whether a row is hidden by a filter, which SUBTOTAL 1 to 11 leave out: a row the model's filter hid, or a
    /// hidden row inside the file's autoFilter or a table, as Excel tells filtered rows from those hidden by hand.
    /// </summary>
    internal bool IsRowFiltered(int row)
    {
        if (filteredRows.Contains(row) == true)
        {
            return true;
        }

        if (IsRowHidden(row) == false)
        {
            return false;
        }

        if (FileFilterRange is CellRange range && row > range.First.Row && row <= range.Last.Row)
        {
            return true;
        }

        return Workbook.Pivots.Loaded.Tables.Values.Any(table => table.Sheet == Name && row > table.Range.First.Row && row <= table.Range.Last.Row) == true;
    }

    /// <summary>The rows a filter hid, and the columns it looks at, are other ones when rows or columns are put in or taken out before them.</summary>
    private void MoveFilter(FormulaMover.Change change)
    {
        if (change.Rows == true)
        {
            List<int> hidden = [.. filteredRows];
            filteredRows.Clear();

            foreach (int row in hidden)
            {
                if (FormulaMover.TryMoveIndex(row, change, out int moved) == true)
                {
                    filteredRows.Add(moved);
                }
            }

            return;
        }

        List<KeyValuePair<int, FilterCriteria>> columnsFiltered = [.. filters];
        filters.Clear();

        foreach ((int column, FilterCriteria criteria) in columnsFiltered)
        {
            if (FormulaMover.TryMoveIndex(column, change, out int moved) == true)
            {
                filters[moved] = criteria;
            }
        }
    }

    /// <summary>
    /// The file's own criteria are left out as soon as the sheet's filter is changed here, and the rows they hid are
    /// shown: a hidden row under a filter without criteria could not be shown with the filter's buttons.
    /// </summary>
    private void ShowRowsOfFileFilter()
    {
        if (FileFilterCleared == true || FileFilterRange is not CellRange range)
        {
            return;
        }

        FileFilterCleared = true;

        if (FileElements("autoFilter").Any(element => element.Elements().Any(child => child.Name.LocalName == "filterColumn") == true) == false)
        {
            return;
        }

        foreach (int row in rows.Between(range.First.Row + 1, range.Last.Row).Select(pair => pair.Key).ToList())
        {
            if (IsRowHidden(row) == true)
            {
                SetRowHidden(row, false);
            }
        }

        Workbook.MarkChanged();
    }

    /// <summary>Conflict when the sheet has a table, which a filter over the whole sheet would cover.</summary>
    private Result CheckFilterCoversNoTable()
    {
        TableDefinition? table = Workbook.Pivots.Loaded.TableDefinitions.Values.FirstOrDefault(table => ReferenceEquals(table.Sheet, this) == true);

        if (table is null)
        {
            return Result.Success();
        }

        return Result.Conflict($"The sheet '{Name}' has the table '{table.Name}' at {table.Range}, which has filter buttons of its own. Excel does not open a file where the sheet's filter covers a table.");
    }

    /// <summary>The cells the filter of the opened file is over, where they are now; null without one.</summary>
    internal CellRange? FileFilterRange { get; private set; }

    /// <summary>Whether the criteria of the file's filter are left out when the sheet is saved.</summary>
    internal bool FileFilterCleared { get; private set; }

    /// <summary>Hides the rows that do not pass every filtered column, and shows those that do and were hidden by a filter.</summary>
    private void ApplyFilters()
    {
        Dictionary<(string Format, double Number), string> formatted = [];
        CultureInfo culture = Workbook.Culture;

        foreach (int row in filteredRows)
        {
            SetRowHidden(row, false);
        }

        filteredRows.Clear();

        for (int row = 1; row < RowCount && filters.Count > 0; row++)
        {
            bool shown = true;

            foreach ((int column, FilterCriteria criteria) in filters)
            {
                Cell cell = this[row, column];
                string text = string.Empty;

                if (cell.Value.IsEmpty == false)
                {
                    text = DisplayText(cell.Value, cell.Style, formatted);
                }

                if (criteria.Matches(cell.Value, text, culture) == false)
                {
                    shown = false;

                    break;
                }
            }

            if (shown == false)
            {
                SetRowHidden(row, true);
                filteredRows.Add(row);
            }
        }

        FilterChanged = true;
        OutlineChanged = true;
        Workbook.MarkChanged();
    }

    private int CompareRows(int left, int right, SortKey[] keys, CompareInfo compare)
    {
        foreach (SortKey key in keys)
        {
            int order = CompareValues(this[left, key.Column].Value, this[right, key.Column].Value, key.Descending, compare);

            if (order != 0)
            {
                return order;
            }
        }

        return 0;
    }

    /// <summary>Excel's sort order: numbers, text, logical values, errors, and blanks last whichever way.</summary>
    private static int CompareValues(CellValue left, CellValue right, bool descending, CompareInfo compare)
    {
        int leftRank = Rank(left);
        int rightRank = Rank(right);

        if (leftRank == 4 || rightRank == 4)
        {
            return leftRank.CompareTo(rightRank);
        }

        int order = leftRank.CompareTo(rightRank);

        if (order == 0)
        {
            order = leftRank switch
            {
                0 => Number(left).CompareTo(Number(right)),
                1 => compare.Compare(left.ToString(), right.ToString(), CompareOptions.IgnoreCase),
                2 => Logical(left).CompareTo(Logical(right)),
                _ => 0,
            };
        }

        if (descending == true)
        {
            return -order;
        }

        return order;
    }

    private static int Rank(CellValue value)
    {
        if (value.IsEmpty == true)
        {
            return 4;
        }

        if (value.TryGetNumber(out _) == true || value.TryGetDate(out _) == true)
        {
            return 0;
        }

        if (value.TryGetText(out string? text) == true)
        {
            if (text.Length == 0)
            {
                return 4;
            }

            return 1;
        }

        if (value.TryGetBool(out _) == true)
        {
            return 2;
        }

        return 3;
    }

    private static double Number(CellValue value)
    {
        if (value.TryGetDate(out DateTime date) == true)
        {
            return ExcelDate.ToSerial(date);
        }

        value.TryGetNumber(out double number);

        return number;
    }

    private static bool Logical(CellValue value)
    {
        value.TryGetBool(out bool logical);

        return logical;
    }
}
