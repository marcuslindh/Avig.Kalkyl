using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl;

public static partial class KalkylMapping
{
    /// <summary>
    /// Reads a worksheet of the document model as items, as <see cref="ReadAsync{T}(SheetReader, CancellationToken)"/>
    /// reads a file: the first row that is not empty is the header, columns are matched by header,
    /// empty rows are skipped, and a row that cannot become an item gives an Invalid result naming
    /// the cell. Formula cells give their last calculated values; call <see cref="Workbook.RecalculateAsync"/> first after changes.
    /// </summary>
    /// <typeparam name="T">The row type.</typeparam>
    /// <param name="sheet">The sheet.</param>
    /// <returns>One result per row; a single Invalid result when a required column is missing from the header.</returns>
    public static IReadOnlyList<Result<T>> Read<T>(this Worksheet sheet)
        where T : IKalkylRow<T>
    {
        ArgumentNullException.ThrowIfNull(sheet);

        return ReadRows<T>(sheet);
    }

    /// <summary>
    /// Reads an Excel table (one added with <see cref="Worksheet.AddTable(Table, CellRange)"/> or the
    /// file's own) as items: its header row gives the columns, and every row of its body is an item,
    /// empty rows skipped. A totals row is not read.
    /// </summary>
    /// <typeparam name="T">The row type.</typeparam>
    /// <param name="book">The workbook.</param>
    /// <param name="tableName">The table's name, without regard to case.</param>
    /// <returns>One result per row; a single NotFound result when there is no such table, Invalid when a required column is missing.</returns>
    public static IReadOnlyList<Result<T>> ReadTable<T>(this Workbook book, string tableName)
        where T : IKalkylRow<T>
    {
        ArgumentNullException.ThrowIfNull(book);
        ArgumentNullException.ThrowIfNull(tableName);
        book.TableList.Refresh();

        if (book.Pivots.Loaded.TableDefinitions.Values.FirstOrDefault(found => string.Equals(found.Name, tableName, StringComparison.OrdinalIgnoreCase) == true) is not TableDefinition table)
        {
            string names = string.Join(", ", book.Tables.Select(found => "'" + found.Name + "'"));

            return [Result<T>.NotFound($"There is no table named '{tableName}'. The workbook has {names}.")];
        }

        // The table's own column names, so that a table without a header row is read as well.
        KalkylMap<T> map = T.KalkylMap;
        Dictionary<string, int> found = new(StringComparer.OrdinalIgnoreCase);

        for (int index = 0; index < table.Columns.Count; index++)
        {
            found.TryAdd(table.Columns[index].Trim(), table.Range.First.Column + index);
        }

        if (MatchNames(found, map.Columns, $"The table '{table.Name}'").IsFailure(out string? error, out ResultStatus status, out int[]? sheetColumns) == true)
        {
            return [Result<T>.Failure(error, status)];
        }

        List<Result<T>> results = [];

        foreach (Row row in table.Sheet.Rows)
        {
            if (row.Index > table.LastDataRow)
            {
                break;
            }

            if (row.Index >= table.FirstDataRow && IsEmptyBetween(row, table.Range.First.Column, table.Range.Last.Column) == false)
            {
                results.Add(map.FromRow(new MappedRow(row, map.Columns, sheetColumns, table.Sheet.Name)));
            }
        }

        return results;
    }

    /// <summary>
    /// Writes a header row (bold) and one row per item into the sheet, from <paramref name="topLeft"/>
    /// down, with the columns' number formats, and their widths where <see cref="KalkylColumnAttribute.Width"/> gives one.
    /// The cells there are replaced; nothing else on the sheet moves.
    /// </summary>
    /// <typeparam name="T">The row type.</typeparam>
    /// <param name="sheet">The sheet.</param>
    /// <param name="items">The items.</param>
    /// <param name="topLeft">Where the header's first cell goes; A1 by default.</param>
    /// <returns>The range written, header included.</returns>
    public static CellRange Write<T>(this Worksheet sheet, IEnumerable<T> items, CellAddress topLeft = default)
        where T : IKalkylRow<T>
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(items);
        KalkylMap<T> map = T.KalkylMap;
        int width = map.Columns.Count;

        if (topLeft.Column + width > CellAddress.MaxColumns)
        {
            throw new ArgumentOutOfRangeException(nameof(topLeft), $"The {width} columns of {typeof(T).Name} do not fit to the right of {topLeft}.");
        }

        for (int column = 0; column < width; column++)
        {
            sheet[topLeft.Row, topLeft.Column + column] = Cell.Of(map.Columns[column].Header).Bold();

            if (map.Columns[column].Width > 0)
            {
                sheet.SetColumnWidth(topLeft.Column + column, map.Columns[column].Width);
            }
        }

        int row = topLeft.Row;

        foreach (T item in items)
        {
            row++;
            WriteItem(sheet, map, item, row, Enumerable.Range(topLeft.Column, width).ToArray());
        }

        return new CellRange(topLeft.Row, topLeft.Column, row, topLeft.Column + width - 1);
    }

    /// <summary>
    /// Writes the items as <see cref="Write{T}(Worksheet, IEnumerable{T}, CellAddress)"/> does and makes an
    /// Excel table of them. With no items the table gets one empty row, as Excel needs one.
    /// </summary>
    /// <typeparam name="T">The row type.</typeparam>
    /// <param name="sheet">The sheet.</param>
    /// <param name="items">The items.</param>
    /// <param name="table">The table's name and look.</param>
    /// <param name="topLeft">Where the header's first cell goes; A1 by default.</param>
    /// <returns>Success, or what <see cref="Worksheet.AddTable(Table, CellRange)"/> refuses (a name taken, an overlap).</returns>
    public static Result WriteTable<T>(this Worksheet sheet, IEnumerable<T> items, Table table, CellAddress topLeft = default)
        where T : IKalkylRow<T>
    {
        ArgumentNullException.ThrowIfNull(table);
        CellRange range = Write(sheet, items, topLeft);

        if (range.RowCount == 1)
        {
            range = new CellRange(range.First.Row, range.First.Column, range.First.Row + 1, range.Last.Column);
        }

        return sheet.AddTable(table, range);
    }

    /// <summary>
    /// Adds the items as rows under what the sheet has: the first row that is not empty is the
    /// header, each item's values go under their headers (matched as when reading), and the rows go
    /// after the last row of the sheet. Columns the header lacks are left out.
    /// </summary>
    /// <typeparam name="T">The row type.</typeparam>
    /// <param name="sheet">The sheet.</param>
    /// <param name="items">The items.</param>
    /// <returns>How many rows were added; Invalid when the sheet has no header or lacks a required column (then nothing is added).</returns>
    public static Result<int> Append<T>(this Worksheet sheet, IEnumerable<T> items)
        where T : IKalkylRow<T>
    {
        ArgumentNullException.ThrowIfNull(sheet);
        ArgumentNullException.ThrowIfNull(items);
        KalkylMap<T> map = T.KalkylMap;
        Row? header = sheet.Rows.FirstOrDefault(row => row.IsEmpty == false);

        if (header is null)
        {
            return Result<int>.Invalid($"'{sheet.Name}' has no header row to add {typeof(T).Name} rows under; write them with Write.");
        }

        if (MatchHeaders(header, map.Columns, sheet.Name).IsFailure(out string? error, out ResultStatus status, out int[]? columns) == true)
        {
            return Result<int>.Failure(error, status);
        }

        int row = Math.Max(sheet.RowCount - 1, header.Index);
        int count = 0;

        foreach (T item in items)
        {
            row++;
            count++;
            WriteItem(sheet, map, item, row, columns);
        }

        return count;
    }

    /// <summary>An item's cells into a row, each mapping column into its sheet column (-1: left out).</summary>
    private static void WriteItem<T>(Worksheet sheet, KalkylMap<T> map, T item, int row, int[] columns)
    {
        IReadOnlyList<Cell> cells = map.ToCells(item);

        for (int column = 0; column < cells.Count; column++)
        {
            if (columns[column] >= 0)
            {
                sheet[row, columns[column]] = cells[column];
            }
        }
    }

    /// <summary>The rows of a sheet as items, under the first row that is not empty.</summary>
    private static List<Result<T>> ReadRows<T>(Worksheet sheet)
        where T : IKalkylRow<T>
    {
        KalkylMap<T> map = T.KalkylMap;
        List<Result<T>> results = [];
        int[]? sheetColumns = null;

        foreach (Row row in sheet.Rows)
        {
            if (row.IsEmpty == true)
            {
                continue;
            }

            if (sheetColumns is null)
            {
                if (MatchHeaders(row, map.Columns, sheet.Name).IsFailure(out string? error, out ResultStatus status, out sheetColumns) == true)
                {
                    return [Result<T>.Failure(error, status)];
                }

                continue;
            }

            results.Add(map.FromRow(new MappedRow(row, map.Columns, sheetColumns, sheet.Name)));
        }

        return results;
    }

    private static bool IsEmptyBetween(Row row, int firstColumn, int lastColumn)
    {
        for (int column = firstColumn; column < row.ColumnCount && column <= lastColumn; column++)
        {
            if (row[column].Value.IsEmpty == false)
            {
                return false;
            }
        }

        return true;
    }
}
