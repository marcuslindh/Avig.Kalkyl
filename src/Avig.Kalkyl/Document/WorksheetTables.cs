using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>Changing a table after it was added or read: its size, a row more, or the table taken away and its cells kept.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// Changes the cells a table covers, as Excel's Resize Table does: the range is the whole table,
    /// its heading row and totals row included. The heading row stays where it is, and the new range
    /// overlaps the old. A new column takes its heading from its cell (Column4 when it is empty); the
    /// totals row moves to the range's last row. Works for the file's own tables too.
    /// </summary>
    /// <param name="name">The table's name.</param>
    /// <param name="range">The new range, for example <c>A1:D20</c>.</param>
    /// <returns>
    /// NotFound when the sheet has no such table; Invalid when the heading row would move, the
    /// ranges do not overlap, no row of data would be left, or the table cannot be changed (filled by
    /// a query, or columns of a table a slicer filters); Conflict when it would overlap another table
    /// or a pivot table, or the new totals row is not empty.
    /// </returns>
    public Result ResizeTable(string name, CellRange range)
    {
        if (FindTable(name).IsFailure(out string? error, out ResultStatus status, out TableDefinition? table) == true)
        {
            return Result.Failure(error, status);
        }

        return Resize(table, range);
    }

    /// <summary>As <see cref="ResizeTable(string, CellRange)"/>, with the range in A1 notation.</summary>
    /// <param name="name">The table's name.</param>
    /// <param name="range">The new range, for example <c>A1:D20</c>.</param>
    /// <returns>As <see cref="ResizeTable(string, CellRange)"/>.</returns>
    public Result ResizeTable(string name, string range)
    {
        return ResizeTable(name, SheetWriter.ParseRange(range));
    }

    /// <summary>
    /// Adds a row under a table's data, above its totals row, as typing under a table in Excel does.
    /// The row takes the style of the row above, and a calculated column of the file's own table its
    /// formula where no value is given. The cells under the table must be empty: nothing is pushed down.
    /// </summary>
    /// <param name="name">The table's name.</param>
    /// <param name="cells">The values, from the table's first column; fewer than the table has columns leaves the rest empty.</param>
    /// <returns>NotFound when the sheet has no such table; Conflict when the row under the table is not empty; otherwise as <see cref="ResizeTable(string, CellRange)"/>.</returns>
    public Result AddTableRow(string name, params IEnumerable<Cell> cells)
    {
        ArgumentNullException.ThrowIfNull(cells);
        List<Cell> values = [.. cells];

        if (FindTable(name).IsFailure(out string? error, out ResultStatus status, out TableDefinition? table) == true)
        {
            return Result.Failure(error, status);
        }

        int width = table.Range.Last.Column - table.Range.First.Column + 1;

        if (values.Count > width)
        {
            throw new ArgumentException($"The table '{table.Name}' has {width} columns, and {values.Count} values were given.", nameof(cells));
        }

        int row = table.LastDataRow + 1;
        int below = table.Range.Last.Row + 1;

        if (below >= CellAddress.MaxRows)
        {
            return Result.Invalid($"The table '{table.Name}' ends at the last row of the sheet.");
        }

        for (int column = table.Range.First.Column; column <= table.Range.Last.Column; column++)
        {
            if (TryGetEntry(below, column, out CellEntry? entry) == true && (entry.Cell.Value.IsEmpty == false || entry.Cell.Formula is not null))
            {
                return Result.Conflict($"The row under the table '{table.Name}' is not empty: cell {new CellAddress(below, column)} (row {below}, column {column}) has a value. Insert a row first (InsertRows).");
            }
        }

        if (Resize(table, new CellRange(table.Range.First, new CellAddress(table.Range.Last.Row + 1, table.Range.Last.Column))).IsFailure(out error, out status) == true)
        {
            return Result.Failure(error, status);
        }

        IReadOnlyDictionary<int, string> calculated = new Dictionary<int, string>();

        if (Workbook.Pivots.Loaded.TableParts.TryGetValue(table.Name, out FileTablePart? part) == true && Workbook.TableList.TryFind(table.Name, out _) == false)
        {
            calculated = part.CalculatedColumns;
        }

        for (int index = 0; index < width; index++)
        {
            int column = table.Range.First.Column + index;
            Cell value = Cell.Empty;

            if (index < values.Count)
            {
                value = values[index];
            }

            if (value.IsEmpty == true && calculated.TryGetValue(index, out string? formula) == true)
            {
                value = Cell.FromFormula(formula);
            }

            if (value.Style.IsDefault == true && row > table.FirstDataRow && TryGetEntry(row - 1, column, out CellEntry? above) == true)
            {
                PutCopy(row, column, new CellEntry(value.WithStyle(above.Cell.Style), null, above.StyleIndex, above.StyleFromFile));

                continue;
            }

            if (value.IsEmpty == false)
            {
                this[row, column] = value;
            }
        }

        return Result.Success();
    }

    /// <summary>
    /// Takes a table away and keeps its cells, as Excel's Convert to Range does: the formulas that
    /// refer to it, on every sheet and in defined names, get the cells instead
    /// (<c>Sales[Amount]</c> becomes <c>Data!$B$2:$B$9</c>, <c>[@Amount]</c> becomes <c>Data!$B2</c>).
    /// Works for the file's own tables too.
    /// </summary>
    /// <param name="name">The table's name.</param>
    /// <returns>NotFound when the sheet has no such table; Invalid when a pivot table or a slicer uses it.</returns>
    public Result RemoveTable(string name)
    {
        if (FindTable(name).IsFailure(out string? error, out ResultStatus status, out TableDefinition? table) == true)
        {
            return Result.Failure(error, status);
        }

        LoadedPivots loaded = Workbook.Pivots.Loaded;
        Workbook.TableList.TryFind(table.Name, out CreatedTable? created);

        if (Workbook.Pivots.UsesTable(table.Name) == true || loaded.Caches.Any(cache => string.Equals(cache.Source, table.Name, StringComparison.OrdinalIgnoreCase) == true) == true)
        {
            return Result.Invalid($"A pivot table is made from the table '{table.Name}'. Change its source first.");
        }

        if (created is null && loaded.TableParts.TryGetValue(table.Name, out FileTablePart? sliced) == true && loaded.SlicedTableIds.Contains(sliced.Id) == true)
        {
            return Result.Invalid($"A slicer filters the table '{table.Name}'. Remove the slicer in Excel first.");
        }

        foreach (Worksheet sheet in Workbook.Sheets)
        {
            sheet.ConvertTableReferences(table);
        }

        for (int index = 0; index < Workbook.DefinedNames.Count; index++)
        {
            DefinedName defined = Workbook.DefinedNames[index];
            string formula = StructuredReferences.ToRanges(defined.Formula, table, this, -1, -1);

            if (ReferenceEquals(formula, defined.Formula) == false)
            {
                Workbook.DefinedNames[index] = defined with { Formula = formula };
            }
        }

        if (created is not null)
        {
            Workbook.TableList.Remove(created);
        }
        else if (loaded.TableParts.Remove(table.Name, out FileTablePart? part) == true)
        {
            Workbook.RemovedTables.Add((this, part, table));
            Workbook.EditedTables.Remove(table.Name);
        }

        CopiedTables.RemoveAll(copied => string.Equals(copied.Name, table.Name, StringComparison.OrdinalIgnoreCase) == true);
        loaded.TableDefinitions.Remove(table.Name);
        loaded.Tables.Remove(table.Name);
        Workbook.EverythingChanged = true;
        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>The formulas of this sheet with the structured references to a table taken away written as cells.</summary>
    private void ConvertTableReferences(TableDefinition table)
    {
        ChangeFormulas((formula, row, column) => StructuredReferences.ToRanges(formula, table, this, row, column));
    }

    /// <summary>Writes the sheet's formulas anew where <paramref name="change"/>, given a formula and its cell, answers with another string.</summary>
    internal void ChangeFormulas(Func<string, int, int, string> change)
    {
        bool anyChanged = false;

        foreach ((int row, RowEntry entry) in rows)
        {
            foreach ((int column, CellEntry cell) in entry.Cells.ToList())
            {
                if (cell.Cell.Formula is not string formula)
                {
                    continue;
                }

                string converted = change(formula, row, column);

                if (ReferenceEquals(converted, formula) == false)
                {
                    entry.Cells[column] = cell with { Cell = cell.Cell.WithFormula(converted), RawXml = null };

                    Workbook.MarkChanged(this, row, column);
                    anyChanged = true;
                }
            }
        }

        // A shared formula no longer holds together where one of its cells changed.
        if (anyChanged == true)
        {
            foreach (RowEntry entry in rows.Values)
            {
                foreach ((int column, CellEntry cell) in entry.Cells.ToList())
                {
                    if (cell.Cell.Shared is not null || (cell.RawXml is not null && cell.Cell.Formula is not null))
                    {
                        entry.Cells[column] = cell with { Cell = cell.Cell.WithFormula(cell.Cell.Formula), RawXml = null };
                    }
                }
            }
        }
    }

    /// <summary>The table of this name on this sheet, the package's own or the file's.</summary>
    private Result<TableDefinition> FindTable(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        if (Workbook.Pivots.Loaded.TableDefinitions.TryGetValue(name, out TableDefinition? table) == false || ReferenceEquals(table.Sheet, this) == false)
        {
            return Result<TableDefinition>.NotFound($"The sheet '{Name}' has no table named '{name}'.");
        }

        return table;
    }

    private Result Resize(TableDefinition table, CellRange range)
    {
        LoadedPivots loaded = Workbook.Pivots.Loaded;
        Workbook.TableList.TryFind(table.Name, out CreatedTable? created);
        FileTablePart? part = null;

        if (created is null)
        {
            loaded.TableParts.TryGetValue(table.Name, out part);
        }

        if (created is null && part is null)
        {
            return Result.Invalid($"The table '{table.Name}' cannot be changed: its part in the file was not read.");
        }

        if (part is not null && part.FromQuery == true)
        {
            return Result.Invalid($"The table '{table.Name}' is filled by a query or an XML map, and only Excel can change its size.");
        }

        // The columns' names as they are now, before some of them change place.
        Workbook.TableList.Refresh();
        table = loaded.TableDefinitions[table.Name];
        CellRange old = table.Range;

        if (table.HeaderRows == 1 && range.First.Row != old.First.Row)
        {
            return Result.Invalid($"The heading row of the table '{table.Name}' is row {old.First.Row} and stays there; the new range {range} starts in row {range.First.Row}.");
        }

        if (range.First.Column > old.Last.Column || range.Last.Column < old.First.Column || range.First.Row > old.Last.Row || range.Last.Row < old.First.Row)
        {
            return Result.Invalid($"The new range {range} of the table '{table.Name}' does not overlap its range {old}.");
        }

        if (range.Last.Row - range.First.Row + 1 - table.HeaderRows - table.TotalsRows < 1)
        {
            return Result.Invalid($"The table '{table.Name}' at {range} has no row of data. A table needs one row under its headings.");
        }

        bool columnsChange = range.First.Column != old.First.Column || range.Last.Column != old.Last.Column;

        if (part is not null && columnsChange == true && loaded.SlicedTableIds.Contains(part.Id) == true)
        {
            return Result.Invalid($"A slicer filters the table '{table.Name}', so its columns cannot change here. Remove the slicer in Excel first.");
        }

        foreach (TableDefinition other in loaded.TableDefinitions.Values.Where(other => ReferenceEquals(other.Sheet, this) == true && ReferenceEquals(other, table) == false))
        {
            if (Overlaps(other.Range, range) == true)
            {
                return Result.Conflict($"The table '{table.Name}' would cover {range}, which overlaps the table '{other.Name}' at {other.Range}.");
            }
        }

        foreach (PivotGrid grid in Workbook.Pivots.Grids.Where(grid => ReferenceEquals(grid.Sheet, this) == true))
        {
            if (Overlaps(grid.Location, range) == true)
            {
                return Result.Conflict($"The table '{table.Name}' would cover {range}, which overlaps the pivot table '{grid.Name}' at {grid.Location}.");
            }
        }

        int totalsRow = range.Last.Row;

        if (table.TotalsRows == 1 && totalsRow != old.Last.Row)
        {
            for (int column = range.First.Column; column <= range.Last.Column; column++)
            {
                if (TryGetEntry(totalsRow, column, out CellEntry? entry) == true && (entry.Cell.Value.IsEmpty == false || entry.Cell.Formula is not null))
                {
                    return Result.Conflict($"The totals row of the table '{table.Name}' moves to row {totalsRow}, but cell {new CellAddress(totalsRow, column)} (row {totalsRow}, column {column}) is not empty.");
                }
            }

            MoveTotalsRow(old, range);
        }

        List<string> columns = TableRegistry.HeadingsAt(this, range.First.Row, range.First.Column, range.Last.Column - range.First.Column + 1, table.HeaderRows == 1);

        if (table.HeaderRows == 1)
        {
            TableRegistry.WriteHeadingCells(this, range.First.Row, range.First.Column, columns);
        }

        if (created is not null)
        {
            Dictionary<string, TotalsFunction> functions = new(StringComparer.OrdinalIgnoreCase);

            for (int index = 0; index < created.Columns.Count; index++)
            {
                functions.TryAdd(created.Columns[index], created.Functions[index]);
            }

            created.Range = range;
            created.Columns = columns;
            created.Functions = [.. columns.Select(column => functions.GetValueOrDefault(column, TotalsFunction.None))];
            Workbook.TableList.Register(created);
        }
        else
        {
            loaded.TableDefinitions[table.Name] = table with { Range = range, Columns = columns, HeadingCells = null };

            Workbook.TableList.RememberHeadings(table.Name);

            loaded.Tables[table.Name] = (Name, range);
            Workbook.EditedTables.Add(table.Name);
        }

        Workbook.EverythingChanged = true;
        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>The cells of the totals row, in the columns the table keeps, moved to the new range's last row.</summary>
    private void MoveTotalsRow(CellRange old, CellRange range)
    {
        int first = Math.Max(old.First.Column, range.First.Column);
        int last = Math.Min(old.Last.Column, range.Last.Column);

        for (int column = first; column <= last; column++)
        {
            if (TryGetEntry(old.Last.Row, column, out CellEntry? entry) == true)
            {
                Clear(old.Last.Row, column);
                PutCopy(range.Last.Row, column, entry with { RawXml = null });
            }
        }
    }

    private static bool Overlaps(CellRange left, CellRange right)
    {
        return left.First.Row <= right.Last.Row && right.First.Row <= left.Last.Row && left.First.Column <= right.Last.Column && right.First.Column <= left.Last.Column;
    }
}
