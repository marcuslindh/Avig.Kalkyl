using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl;

/// <content>Inserting and deleting rows and columns.</content>
public sealed partial class Worksheet
{
    /// <summary>
    /// Inserts empty rows, as Excel's Insert does: the rows from <paramref name="row"/> down move
    /// down, with their cells, heights and groups. Formulas on every sheet, defined names, tables,
    /// conditional formats, links, sparklines, notes and the print settings follow the cells they
    /// point to, and an area the new rows fall inside grows. Recalculate afterwards.
    /// </summary>
    /// <param name="row">Where the new rows go, 0-based.</param>
    /// <param name="count">How many, 1 or more.</param>
    /// <returns>
    /// Success; Invalid when cells would be pushed off the bottom of the sheet, or the sheet has
    /// something that cannot be moved yet (see <see cref="DeleteRows"/>).
    /// </returns>
    public Result InsertRows(int row, int count = 1)
    {
        return Change(new FormulaMover.Change(Name, true, row, count), nameof(row));
    }

    /// <summary>
    /// Deletes rows, as Excel's Delete does: their cells go and the rows below move up. Formulas
    /// that pointed to a deleted cell become #REF!, and an area loses the deleted rows. Recalculate
    /// afterwards.
    /// </summary>
    /// <param name="row">The first row to delete, 0-based.</param>
    /// <param name="count">How many, 1 or more.</param>
    /// <returns>
    /// Success; Invalid when the rows would take a table's heading row or all its data, or the sheet
    /// holds what Avig.Kalkyl cannot move yet: pictures, charts and shapes, a pivot table or its
    /// data, a chart's data, and from an opened file merged cells, conditional formats, data
    /// validation, links, notes, tables or legacy array formulas on the sheet.
    /// </returns>
    public Result DeleteRows(int row, int count = 1)
    {
        return Change(new FormulaMover.Change(Name, true, row, -count), nameof(row));
    }

    /// <summary>Inserts empty columns, as <see cref="InsertRows"/> does rows.</summary>
    /// <param name="column">Where the new columns go, 0-based.</param>
    /// <param name="count">How many, 1 or more.</param>
    /// <returns>As <see cref="InsertRows"/>.</returns>
    public Result InsertColumns(int column, int count = 1)
    {
        return Change(new FormulaMover.Change(Name, false, column, count), nameof(column));
    }

    /// <summary>Deletes columns, as <see cref="DeleteRows"/> does rows.</summary>
    /// <param name="column">The first column to delete, 0-based.</param>
    /// <param name="count">How many, 1 or more.</param>
    /// <returns>As <see cref="DeleteRows"/>.</returns>
    public Result DeleteColumns(int column, int count = 1)
    {
        return Change(new FormulaMover.Change(Name, false, column, -count), nameof(column));
    }

    private Result Change(FormulaMover.Change change, string parameter)
    {
        int count = Math.Abs(change.Count);
        ArgumentOutOfRangeException.ThrowIfNegative(change.At, parameter);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(change.At, change.Limit, parameter);
        ArgumentOutOfRangeException.ThrowIfLessThan(count, 1, nameof(count));
        ArgumentOutOfRangeException.ThrowIfGreaterThan((long)change.At + count, change.Limit, nameof(count));
        string what = "columns";

        if (change.Rows == true)
        {
            what = "rows";
        }

        if (Blocker() is { Length: > 0 } blocker)
        {
            return Result.Invalid($"The {what} of '{Name}' cannot be inserted or deleted: {blocker}.");
        }

        if (change.Count > 0 && HasCellsFrom(change.Rows, change.Limit - count) == true)
        {
            return Result.Invalid($"Inserting {count} {what} in '{Name}' would push cells off the sheet; Excel refuses it too. Clear the last {count} {what} first.");
        }

        foreach (CreatedTable table in Workbook.TableList.Created.Where(table => ReferenceEquals(table.Sheet, this) == true))
        {
            if (change.Count < 0 && (FormulaMover.TryMoveRange(table.Range, change, out CellRange moved) == false || (change.Rows == true && table.HeaderRows == 1 && FormulaMover.TryMoveIndex(table.Range.First.Row, change, out _) == false) || moved.Last.Row - moved.First.Row + 1 - table.HeaderRows - table.TotalsRows < 1))
            {
                return Result.Invalid($"Deleting these {what} would take the heading row or all the data of the table '{table.Definition.Name}'.");
            }
        }

        foreach ((string tableName, TableDefinition table) in FileTables())
        {
            bool inside = change.Rows == false && ((change.Count > 0 && change.At > table.Range.First.Column && change.At <= table.Range.Last.Column) || (change.Count < 0 && change.At <= table.Range.Last.Column && change.At + count - 1 >= table.Range.First.Column));

            if (inside == true)
            {
                return Result.Invalid($"The columns of the table '{tableName}' from the file cannot be inserted or deleted yet; only columns outside it.");
            }

            if (change.Count < 0 && (FormulaMover.TryMoveRange(table.Range, change, out CellRange moved) == false || (change.Rows == true && table.HeaderRows == 1 && FormulaMover.TryMoveIndex(table.Range.First.Row, change, out _) == false) || moved.Last.Row - moved.First.Row + 1 - table.HeaderRows - table.TotalsRows < 1))
            {
                return Result.Invalid($"Deleting these {what} would take the heading row or all the data of the table '{tableName}'.");
            }
        }

        if (MovesDrawingAway(change) is { Length: > 0 } drawing)
        {
            return Result.Invalid(drawing);
        }

        MoveCells(change);
        Workbook.EverythingChanged = true;

        // Where a table taken away was follows its cells too, for the file's defined names that refer to it.
        for (int index = 0; index < Workbook.RemovedTables.Count; index++)
        {
            (Worksheet removedSheet, FileTablePart part, TableDefinition removed) = Workbook.RemovedTables[index];

            if (ReferenceEquals(removedSheet, this) == true && FormulaMover.TryMoveRange(removed.Range, change, out CellRange removedRange) == true)
            {
                Workbook.RemovedTables[index] = (removedSheet, part, removed with { Range = removedRange });
            }
        }

        foreach ((string tableName, TableDefinition table) in FileTables())
        {
            FormulaMover.TryMoveRange(table.Range, change, out CellRange moved);
            Workbook.Pivots.Loaded.TableDefinitions[tableName] = table with { Range = moved };

            if (Workbook.Pivots.Loaded.Tables.ContainsKey(tableName) == true)
            {
                Workbook.Pivots.Loaded.Tables[tableName] = (Name, moved);
            }
        }

        for (int index = LoadedComments.Count - 1; index >= 0; index--)
        {
            if (FormulaMover.TryMoveCell(LoadedComments[index].Cell, change, out CellAddress commentCell) == false)
            {
                LoadedComments.RemoveAt(index);
            }
            else
            {
                LoadedComments[index] = LoadedComments[index] with { Cell = commentCell };
            }
        }

        for (int index = LoadedNotes.Count - 1; index >= 0; index--)
        {
            if (FormulaMover.TryMoveCell(LoadedNotes[index].Cell, change, out CellAddress noteCell) == false)
            {
                LoadedNotes.RemoveAt(index);
            }
            else
            {
                LoadedNotes[index] = LoadedNotes[index] with { Cell = noteCell };
            }
        }

        foreach (Worksheet sheet in Workbook.Sheets)
        {
            sheet.MoveFormulas(change);
            sheet.extras.Move(change, sheet.Name, ReferenceEquals(sheet, this));

            if (sheet.pageSetup is not null && ReferenceEquals(sheet, this) == true)
            {
                sheet.pageSetup = MovePageSetup(sheet.pageSetup, change);
                sheet.PageSetupChanged = true;
            }
        }

        for (int index = 0; index < Workbook.DefinedNames.Count; index++)
        {
            DefinedName name = Workbook.DefinedNames[index];
            string? scope = null;

            if (name.Scope >= 0 && name.Scope < Workbook.Sheets.Count)
            {
                scope = Workbook.Sheets[name.Scope].Name;
            }

            Workbook.DefinedNames[index] = name with { Formula = FormulaMover.Move(name.Formula, scope, change) };
        }

        foreach (CreatedTable table in Workbook.TableList.Created.Where(table => ReferenceEquals(table.Sheet, this) == true))
        {
            FormulaMover.TryMoveRange(table.Range, change, out CellRange moved);
            table.Range = moved;

            if (change.Rows == false)
            {
                table.Columns = TableRegistry.HeadingsOf(table, moved);
            }

            Workbook.TableList.Register(table);
        }

        // Columns put into a table get their headings at once, as in Excel, and not when the workbook is saved.
        if (change.Rows == false && change.Count > 0)
        {
            Workbook.TableList.Refresh();
        }

        if (change.Rows == false)
        {
            columns.Move(change);
            ColumnsChanged = true;
        }

        OutlineChanged = true;

        MoveFilter(change);

        // The filter of the file moves with its cells; one made here covers the sheet when it is saved.
        if (FileFilterRange is CellRange filtered)
        {
            if (FormulaMover.TryMoveRange(filtered, change, out CellRange movedFilter) == true)
            {
                FileFilterRange = movedFilter;
            }
            else
            {
                FileFilterRange = null;
                autoFilter = false;
                FilterChanged = true;
            }
        }
        else if (autoFilter == true)
        {
            FilterChanged = true;
        }

        if (merges.Move(change) == true)
        {
            MergesChanged = true;
        }

        Workbook.StructureChanges.Add((this, change));
        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>The tables of the opened file on this sheet (the package's own are in TableList).</summary>
    private List<(string Name, TableDefinition Table)> FileTables()
    {
        HashSet<string> created = new(Workbook.TableList.Created.Select(table => table.Definition.Name), StringComparer.OrdinalIgnoreCase);

        return [.. Workbook.Pivots.Loaded.TableDefinitions.Where(pair => ReferenceEquals(pair.Value.Sheet, this) == true && created.Contains(pair.Key) == false).Select(pair => (pair.Key, pair.Value))];
    }

    /// <summary>Why a picture, chart or shape added to the sheet would lose every cell it is drawn over; empty when none would.</summary>
    private string MovesDrawingAway(FormulaMover.Change change)
    {
        if (change.Count > 0)
        {
            return string.Empty;
        }

        foreach (DrawingItem item in extras.Drawings)
        {
            if (item.Anchor.Absolute is null && FormulaMover.TryMoveRange(item.Anchor.Area ?? new CellRange(item.Anchor.From, item.Anchor.From), change, out _) == false)
            {
                return $"Deleting these cells would take every cell the drawing at {item.Anchor.From} is over; move or remove it first.";
            }
        }

        return string.Empty;
    }

    /// <summary>Whether any row (or column) from <paramref name="first"/> on has a cell.</summary>
    private bool HasCellsFrom(bool byRows, int first)
    {
        foreach ((int row, RowEntry entry) in rows)
        {
            if (byRows == true && row >= first && entry.Cells.Count > 0)
            {
                return true;
            }

            if (byRows == false && entry.Cells.Count > 0 && entry.Cells.LastColumn >= first)
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>The cells, their row settings, spills and array formulas, moved; cells that are deleted go.</summary>
    private void MoveCells(FormulaMover.Change change)
    {
        RowTable moved = new();
        int newRowCount = 0;

        foreach ((int row, RowEntry entry) in rows)
        {
            int newRow = row;

            if (change.Rows == true && FormulaMover.TryMoveIndex(row, change, out newRow) == false)
            {
                continue;
            }

            RowEntry newEntry = new(new CellRow()) { Attributes = entry.Attributes };

            foreach ((int column, CellEntry cell) in entry.Cells)
            {
                int newColumn = column;

                if (change.Rows == false && FormulaMover.TryMoveIndex(column, change, out newColumn) == false)
                {
                    continue;
                }

                CellEntry placed = cell;

                if (cell.SpillAnchor is (int anchorRow, int anchorColumn))
                {
                    if (FormulaMover.TryMoveCell(new CellAddress(anchorRow, anchorColumn), change, out CellAddress anchor) == false)
                    {
                        continue;
                    }

                    placed = placed with { SpillAnchor = (anchor.Row, anchor.Column) };
                }

                // The cell's XML from the file names its old position; it is written again.
                if (placed.RawXml is not null && (newRow != row || newColumn != column))
                {
                    placed = placed with { RawXml = null };
                }

                newEntry.Cells[newColumn] = placed;
            }

            if (newEntry.Cells.Count > 0 || newEntry.Attributes.Count > 0)
            {
                moved.Add(newRow, newEntry);
                newRowCount = newRow + 1;
            }
        }

        rows = moved;
        rowCount = newRowCount;
        columnCount = -1;

        List<KeyValuePair<(int Row, int Column), (int LastRow, int LastColumn)>> oldSpills = [.. spills];
        spills.Clear();

        foreach (((int row, int column), (int lastRow, int lastColumn)) in oldSpills)
        {
            if (FormulaMover.TryMoveCell(new CellAddress(row, column), change, out CellAddress anchor) == true
                && FormulaMover.TryMoveCell(new CellAddress(lastRow, lastColumn), change, out CellAddress end) == true)
            {
                spills[(anchor.Row, anchor.Column)] = (end.Row, end.Column);
            }
        }

        List<(int Row, int Column)> oldArrays = [.. arrayFormulas];
        arrayFormulas.Clear();

        foreach ((int row, int column) in oldArrays)
        {
            if (FormulaMover.TryMoveCell(new CellAddress(row, column), change, out CellAddress cell) == true)
            {
                arrayFormulas.Add((cell.Row, cell.Column));
            }
        }
    }

    /// <summary>
    /// The formulas of this sheet after the change. A changed formula is written again from its
    /// text; so is every cell of a shared formula on a sheet where one changed, as the group no
    /// longer holds together. Every formula cell is marked for recalculation.
    /// </summary>
    private void MoveFormulas(FormulaMover.Change change)
    {
        bool anyChanged = false;
        List<(int Row, int Column, CellEntry Entry)> formulas = [];

        foreach ((int row, RowEntry entry) in rows)
        {
            foreach ((int column, CellEntry cell) in entry.Cells)
            {
                if (cell.Cell.Formula is not null)
                {
                    formulas.Add((row, column, cell));
                }
            }
        }

        foreach ((int row, int column, CellEntry entry) in formulas)
        {
            string formula = entry.Cell.Formula!;
            string movedFormula = FormulaMover.Move(formula, Name, change);

            if (ReferenceEquals(movedFormula, formula) == false)
            {
                anyChanged = true;
                rows.TryGetValue(row, out RowEntry? rowEntry);
                rowEntry!.Cells[column] = entry with { Cell = Cell.Create(entry.Cell.Value, movedFormula, entry.Cell.Style, entry.Cell.Dynamic), RawXml = null };
            }

            Workbook.MarkChanged(this, row, column);
        }

        if (anyChanged == false)
        {
            return;
        }

        foreach ((int row, RowEntry entry) in rows)
        {
            foreach ((int column, CellEntry cell) in entry.Cells.ToList())
            {
                if (cell.Cell.Shared is not null || (cell.RawXml is not null && cell.Cell.Formula is not null))
                {
                    entry.Cells[column] = cell with { Cell = Cell.Create(cell.Cell.Value, cell.Cell.Formula, cell.Cell.Style, cell.Cell.Dynamic), RawXml = null };
                }
            }
        }
    }

    private static PageSetup MovePageSetup(PageSetup setup, FormulaMover.Change change)
    {
        string? area = setup.PrintArea;

        if (area is not null && CellRange.TryParse(area.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange range) == true)
        {
            area = null;

            if (FormulaMover.TryMoveRange(range, change, out CellRange moved) == true)
            {
                area = moved.ToString();
            }
        }

        string? repeatRows = setup.RepeatRows;
        string? repeatColumns = setup.RepeatColumns;
        IReadOnlyList<int> breaks = setup.ColumnBreaks;

        if (change.Rows == true)
        {
            breaks = setup.RowBreaks;
        }

        List<int> movedBreaks = [];

        foreach (int position in breaks)
        {
            if (FormulaMover.TryMoveIndex(position, change, out int moved) == true && moved > 0)
            {
                movedBreaks.Add(moved);
            }
        }

        if (change.Rows == true && repeatRows is not null)
        {
            repeatRows = MoveSpan(repeatRows, change, text => int.Parse(text, System.Globalization.CultureInfo.InvariantCulture) - 1, index => SheetXml.Text(index + 1));
        }

        if (change.Rows == false && repeatColumns is not null)
        {
            repeatColumns = MoveSpan(repeatColumns, change, ColumnOf, CellAddress.ColumnName);
        }

        PageSetup result = setup with { PrintArea = area, RepeatRows = repeatRows, RepeatColumns = repeatColumns };

        if (change.Rows == true)
        {
            return result with { RowBreaks = movedBreaks };
        }

        return result with { ColumnBreaks = movedBreaks };
    }

    private static int ColumnOf(string letters)
    {
        int column = 0;

        if (CellAddress.TryParse(letters + "1", out CellAddress cell) == true)
        {
            column = cell.Column;
        }

        return column;
    }

    private static string? MoveSpan(string span, FormulaMover.Change change, Func<string, int> parse, Func<int, string> format)
    {
        string[] parts = span.Replace("$", string.Empty, StringComparison.Ordinal).Split(':');
        string? result = null;

        if (FormulaMover.TryMoveSpan(parse(parts[0]), parse(parts[1]), change, out int first, out int last) == true)
        {
            result = format(first) + ":" + format(last);
        }

        return result;
    }

    /// <summary>What on this sheet, or pointing to it, cannot follow the change yet; empty when nothing.</summary>
    private string Blocker()
    {
        // What the file has is moved by the name of its sheet, so with two of one name the wrong things would move.
        if (Workbook.Sheets.Count(sheet => string.Equals(sheet.Name, Name, StringComparison.OrdinalIgnoreCase)) > 1)
        {
            return "the file is damaged and has two sheets with that name";
        }

        foreach (Worksheet sheet in Workbook.Sheets)
        {
            foreach (DrawingItem item in sheet.extras.Drawings.Where(item => item.Chart is not null))
            {
                if (item.Chart!.Series.Any(series => SeriesOn(series.Values, sheet) == true || (series.Categories is SheetReference categories && SeriesOn(categories, sheet) == true)) == true)
                {
                    return $"a chart on '{sheet.Name}' shows its data, and chart data is not moved yet";
                }
            }
        }

        bool pivots = Workbook.Pivots.Created.Any(pivot => ReferenceEquals(pivot.Sheet, this) || ReferenceEquals(pivot.Source.Sheet, this))
            || Workbook.Pivots.Loaded.Grids.Any(grid => ReferenceEquals(grid.Sheet, this))
            || Workbook.Pivots.Loaded.Caches.Any(cache => cache.Source.StartsWith(FormulaLexer.QuoteSheet(Name) + "!", StringComparison.OrdinalIgnoreCase) == true || cache.Source.StartsWith(Name + "!", StringComparison.OrdinalIgnoreCase) == true);

        if (pivots == true)
        {
            return "it holds a pivot table or the data of one";
        }

        if (Workbook.Package is not byte[] package)
        {
            return string.Empty;
        }

        using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);

        if (Source is null || XmlParts.TryFindEntry(archive, Source.Path, out ZipArchiveEntry? sheetEntry) == false)
        {
            return string.Empty;
        }

        using Stream stream = sheetEntry.Open();
        using XmlReader xml = XmlParts.CreateReader(stream);
        xml.MoveToContent();

        while (xml.Read() == true)
        {
            if (xml.NodeType != XmlNodeType.Element || xml.Depth != 1)
            {
                continue;
            }

            // A drawing of the file that pictures are added to is written again from the new anchors, and its own would not move.
            string? reason = null;

            if (xml.LocalName == "drawing" && extras.Drawings.Count > 0)
            {
                reason = "pictures, charts or shapes were added to its drawing from the file, which is not moved then";
            }

            if (reason is null && xml.LocalName == "extLst")
            {
                string extensions = xml.ReadOuterXml();

                if (SlicerPattern().IsMatch(extensions) == true)
                {
                    return "it has slicers from the file";
                }

                continue;
            }

            if (reason is not null)
            {
                return reason;
            }
        }

        foreach (RowEntry row in rows.Values)
        {
            foreach (CellEntry cell in row.Cells.Values)
            {
                if (cell.RawXml is not null && cell.RawXml.Contains("t=\"array\"", StringComparison.Ordinal) == true && cell.Cell.Dynamic == false)
                {
                    return "it has legacy array formulas (entered with Ctrl+Shift+Enter) from the file";
                }
            }
        }

        return string.Empty;
    }

    private bool SeriesOn(SheetReference reference, Worksheet chartSheet)
    {
        string sheet = reference.Sheet ?? chartSheet.Name;

        return string.Equals(sheet, Name, StringComparison.OrdinalIgnoreCase);
    }

    [GeneratedRegex("slicerList")]
    private static partial Regex SlicerPattern();
}