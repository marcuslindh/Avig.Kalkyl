using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Internal;

/// <summary>A table added with <see cref="Worksheet.AddTable(Table, CellRange)"/>: where it is and the headings it has now.</summary>
internal sealed class CreatedTable
{
    public CreatedTable(Table definition, Worksheet sheet, CellRange range, int id, List<string> columns, TotalsFunction[] functions)
    {
        Functions = functions;
        Definition = definition;
        Sheet = sheet;
        Range = range;
        Id = id;
        Columns = columns;
    }

    public Table Definition { get; }

    public Worksheet Sheet { get; }

    /// <summary>Every cell of the table, the heading and totals rows included.</summary>
    public CellRange Range { get; set; }

    /// <summary>The table's id, unique in the workbook.</summary>
    public int Id { get; }

    public List<string> Columns { get; set; }

    /// <summary>The functions of the totals row, by column.</summary>
    public TotalsFunction[] Functions { get; set; }

    /// <summary>The rows and columns of the data, which the filter buttons cover with the heading row.</summary>
    public CellRange FilterRange => new(Range.First, new CellAddress(Range.Last.Row - TotalsRows, Range.Last.Column));

    public int HeaderRows => Rows(Definition.HeaderRow);

    public int TotalsRows => Rows(Definition.HasTotalsRow);

    private static int Rows(bool shown)
    {
        if (shown == true)
        {
            return 1;
        }

        return 0;
    }
}

/// <summary>
/// The tables added to a workbook. Each is also a <see cref="TableDefinition"/> next to the file's
/// own, so structured references, pivot table sources and <see cref="Workbook.Tables"/> see it at once.
/// </summary>
internal sealed class TableRegistry
{
    private readonly Workbook book;
    private readonly List<CreatedTable> created = [];

    public TableRegistry(Workbook book)
    {
        this.book = book;
    }

    public IReadOnlyList<CreatedTable> Created => created;

    /// <summary>The table added with this name, if one was.</summary>
    public bool TryFind(string name, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out CreatedTable? table)
    {
        table = created.Find(candidate => string.Equals(candidate.Definition.Name, name, StringComparison.OrdinalIgnoreCase) == true);

        return table is not null;
    }

    /// <summary>A table taken away (RemoveTable): it is no longer written.</summary>
    public void Remove(CreatedTable table)
    {
        created.Remove(table);
    }

    public Result Add(Worksheet sheet, Table table, CellRange range)
    {
        LoadedPivots loaded = book.Pivots.Loaded;

        if (loaded.TableDefinitions.ContainsKey(table.Name) == true)
        {
            return Result.Conflict($"The workbook already has a table named '{table.Name}'. Excel compares table names without regard to case.");
        }

        if (book.DefinedNames.Exists(name => string.Equals(name.Name, table.Name, StringComparison.OrdinalIgnoreCase) == true) == true)
        {
            return Result.Conflict($"The workbook has a defined name '{table.Name}'; a table cannot have the same name.");
        }

        int headerRows = 0;

        if (table.HeaderRow == true)
        {
            headerRows = 1;
        }

        if (range.Last.Row - range.First.Row + 1 - headerRows < 1)
        {
            return Result.Invalid($"The table '{table.Name}' at {range} has no row of data. A table needs one row under its headings.");
        }

        int columnCount = range.Last.Column - range.First.Column + 1;
        CellRange whole = range;

        if (table.HasTotalsRow == true)
        {
            if (range.Last.Row + 1 >= CellAddress.MaxRows)
            {
                return Result.Invalid($"The totals row of the table '{table.Name}' would be under the last row of the sheet.");
            }

            whole = new CellRange(range.First, new CellAddress(range.Last.Row + 1, range.Last.Column));

            for (int column = range.First.Column; column <= range.Last.Column; column++)
            {
                if (sheet.TryGetEntry(whole.Last.Row, column, out CellEntry? entry) == true && (entry.Cell.Value.IsEmpty == false || entry.Cell.Formula is not null))
                {
                    return Result.Conflict($"The totals row of the table '{table.Name}' goes in row {whole.Last.Row + 1}, under its data, but cell {new CellAddress(whole.Last.Row, column)} (row {whole.Last.Row}, column {column}) is not empty.");
                }
            }
        }

        if (sheet.AutoFilter == true)
        {
            return Result.Conflict($"The sheet '{sheet.Name}' has filter buttons over all its cells (Worksheet.AutoFilter). A table has its own; turn the sheet's off first.");
        }

        foreach (TableDefinition other in loaded.TableDefinitions.Values.Where(other => ReferenceEquals(other.Sheet, sheet) == true))
        {
            if (Overlaps(other.Range, whole) == true)
            {
                return Result.Conflict($"The table '{table.Name}' would cover {whole}, which overlaps the table '{other.Name}' at {other.Range}.");
            }
        }

        foreach (PivotGrid grid in book.Pivots.Grids.Where(grid => ReferenceEquals(grid.Sheet, sheet) == true))
        {
            if (Overlaps(grid.Location, whole) == true)
            {
                return Result.Conflict($"The table '{table.Name}' would cover {whole}, which overlaps the pivot table '{grid.Name}' at {grid.Location}.");
            }
        }

        TotalsFunction[] functions = new TotalsFunction[columnCount];

        if (table.HeaderRow == true)
        {
            for (int column = range.First.Column; column <= range.Last.Column; column++)
            {
                if (sheet.TryGetEntry(range.First.Row, column, out CellEntry? entry) == true && entry.Cell.Formula is not null)
                {
                    return Result.Invalid($"The heading of the table '{table.Name}' in cell {new CellAddress(range.First.Row, column)} (row {range.First.Row}, column {column}) is a formula. Excel's table headings are text.");
                }
            }
        }

        List<string> columns = Headings(sheet, range.First.Row, range.First.Column, columnCount, table.HeaderRow);

        foreach ((string heading, TotalsFunction function) in table.Totals)
        {
            if (Enum.IsDefined(function) == false)
            {
                throw new ArgumentOutOfRangeException(nameof(table), function, $"Not a totals function, for the column '{heading}'.");
            }

            int index = columns.FindIndex(column => string.Equals(column, heading, StringComparison.OrdinalIgnoreCase) == true);

            if (index < 0)
            {
                return Result.NotFound($"The table '{table.Name}' has no column headed '{heading}' for its totals row. Its headings are {string.Join(", ", columns.Select(column => "'" + column + "'"))}.");
            }

            functions[index] = function;
        }

        int id = Math.Max(loaded.MaxTableId, created.Select(other => other.Id).DefaultIfEmpty(0).Max()) + 1;
        CreatedTable added = new(table, sheet, whole, id, columns, functions);
        created.Add(added);
        WriteHeadings(added);
        WriteTotals(added);
        Register(added);

        return Result.Success();
    }

    /// <summary>
    /// Reads the headings again from the heading cells, as they may have changed since the table
    /// was added, and writes them back as text the way Excel keeps them: unique, and ColumnN for
    /// an empty one.
    /// </summary>
    public void Refresh()
    {
        foreach (CreatedTable table in created)
        {
            if (table.Definition.HeaderRow == true)
            {
                List<string> before = table.Columns;
                table.Columns = Headings(table.Sheet, table.Range.First.Row, table.Range.First.Column, table.Range.Last.Column - table.Range.First.Column + 1, true);
                WriteHeadings(table);
                Register(table);
                RenameInFormulas(book.Pivots.Loaded.TableDefinitions[table.Definition.Name], before, table.Columns);
            }
        }

        RefreshFileTables();
    }

    /// <summary>Remembers what the heading cells of the file's tables say, so that <see cref="Refresh"/> sees which are changed.</summary>
    public void RememberHeadings()
    {
        LoadedPivots loaded = book.Pivots.Loaded;

        foreach (TableDefinition table in loaded.TableDefinitions.Values.Where(table => table.HeaderRows == 1).ToList())
        {
            loaded.TableDefinitions[table.Name] = table with { HeadingCells = HeadingCells(table) };
        }
    }

    /// <summary>As <see cref="RememberHeadings()"/>, for one table.</summary>
    public void RememberHeadings(string name)
    {
        if (book.Pivots.Loaded.TableDefinitions.TryGetValue(name, out TableDefinition? table) == true && table.HeaderRows == 1)
        {
            book.Pivots.Loaded.TableDefinitions[name] = table with { HeadingCells = HeadingCells(table) };
        }
    }

    /// <summary>
    /// The columns of the file's tables whose heading cell was changed get the new name, in the table part and
    /// in the formulas, as in Excel: a file where the two differ is one Excel repairs.
    /// </summary>
    private void RefreshFileTables()
    {
        LoadedPivots loaded = book.Pivots.Loaded;

        foreach (TableDefinition table in loaded.TableDefinitions.Values.Where(table => table.HeadingCells is not null).ToList())
        {
            List<string> cells = HeadingCells(table);

            if (cells.SequenceEqual(table.HeadingCells!, StringComparer.Ordinal) == true)
            {
                continue;
            }

            List<string> columns = [.. table.Columns];
            HashSet<string> taken = new(StringComparer.OrdinalIgnoreCase);
            List<int> changed = [];

            for (int index = 0; index < columns.Count && index < cells.Count; index++)
            {
                if (index < table.HeadingCells!.Count && string.Equals(cells[index], table.HeadingCells[index], StringComparison.Ordinal) == true)
                {
                    taken.Add(columns[index]);
                }
                else
                {
                    changed.Add(index);
                }
            }

            foreach (int index in changed)
            {
                string text = cells[index].Trim();

                if (text.Length == 0)
                {
                    text = "Column" + SheetXml.Text(index + 1);
                }

                string unique = text;

                for (int number = 2; taken.Add(unique) == false; number++)
                {
                    unique = text + SheetXml.Text(number);
                }

                columns[index] = unique;
                WriteHeadingCells(table.Sheet, table.Range.First.Row, table.Range.First.Column + index, [unique]);
            }

            TableDefinition renamed = table with { Columns = columns };

            loaded.TableDefinitions[table.Name] = renamed with { HeadingCells = HeadingCells(renamed) };

            book.EditedTables.Add(table.Name);
            RenameInFormulas(renamed, table.Columns, columns);
        }
    }

    private static List<string> HeadingCells(TableDefinition table)
    {
        List<string> cells = [];

        for (int index = 0; index < table.Columns.Count; index++)
        {
            string text = string.Empty;

            if (table.Range.First.Column + index <= table.Range.Last.Column && table.Sheet.TryGetEntry(table.Range.First.Row, table.Range.First.Column + index, out CellEntry? entry) == true)
            {
                text = entry.Cell.Value.ToString();
            }

            cells.Add(text);
        }

        return cells;
    }

    /// <summary>Formulas on every sheet and defined names follow a column's new name.</summary>
    private void RenameInFormulas(TableDefinition table, IReadOnlyList<string> before, List<string> after)
    {
        Dictionary<string, string> names = new(StringComparer.OrdinalIgnoreCase);

        for (int index = 0; index < Math.Min(before.Count, after.Count); index++)
        {
            if (string.Equals(before[index], after[index], StringComparison.Ordinal) == false)
            {
                names.TryAdd(before[index].Trim(), after[index]);
            }
        }

        if (names.Count == 0)
        {
            return;
        }

        foreach (Worksheet sheet in book.Sheets)
        {
            sheet.ChangeFormulas((formula, row, column) => StructuredReferences.RenameColumns(formula, table, names, sheet, row, column));
        }

        for (int index = 0; index < book.DefinedNames.Count; index++)
        {
            DefinedName defined = book.DefinedNames[index];
            book.DefinedNames[index] = defined with { Formula = StructuredReferences.RenameColumns(defined.Formula, table, names, table.Sheet, -1, -1) };
        }
    }

    /// <summary>The tables on a sheet that is removed go with it.</summary>
    public void RemoveSheet(Worksheet sheet)
    {
        created.RemoveAll(table => ReferenceEquals(table.Sheet, sheet) == true);
        LoadedPivots loaded = book.Pivots.Loaded;

        foreach (TableDefinition definition in loaded.TableDefinitions.Values.Where(definition => ReferenceEquals(definition.Sheet, sheet) == true).ToList())
        {
            loaded.TableDefinitions.Remove(definition.Name);
            loaded.Tables.Remove(definition.Name);
        }
    }

    /// <summary>The cell formula of a totals function: SUBTOTAL over the column, as Excel writes it.</summary>
    internal static string TotalsFormula(string table, string column, TotalsFunction function)
    {
        int code = function switch
        {
            TotalsFunction.Average => 101,
            TotalsFunction.CountNumbers => 102,
            TotalsFunction.Count => 103,
            TotalsFunction.Max => 104,
            TotalsFunction.Min => 105,
            TotalsFunction.StandardDeviation => 107,
            TotalsFunction.Variance => 110,
            _ => 109,
        };

        return "SUBTOTAL(" + SheetXml.Text(code) + "," + table + "[" + EscapeColumn(column) + "])";
    }

    /// <summary>The totalsRowFunction attribute of a column; empty for none.</summary>
    internal static string FunctionName(TotalsFunction function)
    {
        return function switch
        {
            TotalsFunction.Sum => "sum",
            TotalsFunction.Average => "average",
            TotalsFunction.Count => "count",
            TotalsFunction.CountNumbers => "countNums",
            TotalsFunction.Max => "max",
            TotalsFunction.Min => "min",
            TotalsFunction.StandardDeviation => "stdDev",
            TotalsFunction.Variance => "var",
            _ => string.Empty,
        };
    }

    /// <summary>A column name inside the brackets of a structured reference: ' [ ] # escaped with an apostrophe.</summary>
    internal static string EscapeColumn(string column)
    {
        System.Text.StringBuilder text = new(column.Length);

        foreach (char character in column)
        {
            if (character is '\'' or '[' or ']' or '#')
            {
                text.Append('\'');
            }

            text.Append(character);
        }

        return text.ToString();
    }

    /// <summary>The headings of a table from its heading cells: unique, and ColumnN for an empty one.</summary>
    internal static List<string> HeadingsAt(Worksheet sheet, int row, int firstColumn, int count, bool fromCells)
    {
        return Headings(sheet, row, firstColumn, count, fromCells);
    }

    /// <summary>Writes headings into the heading cells, as text, where a cell does not already hold that text.</summary>
    internal static void WriteHeadingCells(Worksheet sheet, int row, int firstColumn, IReadOnlyList<string> columns)
    {
        for (int index = 0; index < columns.Count; index++)
        {
            int column = firstColumn + index;
            Cell current = sheet[row, column];

            if (current.Value.TryGetText(out string? text) == false || string.Equals(text, columns[index], StringComparison.Ordinal) == false)
            {
                sheet.SetValue(row, column, CellValue.Text(columns[index]));
            }
        }
    }

    private static List<string> Headings(Worksheet sheet, int row, int firstColumn, int count, bool fromCells)
    {
        List<string> headings = [];
        HashSet<string> taken = new(StringComparer.OrdinalIgnoreCase);

        for (int index = 0; index < count; index++)
        {
            string text = string.Empty;

            if (fromCells == true && sheet.TryGetEntry(row, firstColumn + index, out CellEntry? entry) == true)
            {
                text = entry.Cell.Value.ToString().Trim();
            }

            string unique = text;
            int number = 2;

            while (text.Length > 0 && taken.Add(unique) == false)
            {
                unique = text + SheetXml.Text(number);
                number++;
            }

            headings.Add(unique);
        }

        // The empty ones last: one that is put in must not take the name of a column that is there.
        for (int index = 0; index < count; index++)
        {
            if (headings[index].Length > 0)
            {
                continue;
            }

            string name = "Column" + SheetXml.Text(index + 1);

            for (int number = 1; taken.Add(name) == false; number++)
            {
                name = "Column" + SheetXml.Text(number);
            }

            headings[index] = name;
        }

        return headings;
    }

    private static void WriteHeadings(CreatedTable table)
    {
        if (table.Definition.HeaderRow == false)
        {
            return;
        }

        WriteHeadingCells(table.Sheet, table.Range.First.Row, table.Range.First.Column, table.Columns);
    }

    private static void WriteTotals(CreatedTable table)
    {
        if (table.TotalsRows == 0)
        {
            return;
        }

        int row = table.Range.Last.Row;

        for (int index = 0; index < table.Columns.Count; index++)
        {
            int column = table.Range.First.Column + index;

            if (table.Functions[index] != TotalsFunction.None)
            {
                table.Sheet.SetFormula(row, column, TotalsFormula(table.Definition.Name, table.Columns[index], table.Functions[index]));
            }
            else if (index == 0 && table.Definition.TotalsLabel.Length > 0)
            {
                table.Sheet.SetValue(row, column, CellValue.Text(table.Definition.TotalsLabel));
            }
        }
    }

    /// <summary>The headings of a table over a new range, after columns were inserted or deleted.</summary>
    internal static List<string> HeadingsOf(CreatedTable table, CellRange range)
    {
        return Headings(table.Sheet, range.First.Row, range.First.Column, range.Last.Column - range.First.Column + 1, table.Definition.HeaderRow);
    }

    internal void Register(CreatedTable table)
    {
        LoadedPivots loaded = book.Pivots.Loaded;
        loaded.TableDefinitions[table.Definition.Name] = new TableDefinition(table.Definition.Name, table.Sheet, table.Range, table.HeaderRows, table.TotalsRows, table.Columns);
        loaded.Tables[table.Definition.Name] = (table.Sheet.Name, table.Range);
    }

    private static bool Overlaps(CellRange left, CellRange right)
    {
        return left.First.Row <= right.Last.Row && right.First.Row <= left.Last.Row && left.First.Column <= right.Last.Column && right.First.Column <= left.Last.Column;
    }
}
