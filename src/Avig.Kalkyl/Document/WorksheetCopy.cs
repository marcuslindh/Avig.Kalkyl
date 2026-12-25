using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl;

/// <content>Copying sheets and ranges.</content>
public sealed partial class Worksheet
{
    /// <summary>Elements of a sheet part that a copy of an opened sheet takes as they are, besides what the model holds.</summary>
    private static readonly HashSet<string> CopiedElementNames = new(StringComparer.Ordinal)
    {
        "sheetProtection", "protectedRanges", "autoFilter", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "ignoredErrors", "drawing", "tableParts", "extLst",
    };

    /// <summary>
    /// One copying of a sheet: what the sheet copied from was called, what the copy was, and the renames and
    /// changes made to the first since the file was opened, or since it was itself copied.
    /// </summary>
    internal sealed record CopiedStage(string From, string To, IReadOnlyList<(string OldName, string? NewName, IReadOnlyList<string> Order)> Renames, IReadOnlyList<FormulaMover.Change> Moves, string ChartKey);

    /// <summary>How the file's sheet became this one: one stage for a copy of a sheet of the file, two for a copy of that copy.</summary>
    internal List<CopiedStage> CopiedStages { get; } = [];

    /// <summary>What a change to one of the sheet's charts puts before the chart part's name: a copy's charts are other charts, in the same part until the workbook is saved.</summary>
    internal string ChartKey { get; private set; } = string.Empty;

    /// <summary>The part of the opened sheet this one is a copy of; its drawing, tables and links are copied for it when the workbook is saved.</summary>
    internal string? CopiedSourcePath { get; private set; }

    /// <summary>The tables of the opened file this copy got copies of: the table part, and the copy's name.</summary>
    internal List<(string Part, string Name)> CopiedTables { get; } = [];

    /// <summary>
    /// The elements of the opened file's sheet part a copy of it writes as they were (conditional
    /// formats, data validation, links inside the workbook, protection and print settings the model
    /// was not given), with the renames and moves made before the copy already applied.
    /// </summary>
    internal List<XElement> CopiedElements { get; } = [];

    /// <summary>How many sheet renames and row or column changes the workbook had when this sheet was copied: those after it still apply to <see cref="CopiedElements"/>.</summary>
    internal (int Renames, int Changes) CopiedAt { get; set; }

    /// <summary>The names local to the sheet this one was copied from, written for this one.</summary>
    internal List<(string Name, string Formula)> CopiedNames { get; } = [];

    /// <summary>
    /// Copies cells to another place on this sheet or another sheet of the same workbook, as Copy
    /// and Paste do: values, formulas (their relative references move with them, absolute ones stay),
    /// styles, and the merged cells and conditional formats that lie wholly inside the range. Cells
    /// in the target that the source has empty are cleared. Recalculate afterwards.
    /// </summary>
    /// <param name="range">The cells to copy.</param>
    /// <param name="target">The sheet to copy to; this one or another of the same workbook.</param>
    /// <param name="destination">The top-left cell of the copy.</param>
    /// <returns>Success, or Invalid when the copy would go past the edge of the sheet or across merged cells of the target.</returns>
    public Result CopyRange(CellRange range, Worksheet target, CellAddress destination)
    {
        ArgumentNullException.ThrowIfNull(target);

        if (ReferenceEquals(target.Workbook, Workbook) == false)
        {
            throw new ArgumentException("The target sheet belongs to another workbook; copy within one workbook.", nameof(target));
        }

        int rowCount = range.Last.Row - range.First.Row + 1;
        int columnCount = range.Last.Column - range.First.Column + 1;

        if ((long)destination.Row + rowCount > CellAddress.MaxRows || (long)destination.Column + columnCount > CellAddress.MaxColumns)
        {
            return Result.Invalid($"The copy of {range} at {destination} would go past the edge of the sheet.");
        }

        int rowShift = destination.Row - range.First.Row;
        int columnShift = destination.Column - range.First.Column;
        CellRange area = new(destination, new CellAddress(destination.Row + rowCount - 1, destination.Column + columnCount - 1));
        List<CellRange> merged = [.. merges.Ranges.Where(block => Inside(block, range) == true).Select(block => Shifted(block, rowShift, columnShift))];

        foreach (CellRange block in target.merges.Ranges)
        {
            if (MergeSet.Overlaps(block, area) == true && (ReferenceEquals(target, this) == false || Inside(block, range) == false))
            {
                return Result.Invalid($"The copy would go across the merged cells {block} of '{target.Name}'; unmerge them first.");
            }
        }

        // Read everything first: the source and the target may overlap.
        List<(int Row, int Column, CellEntry Entry)> cells = [];

        foreach ((int row, RowEntry entry) in rows)
        {
            if (row < range.First.Row || row > range.Last.Row)
            {
                continue;
            }

            foreach ((int column, CellEntry cell) in entry.Cells)
            {
                if (column >= range.First.Column && column <= range.Last.Column && cell.SpillAnchor is null)
                {
                    cells.Add((row, column, cell));
                }
            }
        }

        List<(CellRange Range, ConditionalFormat Format)> formats = [.. extras.ConditionalFormats.Where(pair => Inside(pair.Range, range) == true).Select(pair => (Shifted(pair.Range, rowShift, columnShift), MoveFormat(pair.Format, rowShift, columnShift)))];
        List<(CellRange Range, DataValidation Rule)> validations = [.. extras.Validations.Where(pair => Inside(pair.Range, range) == true).Select(pair => (Shifted(pair.Range, rowShift, columnShift), pair.Rule.WithFormulas(formula => ShiftText(formula, rowShift, columnShift))))];

        for (int row = area.First.Row; row <= area.Last.Row; row++)
        {
            for (int column = area.First.Column; column <= area.Last.Column; column++)
            {
                if (target.TryGetEntry(row, column, out _) == true)
                {
                    target[row, column] = Cell.Empty;
                }
            }
        }

        foreach ((int row, int column, CellEntry entry) in cells)
        {
            target.PutCopy(row + rowShift, column + columnShift, CopyOf(entry, rowShift, columnShift));

            if (arrayFormulas.Contains((row, column)) == true)
            {
                target.SetArrayFormula(row + rowShift, column + columnShift, true);
            }
        }

        foreach (CellRange block in merged)
        {
            target.merges.Add(block);
            target.MergesChanged = true;
        }

        foreach ((CellRange formatRange, ConditionalFormat format) in formats)
        {
            target.AddConditionalFormat(formatRange, format);
        }

        foreach ((CellRange validationRange, DataValidation rule) in validations)
        {
            target.AddDataValidation(validationRange, rule);
        }

        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>As <see cref="CopyRange(CellRange, Worksheet, CellAddress)"/>, with the range and the destination in A1 notation.</summary>
    /// <param name="range">The cells to copy, such as <c>A1:C10</c>.</param>
    /// <param name="target">The sheet to copy to.</param>
    /// <param name="destination">The top-left cell of the copy, such as <c>E1</c>.</param>
    /// <returns>As <see cref="CopyRange(CellRange, Worksheet, CellAddress)"/>.</returns>
    public Result CopyRange(string range, Worksheet target, string destination)
    {
        return CopyRange(ParseRange(range), target, ParseAddress(destination));
    }

    /// <summary>Why the sheet cannot be copied, or empty when it can.</summary>
    internal string CopyBlocker()
    {
        bool pivots = Workbook.Pivots.Created.Any(pivot => ReferenceEquals(pivot.Sheet, this)) || Workbook.Pivots.Loaded.Grids.Any(grid => ReferenceEquals(grid.Sheet, this));

        if (pivots == true)
        {
            return "it holds a pivot table";
        }

        if (extras.Drawings.Any(item => item.Slicer is not null) == true)
        {
            return "it holds a slicer";
        }

        if (Source is null || Workbook.Package is not byte[] package)
        {
            return string.Empty;
        }

        if (string.Equals(Source.Namespace, Ooxml.SpreadsheetNamespace, StringComparison.Ordinal) == false)
        {
            return "it is Strict OOXML";
        }

        using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);

        if (XmlParts.TryFindEntry(archive, Source.Path, out ZipArchiveEntry? entry) == false)
        {
            return string.Empty;
        }

        using Stream stream = entry.Open();
        using XmlReader xml = XmlParts.CreateReader(stream);
        xml.MoveToContent();

        while (xml.Read() == true)
        {
            if (xml.NodeType != XmlNodeType.Element || xml.Depth != 1)
            {
                continue;
            }

            switch (xml.LocalName)
            {

                case "tableParts" when FileTables().Exists(table => Workbook.Pivots.Loaded.TableParts.TryGetValue(table.Name, out FileTablePart? part) == true && part.FromQuery == true) == true:
                    return "it has a table filled by a query or an XML map";

                case "legacyDrawing" when LoadedNotes.Count == 0 && LoadedComments.Count == 0:
                    return "it has old form controls from the file, which are not copied";

                case "oleObjects" or "controls":
                    return "it has embedded objects or controls from the file, which are not copied";


                case "extLst":
                    if (xml.ReadOuterXml().Contains("slicerList", StringComparison.Ordinal) == true)
                    {
                        return "it holds a slicer";
                    }

                    break;
            }
        }

        return string.Empty;
    }

    /// <summary>Makes <paramref name="copy"/>, a new empty sheet, a copy of this one.</summary>
    internal void CopyInto(Worksheet copy)
    {
        foreach ((int row, RowEntry entry) in rows)
        {
            RowEntry target = copy.GetRow(row);
            target.Attributes = entry.Attributes;

            foreach ((int column, CellEntry cell) in entry.Cells)
            {
                if (cell.SpillAnchor is null)
                {
                    copy.Load(row, column, CopyOf(cell, 0, 0));
                }
            }
        }

        foreach ((int row, int column) in arrayFormulas)
        {
            copy.SetArrayFormula(row, column, true);
        }

        copy.columns = new ColumnSet(columns.Ranges);
        copy.frozenRows = frozenRows;
        copy.frozenColumns = frozenColumns;
        copy.splitRead = true;
        copy.splitRows = SplitRows;
        copy.splitColumns = SplitColumns;
        copy.autoFilter = autoFilter;

        foreach ((int column, FilterCriteria criteria) in filters)
        {
            copy.filters[column] = criteria;
        }

        copy.filteredRows.UnionWith(filteredRows);

        if (FilterChanged == false)
        {
            copy.FileFilterRange = FileFilterRange;
            copy.FileFilterCleared = FileFilterCleared;
        }

        copy.view = view;
        copy.pageSetup = pageSetup;
        copy.PageSetupChanged = pageSetup is not null;
        copy.protection = protection;

        foreach (CellRange block in merges.Ranges)
        {
            copy.merges.Load(block);
        }

        copy.extras.CopyFrom(extras, Name, copy.Name);

        foreach (NoteInfo note in LoadedNotes)
        {
            Note added = new(note.Text);

            if (note.Author.Length > 0)
            {
                added = added with { Author = note.Author };
            }

            copy.extras.AddNote(note.Cell, added, []);
        }

        foreach (CommentInfo thread in LoadedComments)
        {
            copy.extras.AddComment(thread.Cell, thread.Comment, []);
        }

        CopyTables(copy);
        CopyFileParts(copy);

        // Names local to the sheet, such as its print area, are copied for the copy, as Excel does.
        foreach (DefinedName name in Workbook.DefinedNames.Where(name => name.Scope == Index).ToList())
        {
            string formula = SheetNames.Rename(name.Formula, Name, copy.Name, [.. Workbook.Sheets.Select(sheet => sheet.Name)]);
            Workbook.DefinedNames.Add(name with { Scope = copy.Index, Formula = formula });

            if (copy.pageSetup is null || name.Name.StartsWith("_xlnm.Print_", StringComparison.Ordinal) == false)
            {
                copy.CopiedNames.Add((name.Name, formula));
            }
        }
    }

    /// <summary>Whether a block lies wholly inside a range.</summary>
    private static bool Inside(CellRange block, CellRange range)
    {
        return block.First.Row >= range.First.Row && block.Last.Row <= range.Last.Row && block.First.Column >= range.First.Column && block.Last.Column <= range.Last.Column;
    }

    private static CellRange Shifted(CellRange range, int rows, int columns)
    {
        return new CellRange(new CellAddress(range.First.Row + rows, range.First.Column + columns), new CellAddress(range.Last.Row + rows, range.Last.Column + columns));
    }

    private static ConditionalFormat MoveFormat(ConditionalFormat format, int rows, int columns)
    {
        if (format.Arguments.Count == 0 || (rows == 0 && columns == 0))
        {
            return format;
        }

        return format.WithArguments([.. format.Arguments.Select(argument => ShiftText(argument, rows, columns))]);
    }

    private static string ShiftText(string formula, int rows, int columns)
    {
        if (rows == 0 && columns == 0)
        {
            return formula;
        }

        if (FormulaShifter.Shift(formula, rows, columns).IsSuccess(out string? shifted) == true)
        {
            return shifted;
        }

        return formula;
    }

    /// <summary>A cell as a copy of it: the formula's relative references moved, no shared-formula link and no raw XML of the file, the file's style kept.</summary>
    private static CellEntry CopyOf(CellEntry entry, int rows, int columns)
    {
        Cell cell = entry.Cell;
        string? formula = cell.Formula;

        if (formula is not null)
        {
            formula = ShiftText(formula, rows, columns);
        }

        return new CellEntry(cell.WithFormula(formula), null, entry.StyleIndex, entry.StyleFromFile);
    }

    /// <summary>Puts a copied cell in place, keeping the file's style index that came with it.</summary>
    private void PutCopy(int row, int column, CellEntry entry)
    {
        ForgetFormula(row, column);
        Load(row, column, entry);
        Workbook.MarkChanged(this, row, column);
    }

    /// <summary>A name for a copy of a table: Table1_2, or the first of _3, _4 … that no table or defined name has.</summary>
    private string CopiedTableName(string name)
    {
        int number = 2;
        string copied = name + "_" + SheetXml.Text(number);

        while (Workbook.Pivots.Loaded.TableDefinitions.ContainsKey(copied) == true || Workbook.DefinedNames.Exists(defined => string.Equals(defined.Name, copied, StringComparison.OrdinalIgnoreCase) == true) == true)
        {
            number++;
            copied = name + "_" + SheetXml.Text(number);
        }

        return copied;
    }

    /// <summary>
    /// The tables of this sheet, copied for the copy under new names (Table1 becomes Table1_2): the
    /// package's own added again, the file's copied with their parts when the workbook is saved. The
    /// copy's formulas refer to the copies, as Excel renames them.
    /// </summary>
    private void CopyTables(Worksheet copy)
    {
        List<(string Old, string New)> renames = [];

        foreach ((string tableName, TableDefinition table) in FileTables())
        {
            string partPath = CopiedTables.Find(own => string.Equals(own.Name, tableName, StringComparison.OrdinalIgnoreCase)).Part ?? string.Empty;

            if (Workbook.Pivots.Loaded.TableParts.TryGetValue(tableName, out FileTablePart? part) == true)
            {
                partPath = part.Path;
            }

            if (partPath.Length == 0)
            {
                continue;
            }

            string copied = CopiedTableName(tableName);
            Workbook.Pivots.Loaded.TableDefinitions[copied] = table with { Name = copied, Sheet = copy };

            Workbook.Pivots.Loaded.Tables[copied] = (copy.Name, table.Range);
            copy.CopiedTables.Add((partPath, copied));
            renames.Add((tableName, copied));
        }

        CopyCreatedTables(copy, renames);

        if (renames.Count == 0)
        {
            return;
        }

        foreach ((int row, RowEntry entry) in copy.rows)
        {
            foreach ((int column, CellEntry cell) in entry.Cells.ToList())
            {
                if (cell.Cell.Formula is not string formula)
                {
                    continue;
                }

                string renamed = formula;

                foreach ((string old, string name) in renames)
                {
                    renamed = StructuredReferences.RenameTable(renamed, old, name);
                }

                if (ReferenceEquals(renamed, formula) == false)
                {
                    entry.Cells[column] = cell with { Cell = cell.Cell.WithFormula(renamed), RawXml = null };

                    Workbook.MarkChanged(copy, row, column);
                }
            }
        }
    }

    private void CopyCreatedTables(Worksheet copy, List<(string Old, string New)> renames)
    {
        foreach (CreatedTable created in Workbook.TableList.Created.Where(table => ReferenceEquals(table.Sheet, this) == true).ToList())
        {
            Table definition = created.Definition;
            string name = CopiedTableName(definition.Name);
            renames.Add((definition.Name, name));

            Table table = new(name)
            {
                Style = definition.Style,
                HeaderRow = definition.HeaderRow,
                FilterButtons = definition.FilterButtons,
                BandedRows = definition.BandedRows,
                BandedColumns = definition.BandedColumns,
                FirstColumn = definition.FirstColumn,
                LastColumn = definition.LastColumn,
                TotalsLabel = definition.TotalsLabel,
            };

            foreach ((string column, TotalsFunction function) in definition.Totals)
            {
                table.Totals[column] = function;
            }

            // The totals row is written again by AddTable.
            if (created.TotalsRows > 0)
            {
                int totals = created.Range.Last.Row;

                for (int column = created.Range.First.Column; column <= created.Range.Last.Column; column++)
                {
                    copy[totals, column] = Cell.Empty;
                }
            }

            copy.AddTable(table, created.FilterRange);
        }
    }

    /// <summary>The elements of the file's sheet part that the copy takes as they are.</summary>
    private void CopyFileParts(Worksheet copy)
    {
        (IReadOnlyList<(string OldName, string? NewName, IReadOnlyList<string> Order)> renames, List<FormulaMover.Change> moves) = ChangesSinceFile();
        copy.CopiedAt = (Workbook.SheetNameChanges.Count, Workbook.StructureChanges.Count);

        if ((Source?.Path ?? CopiedSourcePath) is not string sourcePath || Workbook.Package is not byte[] package)
        {
            return;
        }

        copy.CopiedSourcePath = sourcePath;
        copy.CopiedStages.AddRange(CopiedStages);
        copy.CopiedStages.Add(new CopiedStage(Name, copy.Name, renames, moves, ChartKey));
        Workbook.CopiedSheets++;
        copy.ChartKey = "copy " + SheetXml.Text(Workbook.CopiedSheets) + ": ";

        // A copy of a copy takes what the first one took, as it is now.
        if (Source is null)
        {
            copy.CopiedElements.AddRange(CopiedElementsNow().Where(element => (element.Name.LocalName == "sheetProtection" && ProtectionChanged == true) == false && (element.Name.LocalName == "autoFilter" && FilterChanged == true) == false && (PageSetupXml.Elements.Contains(element.Name.LocalName) == true && PageSetupChanged == true) == false));
            RenameSparklines(copy);

            return;
        }

        using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);

        if (XmlParts.TryFindEntry(archive, Source.Path, out ZipArchiveEntry? entry) == false)
        {
            return;
        }

        using Stream stream = entry.Open();
        using XmlReader xml = XmlParts.CreateReader(stream);
        xml.MoveToContent();
        xml.Read();

        while (xml.EOF == false)
        {
            if (xml.NodeType != XmlNodeType.Element || xml.Depth != 1 || CopiedElementNames.Contains(xml.LocalName) == false)
            {
                xml.Read();

                continue;
            }

            string name = xml.LocalName;
            XElement element = (XElement)XNode.ReadFrom(xml);

            // The ids Excel follows co-authors' changes by belong to the sheet they are in.
            element.DescendantsAndSelf().Attributes().Where(attribute => attribute.Name.NamespaceName.Contains("/revision", StringComparison.Ordinal) == true).Remove();

            // The model's own settings, when they were given, are written instead.
            if ((name == "sheetProtection" && ProtectionChanged == true) || (name == "autoFilter" && FilterChanged == true) || (PageSetupXml.Elements.Contains(name) == true && PageSetupChanged == true))
            {
                continue;
            }

            if (name == "autoFilter" && FileFilterCleared == true)
            {
                element.Elements().Where(child => child.Name.LocalName == "filterColumn").Remove();
            }

            if (name == "pageSetup")
            {
                element.Attributes().Where(attribute => attribute.Name.LocalName == "id").Remove();
            }

            if (name == "extLst")
            {
                element.Elements().Where(extension => extension.Descendants().Any(item => item.Name.LocalName is "conditionalFormatting" or "dataValidation" or "sparklineGroup") == false).Remove();

                if (element.HasElements == false)
                {
                    continue;
                }
            }

            foreach (XElement formula in element.DescendantsAndSelf().Where(item => item.Name.LocalName is "formula" or "formula1" or "formula2" or "f" && item.HasElements == false).ToList())
            {
                formula.Value = Workbook.ApplySheetNameChanges(formula.Value);
            }

            if (StructureXml.MoveSheetElement(element, Name, moves) == false)
            {
                continue;
            }

            // What pointed at this sheet without naming it points at the copy now.
            copy.CopiedElements.Add(element);
        }

        RenameSparklines(copy);
    }

    /// <summary>Points the sparklines a copy took from the file at the copy's cells, as Excel does.</summary>
    private void RenameSparklines(Worksheet copy)
    {
        foreach (XElement data in copy.CopiedElements.Descendants().Where(element => element.Name.LocalName == "sparkline").Elements().Where(element => element.Name.LocalName == "f"))
        {
            data.Value = SheetNames.Rename(data.Value, Name, copy.Name);
        }
    }

    /// <summary>
    /// The sheets renamed and the rows, columns, drawings and charts changed since the file was opened, or since
    /// this sheet was copied from one of the file: what is still to be done with what it has from the file.
    /// </summary>
    private (IReadOnlyList<(string OldName, string? NewName, IReadOnlyList<string> Order)> Renames, List<FormulaMover.Change> Moves) ChangesSinceFile()
    {
        if (Source is not null)
        {
            return ([.. Workbook.SheetNameChanges], Workbook.CurrentStructureChanges());
        }

        List<FormulaMover.Change> moves = [.. Workbook.StructureChanges.Skip(CopiedAt.Changes).Where(pair => Workbook.Sheets.Contains(pair.Sheet) == true).Select(pair => pair.Change with { Sheet = pair.Sheet.Name })];

        return ([.. Workbook.SheetNameChanges.Skip(CopiedAt.Renames)], moves);
    }

    /// <summary>Whether the sheet is a copy that still has the filter of the file's sheet, over the same cells.</summary>
    internal bool HasCopiedFilter => FilterChanged == false && FileFilterRange is not null && CopiedElements.Exists(element => element.Name.LocalName == "autoFilter") == true;

    /// <summary>The elements of the file's sheet part a copy took, with the sheet renames and the row and column changes made since.</summary>
    internal List<XElement> CopiedElementsNow()
    {
        (IReadOnlyList<(string OldName, string? NewName, IReadOnlyList<string> Order)> renames, List<FormulaMover.Change> moves) = ChangesSinceFile();
        List<XElement> elements = [];

        foreach (XElement original in CopiedElements)
        {
            XElement element = new(original);

            foreach (XElement formula in element.DescendantsAndSelf().Where(item => item.Name.LocalName is "formula" or "formula1" or "formula2" or "f" && item.HasElements == false).ToList())
            {
                formula.Value = Renamed(formula.Value, renames);
            }

            if (StructureXml.MoveSheetElement(element, Name, moves) == true)
            {
                elements.Add(element);
            }
        }

        return elements;
    }

    /// <summary>The file's drawing part made into this sheet's, as it is now: every change since the file was opened, before and after the sheet was copied.</summary>
    internal void MoveFileDrawing(XElement drawing)
    {
        foreach (CopiedStage stage in CopiedStages)
        {
            StructureXml.MoveDrawing(drawing, stage.From, stage.Moves);
        }

        StructureXml.MoveDrawing(drawing, Name, ChangesSinceFile().Moves);
    }

    /// <summary>A chart part of the file made into this sheet's, as it is now. A copy's series that showed the sheet copied show the copy, as in Excel.</summary>
    internal void MoveFileChart(XElement chart, string part)
    {
        List<XElement> formulas = [.. chart.Descendants().Where(element => element.Name.LocalName == "f" && element.HasElements == false)];

        foreach (CopiedStage stage in CopiedStages)
        {
            foreach (XElement formula in formulas)
            {
                formula.Value = Renamed(formula.Value, stage.Renames);
            }

            StructureXml.MoveChart(chart, stage.Moves, stage.ChartKey + part);
            formulas = [.. chart.Descendants().Where(element => element.Name.LocalName == "f" && element.HasElements == false)];

            foreach (XElement formula in formulas)
            {
                formula.Value = SheetNames.Rename(formula.Value, stage.From, stage.To);
            }
        }

        (IReadOnlyList<(string OldName, string? NewName, IReadOnlyList<string> Order)> renames, List<FormulaMover.Change> moves) = ChangesSinceFile();

        foreach (XElement formula in formulas)
        {
            formula.Value = Renamed(formula.Value, renames);
        }

        StructureXml.MoveChart(chart, moves, ChartKey + part);
    }

    private static string Renamed(string formula, IReadOnlyList<(string OldName, string? NewName, IReadOnlyList<string> Order)> renames)
    {
        foreach ((string oldName, string? newName, IReadOnlyList<string> order) in renames)
        {
            formula = SheetNames.Rename(formula, oldName, newName, order);
        }

        return formula;
    }
}
