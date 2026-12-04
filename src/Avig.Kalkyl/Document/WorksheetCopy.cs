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
        "sheetProtection", "protectedRanges", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "ignoredErrors", "extLst",
    };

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
                case "drawing":
                    return "it has pictures, charts or shapes from the file, which are not copied yet";

                case "tableParts":
                    return "it has tables from the file, which are not copied yet";

                case "legacyDrawing" when LoadedNotes.Count == 0 && LoadedComments.Count == 0:
                    return "it has old form controls from the file, which are not copied";

                case "oleObjects" or "controls":
                    return "it has embedded objects or controls from the file, which are not copied";

                case "hyperlinks":
                    if (XElement.Parse(xml.ReadOuterXml()).Elements().Any(link => link.Attributes().Any(attribute => attribute.Name.LocalName == "id") == true) == true)
                    {
                        return "it has links to web pages or files from the file, which are not copied yet";
                    }

                    break;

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
        copy.autoFilter = autoFilter;
        copy.view = view;
        copy.pageSetup = pageSetup;
        copy.PageSetupChanged = pageSetup is not null;
        copy.protection = protection;

        foreach (CellRange block in merges.Ranges)
        {
            copy.merges.Load(block);
        }

        copy.extras.CopyFrom(extras);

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

        return new CellEntry(Cell.Create(cell.Value, formula, cell.Style, cell.Dynamic), null, entry.StyleIndex, entry.StyleFromFile);
    }

    /// <summary>Puts a copied cell in place, keeping the file's style index that came with it.</summary>
    private void PutCopy(int row, int column, CellEntry entry)
    {
        ForgetFormula(row, column);
        Load(row, column, entry);
        Workbook.MarkChanged(this, row, column);
    }

    /// <summary>The tables the package added to this sheet, added again to the copy under new names (Table1 becomes Table1_2), as Excel renames them.</summary>
    private void CopyTables(Worksheet copy)
    {
        foreach (CreatedTable created in Workbook.TableList.Created.Where(table => ReferenceEquals(table.Sheet, this) == true).ToList())
        {
            Table definition = created.Definition;
            int number = 2;
            string name = definition.Name + "_" + SheetXml.Text(number);

            while (Workbook.Tables.Any(table => string.Equals(table.Name, name, StringComparison.OrdinalIgnoreCase) == true) == true || Workbook.DefinedNames.Exists(defined => string.Equals(defined.Name, name, StringComparison.OrdinalIgnoreCase) == true) == true)
            {
                number++;
                name = definition.Name + "_" + SheetXml.Text(number);
            }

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
        copy.CopiedAt = (Workbook.SheetNameChanges.Count, Workbook.StructureChanges.Count);

        if (Source is null || Workbook.Package is not byte[] package)
        {
            return;
        }

        using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);

        if (XmlParts.TryFindEntry(archive, Source.Path, out ZipArchiveEntry? entry) == false)
        {
            return;
        }

        List<FormulaMover.Change> moves = Workbook.CurrentStructureChanges();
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

            // The model's own settings, when they were given, are written instead.
            if ((name == "sheetProtection" && ProtectionChanged == true) || (PageSetupXml.Elements.Contains(name) == true && PageSetupChanged == true))
            {
                continue;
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
    }
}
