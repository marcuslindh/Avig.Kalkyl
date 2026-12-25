using System.Xml.Linq;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl;

/// <summary>Reading a pivot table as a <see cref="PivotTable"/> and putting a changed one in its place.</summary>
public sealed partial class Workbook
{
    /// <summary>
    /// A pivot table as a <see cref="PivotTable"/>: its source, the fields in its rows, columns and filters,
    /// its values with their functions and names, its layout, grand totals and style. Change it with
    /// <c>with</c> and give it to <see cref="ReplacePivotTable"/> to move fields, add or take away values.
    /// What the model does not describe (number formats of values, hidden items, sorting, a calculated
    /// field, other functions than sum, count, average, min and max) is not read.
    /// </summary>
    /// <param name="name">The pivot table's name, as <see cref="PivotTables"/> gives it.</param>
    /// <returns>The definition, NotFound, or Invalid for a pivot table the model cannot describe (an external source, a function it lacks).</returns>
    public Result<PivotTable> ReadPivotTable(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        if (Pivots.Created.FirstOrDefault(pivot => string.Equals(pivot.Definition.Name, name, StringComparison.OrdinalIgnoreCase) == true) is CreatedPivot created)
        {
            return Result<PivotTable>.Success(created.Definition);
        }

        if (Pivots.Loaded.Grids.FirstOrDefault(grid => string.Equals(grid.Name, name, StringComparison.OrdinalIgnoreCase) == true) is not PivotGrid file || file.Definition is not XElement root || file.CacheSource is not string source)
        {
            return Result<PivotTable>.NotFound($"The workbook has no pivot table named '{name}'.");
        }

        if (source == "external")
        {
            return Result<PivotTable>.Invalid($"The pivot table '{name}' takes its data from outside the workbook, which a PivotTable cannot describe.");
        }

        List<PivotValue> values = [];

        foreach (XElement data in Children(Child(root, "dataFields"), "dataField"))
        {
            int field = XmlParts.Number(data.Attribute("fld"), -1);
            string subtotal = (string?)data.Attribute("subtotal") ?? "sum";

            if (field < 0 || field >= file.FieldNames.Count || Enum.TryParse(subtotal, true, out PivotAggregation aggregation) == false)
            {
                return Result<PivotTable>.Invalid($"The pivot table '{name}' has a value by {subtotal}, which a PivotTable cannot describe; it takes sum, count, average, min and max.");
            }

            PivotValue value = new(file.FieldNames[field], aggregation);

            if ((string?)data.Attribute("name") is string caption)
            {
                value = value with { Name = CellText.Decode(caption) };
            }

            values.Add(value);
        }

        PivotLayout layout = PivotLayout.Compact;

        if ((string?)root.Attribute("compact") is "0" or "false")
        {
            layout = PivotLayout.Tabular;

            if ((string?)root.Attribute("outline") is "1" or "true")
            {
                layout = PivotLayout.Outline;
            }
        }

        PivotTable definition = new(file.Name, source)
        {
            Rows = PivotFieldNames(file, Child(root, "rowFields"), "field", "x"),
            Columns = PivotFieldNames(file, Child(root, "colFields"), "field", "x"),
            Filters = PivotFieldNames(file, Child(root, "pageFields"), "pageField", "fld"),
            Values = values,
            Layout = layout,
            GrandTotalRow = (string?)root.Attribute("rowGrandTotals") is not ("0" or "false"),
            GrandTotalColumn = (string?)root.Attribute("colGrandTotals") is not ("0" or "false"),
        };

        if ((string?)Child(root, "pivotTableStyleInfo")?.Attribute("name") is string style && style.Length > 0)
        {
            definition = definition with { Style = style };
        }

        return Result<PivotTable>.Success(definition);
    }

    /// <summary>
    /// Puts another definition in the place of a pivot table, the file's or one added, at the same top-left
    /// cell: as making the changes in Excel's PivotTable Fields pane. The new table is drawn into the cells
    /// at once (so formulas and GETPIVOTDATA see it) and gets a cache that Excel refreshes when it opens the
    /// file; the old table's part goes, and so do the cells it covered that the new one does not. Read the
    /// definition with <see cref="ReadPivotTable"/> and change it with <c>with</c>.
    /// </summary>
    /// <param name="name">The pivot table to replace.</param>
    /// <param name="pivotTable">The new definition; its name may differ.</param>
    /// <returns>Success, NotFound, or Invalid or Conflict as <see cref="Worksheet.AddPivotTable(PivotTable, CellAddress)"/> gives them, and Invalid for a pivot table of the file that has slicers.</returns>
    public Result ReplacePivotTable(string name, PivotTable pivotTable)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(pivotTable);

        if (Pivots.RemoveCreated(name, out CreatedPivot? created) == true)
        {
            CellRange area = created.Rendering?.Area ?? new CellRange(created.TopLeft, created.TopLeft);
            List<(int Row, int Column, Cell Cell)> kept = ClearPivotCells(created.Sheet, area);
            Result added = created.Sheet.AddPivotTable(pivotTable, created.TopLeft);

            if (added.IsFailure(out _, out _) == true)
            {
                Restore(created.Sheet, kept);
                Pivots.Restore(created);
                Pivots.RenderAll(out _);
            }

            return added;
        }

        if (Pivots.Loaded.Grids.FirstOrDefault(grid => string.Equals(grid.Name, name, StringComparison.OrdinalIgnoreCase) == true) is not PivotGrid file || file.RelationshipId is null || file.Sheet.Source is not SheetSource sheetSource)
        {
            return Result.NotFound($"The workbook has no pivot table named '{name}'.");
        }

        if (Pivots.Loaded.SlicerCacheNames.Count > 0)
        {
            return Result.Invalid($"The pivot table '{name}' is in a file with slicers, which may be connected to it; change it in Excel.");
        }

        int index = Pivots.Loaded.Grids.IndexOf(file);
        Pivots.Loaded.Grids.RemoveAt(index);
        List<(int Row, int Column, Cell Cell)> cells = ClearPivotCells(file.Sheet, file.Location);
        Result result = file.Sheet.AddPivotTable(pivotTable, file.Location.First);

        if (result.IsFailure(out _, out _) == true)
        {
            Restore(file.Sheet, cells);
            Pivots.Loaded.Grids.Insert(index, file);

            return result;
        }

        RemovedPivotRelationships.Add((sheetSource.Path, file.RelationshipId));
        MarkChanged();

        return Result.Success();
    }

    /// <summary>Empties the cells a pivot table covered and gives back what they held.</summary>
    private static List<(int Row, int Column, Cell Cell)> ClearPivotCells(Worksheet sheet, CellRange area)
    {
        List<(int Row, int Column, Cell Cell)> cells = [];

        for (int row = area.First.Row; row <= area.Last.Row; row++)
        {
            for (int column = area.First.Column; column <= area.Last.Column; column++)
            {
                if (sheet.TryGetEntry(row, column, out CellEntry? entry) == true)
                {
                    cells.Add((row, column, entry.Cell));
                    sheet.Clear(row, column);
                }
            }
        }

        return cells;
    }

    private static void Restore(Worksheet sheet, List<(int Row, int Column, Cell Cell)> cells)
    {
        foreach ((int row, int column, Cell cell) in cells)
        {
            sheet[row, column] = cell;
        }
    }

    /// <summary>The names of the fields a list of a pivot table definition points to (the values, -2, left out).</summary>
    private static List<string> PivotFieldNames(PivotGrid file, XElement? list, string element, string attribute)
    {
        List<string> names = [];

        foreach (XElement item in Children(list, element))
        {
            int field = XmlParts.Number(item.Attribute(attribute), -1);

            if (field >= 0 && field < file.FieldNames.Count)
            {
                names.Add(file.FieldNames[field]);
            }
        }

        return names;
    }

    private static XElement? Child(XElement? parent, string name)
    {
        return parent?.Elements().FirstOrDefault(element => element.Name.LocalName == name);
    }

    private static IEnumerable<XElement> Children(XElement? parent, string name)
    {
        return parent?.Elements().Where(element => element.Name.LocalName == name) ?? [];
    }
}
