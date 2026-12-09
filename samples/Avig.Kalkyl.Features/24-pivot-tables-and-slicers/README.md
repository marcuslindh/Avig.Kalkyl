# Pivot tables and slicers

`AddPivotTable` summarises a range as Excel's PivotTable Fields pane does: fields in rows, columns and
filters, values with sum, count, average, min or max, a layout and a style. The table is drawn into the
cells at once, so formulas, GETPIVOTDATA and charts read it, and Excel refreshes it when it opens the file.
A `Slicer` filters the pivot tables it names.

The sample starts from `sales.xlsx`: Year, Month, Region, Product, Sales and Units in Data!A1:F49.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true
    || book.AddSheet("Pivots").IsSuccess(out Worksheet? pivots) == false
    || book.AddSheet("Dashboard").IsSuccess(out Worksheet? dashboard) == false)
{
    return;
}

// Rows, columns, values and filters, as in Excel's PivotTable Fields pane.
PivotTable byMonth = new("SalesByMonth", "Data!A1:F49")
{
    Rows = ["Month"],
    Values = [new PivotValue("Sales") { NumberFormat = "#,##0" }, new PivotValue("Units", PivotAggregation.Average) { NumberFormat = "0" }],
};

PivotTable byRegion = new("SalesByRegion", "Data!A1:F49")
{
    Rows = ["Region"],
    Columns = ["Year"],
    Filters = ["Product"],
    Values = [new PivotValue("Sales", PivotAggregation.Max) { Name = "Best month" }],
    Layout = PivotLayout.Tabular,
    Style = "PivotStyleMedium9",
};

Result added = pivots.AddPivotTable(byMonth, "A3");     // Conflict for a name taken, NotFound for a field the source lacks
pivots.AddPivotTable(byRegion, "F3");                  // the Filters area in F3, the table from F5

// A slicer filters the pivot tables it names; Excel shows the buttons and the tables follow a click.
Slicer years = new("Year", ["SalesByMonth", "SalesByRegion"]) { Columns = 2 };

dashboard.AddSlicer(years, "A1:D4");

// The pivot tables are in the cells, so formulas and charts read them.
dashboard["A6"] = "Sales in January";
dashboard["B6"] = Cell.FromFormula("GETPIVOTDATA(\"Sum of Sales\",Pivots!$A$3,\"Month\",\"Jan\")");
dashboard.AddChart(new Chart(ChartType.Column) { Title = "Sales by month", Series = [new ChartSeries("Sales", "Pivots!B4:B15", "Pivots!A4:A15")] }, "A8:H24");

await book.RecalculateAsync();
Console.WriteLine($"Added: {added.IsSuccess(out _, out _)}; sales in January: {dashboard["B6"].Value}");

foreach (PivotTableInfo table in book.PivotTables)
{
    Console.WriteLine($"{table.Name} on {table.Sheet}, {table.Location}");
}

await book.SaveAsync("dashboard.xlsx");
```

## Result

`dashboard.xlsx` in Excel:

![Pivot tables and slicers in Excel](result.png)

The console:

```text
Added: True; sales in January: 6120
SalesByMonth on Pivots, A3:C16
SalesByRegion on Pivots, F5:I9
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 24-pivot-tables-and-slicers
```

The files are written to `artifacts/features/24-pivot-tables-and-slicers`. [All samples](../README.md)
