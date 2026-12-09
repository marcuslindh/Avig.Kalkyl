# Changing the charts of a file

`ReadChart` reads a chart of a file: its title, types and series. `SetChartTitle`, `SetChartSeries`,
`SetChartType` and the rest change only what they set, so the chart keeps the look its author gave it.

The sample starts from `sales.xlsx`: amounts for 2025 and 2026 by month and a column chart of 2025.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];
string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;

if (sheet.ReadChart(chart).IsSuccess(out ChartDetails? details) == true)
{
    Console.WriteLine($"{details.Title}: {details.Types[0]}, values {details.Series[0].Values}");
}

// The chart keeps its look: only what is set changes.
sheet.SetChartTitle(chart, "Sales 2026");
sheet.SetChartSeries(chart, 0, new ChartSeries("2026", "C2:C13", "A2:A13"));
sheet.SetChartType(chart, ChartType.Line);           // column, bar, line, area, pie, doughnut

if (sheet.ReadChart(chart).IsSuccess(out ChartDetails? changed) == true)
{
    Console.WriteLine($"{changed.Title}: {changed.Types[0]}, values {changed.Series[0].Values}");
}

await book.SaveAsync("sales.xlsx");
```

## Result

`sales.xlsx` in Excel:

![Changing the charts of a file in Excel](result.png)

The console:

```text
Sales: Column, values 'Sales'!$B$2:$B$13
Sales 2026: Line, values 'Sales'!$C$2:$C$13
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 47-changing-charts-of-a-file
```

The files are written to `artifacts/features/47-changing-charts-of-a-file`. [All samples](../README.md)
