# Charts

`AddChart` puts a chart over a block of cells. A `ChartSeries` is one row or one column of numbers with its
categories; the chart types are column, bar, line, area, pie, doughnut and scatter, stacked or not. A series
can refer to another sheet. A series on a sheet that is not there is NotFound, not a broken file.

The sample starts from `budget.xlsx`: Month, Amount and Target for twelve months.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

// A series is one row or one column of numbers; the categories are its labels.
ChartSeries amount = new("Amount", "B2:B13", "A2:A13", "#4472C4");
ChartSeries target = new("Target", "C2:C13", "A2:A13", "#ED7D31");

Chart columns = new(ChartType.Column)
{
    Title = "Budget 2026",
    Series = [amount, target],
    CategoryAxisTitle = "Month",
    ValueAxisTitle = "kr",
    Legend = LegendPosition.Bottom,
    Description = "Amount and target per month",    // read by screen readers
};

sheet.AddChart(columns, "F2:L18");
sheet.AddChart(new Chart(ChartType.Bar) { Title = "Stacked bars", Stacked = true, Series = [amount, target] }, "F20:L36");
sheet.AddChart(new Chart(ChartType.Line) { Title = "Line", Series = [amount, target], Legend = LegendPosition.None }, "M2:Q18");
sheet.AddChart(new Chart(ChartType.Pie) { Title = "Share per month", Series = [amount] }, "M20:Q36");
sheet.AddChart(new Chart(ChartType.Scatter) { Title = "Amount by target", Series = [new ChartSeries("Amount", "B2:B13", "C2:C13")], Legend = LegendPosition.None }, "R2:T18");
sheet.AddChart(new Chart(ChartType.Doughnut) { Title = "Doughnut", Series = [amount], Legend = LegendPosition.None }, "R20:T36");

// A series on a sheet that is not there.
Result missing = sheet.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries(null, "Nowhere!B2:B13")] }, "A40:H56");

if (missing.IsFailure(out string? reason, out ResultStatus status) == true)
{
    Console.WriteLine($"{status}: {reason}");
}

await book.SaveAsync("budget-charts.xlsx");
```

## Result

`budget-charts.xlsx` in Excel:

![Charts in Excel](result.png)

The console:

```text
NotFound: The chart refers to the sheet 'Nowhere', which the workbook does not have.
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 18-charts
```

The files are written to `artifacts/features/18-charts`. [All samples](../README.md)
