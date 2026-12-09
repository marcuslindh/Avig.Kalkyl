# Chart styling and combination charts

A chart takes colours per point, data labels, fonts, gradients, axis settings and a second value axis.
A series with its own `Type` makes a combination chart: here the target is a smooth dashed line on a second
axis over the columns. The look is DrawingML, the same in Excel, PowerPoint and Word.

The sample starts from `budget.xlsx`: Month, Amount and Target for twelve months.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

// Pick out one month: a colour per point, null for the others.
string?[] highlight = new string?[12];
highlight[7] = "#00C5AE";

Chart chart = new(ChartType.Column)
{
    Title = "Amount and target",
    TitleFont = new TextFont { Size = 12, Bold = true },
    Series =
    [
        new ChartSeries("Amount", "B2:B13", "A2:A13", "#3A4A6B")
        {
            PointColors = highlight,
            DataLabels = new DataLabels { Position = DataLabelPosition.InsideEnd, NumberFormat = "#,##0", Font = new TextFont { Size = 7, Color = "#FFFFFF" } },
        },

        // A combination chart: this series is a smooth dashed line, on a second axis.
        new ChartSeries("Target", "C2:C13", "A2:A13")
        {
            Type = ChartType.Line,
            Smooth = true,
            Marker = MarkerStyle.Circle,
            MarkerSize = 6,
            Outline = new Outline("#E1541C", 2.25) { Dash = LineDash.Dash },
            SecondaryAxis = true,
        },
    ],
    GapWidth = 60,
    Background = Fill.Gradient("#FFFFFF", "#EEF3FA"),
    Border = Outline.None,
    Font = new TextFont { Name = "Segoe UI", Size = 9, Color = "#595959" },
    ValueAxis = new ChartAxis { Minimum = 0, Maximum = 10000, MajorUnit = 2000, NumberFormat = "#,##0", Line = Outline.None, GridlineOutline = new Outline("#D9D9D9", 0.5) },
    SecondaryValueAxis = new ChartAxis { Visible = false, Minimum = 0, Maximum = 10000 },
    Legend = LegendPosition.Top,
};

Result added = sheet.AddChart(chart, "F2:N20");
Console.WriteLine($"Added: {added.IsSuccess(out _, out _)}");
await book.SaveAsync("budget-styled.xlsx");
```

## Result

`budget-styled.xlsx` in Excel:

![Chart styling and combination charts in Excel](result.png)

The console:

```text
Added: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 19-chart-styling
```

The files are written to `artifacts/features/19-chart-styling`. [All samples](../README.md)
