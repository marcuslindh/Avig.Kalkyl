# Combination charts and HTML

`SetChartSeriesType` gives one series of a file's chart its own type (Change Series Chart Type), which makes
a combination chart. `ToHtml` gives cells as an HTML table with inline styles, for a web page or an e-mail,
and `SaveAsHtmlAsync` a whole page.

The sample starts from `sales.xlsx`: sales and margin by quarter, with a column chart of both.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];
string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;

// Columns with a line: one series gets its own type (Change Series Chart Type).
sheet.SetChartSeriesType(chart, 1, ChartType.Line);

// The cells as an HTML table with inline styles, for a page or an e-mail.
string table = sheet.ToHtml("A1:C3");
Console.WriteLine(table);

await using (FileStream page = File.Create("sales.html"))
{
    await sheet.SaveAsHtmlAsync(page);
}

await book.SaveAsync("sales.xlsx");
```

## Result

`sales.xlsx` in Excel:

![Combination charts and HTML in Excel](result.png)

The console:

```text
<table style="border-collapse:collapse;font-family:'Calibri',sans-serif;font-size:11pt"><colgroup><col style="width:64px"><col style="width:64px"><col style="width:64px"></colgroup><tr><td style="font-weight:bold;vertical-align:bottom;white-space:nowrap;">Quarter</td><td style="font-weight:bold;vertical-align:bottom;white-space:nowrap;">Sales</td><td style="font-weight:bold;vertical-align:bottom;white-space:nowrap;">Margin</td></tr><tr><td style="vertical-align:bottom;white-space:nowrap;">Q1</td><td style="text-align:right;vertical-align:bottom;white-space:nowrap;">100</td><td style="text-align:right;vertical-align:bottom;white-space:nowrap;">30</td></tr><tr><td style="vertical-align:bottom;white-space:nowrap;">Q2</td><td style="text-align:right;vertical-align:bottom;white-space:nowrap;">200</td><td style="text-align:right;vertical-align:bottom;white-space:nowrap;">60</td></tr></table>
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 52-combination-charts-and-html
```

The files are written to `artifacts/features/52-combination-charts-and-html`. [All samples](../README.md)
