# Pictures and charts of a file

`Drawings` lists the pictures, charts and shapes of a sheet, the file's own included, with their names and
the cells they cover. `MoveDrawing` puts one over other cells and `RemoveDrawing` takes one away; the rest
of the drawing stays as the file had it.

The sample starts from `dashboard.xlsx`: the budget with a chart and the logo.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("dashboard.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];

foreach (DrawingInfo drawing in sheet.Drawings)
{
    Console.WriteLine($"{drawing.Name}: {drawing.Kind} over {drawing.Area}");
}

string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;
string picture = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Picture).Name;
sheet.MoveDrawing(chart, "F2:M18");
sheet.RemoveDrawing(picture);

Console.WriteLine($"Now {sheet.Drawings.Count} drawing over {sheet.Drawings[0].Area}");
await book.SaveAsync("dashboard.xlsx");
```

## Result

`dashboard.xlsx` in Excel:

![Pictures and charts of a file in Excel](result.png)

The console:

```text
Chart 1: Chart over A16:F30
Picture 2: Picture over F1
Now 1 drawing over F2:M18
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 42-drawings-of-a-file
```

The files are written to `artifacts/features/42-drawings-of-a-file`. [All samples](../README.md)
