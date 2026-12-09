# Borders and more cell formats

`CellBorder` draws lines on any side of a cell, in Excel's styles and colours. A cell can also have a fill
pattern, strikethrough, rotated text, an indent and shrink to fit.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet sheet = SampleData.Check(book.AddSheet("Sheet1"));

sheet["A1"] = Cell.Of("Total").Bold().Border(CellBorder.Under(BorderStyle.DoubleLine));
sheet["B2"] = Cell.Of(1200).Border(CellBorder.All(BorderStyle.Thin, "#808080"));
sheet["C2"] = Cell.Of("Overdue").WithStyle(new Style
{
    Border = new CellBorder { Left = new BorderLine(BorderStyle.Thick, ThemeColors.Accent2) },
    Pattern = CellPattern.LightUp,                  // stripes in PatternColor over Background
    PatternColor = "#C00000",
    Background = "#FFF2CC",
});
sheet["D2"] = Cell.Of("old price").Strikethrough();
sheet["E1"] = Cell.Of("Quarter").WithStyle(new Style { TextRotation = 45 });
sheet["F2"] = Cell.Of("Sub-item").WithStyle(new Style { Indent = 2 });
sheet["B4"] = Cell.Of("Medium dashed").Border(CellBorder.All(BorderStyle.MediumDashed, "#2F6FED"));
sheet.SetRowHeight(0, 45);
sheet.SetColumnWidth(3, 12);
sheet.SetColumnWidth(5, 12);

Console.WriteLine($"C2: pattern {sheet["C2"].Style.Pattern}, D2 struck through: {sheet["D2"].Style.Strikethrough}");
await book.SaveAsync("borders.xlsx");
```

## Result

`borders.xlsx` in Excel:

![Borders and more cell formats in Excel](result.png)

The console:

```text
C2: pattern LightUp, D2 struck through: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 39-borders-and-cell-formats
```

The files are written to `artifacts/features/39-borders-and-cell-formats`. [All samples](../README.md)
