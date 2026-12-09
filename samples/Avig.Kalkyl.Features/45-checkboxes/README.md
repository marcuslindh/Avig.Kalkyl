# Checkboxes in cells

`Checkbox()` makes a cell with TRUE or FALSE a checkbox, as Excel 365's Insert, Checkbox does: a click in the
cell ticks it, and formulas read the value. Excel versions without checkboxes show TRUE and FALSE.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet sheet = SampleData.Check(book.AddSheet("Tasks"));

sheet["A1"] = Cell.Of("Task").Bold();
sheet["B1"] = Cell.Of("Done").Bold();
sheet["A2"] = "Order chairs";
sheet["B2"] = Cell.Of(true).Checkbox();             // ticked; a click in Excel 365 changes it
sheet["A3"] = "Book the room";
sheet["B3"] = Cell.Of(false).Checkbox();
sheet["A4"] = "Send the invitation";
sheet["B4"] = Cell.Of(true).Checkbox();
sheet["D1"] = Cell.Of("Done").Bold();
sheet["D2"] = Cell.FromFormula("COUNTIF(B2:B4,TRUE)&\" of 3\"");
sheet.SetColumnWidth(0, 20);

await book.RecalculateAsync();
Console.WriteLine($"{sheet["D2"].Value}; B3 is a checkbox: {sheet["B3"].Style.Checkbox}");
await book.SaveAsync("tasks.xlsx");
```

## Result

`tasks.xlsx` in Excel:

![Checkboxes in cells in Excel](result.png)

The console:

```text
2 of 3; B3 is a checkbox: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 45-checkboxes
```

The files are written to `artifacts/features/45-checkboxes`. [All samples](../README.md)
