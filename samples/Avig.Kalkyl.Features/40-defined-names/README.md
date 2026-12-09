# Defined names

`DefineName` gives a constant, a range or a formula a name, for the whole workbook or one sheet, as
Formulas, Name Manager does. Formulas use the name, and `Names` lists them, the file's own and those added.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet data = SampleData.Check(book.AddSheet("Data"));
Worksheet report = SampleData.Check(book.AddSheet("Report"));

for (int row = 1; row <= 12; row++)
{
    data[row, 1] = row * 100;
}

book.DefineName("VAT", "0.25");
book.DefineName("Sales", "Data!$B$2:$B$13");
book.DefineName("Region", "\"North\"", report);           // local to the sheet

report["A1"] = "With VAT";
report["B1"] = Cell.FromFormula("SUM(Sales)*(1+VAT)");
report["A2"] = "Region";
report["B2"] = Cell.FromFormula("Region");

foreach (DefinedNameInfo name in book.Names)
{
    Console.WriteLine($"{name.Name} = {name.Formula} ({name.Sheet ?? "workbook"})");
}

await book.RecalculateAsync();
Console.WriteLine($"{report["B1"].Value} {report["B2"].Value}");
await book.SaveAsync("names.xlsx");
```

## Result

`names.xlsx` in Excel:

![Defined names in Excel](result.png)

The console:

```text
VAT = 0.25 (workbook)
Sales = Data!$B$2:$B$13 (workbook)
Region = "North" (Report)
9750 North
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 40-defined-names
```

The files are written to `artifacts/features/40-defined-names`. [All samples](../README.md)
