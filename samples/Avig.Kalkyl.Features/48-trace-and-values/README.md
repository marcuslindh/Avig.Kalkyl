# Tracing formulas and keeping only values

`Precedents` gives the cells a formula reads, and `Dependents` the formulas that read a cell, directly or all
the way, as Formulas, Trace Precedents and Trace Dependents do. `ConvertToValues` keeps the values and drops
the formulas, as Paste Values: a copy to send on.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet budget = SampleData.Check(book.AddSheet("Budget"));
budget["B2"] = 100;
budget["B3"] = 200;
budget["B4"] = Cell.FromFormula("B2+B3");
budget["B5"] = 50;
budget["B6"] = Cell.FromFormula("B4*2+B5");
await book.RecalculateAsync();

foreach (SheetRange range in budget.Precedents("B6", direct: false))
{
    Console.WriteLine($"B6 reads {range}");
}

foreach (FoundCell cell in budget.Dependents("B2", direct: false))
{
    Console.WriteLine($"B2 is read by {cell.Sheet.Name}!{cell.Cell}");
}

// A copy to send on: the numbers stay, the formulas go (Paste Values).
int replaced = book.ConvertToValues();
Console.WriteLine($"{replaced} formulas became values; B6 is {budget["B6"].Value}, formula: '{budget["B6"].Formula}'");
await book.SaveAsync("budget-values.xlsx");
```

## Result

The console:

```text
B6 reads Budget!B5
B6 reads Budget!B4
B6 reads Budget!B3
B6 reads Budget!B2
B2 is read by Budget!B4
B2 is read by Budget!B6
2 formulas became values; B6 is 650, formula: ''
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 48-trace-and-values
```

The files are written to `artifacts/features/48-trace-and-values`. [All samples](../README.md)
