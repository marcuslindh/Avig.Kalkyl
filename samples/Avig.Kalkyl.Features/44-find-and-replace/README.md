# Find and replace

`Find`, `FindAll` and `Replace` work as Excel's Find and Replace dialog: in formulas or in the values shown,
in notes, with Excel's wildcards (`*`, `?`, `~`), whole cells or parts, with or without case. A replacement
that would break a formula changes nothing and is Invalid.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet sheet = SampleData.Check(book.AddSheet("Prices"));
Worksheet rates = SampleData.Check(book.AddSheet("Rates"));
rates["A1"] = 1.1;
sheet["A1"] = Cell.Of("Product").Bold();
sheet["B1"] = Cell.Of("Price").Bold();
sheet["C1"] = Cell.Of("With rate").Bold();
string[] products = ["Chair", "Desk (old)", "Lamp (old)", "Total"];

for (int row = 1; row <= products.Length; row++)
{
    sheet[row, 0] = products[row - 1];
    sheet[row, 1] = row * 100;
    sheet[row, 2] = Cell.FromFormula($"B{row + 1}*Rates!A1");
}

// Excel's wildcards: * any characters, ? one, ~ before either to find it as itself.
const string Outdated = "*(old)";

foreach (CellAddress cell in sheet.FindAll(Outdated, new FindOptions { MatchEntireCell = true }))
{
    Console.WriteLine($"Found {cell}");
}

if (sheet.Replace(" (old)", "").IsSuccess(out int replaced) == true)   // text in the cells, and in formulas
{
    Console.WriteLine($"Replaced in {replaced} cells");
}


Worksheet prices = SampleData.Check(book.AddSheet("Prices2027"));
prices["A1"] = 1.2;
book.Replace("Rates!", "Prices2027!");                         // every sheet; Invalid if a formula would break
Console.WriteLine(sheet["C2"].Formula);

if (sheet.Find("Total", new FindOptions { LookIn = FindIn.Values, MatchCase = true }).IsSuccess(out CellAddress total) == true)
{
    Console.WriteLine($"Total is in {total}");
}

await book.RecalculateAsync();
await book.SaveAsync("prices.xlsx");
```

## Result

`prices.xlsx` in Excel:

![Find and replace in Excel](result.png)

The console:

```text
Found A3
Found A4
Replaced in 2 cells
B2*Prices2027!A1
Total is in A5
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 44-find-and-replace
```

The files are written to `artifacts/features/44-find-and-replace`. [All samples](../README.md)
