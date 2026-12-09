# Copy sheets and ranges

`CopySheet` copies a sheet with everything it has, as Move or Copy, Create a copy does: cells, styles,
rules, charts, pictures, tables (with new names) and the sheet's own names. `CopyRange` is Copy and Paste:
relative references move with the cells, absolute ones stay.

The sample starts from `budget.xlsx`: Month, Amount and Target for twelve months and a total in row 14.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? budget) == false)
{
    return;
}

// A copy with everything the sheet has, last in the workbook.
if (book.CopySheet(budget, "Budget 2028").IsFailure(out error, out _, out Worksheet? next) == true)
{
    Console.WriteLine(error);                       // the name is taken, or the sheet holds a pivot table

    return;
}

// Copy and Paste: relative references move with the cells, absolute ones stay.
Result pasted = next.CopyRange("A1:C14", next, "F1");
next["G2"] = 2600;
await book.RecalculateAsync();
Console.WriteLine($"{string.Join(", ", book.Sheets.Select(sheet => sheet.Name))}; G14 = {next["G14"].Formula} = {next["G14"].Value}");
await book.SaveAsync("budget.xlsx");
```

## Result

`budget.xlsx` in Excel:

![Copy sheets and ranges in Excel](result.png)

The console:

```text
Budget, Budget 2028; G14 = SUM(G2:G13) = 71400
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 31-copy-sheets-and-ranges
```

The files are written to `artifacts/features/31-copy-sheets-and-ranges`. [All samples](../README.md)
