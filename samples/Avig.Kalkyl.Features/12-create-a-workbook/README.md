# Create a workbook in memory

`Workbook.Create` starts an empty workbook; `AddSheet` adds sheets. A sheet is indexed by Excel's address
(`sheet["A1"]`) or by row and column from 0 (`sheet[1, 0]` is A2). Values become cells by themselves, and
`Cell` adds formulas and styles. `RecalculateAsync` calculates the formulas, so the saved file has their
values for programs that do not calculate.

## Code

```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Budget").IsFailure(out string? error, out _, out Worksheet? budget) == true)
{
    Console.WriteLine(error);

    return;
}

budget["A1"] = Cell.Of("Month").Bold();
budget["B1"] = Cell.Of("Amount").Bold();

for (int month = 1; month <= 12; month++)
{
    budget[month, 0] = Cell.Of(new DateOnly(2026, month, 1)).NumberFormat("yyyy-mm");   // row month, column A
    budget[month, 1] = Cell.Of(month * 1000).NumberFormat("#,##0");
}

budget["A14"] = Cell.Of("Total").Bold();
budget["B14"] = Cell.FromFormula("SUM(B2:B13)").Bold().NumberFormat("#,##0");
budget["C14"] = Cell.FromFormula("B14/12").NumberFormat("#,##0 \"a month\"");
budget.SetColumnWidth(0, 14);
budget.SetColumnWidth(1, 12);
budget.SetColumnWidth(2, 14);
budget.FreezePanes(1);
budget.AutoFilter = true;

if (book.AddSheet("Settings").IsSuccess(out Worksheet? settings) == true)
{
    settings["A1"] = 0.25;
    settings.Visibility = SheetVisibility.Hidden;
}

RecalculationReport report = await book.RecalculateAsync();
Console.WriteLine($"{report.Calculated} formulas, total {budget["B14"].Value}");

Result saved = await book.SaveAsync("budget.xlsx");
Console.WriteLine($"Saved: {saved.IsSuccess(out _, out _)}");
```

## Result

`budget.xlsx` in Excel:

![Create a workbook in memory in Excel](result.png)

The console:

```text
2 formulas, total 78000
Saved: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 12-create-a-workbook
```

The files are written to `artifacts/features/12-create-a-workbook`. [All samples](../README.md)
