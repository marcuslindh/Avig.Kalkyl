# Fitting, merging, sorting and filtering

`Sort` orders rows as Excel's Sort dialog does, by several keys, with blanks last. `Filter` hides the rows
that do not match, as a filter button does. `MergeCells` merges a block, and `AutoFitColumns` sets the
widths as double-clicking the column edges does, measured with the fonts' widths.

## Code

```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Sales").IsFailure(out string? error, out _, out Worksheet? sales) == true)
{
    Console.WriteLine(error);

    return;
}

sales["A1"] = Cell.Of("Region").Bold();
sales["B1"] = Cell.Of("Representative").Bold();
sales["C1"] = Cell.Of("Amount").Bold();
(string Region, string Representative, double Amount)[] rows = [("North", "Ada Lindqvist", 1200), ("South", "Bo Ek", 950), ("North", "Cecilia Öberg-Hansson", 400), ("East", "Dan Berg", 1800)];

for (int row = 0; row < rows.Length; row++)
{
    sales[row + 1, 0] = rows[row].Region;
    sales[row + 1, 1] = rows[row].Representative;
    sales[row + 1, 2] = Cell.Of(rows[row].Amount).NumberFormat("#,##0");
}

// By region A to Z, the largest amount first within a region; blank cells always go last, as in Excel.
Result sorted = sales.Sort("A2:C5", new SortKey(0), new SortKey(2, Descending: true));

sales["A6"] = Cell.Of("Total").Bold();
sales["C6"] = Cell.FromFormula("SUM(C2:C5)").Bold().NumberFormat("#,##0");
Result merged = sales.MergeCells("A6:B6");          // Invalid when it overlaps cells already merged
await book.RecalculateAsync();

// Show only the rows of 1 000 or more, as a filter button does; the others are hidden.
Result filtered = sales.Filter(2, FilterCriteria.Where(FilterOperator.GreaterThanOrEqual, 1000));
sales.AutoFitColumns();

for (int row = 1; row <= 4; row++)
{
    Console.WriteLine($"{sales[row, 0].Value}, {sales[row, 1].Value}, {sales[row, 2].Value}, hidden: {sales.IsRowHidden(row)}");
}

await book.SaveAsync("sales.xlsx");
```

## Result

`sales.xlsx` in Excel:

![Fitting, merging, sorting and filtering in Excel](result.png)

The console:

```text
East, Dan Berg, 1800, hidden: False
North, Ada Lindqvist, 1200, hidden: False
North, Cecilia Öberg-Hansson, 400, hidden: True
South, Bo Ek, 950, hidden: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 30-fit-merge-sort-filter
```

The files are written to `artifacts/features/30-fit-merge-sort-filter`. [All samples](../README.md)
