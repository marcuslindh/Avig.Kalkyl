# Changing tables

`AddTableRow` adds a row under a table's data: the totals row moves down and calculated columns get their
formula. `ResizeTable` gives a table more or fewer rows and columns, and `RemoveTable` turns one back into
cells, as Convert to Range does: formulas that referred to it get the cells instead.

The sample starts from `orders-template.xlsx`: a table Orders (Customer, Amount) with a totals row on the sheet Orders.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("orders-template.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Orders").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

foreach ((string customer, double amount) in new[] { ("Ek AB", 1200.0), ("Lind HB", 640.0) })
{
    // A row under the table's data: the totals row moves down.
    if (sheet.AddTableRow("Orders", [customer, amount]).IsFailure(out error, out _) == true)
    {
        Console.WriteLine(error);                   // Conflict: the row under the table is not empty

        return;
    }
}

// One column more: C1 is its heading. The range takes in the totals row.
sheet["C1"] = "Paid";
if (sheet.ResizeTable("Orders", "A1:C5").IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);
}

await book.RecalculateAsync();

foreach (TableInfo info in book.Tables)
{
    Console.WriteLine($"{info.Name} at {info.Range}: {string.Join(", ", info.Columns)}; total {sheet["B5"].Value}");
}

await book.SaveAsync("orders.xlsx");
```

## Result

`orders.xlsx` in Excel:

![Changing tables in Excel](result.png)

The console:

```text
Orders at A1:C5: Customer, Amount, Paid; total 2740
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 37-changing-tables
```

The files are written to `artifacts/features/37-changing-tables`. [All samples](../README.md)
