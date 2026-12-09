# Rows, columns and notes

Rows and columns get heights, widths, hidden and outline levels (Data, Group). `InsertRows`, `DeleteRows`,
`InsertColumns` and `DeleteColumns` move the cells and everything that points to them, as Excel does:
formulas on every sheet, names, tables, merged cells, rules, charts and notes. `AddNote` adds a note, the
yellow box of Review, New Note.

## Code

```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Budget").IsFailure(out string? error, out _, out Worksheet? budget) == true)
{
    Console.WriteLine(error);

    return;
}

budget["A1"] = Cell.Of("Item").Bold();
budget["B1"] = Cell.Of("Amount").Bold();
string[] items = ["Rent", "Power", "Phone", "Travel"];

for (int row = 0; row < items.Length; row++)
{
    budget[row + 1, 0] = items[row];
    budget[row + 1, 1] = (row + 1) * 1000;
    budget[row + 1, 2] = "internal";
}

budget["A6"] = Cell.Of("Total").Bold();
budget["B6"] = Fx.Sum(Fx.Ref("B2:B5"));
budget.SetRowHeight(0, 28);                         // points
budget.SetColumnWidth(0, 18);
budget.GroupRows(1, 4);                             // the items get an outline bar, as Data, Group does
budget.SetColumnHidden(2, true);

if (budget.AddNote("B6", new Note("Checked against the ledger") { Author = "Finance" }).IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);                       // a cell has one note

    return;
}

// Insert a row among the items: the cells below move down, and SUM(B2:B5) grows to SUM(B2:B6).
if (budget.InsertRows(4).IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);

    return;
}

budget["A5"] = "Insurance";
budget["B5"] = 500;
await book.RecalculateAsync();
Console.WriteLine($"{budget["B7"].Formula} = {budget["B7"].Value}; the note is on {budget.Notes[0].Cell}");
await book.SaveAsync("budget-layout.xlsx");
```

## Result

`budget-layout.xlsx` in Excel:

![Rows, columns and notes in Excel](result.png)

The console:

```text
SUM(B2:B6) = 10500; the note is on B7
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 28-rows-columns-and-notes
```

The files are written to `artifacts/features/28-rows-columns-and-notes`. [All samples](../README.md)
