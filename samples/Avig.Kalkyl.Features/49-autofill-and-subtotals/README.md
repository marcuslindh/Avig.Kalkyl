# AutoFill and subtotals

`AutoFill` continues a series as dragging the fill handle does: months and weekdays in the workbook's
language, numbers along the straight line through the examples, dates, text with a number at the end, and
formulas with their references moved. `Subtotal` is Data, Subtotal: a total row under each group, a grand
total and the outline to fold them.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet sheet = SampleData.Check(book.AddSheet("Sales"));
sheet["A1"] = Cell.Of("Month").Bold();
sheet["B1"] = Cell.Of("Region").Bold();
sheet["C1"] = Cell.Of("Sales").Bold();
sheet["D1"] = Cell.Of("Item").Bold();
sheet.SetColumnWidth(1, 14);

sheet["A2"] = "Jan";                                  // Jan, Feb, Mar … in Workbook.Culture's language
sheet.AutoFill("A2", "A2:A7");
sheet["C2"] = 100;
sheet["C3"] = 120;
sheet.AutoFill("C2:C3", "C2:C7");                     // 100, 120, 140 … the straight line through them
sheet["D2"] = "Item 1";
sheet.AutoFill("D2", "D2:D7");                        // Item 2, Item 3 …
sheet["B2"] = "North";
sheet.AutoFill("B2", "B2:B4");                        // text without a number is copied
sheet["B5"] = "South";
sheet.AutoFill("B5", "B5:B7");

// Data, Subtotal: a total under each region, a grand total, and the outline to fold them.
if (sheet.Subtotal("A1:D7", groupBy: 1, SubtotalFunction.Sum, totalColumns: [2]).IsSuccess(out int added) == true)
{
    Console.WriteLine($"{added} rows added");
}

await book.RecalculateAsync();

foreach (Row row in sheet.Rows.Where(row => row[2].Formula is not null))
{
    Console.WriteLine($"Row {row.Index + 1}: {row[1].Value} = {row[2].Formula} = {row[2].Value}");
}

await book.SaveAsync("sales.xlsx");
```

## Result

`sales.xlsx` in Excel:

![AutoFill and subtotals in Excel](result.png)

The console:

```text
3 rows added
Row 5: North Total = SUBTOTAL(9,C2:C4) = 360
Row 9: South Total = SUBTOTAL(9,C6:C8) = 540
Row 10: Grand Total = SUBTOTAL(9,C2:C8) = 900
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 49-autofill-and-subtotals
```

The files are written to `artifacts/features/49-autofill-and-subtotals`. [All samples](../README.md)
