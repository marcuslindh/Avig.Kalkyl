# Typed lists in a workbook

The `[KalkylRow]` types also work in the document model: `Write` puts a header and one row per item anywhere
on a sheet, `WriteTable` makes them an Excel table, `Append` adds rows under the header a sheet has, and
`Read` and `ReadTable` read them back, matched by the headers' names.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet sheet = SampleData.Check(book.AddSheet("Customers"));
Worksheet report = SampleData.Check(book.AddSheet("Report"));
report["B2"] = Cell.Of("Our customers").Bold().FontSize(14);

// A header and one row per item, anywhere on a sheet, or as an Excel table.
sheet.Write(SampleData.LoadCustomers());
report.WriteTable(SampleData.LoadCustomers(), new Table("Customers") { Style = TableStyle.Medium2 }, new CellAddress(3, 1));

// More rows under the header the sheet has, matched by name.
sheet.Append([new Customer { Name = "Katherine Johnson", Balance = 3m }]);

foreach (Result<Customer> row in sheet.Read<Customer>())
{
    if (row.IsSuccess(out Customer? customer) == true)
    {
        Console.WriteLine($"{customer.Name}: {customer.Balance}");
    }
}

IReadOnlyList<Result<Customer>> fromTable = book.ReadTable<Customer>("Customers");
Console.WriteLine($"{fromTable.Count} rows in the table Customers");
await book.SaveAsync("customers.xlsx");
```

## Result

`customers.xlsx` in Excel:

![Typed lists in a workbook in Excel](result.png)

The console:

```text
Ada Lovelace: 1234.5
Alan Turing: -20
Grace Hopper: 310
Katherine Johnson: 3
3 rows in the table Customers
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 46-typed-lists-in-a-workbook
```

The files are written to `artifacts/features/46-typed-lists-in-a-workbook`. [All samples](../README.md)
