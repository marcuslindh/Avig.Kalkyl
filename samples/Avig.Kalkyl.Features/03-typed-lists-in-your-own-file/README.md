# Typed lists in a file you build yourself

`WriteAsync` and `ReadAsync` are also extension methods on a `SheetWriter` and a `SheetReader`, so a typed
list can share a file with other sheets and get frozen panes or a filter first. `WriteAsync` takes an
`IEnumerable<T>` or an `IAsyncEnumerable<T>`, which is written as it arrives, for example straight from a
database.

## Code

```csharp
if ((await XlsxWriter.CreateAsync("export.xlsx")).IsSuccess(out XlsxWriter? writer) == true)
{
    await using (writer)
    {
        // A sheet with settings of its own, then the typed rows: a header row and one row per item.
        if ((await writer.AddSheetAsync("Customers")).IsSuccess(out SheetWriter? sheet) == true)
        {
            sheet.FreezePanes(1);
            sheet.EnableAutoFilter();
            await sheet.WriteAsync(SampleData.LoadCustomers());
        }

        // An IAsyncEnumerable is written as it arrives.
        if ((await writer.AddSheetAsync("Stream")).IsSuccess(out SheetWriter? streamed) == true)
        {
            await streamed.WriteAsync(SampleData.LoadCustomersAsync());
        }
    }
}

if ((await XlsxReader.OpenAsync("export.xlsx")).IsSuccess(out XlsxReader? reader) == true)
{
    await using (reader)
    {
        if (reader.Sheet("Stream").IsSuccess(out SheetReader? sheet) == true)
        {
            await foreach (Result<Customer> row in sheet.ReadAsync<Customer>())
            {
                if (row.IsSuccess(out Customer? customer) == true)
                {
                    Console.WriteLine(customer.Name);
                }
            }
        }
    }
}
```

## Result

`export.xlsx` in Excel:

![Typed lists in a file you build yourself in Excel](result.png)

The console:

```text
Ada Lovelace
Alan Turing
Grace Hopper
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 03-typed-lists-in-your-own-file
```

The files are written to `artifacts/features/03-typed-lists-in-your-own-file`. [All samples](../README.md)
