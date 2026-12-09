# Export and import a list of objects

Mark a `partial` class with `[KalkylRow]` and the source generator writes the code that turns an object
into a row and a row back into an object, at compile time (no reflection). `[KalkylColumn]` sets the
header, order, number format and width; `[KalkylIgnore]` leaves a property out. `Xlsx.WriteAsync` writes
a whole list as a file, and `Xlsx.ReadAsync` reads it back row by row: a bad cell gives a failed result
for that row, and reading goes on. The `Customer` class is in [SampleData.cs](../SampleData.cs).

## Code

```csharp
IReadOnlyList<Customer> customers = SampleData.LoadCustomers();

Result written = await Xlsx.WriteAsync("customers.xlsx", customers, "Customers");
Console.WriteLine($"Written: {written.IsSuccess(out _, out _)}");

await foreach (Result<Customer> row in Xlsx.ReadAsync<Customer>("customers.xlsx", "Customers"))
{
    if (row.IsFailure(out string? error, out _, out Customer? customer) == true)
    {
        // Cell B3 (row 2, column 1) in 'Customers', column 'Balance', holds 'abc', which is not a number.
        Console.WriteLine(error);

        continue;
    }

    Console.WriteLine($"{customer.Name}: {customer.Balance} ({customer.Level}, since {customer.Since?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "unknown"})");
}
```

## Result

`customers.xlsx` in Excel:

![Export and import a list of objects in Excel](result.png)

The console:

```text
Written: True
Ada Lovelace: 1234.5 (Gold, since 2024-03-01)
Alan Turing: -20 (Basic, since unknown)
Grace Hopper: 310 (Gold, since 2025-09-15)
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 02-export-and-import-objects
```

The files are written to `artifacts/features/02-export-and-import-objects`. [All samples](../README.md)
