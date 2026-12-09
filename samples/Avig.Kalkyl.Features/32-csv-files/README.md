# CSV files

`ImportCsvAsync` reads a CSV file into a sheet: the separator is found from the first line, and numbers and
dates are read in the culture given. A field that starts with = never becomes a formula. `ExportCsvAsync`
writes a sheet as CSV; `EscapeFormulas` guards against CSV injection when the file is opened in Excel.

The sample starts from `customers.csv`, written with semicolons and Swedish decimal commas.

## Code

```csharp
Workbook book = Workbook.Create();

if (book.AddSheet("Customers").IsFailure(out string? error, out _, out Worksheet? customers) == true)
{
    Console.WriteLine(error);

    return;
}

// The separator is found from the first line; numbers and dates are read in the culture given.
CsvOptions swedish = new() { Culture = CultureInfo.GetCultureInfo("sv-SE") };

if ((await customers.ImportCsvAsync("customers.csv", swedish)).IsFailure(out error, out _) == true)
{
    Console.WriteLine(error);                       // NotFound, or a field longer than a cell holds

    return;
}

Console.WriteLine($"C2 is {customers["C2"].Value.Kind}: {customers["C2"].Value}; C4 is {customers["C4"].Value.Kind}: {customers["C4"].Value}");
customers.AutoFitColumns();
await book.SaveAsync("customers.xlsx");

Result written = await customers.ExportCsvAsync("customers-copy.csv", new CsvOptions { Delimiter = ',', Culture = CultureInfo.InvariantCulture, EscapeFormulas = true });
Console.WriteLine(await File.ReadAllTextAsync("customers-copy.csv"));
```

## Result

`customers.xlsx` in Excel:

![CSV files in Excel](result.png)

The console:

```text
C2 is Number: 1200.5; C4 is Text: =1+1
Name,City,Balance,Since
Ada Lindqvist,Umeå,1200.5,2024-03-01
Bo Ek,Luleå,-20,2025-01-15
Cecilia Öberg,Kiruna,'=1+1,2025-06-30
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 32-csv-files
```

The files are written to `artifacts/features/32-csv-files`. [All samples](../README.md)
