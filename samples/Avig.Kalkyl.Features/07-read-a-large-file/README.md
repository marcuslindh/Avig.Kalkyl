# Read a large file row by row

`XlsxReader` keeps one row in memory at a time. A row is a snapshot: `row[column]` is a `Cell` (an empty
one past the last cell), and the `TryGet…` methods convert as Excel would show the value. Empty rows in
the file are skipped; `Row.Index` is the row's real position.

The sample starts from `big.xlsx`, a sheet Sales with a product, units, a date and whether it is paid on each row.

## Code

```csharp
Result<XlsxReader> opened = await XlsxReader.OpenAsync("big.xlsx");

if (opened.IsFailure(out string? error, out _, out XlsxReader? reader) == true)
{
    Console.WriteLine(error);

    return;
}

await using (reader)
{
    foreach (SheetInfo info in reader.Sheets)
    {
        Console.WriteLine($"{info.Index}: {info.Name} ({info.Visibility})");
    }

    if (reader.Sheet("Sales").IsSuccess(out SheetReader? sheet) == true)   // or reader.Sheet(0)
    {
        await foreach (Row row in sheet.ReadRowsAsync())
        {
            if (row.Index == 0 || row.IsEmpty == true)
            {
                continue;   // the header, and rows that are there but hold nothing
            }

            if (row.TryGetText(0, out string? product) == true
                && row.TryGetNumber(1, out double units) == true
                && row.TryGetDate(2, out DateTime soldOn) == true
                && row.TryGetBool(3, out bool paid) == true)
            {
                Console.WriteLine($"{product}: {units} on {soldOn:yyyy-MM-dd}, paid {paid}; E is empty: {row[4].IsEmpty}");
            }
        }
    }
}
```

## Result

The console:

```text
0: Sales (Visible)
Product 1: 4 on 2026-03-01, paid True; E is empty: True
Product 2: 8 on 2026-03-02, paid False; E is empty: True
Product 3: 12 on 2026-03-03, paid True; E is empty: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 07-read-a-large-file
```

The files are written to `artifacts/features/07-read-a-large-file`. [All samples](../README.md)
