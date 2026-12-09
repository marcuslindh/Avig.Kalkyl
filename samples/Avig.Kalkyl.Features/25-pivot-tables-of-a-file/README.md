# Pivot tables of a file

`PivotTables` and `PivotCaches` list what a file has: each table's sheet and cells, each cache's source,
rows and fields. Put new figures in the source and set `RefreshPivotTablesOnOpen`, and Excel refreshes
every pivot table when it opens the file: a template with pivot tables, filled from a program.

The sample starts from `template.xlsx`: the sales figures and a pivot table SalesByRegion on the sheet Pivots.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("template.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Data").IsSuccess(out Worksheet? data) == false)
{
    return;
}

foreach (PivotTableInfo table in book.PivotTables)
{
    Console.WriteLine($"{table.Name} on {table.Sheet}, {table.Location}");
}

foreach (PivotCacheInfo cache in book.PivotCaches)
{
    Console.WriteLine($"{cache.Source}: {cache.RecordCount} rows, {string.Join(", ", cache.Fields)}");
}

data.SetValue(1, 4, 125_000);                   // new figures in the source
book.RefreshPivotTablesOnOpen = true;           // Excel refreshes every pivot cache when it opens the file
await book.SaveAsync("sales-2027.xlsx");
```

## Result

The console:

```text
SalesByRegion on Pivots, A3:B6
'Data'!A1:F49: 48 rows, Year, Month, Region, Product, Sales, Units
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 25-pivot-tables-of-a-file
```

The files are written to `artifacts/features/25-pivot-tables-of-a-file`. [All samples](../README.md)
