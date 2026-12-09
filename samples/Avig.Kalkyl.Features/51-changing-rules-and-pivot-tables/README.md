# Changing the rules and pivot tables of a file

The conditional formats and data validations of a file are changed by their place in the lists: their cells
and formulas, or taken away; everything else they have stays. `ReadPivotTable` reads a pivot table as a
`PivotTable`; change it with `with` and `ReplacePivotTable` draws it again in its place.

The sample starts from `sales.xlsx`: the sales figures, a rule that makes sales over 2 000 bold, and a pivot table ByRegion.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet data = book.Sheets[0];

// The file's own rule, by its place in the list, keeps what it does not change.
data.SetConditionalFormatFormulas(0, "2500");
data.SetConditionalFormatRange(0, "E2:F49");
Console.WriteLine($"Rule on {data.ConditionalFormats[0].Ranges}: {string.Join(", ", data.ConditionalFormats[0].Formulas)}");

// A pivot table as a PivotTable: add a field, and draw it again in its place.
if (book.ReadPivotTable("ByRegion").IsSuccess(out PivotTable? pivot) == true)
{
    Console.WriteLine($"Rows {string.Join(", ", pivot.Rows)}, values {string.Join(", ", pivot.Values.Select(value => value.Name))}");
    book.ReplacePivotTable("ByRegion", pivot with { Columns = ["Year"] });
}

await book.SaveAsync("sales.xlsx");
```

## Result

`sales.xlsx` in Excel:

![Changing the rules and pivot tables of a file in Excel](result.png)

The console:

```text
Rule on E2:F49: 2500
Rows Region, values Total
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 51-changing-rules-and-pivot-tables
```

The files are written to `artifacts/features/51-changing-rules-and-pivot-tables`. [All samples](../README.md)
