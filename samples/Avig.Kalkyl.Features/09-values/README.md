# Values

`CellValue` is text, a number, true or false, a date, an error or nothing. Excel stores dates as numbers
with a date format; Kalkyl turns them back into `DateTime`, including the made-up 29 February 1900 and
workbooks that count from 1904. Strings, numbers, booleans and dates convert to a `CellValue` by
themselves, and the `TryGet…` methods read one back.

## Code

```csharp
CellValue text = "Ada";                          // implicit from string, double, int, long, decimal, bool, DateTime, DateOnly
CellValue number = CellValue.Number(42.5);
CellValue date = new DateOnly(2026, 11, 24);
CellValue error = CellValue.Error("#N/A");
CellValue nothing = CellValue.Empty;

foreach (CellValue value in new[] { text, number, date, error, nothing, CellValue.Bool(true) })
{
    string kind = value.Kind switch
    {
        CellKind.Text => "text",
        CellKind.Number => "a number",
        CellKind.Bool => "true or false",
        CellKind.Date => "a date",
        CellKind.Error => "an error",
        _ => "empty",
    };

    Console.WriteLine($"'{value}' is {kind}");
}

if (number.TryGetNumber(out double amount) == true && date.TryGetDate(out DateTime day) == true && error.TryGetError(out string? code) == true)
{
    Console.WriteLine($"{amount}, {day:yyyy-MM-dd}, {code}");
}

Console.WriteLine($"A cell holds at most {CellValue.MaxTextLength} characters; empty: {nothing.IsEmpty}");
```

## Result

The console:

```text
'Ada' is text
'42.5' is a number
'2026-11-24T00:00:00' is a date
'#N/A' is an error
'' is empty
'TRUE' is true or false
42.5, 2026-11-24, #N/A
A cell holds at most 32767 characters; empty: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 09-values
```

The files are written to `artifacts/features/09-values`. [All samples](../README.md)
