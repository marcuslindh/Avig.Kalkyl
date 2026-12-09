# Addresses and ranges

Rows and columns count from 0 everywhere in the API. `CellAddress` and `CellRange` turn them into Excel's
notation (C2, B2:D10) and back; parsing returns a `Result`, or use `TryParse`.

## Code

```csharp
CellAddress c2 = new(1, 2);                            // row 1, column 2: the cell Excel calls C2
Console.WriteLine(c2);

if (CellAddress.Parse("$AA$10").IsSuccess(out CellAddress parsed) == true)
{
    Console.WriteLine($"row {parsed.Row}, column {parsed.Column}");
}

bool valid = CellAddress.TryParse("XFE1", out _);      // false: past the last column
string name = CellAddress.ColumnName(27);

if (CellAddress.TryParseColumn("AB", out int column) == true)
{
    Console.WriteLine($"{valid} {name} {column} {CellAddress.MaxRows} x {CellAddress.MaxColumns}");
}

CellRange range = new(1, 1, 9, 3);                     // B2:D10

if (CellRange.TryParse("D10:B2", out CellRange same) == true)   // corners in any order
{
    Console.WriteLine($"{range} {range == same} {range.RowCount}x{range.ColumnCount} contains C2: {range.Contains(c2)}");
}
```

## Result

The console:

```text
C2
row 9, column 26
False AB 27 1048576 x 16384
B2:D10 True 9x3 contains C2: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 11-addresses-and-ranges
```

The files are written to `artifacts/features/11-addresses-and-ranges`. [All samples](../README.md)
