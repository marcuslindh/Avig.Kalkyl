# Look at a mapping

The mapping the generator writes is `Customer.KalkylMap`: its columns with their headers, formats and
widths, and the conversion of an object to cells. Generic code can ask for `where T : IKalkylRow<T>`.
The generator reports what it cannot map at compile time (KALK001–KALK004).

## Code

```csharp
KalkylMap<Customer> map = Customer.KalkylMap;

foreach (KalkylColumnInfo column in map.Columns)
{
    Console.WriteLine($"{column.Header}: required {column.Required}, format '{column.NumberFormat}', width {column.Width}");
}

IReadOnlyList<Cell> cells = map.ToCells(new Customer { Name = "Ada", Balance = 10m });
Console.WriteLine(string.Join(" | ", cells.Select(cell => cell.Value.ToString())));
```

## Result

The console:

```text
Name: required True, format '', width 30
Balance: required True, format '#,##0.00', width 12
Since: required False, format 'yyyy-mm-dd', width 12
Level: required True, format '', width 0
Ada | 10 |  | Basic
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 04-look-at-a-mapping
```

The files are written to `artifacts/features/04-look-at-a-mapping`. [All samples](../README.md)
