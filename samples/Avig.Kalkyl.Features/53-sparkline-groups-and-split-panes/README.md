# Changing sparklines and splitting the window

`SparklineGroups` lists the sparkline groups of a sheet, the file's own first, with their settings, cells and
data. `SetSparklines` changes one (colours, type, markers, axis, other data or other cells) and
`RemoveSparklines` takes one away; a group of the file keeps what is not changed, such as its theme colours.
`SplitPanes` splits the window as View, Split does; `SplitRows` and `SplitColumns` read a split a file has.

The sample starts from `sales.xlsx`: three regions by month, a line group in N2:N4 and a column group in O2:O4.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

if (opened.IsFailure(out _, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];

// The file's sparkline groups: settings, cells and data.
foreach (SparklineGroupInfo group in sheet.SparklineGroups)
{
    Console.WriteLine($"{group.Sparklines.Type} over {group.Sparklines.Data} in {group.Location}");
}

// Change a group with `with`: colour, high point, other data (the sparklines follow its rows).
SparklineGroupInfo trend = sheet.SparklineGroups[0];
sheet.SetSparklines(0, trend.Sparklines with { Color = "#00B050", ShowHigh = true, LineWeight = 1.5, Data = "B2:G4" });

// Move a group to other cells, or take one away.
sheet.SetSparklines(1, sheet.SparklineGroups[1].Sparklines with { Type = SparklineType.WinLoss }, "P2:P4");
Console.WriteLine($"Moved to {sheet.SparklineGroups[1].Location}");
sheet.RemoveSparklines(1);

// Split the window after one row and one column (View, Split); FreezePanes unfreezes it.
sheet.SplitPanes(1, 1);
Console.WriteLine($"{sheet.SparklineGroups.Count} group left; split after {sheet.SplitRows} row and {sheet.SplitColumns} column");
await book.SaveAsync("sales.xlsx");
```

## Result

`sales.xlsx` in Excel:

![Changing sparklines and splitting the window in Excel](result.png)

The console:

```text
Line over Sales!B2:M4 in N2:N4
Column over Sales!B2:M4 in O2:O4
Moved to P2:P4
1 group left; split after 1 row and 1 column
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 53-sparkline-groups-and-split-panes
```

The files are written to `artifacts/features/53-sparkline-groups-and-split-panes`. [All samples](../README.md)
