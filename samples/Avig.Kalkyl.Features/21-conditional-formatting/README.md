# Conditional formatting

`AddConditionalFormat` adds the rules of Excel's Conditional Formatting menu: compare a cell with a value
or a formula, a formula of your own, text that contains something, top and bottom, above and below
average, duplicates, colour scales, data bars and icon sets. A rule's style may set bold, italic,
underline, font colour, fill and number format.

The sample starts from `budget.xlsx`: Month, Amount, Target and a Note for twelve months.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
{
    return;
}

Style bad = new() { FontColor = "#9C0006", Background = "#FFC7CE" };

Style good = new() { Bold = true, FontColor = "#006100", Background = "#C6EFCE" };

// Amount: green over 7 000, red under the month's target (a formula), and the top three bold.
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 7000, good));
sheet.AddConditionalFormat("B2:B13", ConditionalFormat.WhenFormula("$B2<$C2", bad));
sheet.AddConditionalFormat("D2:D13", ConditionalFormat.WhenTextContains("late", bad));

// Copies of the amounts with a colour scale, data bars and icons.
for (int row = 1; row <= 12; row++)
{
    sheet[row, 4] = Cell.FromFormula($"B{row + 1}").NumberFormat("#,##0");
    sheet[row, 5] = Cell.FromFormula($"B{row + 1}").NumberFormat("#,##0");
    sheet[row, 6] = Cell.FromFormula($"B{row + 1}-C{row + 1}").NumberFormat("#,##0");
}

sheet["E1"] = Cell.Of("Scale").Bold();
sheet["F1"] = Cell.Of("Bars").Bold();
sheet["G1"] = Cell.Of("Over target").Bold();
sheet.AddConditionalFormat("E2:E13", ConditionalFormat.ColorScale("#F8696B", "#FFEB84", "#63BE7B"));
sheet.AddConditionalFormat("F2:F13", ConditionalFormat.DataBar("#638EC6"));
sheet.AddConditionalFormat("G2:G13", ConditionalFormat.IconSet(IconSetKind.ThreeTrafficLights));
sheet.SetColumnWidth(6, 12);

foreach (ConditionalFormatInfo rule in sheet.ConditionalFormats)
{
    Console.WriteLine($"{rule.Type} on {rule.Ranges}");
}

await book.RecalculateAsync();
await book.SaveAsync("budget-rules.xlsx");
```

## Result

`budget-rules.xlsx` in Excel:

![Conditional formatting in Excel](result.png)

The console:

```text
cellIs on B2:B13
expression on B2:B13
containsText on D2:D13
colorScale on E2:E13
dataBar on F2:F13
iconSet on G2:G13
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 21-conditional-formatting
```

The files are written to `artifacts/features/21-conditional-formatting`. [All samples](../README.md)
