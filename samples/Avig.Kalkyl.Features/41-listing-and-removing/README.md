# Listing and removing

A sheet lists its notes, comments, links, conditional formats and data validations, the file's own and those
added, and removes them: a note or a link by its cell, rules over a range (a rule keeps the cells outside
it), as Excel's Clear and Delete do.

The sample starts from `review.xlsx`: a sheet with a note, a link, a rule and a validation.

## Code

```csharp
Result<Workbook> opened = await Workbook.OpenAsync("review.xlsx");

if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
{
    return;
}

Worksheet sheet = book.Sheets[0];

foreach (ConditionalFormatInfo rule in sheet.ConditionalFormats)
{
    Console.WriteLine($"Rule: {rule.Type} on {rule.Ranges}");
}

Console.WriteLine($"{sheet.Notes.Count} note, {sheet.Hyperlinks.Count} link, {sheet.DataValidations.Count} validation");

sheet.ClearConditionalFormats("B10:B20");           // the rule keeps B2:B9
sheet.ClearDataValidation("C2:C20");
sheet.RemoveNote("D2");
sheet.RemoveHyperlink("A1");
Console.WriteLine($"Remove a comment that is not there: {sheet.RemoveComment("E5").Status}");

Console.WriteLine($"Now: rule on {sheet.ConditionalFormats[0].Ranges}, {sheet.Notes.Count} notes, {sheet.Hyperlinks.Count} links, {sheet.DataValidations.Count} validations");
await book.SaveAsync("review.xlsx");
```

## Result

The console:

```text
Rule: cellIs on B2:B20
1 note, 1 link, 1 validation
Remove a comment that is not there: NotFound
Now: rule on B2:B9, 0 notes, 0 links, 0 validations
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 41-listing-and-removing
```

The files are written to `artifacts/features/41-listing-and-removing`. [All samples](../README.md)
