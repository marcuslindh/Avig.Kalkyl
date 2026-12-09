# Rich text

`RichText` is text with runs in different formats in one cell: bold, italic, colours, sizes, fonts,
superscript and subscript. The cell's own font is the runs' default. Reading a cell gives the plain text as
its value and the runs in `Cell.RichText`.

## Code

```csharp
Workbook book = Workbook.Create();
Worksheet sheet = SampleData.Check(book.AddSheet("Sheet1"));

RichText total = new(
    new RichTextRun("Total: "),
    new RichTextRun("1 600 kr") { Bold = true, FontColor = "#C00000" },
    new RichTextRun(" (incl. VAT"),
    new RichTextRun("1") { Superscript = true },
    new RichTextRun(")"));

sheet["A1"] = Cell.FromRichText(total).FontSize(14);    // the cell's font is the runs' default
sheet["A3"] = Cell.FromRichText(new RichText(new RichTextRun("H"), new RichTextRun("2") { Subscript = true }, new RichTextRun("O is "), new RichTextRun("water") { Italic = true, FontColor = "#2F6FED" }));

Cell read = sheet["A1"];
Console.WriteLine(read.Value);                           // the plain text
Console.WriteLine($"Runs: {read.RichText!.Runs.Count}, the second bold: {read.RichText.Runs[1].Bold}");
await book.SaveAsync("rich-text.xlsx");
```

## Result

`rich-text.xlsx` in Excel:

![Rich text in Excel](result.png)

The console:

```text
Total: 1 600 kr (incl. VAT1)
Runs: 5, the second bold: True
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 36-rich-text
```

The files are written to `artifacts/features/36-rich-text`. [All samples](../README.md)
