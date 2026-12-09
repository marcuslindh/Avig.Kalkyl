namespace Avig.Kalkyl.Features;

/// <summary>Formatted runs in one cell.</summary>
public sealed class RichTextSample : FeatureSample
{
    public override string Folder => "36-rich-text";

    public override string Title => "Rich text";

    public override string Description => """
        `RichText` is text with runs in different formats in one cell: bold, italic, colours, sizes, fonts,
        superscript and subscript. The cell's own font is the runs' default. Reading a cell gives the plain text as
        its value and the runs in `Cell.RichText`.
        """;

    public override string ResultFile => "rich-text.xlsx";

    public override string ResultSheet => "Sheet1";

    public override string ResultRange => "A1:D3";

    public override async Task RunAsync()
    {
        #region sample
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
        #endregion
    }
}
