namespace Avig.Kalkyl.Features;

/// <summary>Cells with fonts, fills, number formats and alignment.</summary>
public sealed class CellsAndStylesSample : FeatureSample
{
    public override string Folder => "10-cells-and-styles";

    public override string Title => "Cells and styles";

    public override string Description => """
        A `Cell` is a value, a formula or both, with a `Style`. The fluent methods (`Bold`, `FontColor`,
        `Background`, `NumberFormat`, `Align` …) give a new cell each; a `Style` is a record you build once, vary
        with `with`, and give to any cell. Styles are shared in the file however many cells use them.
        """;

    public override string ResultFile => "styles.xlsx";

    public override string ResultSheet => "Styles";

    public override string ResultRange => "A1:D8";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Styles"));

        // Style is a record: build it once, vary it with `with`, and give it to any cell.
        Style heading = new() { Bold = true, FontSize = 14, FontColor = "#FFFFFF", Background = "#1E2A44" };

        sheet["A1"] = Cell.Of("Report").WithStyle(heading);
        sheet["B1"] = Cell.Of(2026).WithStyle(heading with { FontSize = 12, Horizontal = HorizontalAlignment.Right });

        sheet["A3"] = "Fluent";
        sheet["B3"] = Cell.Of(1234.5)
            .Bold()
            .Italic()
            .Font("Arial")
            .FontSize(12)
            .FontColor("#C00000")
            .Background("#FFF2CC")
            .NumberFormat("#,##0.00 \"kr\"");

        sheet["A4"] = "Underlined";
        sheet["B4"] = Cell.Of("text").Underline().Align(HorizontalAlignment.Center);
        sheet["A5"] = "Percent";
        sheet["B5"] = Cell.Of(0.257).NumberFormat("0.0%");
        sheet["A6"] = "Date";
        sheet["B6"] = Cell.Of(new DateOnly(2026, 12, 24)).NumberFormat("yyyy-mm-dd");
        sheet["A7"] = "Wrapped";
        sheet["B7"] = Cell.Of("A long text that wraps in its cell").Wrap().Align(VerticalAlignment.Top);
        sheet["A8"] = "Formula";
        sheet["B8"] = Cell.FromFormula("B3*2").NumberFormat("#,##0.00");
        sheet.SetColumnWidth(0, 14);
        sheet.SetColumnWidth(1, 22);
        sheet.SetRowHeight(6, 32);

        Cell styled = sheet["B3"];
        Console.WriteLine($"Bold {styled.Style.Bold}, format {styled.Style.NumberFormat}, A3 has the default style: {sheet["A3"].Style.IsDefault}");

        await book.RecalculateAsync();
        await book.SaveAsync("styles.xlsx");
        #endregion
    }
}
