namespace Avig.Kalkyl.Features;

/// <summary>Excel's cell styles and the theme.</summary>
public sealed class NamedStylesSample : FeatureSample
{
    public override string Folder => "38-named-styles-and-themes";

    public override string Title => "Named styles and themes";

    public override string Description => """
        `NamedStyle` gives a cell one of Excel's cell styles (Title, Heading 1–4, Good, Bad, Neutral, Total …) or a
        style of your own, which shows in Excel's gallery under its name. `Workbook.Theme` sets the workbook's
        colours and fonts; theme colours from `ThemeColors` follow the theme.
        """;

    public override string ResultFile => "styles.xlsx";

    public override string ResultSheet => "Budget";

    public override string ResultRange => "A1:C9";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Budget"));
        book.Theme = Theme.Office2023 with { Accent1 = "#7030A0" };      // the workbook's colours and fonts

        sheet["A1"] = Cell.Of("Budget 2026").Named(NamedStyle.Title);
        sheet["A3"] = Cell.Of("Costs").Named(NamedStyle.Heading2);
        sheet["A4"] = "Sold";
        sheet["B4"] = Cell.Of(1200).Named(NamedStyle.Good);
        sheet["A5"] = "Returned";
        sheet["B5"] = Cell.Of(-300).Named(NamedStyle.Bad);
        sheet["A6"] = "Net";
        sheet["B6"] = Cell.FromFormula("B4+B5").Named(NamedStyle.Total);

        NamedStyle note = new("Fine print", new Style { Italic = true, FontColor = ThemeColors.Accent1 });
        sheet["A8"] = Cell.Of("Figures in thousands").Named(note);   // in the gallery under its own name
        sheet["A9"] = Cell.Of("Purple").Background(ThemeColors.Accent1).FontColor(ThemeColors.Background1);
        sheet.SetColumnWidth(0, 16);

        Console.WriteLine($"Theme {book.Theme.Name}, accent 1 {book.Theme.Accent1}, body font {book.Theme.MinorFont}");
        await book.RecalculateAsync();
        await book.SaveAsync("styles.xlsx");
        #endregion
    }
}
