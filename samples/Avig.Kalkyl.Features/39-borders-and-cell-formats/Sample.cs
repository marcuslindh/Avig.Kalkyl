namespace Avig.Kalkyl.Features;

/// <summary>Borders, patterns, rotation and indents.</summary>
public sealed class BordersSample : FeatureSample
{
    public override string Folder => "39-borders-and-cell-formats";

    public override string Title => "Borders and more cell formats";

    public override string Description => """
        `CellBorder` draws lines on any side of a cell, in Excel's styles and colours. A cell can also have a fill
        pattern, strikethrough, rotated text, an indent and shrink to fit.
        """;

    public override string ResultFile => "borders.xlsx";

    public override string ResultSheet => "Sheet1";

    public override string ResultRange => "A1:F4";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Sheet1"));

        sheet["A1"] = Cell.Of("Total").Bold().Border(CellBorder.Under(BorderStyle.DoubleLine));
        sheet["B2"] = Cell.Of(1200).Border(CellBorder.All(BorderStyle.Thin, "#808080"));
        sheet["C2"] = Cell.Of("Overdue").WithStyle(new Style
        {
            Border = new CellBorder { Left = new BorderLine(BorderStyle.Thick, ThemeColors.Accent2) },
            Pattern = CellPattern.LightUp,                  // stripes in PatternColor over Background
            PatternColor = "#C00000",
            Background = "#FFF2CC",
        });
        sheet["D2"] = Cell.Of("old price").Strikethrough();
        sheet["E1"] = Cell.Of("Quarter").WithStyle(new Style { TextRotation = 45 });
        sheet["F2"] = Cell.Of("Sub-item").WithStyle(new Style { Indent = 2 });
        sheet["B4"] = Cell.Of("Medium dashed").Border(CellBorder.All(BorderStyle.MediumDashed, "#2F6FED"));
        sheet.SetRowHeight(0, 45);
        sheet.SetColumnWidth(3, 12);
        sheet.SetColumnWidth(5, 12);

        Console.WriteLine($"C2: pattern {sheet["C2"].Style.Pattern}, D2 struck through: {sheet["D2"].Style.Strikethrough}");
        await book.SaveAsync("borders.xlsx");
        #endregion
    }
}
