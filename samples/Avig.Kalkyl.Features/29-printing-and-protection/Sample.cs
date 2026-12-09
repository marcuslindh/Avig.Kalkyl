namespace Avig.Kalkyl.Features;

/// <summary>Page setup and sheet protection.</summary>
public sealed class PrintingSample : FeatureSample
{
    public override string Folder => "29-printing-and-protection";

    public override string Title => "Printing and protection";

    public override string Description => """
        `PageSetup` is Excel's Page Layout tab: orientation, paper, fit to pages, margins, print area, rows repeated
        on every page, page breaks, and headers and footers with page numbers. `SheetProtection` locks the sheet
        with Excel's own password hash; cells marked `Unlock` stay open for input.
        """;

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet report = SampleData.Check(book.AddSheet("Report"));
        report["A1"] = Cell.Of("Sales & costs").Bold().FontSize(14);
        report["A2"] = Cell.Of("Item").Bold();
        report["B2"] = Cell.Of("Amount").Bold();
        report["A3"] = "Discount";
        report["B3"] = Cell.Of(0.1).Unlock().Background("#FFF2CC").NumberFormat("0%");   // the one cell users may change
        report["C3"] = "← you may change this";
        report["A4"] = "Price";
        report["B4"] = 1200;
        report["A5"] = "To pay";
        report["B5"] = Cell.FromFormula("B4*(1-B3)");
        report.SetColumnWidth(0, 14);

        report.PageSetup = new PageSetup
        {
            Orientation = PageOrientation.Landscape,
            Paper = PaperSize.A4,
            FitToWidth = 1,                                 // every column on one page wide …
            FitToHeight = 0,                                // … as many pages tall as it takes
            Margins = PageMargins.Narrow,
            PrintArea = "A1:C200",
            RepeatRows = "1:2",                             // the headings on every page
            Header = new HeaderFooter(Center: HeaderFooter.Text("Sales & costs") + " " + HeaderFooter.SheetName),
            Footer = new HeaderFooter(Right: "Page " + HeaderFooter.PageNumber + " of " + HeaderFooter.PageCount),
        };

        report.Protection = new SheetProtection { Password = "change me", FormatColumns = true, Sort = true };

        await book.RecalculateAsync();
        await book.SaveAsync("report.xlsx");
        Console.WriteLine($"Protected: {report.IsProtected}; prints {report.PageSetup.Orientation} on {report.PageSetup.Paper}");
        #endregion
    }
}
