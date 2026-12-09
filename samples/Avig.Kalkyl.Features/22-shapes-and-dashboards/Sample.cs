namespace Avig.Kalkyl.Features;

/// <summary>Shapes, groups, SVG icons and a gauge.</summary>
public sealed class ShapesSample : FeatureSample
{
    public override string Folder => "22-shapes-and-dashboards";

    public override string Title => "Shapes, groups and dashboards";

    public override string Description => """
        Shapes (rectangles, arrows, text boxes and the rest of Excel's Insert, Shapes) take fills, gradients,
        outlines, shadows, text and links. A `ShapeGroup` moves, resizes and links as one, and SVG icons are
        pictures. With gridlines and headers off the shapes are the page: cards that link to the data, and a
        doughnut chart as a gauge.
        """;

    public override string ResultFile => "dashboard.xlsx";

    public override string ResultSheet => "Dashboard";

    public override string ResultRange => "A1:L12";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet data = SampleData.Check(book.AddSheet("Data"));
        Worksheet sheet = SampleData.Check(book.AddSheet("Dashboard"));
        data["A1"] = "Done";
        data["B1"] = 0.72;
        data["A2"] = "Left";
        data["B2"] = 0.28;

        // No gridlines or headers: the shapes are the page.
        sheet.View = new SheetView { ShowGridLines = false, ShowHeaders = false, TabColor = "#2384F9" };

        // A card: a rounded rectangle with a gradient, a shadow, two lines of text and a link.
        Shape card = new(ShapeKind.RoundedRectangle)
        {
            Fill = Fill.Gradient("#2384F9", "#605776", angle: 45),
            Outline = Outline.None,
            Shadow = new Shadow(),
            CornerRadius = 0.12,
            Text = new ShapeText(
            [
                new TextRun("Projects\n", new TextFont { Size = 11, Color = "#E6ECF5" }),
                new TextRun("24", new TextFont { Size = 26, Bold = true, Color = "#FFFFFF" }),
            ])
            {
                Horizontal = TextAlignment.Left,
                MarginLeft = 16,
            },
            Link = Hyperlink.ToCell("Data", "A1") with { Tooltip = "Open the data" },
            Description = "24 projects",
        };

        sheet.AddShape(card, DrawingBounds.FromPoints(190, 20, 160, 80));   // left, top, width, height
        sheet.AddShape(new Shape(ShapeKind.UpArrow) { Fill = Fill.Solid("#00C5AE"), Outline = Outline.None }, DrawingBounds.FromPoints(365, 30, 30, 60));

        // An SVG icon in a navigation button: shapes and pictures that move, resize and link as one.
        Picture icon = SampleData.Check(Picture.FromSvg("""<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24"><rect x="3" y="3" width="18" height="18" rx="3" fill="#8BFFF7"/></svg>"""u8));

        ShapeGroup button = new(
        [
            GroupItem.Of(new Shape(ShapeKind.RoundedRectangle) { Fill = Fill.Solid("#232D45"), Outline = Outline.None }, DrawingBounds.FromPoints(0, 0, 145, 40)),
            GroupItem.Of(icon with { Description = "Data" }, DrawingBounds.FromPoints(12, 9, 22, 22)),
            GroupItem.Of(new Shape(ShapeKind.TextBox) { Text = new ShapeText("Data", new TextFont { Color = "#FFFFFF" }) { Horizontal = TextAlignment.Left } }, DrawingBounds.FromPoints(42, 0, 100, 40)),
        ])
        {
            Link = Hyperlink.ToCell("Data", "A1"),
        };

        sheet.AddGroup(button, DrawingBounds.FromPoints(20, 20, 145, 40));

        // A gauge: a doughnut with a thick ring, a colour per slice, no border or background.
        Chart gauge = new(ChartType.Doughnut)
        {
            Series = [new ChartSeries("Share", "Data!B1:B2", "Data!A1:A2") { PointColors = ["#00C5AE", "#2E3850"], Outline = Outline.None }],
            HoleSize = 75,
            Legend = LegendPosition.None,
            Background = Fill.None,
            Border = Outline.None,
        };

        Result added = sheet.AddChart(gauge, DrawingBounds.FromPoints(420, 10, 150, 150));
        Console.WriteLine($"{sheet.Drawings.Count} drawings, the gauge added: {added.IsSuccess(out _, out _)}");
        await book.SaveAsync("dashboard.xlsx");
        #endregion
    }
}
