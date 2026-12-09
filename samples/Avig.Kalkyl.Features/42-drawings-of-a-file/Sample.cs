namespace Avig.Kalkyl.Features;

/// <summary>Moving and removing the pictures and charts of a file.</summary>
public sealed class DrawingsSample : FeatureSample
{
    public override string Folder => "42-drawings-of-a-file";

    public override string Title => "Pictures and charts of a file";

    public override string Description => """
        `Drawings` lists the pictures, charts and shapes of a sheet, the file's own included, with their names and
        the cells they cover. `MoveDrawing` puts one over other cells and `RemoveDrawing` takes one away; the rest
        of the drawing stays as the file had it.
        """;

    public override string Prepared => "The sample starts from `dashboard.xlsx`: the budget with a chart and the logo.";

    public override string ResultFile => "dashboard.xlsx";

    public override string ResultSheet => "Budget";

    public override string ResultRange => "A1:M18";

    public override async Task PrepareAsync()
    {
        Workbook book = SampleData.Budget();
        Worksheet sheet = book.Sheets[0];
        SampleData.Check(sheet.AddChart(new Chart(ChartType.Column) { Title = "Amount", Series = [new ChartSeries("Amount", "B2:B13", "A2:A13")] }, "A16:F30"));
        SampleData.Check(sheet.AddPicture(SampleData.LogoPicture(), "F1"));
        await book.RecalculateAsync();
        SampleData.Check(await book.SaveAsync("dashboard.xlsx"));
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("dashboard.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
        {
            return;
        }

        Worksheet sheet = book.Sheets[0];

        foreach (DrawingInfo drawing in sheet.Drawings)
        {
            Console.WriteLine($"{drawing.Name}: {drawing.Kind} over {drawing.Area}");
        }

        string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;
        string picture = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Picture).Name;
        sheet.MoveDrawing(chart, "F2:M18");
        sheet.RemoveDrawing(picture);

        Console.WriteLine($"Now {sheet.Drawings.Count} drawing over {sheet.Drawings[0].Area}");
        await book.SaveAsync("dashboard.xlsx");
        #endregion
    }
}
