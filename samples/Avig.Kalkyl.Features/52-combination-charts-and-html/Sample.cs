namespace Avig.Kalkyl.Features;

/// <summary>A series of its own type, and HTML.</summary>
public sealed class ComboHtmlSample : FeatureSample
{
    public override string Folder => "52-combination-charts-and-html";

    public override string Title => "Combination charts and HTML";

    public override string Description => """
        `SetChartSeriesType` gives one series of a file's chart its own type (Change Series Chart Type), which makes
        a combination chart. `ToHtml` gives cells as an HTML table with inline styles, for a web page or an e-mail,
        and `SaveAsHtmlAsync` a whole page.
        """;

    public override string Prepared => "The sample starts from `sales.xlsx`: sales and margin by quarter, with a column chart of both.";

    public override string ResultFile => "sales.xlsx";

    public override string ResultSheet => "Sales";

    public override string ResultRange => "A1:L18";

    public override async Task PrepareAsync()
    {
        Workbook book = Workbook.Create();
        Worksheet sales = SampleData.Check(book.AddSheet("Sales"));
        sales["A1"] = Cell.Of("Quarter").Bold();
        sales["B1"] = Cell.Of("Sales").Bold();
        sales["C1"] = Cell.Of("Margin").Bold();

        for (int row = 1; row <= 4; row++)
        {
            sales[row, 0] = "Q" + row;
            sales[row, 1] = Cell.Of(row * 100).NumberFormat("#,##0");
            sales[row, 2] = Cell.Of(row * 30).NumberFormat("#,##0");
        }

        SampleData.Check(sales.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries("Sales", "B2:B5", "A2:A5"), new ChartSeries("Margin", "C2:C5", "A2:A5")], Legend = LegendPosition.Bottom }, "E2:L18"));
        SampleData.Check(await book.SaveAsync("sales.xlsx"));
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

        if (opened.IsFailure(out _, out _, out Workbook? book) == true)
        {
            return;
        }

        Worksheet sheet = book.Sheets[0];
        string chart = sheet.Drawings.First(drawing => drawing.Kind == DrawingKind.Chart).Name;

        // Columns with a line: one series gets its own type (Change Series Chart Type).
        sheet.SetChartSeriesType(chart, 1, ChartType.Line);

        // The cells as an HTML table with inline styles, for a page or an e-mail.
        string table = sheet.ToHtml("A1:C3");
        Console.WriteLine(table);

        await using (FileStream page = File.Create("sales.html"))
        {
            await sheet.SaveAsHtmlAsync(page);
        }

        await book.SaveAsync("sales.xlsx");
        #endregion
    }
}
