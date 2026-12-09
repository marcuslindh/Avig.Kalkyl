namespace Avig.Kalkyl.Features;

/// <summary>Reading and changing a chart a file has.</summary>
public sealed class ChartEditSample : FeatureSample
{
    public override string Folder => "47-changing-charts-of-a-file";

    public override string Title => "Changing the charts of a file";

    public override string Description => """
        `ReadChart` reads a chart of a file: its title, types and series. `SetChartTitle`, `SetChartSeries`,
        `SetChartType` and the rest change only what they set, so the chart keeps the look its author gave it.
        """;

    public override string Prepared => "The sample starts from `sales.xlsx`: amounts for 2025 and 2026 by month and a column chart of 2025.";

    public override string ResultFile => "sales.xlsx";

    public override string ResultSheet => "Sales";

    public override string ResultRange => "A1:L18";

    public override async Task PrepareAsync()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Sales"));
        sheet["A1"] = "Month";
        sheet["B1"] = "2025";
        sheet["C1"] = "2026";

        for (int month = 0; month < 12; month++)
        {
            sheet[month + 1, 0] = SampleData.Months[month];
            sheet[month + 1, 1] = 100 + (month * 10);
            sheet[month + 1, 2] = 120 + (month * 14);
        }

        SampleData.Check(sheet.AddChart(new Chart(ChartType.Column) { Title = "Sales", Series = [new ChartSeries("2025", "B2:B13", "A2:A13", "#9DB9F6")], Legend = LegendPosition.Bottom }, "E2:L18"));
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

        if (sheet.ReadChart(chart).IsSuccess(out ChartDetails? details) == true)
        {
            Console.WriteLine($"{details.Title}: {details.Types[0]}, values {details.Series[0].Values}");
        }

        // The chart keeps its look: only what is set changes.
        sheet.SetChartTitle(chart, "Sales 2026");
        sheet.SetChartSeries(chart, 0, new ChartSeries("2026", "C2:C13", "A2:A13"));
        sheet.SetChartType(chart, ChartType.Line);           // column, bar, line, area, pie, doughnut

        if (sheet.ReadChart(chart).IsSuccess(out ChartDetails? changed) == true)
        {
            Console.WriteLine($"{changed.Title}: {changed.Types[0]}, values {changed.Series[0].Values}");
        }

        await book.SaveAsync("sales.xlsx");
        #endregion
    }
}
