namespace Avig.Kalkyl.Features;

/// <summary>Sparklines.</summary>
public sealed class SparklinesSample : FeatureSample
{
    public override string Folder => "27-sparklines";

    public override string Title => "Sparklines";

    public override string Description => """
        `AddSparklines` puts small charts in cells, as Insert, Sparklines does: a line, columns or win/loss, one
        per row or column of the data. A group has markers, its high, low, first, last and negative points in
        colours of their own, an axis, and a scale shared by the group or not.
        """;

    public override string ResultFile => "sales-trends.xlsx";

    public override string ResultSheet => "Sales";

    public override string ResultRange => "A1:O6";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Sales").IsFailure(out string? error, out _, out Worksheet? sales) == true)
        {
            Console.WriteLine(error);

            return;
        }

        string[] regions = ["East", "West", "North"];

        for (int month = 0; month < 12; month++)
        {
            sales[0, month + 1] = Cell.Of(SampleData.Months[month]).Bold();
        }

        for (int row = 0; row < regions.Length; row++)
        {
            sales[row + 1, 0] = Cell.Of(regions[row]).Bold();

            for (int month = 1; month <= 12; month++)
            {
                sales[row + 1, month] = ((row + 1) * 10) + ((month * (row + 3)) % 7) - 3;
            }
        }

        // One line per region in N2:N4, from the twelve months in B2:M4; the highest month in red.
        Sparklines trends = new(SparklineType.Line, "B2:M4") { ShowHigh = true, ShowMarkers = true, LineWeight = 1.5 };

        // One column chart per month under the table, all on the same scale.
        Sparklines months = new(SparklineType.Column, "B2:M4") { MinimumScale = SparklineScale.Group, MaximumScale = SparklineScale.Group, Color = "#14A38B" };

        if (sales.AddSparklines(trends, "N2:N4").IsFailure(out error, out _) == true
            || sales.AddSparklines(months, "B5:M5").IsFailure(out error, out _) == true)
        {
            Console.WriteLine(error);   // data that does not pair with the cells, a cell that has one already …

            return;
        }

        sales.SetColumnWidth(13, 20);
        sales.SetRowHeight(4, 30);
        Console.WriteLine($"{sales.SparklineGroups.Count} groups, {sales.SparklineGroups.Sum(group => group.Cells.Count)} sparklines");
        await book.SaveAsync("sales-trends.xlsx");
        #endregion
    }
}
