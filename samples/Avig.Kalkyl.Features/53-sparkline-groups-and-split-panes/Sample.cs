namespace Avig.Kalkyl.Features;

/// <summary>Reading, changing and removing sparkline groups, and splitting the window.</summary>
public sealed class SparklineGroupsSample : FeatureSample
{
    public override string Folder => "53-sparkline-groups-and-split-panes";

    public override string Title => "Changing sparklines and splitting the window";

    public override string Description => """
        `SparklineGroups` lists the sparkline groups of a sheet, the file's own first, with their settings, cells and
        data. `SetSparklines` changes one (colours, type, markers, axis, other data or other cells) and
        `RemoveSparklines` takes one away; a group of the file keeps what is not changed, such as its theme colours.
        `SplitPanes` splits the window as View, Split does; `SplitRows` and `SplitColumns` read a split a file has.
        """;

    public override string Prepared => "The sample starts from `sales.xlsx`: three regions by month, a line group in N2:N4 and a column group in O2:O4.";

    public override string ResultFile => "sales.xlsx";

    public override string ResultSheet => "Sales";

    public override string ResultRange => "A1:P5";

    public override async Task PrepareAsync()
    {
        Workbook book = Workbook.Create();
        Worksheet sales = SampleData.Check(book.AddSheet("Sales"));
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

        SampleData.Check(sales.AddSparklines(new Sparklines(SparklineType.Line, "B2:M4"), "N2:N4"));
        SampleData.Check(sales.AddSparklines(new Sparklines(SparklineType.Column, "B2:M4"), "O2:O4"));
        sales.SetColumnWidth(13, 16);
        sales.SetColumnWidth(14, 16);
        sales.SetColumnWidth(15, 16);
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

        // The file's sparkline groups: settings, cells and data.
        foreach (SparklineGroupInfo group in sheet.SparklineGroups)
        {
            Console.WriteLine($"{group.Sparklines.Type} over {group.Sparklines.Data} in {group.Location}");
        }

        // Change a group with `with`: colour, high point, other data (the sparklines follow its rows).
        SparklineGroupInfo trend = sheet.SparklineGroups[0];
        sheet.SetSparklines(0, trend.Sparklines with { Color = "#00B050", ShowHigh = true, LineWeight = 1.5, Data = "B2:G4" });

        // Move a group to other cells, or take one away.
        sheet.SetSparklines(1, sheet.SparklineGroups[1].Sparklines with { Type = SparklineType.WinLoss }, "P2:P4");
        Console.WriteLine($"Moved to {sheet.SparklineGroups[1].Location}");
        sheet.RemoveSparklines(1);

        // Split the window after one row and one column (View, Split); FreezePanes unfreezes it.
        sheet.SplitPanes(1, 1);
        Console.WriteLine($"{sheet.SparklineGroups.Count} group left; split after {sheet.SplitRows} row and {sheet.SplitColumns} column");
        await book.SaveAsync("sales.xlsx");
        #endregion
    }
}
