namespace Avig.Kalkyl.Tests;

/// <summary>
/// Reading, changing and taking away sparkline groups, the file's own included, and split panes. The
/// answer key is Excel 365 via COM: on a file Excel made with a column group in O2:O5 and a line group in
/// N2:N5 (written in that order) and the window split after 3 rows and 2 columns, Kalkyl read both groups
/// and the split; after the column group turned green with its low point shown, the line group was taken
/// away, a row was inserted and a group was added, Excel read the column group in O3:O6 over B3:M6 in
/// green, the new one in P3:P6, and the split after 2 rows and 1 column; with new data (B2:G5, win/loss)
/// and a group moved to Q2:Q5 Excel read the same, and both files opened without repair. The split is a
/// distance in twips: Excel wrote ySplit 1200 for three rows of 15 points (900 and the headings' 300)
/// and 1500 when the first row was 30 points, and xSplit 2310 for two columns of 64 pixels.
/// </summary>
public class SparklineEditTests
{
    private static Workbook Book(out Worksheet sheet)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? added));
        sheet = added;

        for (int row = 1; row < 5; row++)
        {
            for (int column = 1; column < 13; column++)
            {
                sheet[row, column] = ((row * 7) + (column * 3)) % 11 - 4;
            }
        }

        return book;
    }

    private static async Task<Workbook> ReopenAsync(Workbook book)
    {
        using MemoryStream stream = new();
        await book.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? opened));

        return opened;
    }

    private static async Task<Worksheet> OpenedAsync()
    {
        Workbook book = Book(out Worksheet sheet);
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Column, "B2:M5") { ShowHigh = true }, "O2:O5").IsSuccess(out _, out _));
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, "B2:M5") { ShowMarkers = true }, "N2:N5").IsSuccess(out _, out _));

        return (await ReopenAsync(book)).Sheets[0];
    }

    [Fact]
    public async Task The_files_groups_are_read()
    {
        Worksheet sheet = await OpenedAsync();

        Assert.Equal(2, sheet.SparklineGroups.Count);
        SparklineGroupInfo column = sheet.SparklineGroups[0];
        Assert.True(column.FromFile);
        Assert.Equal(SparklineType.Column, column.Sparklines.Type);
        Assert.Equal("Data!B2:M5", column.Sparklines.Data);
        Assert.Equal("O2:O5", column.Location.ToString());
        Assert.True(column.Sparklines.ShowHigh);
        Assert.Equal("#376092", column.Sparklines.Color);
        Assert.Equal(SparklineEmptyCells.Gap, column.Sparklines.EmptyCells);
        Assert.Equal(new SparklineCell(new CellAddress(2, 14), "Data!B3:M3"), column.Cells[1]);
        Assert.True(sheet.SparklineGroups[1].Sparklines.ShowMarkers);
    }

    [Fact]
    public async Task A_files_group_is_changed_removed_and_moved_with_the_rows()
    {
        Worksheet sheet = await OpenedAsync();

        Assert.True(sheet.SetSparklines(0, sheet.SparklineGroups[0].Sparklines with { Color = "#00B050", ShowLow = true }).IsSuccess(out _, out _));
        Assert.True(sheet.RemoveSparklines(1).IsSuccess(out _, out _));
        Assert.True(sheet.InsertRows(0).IsSuccess(out _, out _));
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, "B3:M6"), "P3:P6").IsSuccess(out _, out _));

        SparklineGroupInfo changed = sheet.SparklineGroups[0];
        Assert.Equal("#00B050", changed.Sparklines.Color);
        Assert.True(changed.Sparklines.ShowLow);
        Assert.Equal("O3:O6", changed.Location.ToString());
        Assert.Equal("Data!B3:M6", changed.Sparklines.Data);
        Assert.False(sheet.SparklineGroups[1].FromFile);

        Worksheet again = (await ReopenAsync(sheet.Workbook)).Sheets[0];
        Assert.Equal(2, again.SparklineGroups.Count);
        Assert.Equal("#00B050", again.SparklineGroups[0].Sparklines.Color);
        Assert.True(again.SparklineGroups[0].Sparklines.ShowHigh);
        Assert.Equal("O3:O6", again.SparklineGroups[0].Location.ToString());
        Assert.Equal("P3:P6", again.SparklineGroups[1].Location.ToString());
    }

    [Fact]
    public async Task New_data_and_new_cells_pair_the_sparklines_again()
    {
        Worksheet sheet = await OpenedAsync();

        Assert.True(sheet.SetSparklines(1, sheet.SparklineGroups[1].Sparklines with { Data = "B2:G5", Type = SparklineType.WinLoss }).IsSuccess(out _, out _));
        Assert.True(sheet.SetSparklines(0, sheet.SparklineGroups[0].Sparklines, "Q2:Q5").IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.Conflict, sheet.SetSparklines(0, sheet.SparklineGroups[0].Sparklines, "N2:N5").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.SetSparklines(0, sheet.SparklineGroups[0].Sparklines, "Q2:Q3").Status);
        Assert.Equal(ResultStatus.NotFound, sheet.RemoveSparklines(2).Status);

        Worksheet again = (await ReopenAsync(sheet.Workbook)).Sheets[0];
        SparklineGroupInfo winLoss = again.SparklineGroups[1];
        Assert.Equal(SparklineType.WinLoss, winLoss.Sparklines.Type);
        Assert.Equal("Data!B5:G5", winLoss.Cells[3].Data);
        Assert.Equal("Q2:Q5", again.SparklineGroups[0].Location.ToString());
    }

    [Fact]
    public void A_group_added_here_is_changed_and_removed()
    {
        Book(out Worksheet sheet);
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, "B2:M5"), "N2:N5").IsSuccess(out _, out _));

        Assert.True(sheet.SetSparklines(0, sheet.SparklineGroups[0].Sparklines with { ShowAxis = true }).IsSuccess(out _, out _));
        Assert.True(Assert.Single(sheet.SparklineGroups).Sparklines.ShowAxis);
        Assert.True(sheet.RemoveSparklines(0).IsSuccess(out _, out _));
        Assert.Empty(sheet.SparklineGroups);
    }

    [Fact]
    public async Task A_split_is_written_as_Excel_writes_it_and_read_back()
    {
        Workbook book = Book(out Worksheet sheet);
        sheet.FreezePanes(1);
        sheet.SplitPanes(3, 2);
        Assert.Equal(0, sheet.FrozenRows);

        using MemoryStream stream = new();
        await book.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        Assert.Contains("<pane xSplit=\"2310\" ySplit=\"1200\" topLeftCell=\"C4\" />", TestFiles.ReadPart(stream, "xl/worksheets/sheet1.xml"));

        sheet.SetRowHeight(0, 30);
        Workbook opened = await ReopenAsync(book);
        Worksheet read = opened.Sheets[0];
        Assert.Equal(3, read.SplitRows);
        Assert.Equal(2, read.SplitColumns);

        read.FreezePanes(2);
        Assert.Equal(0, read.SplitRows);
        Worksheet frozen = (await ReopenAsync(opened)).Sheets[0];
        Assert.Equal(2, frozen.FrozenRows);
        Assert.Equal(0, frozen.SplitRows);
    }

    [Fact]
    public async Task A_split_follows_the_rows_heights()
    {
        Workbook book = Book(out Worksheet sheet);
        sheet.SetRowHeight(0, 30);
        sheet.SplitPanes(3);

        using MemoryStream stream = new();
        await book.SaveAsync(stream);
        Assert.Contains("<pane ySplit=\"1500\" topLeftCell=\"A4\" />", TestFiles.ReadPart(stream, "xl/worksheets/sheet1.xml"));
    }
}
