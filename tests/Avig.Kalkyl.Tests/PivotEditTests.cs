namespace Avig.Kalkyl.Tests;

/// <summary>
/// A pivot table read as a PivotTable and replaced by a changed one. The answer key is Excel 365 via COM:
/// on a pivot table of its own (Region in rows, Sum of Sales named Total) the same change made in Excel
/// (Item to rows, Region to columns) gave the cells Kalkyl draws (A 10/30/60/100, B 20/20, C 40/40, grand
/// total 30/70/60/160), and the file Kalkyl saved opened without repair with one pivot table, Item in its
/// rows and Region in its columns, the same cells after a refresh.
/// </summary>
public class PivotEditTests
{
    private static async Task<Workbook> OpenedAsync()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        object[][] data = [["Region", "Item", "Sales"], ["North", "A", 10], ["North", "B", 20], ["South", "A", 30], ["South", "C", 40], ["West", "A", 60]];

        for (int row = 0; row < data.Length; row++)
        {
            for (int column = 0; column < 3; column++)
            {
                sheet[row, column] = data[row][column] switch
                {
                    string text => Cell.Of(text),
                    int number => Cell.Of(number),
                    _ => Cell.Empty,
                };
            }
        }

        PivotTable pivot = new("Sales", "S!A1:C6") { Rows = ["Region"], Values = [new PivotValue("Sales") { Name = "Total" }] };

        Assert.True(sheet.AddPivotTable(pivot, "F1").IsSuccess(out _, out _));

        return await ReopenAsync(book);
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

    private static string Row(Worksheet sheet, int row)
    {
        return string.Join(",", Enumerable.Range(5, 5).Select(column => sheet[row, column].Value.ToString()));
    }

    [Fact]
    public async Task A_files_pivot_table_is_read_changed_and_drawn_again()
    {
        Workbook book = await OpenedAsync();

        Assert.True(book.ReadPivotTable("sales").IsSuccess(out PivotTable? pivot));
        Assert.Equal(["Region"], pivot.Rows);
        Assert.Empty(pivot.Columns);
        Assert.Equal("Total", Assert.Single(pivot.Values).Name);
        Assert.Equal(PivotAggregation.Sum, pivot.Values[0].Aggregation);
        Assert.Equal("'S'!A1:C6", pivot.Source);

        Assert.True(book.ReplacePivotTable("Sales", pivot with { Rows = ["Item"], Columns = ["Region"] }).IsSuccess(out _, out _));

        Worksheet sheet = book.Sheets[0];
        Assert.Equal("A,10,30,60,100", Row(sheet, 2));
        Assert.Equal("B,20,,,20", Row(sheet, 3));
        Assert.Equal("C,,40,,40", Row(sheet, 4));
        Assert.Equal("Grand Total,30,70,60,160", Row(sheet, 5));
        PivotTableInfo info = Assert.Single(book.PivotTables);
        Assert.Equal("F1:J6", info.Location.ToString());

        Workbook again = await ReopenAsync(book);
        Assert.Single(again.PivotTables);
        Assert.True(again.ReadPivotTable("Sales").IsSuccess(out PivotTable? saved));
        Assert.Equal(["Item"], saved.Rows);
        Assert.Equal(["Region"], saved.Columns);
        Assert.True(again.Evaluate("GETPIVOTDATA(\"Total\",S!F1)").IsSuccess(out CellValue total));
        Assert.Equal((CellValue)160, total);
    }

    [Fact]
    public async Task A_pivot_table_added_here_is_replaced_and_a_bad_one_changes_nothing()
    {
        Workbook book = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];
        Assert.True(sheet.AddPivotTable(new PivotTable("Items", "S!A1:C6") { Rows = ["Item"], Values = [new PivotValue("Sales")] }, "M1").IsSuccess(out _, out _));

        Assert.True(book.ReplacePivotTable("Items", new PivotTable("Items", "S!A1:C6") { Rows = ["Region"], Values = [new PivotValue("Sales", PivotAggregation.Count)] }).IsSuccess(out _, out _));
        Assert.Equal("North", sheet["M2"].Value.ToString());
        Assert.True(book.ReadPivotTable("Items").IsSuccess(out PivotTable? items));
        Assert.Equal(PivotAggregation.Count, Assert.Single(items.Values).Aggregation);

        Assert.Equal(ResultStatus.NotFound, book.ReplacePivotTable("Missing", items).Status);
        Assert.NotEqual(ResultStatus.Ok, book.ReplacePivotTable("Sales", new PivotTable("Sales", "S!Z1:Z2") { Rows = ["Nothing"], Values = [new PivotValue("Nothing")] }).Status);
        Assert.Equal(2, book.PivotTables.Count);
        Assert.Equal("Row Labels", sheet["F1"].Value.ToString());
    }
}
