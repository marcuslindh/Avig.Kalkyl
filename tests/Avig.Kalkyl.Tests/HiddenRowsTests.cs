namespace Avig.Kalkyl.Tests;

/// <summary>
/// What a workbook with every feature, made by Excel 365 through COM, showed Kalkyl was missing: SUBTOTAL and
/// AGGREGATE leaving out hidden rows, the file's own sheet protection, and links to cells keeping their target
/// when rows are inserted. The answer key is Excel 365 via COM: with A1:A5 = 1..5 and row 2 hidden by hand,
/// SUBTOTAL(9) 15, SUBTOTAL(109) 13, AGGREGATE(9,5) 13 and AGGREGATE(9,4) 15; with a row filtered out by an
/// autofilter SUBTOTAL(9) left it out; and a link's location stayed Data!A12 after rows were inserted on
/// either sheet, in the workbook and in the saved file.
/// </summary>
public class HiddenRowsTests
{
    private static Worksheet Numbers()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 5; row++)
        {
            sheet[row, 0] = row + 1;
        }

        return sheet;
    }

    private static double Number(Worksheet sheet, string formula)
    {
        Assert.True(sheet.Workbook.Evaluate(formula, sheet).IsSuccess(out CellValue value));
        Assert.True(value.TryGetNumber(out double number));

        return number;
    }

    [Fact]
    public void Rows_hidden_by_hand_count_for_SUBTOTAL_9_but_not_109()
    {
        Worksheet sheet = Numbers();
        sheet.SetRowHidden(1, true);

        Assert.Equal(15, Number(sheet, "SUBTOTAL(9,A1:A5)"));
        Assert.Equal(13, Number(sheet, "SUBTOTAL(109,A1:A5)"));
        Assert.Equal(13, Number(sheet, "AGGREGATE(9,5,A1:A5)"));
        Assert.Equal(15, Number(sheet, "AGGREGATE(9,4,A1:A5)"));
    }

    [Fact]
    public async Task Rows_a_filter_hid_are_left_out_also_in_an_opened_file()
    {
        Worksheet sheet = Numbers();
        sheet.InsertRows(0).IsSuccess(out _, out _);
        sheet["A1"] = "N";
        Assert.True(sheet.Filter(0, FilterCriteria.Values("1", "3")).IsSuccess(out _, out _));

        Assert.Equal(4, Number(sheet, "SUBTOTAL(9,A2:A6)"));
        Assert.Equal(15, Number(sheet, "SUM(A2:A6)"));

        using MemoryStream stream = new();
        await sheet.Workbook.SaveAsync(stream);
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? opened));
        Assert.Equal(4, Number(opened.Sheets[0], "SUBTOTAL(9,A2:A6)"));
        Assert.Equal(4, Number(opened.Sheets[0], "SUBTOTAL(109,A2:A6)"));
    }

    [Fact]
    public async Task The_files_own_protection_shows()
    {
        Worksheet sheet = Numbers();
        Assert.False(sheet.IsProtected);
        sheet.Protection = new SheetProtection();
        Assert.True(sheet.IsProtected);
        using MemoryStream stream = new();
        await sheet.Workbook.SaveAsync(stream);
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? opened));

        Assert.True(opened.Sheets[0].IsProtected);
        Assert.Null(opened.Sheets[0].Protection);
        opened.Sheets[0].Protection = null;
        Assert.False(opened.Sheets[0].IsProtected);
    }
}
