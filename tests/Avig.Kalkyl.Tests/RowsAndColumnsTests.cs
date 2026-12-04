namespace Avig.Kalkyl.Tests;

/// <summary>
/// Row heights, hidden rows and columns, and grouping, as Excel 365 writes them (the attributes
/// of the file Excel made via COM for the same rows: ht with customHeight, hidden, outlineLevel,
/// collapsed on the row under a collapsed group, and the deepest levels in sheetFormatPr).
/// </summary>
public class RowsAndColumnsTests
{
    private static Workbook Book(out Worksheet sheet)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? added));
        sheet = added;

        for (int row = 0; row < 10; row++)
        {
            sheet[row, 0] = row + 1;
        }

        return book;
    }

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    [Fact]
    public async Task Heights_hidden_rows_and_groups_are_written_as_Excel_writes_them()
    {
        Workbook book = Book(out Worksheet sheet);
        sheet.SetRowHeight(0, 30);
        sheet.SetRowHidden(8, true);
        sheet.GroupRows(2, 4);
        sheet.GroupRows(3, 3, collapsed: true);
        sheet.GroupColumns(2, 3);
        sheet.SetColumnHidden(5, true);
        sheet.SetColumnWidth(3, 12);

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<sheetFormatPr defaultRowHeight=\"15\" outlineLevelRow=\"2\" outlineLevelCol=\"1\" /><cols><col min=\"3\" max=\"3\" width=\"9.140625\" outlineLevel=\"1\" /><col min=\"4\" max=\"4\" width=\"12\" customWidth=\"1\" outlineLevel=\"1\" /><col min=\"6\" max=\"6\" width=\"9.140625\" hidden=\"1\" /></cols>", xml);
        Assert.Contains("<row r=\"1\" ht=\"30\" customHeight=\"1\">", xml);
        Assert.Contains("<row r=\"3\" outlineLevel=\"1\">", xml);
        Assert.Contains("<row r=\"4\" outlineLevel=\"2\" hidden=\"1\">", xml);
        Assert.Contains("<row r=\"5\" outlineLevel=\"1\" collapsed=\"1\">", xml);
        Assert.Contains("<row r=\"9\" hidden=\"1\">", xml);
    }

    [Fact]
    public async Task What_is_set_is_read_back_from_the_saved_file()
    {
        Workbook book = Book(out Worksheet sheet);
        sheet.SetRowHeight(0, 22.5);
        sheet.SetRowHidden(8, true);
        sheet.GroupRows(2, 4);
        sheet.GroupColumns(2, 3, collapsed: true);
        using MemoryStream file = await SaveAsync(book);

        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];

        Assert.Equal(22.5, again.GetRowHeight(0));
        Assert.Null(again.GetRowHeight(1));
        Assert.True(again.IsRowHidden(8));
        Assert.False(again.IsRowHidden(7));
        Assert.Equal(1, again.GetRowOutlineLevel(3));
        Assert.Equal(0, again.GetRowOutlineLevel(5));
        Assert.Equal(1, again.GetColumnOutlineLevel(2));
        Assert.True(again.IsColumnHidden(3));
        Assert.False(again.IsColumnHidden(4));
    }

    [Fact]
    public async Task Ungrouping_and_resetting_take_the_attributes_away()
    {
        Workbook book = Book(out Worksheet sheet);
        sheet.SetRowHeight(0, 30);
        sheet.GroupRows(2, 4, collapsed: true);
        sheet.GroupColumns(1, 2);

        sheet.SetRowHeight(0, null);
        sheet.UngroupRows(2, 4);
        sheet.UngroupColumns(1, 2);
        Enumerable.Range(2, 3).ToList().ForEach(row => sheet.SetRowHidden(row, false));
        using MemoryStream file = await SaveAsync(book);

        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.DoesNotContain("outlineLevel", xml);
        Assert.DoesNotContain("collapsed", xml);
        Assert.DoesNotContain("hidden", xml);
        Assert.DoesNotContain("ht=", xml);
        Assert.DoesNotContain("<cols>", xml);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task An_opened_sheet_keeps_its_row_attributes_and_gets_new_levels()
    {
        Workbook book = Book(out Worksheet sheet);
        sheet.SetRowHeight(1, 18);
        using MemoryStream first = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];

        again.GroupRows(4, 6, collapsed: true);
        again.GroupRows(5, 5);
        using MemoryStream second = await SaveAsync(opened);

        string xml = TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml");
        Assert.Contains("<sheetFormatPr defaultRowHeight=\"15\" outlineLevelRow=\"2\" />", xml);
        Assert.Contains("<row r=\"2\" ht=\"18\" customHeight=\"1\">", xml);
        Assert.Contains("<row r=\"8\" collapsed=\"1\">", xml);
        Assert.Empty(TestFiles.Validate(second));
    }

    [Fact]
    public async Task The_writer_writes_row_options_and_column_groups()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            sheet.SetColumnWidth(1, 20);
            sheet.GroupColumns(1, 2, collapsed: true);
            sheet.SetColumnHidden(4);
            await sheet.WriteRowAsync(["Title"], new RowOptions { Height = 28 });
            await sheet.WriteRowAsync(["Detail"], new RowOptions { OutlineLevel = 1, Hidden = true });
            await sheet.WriteRowAsync(["Detail"], new RowOptions { OutlineLevel = 1, Hidden = true });
            await sheet.WriteRowAsync(["Sum"], new RowOptions { Collapsed = true });
            Assert.Throws<InvalidOperationException>(() => sheet.SetColumnHidden(5));
        });

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<cols><col min=\"2\" max=\"2\" width=\"20\" customWidth=\"1\" outlineLevel=\"1\" hidden=\"1\" /><col min=\"3\" max=\"3\" width=\"9.140625\" outlineLevel=\"1\" hidden=\"1\" /><col min=\"4\" max=\"4\" width=\"9.140625\" collapsed=\"1\" /><col min=\"5\" max=\"5\" width=\"9.140625\" hidden=\"1\" /></cols>", xml);
        Assert.Contains("<row r=\"1\" ht=\"28\" customHeight=\"1\">", xml);
        Assert.Contains("<row r=\"2\" hidden=\"1\" outlineLevel=\"1\">", xml);
        Assert.Contains("<row r=\"4\" collapsed=\"1\">", xml);
    }

    [Fact]
    public void Wrong_values_throw()
    {
        Workbook book = Book(out Worksheet sheet);

        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.SetRowHeight(0, 410));
        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.SetRowHeight(-1, 10));
        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.GroupRows(5, 4));
        Assert.Throws<ArgumentOutOfRangeException>(() => new RowOptions { OutlineLevel = 8 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new RowOptions { Height = -1 });

        for (int level = 0; level < 7; level++)
        {
            sheet.GroupRows(0, 0);
        }

        Assert.Throws<InvalidOperationException>(() => sheet.GroupRows(0, 1));
        Assert.Equal(0, sheet.GetRowOutlineLevel(1));
    }
}