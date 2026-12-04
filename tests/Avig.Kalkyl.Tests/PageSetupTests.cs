namespace Avig.Kalkyl.Tests;

/// <summary>
/// Print settings: the elements of the sheet in the schema's order, pageSetUpPr fitToPage, and the
/// print area and titles as defined names, as Excel 365 reads them back (checked via COM: every
/// setting of these files came back from Excel's PageSetup).
/// </summary>
public class PageSetupTests
{
    private static readonly PageSetup Full = new()
    {
        Orientation = PageOrientation.Landscape,
        Paper = PaperSize.A4,
        FitToWidth = 1,
        FitToHeight = 0,
        Margins = PageMargins.Normal with { Left = 0.5, Top = 1 },
        CenterHorizontally = true,
        PrintGridlines = true,
        PrintHeadings = true,
        Header = new HeaderFooter(HeaderFooter.Text("Budget & plan"), HeaderFooter.SheetName),
        Footer = new HeaderFooter(Right: "Page " + HeaderFooter.PageNumber + " of " + HeaderFooter.PageCount),
        PrintArea = "A1:F50",
        RepeatRows = "1:2",
        RepeatColumns = "A:A",
        RowBreaks = [19],
        ColumnBreaks = [3],
    };

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private const string Elements = "<printOptions horizontalCentered=\"1\" headings=\"1\" gridLines=\"1\" /><pageMargins left=\"0.5\" right=\"0.7\" top=\"1\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\" /><pageSetup paperSize=\"9\" fitToWidth=\"1\" fitToHeight=\"0\" orientation=\"landscape\" /><headerFooter><oddHeader>&amp;LBudget &amp;&amp; plan&amp;C&amp;A</oddHeader><oddFooter>&amp;RPage &amp;P of &amp;N</oddFooter></headerFooter><rowBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"19\" max=\"16383\" man=\"1\" /></rowBreaks><colBreaks count=\"1\" manualBreakCount=\"1\"><brk id=\"3\" max=\"1048575\" man=\"1\" /></colBreaks>";

    [Fact]
    public async Task The_settings_are_written_as_Excel_reads_them()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Q1 Report").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("Second").IsSuccess(out Worksheet? second));
        sheet["A1"] = 1;
        sheet.PageSetup = Full;
        second.PageSetup = new PageSetup { Scale = 80 };

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<sheetPr><pageSetUpPr fitToPage=\"1\" /></sheetPr>", xml);
        Assert.Contains("</sheetData>" + Elements + "</worksheet>", xml);
        Assert.Contains("<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\" /><pageSetup scale=\"80\" orientation=\"portrait\" />", TestFiles.ReadPart(file, "xl/worksheets/sheet2.xml"));
        string workbook = TestFiles.ReadPart(file, "xl/workbook.xml");
        Assert.Contains("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">'Q1 Report'!$A$1:$F$50</definedName>", workbook);
        Assert.Contains("<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">'Q1 Report'!$A:$A,'Q1 Report'!$1:$2</definedName>", workbook);
    }

    [Fact]
    public async Task The_writer_writes_the_same()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "Q1 Report");
            sheet.SetPageSetup(Full);
            await sheet.WriteRowAsync([1]);
            Assert.Throws<InvalidOperationException>(() => sheet.SetPageSetup(Full));
        });

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<sheetPr><pageSetUpPr fitToPage=\"1\" /></sheetPr>", xml);
        Assert.Contains("</sheetData>" + Elements + "</worksheet>", xml);
        Assert.Contains("<definedName name=\"_xlnm.Print_Titles\" localSheetId=\"0\">'Q1 Report'!$A:$A,'Q1 Report'!$1:$2</definedName>", TestFiles.ReadPart(file, "xl/workbook.xml"));
    }

    [Fact]
    public async Task New_settings_replace_the_files_and_the_rest_is_kept()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("Other").IsSuccess(out Worksheet? other));
        sheet["A1"] = 1;
        sheet.PageSetup = Full;
        PageSetup area = new() { PrintArea = "A1:B2" };

        other.PageSetup = area;
        SheetView red = sheet.View with { TabColor = "#FF0000" };

        sheet.View = red;
        using MemoryStream first = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));

        PageSetup landscape = new() { Orientation = PageOrientation.Landscape, PrintArea = "C3:D4" };

        opened.Sheets[0].PageSetup = landscape;
        Assert.True(opened.Sheets[1].Rename("Renamed").IsSuccess(out _, out _));
        using MemoryStream second = await SaveAsync(opened);

        Assert.Empty(TestFiles.Validate(second));
        string xml = TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml");
        Assert.Contains("<sheetPr><tabColor rgb=\"FFFF0000\" /></sheetPr>", xml);
        Assert.DoesNotContain("headerFooter", xml);
        Assert.DoesNotContain("rowBreaks", xml);
        Assert.Contains("<pageSetup orientation=\"landscape\" />", xml);
        string workbook = TestFiles.ReadPart(second, "xl/workbook.xml");
        Assert.Contains("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Report!$C$3:$D$4</definedName>", workbook);
        Assert.DoesNotContain("_xlnm.Print_Titles", workbook);
        Assert.Contains("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"1\">Renamed!$A$1:$B$2</definedName>", workbook);
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(workbook, "localSheetId=\"0\""));
    }

    [Fact]
    public async Task Setting_null_takes_the_settings_away()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Report").IsSuccess(out Worksheet? sheet));
        sheet.PageSetup = Full;
        using MemoryStream first = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));

        opened.Sheets[0].PageSetup = null;
        using MemoryStream second = await SaveAsync(opened);

        string xml = TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml");
        Assert.DoesNotContain("pageSetup", xml);
        Assert.DoesNotContain("pageSetUpPr", xml);
        Assert.DoesNotContain("Print_", TestFiles.ReadPart(second, "xl/workbook.xml"));
        Assert.Empty(TestFiles.Validate(second));
    }

    [Fact]
    public void Wrong_settings_throw()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new PageSetup { Scale = 5 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PageSetup { FitToWidth = -1 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PageSetup { Margins = PageMargins.Normal with { Left = -1 } });
        Assert.Throws<ArgumentException>(() => new PageSetup { PrintArea = "nope" });
        Assert.Throws<ArgumentException>(() => new PageSetup { RepeatRows = "A:B" });
        Assert.Throws<ArgumentException>(() => new PageSetup { RepeatColumns = "1:2" });
        Assert.Throws<ArgumentOutOfRangeException>(() => new PageSetup { RowBreaks = [0] });
        Assert.Throws<ArgumentException>(() => new HeaderFooter(new string('x', 300)).Codes());
        Assert.Equal("a && b", HeaderFooter.Text("a & b"));
        Assert.Equal(2.0 / 2.54, PageMargins.FromCentimeters(2, 2, 2, 2, 1, 1).Left, 12);
        Assert.Equal([3, 7], new PageSetup { RowBreaks = [7, 3, 7] }.RowBreaks);
    }
}