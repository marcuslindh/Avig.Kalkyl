namespace Avig.Kalkyl.Tests;

/// <summary>
/// Sparklines, from the document model and from the writer: the x14 extension in the sheet's
/// extLst, written as Excel 365 writes it (the same attributes and colours as the file Excel
/// made via COM for the same groups), and the pairing of cells with rows or columns of the data.
/// </summary>
public class SparklineTests
{
    private static Workbook Book(out Worksheet sheet)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? added));
        sheet = added;

        for (int row = 0; row < 3; row++)
        {
            for (int column = 0; column < 6; column++)
            {
                sheet[row, column] = ((row * 7) + (column * 3)) % 11 - 4;
            }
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
    public async Task A_group_is_written_as_Excel_writes_it()
    {
        Workbook book = Book(out Worksheet sheet);
        Sparklines column = new(SparklineType.Column, "A1:F3") { ShowHigh = true, ShowNegative = true };

        Assert.True(sheet.AddSparklines(column, "I1:I3").IsSuccess(out _, out _));

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<extLst><ext uri=\"{05C60535-1F16-4fd2-B633-F4F36F0B64E0}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:sparklineGroups xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\">", xml);
        Assert.Contains("<x14:sparklineGroup type=\"column\" displayEmptyCellsAs=\"gap\" high=\"1\" negative=\"1\"><x14:colorSeries rgb=\"FF376092\" /><x14:colorNegative rgb=\"FFD00000\" /><x14:colorAxis rgb=\"FF000000\" /><x14:colorMarkers rgb=\"FFD00000\" /><x14:colorFirst rgb=\"FFD00000\" /><x14:colorLast rgb=\"FFD00000\" /><x14:colorHigh rgb=\"FFD00000\" /><x14:colorLow rgb=\"FFD00000\" />", xml);
        Assert.Contains("<x14:sparkline><xm:f>Data!A1:F1</xm:f><xm:sqref>I1</xm:sqref></x14:sparkline><x14:sparkline><xm:f>Data!A2:F2</xm:f><xm:sqref>I2</xm:sqref></x14:sparkline>", xml);
    }

    [Fact]
    public async Task Every_option_is_written()
    {
        Workbook book = Book(out Worksheet sheet);
        Sparklines line = new(SparklineType.Line, "A1:F3")
        {
            ShowMarkers = true,
            ShowLow = true,
            ShowFirst = true,
            ShowLast = true,
            ShowAxis = true,
            ShowHidden = true,
            LineWeight = 1.5,
            EmptyCells = SparklineEmptyCells.Connect,
            MinimumScale = SparklineScale.Group,
            Maximum = 10,
            Color = "#1f77b4",
            LowColor = "#00AA00",
        };

        Assert.True(sheet.AddSparklines(line, "A5:F5").IsSuccess(out _, out _));
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.WinLoss, "A1:F1") { EmptyCells = SparklineEmptyCells.Zero, Minimum = -1.5 }, "H1").IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<x14:sparklineGroup manualMax=\"10\" lineWeight=\"1.5\" displayEmptyCellsAs=\"span\" markers=\"1\" low=\"1\" first=\"1\" last=\"1\" displayXAxis=\"1\" displayHidden=\"1\" minAxisType=\"group\" maxAxisType=\"custom\"><x14:colorSeries rgb=\"FF1F77B4\" />", xml);
        Assert.Contains("<x14:colorLow rgb=\"FF00AA00\" />", xml);
        Assert.Contains("<xm:f>Data!B1:B3</xm:f><xm:sqref>B5</xm:sqref>", xml);
        Assert.Contains("<x14:sparklineGroup manualMin=\"-1.5\" type=\"stacked\" minAxisType=\"custom\">", xml);
        Assert.Contains("<xm:f>Data!A1:F1</xm:f><xm:sqref>H1</xm:sqref>", xml);
    }

    [Theory]
    [InlineData("A1:F3", "H1:H3", "Data!A1:F1 H1, Data!A2:F2 H2, Data!A3:F3 H3")]
    [InlineData("A1:F3", "A5:F5", "Data!A1:A3 A5, Data!B1:B3 B5, Data!C1:C3 C5, Data!D1:D3 D5, Data!E1:E3 E5, Data!F1:F3 F5")]
    [InlineData("A1:C3", "E1:E3", "Data!A1:C1 E1, Data!A2:C2 E2, Data!A3:C3 E3")]
    [InlineData("A1:C3", "E1:G1", "Data!A1:A3 E1, Data!B1:B3 F1, Data!C1:C3 G1")]
    [InlineData("A1:B6", "D1:D2", "Data!A1:A6 D1, Data!B1:B6 D2")]
    [InlineData("A1:F2", "A9:B9", "Data!A1:F1 A9, Data!A2:F2 B9")]
    [InlineData("A1:F1", "H1", "Data!A1:F1 H1")]
    [InlineData("C1:C3", "H1", "Data!C1:C3 H1")]
    public void Cells_pair_with_rows_or_columns_as_in_Excel(string data, string location, string expected)
    {
        Workbook book = Book(out Worksheet sheet);

        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, data), location).IsSuccess(out _, out _));

        Assert.Equal(expected, string.Join(", ", sheet.Extras.Sparklines.Single().Items.Select(item => item.Data + " " + item.Cell)));
    }

    [Fact]
    public void Wrong_groups_are_refused_with_the_reason()
    {
        Workbook book = Book(out Worksheet sheet);

        Assert.Equal(ResultStatus.Invalid, Status(sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:F3"), "H1:I3")));
        Assert.Equal(ResultStatus.Invalid, Status(sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:F3"), "H1:H4")));
        Assert.Equal(ResultStatus.Invalid, Status(sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:F3"), "H1")));
        Assert.Equal(ResultStatus.NotFound, Status(sheet.AddSparklines(new Sparklines(SparklineType.Line, "Missing!A1:F3"), "H1:H3")));
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:F3"), "H1:H3").IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.Conflict, Status(sheet.AddSparklines(new Sparklines(SparklineType.Column, "A1:F1"), "H3")));
        Assert.Throws<ArgumentException>(() => new Sparklines(SparklineType.Line, "not a range"));
        Assert.Throws<ArgumentException>(() => new Sparklines(SparklineType.Line, "A1:B2") { Color = "blue" });
        Assert.Throws<ArgumentOutOfRangeException>(() => new Sparklines(SparklineType.Line, "A1:B2") { LineWeight = 2000 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new Sparklines((SparklineType)7, "A1:B2"));
    }

    [Fact]
    public async Task The_writer_writes_sparklines_too()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "Sales 2026");

            for (int row = 0; row < 3; row++)
            {
                await sheet.WriteRowAsync([row * 2, row - 3, 4, row + 1, -1]);
            }

            Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Column, "A1:E3") { ShowHigh = true }, "F1:F3").IsSuccess(out _, out _));
            SheetWriter board = await TestFiles.AddSheetAsync(writer, "Board");
            Assert.True(board.AddSparklines(new Sparklines(SparklineType.Line, "'Sales 2026'!A1:E1"), "A1").IsSuccess(out _, out _));
            Assert.Equal(ResultStatus.NotFound, Status(board.AddSparklines(new Sparklines(SparklineType.Line, "Later!A1:E1"), "A2")));
        });

        Assert.Empty(TestFiles.Validate(file));
        Assert.Contains("<xm:f>'Sales 2026'!A3:E3</xm:f><xm:sqref>F3</xm:sqref>", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
        Assert.Contains("<xm:f>'Sales 2026'!A1:E1</xm:f><xm:sqref>A1</xm:sqref>", TestFiles.ReadPart(file, "xl/worksheets/sheet2.xml"));
    }

    [Fact]
    public async Task An_opened_sheet_keeps_its_sparklines_and_extensions_and_gets_the_new_group()
    {
        Workbook book = Book(out Worksheet sheet);
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:F3"), "H1:H3").IsSuccess(out _, out _));
        Assert.True(book.AddSheet("P").IsSuccess(out Worksheet? pivots));
        Assert.True(pivots.AddSparklines(new Sparklines(SparklineType.Line, "Data!A1:F1"), "A1").IsSuccess(out _, out _));
        using MemoryStream first = await SaveAsync(book);

        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];
        Assert.True(again.AddSparklines(new Sparklines(SparklineType.Column, "A1:F3"), "I1:I3").IsSuccess(out _, out _));
        Assert.True(opened.Sheets[1].Rename("Q1").IsSuccess(out _, out _));
        Assert.True(again.Rename("Figures 2026").IsSuccess(out _, out _));
        using MemoryStream second = await SaveAsync(opened);

        Assert.Empty(TestFiles.Validate(second));
        string xml = TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml");
        Assert.Equal(1, System.Text.RegularExpressions.Regex.Count(xml, "<x14:sparklineGroups"));
        Assert.Equal(2, System.Text.RegularExpressions.Regex.Count(xml, "<x14:sparklineGroup "));
        Assert.Contains("<xm:f>'Figures 2026'!A1:F1</xm:f><xm:sqref>H1</xm:sqref>", xml);
        Assert.Contains("<xm:f>'Figures 2026'!A3:F3</xm:f><xm:sqref>I3</xm:sqref>", xml);
        Assert.Contains("<xm:f>'Figures 2026'!A1:F1</xm:f><xm:sqref>A1</xm:sqref>", TestFiles.ReadPart(second, "xl/worksheets/sheet2.xml"));
    }

    [Fact]
    public async Task Sparklines_go_into_an_extension_list_with_slicers()
    {
        Workbook book = PivotTests.SalesWorkbook(out Worksheet data, out Worksheet pivots);
        Assert.True(pivots.AddPivotTable(new PivotTable("PA", "Data!A1:F25") { Rows = ["Month"], Values = [new PivotValue("Sales")] }, "A1").IsSuccess(out _, out _));
        Assert.True(pivots.AddSlicer(new Slicer("Year", ["PA"]), "E2:G8").IsSuccess(out _, out _));
        Assert.True(pivots.AddSparklines(new Sparklines(SparklineType.Line, "Data!E2:E25"), "J1").IsSuccess(out _, out _));

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet2.xml");
        Assert.Matches("<extLst><ext uri=\"\\{A8765BA9-456A-4dab-B4F3-ACF838C121DE\\}\".*</ext><ext uri=\"\\{05C60535-1F16-4fd2-B633-F4F36F0B64E0\\}\"", xml);
    }

    private static ResultStatus Status(Result result)
    {
        Assert.True(result.IsFailure(out string? error, out ResultStatus status), "Expected a failure.");
        Assert.False(string.IsNullOrWhiteSpace(error));

        return status;
    }
}