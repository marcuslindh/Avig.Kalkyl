using System.IO.Compression;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Excel tables added with <see cref="Worksheet.AddTable(Table, CellRange)"/>: the headings, the
/// totals row, structured references to them, the table part and the sheet's tableParts. The
/// table part is what Excel 365 saves for the same table (checked via COM, see ExcelCheck).
/// </summary>
public class TableTests
{
    private static Workbook SalesBook(out Worksheet sheet)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Sales").IsSuccess(out Worksheet? added));
        sheet = added;
        sheet["A1"] = "Region";
        sheet["B1"] = "Amount";
        sheet["C1"] = "Unit Price";
        string[] regions = ["North", "South", "North", "West"];

        for (int row = 0; row < regions.Length; row++)
        {
            sheet[row + 1, 0] = regions[row];
            sheet[row + 1, 1] = (row + 1) * 10;
            sheet[row + 1, 2] = 2.5;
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
    public async Task A_table_is_written_as_Excel_writes_it_and_passes_the_schema()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Table table = Totals(new Table("Sales"), ("Amount", TotalsFunction.Sum));
        Assert.True(sheet.AddTable(table, "A1:C5").IsSuccess(out _, out _));

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string part = TestFiles.ReadPart(file, "xl/tables/table1.xml");
        Assert.Contains("<table id=\"1\" name=\"Sales\" displayName=\"Sales\" ref=\"A1:C6\" totalsRowCount=\"1\" xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">", part);
        Assert.Contains("<autoFilter ref=\"A1:C5\" />", part);
        Assert.Contains("<tableColumn id=\"1\" name=\"Region\" totalsRowLabel=\"Total\" />", part);
        Assert.Contains("<tableColumn id=\"2\" name=\"Amount\" totalsRowFunction=\"sum\" />", part);
        Assert.Contains("<tableColumn id=\"3\" name=\"Unit Price\" />", part);
        Assert.Contains("<tableStyleInfo name=\"TableStyleMedium2\" showFirstColumn=\"0\" showLastColumn=\"0\" showRowStripes=\"1\" showColumnStripes=\"0\" />", part);
        string sheetXml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Matches("<tableParts count=\"1\"><tablePart r:id=\"rId\\d+\" /></tableParts></worksheet>", sheetXml);
        Assert.Contains("<f>SUBTOTAL(109,Sales[Amount])</f>", sheetXml);
        Assert.Contains("table+xml", TestFiles.ReadPart(file, "[Content_Types].xml"));
    }

    [Fact]
    public async Task The_totals_row_and_structured_references_calculate()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Table table = Totals(new Table("Sales") { TotalsLabel = "Sum" }, ("Amount", TotalsFunction.Sum), ("Unit Price", TotalsFunction.Average));
        Assert.True(sheet.AddTable(table, "A1:C5").IsSuccess(out _, out _));
        FxTable sales = Fx.Table("Sales");
        sheet["E1"] = Fx.SumIfs(sales["Amount"], sales["Region"], "North");
        sheet["E2"] = Fx.Rows(sales);
        sheet["E3"] = Fx.Sum(sales.Columns("Amount", "Unit Price"));
        sheet["E4"] = Fx.Index(sales.Headers, 1, 3);
        sheet["D2"] = sales.ThisRow("Amount") * 2;

        await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal((CellValue)"Sum", sheet["A6"].Value);
        Assert.Equal((CellValue)100, sheet["B6"].Value);
        Assert.Equal((CellValue)2.5, sheet["C6"].Value);
        Assert.Equal((CellValue)40, sheet["E1"].Value);
        Assert.Equal((CellValue)4, sheet["E2"].Value);
        Assert.Equal((CellValue)110, sheet["E3"].Value);
        Assert.Equal((CellValue)"Unit Price", sheet["E4"].Value);
        Assert.Equal((CellValue)20, sheet["D2"].Value);
        Assert.Equal("SUBTOTAL(101,Sales[Unit Price])", sheet["C6"].Formula);
    }

    [Theory]
    [InlineData("Amount", "Sales[Amount]")]
    [InlineData("Unit Price", "Sales[Unit Price]")]
    [InlineData("#Items", "Sales['#Items]")]
    [InlineData("a[b]", "Sales[a'[b']]")]
    [InlineData("Q1'26", "Sales[Q1''26]")]
    [InlineData("a,b", "Sales[a,b]")]
    public void A_column_is_quoted_as_Excel_needs(string column, string expected)
    {
        Assert.Equal(expected, Fx.Table("Sales")[column].ToString());
    }

    [Fact]
    public void Fx_writes_every_kind_of_structured_reference()
    {
        FxTable sales = Fx.Table("Sales");

        Assert.Equal("Sales", ((FxReference)sales).ToString());
        Assert.Equal("Sales[#All]", sales.All.ToString());
        Assert.Equal("Sales[#Headers]", sales.Headers.ToString());
        Assert.Equal("Sales[#Totals]", sales.Totals.ToString());
        Assert.Equal("Sales[[Jan]:[Mar]]", sales.Columns("Jan", "Mar").ToString());
        Assert.Equal("Sales[[#This Row],[Amount]]", sales.ThisRow("Amount").ToString());
        Assert.Equal("Sales[[#Headers],[Amount]]", sales.Header("Amount").ToString());
        Assert.Equal("Sales[[#Totals],[Amount]]", sales.Total("Amount").ToString());
        Assert.Equal("SUM(Rate*Sales[Amount])", Fx.Sum(Fx.Name("Rate") * sales["Amount"]).ToString());
        Assert.Throws<ArgumentException>(() => Fx.Table("A1"));
        Assert.Throws<ArgumentException>(() => Fx.Name("two words"));
        Assert.Throws<ArgumentException>(() => sales[""]);
    }

    [Fact]
    public async Task Headings_are_made_unique_and_an_empty_one_is_named_for_its_column()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Name";
        sheet["B1"] = "name";
        sheet["D1"] = 2026;
        sheet["A2"] = 1;

        Assert.True(sheet.AddTable(new Table("T"), "A1:D2").IsSuccess(out _, out _));

        Assert.Equal(["Name", "name2", "Column3", "2026"], book.Tables.Single().Columns);
        Assert.Equal((CellValue)"name2", sheet["B1"].Value);
        Assert.Equal((CellValue)"2026", sheet["D1"].Value);

        sheet["C1"] = "Price";
        using MemoryStream file = await SaveAsync(book);

        Assert.Contains("<tableColumn id=\"3\" name=\"Price\" />", TestFiles.ReadPart(file, "xl/tables/table1.xml"));
        Assert.Empty(TestFiles.Validate(file));
    }

    /// <summary>Headings with the characters Excel escapes or that mean something in a formula, as in the COM file of 2026-12-03.</summary>
    [Fact]
    public async Task Headings_with_any_character_are_referred_to_and_totalled()
    {
        string[] headings = ["a,b", "x:y", "p.q", "m-n", "u(v)", "w@z", "t's", "a[b]", "sp ace", "pl+us", "ha#sh", "Ä ö", "lt<", "dq\""];
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Table table = new("T");

        for (int column = 0; column < headings.Length; column++)
        {
            sheet[0, column] = headings[column];
            sheet[1, column] = column + 1;
            sheet[2, column] = 10;
            table.Totals[headings[column]] = TotalsFunction.Sum;
        }

        Assert.True(sheet.AddTable(table, new CellRange(new CellAddress(0, 0), new CellAddress(2, headings.Length - 1))).IsSuccess(out _, out _));

        for (int column = 0; column < headings.Length; column++)
        {
            sheet[5, column] = Fx.Sum(Fx.Table("T")[headings[column]]) * 100 + Fx.Sum(Fx.Table("T").Columns(headings[column], headings[column]));
        }

        await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal("SUBTOTAL(109,T[a,b])", sheet[3, 0].Formula);
        Assert.Equal("SUBTOTAL(109,T[ha'#sh])", sheet[3, 10].Formula);

        for (int column = 0; column < headings.Length; column++)
        {
            Assert.Equal((CellValue)(column + 11), sheet[3, column].Value);
            Assert.Equal((CellValue)((column + 11) * 101), sheet[5, column].Value);
        }

        using MemoryStream file = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task A_saved_table_is_read_again_and_more_can_be_added_to_the_sheet()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Assert.True(sheet.AddTable(new Table("Sales") { Style = TableStyle.Light9, BandedColumns = true }, "A1:C5").IsSuccess(out _, out _));
        using MemoryStream first = await SaveAsync(book);

        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        TableInfo info = Assert.Single(opened.Tables);
        Assert.Equal(("Sales", "Sales", "A1:C5"), (info.Name, info.Sheet, info.Range.ToString()));
        Assert.Equal(["Region", "Amount", "Unit Price"], info.Columns);

        Worksheet again = opened.Sheets[0];
        again["F1"] = "Code";
        again["F2"] = "x";
        Assert.False(again.AddTable(new Table("SALES"), "F1:F2").IsSuccess(out _, out _));
        Assert.True(again.AddTable(new Table("Codes"), "F1:F2").IsSuccess(out _, out _));
        again["H1"] = Fx.CountA(Fx.Table("Codes")["Code"]) + Fx.Sum(Fx.Table("Sales")["Amount"]);
        await opened.RecalculateAsync(RecalculationScope.All);
        Assert.Equal((CellValue)101, again["H1"].Value);

        using MemoryStream second = await SaveAsync(opened);

        Assert.Empty(TestFiles.Validate(second));
        Assert.Matches("<tableParts count=\"2\"><tablePart r:id=\"rId\\d+\" /><tablePart r:id=\"rId\\d+\" /></tableParts>", TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml"));
        Assert.Contains("id=\"2\" name=\"Codes\"", TestFiles.ReadPart(second, "xl/tables/table2.xml"));
        Assert.Contains("TableStyleLight9", TestFiles.ReadPart(second, "xl/tables/table1.xml"));
        Assert.True((await Workbook.OpenAsync(second)).IsSuccess(out Workbook? third));
        Assert.Equal(["Codes", "Sales"], third.Tables.Select(table => table.Name));
    }

    [Fact]
    public async Task A_table_without_headings_or_filter_buttons()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Assert.True(sheet.AddTable(new Table("Data") { HeaderRow = false, Style = TableStyle.None }, "A2:C5").IsSuccess(out _, out _));
        sheet["E1"] = Fx.Sum(Fx.Table("Data")["Column2"]);
        await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal((CellValue)"Region", sheet["A1"].Value);
        Assert.Equal((CellValue)100, sheet["E1"].Value);
        using MemoryStream file = await SaveAsync(book);
        string part = TestFiles.ReadPart(file, "xl/tables/table1.xml");
        Assert.Contains("ref=\"A2:C5\" headerRowCount=\"0\" totalsRowShown=\"0\" xmlns=", part);
        Assert.DoesNotContain("autoFilter", part);
        Assert.Contains("<tableStyleInfo showFirstColumn", part);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task A_pivot_table_can_take_a_table_as_its_source()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Assert.True(sheet.AddTable(new Table("Sales"), "A1:C5").IsSuccess(out _, out _));
        Assert.True(book.AddSheet("P").IsSuccess(out Worksheet? pivots));

        Assert.True(pivots.AddPivotTable(new PivotTable("ByRegion", "Sales") { Rows = ["Region"], Values = [new PivotValue("Amount")] }, "A1").IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        Assert.Contains("<worksheetSource name=\"Sales\"", TestFiles.ReadPart(file, "xl/pivotCache/pivotCacheDefinition1.xml"));
    }

    [Fact]
    public void Wrong_tables_are_refused_with_the_reason()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Assert.True(sheet.AddTable(new Table("Sales"), "A1:B5").IsSuccess(out _, out _));

        Assert.Equal(ResultStatus.Conflict, Status(sheet.AddTable(new Table("sales"), "E1:E3")));
        Assert.Equal(ResultStatus.Conflict, Status(sheet.AddTable(new Table("Other"), "B3:C4")));
        Assert.Equal(ResultStatus.Invalid, Status(sheet.AddTable(new Table("Other"), "E1:F1")));
        Assert.Equal(ResultStatus.NotFound, Status(sheet.AddTable(Totals(new Table("Other"), ("Missing", TotalsFunction.Sum)), "C1:C5")));

        sheet["E1"] = Cell.FromFormula("=\"Head\"");
        Assert.Equal(ResultStatus.Invalid, Status(sheet.AddTable(new Table("Other"), "E1:E3")));

        sheet["G1"] = "X";
        sheet["G2"] = 1;
        sheet["G3"] = "in the way";
        Assert.Equal(ResultStatus.Conflict, Status(sheet.AddTable(Totals(new Table("Other"), ("X", TotalsFunction.Count)), "G1:G2")));

        Assert.True(book.AddSheet("Filtered").IsSuccess(out Worksheet? filtered));
        filtered.AutoFilter = true;
        Assert.Equal(ResultStatus.Conflict, Status(filtered.AddTable(new Table("Other"), "A1:A2")));
    }

    [Theory]
    [InlineData("")]
    [InlineData("1st")]
    [InlineData("two words")]
    [InlineData("A1")]
    [InlineData("XFD99")]
    [InlineData("R1C1")]
    [InlineData("r")]
    [InlineData("C")]
    [InlineData("a-b")]
    public void A_name_Excel_refuses_throws(string name)
    {
        Assert.Throws<ArgumentException>(() => new Table(name));
    }

    [Theory]
    [InlineData("Sales")]
    [InlineData("_tbl")]
    [InlineData("\\x")]
    [InlineData("Försäljning.2026")]
    [InlineData("ABCD1")]
    [InlineData("RC1x")]
    public void A_name_Excel_takes_is_accepted(string name)
    {
        Assert.Equal(name, new Table(name).Name);
    }

    [Fact]
    public async Task A_table_goes_with_its_sheet()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Assert.True(book.AddSheet("Other").IsSuccess(out _));
        Assert.True(sheet.AddTable(new Table("Sales"), "A1:C5").IsSuccess(out _, out _));

        Assert.True(book.RemoveSheet(sheet).IsSuccess(out _, out _));

        Assert.Empty(book.Tables);
        using MemoryStream file = await SaveAsync(book);
        using ZipArchive archive = new(file, ZipArchiveMode.Read, true);
        Assert.DoesNotContain(archive.Entries, entry => entry.FullName.StartsWith("xl/tables/", StringComparison.Ordinal));
    }

    [Fact]
    public void A_renamed_sheet_keeps_its_table()
    {
        Workbook book = SalesBook(out Worksheet sheet);
        Assert.True(sheet.AddTable(new Table("Sales"), "A1:C5").IsSuccess(out _, out _));

        Assert.True(sheet.Rename("Q1 Sales").IsSuccess(out _, out _));

        Assert.Equal("Q1 Sales", book.Tables.Single().Sheet);
    }

    private static Table Totals(Table table, params (string Column, TotalsFunction Function)[] functions)
    {
        foreach ((string column, TotalsFunction function) in functions)
        {
            table.Totals[column] = function;
        }

        return table;
    }

    private static ResultStatus Status(Result result)
    {
        Assert.True(result.IsFailure(out string? error, out ResultStatus status), "Expected a failure.");
        Assert.False(string.IsNullOrWhiteSpace(error));

        return status;
    }
}
