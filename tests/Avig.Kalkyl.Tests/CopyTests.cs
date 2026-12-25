namespace Avig.Kalkyl.Tests;

/// <summary>Merged cells, and copying sheets and ranges as Excel's Move or Copy and Copy and Paste do.</summary>
public class CopyTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private static Worksheet Sheet(Workbook book, string name)
    {
        Assert.True(book.AddSheet(name).IsSuccess(out Worksheet? sheet));

        return sheet;
    }

    [Fact]
    public async Task Merged_cells_are_written_read_and_refused_when_they_overlap()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book, "S");
        sheet["A1"] = "Title";

        Result merged = sheet.MergeCells("A1:C1");
        Result overlapping = sheet.MergeCells("C1:D2");
        Result single = sheet.MergeCells("E5:E5");
        Assert.True(sheet.MergeCells("A3:B4").IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(book);

        Assert.True(merged.IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.Invalid, overlapping.Status);
        Assert.Equal(ResultStatus.Invalid, single.Status);
        Assert.Contains("</sheetData><mergeCells count=\"2\"><mergeCell ref=\"A1:C1\" /><mergeCell ref=\"A3:B4\" /></mergeCells>", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
        Assert.Empty(TestFiles.Validate(file));

        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];
        Assert.Equal(["A1:C1", "A3:B4"], again.MergedCells.Select(range => range.ToString()));
        Assert.True(again.UnmergeCells("B2:B3"));
        Assert.False(again.UnmergeCells("H1"));
        using MemoryStream saved = await SaveAsync(opened);
        Assert.Contains("<mergeCells count=\"1\"><mergeCell ref=\"A1:C1\" /></mergeCells>", TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml"));
    }

    [Fact]
    public async Task The_streaming_writer_merges_cells()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            Assert.True(sheet.MergeCells("A1:D1").IsSuccess(out _, out _));
            Assert.Equal(ResultStatus.Invalid, sheet.MergeCells("B1:B2").Status);
            await sheet.WriteRowAsync(["Report"]);
        });

        Assert.Contains("<mergeCells count=\"1\"><mergeCell ref=\"A1:D1\" /></mergeCells>", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task A_copied_sheet_has_everything_the_sheet_has()
    {
        Workbook book = Workbook.Create();
        Worksheet source = Sheet(book, "Budget");
        source["A1"] = Cell.Of("Item").Bold();
        source["B1"] = "Amount";
        source["A2"] = "Rent";
        source["B2"] = 1200;
        source["A3"] = "Food";
        source["B3"] = 400;
        source["B4"] = Cell.FromFormula("=SUM(B2:B3)", 1600);
        source["C4"] = Cell.FromFormula("=Budget!B4*2", 3200);
        source.SetColumnWidth(0, 20);
        source.SetRowHeight(0, 30);
        source.FreezePanes(1);
        Assert.True(source.MergeCells("D1:E1").IsSuccess(out _, out _));
        source.AddConditionalFormat("B2:B3", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 1000, new Style { Background = "#FFC7CE" }));
        Assert.True(source.AddNote("A2", new Note("Monthly")).IsSuccess(out _, out _));
        Assert.True(source.AddHyperlink("A3", Hyperlink.ToCell("Budget", "B3")).IsSuccess(out _, out _));
        Assert.True(source.AddTable(new Table("Costs"), "A1:B3").IsSuccess(out _, out _));
        PageSetup setup = new() { Orientation = PageOrientation.Landscape, PrintArea = "A1:C4" };

        SheetProtection protection = new() { Password = "p" };

        source.PageSetup = setup;
        source.Protection = protection;
        Result<Worksheet> copied = book.CopySheet(source, "Budget (2)");

        Assert.True(copied.IsSuccess(out Worksheet? copy));
        Assert.Equal(1, copy.Index);
        Assert.Equal("SUM(B2:B3)", copy["B4"].Formula);
        Assert.Equal("Budget!B4*2", copy["C4"].Formula);
        Assert.True(copy["A1"].Style.Bold);
        Assert.Equal(20, copy.GetColumnWidth(0));
        Assert.Equal(30, copy.GetRowHeight(0));
        Assert.Equal(1, copy.FrozenRows);
        Assert.Equal("D1:E1", Assert.Single(copy.MergedCells).ToString());
        Assert.Equal(new CellAddress(1, 0), Assert.Single(copy.Notes).Cell);
        Assert.Contains(book.Tables, table => table.Name == "Costs_2" && table.Sheet == "Budget (2)");
        Assert.Same(setup, copy.PageSetup);
        Assert.Same(protection, copy.Protection);

        copy["B2"] = 1300;
        await book.RecalculateAsync();
        Assert.Equal((CellValue)1700, copy["B4"].Value);
        Assert.Equal((CellValue)1600, source["B4"].Value);

        using MemoryStream file = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet2.xml");
        Assert.Contains("<mergeCell ref=\"D1:E1\" />", xml);
        Assert.Contains("<conditionalFormatting sqref=\"B2:B3\">", xml);
        Assert.Contains("location=\"'Budget'!B3\"", xml);
        Assert.Contains("orientation=\"landscape\"", xml);
        Assert.Contains("_xlnm.Print_Area\" localSheetId=\"1\"", TestFiles.ReadPart(file, "xl/workbook.xml"));
    }

    [Fact]
    public async Task A_copy_of_an_opened_sheet_takes_the_files_own_parts()
    {
        Workbook book = Workbook.Create();
        Worksheet source = Sheet(book, "Data");
        source["A1"] = 5;
        source["A2"] = 50;
        source.AddConditionalFormat("A1:A2", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 10, new Style { Bold = true }));
        Assert.True(source.AddHyperlink("B1", Hyperlink.ToCell("Data", "A2")).IsSuccess(out _, out _));
        PageSetup setup = new() { PrintArea = "A1:A2", Margins = PageMargins.Narrow };

        SheetProtection protection = new() { Sort = true };

        source.PageSetup = setup;
        source.Protection = protection;
        using MemoryStream saved = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));
        Worksheet loaded = opened.Sheets[0];
        Assert.True(loaded.InsertRows(0).IsSuccess(out _, out _));

        Assert.True(opened.CopySheet(loaded, "Copy").IsSuccess(out Worksheet? copy));
        Assert.True(copy.InsertRows(0).IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(opened);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet2.xml");
        Assert.Contains("<conditionalFormatting sqref=\"A3:A4\">", xml);
        Assert.Contains("<hyperlink ref=\"B3\" location=\"'Data'!A2\" />", xml);
        Assert.Contains("<sheetProtection sheet=\"1\" objects=\"1\" scenarios=\"1\" sort=\"0\" />", xml);
        Assert.Contains("<pageMargins left=\"0.25\"", xml);
        string workbook = TestFiles.ReadPart(file, "xl/workbook.xml");
        Assert.Contains("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"1\">Copy!$A$3:$A$4</definedName>", workbook);
        Assert.Contains("<definedName name=\"_xlnm.Print_Area\" localSheetId=\"0\">Data!$A$2:$A$3</definedName>", workbook);
    }

    /// <summary>
    /// The answer key is Excel's own copy of such a sheet (Worksheet.Copy via COM): the drawing and
    /// the chart get parts of their own, the chart's series point at the copy, the table is renamed
    /// (and the copy's formulas with it), and the link to a web page is copied; Excel opened the file
    /// written here without repair and read the copy's chart, table, link and formula back.
    /// </summary>
    [Fact]
    public async Task A_copy_of_an_opened_sheet_takes_its_drawing_tables_and_links()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book, "S");
        sheet["A1"] = "Name";
        sheet["B1"] = "Amount";
        sheet["A2"] = "a";
        sheet["B2"] = 1;
        sheet["A3"] = "b";
        sheet["B3"] = 2;
        Assert.True(sheet.AddTable(new Table("T"), "A1:B3").IsSuccess(out _, out _));
        sheet["D1"] = Cell.FromFormula("SUM(T[Amount])");
        Assert.True(sheet.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries("Amount", "S!B2:B3", "S!A2:A3")] }, "F2:K12").IsSuccess(out _, out _));
        Assert.True(Picture.FromBytes(DrawingTests.Png).IsSuccess(out Picture? picture));
        sheet.AddPicture(picture, "M2");
        sheet.AddHyperlink("A2", Hyperlink.ToUrl("https://example.com/"));
        using MemoryStream first = await SaveAsync(book);

        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        Assert.True(opened.CopySheet(opened.Sheets[0], "S2").IsSuccess(out Worksheet? copy));
        Assert.Equal("SUM(T_2[Amount])", copy["D1"].Formula);
        Assert.Equal("SUM(T[Amount])", opened.Sheets[0]["D1"].Formula);
        Assert.Contains(opened.Tables, table => table.Name == "T_2" && table.Sheet == "S2");
        await opened.RecalculateAsync();
        Assert.Equal((CellValue)3, copy["D1"].Value);
        using MemoryStream saved = await SaveAsync(opened);

        Assert.Empty(TestFiles.Validate(saved));
        string rels = TestFiles.ReadPart(saved, "xl/worksheets/_rels/sheet2.xml.rels");
        Assert.Contains("Target=\"/xl/drawings/drawing2.xml\"", rels);
        Assert.Contains("Target=\"/xl/tables/table2.xml\"", rels);
        Assert.Contains("Target=\"https://example.com/\" TargetMode=\"External\"", rels);
        string drawingRels = TestFiles.ReadPart(saved, "xl/drawings/_rels/drawing2.xml.rels");
        Assert.Contains("Target=\"/xl/charts/chart2.xml\"", drawingRels);
        Assert.Contains("Target=\"/xl/media/image1.png\"", drawingRels);
        Assert.Contains("<c:f>'S2'!$B$2:$B$3</c:f>", TestFiles.ReadPart(saved, "xl/charts/chart2.xml"));
        Assert.Contains("<c:f>'S'!$B$2:$B$3</c:f>", TestFiles.ReadPart(saved, "xl/charts/chart1.xml"));
        string table = TestFiles.ReadPart(saved, "xl/tables/table2.xml");
        Assert.Contains("id=\"2\"", table);
        Assert.Contains("name=\"T_2\" displayName=\"T_2\"", table);
        string types = TestFiles.ReadPart(saved, "[Content_Types].xml");
        Assert.Contains("PartName=\"/xl/charts/chart2.xml\"", types);
        Assert.Contains("PartName=\"/xl/tables/table2.xml\"", types);
        Assert.Contains("PartName=\"/xl/drawings/drawing2.xml\"", types);

        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? again));
        Assert.Equal(2, again.Tables.Count);
        Assert.Equal("SUM(T_2[Amount])", again.Sheets[1]["D1"].Formula);
    }

    [Fact]
    public async Task What_cannot_be_copied_yet_is_refused()
    {
        Workbook book = Workbook.Create();
        Worksheet data = Sheet(book, "Data");
        data["A1"] = "Region";
        data["B1"] = "Sales";
        data["A2"] = "North";
        data["B2"] = 5;
        Worksheet pivots = Sheet(book, "Pivots");
        Assert.True(pivots.AddPivotTable(new PivotTable("P", "Data!A1:B2") { Rows = ["Region"], Values = [new PivotValue("Sales")] }, "A1").IsSuccess(out _, out _));
        Worksheet pictures = Sheet(book, "Pictures");
        Assert.True(pictures.AddShape(new Shape(ShapeKind.Rectangle), "B2:D4").IsSuccess(out _, out _));
        using MemoryStream saved = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));

        Assert.Equal(ResultStatus.Invalid, book.CopySheet(pivots, "P2").Status);
        Assert.Equal(ResultStatus.Conflict, book.CopySheet(data, "pivots").Status);
        Assert.True(opened.Sheets[2].AddShape(new Shape(ShapeKind.Ellipse), "F2:G4").IsSuccess(out _, out _));
        Assert.True(opened.CopySheet(opened.Sheets[2], "Pictures 2").IsSuccess(out Worksheet? both));
        Assert.Equal(2, both.Drawings.Count);
        Assert.True(book.CopySheet(pictures, "Pictures 2").IsSuccess(out _));
        Assert.Throws<ArgumentException>(() => opened.CopySheet(data, "X"));
        Assert.Equal(4, book.Sheets.Count);
    }

    [Fact]
    public async Task A_copied_range_moves_its_relative_references()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book, "S");
        Worksheet other = Sheet(book, "T");
        sheet["A1"] = 1;
        sheet["A2"] = 2;
        sheet["B1"] = Cell.FromFormula("=A1*$A$1+A$2", 3);
        sheet["B2"] = Cell.Of(9).Italic();
        Assert.True(sheet.MergeCells("C1:C2").IsSuccess(out _, out _));
        sheet.AddConditionalFormat("A1:A2", ConditionalFormat.WhenFormula("A1>1", new Style { Bold = true }));
        other["F6"] = "replaced";

        Result copied = sheet.CopyRange("A1:C2", other, "E5");
        Result overlap = sheet.CopyRange("A1:B2", sheet, "A2");
        Result edge = sheet.CopyRange("A1:B2", other, new CellAddress(CellAddress.MaxRows - 1, 0).ToString());

        Assert.True(copied.IsSuccess(out _, out _));
        Assert.Equal("E5*$A$1+E$2", other["F5"].Formula);
        Assert.True(other["F6"].Style.Italic);
        Assert.Equal((CellValue)9, other["F6"].Value);
        Assert.Equal("G5:G6", Assert.Single(other.MergedCells).ToString());
        Assert.Equal("C1:C2", Assert.Single(sheet.MergedCells).ToString());
        Assert.True(overlap.IsSuccess(out _, out _));
        Assert.Equal((CellValue)1, sheet["A2"].Value);
        Assert.Equal((CellValue)2, sheet["A3"].Value);
        Assert.Equal("A2*$A$1+A$2", sheet["B2"].Formula);
        Assert.True(sheet["B3"].Style.Italic);
        Assert.Equal(ResultStatus.Invalid, edge.Status);

        await book.RecalculateAsync();
        using MemoryStream file = await SaveAsync(book);
        Assert.Contains("<conditionalFormatting sqref=\"E5:E6\">", TestFiles.ReadPart(file, "xl/worksheets/sheet2.xml"));
        Assert.Contains("<formula>E5&gt;1</formula>", TestFiles.ReadPart(file, "xl/worksheets/sheet2.xml"));
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public void A_copy_across_merged_cells_or_to_another_workbook_is_refused()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = Sheet(book, "S");
        Worksheet target = Sheet(book, "T");
        sheet["A1"] = 1;
        Assert.True(target.MergeCells("B2:C3").IsSuccess(out _, out _));
        Workbook another = Workbook.Create();
        Worksheet elsewhere = Sheet(another, "X");

        Assert.Equal(ResultStatus.Invalid, sheet.CopyRange("A1:B2", target, "C3").Status);
        Assert.Throws<ArgumentException>(() => sheet.CopyRange("A1:B2", elsewhere, "A1"));
    }
}
