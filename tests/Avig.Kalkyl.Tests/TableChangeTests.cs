namespace Avig.Kalkyl.Tests;

/// <summary>
/// Tables changed after they were added or read: ResizeTable, AddTableRow and RemoveTable. The
/// answer key is Excel 365 via COM: Resize takes the whole table, totals row included, and moves the
/// totals row to the last row of the range, clearing the old one; a new row moves the totals row
/// down and gets the calculated column's formula; Convert to Range writes the references to the
/// table as cells with the sheet's name (S!$B$2:$B$6, and S!$B2 for [@Amount]). Excel opened the
/// files written here without repair and read back the tables, the formulas and the defined names.
/// </summary>
public class TableChangeTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private static Worksheet SalesSheet(out Workbook book)
    {
        book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Name";
        sheet["B1"] = "Amount";
        sheet["A2"] = "a";
        sheet["B2"] = 1;
        sheet["A3"] = "b";
        sheet["B3"] = 2;
        Table table = new("T") { TotalsLabel = "Total" };

        table.Totals["Amount"] = TotalsFunction.Sum;
        Assert.True(sheet.AddTable(table, "A1:B3").IsSuccess(out _, out _));

        return sheet;
    }

    /// <summary>Excel's file: T with a calculated column and a totals row, U, and a name that refers to U.</summary>
    private static MemoryStream ExcelFile()
    {
        const string revision = "xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:Ignorable=\"xr xr3\" xmlns:xr=\"http://schemas.microsoft.com/office/spreadsheetml/2014/revision\" xmlns:xr3=\"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3\"";

        return TestFiles.Package(
            ("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/><Override PartName="/xl/tables/table2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>"""),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="Vs">U[V]</definedName></definedNames></workbook>"""),
            ("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"""),
            ("xl/worksheets/_rels/sheet1.xml.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/table" Target="../tables/table1.xml"/><Relationship Id="rId2" Type="{Relationships}/table" Target="../tables/table2.xml"/></Relationships>"""),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}" xmlns:r="{Relationships}"><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>Name</t></is></c><c r="B1" t="inlineStr"><is><t>Amount</t></is></c><c r="C1" t="inlineStr"><is><t>Double</t></is></c><c r="F1" t="inlineStr"><is><t>K</t></is></c><c r="G1" t="inlineStr"><is><t>V</t></is></c><c r="I1"><f>SUM(U[V])+SUM(T[Amount])</f><v>13</v></c></row><row r="2"><c r="A2" t="inlineStr"><is><t>a</t></is></c><c r="B2"><v>1</v></c><c r="C2"><f>T[[#This Row],[Amount]]*2</f><v>2</v></c><c r="F2" t="inlineStr"><is><t>x</t></is></c><c r="G2"><v>10</v></c></row><row r="3"><c r="A3" t="inlineStr"><is><t>b</t></is></c><c r="B3"><v>2</v></c><c r="C3"><f>T[[#This Row],[Amount]]*2</f><v>4</v></c></row><row r="4"><c r="A4" t="inlineStr"><is><t>Summa</t></is></c><c r="B4"><f>SUBTOTAL(109,T[Amount])</f><v>3</v></c><c r="C4"><f>SUBTOTAL(109,T[Double])</f><v>6</v></c></row></sheetData><tableParts count="2"><tablePart r:id="rId1"/><tablePart r:id="rId2"/></tableParts></worksheet>"""),
            ("xl/tables/table1.xml", $$"""<table xmlns="{{Main}}" {{revision}} id="1" xr:uid="{6E751701-3FE4-4D14-A38B-CB0CF66CA82D}" name="T" displayName="T" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3" xr:uid="{6E751701-3FE4-4D14-A38B-CB0CF66CA82D}"/><tableColumns count="3"><tableColumn id="1" xr3:uid="{48D751CB-5878-4B61-9DCC-4999FACC2C90}" name="Name" totalsRowLabel="Summa"/><tableColumn id="2" xr3:uid="{7C9B34D9-E25B-4205-9BEC-1165A9A6166B}" name="Amount" totalsRowFunction="sum"/><tableColumn id="3" xr3:uid="{E628C8E4-6E1F-4D9F-8A78-1B023478566B}" name="Double" totalsRowFunction="sum"><calculatedColumnFormula>T[[#This Row],[Amount]]*2</calculatedColumnFormula></tableColumn></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>"""),
            ("xl/tables/table2.xml", $$"""<table xmlns="{{Main}}" {{revision}} id="2" xr:uid="{C58D3CA5-B7A7-4B27-A0F0-08E87A924B68}" name="U" displayName="U" ref="F1:G2" totalsRowShown="0"><autoFilter ref="F1:G2" xr:uid="{C58D3CA5-B7A7-4B27-A0F0-08E87A924B68}"/><tableColumns count="2"><tableColumn id="1" xr3:uid="{C5B7D8E8-63CD-4D47-84C5-AD0DF5B58305}" name="K"/><tableColumn id="2" xr3:uid="{5D3E3967-4664-45FB-8664-46BBB8D8889E}" name="V"/></tableColumns><tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>"""));
    }

    [Fact]
    public async Task Resize_takes_the_whole_table_and_moves_the_totals_row()
    {
        Worksheet sheet = SalesSheet(out Workbook book);
        sheet["C1"] = "Note";

        // As Excel's Resize: A1:C6 is heading, data and totals; the totals go to row 6 and row 4 is cleared.
        Assert.True(sheet.ResizeTable("T", "A1:C6").IsSuccess(out _, out _));

        TableInfo table = Assert.Single(book.Tables);
        Assert.Equal("A1:C6", table.Range.ToString());
        Assert.Equal(["Name", "Amount", "Note"], table.Columns);
        Assert.True(sheet["B4"].IsEmpty);
        Assert.True(sheet["A4"].IsEmpty);
        Assert.Equal("SUBTOTAL(109,T[Amount])", sheet["B6"].Formula);
        Assert.Equal((CellValue)"Total", sheet["A6"].Value);
        sheet["B4"] = 4;
        await book.RecalculateAsync();
        Assert.Equal((CellValue)7, sheet["B6"].Value);

        using MemoryStream file = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(file));
        string part = TestFiles.ReadPart(file, "xl/tables/table1.xml");
        Assert.Contains("ref=\"A1:C6\"", part);
        Assert.Contains("<autoFilter ref=\"A1:C5\"", part);
        Assert.Contains("<tableColumns count=\"3\">", part);

        // A narrower table: the totals row stays, the column that leaves keeps its cells.
        Assert.True(sheet.ResizeTable("T", "A1:B6").IsSuccess(out _, out _));
        Assert.Equal(["Name", "Amount"], book.Tables.Single().Columns);
        Assert.Equal((CellValue)"Note", sheet["C1"].Value);
    }

    [Fact]
    public void Resize_refuses_what_Excel_refuses()
    {
        Worksheet sheet = SalesSheet(out Workbook book);
        sheet["E1"] = "K";
        sheet["E2"] = 1;
        Assert.True(sheet.AddTable(new Table("Other"), "E1:E2").IsSuccess(out _, out _));
        sheet["B9"] = "in the way";

        Assert.Equal(ResultStatus.NotFound, sheet.ResizeTable("Missing", "A1:B5").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.ResizeTable("T", "A2:B5").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.ResizeTable("T", "A1:B2").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.ResizeTable("T", "H1:I5").Status);
        Assert.Equal(ResultStatus.Conflict, sheet.ResizeTable("T", "A1:E5").Status);
        Assert.Equal(ResultStatus.Conflict, sheet.ResizeTable("T", "A1:B9").Status);
        Assert.True(book.AddSheet("Other sheet").IsSuccess(out Worksheet? other));
        Assert.Equal(ResultStatus.NotFound, other.ResizeTable("T", "A1:B5").Status);
        Assert.Equal("A1:B4", book.Tables.Single(table => table.Name == "T").Range.ToString());
    }

    [Fact]
    public async Task A_row_added_goes_above_the_totals_with_the_style_of_the_row_above()
    {
        Worksheet sheet = SalesSheet(out Workbook book);
        sheet["B3"] = Cell.Of(2).NumberFormat("0.00");

        Assert.True(sheet.AddTableRow("T", ["c", 3]).IsSuccess(out _, out _));
        Assert.True(sheet.AddTableRow("T", ["d"]).IsSuccess(out _, out _));

        Assert.Equal("A1:B6", book.Tables.Single().Range.ToString());
        Assert.Equal((CellValue)"c", sheet["A4"].Value);
        Assert.Equal("0.00", sheet["B4"].Style.NumberFormat);
        Assert.Equal("0.00", sheet["B5"].Style.NumberFormat);
        Assert.True(sheet["B5"].Value.IsEmpty);
        Assert.Equal("SUBTOTAL(109,T[Amount])", sheet["B6"].Formula);
        await book.RecalculateAsync();
        Assert.Equal((CellValue)6, sheet["B6"].Value);

        sheet["A7"] = "in the way";
        Assert.Equal(ResultStatus.Conflict, sheet.AddTableRow("T", ["e"]).Status);
        Assert.Throws<ArgumentException>(() => sheet.AddTableRow("T", ["a", 1, 2]));
        using MemoryStream file = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public void A_table_taken_away_leaves_its_cells_and_formulas_get_them()
    {
        // Excel's own case: T at A1:C7, data in rows 2–6, totals in row 7, on S; formulas on S and O.
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("O").IsSuccess(out Worksheet? other));
        sheet["A1"] = "Name";
        sheet["B1"] = "Amount";
        sheet["C1"] = "Double";

        for (int row = 1; row <= 5; row++)
        {
            sheet[row, 0] = "n" + row;
            sheet[row, 1] = row;
        }

        Table table = new("T");
        table.Totals["Amount"] = TotalsFunction.Sum;
        Assert.True(sheet.AddTable(table, "A1:C6").IsSuccess(out _, out _));
        sheet["C2"] = Cell.FromFormula("T[[#This Row],[Amount]]*2");
        sheet["D1"] = Cell.FromFormula("SUM(T[Amount])");
        other["A1"] = Cell.FromFormula("SUM(T[Amount])+COUNTA(T[#All])+T[[#Totals],[Amount]]+SUM(T[[#Headers],[Name]:[Amount]])+SUM(T)");

        Assert.True(sheet.RemoveTable("T").IsSuccess(out _, out _));

        Assert.Empty(book.Tables);
        Assert.Equal("SUM(S!$B$2:$B$6)", sheet["D1"].Formula);
        Assert.Equal("S!$B2*2", sheet["C2"].Formula);
        Assert.Equal("SUBTOTAL(109,S!$B$2:$B$6)", sheet["B7"].Formula);
        Assert.Equal("SUM(S!$B$2:$B$6)+COUNTA(S!$A$1:$C$7)+S!$B$7+SUM(S!$A$1:$B$1)+SUM(S!$A$2:$C$6)", other["A1"].Formula);
        Assert.Equal((CellValue)"Amount", sheet["B1"].Value);
        Assert.Equal(ResultStatus.NotFound, sheet.RemoveTable("T").Status);
    }

    [Fact]
    public void A_table_a_pivot_table_is_made_from_stays()
    {
        Worksheet sheet = SalesSheet(out Workbook book);
        Assert.True(book.AddSheet("P").IsSuccess(out Worksheet? pivots));
        Assert.True(pivots.AddPivotTable(new PivotTable("Pivot", "T") { Rows = ["Name"], Values = [new PivotValue("Amount")] }, "A3").IsSuccess(out _, out _));

        Assert.Equal(ResultStatus.Invalid, sheet.RemoveTable("T").Status);
    }

    [Fact]
    public async Task The_files_own_tables_change_and_go()
    {
        await using MemoryStream original = ExcelFile();
        Assert.True((await Workbook.OpenAsync(original)).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];

        Assert.True(sheet.AddTableRow("T", ["c", 3]).IsSuccess(out _, out _));
        Assert.True(sheet.AddTableRow("T", ["d", 4]).IsSuccess(out _, out _));
        Assert.True(sheet.ResizeTable("T", "A1:D6").IsSuccess(out _, out _));
        Assert.True(sheet.RemoveTable("U").IsSuccess(out _, out _));
        Assert.True(sheet.InsertRows(0, 1).IsSuccess(out _, out _));

        // The calculated column's formula went into the new rows; the totals row is under them.
        Assert.Equal("T[[#This Row],[Amount]]*2", sheet["C5"].Formula);
        Assert.Equal("T[[#This Row],[Amount]]*2", sheet["C6"].Formula);
        Assert.Equal("SUBTOTAL(109,T[Amount])", sheet["B7"].Formula);
        Assert.Equal((CellValue)"Column4", sheet["D2"].Value);
        Assert.Equal("SUM(S!$G$3)+SUM(T[Amount])", sheet["I2"].Formula);
        await book.RecalculateAsync();
        Assert.Equal((CellValue)20, sheet["I2"].Value);

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string table = TestFiles.ReadPart(saved, "xl/tables/table1.xml");
        Assert.Contains("ref=\"A2:D7\"", table);
        Assert.Contains("<autoFilter ref=\"A2:D6\"", table);
        Assert.Contains("<tableColumns count=\"4\">", table);
        Assert.Contains("<tableColumn id=\"3\" xr3:uid=\"{E628C8E4-6E1F-4D9F-8A78-1B023478566B}\" name=\"Double\" totalsRowFunction=\"sum\"><calculatedColumnFormula>T[[#This Row],[Amount]]*2</calculatedColumnFormula></tableColumn>", table);
        Assert.Contains("<tableColumn id=\"4\" name=\"Column4\" />", table);

        // U is gone with its relationship, its content type and its tablePart; the name has its cells.
        Assert.Throws<InvalidOperationException>(() => TestFiles.ReadPart(saved, "xl/tables/table2.xml"));
        Assert.DoesNotContain("table2.xml", TestFiles.ReadPart(saved, "xl/worksheets/_rels/sheet1.xml.rels"));
        Assert.DoesNotContain("table2.xml", TestFiles.ReadPart(saved, "[Content_Types].xml"));
        Assert.Contains("<tableParts count=\"1\"><tablePart r:id=\"rId1\" /></tableParts>", TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml"));
        Assert.Contains("<definedName name=\"Vs\">S!$G$3</definedName>", TestFiles.ReadPart(saved, "xl/workbook.xml"));
    }
}
