using System.IO.Compression;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Dynamic arrays: a formula whose result is an array spills into the cells below and to the
/// right, #SPILL! when one of them holds something, and is written as Excel 365 writes it (cm,
/// &lt;f t="array" ref&gt; and metadata.xml), with the _xlfn. prefixes. What Excel showed for the
/// files these tests make was checked through COM on 2026-12-02: the same spill ranges and
/// values, no repair.
/// </summary>
public class SpillTests
{
    private static Worksheet Numbers(out Workbook book)
    {
        book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 5; row++)
        {
            sheet[row, 0] = row + 1;
            sheet[row, 1] = 10 * (row + 1);
        }

        return sheet;
    }

    [Fact]
    public async Task An_array_spills_into_the_cells_below_and_its_range_can_be_read()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["D1"] = Cell.FromFormula("SORT(A1:A5,1,-1)");
        sheet["E1"] = Cell.FromFormula("SUM(D1#)");
        sheet["F1"] = Cell.FromFormula("D3*10");
        sheet["G1"] = Cell.FromFormula("SEQUENCE(2,3)");
        sheet["G5"] = Cell.FromFormula("ROWS(G1#)*10+COLUMNS(G1#)");

        await book.RecalculateAsync();

        Assert.Equal([5.0, 4, 3, 2, 1], Enumerable.Range(0, 5).Select(row => Number(sheet[row, 3])));
        Assert.Null(sheet["D2"].Formula);
        Assert.Equal((CellValue)15, sheet["E1"].Value);
        Assert.Equal((CellValue)30, sheet["F1"].Value);
        Assert.Equal((CellValue)6, sheet["I2"].Value);
        Assert.Equal((CellValue)23, sheet["G5"].Value);
    }

    [Fact]
    public async Task A_cell_in_the_way_makes_SPILL_and_emptying_it_lets_the_array_spill_again()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["D1"] = Cell.FromFormula("SORT(A1:A5,1,-1)");
        await book.RecalculateAsync();

        sheet["D4"] = "in the way";
        await book.RecalculateAsync();

        Assert.Equal(CellValue.Error("#SPILL!"), sheet["D1"].Value);
        Assert.True(sheet["D2"].Value.IsEmpty);
        Assert.Equal((CellValue)"in the way", sheet["D4"].Value);

        sheet.Clear(3, 3);
        await book.RecalculateAsync();

        Assert.Equal((CellValue)2, sheet["D4"].Value);
    }

    [Fact]
    public async Task A_spill_follows_its_source_and_takes_its_values_when_the_formula_goes()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["D1"] = Cell.FromFormula("FILTER(A1:A5,A1:A5>2)");
        await book.RecalculateAsync();
        Assert.Equal((CellValue)5, sheet["D3"].Value);

        sheet["A1"] = 9;
        await book.RecalculateAsync();
        Assert.Equal((CellValue)5, sheet["D4"].Value);

        sheet["A1"] = 1;
        sheet["A2"] = 1;
        sheet["A3"] = 1;
        await book.RecalculateAsync();
        Assert.Equal((CellValue)5, sheet["D2"].Value);
        Assert.True(sheet["D3"].Value.IsEmpty);
        Assert.True(sheet["D4"].Value.IsEmpty);

        sheet["D1"] = 0;
        Assert.True(sheet["D2"].Value.IsEmpty);
    }

    [Fact]
    public async Task A_value_typed_into_a_spilled_cell_blocks_the_array()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["D1"] = Cell.FromFormula("SEQUENCE(3)");
        await book.RecalculateAsync();

        sheet["D2"] = "mine";
        await book.RecalculateAsync();

        Assert.Equal(CellValue.Error("#SPILL!"), sheet["D1"].Value);
        Assert.Equal((CellValue)"mine", sheet["D2"].Value);
    }

    [Fact]
    public async Task A_function_given_a_spilled_range_for_a_single_value_spills_one_result_per_item()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["A6"] = 2;
        sheet["B6"] = 7;
        sheet["D1"] = Cell.FromFormula("UNIQUE(A1:A6)");
        sheet["E1"] = Cell.FromFormula("SUMIFS(B1:B6,A1:A6,D1#)");
        sheet["F1"] = Cell.FromFormula("IF(A1:A3>1,\"many\",\"one\")");

        await book.RecalculateAsync();

        Assert.Equal([10.0, 27, 30, 40, 50], Enumerable.Range(0, 5).Select(row => Number(sheet[row, 4])));
        Assert.Equal((CellValue)"many", sheet["F3"].Value);
        Assert.True(sheet.IsArrayFormula(0, 4));
    }

    [Fact]
    public async Task An_older_formula_from_a_file_intersects_a_range_instead_of_lifting()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["D3"] = Cell.Create(CellValue.Empty, "ABS(A1:A5)", null);
        sheet["E3"] = Cell.FromFormula("ABS(A1:A5)");

        await book.RecalculateAsync();

        Assert.Equal((CellValue)3, sheet["D3"].Value);
        Assert.True(sheet["D4"].Value.IsEmpty);
        Assert.Equal((CellValue)1, sheet["E3"].Value);
        Assert.Equal((CellValue)5, sheet["E7"].Value);
    }

    [Fact]
    public async Task An_array_that_would_leave_the_sheet_is_SPILL()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet[CellAddress.MaxRows - 2, 0] = Cell.FromFormula("SEQUENCE(3)");

        await book.RecalculateAsync();

        Assert.Equal(CellValue.Error("#SPILL!"), sheet[CellAddress.MaxRows - 2, 0].Value);
    }

    [Fact]
    public async Task A_dynamic_array_is_saved_as_Excel_writes_it_and_spills_again_when_opened()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["D1"] = Cell.FromFormula("SORT(A1:A5,1,-1)");
        sheet["E1"] = Cell.FromFormula("SUM(A1:A5*B1:B5)");
        sheet["F1"] = Cell.FromFormula("LET(x,2,x*3)");
        sheet["G1"] = Cell.FromFormula("SUM(D1#)");
        await book.RecalculateAsync();

        await using MemoryStream saved = new();
        await book.SaveAsync(saved);
        string xml = TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml");

        Assert.Contains("<c r=\"D1\" cm=\"1\"><f t=\"array\" ref=\"D1:D5\">_xlfn._xlws.SORT(A1:A5,1,-1)</f>", xml, StringComparison.Ordinal);
        Assert.Contains("<c r=\"E1\" cm=\"1\"><f t=\"array\" ref=\"E1\">SUM(A1:A5*B1:B5)</f>", xml, StringComparison.Ordinal);
        Assert.Contains("<f>_xlfn.LET(_xlpm.x,2,_xlpm.x*3)</f>", xml, StringComparison.Ordinal);
        Assert.Contains("<f>SUM(_xlfn.ANCHORARRAY(D1))</f>", xml, StringComparison.Ordinal);
        Assert.Contains("<c r=\"D2\"><v>4</v></c>", xml, StringComparison.Ordinal);
        Assert.Contains("XLDAPR", TestFiles.ReadPart(saved, "xl/metadata.xml"), StringComparison.Ordinal);
        Assert.Contains("sheetMetadata", TestFiles.ReadPart(saved, "xl/_rels/workbook.xml.rels"), StringComparison.Ordinal);
        Assert.Contains("/xl/metadata.xml", TestFiles.ReadPart(saved, "[Content_Types].xml"), StringComparison.Ordinal);
        Assert.Empty(TestFiles.Validate(saved));

        saved.Position = 0;
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];
        again["A1"] = 7;
        await opened.RecalculateAsync();

        Assert.Equal((CellValue)7, again["D1"].Value);
        Assert.Equal((CellValue)2, again["D5"].Value);
        Assert.Equal((CellValue)21, again["G1"].Value);
    }

    [Fact]
    public async Task A_workbook_without_dynamic_arrays_gets_no_metadata_part()
    {
        Worksheet sheet = Numbers(out Workbook book);
        sheet["D1"] = Cell.FromFormula("SUM(A1:A5)");
        await book.RecalculateAsync();

        await using MemoryStream saved = new();
        await book.SaveAsync(saved);
        saved.Position = 0;
        using ZipArchive archive = new(saved, ZipArchiveMode.Read, true);

        Assert.Null(archive.GetEntry("xl/metadata.xml"));
    }

    /// <summary>A file as Excel 365 saves it: the anchor with cm and a ref, the spilled cells as plain values, and metadata.xml.</summary>
    private static MemoryStream ExcelFile(string metadata)
    {
        const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

        return TestFiles.Package(
            ("[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>
                <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                <Override PartName="/xl/metadata.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"/></Types>
                """),
            ("_rels/.rels", $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"""),
            ("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId4" Type="{Relationships}/sheetMetadata" Target="metadata.xml"/></Relationships>"""),
            ("xl/metadata.xml", metadata),
            ("xl/worksheets/sheet1.xml", $"""
                <worksheet xmlns="{Main}"><sheetData>
                <row r="1"><c r="A1"><v>1</v></c><c r="C1" cm="2"><f t="array" ref="C1:C3">_xlfn.SEQUENCE(3,1,A1)</f><v>1</v></c><c r="D1"><f>_xlfn._xlws.SORT(A1:A3)</f><v>1</v></c></row>
                <row r="2"><c r="A2"><v>2</v></c><c r="C2"><v>2</v></c></row>
                <row r="3"><c r="A3"><v>3</v></c><c r="C3"><v>3</v></c></row>
                </sheetData></worksheet>
                """));
    }

    private const string ExcelMetadata = """
        <metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"><metadataTypes count="2"><metadataType name="XLRICHVALUE" minSupportedVersion="120000"/><metadataType name="XLDAPR" minSupportedVersion="120000"/></metadataTypes>
        <futureMetadata name="XLDAPR" count="1"><bk><extLst><ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk></futureMetadata>
        <cellMetadata count="2"><bk><rc t="1" v="0"/></bk><bk><rc t="2" v="0"/></bk></cellMetadata></metadata>
        """;

    [Fact]
    public async Task An_array_in_a_file_from_Excel_spills_again_and_keeps_the_files_metadata()
    {
        // The dynamic array entry is the second cellMetadata block (cm="2"), pointing at the
        // second metadata type: the index is read from the part, not assumed.
        await using MemoryStream file = ExcelFile(ExcelMetadata);
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];

        sheet["A1"] = 10;
        await book.RecalculateAsync();

        Assert.Equal((CellValue)12, sheet["C3"].Value);

        // An older formula, without cm, is not a dynamic array: it shows one value and spills nothing.
        Assert.Equal((CellValue)2, sheet["D1"].Value);
        Assert.True(sheet["D2"].Value.IsEmpty);

        await using MemoryStream saved = new();
        await book.SaveAsync(saved);
        string xml = TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml");

        Assert.Contains("cm=\"2\"><f t=\"array\" ref=\"C1:C3\">", xml, StringComparison.Ordinal);
        Assert.Equal(ExcelMetadata.Replace("\r\n", "\n", StringComparison.Ordinal), TestFiles.ReadPart(saved, "xl/metadata.xml").Replace("\r\n", "\n", StringComparison.Ordinal));
        saved.Position = 0;
        using ZipArchive archive = new(saved, ZipArchiveMode.Read, true);
        Assert.Single(archive.Entries, entry => entry.FullName.Contains("metadata", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Typing_into_a_cell_an_array_from_a_file_spilled_into_blocks_it()
    {
        await using MemoryStream file = ExcelFile(ExcelMetadata);
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];

        sheet["C2"] = "mine";
        await book.RecalculateAsync();

        Assert.Equal(CellValue.Error("#SPILL!"), sheet["C1"].Value);
    }

    [Theory]
    [InlineData("LET(x,2,y,3,x*y)", "_xlfn.LET(_xlpm.x,2,_xlpm.y,3,_xlpm.x*_xlpm.y)")]
    [InlineData("LAMBDA(Value,Value+1)(4)", "_xlfn.LAMBDA(_xlpm.Value,_xlpm.Value+1)(4)")]
    [InlineData("MAP(A1:A3,LAMBDA(v,v*2))", "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v*2))")]
    [InlineData("GROUPBY(A1:A5,B1:B5,SUM)", "_xlfn.GROUPBY(A1:A5,B1:B5,_xleta.SUM)")]
    [InlineData("FILTER(A1:B5,A1:A5>2)", "_xlfn._xlws.FILTER(A1:B5,A1:A5>2)")]
    [InlineData("SUM(D1#)+Data!E1#", "SUM(_xlfn.ANCHORARRAY(D1))+_xlfn.ANCHORARRAY(Data!E1)")]
    [InlineData("STDEV.S(A1:A5)+IFERROR(1/0,2)", "_xlfn.STDEV.S(A1:A5)+IFERROR(1/0,2)")]
    [InlineData("_xlfn.XLOOKUP(3,A1:A5,B1:B5)", "_xlfn.XLOOKUP(3,A1:A5,B1:B5)")]
    [InlineData("_xlfn.LET(_xlpm.x,2,_xlpm.x)", "_xlfn.LET(_xlpm.x,2,_xlpm.x)")]
    [InlineData("SUM(Rates)", "SUM(Rates)")]
    public void Formulas_are_written_with_the_prefixes_Excel_writes(string formula, string expected)
    {
        Assert.Equal(expected, FormulaFile.ToFile(formula, name => name == "Rates"));
    }

    [Fact]
    public void A_defined_name_that_is_also_a_function_name_is_not_a_function_value()
    {
        Assert.Equal("SUM(Total)", FormulaFile.ToFile("SUM(Total)", name => name == "Total"));
        Assert.Equal("_xlfn.BYROW(A1:B2,_xleta.SUM)", FormulaFile.ToFile("BYROW(A1:B2,SUM)", name => false));
    }

    private static double Number(Cell cell)
    {
        Assert.True(cell.Value.TryGetNumber(out double number), $"{cell} is not a number.");

        return number;
    }
}
