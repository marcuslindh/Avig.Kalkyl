namespace Avig.Kalkyl.Tests;

/// <summary>
/// Structured references to Excel tables. The table and the formulas are those Excel 365 saved
/// for a table made through COM on 2026-12-02 (a totals row, a calculated column, a column name
/// with brackets); every expected value is the one Excel saved.
/// </summary>
public class StructuredReferenceTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private static MemoryStream TableFile(params (string Address, string Formula)[] formulas)
    {
        string formulaCells = string.Concat(formulas.Select(formula => $"<c r=\"{formula.Address}\"><f>{System.Security.SecurityElement.Escape(formula.Formula)}</f></c>"));
        string amount = "<f>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Unit '[kr']]]</f>";

        return TestFiles.Package(
            ("[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>
                <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                <Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>
                """),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>"""),
            ("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"""),
            ("xl/worksheets/_rels/sheet1.xml.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/table" Target="../tables/table1.xml"/></Relationships>"""),
            ("xl/tables/table1.xml", $"""
                <table xmlns="{Main}" id="1" name="Sales" displayName="Sales" ref="A1:D7" totalsRowCount="1"><autoFilter ref="A1:D6"/><tableColumns count="4">
                <tableColumn id="1" name="Region" totalsRowLabel="Total"/><tableColumn id="2" name="Qty" totalsRowFunction="sum"/><tableColumn id="3" name="Unit [kr]"/>
                <tableColumn id="4" name="Amount" totalsRowFunction="sum"><calculatedColumnFormula>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Unit '[kr']]]</calculatedColumnFormula></tableColumn></tableColumns></table>
                """),
            ("xl/worksheets/sheet1.xml", $"""
                <worksheet xmlns="{Main}" xmlns:r="{Relationships}"><sheetData>
                <row r="1"><c r="A1" t="inlineStr"><is><t>Region</t></is></c><c r="B1" t="inlineStr"><is><t>Qty</t></is></c><c r="C1" t="inlineStr"><is><t>Unit [kr]</t></is></c><c r="D1" t="inlineStr"><is><t>Amount</t></is></c></row>
                <row r="2"><c r="A2" t="inlineStr"><is><t>East</t></is></c><c r="B2"><v>3</v></c><c r="C2"><v>10</v></c><c r="D2">{amount}</c></row>
                <row r="3"><c r="A3" t="inlineStr"><is><t>West</t></is></c><c r="B3"><v>5</v></c><c r="C3"><v>20</v></c><c r="D3">{amount}</c></row>
                <row r="4"><c r="A4" t="inlineStr"><is><t>East</t></is></c><c r="B4"><v>2</v></c><c r="C4"><v>30</v></c><c r="D4">{amount}</c></row>
                <row r="5"><c r="A5" t="inlineStr"><is><t>North</t></is></c><c r="B5"><v>7</v></c><c r="C5"><v>5</v></c><c r="D5">{amount}</c></row>
                <row r="6"><c r="A6" t="inlineStr"><is><t>West</t></is></c><c r="B6"><v>1</v></c><c r="C6"><v>40</v></c><c r="D6">{amount}</c></row>
                <row r="7"><c r="A7" t="inlineStr"><is><t>Total</t></is></c><c r="B7"><f>SUBTOTAL(109,Sales[Qty])</f></c><c r="D7"><f>SUBTOTAL(109,Sales[Amount])</f></c></row>
                <row r="9">{formulaCells}</row>
                </sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>
                """));
    }

    [Theory]
    [InlineData("SUM(Sales[Qty])", 18)]
    [InlineData("COUNTA(Sales[[#Headers],[Region]:[Unit '[kr']]])", 3)]
    [InlineData("Sales[[#Totals],[Qty]]*10", 180)]
    [InlineData("ROWS(Sales[#All])", 7)]
    [InlineData("SUMIFS(Sales[Qty],Sales[Region],\"East\")", 5)]
    [InlineData("SUM(Sales[])", 388)]
    [InlineData("SUM(Sales)", 388)]
    [InlineData("INDEX(Sales[Unit '[kr']],2)", 20)]
    [InlineData("SUM(Sales[[Qty]:[Unit '[kr']]])", 123)]
    [InlineData("ROWS(Sales[[#Headers],[#Data],[Qty]])", 6)]
    [InlineData("COLUMNS(Sales[#Data])", 4)]
    [InlineData("SUM(Sales[Amount])", 265)]
    [InlineData("SUM(sales[QTY])", 18)]
    public async Task A_structured_reference_reads_the_cells_Excel_reads(string formula, double expected)
    {
        await using MemoryStream file = TableFile(("H9", formula));
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));

        await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal((CellValue)expected, book.Sheets[0]["H9"].Value);
        Assert.Equal((CellValue)265, book.Sheets[0]["D7"].Value);
        Assert.Equal((CellValue)35, book.Sheets[0]["D5"].Value);
    }

    [Theory]
    [InlineData("Sales[Price]", "#REF!")]
    [InlineData("Missing[Qty]", "#REF!")]
    [InlineData("Sales[[#This Row],[Qty]]", "#VALUE!")]
    [InlineData("Sales[[#Bogus],[Qty]]", "#REF!")]
    public async Task A_structured_reference_to_nothing_is_an_error(string formula, string expected)
    {
        await using MemoryStream file = TableFile(("H9", formula));
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));

        await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal(CellValue.Error(expected), book.Sheets[0]["H9"].Value);
    }

    [Fact]
    public async Task A_change_in_the_table_reaches_the_formulas_that_read_it()
    {
        await using MemoryStream file = TableFile(("H9", "SUM(Sales[Amount])"), ("I9", "SUM(Sales)"));
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];
        await book.RecalculateAsync(RecalculationScope.All);

        sheet["B2"] = 100;
        await book.RecalculateAsync();

        Assert.Equal((CellValue)1000, sheet["D2"].Value);
        Assert.Equal((CellValue)1235, sheet["H9"].Value);
        Assert.Equal((CellValue)1235, sheet["D7"].Value);
        Assert.Equal((CellValue)1455, sheet["I9"].Value);
    }

    [Fact]
    public async Task Inside_the_table_a_reference_without_the_table_name_is_to_its_own_table()
    {
        await using MemoryStream file = TableFile();
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];

        sheet["D3"] = Cell.FromFormula("[@Qty]+[@[Unit '[kr']]]");
        await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal((CellValue)25, sheet["D3"].Value);
    }
}
