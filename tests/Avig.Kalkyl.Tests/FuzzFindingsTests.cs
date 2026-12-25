using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Every bug the fuzz harness (tools/Avig.Kalkyl.Fuzz) has found, as a test, so that it stays
/// fixed without the fuzzer having to find it again.
/// </summary>
public class FuzzFindingsTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private const string ContentTypes = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
        <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
        <Default Extension="xml" ContentType="application/xml"/>
        <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
        <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
        </Types>
        """;

    private const string Workbook1 = $"""
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>
        """;

    private const string WorkbookRelationships = $"""
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <Relationships xmlns="{PackageRelationships}">
        <Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/>
        <Relationship Id="rId2" Type="{Relationships}/styles" Target="styles.xml"/>
        </Relationships>
        """;

    private const string Styles = $"""
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <styleSheet xmlns="{Main}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><cellXfs count="1"><xf numFmtId="0" fontId="0"/></cellXfs></styleSheet>
        """;

    private static MemoryStream File(string sheetData, string? workbook = null, string? relationships = null, string? contentTypes = null, string? styles = null, string sheetPrefix = "")
    {
        return TestFiles.Package(
            ("[Content_Types].xml", contentTypes ?? ContentTypes),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", workbook ?? Workbook1),
            ("xl/_rels/workbook.xml.rels", relationships ?? WorkbookRelationships),
            ("xl/styles.xml", styles ?? Styles),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}">{sheetPrefix}<sheetData>{sheetData}</sheetData></worksheet>"""));
    }

    private static async Task<Workbook> OpenAsync(Stream file)
    {
        Result<Workbook> opened = await Workbook.OpenAsync(file);
        Assert.True(opened.IsSuccess(out Workbook? book), opened.Error);

        return book;
    }

    private static async Task<Workbook> SaveAndReopenAsync(Workbook book)
    {
        await using MemoryStream saved = new();
        await book.SaveAsync(saved);
        saved.Position = 0;

        return await OpenAsync(saved);
    }

    [Fact]
    public async Task A_broken_content_types_part_is_reported_when_the_file_is_opened_not_thrown_when_it_is_saved()
    {
        await using MemoryStream file = File("""<row r="1"><c r="A1"><v>1</v></c></row>""", contentTypes: "<Types><Default Extension=\"xml\" <");

        Result<Workbook> opened = await Workbook.OpenAsync(file);

        Assert.True(opened.IsFailure(out string? error, out _));
        Assert.Contains("[Content_Types].xml", error, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("<row r=\"1\"><c r=\"A1\"><v>1<</v></c></row>")]
    [InlineData("<row r=\"1\"><c r=\"A1\" t=\"inlineStr\"><is><t>x</is></c></row>")]
    [InlineData("<row r=\"1\"><c r=\"A1\"><f>A2</c></row>")]
    public async Task Broken_xml_inside_a_cell_is_an_InvalidDataException_like_broken_xml_between_cells(string sheetData)
    {
        await using MemoryStream file = File(sheetData);

        await Assert.ThrowsAsync<InvalidDataException>(() => TestFiles.ReadRowsAsync(file));
    }

    [Theory]
    [InlineData("1e309")]
    [InlineData("-1E+400")]
    [InlineData("NaN")]
    [InlineData("Infinity")]
    public async Task A_number_Excel_cannot_hold_makes_the_cell_damaged(string stored)
    {
        await using MemoryStream file = File($"""<row r="1"><c r="A1"><v>{stored}</v></c></row>""");

        await Assert.ThrowsAsync<InvalidDataException>(() => TestFiles.ReadRowsAsync(file));
        file.Position = 0;
        Assert.True((await Workbook.OpenAsync(file)).IsFailure(out _, out _));
    }

    [Fact]
    public async Task A_row_after_the_last_row_of_a_sheet_makes_the_file_damaged()
    {
        await using MemoryStream file = File("""<row r="1048577"><c><f>1</f></c></row>""");

        await Assert.ThrowsAsync<InvalidDataException>(() => TestFiles.ReadRowsAsync(file));
        file.Position = 0;
        Assert.True((await Workbook.OpenAsync(file)).IsFailure(out _, out _));
    }

    [Fact]
    public async Task Rows_outside_sheetData_are_not_rows_of_the_sheet_in_either_reader()
    {
        // Found by the night run (xlsx-part): the document model keeps an unknown element as it is,
        // and the streaming reader read the rows inside it, so a workbook the package saved was damaged.
        const string unknown = """<x:extra xmlns:x="urn:example"><row r="1048576"><c r="A1048576"><v>9</v></c></row><row r="2"/></x:extra>""";
        await using MemoryStream file = File("""<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="A3"><v>3</v></c></row>""", sheetPrefix: unknown);

        List<Row> rows = await TestFiles.ReadRowsAsync(file);
        Assert.Equal([0, 2], rows.Select(row => row.Index));

        file.Position = 0;
        Workbook book = await OpenAsync(file);
        Workbook again = await SaveAndReopenAsync(book);
        Assert.Equal((CellValue)3, again.Sheets[0][2, 0].Value);

        await using MemoryStream saved = new();
        await again.SaveAsync(saved);
        saved.Position = 0;
        Assert.Equal([0, 2], (await TestFiles.ReadRowsAsync(saved)).Select(row => row.Index));
    }

    [Theory]
    [InlineData("2147483647")]
    [InlineData("0")]
    [InlineData("-5")]
    public async Task A_font_size_Excel_cannot_show_is_ignored(string size)
    {
        string styles = $"""<styleSheet xmlns="{Main}"><fonts count="2"><font><sz val="11"/></font><font><b/><sz val="{size}"/></font></fonts><cellXfs count="2"><xf fontId="0"/><xf fontId="1"/></cellXfs></styleSheet>""";
        await using MemoryStream file = File("""<row r="1"><c r="A1" s="1"><v>1</v></c></row>""", styles: styles);

        List<Row> rows = await TestFiles.ReadRowsAsync(file);

        Assert.True(rows[0][0].Style.Bold);
        Assert.Null(rows[0][0].Style.FontSize);
    }

    [Fact]
    public async Task An_unknown_element_before_sheetData_does_not_lose_the_edit()
    {
        await using MemoryStream file = File("""<row r="1"><c r="A1"><v>1</v></c></row>""", sheetPrefix: "<x14:unknown xmlns:x14=\"urn:other\"/><si/>");
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["A1"] = "changed";

        Workbook again = await SaveAndReopenAsync(book);

        Assert.Equal((CellValue)"changed", again.Sheets[0]["A1"].Value);
    }

    [Fact]
    public async Task An_unknown_element_before_sheets_does_not_list_every_sheet_twice()
    {
        string workbook = $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><workbookPr_x/><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>""";
        await using MemoryStream file = File("""<row r="1"><c r="A1"><v>1</v></c></row>""", workbook);
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["A1"] = 2;

        Workbook again = await SaveAndReopenAsync(book);

        Assert.Single(again.Sheets);
    }

    [Fact]
    public async Task A_relationship_without_a_target_is_saved_without_one()
    {
        string relationships = $"""
            <Relationships xmlns="{PackageRelationships}">
            <Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/>
            <Relationship Id="rId1" Type="{Relationships}/other"/>
            </Relationships>
            """;
        await using MemoryStream file = File("""<row r="1"><c r="A1"><v>1</v></c></row>""", relationships: relationships);
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["A1"] = 2;

        Workbook again = await SaveAndReopenAsync(book);

        Assert.Single(again.Sheets);
        Assert.Equal((CellValue)2, again.Sheets[0]["A1"].Value);
    }

    [Theory]
    [InlineData("a\rb")]
    [InlineData("\r")]
    [InlineData("line\r\nbreak")]
    [InlineData("_xc1e5\uD800")]
    [InlineData("_x0041\u0001")]
    public async Task Text_reads_back_as_it_was_written(string text)
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "Data");
            await sheet.WriteRowAsync([text]);
        });

        List<Row> rows = await TestFiles.ReadRowsAsync(file);

        Assert.Equal((CellValue)text, rows[0][0].Value);
        Assert.Equal(text, CellText.Decode(CellText.Encode(text)));
    }

    [Fact]
    public async Task The_last_millisecond_Excel_can_hold_reads_back_as_a_date()
    {
        DateTime last = new(9999, 12, 31, 23, 59, 59, 999, DateTimeKind.Unspecified);
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "Data");
            await sheet.WriteRowAsync([last]);
        });

        List<Row> rows = await TestFiles.ReadRowsAsync(file);

        Assert.True(rows[0].TryGetDate(0, out DateTime read));
        Assert.Equal(last, read);
    }

    [Theory]
    [InlineData(2_958_465.9999999999, false)]
    [InlineData(2_958_466, false)]
    [InlineData(2_957_003.9999999999, true)]
    [InlineData(2_957_004, true)]
    [InlineData(2_958_000, true)]
    public void A_serial_past_the_end_of_9999_is_not_a_date_and_does_not_throw(double serial, bool uses1904)
    {
        Assert.False(ExcelDate.TryFromSerial(serial, uses1904, out _));
    }

    [Theory]
    [InlineData(59.99999999999999, "1900-02-28T00:00:00")]
    [InlineData(59.9999999999, "1900-02-28T00:00:00")]
    [InlineData(59.999, "1900-02-28T23:58:33.6")]
    [InlineData(60.99999999999999, "1900-03-01T00:00:00")]
    public void A_serial_that_rounds_onto_a_side_of_the_made_up_day_is_read_on_that_side(double serial, string expected)
    {
        // Found by the night run (excel-date): 59.99999999999999 was read as before the made-up
        // 1900-02-29 and then rounded to 1900-03-01, which writes back as 61.
        Assert.True(ExcelDate.TryFromSerial(serial, false, out DateTime date));

        Assert.Equal(DateTime.Parse(expected, System.Globalization.CultureInfo.InvariantCulture), date);
        Assert.True(ExcelDate.ToSerial(date) <= Math.Round(serial, 6), "A date never writes back as a later serial than it was read from.");
    }

    [Theory]
    [InlineData("=REPT(\"\",2147483647)", "")]
    [InlineData("=REPT(\"\",2147483648)", "#VALUE!")]
    [InlineData("=REPT(\"\",1E+15)", "#VALUE!")]
    public void REPT_of_empty_text_is_empty_up_to_Excels_largest_count(string formula, string expected)
    {
        Assert.Equal(expected, Formula.Evaluate(formula).ToString());
    }

    [Theory]
    [InlineData("=REPT(\"ab\",1E+15)")]
    [InlineData("=REPT(\"a\",2147483648)")]
    [InlineData("=REPT(\"ab\",16384)")]
    public void REPT_past_the_text_limit_is_VALUE(string formula)
    {
        Assert.Equal(CellValue.Error("#VALUE!"), Formula.Evaluate(formula));
    }

    /// <summary>LOOKUP with no result vector used to index past an empty array (fuzz finding crash-3ce4567c).</summary>
    [Theory]
    [InlineData("=LOOKUP(\"?\",XFD1)")]
    [InlineData("=LOOKUP(1,XFD1)")]
    [InlineData("=LOOKUP(\"?\",XFD1:XFD3)")]
    public void LOOKUP_in_a_reference_without_data_is_NA(string formula)
    {
        Assert.Equal(CellValue.Error("#N/A"), Formula.Evaluate(formula));
    }

    [Theory]
    [InlineData("Other!#REF!")]
    [InlineData("'Other sheet'!#REF!+1")]
    [InlineData("SUM(Data!#ref!)")]
    public void A_sheet_reference_to_deleted_cells_parses_and_is_REF(string formula)
    {
        Assert.True(FormulaParser.Parse(formula).IsSuccess(out _));
        Assert.Equal(CellValue.Error("#REF!"), Formula.Evaluate(formula));
    }

    /// <summary>
    /// These used to overflow the stack, which ends the process: no catch runs, so one formula
    /// typed by a user or read from a file brought down the whole program.
    /// </summary>
    [Theory]
    [InlineData("parentheses", 256)]
    [InlineData("parentheses", 4000)]
    [InlineData("signs", 256)]
    [InlineData("signs", 8000)]
    [InlineData("functions", 65)]
    [InlineData("functions", 1500)]
    public void Nesting_past_the_limit_is_Invalid_and_does_not_end_the_process(string kind, int depth)
    {
        string formula = Nested(kind, depth, "1");

        Assert.True(FormulaParser.Parse(formula).IsFailure(out string? error, out _));
        Assert.Contains("levels", error, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("parentheses", 255)]
    [InlineData("signs", 255)]
    [InlineData("functions", 64)]
    public void Nesting_up_to_the_limit_is_calculated(string kind, int depth)
    {
        Assert.Equal(1, Math.Abs(Formula.Number(Nested(kind, depth, "1"))));
    }

    private static string Nested(string kind, int depth, string inner)
    {
        return kind switch
        {
            "parentheses" => new string('(', depth) + inner + new string(')', depth),
            "signs" => new string('-', depth) + inner,
            _ => string.Concat(Enumerable.Repeat("ABS(", depth)) + inner + new string(')', depth),
        };
    }

    [Theory]
    [InlineData("+", 4000, 4000)]
    [InlineData("-", 4000, -3998)]
    [InlineData("*", 4000, 1)]
    [InlineData("^", 4000, 1)]
    public void A_chain_of_thousands_of_operators_is_calculated(string op, int terms, double expected)
    {
        Assert.Equal(expected, Formula.Number(string.Join(op, Enumerable.Repeat("1", terms))));
    }

    [Fact]
    public async Task A_chain_of_thousands_of_operators_is_recalculated_in_a_cell()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 2;
        sheet["B1"] = Cell.FromFormula(string.Join("+", Enumerable.Repeat("A1", 2000)));

        await book.RecalculateAsync();

        Assert.Equal((CellValue)4000, sheet["B1"].Value);
    }

    [Fact]
    public async Task A_formula_of_arrays_just_under_the_limit_stops_soon_after_it_is_cancelled()
    {
        // Found by the night run (formula, timeouts): each comparison makes a new array of 9 million
        // values, under KalkylLimits.MaxArrayCells, so a chain of them takes seconds. Time is the
        // caller's to limit, and the token has to stop it within one row of the array. The arrays
        // of one formula together now have a budget too, which stops this chain at its third
        // array, so the limit is lifted here to keep the token tested.
        Workbook book = Workbook.Create();
        book.Limits = KalkylLimits.Default with { MaxArrayCells = long.MaxValue };

        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 8; row++)
        {
            sheet[row, 3] = row;
        }

        string formula = "rDF:P&6=2^64:811" + string.Concat(Enumerable.Repeat("<D1", 200));
        using CancellationTokenSource cancel = new(TimeSpan.FromMilliseconds(300));
        System.Diagnostics.Stopwatch watch = System.Diagnostics.Stopwatch.StartNew();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => Task.Run(() => book.Evaluate(formula, sheet, cancel.Token)));

        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(3), $"Cancelled after {watch.Elapsed.TotalSeconds:N1} s.");

        sheet["F1"] = Cell.FromFormula(formula);
        using CancellationTokenSource cancelRecalculation = new(TimeSpan.FromMilliseconds(300));
        watch.Restart();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => book.RecalculateAsync(RecalculationScope.All, cancelRecalculation.Token));

        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(3), $"Recalculation cancelled after {watch.Elapsed.TotalSeconds:N1} s.");
    }

    [Fact]
    public void A_formula_moved_off_the_sheet_still_parses()
    {
        Assert.True(FormulaShifter.Shift("Other!A1+'Data'!A1:A3", -5, 0).IsSuccess(out string? moved));

        Assert.Equal("Other!#REF!+Data!#REF!", moved);
        Assert.True(FormulaParser.Parse(moved).IsSuccess(out _));
    }

    /// <summary>
    /// Found by xlsx-part and zip-raw: the reader finds xl/workbook.xml also when the package root
    /// has no relationship to it, but RemoveActiveContent only kept what the root led to, so the
    /// shared strings were left out and the saved file was damaged.
    /// </summary>
    [Theory]
    [InlineData("missing")]
    [InlineData("empty")]
    public async Task Without_root_relationships_RemoveActiveContent_keeps_what_the_workbook_uses(string root)
    {
        List<(string Path, string Content)> parts =
        [
            ("[Content_Types].xml", ContentTypes),
            ("xl/workbook.xml", Workbook1),
            ("xl/_rels/workbook.xml.rels", WorkbookRelationships.Replace("</Relationships>", $"<Relationship Id=\"rId3\" Type=\"{Relationships}/sharedStrings\" Target=\"sharedStrings.xml\"/></Relationships>", StringComparison.Ordinal)),
            ("xl/styles.xml", Styles),
            ("xl/sharedStrings.xml", $"""<sst xmlns="{Main}" count="1" uniqueCount="1"><si><t>kept</t></si></sst>"""),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row></sheetData></worksheet>"""),
        ];

        if (root == "empty")
        {
            parts.Add(("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"/>"""));
        }

        await using MemoryStream file = TestFiles.Package([.. parts]);
        Workbook book = await OpenAsync(file);
        Assert.True(book.RemoveActiveContent().IsSuccess(out _, out _));

        Workbook again = await SaveAndReopenAsync(book);

        Assert.Equal((CellValue)"kept", again.Sheets[0]["A1"].Value);
    }

    [Theory]
    [InlineData("A1:'Data'!B2", "A1:'Data'!B2")]
    [InlineData("=FALSE:'Data'!A1:A3", "FALSE:'Data'!A1:A3")]
    [InlineData("XFD1:'Other'!B:B", "XFD1:'Other'!B:B")]
    [InlineData("1+'Data'!A1:A3", "1+Data!A1:A3")]
    public void A_sheet_name_after_a_colon_stays_quoted_so_it_does_not_become_a_3d_reference(string formula, string expected)
    {
        // Found by the smoke run after the 3D fix (formula-shift): A1:'Data'!B2, the area from A1
        // to Data!B2, was written A1:Data!B2, which reads as the 3D reference 'A1:Data'!B2.
        Assert.True(FormulaShifter.Shift(formula, 0, 0).IsSuccess(out string? once));
        Assert.Equal(expected, once);

        Assert.True(FormulaShifter.Shift(once, 0, 0).IsSuccess(out string? twice));
        Assert.Equal(once, twice);
    }

    [Theory]
    [InlineData("Jan:Mar!A1", 2, 1, "Jan:Mar!B3")]
    [InlineData("A2:A47485!A1", 38, 49, "'A2:A47485'!AX39")]
    [InlineData("T&A:A2147:A3!AA1", 9, -10, "T&A:'A2147:A3'!Q10")]
    [InlineData("SUM('Jan 2026:Mar 2026'!B2:B5)", 1, 0, "SUM('Jan 2026:Mar 2026'!B3:B6)")]
    // Found by the night run 2026-11-26 to 12-02 (formula-shift): the second sheet of the range
    // was read with fewer characters than the first, so X1$ was a sheet of its own and A1 a cell.
    [InlineData("A1:X1$!A1", 24, 41, "'A1:X1$'!AP25")]
    [InlineData("a1:X1$!A1", 0, 0, "'a1:X1$'!A1")]
    [InlineData("tfA1:XFD10$45:a!A3", 1, 1, "TFB2:'XFD10$45:a'!B4")]
    // A1:A1A was a broken area, so A1 became a name, and a cell once the sheet range was quoted.
    [InlineData("A1:A1A:A!AA1:A3", 12, 58, "BG13:'A1A:A'!CG13:BG15")]
    public void A_3d_reference_is_one_reference_and_moves_there_and_back(string formula, int rows, int columns, string expected)
    {
        // Found by the night run (formula-shift): the first sheet of the range was read as a name
        // or a cell, and written back so that it read as the other the next time.
        Assert.True(FormulaShifter.Shift(formula, rows, columns).IsSuccess(out string? moved));
        Assert.Equal(expected, moved);

        Assert.True(FormulaShifter.Shift(moved, -rows, -columns).IsSuccess(out string? back));
        Assert.True(FormulaShifter.Shift(formula, 0, 0).IsSuccess(out string? canonical));
        Assert.Equal(canonical, back);
    }

    [Theory]
    [InlineData("TEXTBEFORE(\"abc\",XFD1048576)")]
    [InlineData("TEXTAFTER(\"abc\",XFD1048576,-1)")]
    public void A_blank_cell_as_the_delimiter_of_TEXTBEFORE_is_the_empty_text(string formula)
    {
        // Found by the smoke run (formula): a blank cell gave no delimiters, and Min over none threw.
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out _));

        Assert.True(book.Evaluate(formula).IsSuccess(out CellValue value));
        Assert.False(value.TryGetError(out _));
    }

    [Theory]
    [InlineData("VLOOKUP({1,\"a\";TRUE,#N/A},XFD1,,XFD1)")]
    [InlineData("VLOOKUP(1,XFD1,1)")]
    [InlineData("HLOOKUP(1,A1048576,1)")]
    public void A_lookup_in_a_table_at_the_sheets_edge_with_no_cells_is_NA(string formula)
    {
        // Found by the smoke run 2026-12-02 (formula): XFD1 on an empty sheet is an array of one
        // row and no columns, and VLOOKUP read its first column anyway.
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out _));

        Assert.True(book.Evaluate(formula).IsSuccess(out CellValue value));
        Assert.True(value.TryGetError(out string? code));
        Assert.Equal("#N/A", code);
    }

    [Theory]
    [InlineData("A1#", 11, -2, "#REF!")]
    [InlineData("(1:1#)%", -12, 9, "(#REF!)%")]
    [InlineData("SUM(C4#)", 1, 1, "SUM(D5#)")]
    public void A_spill_reference_moved_off_the_sheet_is_REF_and_still_parses(string formula, int rows, int columns, string expected)
    {
        // Found by the smoke run 2026-12-02 (formula-shift): A1# moved off the sheet became #REF!#.
        Assert.True(FormulaShifter.Shift(formula, rows, columns).IsSuccess(out string? moved));

        Assert.Equal(expected, moved);
        Assert.True(FormulaParser.Parse(moved).IsSuccess(out _));
    }

    [Fact]
    public async Task A_sheet_part_named_with_a_backslash_is_saved_once_with_a_slash()
    {
        // Found by the night run 2026-12-02 (zip-raw): the reader finds xl\worksheets\sheet1.xml
        // under its slash name, but the saver marked it written under the backslash name and then
        // copied it as an unknown part as well, so the saved file had the sheet twice.
        await using MemoryStream file = TestFiles.Package(
            ("[Content_Types].xml", ContentTypes),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", Workbook1),
            ("xl/_rels/workbook.xml.rels", WorkbookRelationships),
            ("xl/styles.xml", Styles),
            ("xl\\worksheets\\sheet1.xml", $"""<worksheet xmlns="{Main}"><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"""));
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["B1"] = "changed";

        await using MemoryStream saved = new();
        await book.SaveAsync(saved);
        saved.Position = 0;

        using (System.IO.Compression.ZipArchive archive = new(saved, System.IO.Compression.ZipArchiveMode.Read, true))
        {
            Assert.Single(archive.Entries, entry => entry.FullName.Replace('\\', '/') == "xl/worksheets/sheet1.xml");
            Assert.DoesNotContain(archive.Entries, entry => entry.FullName.Contains('\\', StringComparison.Ordinal));
        }

        saved.Position = 0;
        Workbook again = await OpenAsync(saved);
        Assert.Equal((CellValue)1, again.Sheets[0]["A1"].Value);
        Assert.Equal((CellValue)"changed", again.Sheets[0]["B1"].Value);
    }

    [Fact]
    public async Task The_arrays_of_one_formula_together_have_a_budget_of_twice_the_array_limit()
    {
        // Found by the night run (xlsx-part, out of memory under a 1 GiB heap): each array kept to
        // KalkylLimits.MaxArrayCells, but A*B holds A, B and the result at once, three arrays of
        // 10 million values or 1.2 GB, and a chain of them more.
        Workbook book = Workbook.Create();
        book.Limits = KalkylLimits.Default with { MaxArrayCells = 1000 };

        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 1000; row++)
        {
            sheet[row, 0] = 1;
            sheet[row, 1] = 2;
        }

        Assert.True(book.Evaluate("SUM(A1:A600*B1:B600)").IsSuccess(out CellValue under));
        Assert.Equal((CellValue)1200, under);

        Assert.True(book.Evaluate("SUM(A1:A1000*B1:B1000)").IsSuccess(out CellValue over));
        Assert.True(over.TryGetError(out string? code));
        Assert.Equal("#NUM!", code);

        // A recalculation counts each formula cell on its own.
        sheet["C1"] = Cell.FromFormula("SUM(A1:A600*B1:B600)");
        sheet["C2"] = Cell.FromFormula("SUM(A1:A600*B1:B600)");
        await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal((CellValue)1200, sheet["C1"].Value);
        Assert.Equal((CellValue)1200, sheet["C2"].Value);
    }

    [Theory]
    [InlineData("DAYS360(D8:A1,A1:D8)")]
    [InlineData("BETADIST(B:D,B:D,Data!#REF!)")]
    [InlineData("HYPGEOMDIST(1:1,A1:D8,A1:D8,A1:D8)")]
    public void A_function_lifted_over_two_ranges_pairs_them_once_instead_of_lifting_without_end(string formula)
    {
        // Smoke fuzz 2026-12-03 (formula): an item of a lifted call that lifted a second argument
        // got the first one back whole, lifted it again and overflowed the stack, which ends the
        // process. The arrays are now paired item by item, as Excel pairs them.
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 8; row++)
        {
            for (int column = 0; column < 4; column++)
            {
                sheet[row, column] = row + column + 1;
            }
        }

        Assert.True(book.Evaluate(formula, sheet).IsSuccess(out _));
    }

    /// <summary>
    /// Found by formula (smoke run, 2026-12-05): NETWORKDAYS over DATEDIF of a whole-sheet range takes
    /// seconds. It is time the caller limits with the token, and the evaluation must stop at it.
    /// </summary>
    [Fact]
    public void A_formula_over_whole_sheet_ranges_stops_at_its_token()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;
        const string formula = "CONCAT(NETWORKDAYS(DATEDIF(A1:XFD1048572,\">=2\",#REF!),CUMIPMT(\"x\"\"y\",2958466),+Data!B2:C8),A1:XFD1048576,)";
        using CancellationTokenSource time = new(TimeSpan.FromMilliseconds(300));
        System.Diagnostics.Stopwatch watch = System.Diagnostics.Stopwatch.StartNew();

        try
        {
            book.Evaluate(formula, sheet, time.Token);
        }
        catch (OperationCanceledException)
        {
            // Stopped by the token, as it should.
        }

        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(5), $"The evaluation went on {watch.Elapsed} past its token.");
    }

    // From here on: found by xlsx-corrupt and xlsx-decay (2026-12-25), which damage real files. Each file is built here with the one damage.

    private const string OneCell = """<row r="1"><c r="A1"><v>1</v></c></row>""";

    /// <summary>A workbook as the library writes it, with one part changed as text. The part must have changed.</summary>
    private static async Task<MemoryStream> DamageAsync(Workbook book, string part, Func<string, string> change)
    {
        MemoryStream file = new();
        await book.SaveAsync(file);
        await DamageAsync(file, part, change);

        return file;
    }

    private static async Task DamageAsync(MemoryStream file, string part, Func<string, string> change)
    {
        file.Position = 0;

        await using (ZipArchive archive = new(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            ZipArchiveEntry entry = archive.GetEntry(part)!;
            string before;

            using (StreamReader reader = new(entry.Open()))
            {
                before = await reader.ReadToEndAsync();
            }

            string after = change(before);
            Assert.NotEqual(before, after);
            entry.Delete();
            await using StreamWriter writer = new(archive.CreateEntry(part).Open());
            await writer.WriteAsync(after);
        }

        file.Position = 0;
    }

    private static Workbook OneSheet(out Worksheet sheet)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? added));
        sheet = added;
        sheet["A1"] = 1;

        return book;
    }

    private static Picture OnePixel()
    {
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");
        Assert.True(Picture.FromBytes(png).IsSuccess(out Picture? picture));

        return picture;
    }

    [Fact]
    public async Task A_broken_drawing_that_must_change_is_a_damaged_file_when_the_workbook_is_saved()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddPicture(OnePixel(), "C3");
        await using MemoryStream file = await DamageAsync(book, "xl/drawings/drawing1.xml", xml => xml[..^10]);
        Workbook opened = await OpenAsync(file);
        Assert.True(opened.Sheets[0].InsertRows(0, 1).IsSuccess(out _, out _));

        InvalidDataException exception = await Assert.ThrowsAsync<InvalidDataException>(() => opened.SaveAsync(new MemoryStream()));
        Assert.StartsWith("The file is damaged", exception.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task A_part_that_does_not_unpack_is_a_result_when_the_workbook_is_opened_not_an_exception()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["B1"] = Cell.FromPicture(OnePixel());
        await using MemoryStream file = new();
        await book.SaveAsync(file);
        byte[] bytes = file.ToArray();

        // The data of xl/metadata.xml follows its name in the local header, the first place the name is.
        byte[] name = "xl/metadata.xml"u8.ToArray();
        int start = bytes.AsSpan().IndexOf(name);
        Assert.True(start > 0);
        bytes.AsSpan(start + name.Length, 8).Fill(0xFF);

        Result<Workbook> opened = await Workbook.OpenAsync(new MemoryStream(bytes), KalkylLimits.Default with { StrictZip = false });

        Assert.True(opened.IsSuccess(out _) == false);
        Assert.Equal(KalkylErrorKind.Damaged, opened.ErrorKind());
    }

    [Fact]
    public async Task A_picture_anchored_off_the_sheet_is_over_no_cells()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddPicture(OnePixel(), "C3");
        await using MemoryStream file = await DamageAsync(book, "xl/drawings/drawing1.xml", xml => xml.Replace("<xdr:row>2</xdr:row>", "<xdr:row>2147483647</xdr:row>", StringComparison.Ordinal));
        Workbook opened = await OpenAsync(file);

        _ = opened.Sheets[0].Drawings.Count;
    }

    [Fact]
    public async Task A_drawing_relationship_without_an_id_is_no_relationship()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddPicture(OnePixel(), "C3");
        await using MemoryStream file = await DamageAsync(book, "xl/worksheets/_rels/sheet1.xml.rels", xml => Regex.Replace(xml, " Id=\"[^\"]*\"", string.Empty));
        Workbook opened = await OpenAsync(file);

        Assert.Empty(opened.Sheets[0].Drawings);
    }

    [Fact]
    public async Task Of_two_drawing_relationships_with_one_id_the_last_counts_as_when_the_workbook_is_saved()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddPicture(OnePixel(), "C3");
        await using MemoryStream file = await DamageAsync(book, "xl/worksheets/_rels/sheet1.xml.rels", xml => Regex.Replace(xml, "<Relationship [^>]*/drawing\"[^>]*>", match => match.Value + match.Value.Replace("drawing1.xml", "drawing9.xml", StringComparison.Ordinal)));
        Workbook opened = await OpenAsync(file);

        Assert.Empty(opened.Sheets[0].Drawings);
    }

    [Fact]
    public async Task Of_two_lists_of_names_the_first_is_read_and_saved()
    {
        const string workbook = $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><definedNames><definedName name="First">1</definedName></definedNames><definedNames><definedName name="Second">2</definedName></definedNames></workbook>""";
        await using MemoryStream file = File(OneCell, workbook);
        Workbook book = await OpenAsync(file);
        Assert.Equal(["First"], book.Names.Select(name => name.Name));

        Assert.Equal(["First"], (await SaveAndReopenAsync(book)).Names.Select(name => name.Name));
    }

    [Fact]
    public async Task Names_after_the_calculation_settings_are_kept_when_the_workbook_is_saved()
    {
        const string workbook = $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="1"/><definedNames><definedName name="Rate">0.25</definedName></definedNames></workbook>""";
        await using MemoryStream file = File(OneCell, workbook);
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["B1"] = Cell.FromFormula("A1*2");

        Assert.Equal(["Rate"], (await SaveAndReopenAsync(book)).Names.Select(name => name.Name));
    }

    [Fact]
    public async Task A_name_of_a_sheet_that_is_not_there_is_not_a_name_of_the_workbook()
    {
        const string workbook = $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Lost" sheetId="2" r:id="rId9"/></sheets><definedNames><definedName name="Region" localSheetId="1">"North"</definedName></definedNames></workbook>""";
        await using MemoryStream file = File(OneCell, workbook);
        Workbook book = await OpenAsync(file);

        Assert.Empty(book.Names);
        Assert.Empty((await SaveAndReopenAsync(book)).Names);
    }

    [Fact]
    public async Task A_sheet_is_not_brought_back_by_a_relationship_that_another_with_its_id_replaced()
    {
        const string workbook = $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Lost" sheetId="2" r:id="rId3"/></sheets></workbook>""";
        const string relationships = $"""
            <Relationships xmlns="{PackageRelationships}">
            <Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/>
            <Relationship Id="rId3" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/>
            <Relationship Id="rId3" Type="{Relationships}/calcChain" Target="calcChain.xml"/>
            <Relationship Id="rId2" Type="{Relationships}/styles" Target="styles.xml"/>
            </Relationships>
            """;
        await using MemoryStream file = File(OneCell, workbook, relationships);
        Workbook book = await OpenAsync(file);
        Assert.Equal(["Data"], book.Sheets.Select(sheet => sheet.Name));
        book.Sheets[0]["B1"] = Cell.FromFormula("A1*2");

        Assert.Equal(["Data"], (await SaveAndReopenAsync(book)).Sheets.Select(sheet => sheet.Name));
    }

    [Theory]
    [InlineData("""<row r="1"><c r="A1"><v>1</v></c><c r="A1"/><c r="B1"><v>2</v></c></row>""")]
    [InlineData("""<row r="1"><c r="B1"><v>2</v></c></row></sheetData><sheetData><row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>3</v></c></row>""")]
    public async Task Cells_and_rows_that_are_there_twice_are_read_the_same_by_both_readers(string sheetData)
    {
        await using MemoryStream file = File(sheetData);
        Workbook book = await OpenAsync(file);
        Assert.True(book.Sheets[0]["A1"].IsEmpty);
        Assert.Equal((CellValue)2, book.Sheets[0]["B1"].Value);
        file.Position = 0;
        Row only = Assert.Single(await TestFiles.ReadRowsAsync(file));
        Assert.True(only[0].IsEmpty);
        Assert.Equal((CellValue)2, only[1].Value);
    }

    [Fact]
    public async Task A_sheet_that_is_also_the_styles_makes_the_file_damaged()
    {
        await using MemoryStream file = File(OneCell, relationships: WorkbookRelationships.Replace("worksheets/sheet1.xml", "styles.xml", StringComparison.Ordinal));
        Result<Workbook> opened = await Workbook.OpenAsync(file);

        Assert.True(opened.IsSuccess(out _) == false);
        Assert.StartsWith("The file is damaged", opened.Error, StringComparison.Ordinal);
        Assert.Equal(KalkylErrorKind.Damaged, opened.ErrorKind());
    }

    [Fact]
    public async Task Styles_that_are_added_do_not_take_the_name_of_a_sheet_part()
    {
        const string relationships = $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/worksheet" Target="styles.xml"/></Relationships>""";
        await using MemoryStream file = File(OneCell, relationships: relationships, styles: $"""<worksheet xmlns="{Main}"><sheetData>{OneCell}</sheetData></worksheet>""");
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["B1"] = Cell.Of("x").Bold();
        Workbook again = await SaveAndReopenAsync(book);

        Assert.Equal((CellValue)1, again.Sheets[0]["A1"].Value);
        Assert.True(again.Sheets[0]["B1"].Style.Bold);
    }

    [Theory]
    [InlineData("a cell's format is not there", """<fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf/></cellXfs>""")]
    [InlineData("no cellXfs", """<fonts><font><sz val="11"/><name val="Calibri"/></font></fonts>""")]
    [InlineData("no cellXfs and a bold first font", """<fonts><font><b/><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="gray125"/></fill></fills><borders><border><left style="thin"/></border></borders>""")]
    [InlineData("no lists at all", "")]
    [InlineData("an id that is not there", """<fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf/><xf fontId="1" fillId="1" borderId="1"/></cellXfs>""")]
    [InlineData("cellXfs twice", """<fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf/><xf/></cellXfs><cellXfs><xf/><xf/></cellXfs>""")]
    [InlineData("a first font without a size", """<fonts><font/></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf/><xf/></cellXfs>""")]
    [InlineData("the first fill is gone", """<fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf fillId="1"/><xf fillId="1"/></cellXfs>""")]
    [InlineData("the first border is gone", """<fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border><left style="thin"/></border></borders><cellXfs><xf borderId="1"/><xf borderId="1"/></cellXfs>""")]
    [InlineData("numFmts twice", """<numFmts><numFmt numFmtId="164" formatCode="0.0"/></numFmts><numFmts><numFmt numFmtId="164" formatCode="0.00"/></numFmts><fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf/><xf numFmtId="164"/></cellXfs>""")]
    [InlineData("a format with id 0", """<numFmts><numFmt numFmtId="0" formatCode="0.00"/></numFmts><fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf/><xf/></cellXfs>""")]
    [InlineData("a format id with none after it", """<numFmts><numFmt numFmtId="164" formatCode="0.0"/><numFmt numFmtId="2147483647" formatCode="0.00"/></numFmts><fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill></fills><borders><border/></borders><cellXfs><xf/><xf numFmtId="164"/></cellXfs>""")]
    public async Task A_style_that_is_added_to_damaged_styles_reads_back_and_does_not_reach_other_cells(string damage, string lists)
    {
        await using MemoryStream file = File("""<row r="1" s="1" customFormat="1"><c r="A1" s="1"><v>1</v></c></row>""", styles: $"""<styleSheet xmlns="{Main}">{lists}</styleSheet>""");
        Workbook book = await OpenAsync(file);
        Worksheet sheet = book.Sheets[0];
        Style before = sheet["A1"].Style;
        Style added = Style.Default with { Bold = true, NumberFormat = "0.0000" };

        sheet["B1"] = Cell.Of("x").WithStyle(added);
        Style colored = Style.Default with { Background = "#FF0000", Border = CellBorder.All(BorderStyle.Thin) };

        sheet["C1"] = Cell.Of("y").WithStyle(colored);
        Workbook again = await SaveAndReopenAsync(book);

        Assert.True(before == again.Sheets[0]["A1"].Style, $"{damage}: {before} became {again.Sheets[0]["A1"].Style}");
        Assert.True(added == again.Sheets[0]["B1"].Style, $"{damage}: {added} became {again.Sheets[0]["B1"].Style}");
        Assert.True(colored == again.Sheets[0]["C1"].Style, $"{damage}: {colored} became {again.Sheets[0]["C1"].Style}");
    }

    [Fact]
    public async Task A_link_that_lost_its_relationship_does_not_get_the_address_of_one_that_is_added()
    {
        await using MemoryStream file = TestFiles.Package(
            ("[Content_Types].xml", ContentTypes),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", Workbook1),
            ("xl/_rels/workbook.xml.rels", WorkbookRelationships),
            ("xl/styles.xml", Styles),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}" xmlns:r="{Relationships}"><sheetData>{OneCell}</sheetData><hyperlinks><hyperlink ref="A1" r:id="rId1"/></hyperlinks></worksheet>"""));
        Workbook book = await OpenAsync(file);
        book.Sheets[0].AddHyperlink("B1", Hyperlink.ToUrl("https://example.com/"));
        Workbook again = await SaveAndReopenAsync(book);

        HyperlinkInfo linked = Assert.Single(again.Sheets[0].Hyperlinks, link => link.Url is "https://example.com/");
        Assert.Equal("B1", linked.Cell.ToString());
    }

    [Fact]
    public async Task A_cell_with_another_value_than_its_picture_has_keeps_the_value()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["B2"] = Cell.FromPicture(OnePixel());
        await using MemoryStream file = await DamageAsync(book, "xl/worksheets/sheet1.xml", xml => xml.Replace("#VALUE!", "#N/A", StringComparison.Ordinal));
        Workbook opened = await OpenAsync(file);

        Assert.Equal(CellValue.Error("#N/A"), opened.Sheets[0]["B2"].Value);
    }

    [Fact]
    public async Task A_rich_value_with_a_structure_that_is_no_number_is_no_picture()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["B2"] = Cell.FromPicture(OnePixel());
        await using MemoryStream file = await DamageAsync(book, "xl/richData/rdrichvalue.xml", xml => xml.Replace(" s=\"0\"", " s=\"4294967296\"", StringComparison.Ordinal));
        Workbook opened = await OpenAsync(file);

        Assert.Null(opened.Sheets[0]["B2"].Picture);
    }

    [Fact]
    public async Task A_priority_that_is_no_number_is_read_as_0()
    {
        await using MemoryStream file = TestFiles.Package(
            ("[Content_Types].xml", ContentTypes),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", Workbook1),
            ("xl/_rels/workbook.xml.rels", WorkbookRelationships),
            ("xl/styles.xml", Styles),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}"><sheetData>{OneCell}</sheetData><conditionalFormatting sqref="A1"><cfRule type="expression" priority="preserve"><formula>TRUE</formula></cfRule></conditionalFormatting></worksheet>"""));
        Workbook book = await OpenAsync(file);

        Assert.Equal(0, Assert.Single(book.Sheets[0].ConditionalFormats).Priority);
    }

    [Theory]
    [InlineData("""<pageMargins left="1" right="1" top="1" bottom="1" header="0" footer="0"/><dataValidations><dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations>""")]
    [InlineData("""<dataValidations><dataValidation type="whole" sqref="A1"><formula1>1</formula1></dataValidation></dataValidations><dataValidations><dataValidation type="whole" sqref="A2"><formula1>2</formula1></dataValidation></dataValidations>""")]
    public async Task Rules_that_are_out_of_order_or_there_twice_are_the_same_after_one_is_added_and_saved(string elements)
    {
        await using MemoryStream file = TestFiles.Package(
            ("[Content_Types].xml", ContentTypes),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", Workbook1),
            ("xl/_rels/workbook.xml.rels", WorkbookRelationships),
            ("xl/styles.xml", Styles),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}"><sheetData>{OneCell}</sheetData>{elements}</worksheet>"""));
        Workbook book = await OpenAsync(file);
        book.Sheets[0].AddDataValidation("B1", DataValidation.List("Yes", "No"));
        string[] rules = [.. book.Sheets[0].DataValidations.Select(rule => rule.Ranges)];
        Assert.Equal(["A1", "B1"], rules);

        Assert.Equal(rules, (await SaveAndReopenAsync(book)).Sheets[0].DataValidations.Select(rule => rule.Ranges));
    }

    [Theory]
    [InlineData("<x:Row>1</x:Row>", "<x:Row>99999999999</x:Row>")]
    [InlineData("<x:Row>1</x:Row>", "<x:Row>1048576</x:Row>")]
    public async Task Numbers_in_a_note_box_that_no_sheet_has_do_not_stop_the_workbook_from_being_saved(string text, string damaged)
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddNote("B2", new Note("A note"));
        await using MemoryStream file = await DamageAsync(book, "xl/drawings/vmlDrawing1.vml", xml => xml.Replace(text, damaged, StringComparison.Ordinal));
        Workbook opened = await OpenAsync(file);
        Assert.True(opened.Sheets[0].InsertRows(0, 1).IsSuccess(out _, out _));
        opened.Sheets[0].AddNote("D4", new Note("Another"));

        Assert.Equal(["B3", "D4"], (await SaveAndReopenAsync(opened)).Sheets[0].Notes.Select(note => note.Cell.ToString()));
    }

    [Fact]
    public async Task A_note_is_read_once_when_two_relationships_point_to_the_comments()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddNote("B2", new Note("A note"));
        await using MemoryStream file = await DamageAsync(book, "xl/worksheets/_rels/sheet1.xml.rels", xml => xml.Replace("</Relationships>", $"""<Relationship Id="rId99" Type="{Relationships}/comments" Target="/xl/comments1.xml"/></Relationships>""", StringComparison.Ordinal));

        Assert.Single((await OpenAsync(file)).Sheets[0].Notes);
    }

    [Fact]
    public async Task A_comments_relationship_to_the_note_boxes_is_no_comments_part()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddNote("B2", new Note("A note"));
        await using MemoryStream file = await DamageAsync(book, "xl/worksheets/_rels/sheet1.xml.rels", xml => xml.Replace("/xl/comments1.xml", "/xl/drawings/vmlDrawing1.vml", StringComparison.Ordinal));
        Workbook opened = await OpenAsync(file);
        opened.Sheets[0].AddNote("D4", new Note("Another"));

        // The boxes were written twice, once for each relationship, and the saved file could not be opened.
        Assert.Equal(["D4"], (await SaveAndReopenAsync(opened)).Sheets[0].Notes.Select(note => note.Cell.ToString()));
    }

    [Fact]
    public async Task A_pivot_cache_that_points_to_another_part_is_no_cache()
    {
        const string workbook = $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets><pivotCaches><pivotCache cacheId="0" r:id="rId2"/></pivotCaches></workbook>""";
        await using MemoryStream file = File(OneCell, workbook);

        Assert.Empty((await OpenAsync(file)).PivotCaches);
    }

    // From here on: found by two hours of libFuzzer on xlsx-corrupt and xlsx-decay (2026-12-25).

    [Theory]
    [InlineData("<c><v>1</v></c><c><v>2</v></c><c><v>3</v></c>")]
    [InlineData("""<c r="A1"><v>1</v></c><c r="1"><v>2</v></c><c r="C99"><v>3</v></c>""")]
    [InlineData("""<c r="A1"><v>1</v></c><c t="inlineStr"><is><t>2</t></is></c><c s="0" r=""><v>3</v></c>""")]
    public async Task Cells_without_an_address_stay_where_they_are_when_the_one_before_is_removed(string cells)
    {
        await using MemoryStream file = File($"""<row r="1">{cells}</row>""");
        Workbook book = await OpenAsync(file);
        book.Sheets[0]["A1"] = Cell.Empty;
        Worksheet saved = (await SaveAndReopenAsync(book)).Sheets[0];

        Assert.True(saved["A1"].IsEmpty);
        Assert.Equal("2", saved["B1"].Value.ToString());
        Assert.Equal("3", saved["C1"].Value.ToString());
        Assert.True(saved["D1"].IsEmpty);
    }

    [Theory]
    [InlineData("""<pane ySplit="2147483647" state="frozen"/>""")]
    [InlineData("""<pane xSplit="1E+308" ySplit="2958466" state="frozen"/>""")]
    public async Task Panes_frozen_beyond_the_sheet_do_not_stop_the_workbook_from_being_saved(string pane)
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.FreezePanes(1);
        await using MemoryStream file = await DamageAsync(book, "xl/worksheets/sheet1.xml", xml => Regex.Replace(xml, "<pane [^>]*/>", pane));
        Workbook opened = await OpenAsync(file);
        opened.Sheets[0].View = opened.Sheets[0].View with { Zoom = 80 };

        Worksheet saved = (await SaveAndReopenAsync(opened)).Sheets[0];

        Assert.Equal((0, 0, 80), (saved.FrozenRows, saved.FrozenColumns, saved.View.Zoom));
    }

    [Fact]
    public async Task Shared_strings_that_are_the_calculation_chain_too_are_kept()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A2"] = "text";
        await using MemoryStream file = await DamageAsync(book, "xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>", $"""<Relationship Id="rId99" Type="{Relationships}/calcChain" Target="sharedStrings.xml"/></Relationships>""", StringComparison.Ordinal));

        Assert.Equal("text", (await SaveAndReopenAsync(await OpenAsync(file))).Sheets[0]["A2"].Value.ToString());
    }

    [Fact]
    public async Task A_second_styles_relationship_to_nothing_does_not_cost_the_styles()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A2"] = Cell.Of("bold").Bold();
        await using MemoryStream file = await DamageAsync(book, "xl/_rels/workbook.xml.rels", xml => xml.Replace("</Relationships>", $"""<Relationship Id="rId99" Type="{Relationships}/styles" Target="gone.xml"/></Relationships>""", StringComparison.Ordinal));
        Workbook opened = await OpenAsync(file);
        opened.Sheets[0]["A3"] = Cell.Of("italic").Italic();
        Worksheet saved = (await SaveAndReopenAsync(opened)).Sheets[0];

        Assert.True(saved["A2"].Style.Bold);
        Assert.True(saved["A3"].Style.Italic);
    }

    [Fact]
    public async Task A_link_added_to_a_cell_that_has_one_in_the_file_takes_its_place()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddHyperlink("A1", Hyperlink.ToUrl("https://example.com/old"));
        Workbook opened = await SaveAndReopenAsync(book);
        opened.Sheets[0].AddHyperlink("A1", Hyperlink.ToUrl("https://example.com/new"));

        Assert.Equal("https://example.com/new", Assert.Single(opened.Sheets[0].Hyperlinks).Url);
        Assert.Equal("https://example.com/new", Assert.Single((await SaveAndReopenAsync(opened)).Sheets[0].Hyperlinks).Url);

        // Taking it away does not bring the old one back.
        Assert.True(opened.Sheets[0].RemoveHyperlink("A1").IsSuccess(out _, out _));
        Assert.Empty(opened.Sheets[0].Hyperlinks);
        Assert.Empty((await SaveAndReopenAsync(opened)).Sheets[0].Hyperlinks);
    }

    [Fact]
    public async Task A_reply_on_another_cell_than_its_comment_goes_with_it()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddComment("B2", new Comment("Ann", "A question") { Replies = [new CommentReply("Bo", "An answer")] });
        await using MemoryStream file = await DamageAsync(book, "xl/threadedComments/threadedComment1.xml", xml => Regex.Replace(xml, "ref=\"B2\"([^>]*parentId)", "ref=\"F5\"$1"));
        Workbook opened = await OpenAsync(file);
        Assert.True(opened.Sheets[0].DeleteColumns(1).IsSuccess(out _, out _));
        opened.Sheets[0].AddComment("D4", new Comment("Ann", "Another"));

        Assert.Equal("D4", Assert.Single((await SaveAndReopenAsync(opened)).Sheets[0].Comments).Cell.ToString());
    }

    [Fact]
    public async Task Rows_are_not_inserted_in_a_sheet_with_the_name_of_another()
    {
        Workbook book = OneSheet(out _);
        Assert.True(book.AddSheet("Other").IsSuccess(out Worksheet? other));
        other["A1"] = 2;
        await using MemoryStream file = await DamageAsync(book, "xl/workbook.xml", xml => xml.Replace("\"Other\"", "\"Data\"", StringComparison.Ordinal));
        Workbook opened = await OpenAsync(file);

        Assert.True(opened.Sheets[1].InsertRows(0, 1).IsFailure(out string? error, out _));
        Assert.Contains("two sheets with that name", error, StringComparison.Ordinal);
    }

    [Fact]
    public async Task A_table_two_sheets_point_to_moves_with_the_first()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = "Name";
        sheet["A2"] = "a";
        Assert.True(sheet.AddTable(new Table("Names"), "A1:A2").IsSuccess(out _, out _));
        Assert.True(book.AddSheet("Other").IsSuccess(out Worksheet? other));
        other["A1"] = 2;
        await using MemoryStream file = new();
        await book.SaveAsync(file);
        file.Position = 0;

        await using (ZipArchive archive = new(file, ZipArchiveMode.Update, leaveOpen: true))
        {
            await using StreamWriter writer = new(archive.CreateEntry("xl/worksheets/_rels/sheet2.xml.rels").Open());
            await writer.WriteAsync($"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/table" Target="../tables/table1.xml"/></Relationships>""");
        }

        file.Position = 0;
        Workbook opened = await OpenAsync(file);
        Assert.True(opened.Sheets[1].InsertRows(0, 5).IsSuccess(out _, out _));
        string range = Assert.Single(opened.Tables).Range.ToString();

        Assert.Equal("A1:A2", range);
        Assert.Equal(range, Assert.Single((await SaveAndReopenAsync(opened)).Tables).Range.ToString());
    }

    /// <summary>Found by opening what was saved in Excel: LibreOffice 3.5 to 5.3 has no Default for rels in the content types.</summary>
    [Fact]
    public async Task A_relationships_part_that_is_added_has_a_content_type_when_the_file_has_no_default_for_it()
    {
        Workbook book = OneSheet(out _);
        await using MemoryStream file = await DamageAsync(book, "[Content_Types].xml", xml => Regex.Replace(xml, "<Default Extension=\"rels\"[^>]*>", """<Override PartName="/_rels/.rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>"""));
        Workbook opened = await OpenAsync(file);
        opened.Sheets[0].AddHyperlink("B1", Hyperlink.ToUrl("https://example.com/"));
        await using MemoryStream saved = new();
        await opened.SaveAsync(saved);
        await using ZipArchive archive = new(saved, ZipArchiveMode.Read);
        using StreamReader reader = new(archive.GetEntry("[Content_Types].xml")!.Open());

        Assert.Single(Regex.Matches(await reader.ReadToEndAsync(), "<Default Extension=\"rels\""));
    }

    /// <summary>A sheet with a table over A1:B4, headings One and Two, saved and opened again.</summary>
    private static async Task<Workbook> FileWithTableAsync()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = "One";
        sheet["B1"] = "Two";

        for (int row = 1; row < 4; row++)
        {
            sheet[row, 0] = row;
            sheet[row, 1] = row * 2;
        }

        sheet["D1"] = Cell.FromFormula("SUM(Tab[Two])");
        Assert.True(sheet.AddTable(new Table("Tab"), "A1:B4").IsSuccess(out _, out _));

        return await SaveAndReopenAsync(book);
    }

    [Fact]
    public async Task Columns_of_a_table_in_a_file_can_be_deleted_wherever_its_headings_are()
    {
        Workbook book = await FileWithTableAsync();

        // The heading row has number 0, and so has the first column that goes.
        Assert.True(book.Sheets[0].InsertColumns(0, 2).IsSuccess(out _, out _));
        Assert.True(book.Sheets[0].DeleteColumns(0, 2).IsSuccess(out _, out _));

        Assert.Equal("A1:B4", Assert.Single(book.Tables).Range.ToString());
    }

    [Fact]
    public async Task A_picture_keeps_its_size_when_columns_are_put_in_under_it()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = 1;
        sheet.AddPicture(OnePixel(), "C3:E6");

        Assert.True(sheet.InsertColumns(3, 2).IsSuccess(out _, out _));
        Workbook reopened = await SaveAndReopenAsync(book);

        Assert.Equal("C3:E6", Assert.Single(sheet.Drawings).Area.ToString());
        Assert.Equal("C3:E6", Assert.Single(reopened.Sheets[0].Drawings).Area.ToString());
    }

    [Fact]
    public async Task A_shape_is_not_stretched_by_columns_put_in_at_its_right_edge()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        Assert.True(sheet.AddShape(new Shape(ShapeKind.Rectangle), "A11:B11").IsSuccess(out _, out _));
        Workbook opened = await SaveAndReopenAsync(book);

        Assert.True(opened.Sheets[0].InsertColumns(2, 2).IsSuccess(out _, out _));
        Assert.Equal("A11:B11", Assert.Single(opened.Sheets[0].Drawings).Area.ToString());

        Assert.True(opened.Sheets[0].InsertColumns(1, 1).IsSuccess(out _, out _));
        Assert.Equal("A11:C11", Assert.Single((await SaveAndReopenAsync(opened)).Sheets[0].Drawings).Area.ToString());
    }

    [Fact]
    public async Task A_sheet_a_pivot_table_reads_is_kept_also_after_it_was_renamed()
    {
        Workbook book = OneSheet(out Worksheet data);
        data["A1"] = "Region";
        data["B1"] = "Sales";
        data["A2"] = "North";
        data["B2"] = 5;
        Assert.True(book.AddSheet("Pivots").IsSuccess(out Worksheet? pivots));
        Assert.True(pivots.AddPivotTable(new PivotTable("P", "Data!A1:B2") { Rows = ["Region"], Values = [new PivotValue("Sales")] }, "A1").IsSuccess(out _, out _));
        Workbook opened = await SaveAndReopenAsync(book);
        ResultStatus before = opened.RemoveSheet(opened.Sheets[0]).Status;

        Assert.True(opened.RenameSheet(opened.Sheets[0], "It's new").IsSuccess(out _, out _));

        Assert.NotEqual(ResultStatus.Ok, before);
        Assert.Equal(before, opened.RemoveSheet(opened.Sheets[0]).Status);
        Assert.Single(opened.PivotTables);
    }

    [Fact]
    public async Task A_rule_on_texts_looks_at_its_new_cells_when_it_is_moved()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddConditionalFormat("G7:J8", ConditionalFormat.WhenTextContains("a", new Style { Bold = true }));
        Workbook opened = await SaveAndReopenAsync(book);

        Assert.True(opened.Sheets[0].SetConditionalFormatRange(0, "C8:C11").IsSuccess(out _, out _));

        ConditionalFormatInfo moved = Assert.Single((await SaveAndReopenAsync(opened)).Sheets[0].ConditionalFormats);
        Assert.Equal("C8:C11", moved.Ranges);
        Assert.Contains("C8", Assert.Single(moved.Formulas), StringComparison.Ordinal);
        Assert.DoesNotContain("G7", moved.Formulas[0], StringComparison.Ordinal);
    }

    [Fact]
    public async Task A_new_heading_of_a_table_in_a_file_is_the_name_of_its_column()
    {
        Workbook book = await FileWithTableAsync();

        book.Sheets[0]["B1"] = "It's [new]";
        await book.RecalculateAsync(RecalculationScope.All);

        Workbook reopened = await SaveAndReopenAsync(book);
        Assert.Equal(["One", "It's [new]"], Assert.Single(reopened.Tables).Columns);
        Assert.Equal("SUM(Tab[It''s '[new']])", reopened.Sheets[0]["D1"].Formula);
        await reopened.RecalculateAsync(RecalculationScope.All);
        Assert.Equal((CellValue)12, reopened.Sheets[0]["D1"].Value);
    }

    [Fact]
    public async Task A_copy_of_a_copy_has_what_the_file_has()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = "One";
        sheet["A2"] = 4;
        sheet["A3"] = 5;
        sheet.AddConditionalFormat("A2:A3", ConditionalFormat.WhenFormula("A2>1", new Style { Bold = true }));
        sheet.AddDataValidation("C1:C3", DataValidation.List("Yes", "No"));
        Assert.True(sheet.AddTable(new Table("Tab"), "A1:A3").IsSuccess(out _, out _));
        Assert.True(sheet.AddChart(new Chart(ChartType.Line) { Series = [new ChartSeries("Series", "A2:A3")] }, "E2:H9").IsSuccess(out _, out _));
        Workbook opened = await SaveAndReopenAsync(book);

        Assert.True(opened.CopySheet(opened.Sheets[0], "Second").IsSuccess(out Worksheet? second));
        Assert.True(second.InsertRows(0, 1).IsSuccess(out _, out _));
        Assert.True(opened.CopySheet(second, "Third").IsSuccess(out Worksheet? third));
        Assert.True(third.AddShape(new Shape(ShapeKind.Ellipse), "J1:K2").IsSuccess(out _, out _));

        // The sheet they come from goes, with the changes made to it.
        Assert.True(opened.RemoveSheet(opened.Sheets[0]).IsSuccess(out _, out _));

        Assert.Equal(2, third.Drawings.Count);
        Workbook reopened = await SaveAndReopenAsync(opened);
        Worksheet last = reopened.Sheets[1];
        Assert.Equal("Third", last.Name);
        Assert.Equal(["E3:H10", "J1:K2"], last.Drawings.Select(drawing => drawing.Area.ToString()));
        Assert.Equal("A3:A4", Assert.Single(last.ConditionalFormats).Ranges);
        Assert.Equal("C2:C4", Assert.Single(last.DataValidations).Ranges);
        Assert.Equal(["A2:A4", "A2:A4"], reopened.Tables.Select(table => table.Range.ToString()));
    }

    [Fact]
    public async Task A_new_table_and_a_copied_one_get_parts_of_their_own()
    {
        Workbook book = await FileWithTableAsync();
        book.Sheets[0]["H1"] = "New";
        book.Sheets[0]["H2"] = 1;
        Assert.True(book.CopySheet(book.Sheets[0], "Copy").IsSuccess(out _));
        Assert.True(book.Sheets[0].AddTable(new Table("Other"), "H1:H2").IsSuccess(out _, out _));

        Assert.Equal(3, (await SaveAndReopenAsync(book)).Tables.Count);
    }

    [Fact]
    public async Task The_sparklines_of_a_copied_sheet_show_the_copy()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = 1;
        sheet["B1"] = 2;
        Assert.True(sheet.AddSparklines(new Sparklines(SparklineType.Line, "A1:B1"), "C1").IsSuccess(out _, out _));
        Workbook opened = await SaveAndReopenAsync(book);

        Assert.True(book.CopySheet(sheet, "Copy").IsSuccess(out Worksheet? added));
        Assert.True(opened.CopySheet(opened.Sheets[0], "Copy").IsSuccess(out Worksheet? fromFile));

        Assert.Equal("Copy!A1:B1", Assert.Single(Assert.Single(added.SparklineGroups).Cells).Data);
        Assert.Equal("Copy!A1:B1", Assert.Single(Assert.Single(fromFile.SparklineGroups).Cells).Data);
    }

    [Fact]
    public async Task A_copy_of_a_protected_sheet_says_that_it_is_protected()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.Protection = new SheetProtection();
        Workbook opened = await SaveAndReopenAsync(book);

        Assert.True(opened.CopySheet(opened.Sheets[0], "Copy").IsSuccess(out Worksheet? copy));

        Assert.True(copy.IsProtected);
    }

    [Fact]
    public async Task A_filter_over_a_table_is_refused_because_Excel_does_not_open_the_file()
    {
        Workbook book = await FileWithTableAsync();

        Assert.Equal(ResultStatus.Conflict, book.Sheets[0].Filter(0, FilterCriteria.Values("1")).Status);
        Assert.Throws<InvalidOperationException>(() => book.Sheets[0].AutoFilter = true);
        Assert.False(book.Sheets[0].AutoFilter);
    }

    [Fact]
    public async Task The_filter_of_a_file_can_be_cleared_and_keeps_its_cells_when_rows_move()
    {
        const string rows = """<row r="3"><c r="B3"><v>1</v></c><c r="C3"><v>7</v></c></row><row r="4" hidden="1"><c r="B4"><v>2</v></c></row><row r="5"><c r="B5"><v>3</v></c></row>""";
        const string filter = """</sheetData><autoFilter ref="B3:C5"><filterColumn colId="0"><filters><filter val="3"/></filters></filterColumn></autoFilter><sheetData>""";
        await using MemoryStream file = File(rows);
        await DamageAsync(file, "xl/worksheets/sheet1.xml", xml => xml.Replace("</sheetData>", filter.Replace("<sheetData>", string.Empty, StringComparison.Ordinal), StringComparison.Ordinal));
        file.Position = 0;
        Workbook book = await OpenAsync(file);

        Assert.True(book.Sheets[0].InsertRows(0, 2).IsSuccess(out _, out _));
        Assert.True(book.Sheets[0].InsertColumns(0, 1).IsSuccess(out _, out _));
        string moved = await PartAsync(book, "xl/worksheets/sheet1.xml");
        Assert.Contains("<autoFilter ref=\"C5:D7\"><filterColumn colId=\"0\">", moved, StringComparison.Ordinal);
        Assert.True(book.Sheets[0].IsRowHidden(5));

        book.Sheets[0].ClearFilters();
        Assert.False(book.Sheets[0].IsRowHidden(5));
        Assert.Contains("<autoFilter ref=\"C5:D7\" />", await PartAsync(book, "xl/worksheets/sheet1.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public void A_row_that_is_shown_or_cleared_again_does_not_count()
    {
        Workbook book = OneSheet(out Worksheet sheet);

        sheet.SetRowHidden(6, false);
        sheet["A9"] = 1;
        sheet.Clear(8, 0);
        Assert.Equal(1, sheet.RowCount);

        sheet.SetRowHidden(6, true);
        Assert.Equal(7, sheet.RowCount);
        Assert.Single(book.Sheets);
    }

    private static async Task<string> PartAsync(Workbook book, string part)
    {
        await using MemoryStream saved = new();
        await book.SaveAsync(saved);
        saved.Position = 0;

        return await PartAsync(saved, part);
    }

    private static async Task<string> PartAsync(MemoryStream saved, string part)
    {
        await using ZipArchive archive = new(saved, ZipArchiveMode.Read, leaveOpen: true);
        using StreamReader reader = new(archive.GetEntry(part)!.Open());

        return await reader.ReadToEndAsync();
    }

    [Theory]
    [InlineData("SORT(A1:A5)", true)]
    [InlineData("A1:A3", true)]
    [InlineData("SUM(A1:A3*A1:A3)", true)]
    [InlineData("IF(A1>100,A1:A3,0)", true)]
    [InlineData("SUM(A1:A3)", false)]
    [InlineData("A1+1", false)]
    [InlineData("SUMIFS(A:A,B:B,A1)", false)]
    [InlineData("SUM(Data!A1:A3*2)", true)]
    public async Task A_formula_on_arrays_is_a_dynamic_one_also_when_it_was_never_calculated(string formula, bool dynamic)
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = 1;
        sheet["D1"] = Cell.FromFormula(formula);
        await using MemoryStream streamed = new();

        await using (XlsxWriter writer = await XlsxWriter.CreateAsync(streamed, true))
        {
            Assert.True((await writer.AddSheetAsync("Data")).IsSuccess(out SheetWriter? rows));
            await rows.WriteRowAsync([Cell.Of(1), Cell.Empty, Cell.Empty, Cell.FromFormula(formula)]);
            await writer.CompleteAsync();
        }

        streamed.Position = 0;

        // Without the mark Excel shows =@SORT(A1:A5), one value.
        Assert.Equal(dynamic, (await PartAsync(book, "xl/worksheets/sheet1.xml")).Contains("t=\"array\"", StringComparison.Ordinal));
        Assert.Equal(dynamic, (await PartAsync(streamed, "xl/worksheets/sheet1.xml")).Contains("t=\"array\"", StringComparison.Ordinal));
        streamed.Position = 0;
        Assert.Equal(dynamic, (await OpenAsync(streamed)).Sheets[0]["D1"].Dynamic);
    }

    [Fact]
    public async Task Rows_a_filter_hid_are_shown_again_after_rows_were_put_in_above_them()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A2"] = 1;
        sheet["A3"] = 2;
        Assert.True(sheet.Filter(0, FilterCriteria.Values("1")).IsSuccess(out _, out _));

        Assert.True(sheet.InsertRows(1, 3).IsSuccess(out _, out _));
        Assert.True(sheet.IsRowHidden(5));
        sheet.ClearFilters();

        Assert.False(sheet.IsRowHidden(5));
        Assert.False((await SaveAndReopenAsync(book)).Sheets[0].IsRowHidden(5));
    }

    [Fact]
    public async Task A_link_to_a_place_in_the_workbook_is_the_same_in_a_copied_drawing()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        Assert.True(sheet.AddShape(new Shape(ShapeKind.Rectangle) { Link = Hyperlink.ToCell("Data", "A1") }, "B2:C3").IsSuccess(out _, out _));
        Workbook opened = await SaveAndReopenAsync(book);

        Assert.True(opened.CopySheet(opened.Sheets[0], "Copy").IsSuccess(out _));

        Assert.Contains("Target=\"#'Data'!A1\"", await PartAsync(opened, "xl/drawings/_rels/drawing2.xml.rels"), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true, "C2:G2", "(C2>$A$6)*(#REF!>1)*($B2>0)")]
    [InlineData(false, "C3:E7", "(C3>$A$9)*(C2>1)*($B3>0)")]
    public async Task A_rule_whose_first_cells_are_deleted_is_written_for_those_that_are_left(bool rows, string ranges, string formula)
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet.AddConditionalFormat("C3:G7", ConditionalFormat.WhenFormula("(C3>$A$9)*(C2>1)*($B3>0)", new Style { Bold = true }));
        sheet.AddDataValidation("C3:G7", DataValidation.Custom("(C3>$A$9)*(C2>1)*($B3>0)"));
        Workbook opened = await SaveAndReopenAsync(book);

        foreach (Worksheet each in new[] { sheet, opened.Sheets[0] })
        {
            // What Excel 365 gives for the same rule and the same deletion.
            Result deleted = rows switch
            {
                true => each.DeleteRows(1, 3),
                false => each.DeleteColumns(2, 2),
            };

            Assert.True(deleted.IsSuccess(out _, out _));
            ConditionalFormatInfo format = Assert.Single(each.ConditionalFormats);
            DataValidationInfo validation = Assert.Single(each.DataValidations);
            Assert.StartsWith(ranges[..2], format.Ranges, StringComparison.Ordinal);
            Assert.Equal(formula, Assert.Single(format.Formulas));
            Assert.Equal(format.Ranges, validation.Ranges);
            Assert.Equal(formula, validation.Formula1);
        }
    }

    [Fact]
    public void A_formula_without_a_value_leaves_nothing_when_it_is_made_a_value()
    {
        OneSheet(out Worksheet sheet);
        sheet["A9"] = Cell.FromFormula("A1+1");

        Assert.Equal(1, sheet.ConvertToValues("A1:A9"));

        Assert.Equal(1, sheet.RowCount);
    }

    [Fact]
    public async Task Replace_does_not_see_the_prefixes_of_a_file()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["B1"] = Cell.FromFormula("SORT(A1:A5)&\"_xlfn.\"");
        Workbook opened = await SaveAndReopenAsync(book);

        Assert.True(opened.Sheets[0].Replace("xlws", "elws").IsSuccess(out int hidden));
        Assert.True(opened.Sheets[0].Replace("A5", "A6").IsSuccess(out int shown));
        Assert.Equal((0, 1), (hidden, shown));

        Assert.Contains(">_xlfn._xlws.SORT(A1:A6)&amp;\"_xlfn.\"<", await PartAsync(opened, "xl/worksheets/sheet1.xml"), StringComparison.Ordinal);
    }

    [Fact]
    public async Task A_changed_cell_keeps_its_font_when_its_named_style_has_another()
    {
        const string styles = $"""
            <styleSheet xmlns="{Main}"><fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="10"/><name val="Arial CE"/></font></fonts>
            <cellStyleXfs count="2"><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="1"/></cellStyleXfs>
            <cellXfs count="2"><xf numFmtId="0" fontId="0" xfId="0"/><xf numFmtId="0" fontId="0" xfId="1" applyFont="1"/></cellXfs>
            <cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Own" xfId="1"/></cellStyles></styleSheet>
            """;
        await using MemoryStream file = File("""<row r="1"><c r="A1" s="1"><v>1</v></c></row>""", styles: styles);
        Workbook book = await OpenAsync(file);

        book.Sheets[0].SetValue(0, 0, new DateTime(2026, 1, 2));
        Style style = (await SaveAndReopenAsync(book)).Sheets[0]["A1"].Style;

        Assert.Equal(11, style.FontSize);
        Assert.Equal("Calibri", style.FontName);
        Assert.Equal("Own", style.NamedStyle?.Name);
    }

    [Fact]
    public async Task A_file_with_pictures_in_cells_takes_dynamic_formulas()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["B1"] = Cell.FromPicture(OnePixel());
        Workbook opened = await SaveAndReopenAsync(book);

        opened.Sheets[0]["C1"] = Cell.FromFormula("SEQUENCE(3)");
        Workbook reopened = await SaveAndReopenAsync(opened);

        Assert.True(reopened.Sheets[0]["C1"].Dynamic);
        Assert.NotNull(reopened.Sheets[0]["B1"].Picture);
    }

    [Fact]
    public async Task What_depends_on_a_circle_is_calculated_with_zero_from_it()
    {
        // Excel gives the same: only the cells that read themselves are 0.
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["G1"] = 7;
        sheet["A1"] = Cell.FromFormula("A1+1");
        sheet["B1"] = Cell.FromFormula("A1+5");
        sheet["C1"] = Cell.FromFormula("SUM(A1:B1)+G1");
        sheet["D2"] = Cell.FromFormula("E2+1");
        sheet["E2"] = Cell.FromFormula("D2+1");
        sheet["F2"] = Cell.FromFormula("E2+G1");
        RecalculationReport report = await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal((CellValue)0, sheet["A1"].Value);
        Assert.Equal((CellValue)5, sheet["B1"].Value);
        Assert.Equal((CellValue)12, sheet["C1"].Value);
        Assert.Equal((CellValue)0, sheet["D2"].Value);
        Assert.Equal((CellValue)7, sheet["F2"].Value);
        Assert.Equal(["Data!A1", "Data!D2", "Data!E2"], report.CircularReferences.Order(StringComparer.Ordinal));
    }

    [Fact]
    public async Task A_reference_back_that_is_never_followed_is_no_circle()
    {
        // As in Excel, where =IF(A1>100,G1,1) and =F1+1 give 1 and 2.
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["F1"] = Cell.FromFormula("IF(A1>100,G1,1)");
        sheet["G1"] = Cell.FromFormula("F1+1");
        RecalculationReport report = await book.RecalculateAsync(RecalculationScope.All);

        Assert.Equal((CellValue)1, sheet["F1"].Value);
        Assert.Equal((CellValue)2, sheet["G1"].Value);
        Assert.Empty(report.CircularReferences);
    }

    [Fact]
    public async Task An_array_that_spills_into_the_range_it_reads_reads_its_own_cells_as_blank()
    {
        // Excel's values for =C4:F9*2 in E3, and the same every time.
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["C4"] = 5;
        sheet["C5"] = 3;
        sheet["E3"] = Cell.FromFormula("C4:F9*2");

        for (int time = 0; time < 2; time++)
        {
            await book.RecalculateAsync(RecalculationScope.All);

            Assert.Equal((CellValue)10, sheet["E3"].Value);
            Assert.Equal((CellValue)6, sheet["E4"].Value);
            Assert.Equal((CellValue)0, sheet["G3"].Value);
        }
    }

    [Fact]
    public async Task Changing_what_a_name_means_recalculates_what_uses_it()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = 1;
        sheet["A2"] = 2;
        Assert.True(book.DefineName("Rate", "Data!$A$1").IsSuccess(out _, out _));
        sheet["B1"] = Cell.FromFormula("Rate*10");
        await book.RecalculateAsync();
        Assert.True(book.DefineName("Rate", "Data!$A$2").IsSuccess(out _, out _));
        await book.RecalculateAsync();

        Assert.Equal((CellValue)20, sheet["B1"].Value);
    }

    [Fact]
    public async Task What_read_a_spilled_cell_is_recalculated_when_the_array_goes()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = Cell.FromFormula("SEQUENCE(3)");
        sheet["C1"] = Cell.FromFormula("SUM(A2:A3)");
        await book.RecalculateAsync();
        Assert.Equal((CellValue)5, sheet["C1"].Value);
        sheet["A1"] = 9;
        await book.RecalculateAsync();

        Assert.Equal((CellValue)0, sheet["C1"].Value);
    }

    [Fact]
    public async Task Hiding_a_row_recalculates_the_subtotal_that_leaves_it_out()
    {
        Workbook book = OneSheet(out Worksheet sheet);
        sheet["A1"] = 1;
        sheet["A2"] = 2;
        sheet["B9"] = Cell.FromFormula("SUBTOTAL(109,A1:A2)");
        await book.RecalculateAsync();
        sheet.SetRowHidden(1, true);
        await book.RecalculateAsync();

        Assert.Equal((CellValue)1, sheet["B9"].Value);
    }

    [Fact]
    public async Task A_stream_that_breaks_gives_its_own_exception_from_the_writer()
    {
        BreakingStream stream = new(3);

        await Assert.ThrowsAsync<IOException>(async () =>
        {
            await using XlsxWriter writer = await XlsxWriter.CreateAsync(stream, true);
            Assert.True((await writer.AddSheetAsync("Data")).IsSuccess(out SheetWriter? sheet));

            for (int row = 0; row < 20_000; row++)
            {
                await sheet.WriteRowAsync([row, "text " + (row * 7919 % 1000).ToString(System.Globalization.CultureInfo.InvariantCulture)]);
            }
        });
    }

    /// <summary>A stream that takes a number of writes and then none.</summary>
    private sealed class BreakingStream(int writes) : MemoryStream
    {
        private int left = writes;

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            Take();
            base.Write(buffer);
        }

        public override void Write(byte[] buffer, int offset, int count)
        {
            Take();
            base.Write(buffer, offset, count);
        }

        public override ValueTask WriteAsync(ReadOnlyMemory<byte> buffer, CancellationToken cancellationToken = default)
        {
            Take();

            return base.WriteAsync(buffer, cancellationToken);
        }

        private void Take()
        {
            left--;

            if (left < 0)
            {
                throw new IOException("The disk is full.");
            }
        }
    }

    [Fact]
    public void A_column_put_into_a_table_has_its_heading_at_once()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Name";
        sheet["B1"] = "Amount";
        sheet["A2"] = "Ada";
        sheet["B2"] = 5;
        Assert.True(sheet.AddTable(new Table("Sales"), "A1:B2").IsSuccess(out _, out _));

        Assert.True(sheet.InsertColumns(1, 1).IsSuccess(out _, out _));

        Assert.Equal((CellValue)"Column2", sheet["B1"].Value);
        Assert.True(sheet.InsertColumns(1, 1).IsSuccess(out _, out _));
        Assert.Equal((CellValue)"Column1", sheet["B1"].Value);
        Assert.Equal((CellValue)"Column2", sheet["C1"].Value);
    }

    [Fact]
    public void Subtotals_of_rows_in_seven_groups_are_refused()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Name";
        sheet["B1"] = "Amount";
        sheet["A2"] = "Ada";
        sheet["B2"] = 5;

        for (int level = 0; level < 6; level++)
        {
            sheet.GroupRows(1, 1);
        }

        Assert.True(sheet.Subtotal("A1:B2", 0, SubtotalFunction.Sum, [1]).IsFailure(out string? error, out _, out _));
        Assert.Contains("at most 7", error, StringComparison.Ordinal);
        Assert.Equal(2, sheet.RowCount);
    }

    [Fact]
    public async Task Deleting_the_rows_of_all_sparklines_of_a_file_leaves_no_empty_list_of_them()
    {
        Workbook made = Workbook.Create();
        Assert.True(made.AddSheet("Data").IsSuccess(out Worksheet? data));
        data["A1"] = "Keep";
        data["A3"] = 1;
        data["B3"] = 2;
        Assert.True(data.AddSparklines(new Sparklines(SparklineType.Line, "A3:B3"), "D3").IsSuccess(out _, out _));

        Assert.True((await Workbook.OpenAsync(new MemoryStream(await SavedAsync(made)))).IsSuccess(out Workbook? book));
        Assert.True(book.Sheets[0].DeleteRows(2, 1).IsSuccess(out _, out _));

        using SpreadsheetDocument document = SpreadsheetDocument.Open(new MemoryStream(await SavedAsync(book)), false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document).Select(error => error.Description));
    }

    [Fact]
    public async Task A_range_alone_in_a_cell_that_is_larger_than_the_limit_is_an_error_value()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;
        sheet["C1"] = Cell.FromFormula("A1:XF57665");
        sheet["B1"] = Cell.FromFormula("A1+1");
        await book.RecalculateAsync();
        Assert.Equal(CellValue.Error("#NUM!"), sheet["C1"].Value);
        Assert.Equal((CellValue)2, sheet["B1"].Value);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task An_array_formula_copied_or_moved_before_it_is_calculated_is_saved_as_one(bool copy)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.FromFormula("SEQUENCE(3)");

        if (copy == true)
        {
            Assert.True(book.CopySheet(sheet, "Copy").IsSuccess(out sheet));
        }
        else
        {
            Assert.True(sheet.InsertRows(0, 1).IsSuccess(out _, out _));
        }

        Assert.True((await Workbook.OpenAsync(new MemoryStream(await SavedAsync(book)))).IsSuccess(out Workbook? opened));
        await opened.RecalculateAsync(RecalculationScope.All);
        Assert.Equal((CellValue)3, opened.Sheets[^1][sheet.RowCount + 1, 0].Value);
    }

    /// <summary>
    /// Microsoft's Open XML SDK writes x:worksheet and x:workbook. What was written into such a part had no prefix and so
    /// no namespace, and Excel refused the saved file, while the package itself read it.
    /// </summary>
    [Fact]
    public async Task A_file_with_a_prefix_on_its_elements_is_saved_with_every_element_in_a_namespace()
    {
        Workbook made = Workbook.Create();
        Assert.True(made.AddSheet("Data").IsSuccess(out Worksheet? data));
        data["A1"] = "Name";
        data["A2"] = Cell.Of(1.5).WithStyle(new Style { Bold = true });
        byte[] prefixed = WithPrefix(await SavedAsync(made));

        Assert.True((await Workbook.OpenAsync(new MemoryStream(prefixed))).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];
        sheet["B1"] = "New";
        sheet["B2"] = Cell.FromFormula("A2*2").WithStyle(new Style { Italic = true, NumberFormat = "0.0" });
        sheet.SetColumnWidth(1, 20);
        sheet.FreezePanes(1, 0);
        sheet.MergeCells("C1:D1");
        Assert.True(book.AddSheet("More").IsSuccess(out _));
        byte[] saved = await SavedAsync(book);

        using ZipArchive archive = new(new MemoryStream(saved));

        foreach (ZipArchiveEntry entry in archive.Entries.Where(entry => entry.FullName.StartsWith("xl/", StringComparison.Ordinal) == true && entry.FullName.EndsWith(".xml", StringComparison.Ordinal) == true))
        {
            using Stream stream = entry.Open();
            Assert.DoesNotContain(XDocument.Load(stream).Descendants(), element => element.Name.NamespaceName.Length == 0);
        }

        using SpreadsheetDocument document = SpreadsheetDocument.Open(new MemoryStream(saved), false);
        Assert.Empty(new OpenXmlValidator(FileFormatVersions.Microsoft365).Validate(document).Select(error => error.Description));
    }

    private static async Task<byte[]> SavedAsync(Workbook book)
    {
        using MemoryStream stream = new();
        await book.SaveAsync(stream);

        return stream.ToArray();
    }

    private static byte[] WithPrefix(byte[] file)
    {
        XNamespace main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        using MemoryStream output = new();

        using (ZipArchive source = new(new MemoryStream(file)))
        using (ZipArchive target = new(output, ZipArchiveMode.Create, true))
        {
            foreach (ZipArchiveEntry entry in source.Entries)
            {
                using Stream stream = entry.Open();
                XDocument part = XDocument.Load(stream);

                if (part.Root!.Name.Namespace == main)
                {
                    part.Root.Attributes("xmlns").Remove();
                    part.Root.Add(new XAttribute(XNamespace.Xmlns + "x", main.NamespaceName));
                }

                using Stream written = target.CreateEntry(entry.FullName).Open();
                part.Save(written);
            }
        }

        return output.ToArray();
    }
}
