namespace Avig.Kalkyl.Tests;

/// <summary>
/// Text with more than one font in a cell. The answer key is Excel 365 via COM: the &lt;rPr&gt; of a
/// formatted run is the one Excel wrote for the same formatting (the whole font, the cell's merged
/// in), and Excel read back the bold, italic, underline, strikethrough, superscript, subscript, size,
/// font and colour of every character of the files written here, also of its own file after rows
/// were inserted and the cells copied.
/// </summary>
public class RichTextTests
{
    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private static readonly RichText Total = new(new RichTextRun("Total: "), new RichTextRun("42") { Bold = true, FontColor = "#FF0000", FontSize = 14, FontName = "Arial" });

    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    /// <summary>A file with shared strings as Excel writes them: a theme colour and a font family the model does not keep.</summary>
    private static MemoryStream ExcelFile()
    {
        return TestFiles.Package(
            ("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>"""),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"""),
            ("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{Relationships}/sharedStrings" Target="sharedStrings.xml"/></Relationships>"""),
            ("xl/sharedStrings.xml", $"""<sst xmlns="{Main}" count="3" uniqueCount="3"><si><t>Plain</t></si><si><r><t>m</t></r><r><rPr><vertAlign val="superscript"/><sz val="11"/><color theme="1"/><rFont val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></rPr><t>2</t></r></si><si><r><rPr><b/><sz val="14"/><color rgb="FFFF0000"/><rFont val="Arial"/><family val="2"/></rPr><t>Red</t></r><r><t xml:space="preserve"> rest</t></r><rPh sb="0" eb="1"><t>x</t></rPh></si></sst>"""),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="inlineStr"><is><r><rPr><i/></rPr><t>in</t></r><r><t>line</t></r></is></c></row></sheetData></worksheet>"""));
    }

    [Fact]
    public async Task Rich_text_is_written_as_Excel_writes_it()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.FromRichText(Total);
        sheet["A2"] = Cell.FromRichText(new RichText(new RichTextRun("a"), new RichTextRun("b") { Bold = true, Superscript = true })).FontSize(14).Font("Arial").FontColor("#336699");
        sheet["B1"] = Cell.FromFormula("LEN(A1)");
        await book.RecalculateAsync();

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");

        // Excel's rPr for the same run: <b/><sz val="14"/><color rgb="FFFF0000"/><rFont val="Arial"/><family val="2"/>.
        Assert.Contains("<c r=\"A1\" t=\"inlineStr\"><is><r><t xml:space=\"preserve\">Total: </t></r><r><rPr><b /><sz val=\"14\" /><color rgb=\"FFFF0000\" /><rFont val=\"Arial\" /><family val=\"2\" /></rPr><t xml:space=\"preserve\">42</t></r></is></c>", xml);

        // A run takes what it leaves out from the cell's font, as Excel writes it.
        Assert.Contains("<r><rPr><b /><vertAlign val=\"superscript\" /><sz val=\"14\" /><color rgb=\"FF336699\" /><rFont val=\"Arial\" /><family val=\"2\" /></rPr><t xml:space=\"preserve\">b</t></r>", xml);

        // The value is the whole text, which formulas see.
        Assert.Equal((CellValue)"Total: 42", sheet["A1"].Value);
        Assert.Equal((CellValue)9, sheet["B1"].Value);
    }

    [Fact]
    public async Task The_writer_writes_rich_text_and_the_model_reads_it_back()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync([Cell.FromRichText(Total), "plain"]);
        });

        Assert.Empty(TestFiles.Validate(file));
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));
        Cell cell = book.Sheets[0]["A1"];
        Assert.Equal(Total, cell.RichText);
        Assert.Equal((CellValue)"Total: 42", cell.Value);
        Assert.Null(book.Sheets[0]["B1"].RichText);

        // The streaming reader reads the text.
        file.Position = 0;
        List<Row> rows = await TestFiles.ReadRowsAsync(file);
        Assert.True(rows[0].TryGetText(0, out string? text));
        Assert.Equal("Total: 42", text);
    }

    [Fact]
    public async Task Rich_shared_strings_are_read_and_kept_when_cells_move()
    {
        await using MemoryStream original = ExcelFile();
        Assert.True((await Workbook.OpenAsync(original)).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];

        Assert.Null(sheet["A1"].RichText);
        RichText superscript = sheet["B1"].RichText!;
        Assert.Equal("m2", superscript.Text);
        Assert.Equal(new RichTextRun("2") { Superscript = true, FontSize = 11, FontName = "Aptos Narrow", FontColor = ThemeColors.Text1 }, superscript.Runs[1]);
        RichText red = sheet["C1"].RichText!;
        Assert.Equal("Red rest", red.Text);
        Assert.Equal((CellValue)"Red rest", sheet["C1"].Value);
        Assert.Equal(new RichTextRun("Red") { Bold = true, FontSize = 14, FontColor = "#FF0000", FontName = "Arial" }, red.Runs[0]);
        Assert.Equal(new RichText(new RichTextRun("in") { Italic = true }, new RichTextRun("line")), sheet["D1"].RichText);

        // Moved, the cells lose the file's XML and are written from the model: the runs the model
        // has not changed keep their rPr as the file had it, theme colour and all.
        Assert.True(sheet.InsertRows(0, 1).IsSuccess(out _, out _));
        sheet["E2"] = Cell.FromRichText(new RichText(superscript.Runs[0], superscript.Runs[1] with { Superscript = false, Bold = true }));
        using MemoryStream saved = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(saved));
        string xml = TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml");
        Assert.Contains("<r><rPr xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"><vertAlign val=\"superscript\" /><sz val=\"11\" /><color theme=\"1\" /><rFont val=\"Aptos Narrow\" /><family val=\"2\" /><scheme val=\"minor\" /></rPr><t xml:space=\"preserve\">2</t></r>", xml);
        Assert.Contains("<c r=\"E2\" t=\"inlineStr\"><is><r><t xml:space=\"preserve\">m</t></r><r><rPr><b /><sz val=\"11\" /><color theme=\"1\" /><rFont val=\"Aptos Narrow\" /><family val=\"2\" /></rPr><t xml:space=\"preserve\">2</t></r></is></c>", xml);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? again));
        Assert.Equal(superscript, again.Sheets[0]["B2"].RichText);
        Assert.Equal(red, again.Sheets[0]["C2"].RichText);
    }

    [Fact]
    public async Task The_streaming_reader_gives_the_runs_too()
    {
        await using MemoryStream file = ExcelFile();

        List<Row> rows = await TestFiles.ReadRowsAsync(file);

        Assert.False(rows[0].TryGetRichText(0, out _));
        Assert.True(rows[0].TryGetRichText(1, out RichText? shared));
        Assert.Equal("m2", shared.Text);
        Assert.True(shared.Runs[1].Superscript);
        Assert.True(rows[0].TryGetRichText(3, out RichText? inline));
        Assert.True(inline.Runs[0].Italic);
        Assert.True(rows[0].TryGetText(2, out string? plain));
        Assert.Equal("Red rest", plain);
    }

    [Fact]
    public async Task Copies_and_styles_keep_the_runs()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.FromRichText(Total).Bold();
        Assert.True(sheet.CopyRange("A1", sheet, "C3").IsSuccess(out _, out _));
        Assert.True(book.CopySheet(sheet, "Copy").IsSuccess(out Worksheet? copy));
        Assert.True(sheet.Sort("A1:A2", [new SortKey(0)]).IsSuccess(out _, out _));

        Assert.Equal(Total, sheet["C3"].RichText);
        Assert.True(sheet["C3"].Style.Bold);
        Assert.Equal(Total, copy["A1"].RichText);
        Assert.Equal(Cell.FromRichText(Total), Cell.FromRichText(new RichText(Total.Runs)));
        Assert.NotEqual(Cell.FromRichText(Total), Cell.Of("Total: 42"));

        // Setting a value replaces the formatted text.
        sheet["C3"] = "plain";
        Assert.Null(sheet["C3"].RichText);
        using MemoryStream file = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public void Formatting_Excel_cannot_store_is_a_programming_error()
    {
        Assert.Throws<ArgumentException>(() => new RichText());
        Assert.Throws<ArgumentException>(() => new RichText(new RichTextRun("x") { Superscript = true, Subscript = true }));
        Assert.Throws<ArgumentOutOfRangeException>(() => new RichText(new RichTextRun("x") { FontSize = 0.5 }));
        Assert.Throws<ArgumentException>(() => new RichTextRun("x") { FontColor = "red" });
        Assert.Throws<ArgumentException>(() => new RichText(new RichTextRun(new string('x', 32_767)), new RichTextRun("y")));
        Assert.Equal("#336699", new RichTextRun("x") { FontColor = "336699" }.FontColor);
    }
}
