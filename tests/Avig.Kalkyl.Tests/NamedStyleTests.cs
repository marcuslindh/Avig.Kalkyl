namespace Avig.Kalkyl.Tests;

/// <summary>
/// Named cell styles, theme colours and the theme. The answer key is Excel 365 via COM: the fonts,
/// fills, borders, cellStyleXfs (with their apply attributes) and cellStyles it wrote for its own
/// styles; Excel showed the files written here with the styles under its own names (Rubrik 1, Bra …),
/// with their borders and fills, in the theme's colours and fonts, also after the theme of one of its
/// own files was changed (which only shows once defaultThemeVersion is gone).
/// </summary>
public class NamedStyleTests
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

    /// <summary>A file as Excel writes it: Heading 1 and Good among its styles, a theme, and defaultThemeVersion.</summary>
    private static MemoryStream ExcelFile()
    {
        return TestFiles.Package(
            ("[Content_Types].xml", """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/><Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>"""),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", $"""<workbook xmlns="{Main}" xmlns:r="{Relationships}"><workbookPr defaultThemeVersion="202300"/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>"""),
            ("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{Relationships}/theme" Target="theme/theme1.xml"/><Relationship Id="rId3" Type="{Relationships}/styles" Target="styles.xml"/></Relationships>"""),
            ("xl/theme/theme1.xml", """<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office-tema"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="0E2841"/></a:dk2><a:lt2><a:srgbClr val="E8E8E8"/></a:lt2><a:accent1><a:srgbClr val="156082"/></a:accent1><a:accent2><a:srgbClr val="E97132"/></a:accent2><a:accent3><a:srgbClr val="196B24"/></a:accent3><a:accent4><a:srgbClr val="0F9ED5"/></a:accent4><a:accent5><a:srgbClr val="A02B93"/></a:accent5><a:accent6><a:srgbClr val="4EA72E"/></a:accent6><a:hlink><a:srgbClr val="467886"/></a:hlink><a:folHlink><a:srgbClr val="96607D"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Aptos Display" panose="02110004020202020204"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Aptos Narrow" panose="02110004020202020204"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst><a:lnStyleLst><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:extLst><a:ext uri="{05A4C25C-085E-4340-85A3-A5531E510DB2}"><thm15:themeFamily xmlns:thm15="http://schemas.microsoft.com/office/thememl/2012/main" name="Office Theme" id="{2E142A2C-CD16-42D6-873A-C26D2A0506FA}" vid="{1BDDFF52-6CD6-40A5-AB3C-68EB2F1E4D0A}"/></a:ext></a:extLst></a:theme>"""),
            ("xl/styles.xml", $"""<styleSheet xmlns="{Main}"><fonts count="3"><font><sz val="11"/><color theme="1"/><name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></font><font><b/><sz val="15"/><color theme="3"/><name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></font><font><sz val="11"/><color rgb="FF006100"/><name val="Aptos Narrow"/><family val="2"/><scheme val="minor"/></font></fonts><fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FFC6EFCE"/></patternFill></fill></fills><borders count="2"><border><left/><right/><top/><bottom/><diagonal/></border><border><left/><right/><top/><bottom style="thick"><color theme="4"/></bottom><diagonal/></border></borders><cellStyleXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="1" applyNumberFormat="0" applyFill="0" applyAlignment="0" applyProtection="0"/><xf numFmtId="0" fontId="2" fillId="2" borderId="0" applyNumberFormat="0" applyBorder="0" applyAlignment="0" applyProtection="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="1" fillId="0" borderId="1" xfId="1"/><xf numFmtId="0" fontId="2" fillId="2" borderId="0" xfId="2"/></cellXfs><cellStyles count="3"><cellStyle name="Rubrik 1" xfId="1" builtinId="16"/><cellStyle name="Bra" xfId="2" builtinId="26"/><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"""),
            ("xl/worksheets/sheet1.xml", $"""<worksheet xmlns="{Main}"><sheetData><row r="1"><c r="A1" s="1" t="inlineStr"><is><t>Rubrik</t></is></c><c r="B1" s="2" t="inlineStr"><is><t>Bra</t></is></c></row></sheetData></worksheet>"""));
    }

    [Fact]
    public async Task Excels_own_styles_are_written_as_Excel_writes_them()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.Of("Heading").Named(NamedStyle.Heading1);
        sheet["A2"] = Cell.Of("Good").Named(NamedStyle.Good);
        sheet["A3"] = Cell.Of("Light").Named(NamedStyle.Accent(1, 20));
        sheet["A4"] = Cell.Of("Again").Named(NamedStyle.Heading1);

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string styles = TestFiles.ReadPart(file, "xl/styles.xml");
        Assert.Contains("<font><b /><sz val=\"15\" /><color theme=\"3\" /><name val=\"Calibri\" /><family val=\"2\" /></font>", styles);
        Assert.Contains("<border><left/><right/><top/><bottom style=\"thick\"><color theme=\"4\"/></bottom><diagonal/></border>", styles);
        Assert.Contains("<fill><patternFill patternType=\"solid\"><fgColor theme=\"4\" tint=\"0.79998168889431442\"/><bgColor indexed=\"65\"/></patternFill></fill>", styles);
        Assert.Contains("<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"1\" applyNumberFormat=\"0\" applyFill=\"0\" applyAlignment=\"0\" applyProtection=\"0\" />", styles);
        Assert.Contains("<cellStyles count=\"4\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\" /><cellStyle name=\"Heading 1\" xfId=\"1\" builtinId=\"16\" /><cellStyle name=\"Good\" xfId=\"2\" builtinId=\"26\" /><cellStyle name=\"20% - Accent1\" xfId=\"3\" builtinId=\"30\" /></cellStyles>", styles);
        Assert.Contains("<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"1\" xfId=\"1\" applyFont=\"1\" applyBorder=\"1\" />", styles);

        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Assert.Equal(NamedStyle.Heading1, opened.Sheets[0]["A1"].Style.NamedStyle);
        Assert.Equal(NamedStyle.Good, opened.Sheets[0]["A2"].Style.NamedStyle);
        Assert.Equal("#C6EFCE", opened.Sheets[0]["A2"].Style.Background);
        Assert.Equal(ThemeColors.Text2, opened.Sheets[0]["A1"].Style.FontColor);
    }

    [Fact]
    public async Task A_style_of_your_own_and_what_a_cell_sets_besides()
    {
        NamedStyle report = new("Report heading", new Style { Bold = true, FontSize = 14, Background = ThemeColors.Accent2 });
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.Of("Mine").Named(report);
        sheet["A2"] = Cell.Of("Good and italic").Named(NamedStyle.Good).Italic();
        sheet["A3"] = Cell.Of(0.25).Named(NamedStyle.Percent);

        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter written = await TestFiles.AddSheetAsync(writer, "S");
            await written.WriteRowAsync([Cell.Of("Writer").Named(NamedStyle.Total)]);
        });

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        Assert.Empty(TestFiles.Validate(file));
        string styles = TestFiles.ReadPart(saved, "xl/styles.xml");
        Assert.Contains("<cellStyle name=\"Report heading\" xfId=\"1\" />", styles);
        Assert.Contains("<fill><patternFill patternType=\"solid\"><fgColor theme=\"5\" /><bgColor indexed=\"64\" /></patternFill></fill>", styles);
        Assert.Contains("<font><i /><sz val=\"11\" /><color rgb=\"FF006100\" /><name val=\"Calibri\" /><family val=\"2\" /></font>", styles);
        Assert.Contains("<cellStyle name=\"Percent\" xfId=\"3\" builtinId=\"5\" />", styles);
        Assert.Contains("<cellStyle name=\"Total\" xfId=\"1\" builtinId=\"25\" />", TestFiles.ReadPart(file, "xl/styles.xml"));
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));
        Assert.Equal("Report heading", opened.Sheets[0]["A1"].Style.NamedStyle!.Name);
        Assert.False(opened.Sheets[0]["A1"].Style.NamedStyle!.IsBuiltIn);
        Assert.Equal("0%", opened.Sheets[0]["A3"].Style.NumberFormat);
    }

    [Fact]
    public async Task An_opened_file_lends_its_own_styles_and_takes_new_ones()
    {
        await using MemoryStream original = ExcelFile();
        Assert.True((await Workbook.OpenAsync(original)).IsSuccess(out Workbook? book));
        Worksheet sheet = book.Sheets[0];
        Assert.Equal(NamedStyle.Heading1, sheet["A1"].Style.NamedStyle);
        Assert.Equal(NamedStyle.Good, sheet["B1"].Style.NamedStyle);

        sheet["A2"] = Cell.Of("Another heading").Named(NamedStyle.Heading1);
        sheet["A3"] = Cell.Of("Neutral").Named(NamedStyle.Neutral);

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string styles = TestFiles.ReadPart(saved, "xl/styles.xml");

        // Heading 1 is the file's own (xfId 1, its font and border); Neutral is new, after the file's.
        Assert.Contains("<xf numFmtId=\"0\" fontId=\"1\" fillId=\"0\" borderId=\"1\" xfId=\"1\"", styles);
        Assert.Contains("<cellStyles count=\"4\">", styles);
        Assert.Contains("<cellStyle name=\"Neutral\" xfId=\"3\" builtinId=\"28\" />", styles);
        Assert.Contains("<cellStyleXfs count=\"4\">", styles);
        Assert.DoesNotContain("name=\"Heading 1\"", styles);
    }

    [Fact]
    public async Task Theme_colours_go_into_styles_and_come_back()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.Of("Accent").FontColor(ThemeColors.Accent1).Background("ACCENT6");
        sheet.AddConditionalFormat("A1", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 0, new Style { FontColor = ThemeColors.Text2 }));

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string styles = TestFiles.ReadPart(file, "xl/styles.xml");
        Assert.Contains("<color theme=\"4\" />", styles);
        Assert.Contains("<fgColor theme=\"9\" />", styles);
        Assert.Contains("<dxf><font><color theme=\"3\" /></font></dxf>", styles);
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Assert.Equal(ThemeColors.Accent1, opened.Sheets[0]["A1"].Style.FontColor);
        Assert.Equal(ThemeColors.Accent6, opened.Sheets[0]["A1"].Style.Background);

        // Charts and colour scales take #RRGGBB only.
        Assert.Throws<ArgumentException>(() => new ChartSeries("x", "A1:A2", null, "accent1"));
        Assert.Throws<ArgumentException>(() => ConditionalFormat.ColorScale("accent1", "#FFFFFF"));
        Assert.Throws<ArgumentException>(() => new Style { FontColor = "accent7" });
    }

    [Fact]
    public async Task A_new_workbook_gets_the_theme_it_is_given()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.Null(book.Theme);
        book.Theme = Theme.Office2023 with { Accent1 = "#C00000" };

        sheet["A1"] = Cell.Of("Title").Named(NamedStyle.Title);

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string theme = TestFiles.ReadPart(file, "xl/theme/theme1.xml");
        Assert.Contains("<a:accent1><a:srgbClr val=\"C00000\" /></a:accent1>", theme);
        Assert.Contains("<a:majorFont><a:latin typeface=\"Aptos Display\" />", theme);
        Assert.Contains("Target=\"theme/theme1.xml\"", TestFiles.ReadPart(file, "xl/_rels/workbook.xml.rels"));
        Assert.Contains("PartName=\"/xl/theme/theme1.xml\"", TestFiles.ReadPart(file, "[Content_Types].xml"));

        // The default font is the theme's body font; the Title its heading font.
        string styles = TestFiles.ReadPart(file, "xl/styles.xml");
        Assert.Contains("<font><sz val=\"11\" /><name val=\"Aptos Narrow\" /><family val=\"2\" /></font>", styles);
        Assert.Contains("<font><sz val=\"18\" /><color theme=\"3\" /><name val=\"Aptos Display\" /><family val=\"2\" /></font>", styles);

        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Assert.Equal("#C00000", opened.Theme!.Accent1);
        Assert.Equal("Aptos Narrow", opened.Theme.MinorFont);
        Assert.Equal("#C00000", opened.Theme.ColorOf(ThemeColors.Accent1));
        Assert.Equal("#000000", opened.Theme.ColorOf("Text1"));
    }

    [Fact]
    public async Task An_opened_files_theme_changes_and_shows()
    {
        await using MemoryStream original = ExcelFile();
        Assert.True((await Workbook.OpenAsync(original)).IsSuccess(out Workbook? book));
        Assert.Equal("#156082", book.Theme!.Accent1);
        Assert.Equal("Aptos Display", book.Theme.MajorFont);

        book.Theme = book.Theme with { Accent1 = "#00B050", MajorFont = "Georgia" };

        using MemoryStream saved = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(saved));
        string theme = TestFiles.ReadPart(saved, "xl/theme/theme1.xml");
        Assert.Contains("<a:accent1><a:srgbClr val=\"00B050\" /></a:accent1>", theme);
        Assert.Contains("<a:latin typeface=\"Georgia\" />", theme);
        Assert.Contains("<a:dk2><a:srgbClr val=\"0E2841\" /></a:dk2>", theme);
        Assert.DoesNotContain("themeFamily", theme);

        // With defaultThemeVersion Excel shows its own theme instead of the part.
        Assert.DoesNotContain("defaultThemeVersion", TestFiles.ReadPart(saved, "xl/workbook.xml"));
        Assert.Throws<ArgumentNullException>(() => book.Theme = null);
    }

    [Fact]
    public void Styles_Excel_cannot_have_are_programming_errors()
    {
        Assert.Throws<ArgumentException>(() => new NamedStyle("Heading 1", Style.Default));
        Assert.Throws<ArgumentException>(() => new NamedStyle(" ", Style.Default));
        Assert.Throws<ArgumentException>(() => new NamedStyle("Nested", new Style { NamedStyle = NamedStyle.Good }));
        Assert.Throws<ArgumentOutOfRangeException>(() => NamedStyle.Accent(7));
        Assert.Throws<ArgumentOutOfRangeException>(() => NamedStyle.Accent(1, 30));
        Assert.Throws<ArgumentException>(() => Theme.Office with { Accent1 = "accent1" });
        Assert.Null(new Style { NamedStyle = NamedStyle.Normal }.NamedStyle);
        Assert.Equal(NamedStyle.Accent(2, 40), NamedStyle.Accent(2, 40));
        Assert.Equal("40% - Accent2", NamedStyle.Accent(2, 40).Name);
    }
}
