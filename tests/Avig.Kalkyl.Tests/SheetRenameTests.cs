using System.IO.Compression;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Renaming and removing sheets in the document model. What Excel does was checked through COM
/// on 2026-12-02 with a file Excel saved (formulas on another sheet, a 3D range, a defined name
/// and a chart): after a rename and a removal in the package, Excel opened the file without
/// repairing it, with the new name in the formulas, the name and the chart series.
/// </summary>
public class SheetRenameTests
{
    private static Workbook ThreeSheets()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? data));
        Assert.True(book.AddSheet("Calc").IsSuccess(out Worksheet? calc));
        Assert.True(book.AddSheet("Extra").IsSuccess(out Worksheet? extra));
        data["A1"] = 10;
        data["A2"] = 20;
        extra["A1"] = 100;
        calc["B1"] = Cell.FromFormula("SUM(Data!A1:A2)");
        calc["B2"] = Cell.FromFormula("Extra!A1+1");
        calc["B3"] = Cell.FromFormula("Data!A1+Extra!A1");
        data["B1"] = Cell.FromFormula("A1*2");

        return book;
    }

    [Fact]
    public async Task A_renamed_sheet_is_renamed_in_the_formulas_of_every_sheet()
    {
        Workbook book = ThreeSheets();
        Worksheet calc = book.Sheets[1];

        Assert.True(book.Sheets[0].Rename("My Data").IsSuccess(out _, out _));
        await book.RecalculateAsync();

        Assert.Equal("My Data", book.Sheets[0].Name);
        Assert.Equal("SUM('My Data'!A1:A2)", calc["B1"].Formula);
        Assert.Equal("'My Data'!A1+Extra!A1", calc["B3"].Formula);
        Assert.Equal("A1*2", book.Sheets[0]["B1"].Formula);
        Assert.Equal((CellValue)30, calc["B1"].Value);
        Assert.True(book.Sheet("my data").IsSuccess(out _));
    }

    [Fact]
    public void A_rename_follows_Excels_rules_for_names()
    {
        Workbook book = ThreeSheets();

        Assert.Equal(ResultStatus.Conflict, Status(book.Sheets[0].Rename("calc")));
        Assert.Equal(ResultStatus.Invalid, Status(book.Sheets[0].Rename("a/b")));
        Assert.Equal(ResultStatus.Invalid, Status(book.Sheets[0].Rename(new string('x', 32))));
        Assert.True(book.Sheets[0].Rename("DATA").IsSuccess(out _, out _));
        Assert.Equal("DATA", book.Sheets[0].Name);
    }

    [Fact]
    public async Task A_removed_sheet_makes_the_references_to_it_REF()
    {
        Workbook book = ThreeSheets();
        Worksheet calc = book.Sheets[1];
        await book.RecalculateAsync();

        Assert.True(book.RemoveSheet("Extra").IsSuccess(out _, out _));
        await book.RecalculateAsync();

        Assert.Equal(2, book.Sheets.Count);
        Assert.Equal("#REF!+1", calc["B2"].Formula);
        Assert.Equal(CellValue.Error("#REF!"), calc["B2"].Value);
        Assert.Equal("Data!A1+#REF!", calc["B3"].Formula);
        Assert.Equal((CellValue)30, calc["B1"].Value);
        Assert.Equal(1, calc.Index);
    }

    [Fact]
    public void The_last_worksheet_cannot_be_removed_and_a_missing_one_is_not_found()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Only").IsSuccess(out Worksheet? only));

        Assert.Equal(ResultStatus.Invalid, Status(book.RemoveSheet(only)));
        Assert.Equal(ResultStatus.NotFound, Status(book.RemoveSheet("Other")));
    }

    [Theory]
    [InlineData("SUM(Jan:Mar!A1)", "Jan", "SUM(Feb:Mar!A1)")]
    [InlineData("SUM(Jan:Mar!A1)", "Mar", "SUM(Jan:Feb!A1)")]
    [InlineData("SUM(Jan:Feb!A1)", "Jan", "SUM(Feb!A1)")]
    [InlineData("SUM(Jan:Mar!A1)", "Feb", "SUM(Jan:Mar!A1)")]
    [InlineData("SUM(Feb!A1:A2)", "Feb", "SUM(#REF!)")]
    [InlineData("Feb!A1#", "Feb", "#REF!")]
    public void A_3d_range_that_loses_an_end_sheet_shrinks_to_the_sheets_inside_it(string formula, string removed, string expected)
    {
        Assert.Equal(expected, SheetNames.Rename(formula, removed, null, ["Jan", "Feb", "Mar"]));
    }

    [Theory]
    [InlineData("Data!A1+'Data'!B2", "Data", "My Data", "'My Data'!A1+'My Data'!B2")]
    [InlineData("SUM(Jan:Mar!A1)", "Mar", "Q1 end", "SUM('Jan:Q1 end'!A1)")]
    [InlineData("INDIRECT(\"Data!A1\")+DataX!A1", "Data", "New", "INDIRECT(\"Data!A1\")+DataX!A1")]
    [InlineData("A1:'Data'!B2", "Data", "Other", "A1:'Other'!B2")]
    public void A_rename_changes_the_sheet_references_and_nothing_else(string formula, string oldName, string newName, string expected)
    {
        Assert.Equal(expected, SheetNames.Rename(formula, oldName, newName));
    }

    private const string Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";

    private static MemoryStream OpenedFile()
    {
        string sheet(string cells) => $"<worksheet xmlns=\"{Main}\"><sheetData><row r=\"1\">{cells}</row></sheetData></worksheet>";

        return TestFiles.Package(
            ("[Content_Types].xml", """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>
                <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                <Override PartName="/xl/worksheets/sheet2.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                <Override PartName="/xl/worksheets/sheet3.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>
                """),
            ("_rels/.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/officeDocument" Target="xl/workbook.xml"/></Relationships>"""),
            ("xl/workbook.xml", $"""
                <workbook xmlns="{Main}" xmlns:r="{Relationships}"><bookViews><workbookView activeTab="2"/></bookViews><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Extra" sheetId="2" r:id="rId2"/><sheet name="Calc" sheetId="3" r:id="rId3"/></sheets>
                <definedNames><definedName name="Total">Data!$A$1:$A$2</definedName><definedName name="Local" localSheetId="2">Calc!$A$1</definedName><definedName name="Gone" localSheetId="1">Extra!$A$1</definedName></definedNames></workbook>
                """),
            ("xl/_rels/workbook.xml.rels", $"""<Relationships xmlns="{PackageRelationships}"><Relationship Id="rId1" Type="{Relationships}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{Relationships}/worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId3" Type="{Relationships}/worksheet" Target="worksheets/sheet3.xml"/></Relationships>"""),
            ("xl/worksheets/sheet1.xml", sheet("<c r=\"A1\"><v>10</v></c>")),
            ("xl/worksheets/sheet2.xml", sheet("<c r=\"A1\"><v>100</v></c>")),
            ("xl/worksheets/sheet3.xml", sheet("<c r=\"A1\"><v>1</v></c><c r=\"B1\"><f>SUM(Total)+Extra!A1</f><v>110</v></c>")));
    }

    [Fact]
    public async Task In_an_opened_file_a_rename_and_a_removal_reach_the_names_the_tabs_and_the_parts()
    {
        await using MemoryStream file = OpenedFile();
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? book));

        Assert.True(book.Sheets[0].Rename("My Data").IsSuccess(out _, out _));
        Assert.True(book.RemoveSheet("Extra").IsSuccess(out _, out _));
        await book.RecalculateAsync();
        Assert.Equal("SUM(Total)+#REF!", book.Sheets[1]["B1"].Formula);

        await using MemoryStream saved = new();
        await book.SaveAsync(saved);
        string workbook = TestFiles.ReadPart(saved, "xl/workbook.xml");

        Assert.Contains("<sheet name=\"My Data\"", workbook, StringComparison.Ordinal);
        Assert.DoesNotContain("Extra", workbook, StringComparison.Ordinal);
        Assert.Contains("<definedName name=\"Total\">'My Data'!$A$1:$A$2</definedName>", workbook, StringComparison.Ordinal);
        Assert.Contains("<definedName name=\"Local\" localSheetId=\"1\">Calc!$A$1</definedName>", workbook, StringComparison.Ordinal);
        Assert.DoesNotContain("Gone", workbook, StringComparison.Ordinal);
        Assert.Contains("activeTab=\"1\"", workbook, StringComparison.Ordinal);
        Assert.DoesNotContain("sheet2.xml", TestFiles.ReadPart(saved, "[Content_Types].xml"), StringComparison.Ordinal);
        Assert.DoesNotContain("sheet2.xml", TestFiles.ReadPart(saved, "xl/_rels/workbook.xml.rels"), StringComparison.Ordinal);
        saved.Position = 0;
        using (ZipArchive archive = new(saved, ZipArchiveMode.Read, true))
        {
            Assert.Null(archive.GetEntry("xl/worksheets/sheet2.xml"));
        }

        saved.Position = 0;
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? again));
        Assert.Equal(["My Data", "Calc"], again.Sheets.Select(sheet => sheet.Name));
        await again.RecalculateAsync(RecalculationScope.All);
        Assert.Equal(CellValue.Error("#REF!"), again.Sheets[1]["B1"].Value);
    }

    [Fact]
    public async Task Conditional_formats_and_data_validations_follow_a_renamed_or_removed_sheet_but_links_do_not()
    {
        Workbook book = ThreeSheets();
        Worksheet calc = book.Sheets[1];
        calc.AddConditionalFormat("C1", ConditionalFormat.WhenFormula("Data!$A$1>5", new Style { Bold = true }));
        calc.AddConditionalFormat("C2", ConditionalFormat.WhenFormula("Extra!$A$1>5", new Style { Bold = true }));
        Assert.True(calc.AddHyperlink("D2", Hyperlink.ToCell("Data", "B2")).IsSuccess(out _, out _));
        await using MemoryStream first = new();
        await book.SaveAsync(first);

        // A data validation and an x14 rule as Excel writes them, which the model does not hold.
        const string Validations = "<dataValidations count=\"1\"><dataValidation type=\"whole\" sqref=\"D1\"><formula1>Extra!$A$1</formula1><formula2>Data!$A$2</formula2></dataValidation></dataValidations>";
        await using MemoryStream file = WithSheetXml(first, "xl/worksheets/sheet2.xml", Validations, "<extLst><ext uri=\"{78C0D931-6437-407d-A8EE-F0AAD7539E65}\" xmlns:x14=\"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main\"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm=\"http://schemas.microsoft.com/office/excel/2006/main\"><x14:cfRule type=\"expression\" priority=\"9\" id=\"{00000000-0000-0000-0000-000000000001}\"><xm:f>Data!$A$1&lt;0</xm:f></x14:cfRule><xm:sqref>E1</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>");
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        opened.Sheets[1].AddConditionalFormat("C3", ConditionalFormat.WhenFormula("Data!$A$2>5", new Style { Bold = true }));

        Assert.True(opened.Sheets[0].Rename("My Data").IsSuccess(out _, out _));
        Assert.True(opened.RemoveSheet("Extra").IsSuccess(out _, out _));
        await using MemoryStream saved = new();
        await opened.SaveAsync(saved);
        string sheet = TestFiles.ReadPart(saved, "xl/worksheets/sheet2.xml");

        Assert.Contains("<formula>'My Data'!$A$1&gt;5</formula>", sheet, StringComparison.Ordinal);
        Assert.Contains("<formula>#REF!&gt;5</formula>", sheet, StringComparison.Ordinal);
        Assert.Contains("<formula>'My Data'!$A$2&gt;5</formula>", sheet, StringComparison.Ordinal);
        Assert.Contains("<formula1>#REF!</formula1><formula2>'My Data'!$A$2</formula2>", sheet, StringComparison.Ordinal);
        Assert.Contains("<xm:f>'My Data'!$A$1&lt;0</xm:f>", sheet, StringComparison.Ordinal);
        Assert.Contains("<hyperlink ref=\"D2\" location=\"'Data'!B2\" />", sheet, StringComparison.Ordinal);
        List<string> problems = TestFiles.Validate(saved);
        Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
    }

    /// <summary>The package with data validations put before a sheet's links and an extension list at the end, where the schema has them.</summary>
    private static MemoryStream WithSheetXml(MemoryStream package, string part, string validations, string extensions)
    {
        MemoryStream copy = new();
        package.Position = 0;
        package.CopyTo(copy);

        using (ZipArchive archive = new(copy, ZipArchiveMode.Update, true))
        {
            ZipArchiveEntry entry = archive.GetEntry(part)!;
            string text;

            using (StreamReader reader = new(entry.Open()))
            {
                text = reader.ReadToEnd();
            }

            entry.Delete();
            ZipArchiveEntry replaced = archive.CreateEntry(part);

            using StreamWriter writer = new(replaced.Open());
            writer.Write(text.Replace("<hyperlinks", validations + "<hyperlinks", StringComparison.Ordinal).Replace("</worksheet>", extensions + "</worksheet>", StringComparison.Ordinal));
        }

        copy.Position = 0;

        return copy;
    }

    private static ResultStatus Status(Result result)
    {
        result.IsFailure(out _, out ResultStatus status);

        return status;
    }
}
