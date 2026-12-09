namespace Avig.Kalkyl.Tests;

/// <summary>
/// Defined names, and listing and taking away notes, comments, links, conditional formats and data
/// validation. The answer key is Excel 365 via COM: on a file of its own with names, a rule, a
/// validation, a note, a thread and two links, the same changes made here (a name defined, one
/// redefined, two removed, part of the rule's cells cleared, the rest taken away, then a row
/// inserted) read back in Excel as expected, without repair.
/// </summary>
public class NamesAndRemovalTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    /// <summary>A file with names, a rule, a validation, a note, a thread and two links on S.</summary>
    private static async Task<Workbook> OpenedAsync()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 10; row++)
        {
            sheet[row, 1] = row + 1;
        }

        Assert.True(book.DefineName("Moms", "0.25").IsSuccess(out _, out _));
        Assert.True(book.DefineName("Data", "=S!$B$1:$B$10").IsSuccess(out _, out _));
        Assert.True(book.DefineName("Lokal", "S!$A$1", sheet).IsSuccess(out _, out _));
        sheet.AddConditionalFormat("B2:B10", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 5, new Style { Background = "#FF0000" }));
        sheet.AddDataValidation("C2:C5", DataValidation.Between(ValidationType.WholeNumber, 1, 9));
        Assert.True(sheet.AddNote("D2", new Note("note")).IsSuccess(out _, out _));
        Assert.True(sheet.AddComment("D4", new Comment("Reviewer", "thread")).IsSuccess(out _, out _));
        sheet.AddHyperlink("A2", Hyperlink.ToUrl("https://example.com/"));
        sheet.AddHyperlink("A3", Hyperlink.ToCell("S", "B5"));
        using MemoryStream file = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));

        return opened;
    }

    [Fact]
    public async Task Names_are_listed_defined_and_removed()
    {
        Workbook book = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        Assert.Contains(new DefinedNameInfo("Moms", "0.25", null), book.Names);
        Assert.Contains(new DefinedNameInfo("Lokal", "S!$A$1", "S"), book.Names);
        Assert.True(book.DefineName("Ny", "S!$B$2:$B$3").IsSuccess(out _, out _));
        Assert.True(book.DefineName("Moms", "0.12").IsSuccess(out _, out _));
        Assert.True(book.RemoveName("Data").IsSuccess(out _, out _));
        Assert.True(book.RemoveName("Lokal", sheet).IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.NotFound, book.RemoveName("Lokal").Status);
        Assert.Equal(ResultStatus.Invalid, book.DefineName("A1", "1").Status);
        Assert.Equal(ResultStatus.Invalid, book.DefineName("R1C1", "1").Status);
        Assert.Equal(ResultStatus.Invalid, book.DefineName("1st", "1").Status);
        Assert.Equal(ResultStatus.Invalid, book.DefineName("has space", "1").Status);
        Assert.Throws<ArgumentException>(() => book.DefineName("Broken", "SUM(("));
        sheet["E1"] = Cell.FromFormula("Moms*100");
        Assert.True(sheet.InsertRows(0, 1).IsSuccess(out _, out _));
        await book.RecalculateAsync();
        Assert.Equal((CellValue)12, sheet["E2"].Value);

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string workbook = TestFiles.ReadPart(saved, "xl/workbook.xml");
        Assert.Contains("<definedName name=\"Moms\">0.12</definedName>", workbook);
        Assert.Contains("<definedName name=\"Ny\">S!$B$3:$B$4</definedName>", workbook);
        Assert.DoesNotContain("name=\"Data\"", workbook);
        Assert.DoesNotContain("name=\"Lokal\"", workbook);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? again));
        Assert.Equal(2, again.Names.Count);
    }

    [Fact]
    public async Task The_files_notes_threads_links_rules_and_validation_are_listed_and_taken_away()
    {
        Workbook book = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        Assert.Equal([new HyperlinkInfo(new CellAddress(1, 0), "https://example.com/", null, null), new HyperlinkInfo(new CellAddress(2, 0), null, "'S'!B5", null)], sheet.Hyperlinks);
        Assert.Equal(("B2:B10", "cellIs"), Assert.Single(sheet.ConditionalFormats.Select(info => (info.Ranges, info.Type))));
        Assert.Equal(new DataValidationInfo("C2:C5", "whole", "1", "9"), Assert.Single(sheet.DataValidations));

        sheet.ClearConditionalFormats("B5:B6");
        sheet.ClearDataValidation("C1:C10");
        Assert.True(sheet.RemoveNote("D2").IsSuccess(out _, out _));
        Assert.True(sheet.RemoveComment("D4").IsSuccess(out _, out _));
        Assert.True(sheet.RemoveHyperlink("A2").IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.NotFound, sheet.RemoveHyperlink("A9").Status);
        Assert.Equal(ResultStatus.NotFound, sheet.RemoveNote("D2").Status);
        Assert.True(sheet.InsertRows(0, 1).IsSuccess(out _, out _));

        Assert.Equal("B3:B5 B8:B11", Assert.Single(sheet.ConditionalFormats).Ranges);
        Assert.Empty(sheet.DataValidations);
        Assert.Equal("A4", Assert.Single(sheet.Hyperlinks).Cell.ToString());
        Assert.Empty(sheet.Notes);
        Assert.Empty(sheet.Comments);

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string xml = TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml");
        Assert.Contains("<conditionalFormatting sqref=\"B3:B5 B8:B11\">", xml);
        Assert.DoesNotContain("dataValidation", xml);
        Assert.DoesNotContain("ref=\"A3\"", xml);
        Assert.Contains("ref=\"A4\"", xml);
        Assert.DoesNotContain("<comment ", TestFiles.ReadPart(saved, "xl/comments1.xml"));
        Assert.DoesNotContain("<threadedComment ", TestFiles.ReadPart(saved, "xl/threadedComments/threadedComment1.xml"));
        Assert.DoesNotContain("ObjectType=\"Note\"", TestFiles.ReadPart(saved, "xl/drawings/vmlDrawing1.vml"));
    }

    [Fact]
    public void What_was_added_here_is_taken_away_in_the_model()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet.AddConditionalFormat("A1:A10", ConditionalFormat.DataBar("#638EC6"));
        sheet.AddDataValidation("B1:B4", DataValidation.List("a", "b"));
        sheet.AddHyperlink("C1", Hyperlink.ToUrl("https://example.com/"));
        Assert.True(sheet.AddNote("D1", new Note("n")).IsSuccess(out _, out _));

        sheet.ClearConditionalFormats("A4:A6");
        sheet.ClearDataValidation("B1:B4");

        Assert.Equal(["A1:A3", "A7:A10"], sheet.ConditionalFormats.Select(format => format.Ranges));
        Assert.Empty(sheet.DataValidations);
        Assert.True(sheet.RemoveHyperlink("C1").IsSuccess(out _, out _));
        Assert.Empty(sheet.Hyperlinks);
        Assert.True(sheet.RemoveNote("D1").IsSuccess(out _, out _));
        Assert.Empty(sheet.Notes);
        Assert.Equal(ResultStatus.NotFound, sheet.RemoveComment("D1").Status);
    }
}
