namespace Avig.Kalkyl.Tests;

/// <summary>
/// Notes: the comments part, the VML drawing and legacyDrawing, as Excel 365 writes them. Excel
/// (via COM) read back the text, author and visibility of each note in these files, also of the
/// notes added to a file of its own that had notes already.
/// </summary>
public class NoteTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    [Fact]
    public async Task Notes_are_written_as_Excel_writes_them()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "x";
        Assert.True(sheet.AddNote("B2", new Note("Check this & that\nsecond line") { Author = "Reviewer" }).IsSuccess(out _, out _));
        Assert.True(sheet.AddNote("A1", new Note("Top-left") { Visible = true }).IsSuccess(out _, out _));

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string comments = TestFiles.ReadPart(file, "xl/comments1.xml");
        Assert.Contains("<authors><author>Reviewer</author><author></author></authors>", comments.Replace("<author />", "<author></author>", StringComparison.Ordinal));
        Assert.Contains("<comment ref=\"B2\" authorId=\"0\"><text><r><rPr><sz val=\"9\" /><color indexed=\"81\" /><rFont val=\"Tahoma\" /><family val=\"2\" /></rPr><t xml:space=\"preserve\">Check this &amp; that\nsecond line</t></r></text></comment>", comments);
        string vml = TestFiles.ReadPart(file, "xl/drawings/vmlDrawing1.vml");
        Assert.Contains("<o:idmap v:ext=\"edit\" data=\"1\"/>", vml);
        Assert.Contains("<v:shape id=\"_x0000_s1025\" type=\"#_x0000_t202\"", vml);
        Assert.Contains("<x:Anchor>2, 15, 0, 10, 4, 31, 4, 9</x:Anchor><x:AutoFill>False</x:AutoFill><x:Row>1</x:Row><x:Column>1</x:Column></x:ClientData>", vml);
        Assert.Contains("<x:Row>0</x:Row><x:Column>0</x:Column><x:Visible/></x:ClientData>", vml);
        Assert.Matches("<legacyDrawing r:id=\"rId\\d+\" /></worksheet>", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
        string types = TestFiles.ReadPart(file, "[Content_Types].xml");
        Assert.Contains("PartName=\"/xl/comments1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml\"", types);
        Assert.Contains("PartName=\"/xl/drawings/vmlDrawing1.vml\" ContentType=\"application/vnd.openxmlformats-officedocument.vmlDrawing\"", types);
    }

    [Fact]
    public async Task The_writer_writes_notes_beside_links()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync(["a", "b"]);
            sheet.AddHyperlink("A1", Hyperlink.ToUrl("https://example.com/"));
            Assert.True(sheet.AddNote("B1", new Note("From the writer") { Author = "Bot" }).IsSuccess(out _, out _));
            Assert.False(sheet.AddNote("B1", new Note("twice")).IsSuccess(out _, out _));
        });

        Assert.Empty(TestFiles.Validate(file));
        string rels = TestFiles.ReadPart(file, "xl/worksheets/_rels/sheet1.xml.rels");
        Assert.Contains("Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing\" Target=\"/xl/drawings/vmlDrawing1.vml\"", rels);
        Assert.Contains("Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments\" Target=\"/xl/comments1.xml\"", rels);
        Assert.Contains("<legacyDrawing r:id=\"rId3\" />", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Assert.Equal([new NoteInfo(new CellAddress(0, 1), "From the writer", "Bot")], opened.Sheets[0].Notes);
    }

    [Fact]
    public async Task Notes_are_added_to_those_a_file_has()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(sheet.AddNote("B2", new Note("First") { Author = "Ann" }).IsSuccess(out _, out _));
        using MemoryStream first = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];

        Assert.Equal(ResultStatus.Conflict, Status(again.AddNote("B2", new Note("Twice"))));
        Assert.True(again.AddNote("D4", new Note("Second") { Author = "Bo" }).IsSuccess(out _, out _));
        Assert.True(again.AddNote("E5", new Note("Third") { Author = "Ann" }).IsSuccess(out _, out _));
        using MemoryStream second = await SaveAsync(opened);

        Assert.Empty(TestFiles.Validate(second));
        string comments = TestFiles.ReadPart(second, "xl/comments1.xml");
        Assert.Contains("<authors><author>Ann</author><author>Bo</author></authors>", comments);
        Assert.Contains("<comment ref=\"E5\" authorId=\"0\"", comments);
        string vml = TestFiles.ReadPart(second, "xl/drawings/vmlDrawing1.vml");
        Assert.Contains("_x0000_s1025", vml);
        Assert.Contains("_x0000_s1026", vml);
        Assert.Contains("_x0000_s1027", vml);
        Assert.Single(System.Text.RegularExpressions.Regex.Matches(TestFiles.ReadPart(second, "xl/worksheets/sheet1.xml"), "<legacyDrawing"));
        Assert.True((await Workbook.OpenAsync(second)).IsSuccess(out Workbook? third));
        Assert.Equal(["B2:First:Ann", "D4:Second:Bo", "E5:Third:Ann"], third.Sheets[0].Notes.Select(note => note.Cell + ":" + note.Text + ":" + note.Author));
    }

    [Fact]
    public void Wrong_notes_throw()
    {
        Assert.Throws<ArgumentException>(() => new Note(new string('x', 32768)));
        Assert.Throws<ArgumentException>(() => new Note("x") { Author = new string('a', 256) });
        Assert.Throws<ArgumentNullException>(() => new Note(null!));
    }

    private static ResultStatus Status(Result result)
    {
        Assert.True(result.IsFailure(out _, out ResultStatus status));

        return status;
    }
}