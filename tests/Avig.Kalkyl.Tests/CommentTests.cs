using System.IO.Compression;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Excel 365's comment threads. The parts are what Excel 365 wrote via COM for a thread with a reply
/// (AddCommentThreaded, AddReply): a threadedComments part, a person list, and a note per thread whose
/// author is tc={id}. Excel opened the files written here without repair and read the threads, the
/// replies in order, the authors and the resolved state back.
/// </summary>
public class CommentTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private static Worksheet Sheet(out Workbook book)
    {
        book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 1;

        return sheet;
    }

    private static Comment Thread()
    {
        return new Comment("Ada Reviewer", "Check this total")
        {
            Date = new DateTime(2026, 12, 4, 10, 0, 0, DateTimeKind.Unspecified),
            Replies = [new CommentReply("Bo Writer", "Fixed") { Date = new DateTime(2026, 12, 4, 11, 0, 0, DateTimeKind.Unspecified) }],
        };
    }

    [Fact]
    public async Task A_thread_is_written_as_Excel_writes_it()
    {
        Worksheet sheet = Sheet(out Workbook book);

        Result added = sheet.AddComment("B2", Thread());
        using MemoryStream file = await SaveAsync(book);

        Assert.True(added.IsSuccess(out _, out _));
        string threads = TestFiles.ReadPart(file, "xl/threadedComments/threadedComment1.xml");
        Assert.Matches("<ThreadedComments xmlns:x=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns=\"http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments\"><threadedComment ref=\"B2\" dT=\"2026-12-04T10:00:00.00\" personId=\"\\{[0-9A-F-]{36}\\}\" id=\"(\\{[0-9A-F-]{36}\\})\"><text>Check this total</text></threadedComment><threadedComment ref=\"B2\" dT=\"2026-12-04T11:00:00.00\" personId=\"\\{[0-9A-F-]{36}\\}\" id=\"\\{[0-9A-F-]{36}\\}\" parentId=\"\\1\"><text>Fixed</text></threadedComment></ThreadedComments>", threads);
        string persons = TestFiles.ReadPart(file, "xl/persons/person1.xml");
        Assert.Contains("displayName=\"Ada Reviewer\"", persons);
        Assert.Contains("displayName=\"Bo Writer\"", persons);
        Assert.Contains("providerId=\"None\"", persons);
        string comments = TestFiles.ReadPart(file, "xl/comments1.xml");
        Assert.Contains("<author>tc={", comments);
        Assert.Contains("[Threaded comment]", comments);
        Assert.Contains("Comment:\n    Check this total\nReply:\n    Fixed", comments);
        Assert.Contains("relationships/threadedComment", TestFiles.ReadPart(file, "xl/worksheets/_rels/sheet1.xml.rels"));
        Assert.Contains("relationships/person", TestFiles.ReadPart(file, "xl/_rels/workbook.xml.rels"));
        string types = TestFiles.ReadPart(file, "[Content_Types].xml");
        Assert.Contains("application/vnd.ms-excel.threadedcomments+xml", types);
        Assert.Contains("application/vnd.ms-excel.person+xml", types);
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task The_streaming_writer_writes_threads()
    {
        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            Assert.True(sheet.AddComment("A1", Thread()).IsSuccess(out _, out _));
            Assert.Equal(ResultStatus.Conflict, sheet.AddNote("A1", new Note("clash")).Status);
            await sheet.WriteRowAsync([1]);
        });

        Assert.Contains("<text>Fixed</text>", TestFiles.ReadPart(file, "xl/threadedComments/threadedComment1.xml"));
        Assert.Contains("displayName=\"Bo Writer\"", TestFiles.ReadPart(file, "xl/persons/person.xml"));
        Assert.Contains("persons/person.xml", TestFiles.ReadPart(file, "xl/_rels/workbook.xml.rels"));
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task Threads_are_read_back_and_their_notes_are_not_notes()
    {
        Worksheet sheet = Sheet(out Workbook book);
        Assert.True(sheet.AddComment("B2", Thread()).IsSuccess(out _, out _));
        Assert.True(sheet.AddComment("C3", new Comment("Bo Writer", "Done here") { Done = true }).IsSuccess(out _, out _));
        Assert.True(sheet.AddNote("D4", new Note("A plain note")).IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(book);

        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];

        CommentInfo first = again.Comments[0];
        Assert.Equal(new CellAddress(1, 1), first.Cell);
        Assert.Equal("Ada Reviewer", first.Comment.Author);
        Assert.Equal("Check this total", first.Comment.Text);
        Assert.Equal(new DateTime(2026, 12, 4, 10, 0, 0, DateTimeKind.Unspecified), first.Comment.Date);
        CommentReply reply = Assert.Single(first.Comment.Replies);
        Assert.Equal("Bo Writer: Fixed", reply.Author + ": " + reply.Text);
        Assert.True(again.Comments[1].Comment.Done);
        Assert.Equal("A plain note", Assert.Single(again.Notes).Text);
        Assert.Equal(ResultStatus.Conflict, again.AddNote("B2", new Note("clash")).Status);
        Assert.Equal(ResultStatus.Conflict, again.AddComment("D4", new Comment("X", "clash")).Status);
    }

    [Fact]
    public async Task New_threads_go_into_the_files_own_parts_and_move_with_their_rows()
    {
        Worksheet sheet = Sheet(out Workbook book);
        Assert.True(sheet.AddComment("B2", Thread()).IsSuccess(out _, out _));
        using MemoryStream saved = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));
        Worksheet again = opened.Sheets[0];

        Assert.True(again.AddComment("E5", new Comment("Cy Newcomer", "New thread")).IsSuccess(out _, out _));
        Assert.True(again.InsertRows(0).IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(opened);

        using ZipArchive archive = new(file, ZipArchiveMode.Read, true);
        Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("xl/threadedComments/", StringComparison.Ordinal));
        Assert.Single(archive.Entries, entry => entry.FullName.StartsWith("xl/persons/", StringComparison.Ordinal));
        string threads = TestFiles.ReadPart(file, "xl/threadedComments/threadedComment1.xml");
        Assert.Contains("ref=\"B3\"", threads);
        Assert.Contains("ref=\"E6\"", threads);
        Assert.DoesNotContain("ref=\"B2\"", threads);
        Assert.Contains("displayName=\"Cy Newcomer\"", TestFiles.ReadPart(file, "xl/persons/person1.xml"));
        Assert.Contains("ref=\"B3\"", TestFiles.ReadPart(file, "xl/comments1.xml"));
        Assert.Equal([new CellAddress(2, 1), new CellAddress(5, 4)], again.Comments.Select(comment => comment.Cell));
        Assert.Empty(TestFiles.Validate(file));
    }

    [Fact]
    public async Task A_copied_sheet_takes_its_threads_along()
    {
        Worksheet sheet = Sheet(out Workbook book);
        Assert.True(sheet.AddComment("B2", Thread()).IsSuccess(out _, out _));
        using MemoryStream saved = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? opened));

        Assert.True(opened.CopySheet(opened.Sheets[0], "Copy").IsSuccess(out Worksheet? copy));
        using MemoryStream file = await SaveAsync(opened);

        Assert.Equal("Check this total", Assert.Single(copy.Comments).Comment.Text);
        Assert.Contains("<text>Fixed</text>", TestFiles.ReadPart(file, "xl/threadedComments/threadedComment2.xml"));
        Assert.Empty(TestFiles.Validate(file));
        Assert.Throws<ArgumentException>(() => new Comment(" ", "text"));
        Assert.Throws<ArgumentException>(() => new CommentReply("A", string.Empty));
    }
}
