namespace Avig.Kalkyl.Features;

/// <summary>Threaded comments.</summary>
public sealed class CommentsSample : FeatureSample
{
    public override string Folder => "33-comments";

    public override string Title => "Comments";

    public override string Description => """
        `AddComment` adds a threaded comment, Excel 365's Review, New Comment, with replies. Excel shows a purple
        marker in the cell and the thread beside it. `Comments` lists the threads of a sheet, the file's own and
        those added; a cell has one comment or one note.
        """;

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet report = SampleData.Check(book.AddSheet("Report"));
        report["A5"] = "March";
        report["B5"] = 12_400;

        Comment thread = new("Ada Lindqvist", "Does this include the March invoices?")
        {
            Replies = [new CommentReply("Bo Ek", "Yes, all of them."), new CommentReply("Ada Lindqvist", "Thanks!")],
        };

        if (report.AddComment("B5", thread).IsFailure(out string? error, out _) == true)
        {
            Console.WriteLine(error);                       // the cell already has a comment or a note

            return;
        }

        foreach (CommentInfo comment in report.Comments)
        {
            Console.WriteLine($"{comment.Cell}: {comment.Comment.Author} – {comment.Comment.Text} ({comment.Comment.Replies.Count} replies)");
        }

        await book.SaveAsync("report.xlsx");
        #endregion
    }
}
