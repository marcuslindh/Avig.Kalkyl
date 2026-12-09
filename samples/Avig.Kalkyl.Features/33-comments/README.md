# Comments

`AddComment` adds a threaded comment, Excel 365's Review, New Comment, with replies. Excel shows a purple
marker in the cell and the thread beside it. `Comments` lists the threads of a sheet, the file's own and
those added; a cell has one comment or one note.

## Code

```csharp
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
```

## Result

The console:

```text
B5: Ada Lindqvist – Does this include the March invoices? (2 replies)
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 33-comments
```

The files are written to `artifacts/features/33-comments`. [All samples](../README.md)
