namespace Avig.Kalkyl;

/// <summary>
/// A comment in Excel 365's sense (Review, New Comment): a thread that people reply to, as
/// opposed to a <see cref="Note"/>. Excel older than 365 shows it as a note with the whole thread
/// in its text. Add it with <see cref="Worksheet.AddComment(CellAddress, Comment)"/> or
/// <see cref="SheetWriter.AddComment(CellAddress, Comment)"/>.
/// </summary>
public sealed record Comment
{
    /// <summary>Starts a thread.</summary>
    /// <param name="author">Who wrote it, as Excel shows the name.</param>
    /// <param name="text">What it says.</param>
    public Comment(string author, string text)
    {
        Author = CommentReply.CheckAuthor(author);
        Text = CommentReply.CheckText(text);
    }

    /// <summary>Who wrote it.</summary>
    public string Author { get; }

    /// <summary>What it says.</summary>
    public string Text { get; }

    /// <summary>When it was written, in local time; the time of saving when not set.</summary>
    public DateTime? Date { get; init; }

    /// <summary>The thread is resolved (Resolve thread in Excel).</summary>
    public bool Done { get; init; }

    /// <summary>The replies, oldest first.</summary>
    public IReadOnlyList<CommentReply> Replies { get; init; } = [];
}

/// <summary>A reply in a <see cref="Comment"/> thread.</summary>
public sealed record CommentReply
{
    /// <summary>Creates a reply.</summary>
    /// <param name="author">Who wrote it.</param>
    /// <param name="text">What it says.</param>
    public CommentReply(string author, string text)
    {
        Author = CheckAuthor(author);
        Text = CheckText(text);
    }

    /// <summary>Who wrote it.</summary>
    public string Author { get; }

    /// <summary>What it says.</summary>
    public string Text { get; }

    /// <summary>When it was written, in local time; the time of saving when not set.</summary>
    public DateTime? Date { get; init; }

    internal static string CheckAuthor(string author)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(author);

        if (author.Length > 255)
        {
            throw new ArgumentException("An author's name holds at most 255 characters.", nameof(author));
        }

        return author;
    }

    internal static string CheckText(string text)
    {
        ArgumentException.ThrowIfNullOrEmpty(text);

        if (text.Length > CellValue.MaxTextLength)
        {
            throw new ArgumentException($"A comment holds at most {CellValue.MaxTextLength:N0} characters.", nameof(text));
        }

        return text;
    }
}

/// <summary>A comment thread on a sheet, from <see cref="Worksheet.Comments"/>.</summary>
/// <param name="Cell">The cell it is on.</param>
/// <param name="Comment">The thread.</param>
public sealed record CommentInfo(CellAddress Cell, Comment Comment);
