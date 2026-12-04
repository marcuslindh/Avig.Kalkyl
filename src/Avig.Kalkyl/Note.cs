namespace Avig.Kalkyl;

/// <summary>
/// A note on a cell (Review, New Note; called a comment before Excel 365): a yellow box that shows
/// when the pointer is over the cell, or all the time when <see cref="Visible"/> is set. Added with
/// <see cref="Worksheet.AddNote(CellAddress, Note)"/> or <see cref="SheetWriter.AddNote(CellAddress, Note)"/>.
/// </summary>
public sealed record Note
{
    private readonly string? author;

    /// <summary>Creates a note.</summary>
    /// <param name="text">The text; line breaks are kept. At most 32 767 characters.</param>
    public Note(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        if (text.Length > 32767)
        {
            throw new ArgumentException("A note holds at most 32 767 characters.", nameof(text));
        }

        Text = text;
    }

    /// <summary>The text.</summary>
    public string Text { get; }

    /// <summary>Who wrote it, shown in Excel's status bar; null for no one.</summary>
    public string? Author
    {
        get => author;
        init
        {
            if (value is not null && value.Length > 255)
            {
                throw new ArgumentException("An author's name holds at most 255 characters.", nameof(Author));
            }

            author = value;
        }
    }

    /// <summary>The note is shown all the time, not only when the pointer is over the cell.</summary>
    public bool Visible { get; init; }
}

/// <summary>A note on a sheet: the cell, the text and the author (empty for none).</summary>
/// <param name="Cell">The cell.</param>
/// <param name="Text">The text.</param>
/// <param name="Author">The author, or empty.</param>
public sealed record NoteInfo(CellAddress Cell, string Text, string Author);