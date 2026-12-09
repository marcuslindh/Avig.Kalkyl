namespace Avig.Kalkyl;

/// <summary>
/// A piece of the text in a cell, with its own font: what Excel keeps when part of a cell is made
/// bold or coloured. Every property left null or false takes the cell's own font.
/// </summary>
/// <param name="Text">The text of the piece.</param>
public sealed record RichTextRun(string Text)
{
    private readonly string? fontColor;

    /// <summary>Bold.</summary>
    public bool Bold { get; init; }

    /// <summary>Italic.</summary>
    public bool Italic { get; init; }

    /// <summary>Underlined once.</summary>
    public bool Underline { get; init; }

    /// <summary>Struck through.</summary>
    public bool Strikethrough { get; init; }

    /// <summary>Raised and smaller, as in m².</summary>
    public bool Superscript { get; init; }

    /// <summary>Lowered and smaller, as in H₂O.</summary>
    public bool Subscript { get; init; }

    /// <summary>The colour as <c>#RRGGBB</c> or a theme colour from <see cref="ThemeColors"/>, or null for the cell's. A tinted theme colour read from a file is null here, and kept as it was.</summary>
    public string? FontColor
    {
        get => fontColor;
        init => fontColor = Style.NormalizeColor(value, nameof(FontColor));
    }

    /// <summary>The size in points, or null for the cell's.</summary>
    public double? FontSize { get; init; }

    /// <summary>The font, or null for the cell's.</summary>
    public string? FontName { get; init; }

    /// <summary>
    /// The run's &lt;rPr&gt; as the file had it, and the run as it was read: written back as it was
    /// while the formatting is unchanged, so that what the model does not know (theme colours, the
    /// font family) is kept.
    /// </summary>
    internal (string Xml, RichTextRun Read)? Source { get; init; }

    /// <summary>Whether the formatting is what it was when read, so that <see cref="Source"/> can be written back.</summary>
    internal bool KeepsSource => Source is { } source && SameFormat(source.Read);

    /// <summary>Whether the run has any formatting of its own.</summary>
    internal bool HasFormat => Bold == true || Italic == true || Underline == true || Strikethrough == true || Superscript == true || Subscript == true || FontColor is not null || FontSize is not null || FontName is not null;

    private bool SameFormat(RichTextRun other)
    {
        return Bold == other.Bold && Italic == other.Italic && Underline == other.Underline && Strikethrough == other.Strikethrough && Superscript == other.Superscript && Subscript == other.Subscript
            && string.Equals(FontColor, other.FontColor, StringComparison.OrdinalIgnoreCase) == true && FontSize == other.FontSize && string.Equals(FontName, other.FontName, StringComparison.Ordinal) == true;
    }

    /// <summary>Equal when the text and the formatting are; where it came from does not count.</summary>
    /// <param name="other">The other run.</param>
    /// <returns>Whether they are equal.</returns>
    public bool Equals(RichTextRun? other)
    {
        return other is not null && string.Equals(Text, other.Text, StringComparison.Ordinal) == true && SameFormat(other);
    }

    /// <inheritdoc/>
    public override int GetHashCode()
    {
        return HashCode.Combine(Text, Bold, Italic, FontColor?.ToUpperInvariant(), FontSize, FontName);
    }
}

/// <summary>
/// Text with more than one font in one cell: <c>Cell.FromRichText(new RichText(new RichTextRun("Total: "), new RichTextRun("42") { Bold = true }))</c>.
/// The cell's value is the whole text, so formulas and readers that know nothing of the formatting
/// see ordinary text.
/// </summary>
public sealed class RichText : IEquatable<RichText>
{
    /// <summary>The longest text a cell takes in Excel.</summary>
    private const int MaxLength = 32_767;

    /// <summary>Creates rich text from its pieces.</summary>
    /// <param name="runs">The pieces, in order. At least one.</param>
    public RichText(params IEnumerable<RichTextRun> runs)
    {
        ArgumentNullException.ThrowIfNull(runs);
        List<RichTextRun> list = [.. runs];

        if (list.Count == 0)
        {
            throw new ArgumentException("Rich text needs at least one run.", nameof(runs));
        }

        foreach (RichTextRun run in list)
        {
            ArgumentNullException.ThrowIfNull(run, nameof(runs));
            ArgumentNullException.ThrowIfNull(run.Text, nameof(runs));

            if (run.Superscript == true && run.Subscript == true)
            {
                throw new ArgumentException($"The run '{run.Text}' is both superscript and subscript; Excel takes one.", nameof(runs));
            }

            if (run.FontSize is double size && (double.IsFinite(size) == false || size < 1 || size > 409))
            {
                throw new ArgumentOutOfRangeException(nameof(runs), size, "Excel takes font sizes from 1 to 409 points.");
            }
        }

        Runs = list;
        Text = string.Concat(list.Select(run => run.Text));

        if (Text.Length > MaxLength)
        {
            throw new ArgumentException($"The text is {Text.Length} characters, and a cell takes at most {MaxLength}.", nameof(runs));
        }
    }

    /// <summary>The pieces, in order.</summary>
    public IReadOnlyList<RichTextRun> Runs { get; }

    /// <summary>The whole text, the pieces put together.</summary>
    public string Text { get; }

    /// <inheritdoc/>
    public bool Equals(RichText? other)
    {
        return other is not null && Runs.SequenceEqual(other.Runs);
    }

    /// <inheritdoc/>
    public override bool Equals(object? obj)
    {
        return Equals(obj as RichText);
    }

    /// <inheritdoc/>
    public override int GetHashCode()
    {
        return Text.GetHashCode(StringComparison.Ordinal);
    }

    /// <summary>The whole text.</summary>
    /// <returns>The text.</returns>
    public override string ToString()
    {
        return Text;
    }
}
