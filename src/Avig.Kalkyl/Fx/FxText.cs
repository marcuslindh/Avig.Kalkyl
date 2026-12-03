namespace Avig.Kalkyl;

/// <summary>A formula that gives text: <c>Fx.Left(...)</c>, <c>a &amp; b</c>, a string written in C#.</summary>
public sealed class FxText : FxValue
{
    /// <summary>The most characters of text Excel takes in a formula.</summary>
    public const int MaxLength = 255;

    internal FxText(string text, int precedence = FxPrecedence.Atom)
        : base(text, precedence)
    {
    }

    /// <summary>A text literal.</summary>
    /// <param name="text">The text, at most 255 characters.</param>
    public static implicit operator FxText(string text)
    {
        return Of(text);
    }

    /// <summary>A reference, whose cells give the text.</summary>
    /// <param name="reference">The reference.</param>
    public static implicit operator FxText(FxReference reference)
    {
        ArgumentNullException.ThrowIfNull(reference);

        return new FxText(reference.Text, reference.Precedence);
    }

    /// <summary>A value of any kind used as text, as Excel converts it.</summary>
    /// <param name="value">The value.</param>
    public static implicit operator FxText(FxAny value)
    {
        ArgumentNullException.ThrowIfNull(value);

        return new FxText(value.Text, value.Precedence);
    }

    /// <summary>A reference to a cell.</summary>
    /// <param name="cell">The cell.</param>
    public static implicit operator FxText(CellAddress cell)
    {
        return FxReference.To(cell);
    }

    /// <summary>A reference to a range.</summary>
    /// <param name="range">The range.</param>
    public static implicit operator FxText(CellRange range)
    {
        return FxReference.To(range);
    }

    internal static FxText Of(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        if (text.Length > MaxLength)
        {
            throw new ArgumentException($"Excel takes at most {MaxLength} characters of text in a formula; put longer text in a cell and refer to it.", nameof(text));
        }

        return new FxText("\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"");
    }
}
