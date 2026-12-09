using System.Globalization;

namespace Avig.Kalkyl;

/// <summary>Horizontal alignment of a cell's content.</summary>
public enum HorizontalAlignment
{
    /// <summary>Excel's default: text to the left, numbers to the right.</summary>
    General,

    /// <summary>Aligned to the left edge.</summary>
    Left,

    /// <summary>Centred.</summary>
    Center,

    /// <summary>Aligned to the right edge.</summary>
    Right,

    /// <summary>Spread over the full width.</summary>
    Justify,
}

/// <summary>Vertical alignment of a cell's content.</summary>
public enum VerticalAlignment
{
    /// <summary>Excel's default.</summary>
    Bottom,

    /// <summary>Centred.</summary>
    Center,

    /// <summary>Aligned to the top edge.</summary>
    Top,
}

/// <summary>
/// How a cell looks. Immutable and compared by value: two cells with equal styles share one
/// entry in the file, so styling every cell separately never runs into Excel's limit of about
/// 64 000 styles.
/// </summary>
public sealed record Style
{
    private readonly string? fontColor;
    private readonly string? background;
    private readonly double? fontSize;
    private readonly NamedStyle? namedStyle;
    private readonly string? patternColor;
    private readonly int indent;
    private readonly int textRotation;

    /// <summary>The style of an unstyled cell.</summary>
    public static Style Default { get; } = new();

    /// <summary>Bold text.</summary>
    public bool Bold { get; init; }

    /// <summary>Italic text.</summary>
    public bool Italic { get; init; }

    /// <summary>Underlined text.</summary>
    public bool Underline { get; init; }

    /// <summary>Underlined twice; wins over <see cref="Underline"/>.</summary>
    public bool DoubleUnderline { get; init; }

    /// <summary>Struck-through text.</summary>
    public bool Strikethrough { get; init; }

    /// <summary>The cell's border, or null for none.</summary>
    public CellBorder? Border { get; init; }

    /// <summary>The fill's pattern; with anything but <see cref="CellPattern.Solid"/>, <see cref="Background"/> is the colour behind the pattern.</summary>
    public CellPattern Pattern { get; init; }

    /// <summary>The colour of the pattern's lines and dots, or null for automatic (black).</summary>
    public string? PatternColor
    {
        get => patternColor;
        init => patternColor = NormalizeColor(value, nameof(PatternColor));
    }

    /// <summary>How far the content is indented from the left, in steps of Excel's indent (0 to 250); the text is aligned left, as in Excel.</summary>
    public int Indent
    {
        get => indent;
        init
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value, nameof(Indent));
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 250, nameof(Indent));
            indent = value;
        }
    }

    /// <summary>The angle of the text in degrees, from -90 (down) to 90 (up); 0 for level.</summary>
    public int TextRotation
    {
        get => textRotation;
        init
        {
            ArgumentOutOfRangeException.ThrowIfLessThan(value, -90, nameof(TextRotation));
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 90, nameof(TextRotation));
            textRotation = value;
        }
    }

    /// <summary>The letters stacked one under the other (Excel's vertical text); wins over <see cref="TextRotation"/>.</summary>
    public bool VerticalText { get; init; }

    /// <summary>The text is made smaller to fit the column.</summary>
    public bool ShrinkToFit { get; init; }

    /// <summary>
    /// The cell shows a checkbox (Excel 365's Insert, Checkbox): ticked for TRUE, empty for FALSE or
    /// an empty cell, and a click changes the value. Older Excel shows the value.
    /// </summary>
    public bool Checkbox { get; init; }

    /// <summary>Text colour as <c>#RRGGBB</c> or a theme colour from <see cref="ThemeColors"/>, or null for automatic.</summary>
    public string? FontColor
    {
        get => fontColor;
        init => fontColor = NormalizeColor(value, nameof(FontColor));
    }

    /// <summary>Font size in points, or null for the default (11).</summary>
    public double? FontSize
    {
        get => fontSize;
        init
        {
            if (value is not null && (value < 1 || value > 409))
            {
                throw new ArgumentOutOfRangeException(nameof(FontSize), value, "Excel font sizes go from 1 to 409 points.");
            }

            fontSize = value;
        }
    }

    /// <summary>Font name, or null for the default (Calibri).</summary>
    public string? FontName { get; init; }

    /// <summary>Fill colour as <c>#RRGGBB</c> or a theme colour from <see cref="ThemeColors"/>, or null for no fill.</summary>
    public string? Background
    {
        get => background;
        init => background = NormalizeColor(value, nameof(Background));
    }

    /// <summary>
    /// Number format code such as <c>0.00</c>, <c># ##0</c> or <c>yyyy-mm-dd</c>, or null for
    /// General. Dates written without a format get <c>yyyy-mm-dd</c>, or
    /// <c>yyyy-mm-dd hh:mm:ss</c> when they have a time of day.
    /// </summary>
    public string? NumberFormat { get; init; }

    /// <summary>Horizontal alignment.</summary>
    public HorizontalAlignment Horizontal { get; init; }

    /// <summary>Vertical alignment.</summary>
    public VerticalAlignment Vertical { get; init; }

    /// <summary>Wrap long text onto several lines.</summary>
    public bool WrapText { get; init; }

    /// <summary>The cell can be changed when the sheet is protected (Excel's Locked unticked). Cells are locked unless set.</summary>
    public bool Unlocked { get; init; }

    /// <summary>The cell's formula is not shown in the formula bar when the sheet is protected (Excel's Hidden).</summary>
    public bool HideFormula { get; init; }

    /// <summary>
    /// A cell style with a name, from Excel's Cell Styles gallery or your own; null for Normal. What
    /// this style sets besides (a font property, a fill, a number format) wins over the named style's.
    /// </summary>
    public NamedStyle? NamedStyle
    {
        get => namedStyle;
        init
        {
            namedStyle = value;

            if (value is not null && value.Equals(Kalkyl.NamedStyle.Normal) == true)
            {
                namedStyle = null;
            }
        }
    }

    /// <summary>True when the style is the same as <see cref="Default"/>.</summary>
    public bool IsDefault => Equals(Default);

    /// <summary>A colour as #RRGGBB in capitals, or a theme colour's canonical name; ArgumentException for anything else.</summary>
    internal static string? NormalizeColor(string? value, string name)
    {
        string? normalized = null;

        if (value is not null && ThemeColors.TryNormalize(value, out string theme) == true)
        {
            normalized = theme;
        }
        else if (value is not null)
        {
            normalized = NormalizeHex(value, name);
        }

        return normalized;
    }

    /// <summary>A colour as #RRGGBB, for the places a theme colour cannot go (charts, colour scales); ArgumentException otherwise.</summary>
    internal static string NormalizeHexColor(string value, string name)
    {
        if (ThemeColors.TryNormalize(value, out _) == true)
        {
            throw new ArgumentException($"'{value}' is a theme colour, which cannot be used here. Expected #RRGGBB.", name);
        }

        return NormalizeHex(value, name);
    }

    private static string NormalizeHex(string value, string name)
    {
        string hex = value;

        if (hex.StartsWith('#') == true)
        {
            hex = hex[1..];
        }

        if (hex.Length != 6 || int.TryParse(hex, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _) == false)
        {
            throw new ArgumentException($"'{value}' is not a colour. Expected #RRGGBB.", name);
        }

        return "#" + hex.ToUpperInvariant();
    }
}
