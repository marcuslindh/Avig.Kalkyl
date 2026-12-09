namespace Avig.Kalkyl;

/// <summary>The kind of a cell's border line, as on Excel's Format Cells, Border.</summary>
public enum BorderStyle
{
    /// <summary>No line.</summary>
    None,

    /// <summary>A thin line, Excel's default.</summary>
    Thin,

    /// <summary>A medium line.</summary>
    Medium,

    /// <summary>A thick line.</summary>
    Thick,

    /// <summary>A double line (Excel's double).</summary>
    DoubleLine,

    /// <summary>The thinnest line.</summary>
    Hair,

    /// <summary>Dots.</summary>
    Dotted,

    /// <summary>Dashes.</summary>
    Dashed,

    /// <summary>Medium dashes.</summary>
    MediumDashed,

    /// <summary>Dash, dot.</summary>
    DashDot,

    /// <summary>Medium dash, dot.</summary>
    MediumDashDot,

    /// <summary>Dash, dot, dot.</summary>
    DashDotDot,

    /// <summary>Medium dash, dot, dot.</summary>
    MediumDashDotDot,

    /// <summary>Slanted dash, dot.</summary>
    SlantDashDot,
}

/// <summary>One side of a cell's border: the kind of line and its colour.</summary>
public sealed record BorderLine
{
    private readonly string? color;

    /// <summary>A line.</summary>
    /// <param name="style">The kind of line.</param>
    /// <param name="color">The colour as <c>#RRGGBB</c> or a theme colour; null for automatic (black).</param>
    public BorderLine(BorderStyle style, string? color = null)
    {
        if (Enum.IsDefined(style) == false)
        {
            throw new ArgumentOutOfRangeException(nameof(style), style, "Not a border style.");
        }

        Style = style;
        this.color = Kalkyl.Style.NormalizeColor(color, nameof(color));
    }

    /// <summary>The kind of line.</summary>
    public BorderStyle Style { get; }

    /// <summary>The colour, or null for automatic.</summary>
    public string? Color => color;
}

/// <summary>
/// A cell's border: a line on each side and a diagonal, as on Excel's Format Cells, Border.
/// <c>new Style { Border = CellBorder.All(BorderStyle.Thin) }</c>.
/// </summary>
public sealed record CellBorder
{
    /// <summary>The left side, or null for none.</summary>
    public BorderLine? Left { get; init; }

    /// <summary>The right side, or null for none.</summary>
    public BorderLine? Right { get; init; }

    /// <summary>The top, or null for none.</summary>
    public BorderLine? Top { get; init; }

    /// <summary>The bottom, or null for none.</summary>
    public BorderLine? Bottom { get; init; }

    /// <summary>The diagonal line; <see cref="DiagonalUp"/> and <see cref="DiagonalDown"/> say which way.</summary>
    public BorderLine? Diagonal { get; init; }

    /// <summary>The diagonal goes from the bottom left to the top right.</summary>
    public bool DiagonalUp { get; init; }

    /// <summary>The diagonal goes from the top left to the bottom right.</summary>
    public bool DiagonalDown { get; init; }

    /// <summary>The same line on all four sides.</summary>
    /// <param name="style">The kind of line.</param>
    /// <param name="color">The colour, or null for automatic.</param>
    /// <returns>The border.</returns>
    public static CellBorder All(BorderStyle style, string? color = null)
    {
        BorderLine line = new(style, color);

        return new CellBorder { Left = line, Right = line, Top = line, Bottom = line };
    }

    /// <summary>A line under the cell only.</summary>
    /// <param name="style">The kind of line.</param>
    /// <param name="color">The colour, or null for automatic.</param>
    /// <returns>The border.</returns>
    public static CellBorder Under(BorderStyle style, string? color = null)
    {
        return new CellBorder { Bottom = new BorderLine(style, color) };
    }

    /// <summary>Whether no side has a line.</summary>
    internal bool IsEmpty => IsNone(Left) && IsNone(Right) && IsNone(Top) && IsNone(Bottom) && IsNone(Diagonal);

    private static bool IsNone(BorderLine? line)
    {
        return line is null || line.Style == BorderStyle.None;
    }
}

/// <summary>The pattern of a cell's fill, as on Excel's Format Cells, Fill, Pattern Style.</summary>
public enum CellPattern
{
    /// <summary>A solid fill in <see cref="Style.Background"/>; the default.</summary>
    Solid,

    /// <summary>75 % grey.</summary>
    DarkGray,

    /// <summary>50 % grey.</summary>
    MediumGray,

    /// <summary>25 % grey.</summary>
    LightGray,

    /// <summary>12.5 % grey.</summary>
    Gray125,

    /// <summary>6.25 % grey.</summary>
    Gray0625,

    /// <summary>Thick horizontal stripes.</summary>
    DarkHorizontal,

    /// <summary>Thick vertical stripes.</summary>
    DarkVertical,

    /// <summary>Thick reverse diagonal stripes.</summary>
    DarkDown,

    /// <summary>Thick diagonal stripes.</summary>
    DarkUp,

    /// <summary>Thick grid.</summary>
    DarkGrid,

    /// <summary>Thick diagonal crosshatch.</summary>
    DarkTrellis,

    /// <summary>Thin horizontal stripes.</summary>
    LightHorizontal,

    /// <summary>Thin vertical stripes.</summary>
    LightVertical,

    /// <summary>Thin reverse diagonal stripes.</summary>
    LightDown,

    /// <summary>Thin diagonal stripes.</summary>
    LightUp,

    /// <summary>Thin grid.</summary>
    LightGrid,

    /// <summary>Thin diagonal crosshatch.</summary>
    LightTrellis,
}
