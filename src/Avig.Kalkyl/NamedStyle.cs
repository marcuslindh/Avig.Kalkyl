namespace Avig.Kalkyl;

/// <summary>
/// A cell style with a name, as in Excel's Cell Styles gallery: one of Excel's own (Heading 1,
/// Good, Bad, Total …), which Excel shows under its own name in every language, or one of your
/// own. Give it to a cell with <see cref="Cell.Named(NamedStyle)"/> or <see cref="Style.NamedStyle"/>;
/// what the cell's <see cref="Style"/> sets besides wins over the named style's font, fill and number format.
/// </summary>
/// <example>
/// <code>
/// sheet["A1"] = Cell.Of("Budget 2026").Named(NamedStyle.Title);
/// sheet["B5"] = Cell.Of(1200).Named(NamedStyle.Good);
/// </code>
/// </example>
public sealed class NamedStyle : IEquatable<NamedStyle>
{
    private NamedStyle(string name, int builtinId, Style style)
    {
        Name = name;
        BuiltinId = builtinId;
        Style = style;
    }

    /// <summary>Creates a style of your own.</summary>
    /// <param name="name">The name Excel shows in the gallery, at most 255 characters.</param>
    /// <param name="style">What the style applies.</param>
    public NamedStyle(string name, Style style)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(style);

        if (name.Length > 255)
        {
            throw new ArgumentException($"A style name holds at most 255 characters; '{name[..20]}…' has {name.Length}.", nameof(name));
        }

        if (style.NamedStyle is not null)
        {
            throw new ArgumentException("A named style cannot itself be based on a named style.", nameof(style));
        }

        if (Builtins.Exists(builtin => string.Equals(builtin.Name, name, StringComparison.OrdinalIgnoreCase) == true))
        {
            throw new ArgumentException($"'{name}' is the name of one of Excel's own styles; use NamedStyle.{name.Replace(" ", string.Empty, StringComparison.Ordinal)}.", nameof(name));
        }

        Name = name;
        BuiltinId = -1;
        Style = style;
    }

    /// <summary>Normal: no formatting.</summary>
    public static NamedStyle Normal { get; } = new("Normal", 0, Style.Default);

    /// <summary>Title: large, in the theme's heading font and Text 2.</summary>
    public static NamedStyle Title { get; } = new("Title", 15, new Style { FontSize = 18, FontColor = ThemeColors.Text2 }) { UsesMajorFont = true };

    /// <summary>Heading 1: bold, 15 points, a thick Accent 1 line under.</summary>
    public static NamedStyle Heading1 { get; } = Heading("Heading 1", 16, 15, """<border><left/><right/><top/><bottom style="thick"><color theme="4"/></bottom><diagonal/></border>""");

    /// <summary>Heading 2: bold, 13 points, a thick light Accent 1 line under.</summary>
    public static NamedStyle Heading2 { get; } = Heading("Heading 2", 17, 13, """<border><left/><right/><top/><bottom style="thick"><color theme="4" tint="0.499984740745262"/></bottom><diagonal/></border>""");

    /// <summary>Heading 3: bold, a medium lighter Accent 1 line under.</summary>
    public static NamedStyle Heading3 { get; } = Heading("Heading 3", 18, null, """<border><left/><right/><top/><bottom style="medium"><color theme="4" tint="0.39997558519241921"/></bottom><diagonal/></border>""");

    /// <summary>Heading 4: bold, in Text 2.</summary>
    public static NamedStyle Heading4 { get; } = Heading("Heading 4", 19, null, null);

    /// <summary>Total: bold, a thin line over and a double line under, in Accent 1.</summary>
    public static NamedStyle Total { get; } = new("Total", 25, new Style { Bold = true, FontColor = ThemeColors.Text1 }) { BorderXml = """<border><left/><right/><top style="thin"><color theme="4"/></top><bottom style="double"><color theme="4"/></bottom><diagonal/></border>""" };

    /// <summary>Good: dark green on light green.</summary>
    public static NamedStyle Good { get; } = new("Good", 26, new Style { FontColor = "#006100", Background = "#C6EFCE" });

    /// <summary>Bad: dark red on light red.</summary>
    public static NamedStyle Bad { get; } = new("Bad", 27, new Style { FontColor = "#9C0006", Background = "#FFC7CE" });

    /// <summary>Neutral: dark yellow on light yellow.</summary>
    public static NamedStyle Neutral { get; } = new("Neutral", 28, new Style { FontColor = "#9C5700", Background = "#FFEB9C" });

    /// <summary>Input: blue on orange, a thin grey border.</summary>
    public static NamedStyle Input { get; } = new("Input", 20, new Style { FontColor = "#3F3F76", Background = "#FFCC99" }) { BorderXml = ThinBorder("7F7F7F") };

    /// <summary>Output: bold dark grey on light grey, a thin dark border.</summary>
    public static NamedStyle Output { get; } = new("Output", 21, new Style { Bold = true, FontColor = "#3F3F3F", Background = "#F2F2F2" }) { BorderXml = ThinBorder("3F3F3F") };

    /// <summary>Calculation: bold orange on light grey, a thin grey border.</summary>
    public static NamedStyle Calculation { get; } = new("Calculation", 22, new Style { Bold = true, FontColor = "#FA7D00", Background = "#F2F2F2" }) { BorderXml = ThinBorder("7F7F7F") };

    /// <summary>Check Cell: bold white on grey, a double border.</summary>
    public static NamedStyle CheckCell { get; } = new("Check Cell", 23, new Style { Bold = true, FontColor = ThemeColors.Background1, Background = "#A5A5A5" }) { BorderXml = """<border><left style="double"><color rgb="FF3F3F3F"/></left><right style="double"><color rgb="FF3F3F3F"/></right><top style="double"><color rgb="FF3F3F3F"/></top><bottom style="double"><color rgb="FF3F3F3F"/></bottom><diagonal/></border>""" };

    /// <summary>Linked Cell: orange, a double orange line under.</summary>
    public static NamedStyle LinkedCell { get; } = new("Linked Cell", 24, new Style { FontColor = "#FA7D00" }) { BorderXml = """<border><left/><right/><top/><bottom style="double"><color rgb="FFFF8001"/></bottom><diagonal/></border>""" };

    /// <summary>Note: light yellow, a thin grey border.</summary>
    public static NamedStyle Note { get; } = new("Note", 10, new Style { Background = "#FFFFCC" }) { BorderXml = ThinBorder("B2B2B2") };

    /// <summary>Warning Text: red.</summary>
    public static NamedStyle WarningText { get; } = new("Warning Text", 11, new Style { FontColor = "#FF0000" });

    /// <summary>Explanatory Text: grey italic.</summary>
    public static NamedStyle Explanatory { get; } = new("Explanatory Text", 53, new Style { Italic = true, FontColor = "#7F7F7F" });

    /// <summary>Percent: the number format 0%.</summary>
    public static NamedStyle Percent { get; } = new("Percent", 5, new Style { NumberFormat = "0%" });

    /// <summary>Accent 1: white on Accent 1.</summary>
    public static NamedStyle Accent1 { get; } = Accent(1);

    /// <summary>Accent 2: white on Accent 2.</summary>
    public static NamedStyle Accent2 { get; } = Accent(2);

    /// <summary>Accent 3: white on Accent 3.</summary>
    public static NamedStyle Accent3 { get; } = Accent(3);

    /// <summary>Accent 4: white on Accent 4.</summary>
    public static NamedStyle Accent4 { get; } = Accent(4);

    /// <summary>Accent 5: white on Accent 5.</summary>
    public static NamedStyle Accent5 { get; } = Accent(5);

    /// <summary>Accent 6: white on Accent 6.</summary>
    public static NamedStyle Accent6 { get; } = Accent(6);

    /// <summary>The name Excel's English version shows; others show their own name for Excel's styles.</summary>
    public string Name { get; }

    /// <summary>What the style applies, as far as <see cref="Kalkyl.Style"/> describes it (not the borders of Excel's own styles).</summary>
    public Style Style { get; }

    /// <summary>Whether this is one of Excel's own styles.</summary>
    public bool IsBuiltIn => BuiltinId >= 0;

    /// <summary>Excel's builtinId for its own styles; -1 for one of your own.</summary>
    internal int BuiltinId { get; }

    /// <summary>The fill as Excel writes it, for the tinted accent styles a Background cannot describe.</summary>
    internal string? FillXml { get; private init; }

    /// <summary>The border as Excel writes it.</summary>
    internal string? BorderXml { get; private init; }

    /// <summary>Whether the font is the theme's heading font (Title), not the body font.</summary>
    internal bool UsesMajorFont { get; private init; }

    /// <summary>Excel's own styles, in the order of their builtinId.</summary>
    internal static List<NamedStyle> Builtins => [.. BuiltinList.Value];

    private static readonly Lazy<NamedStyle[]> BuiltinList = new(() =>
    {
        List<NamedStyle> list = [Normal, Title, Heading1, Heading2, Heading3, Heading4, Total, Good, Bad, Neutral, Input, Output, Calculation, CheckCell, LinkedCell, Note, WarningText, Explanatory, Percent];

        for (int accent = 1; accent <= 6; accent++)
        {
            foreach (int percent in new[] { 100, 20, 40, 60 })
            {
                list.Add(Accent(accent, percent));
            }
        }

        return [.. list.OrderBy(style => style.BuiltinId)];
    });

    /// <summary>
    /// One of Excel's accent styles: <paramref name="percent"/> 100 is Accent N, white on the accent
    /// colour; 20, 40 and 60 are "20 % - Accent N" and so on, dark text on a lighter tint of it.
    /// </summary>
    /// <param name="accent">The accent, 1 to 6.</param>
    /// <param name="percent">100, 60, 40 or 20.</param>
    /// <returns>The style.</returns>
    public static NamedStyle Accent(int accent, int percent = 100)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(accent, 1);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(accent, 6);
        string theme = "accent" + accent.ToString(System.Globalization.CultureInfo.InvariantCulture);
        int first = 29 + (4 * (accent - 1));

        return percent switch
        {
            100 => new NamedStyle("Accent" + accent.ToString(System.Globalization.CultureInfo.InvariantCulture), first, new Style { FontColor = ThemeColors.Background1, Background = theme }),
            20 => Tinted(accent, percent, first + 1, "0.79998168889431442"),
            40 => Tinted(accent, percent, first + 2, "0.59999389629810485"),
            60 => Tinted(accent, percent, first + 3, "0.39997558519241921"),
            _ => throw new ArgumentOutOfRangeException(nameof(percent), percent, "Excel's accent styles are 100, 60, 40 and 20 percent."),
        };
    }

    /// <summary>The style a file's cellStyles entry names: one of Excel's by its builtinId, or one of the file's own by name.</summary>
    internal static NamedStyle FromFile(string name, int builtinId)
    {
        NamedStyle? builtin = BuiltinList.Value.FirstOrDefault(style => style.BuiltinId == builtinId);

        if (builtinId >= 0 && builtin is not null)
        {
            return builtin;
        }

        return new NamedStyle(name, -1, Style.Default) { FromOpenedFile = true };
    }

    /// <summary>For a style read from a file that the model knows only by name: it exists in that file alone.</summary>
    internal bool FromOpenedFile { get; private init; }

    /// <inheritdoc/>
    public bool Equals(NamedStyle? other)
    {
        if (other is null)
        {
            return false;
        }

        if (IsBuiltIn == true || other.IsBuiltIn == true)
        {
            return BuiltinId == other.BuiltinId;
        }

        return string.Equals(Name, other.Name, StringComparison.OrdinalIgnoreCase) == true && Style.Equals(other.Style) == true;
    }

    /// <inheritdoc/>
    public override bool Equals(object? obj)
    {
        return Equals(obj as NamedStyle);
    }

    /// <inheritdoc/>
    public override int GetHashCode()
    {
        if (IsBuiltIn == true)
        {
            return BuiltinId;
        }

        return StringComparer.OrdinalIgnoreCase.GetHashCode(Name);
    }

    /// <summary>The name.</summary>
    /// <returns>The name.</returns>
    public override string ToString()
    {
        return Name;
    }

    private static string ThinBorder(string color)
    {
        string side = " style=\"thin\"><color rgb=\"FF" + color + "\"/>";

        return "<border><left" + side + "</left><right" + side + "</right><top" + side + "</top><bottom" + side + "</bottom><diagonal/></border>";
    }

    private static NamedStyle Heading(string name, int builtinId, double? size, string? border)
    {
        return new NamedStyle(name, builtinId, new Style { Bold = true, FontSize = size, FontColor = ThemeColors.Text2 }) { BorderXml = border };
    }

    private static NamedStyle Tinted(int accent, int percent, int builtinId, string tint)
    {
        string number = accent.ToString(System.Globalization.CultureInfo.InvariantCulture);
        string index = (accent + 3).ToString(System.Globalization.CultureInfo.InvariantCulture);
        string fill = "<fill><patternFill patternType=\"solid\"><fgColor theme=\"" + index + "\" tint=\"" + tint + "\"/><bgColor indexed=\"65\"/></patternFill></fill>";

        return new NamedStyle(percent.ToString(System.Globalization.CultureInfo.InvariantCulture) + "% - Accent" + number, builtinId, Style.Default) { FillXml = fill };
    }
}
