namespace Avig.Kalkyl;

/// <summary>
/// A workbook's theme: the twelve colours that <see cref="ThemeColors"/> names and the two fonts,
/// as on Excel's Page Layout, Themes. <see cref="Workbook.Theme"/> gives an opened file's theme and
/// takes a new one; cells in theme colours and the built-in <see cref="NamedStyle"/>s follow it.
/// </summary>
public sealed record Theme
{
    private readonly string dark1 = "#000000";
    private readonly string light1 = "#FFFFFF";
    private readonly string dark2 = "#44546A";
    private readonly string light2 = "#E7E6E6";
    private readonly string accent1 = "#4472C4";
    private readonly string accent2 = "#ED7D31";
    private readonly string accent3 = "#A5A5A5";
    private readonly string accent4 = "#FFC000";
    private readonly string accent5 = "#5B9BD5";
    private readonly string accent6 = "#70AD47";
    private readonly string hyperlink = "#0563C1";
    private readonly string followedHyperlink = "#954F72";
    private readonly string majorFont = "Calibri Light";
    private readonly string minorFont = "Calibri";

    /// <summary>Office 2013–2022: Calibri, and the blue, orange, grey and gold accents. The fonts the package writes without a theme.</summary>
    public static Theme Office { get; } = new();

    /// <summary>Office 2023 and later, Excel 365's default: Aptos, and the darker accents.</summary>
    public static Theme Office2023 { get; } = new()
    {
        Name = "Office 2023",
        Dark2 = "#0E2841",
        Light2 = "#E8E8E8",
        Accent1 = "#156082",
        Accent2 = "#E97132",
        Accent3 = "#196B24",
        Accent4 = "#0F9ED5",
        Accent5 = "#A02B93",
        Accent6 = "#4EA72E",
        Hyperlink = "#467886",
        FollowedHyperlink = "#96607D",
        MajorFont = "Aptos Display",
        MinorFont = "Aptos Narrow",
    };

    /// <summary>The theme's name, as Excel shows it.</summary>
    public string Name { get; init; } = "Office";

    /// <summary>Text 1 (dk1).</summary>
    public string Dark1 { get => dark1; init => dark1 = Color(value, nameof(Dark1)); }

    /// <summary>Background 1 (lt1).</summary>
    public string Light1 { get => light1; init => light1 = Color(value, nameof(Light1)); }

    /// <summary>Text 2 (dk2).</summary>
    public string Dark2 { get => dark2; init => dark2 = Color(value, nameof(Dark2)); }

    /// <summary>Background 2 (lt2).</summary>
    public string Light2 { get => light2; init => light2 = Color(value, nameof(Light2)); }

    /// <summary>Accent 1.</summary>
    public string Accent1 { get => accent1; init => accent1 = Color(value, nameof(Accent1)); }

    /// <summary>Accent 2.</summary>
    public string Accent2 { get => accent2; init => accent2 = Color(value, nameof(Accent2)); }

    /// <summary>Accent 3.</summary>
    public string Accent3 { get => accent3; init => accent3 = Color(value, nameof(Accent3)); }

    /// <summary>Accent 4.</summary>
    public string Accent4 { get => accent4; init => accent4 = Color(value, nameof(Accent4)); }

    /// <summary>Accent 5.</summary>
    public string Accent5 { get => accent5; init => accent5 = Color(value, nameof(Accent5)); }

    /// <summary>Accent 6.</summary>
    public string Accent6 { get => accent6; init => accent6 = Color(value, nameof(Accent6)); }

    /// <summary>The colour of links.</summary>
    public string Hyperlink { get => hyperlink; init => hyperlink = Color(value, nameof(Hyperlink)); }

    /// <summary>The colour of links that have been followed.</summary>
    public string FollowedHyperlink { get => followedHyperlink; init => followedHyperlink = Color(value, nameof(FollowedHyperlink)); }

    /// <summary>The font of headings (Excel's Rubrik and Title styles).</summary>
    public string MajorFont { get => majorFont; init => majorFont = FontName(value, nameof(MajorFont)); }

    /// <summary>The font of body text, the workbook's default font.</summary>
    public string MinorFont { get => minorFont; init => minorFont = FontName(value, nameof(MinorFont)); }

    /// <summary>The <c>#RRGGBB</c> a theme colour has in this theme, for a name from <see cref="ThemeColors"/>.</summary>
    /// <param name="themeColor">The name, for example <see cref="ThemeColors.Accent1"/>.</param>
    /// <returns>The colour.</returns>
    public string ColorOf(string themeColor)
    {
        ArgumentNullException.ThrowIfNull(themeColor);

        if (ThemeColors.TryNormalize(themeColor, out string name) == false)
        {
            throw new ArgumentException($"'{themeColor}' is not a theme colour. Expected one of {string.Join(", ", ThemeColors.Names)}.", nameof(themeColor));
        }

        return Colors[ThemeColors.IndexOf(name)];
    }

    /// <summary>The colours in the order of the theme index a file stores (background1, text1, background2, text2, accents, links).</summary>
    internal string[] Colors => [Light1, Dark1, Light2, Dark2, Accent1, Accent2, Accent3, Accent4, Accent5, Accent6, Hyperlink, FollowedHyperlink];

    private static string Color(string value, string name)
    {
        ArgumentNullException.ThrowIfNull(value, name);

        return Style.NormalizeHexColor(value, name);
    }

    private static string FontName(string value, string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(value, name);

        if (value.Length > 31)
        {
            throw new ArgumentException($"A font name holds at most 31 characters in Excel; '{value}' has {value.Length}.", name);
        }

        return value;
    }
}
