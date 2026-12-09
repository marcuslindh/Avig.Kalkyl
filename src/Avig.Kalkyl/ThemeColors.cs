using System.Xml;

namespace Avig.Kalkyl;

/// <summary>
/// The colours of the workbook's theme, by the names a <see cref="Style"/> takes in place of
/// <c>#RRGGBB</c>: <c>new Style { FontColor = ThemeColors.Accent1 }</c>. A cell in a theme colour
/// changes with the theme, as in Excel; <see cref="Theme"/> gives the colour each name has now.
/// </summary>
public static class ThemeColors
{
    /// <summary>Background 1, white in Excel's themes.</summary>
    public const string Background1 = "background1";

    /// <summary>Text 1, black in Excel's themes.</summary>
    public const string Text1 = "text1";

    /// <summary>Background 2.</summary>
    public const string Background2 = "background2";

    /// <summary>Text 2.</summary>
    public const string Text2 = "text2";

    /// <summary>Accent 1.</summary>
    public const string Accent1 = "accent1";

    /// <summary>Accent 2.</summary>
    public const string Accent2 = "accent2";

    /// <summary>Accent 3.</summary>
    public const string Accent3 = "accent3";

    /// <summary>Accent 4.</summary>
    public const string Accent4 = "accent4";

    /// <summary>Accent 5.</summary>
    public const string Accent5 = "accent5";

    /// <summary>Accent 6.</summary>
    public const string Accent6 = "accent6";

    /// <summary>Hyperlink.</summary>
    public const string Hyperlink = "hyperlink";

    /// <summary>Followed hyperlink.</summary>
    public const string FollowedHyperlink = "followedHyperlink";

    /// <summary>The names, in the order of the theme index a file stores (theme="0" is background1).</summary>
    internal static readonly string[] Names = [Background1, Text1, Background2, Text2, Accent1, Accent2, Accent3, Accent4, Accent5, Accent6, Hyperlink, FollowedHyperlink];

    /// <summary>The canonical name for a theme colour name in any case, or false when it is not one.</summary>
    internal static bool TryNormalize(string value, out string name)
    {
        name = string.Empty;
        int index = Array.FindIndex(Names, candidate => string.Equals(candidate, value, StringComparison.OrdinalIgnoreCase) == true);

        if (index < 0)
        {
            return false;
        }

        name = Names[index];

        return true;
    }

    /// <summary>The theme index of a canonical name; -1 for a #RRGGBB colour.</summary>
    internal static int IndexOf(string color)
    {
        return Array.IndexOf(Names, color);
    }

    /// <summary>The name of a theme index from a file, or false when the index is not one.</summary>
    internal static bool TryFromIndex(string? index, out string name)
    {
        name = string.Empty;

        if (int.TryParse(index, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int value) == false || value >= Names.Length)
        {
            return false;
        }

        name = Names[value];

        return true;
    }

    /// <summary>Writes a colour's attribute on an element the caller has started: theme="4" for a theme colour, rgb="FF1F4E79" otherwise.</summary>
    internal static async Task WriteAttributeAsync(XmlWriter xml, string color)
    {
        int theme = IndexOf(color);

        if (theme >= 0)
        {
            await xml.WriteAttributeStringAsync(null, "theme", null, theme.ToString(System.Globalization.CultureInfo.InvariantCulture));

            return;
        }

        await xml.WriteAttributeStringAsync(null, "rgb", null, "FF" + color[1..]);
    }

    /// <summary>Writes a colour element (color, fgColor, bgColor) with its attribute.</summary>
    internal static async Task WriteElementAsync(XmlWriter xml, string element, string color)
    {
        await xml.WriteStartElementAsync(null, element, null);
        await WriteAttributeAsync(xml, color);
        await xml.WriteEndElementAsync();
    }
}
