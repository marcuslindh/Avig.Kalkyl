using System.Xml.Linq;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The theme part (xl/theme/theme1.xml): the colours and the fonts read into a <see cref="Theme"/>,
/// and a theme written into a part. A new part is Excel's, with the colour and font schemes
/// changed; an opened file's part keeps everything but the colours and the fonts' Latin typefaces.
/// </summary>
internal static class ThemeXml
{
    public const string ContentType = "application/vnd.openxmlformats-officedocument.theme+xml";

    public const string Relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme";

    private static readonly XNamespace Drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";

    /// <summary>The elements of the colour scheme, in the order of the theme's colours (Theme.Colors).</summary>
    private static readonly string[] SchemeNames = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];

    /// <summary>The format scheme of Excel's Office theme, which every theme part must have.</summary>
    private const string FormatScheme = """<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/><a:tint val="73000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:satMod val="110000"/><a:lumMod val="100000"/><a:shade val="100000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="25400" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst><a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0"><a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:satMod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/><a:satMod val="120000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:bgFillStyleLst></a:fmtScheme>""";

    /// <summary>The theme in a theme part; a colour or font the part does not give keeps the Office theme's.</summary>
    public static Theme Read(XElement root)
    {
        Theme theme = Theme.Office;
        XElement? colors = root.Descendants().FirstOrDefault(element => element.Name.LocalName == "clrScheme");
        string[] values = theme.Colors;

        if (colors is not null)
        {
            for (int index = 0; index < SchemeNames.Length; index++)
            {
                XElement? slot = colors.Elements().FirstOrDefault(element => element.Name.LocalName == SchemeNames[index]);
                XElement? color = slot?.Elements().FirstOrDefault();
                string? value = (string?)color?.Attribute("lastClr") ?? (string?)color?.Attribute("val");

                if (value is not null && value.Length == 6 && value.All(char.IsAsciiHexDigit) == true)
                {
                    values[index] = "#" + value.ToUpperInvariant();
                }
            }
        }

        theme = theme with
        {
            Name = (string?)root.Attribute("name") ?? theme.Name,
            Light1 = values[0],
            Dark1 = values[1],
            Light2 = values[2],
            Dark2 = values[3],
            Accent1 = values[4],
            Accent2 = values[5],
            Accent3 = values[6],
            Accent4 = values[7],
            Accent5 = values[8],
            Accent6 = values[9],
            Hyperlink = values[10],
            FollowedHyperlink = values[11],
        };

        if (TryGetTypeface(root, "majorFont", out string major) == true)
        {
            theme = theme with { MajorFont = major };
        }

        if (TryGetTypeface(root, "minorFont", out string minor) == true)
        {
            theme = theme with { MinorFont = minor };
        }

        return theme;
    }

    /// <summary>A new theme part for the theme.</summary>
    public static XDocument Create(Theme theme)
    {
        XElement colors = new(Drawing + "clrScheme", new XAttribute("name", theme.Name));
        string[] values = theme.Colors;

        // Excel writes dk1 and lt1 first, then the others in the order of the index.
        foreach (int index in new[] { 1, 0, 3, 2, 4, 5, 6, 7, 8, 9, 10, 11 })
        {
            colors.Add(new XElement(Drawing + SchemeNames[index], new XElement(Drawing + "srgbClr", new XAttribute("val", values[index][1..]))));
        }

        XElement Font(string name, string typeface) => new(Drawing + name, new XElement(Drawing + "latin", new XAttribute("typeface", typeface)), new XElement(Drawing + "ea", new XAttribute("typeface", string.Empty)), new XElement(Drawing + "cs", new XAttribute("typeface", string.Empty)));
        XElement format = XElement.Parse(FormatScheme.Replace("<a:fmtScheme ", "<a:fmtScheme xmlns:a=\"" + Drawing.NamespaceName + "\" ", StringComparison.Ordinal));

        return new XDocument(
            new XDeclaration("1.0", "UTF-8", "yes"),
            new XElement(
                Drawing + "theme",
                new XAttribute(XNamespace.Xmlns + "a", Drawing.NamespaceName),
                new XAttribute("name", theme.Name),
                new XElement(Drawing + "themeElements", colors, new XElement(Drawing + "fontScheme", new XAttribute("name", theme.Name), Font("majorFont", theme.MajorFont), Font("minorFont", theme.MinorFont)), format),
                new XElement(Drawing + "objectDefaults"),
                new XElement(Drawing + "extraClrSchemeLst")));
    }

    /// <summary>An opened file's theme part with the theme's colours and the Latin typefaces of its fonts; the rest stays.</summary>
    public static void Apply(XElement root, Theme theme)
    {
        root.SetAttributeValue("name", theme.Name);
        XElement? colors = root.Descendants().FirstOrDefault(element => element.Name.LocalName == "clrScheme");
        string[] values = theme.Colors;

        // Excel finds its own schemes by name and shows them instead of the changed colours and fonts.
        colors?.SetAttributeValue("name", theme.Name);
        root.Descendants().FirstOrDefault(element => element.Name.LocalName == "fontScheme")?.SetAttributeValue("name", theme.Name);

        if (colors is not null)
        {
            for (int index = 0; index < SchemeNames.Length; index++)
            {
                XElement? slot = colors.Elements().FirstOrDefault(element => element.Name.LocalName == SchemeNames[index]);

                if (slot is null)
                {
                    continue;
                }

                slot.ReplaceNodes(new XElement(Drawing + "srgbClr", new XAttribute("val", values[index][1..])));
            }
        }

        SetTypeface(root, "majorFont", theme.MajorFont);
        SetTypeface(root, "minorFont", theme.MinorFont);

        // The theme family names Excel's built-in theme, which Excel then shows instead of the changed colours and fonts.
        root.Descendants().Where(element => element.Name.LocalName == "ext" && element.Elements().Any(child => child.Name.LocalName == "themeFamily") == true).Remove();
        root.Elements().Where(element => element.Name.LocalName == "extLst" && element.HasElements == false).Remove();
    }

    private static bool TryGetTypeface(XElement root, string font, out string typeface)
    {
        XElement? latin = root.Descendants().FirstOrDefault(element => element.Name.LocalName == font)?.Elements().FirstOrDefault(element => element.Name.LocalName == "latin");
        typeface = (string?)latin?.Attribute("typeface") ?? string.Empty;

        return string.IsNullOrWhiteSpace(typeface) == false && typeface.Length <= 31;
    }

    private static void SetTypeface(XElement root, string font, string typeface)
    {
        XElement? latin = root.Descendants().FirstOrDefault(element => element.Name.LocalName == font)?.Elements().FirstOrDefault(element => element.Name.LocalName == "latin");
        latin?.SetAttributeValue("typeface", typeface);

        // The panose describes the old typeface; without it Excel finds the new one by name.
        latin?.Attribute("panose")?.Remove();
    }
}
