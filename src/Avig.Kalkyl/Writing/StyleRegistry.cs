using System.Globalization;
using System.Xml;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Writing;

/// <summary>
/// Collects the styles while cells are written and merges equal ones, so that every unique style
/// becomes a single entry in styles.xml. Fonts, fills and number formats are merged separately,
/// so two styles that differ only in fill share a font.
/// <para>
/// For a new file the registry owns all of styles.xml. For a file that was opened, it builds on
/// the file's own styles: new entries get indexes after the existing ones, and
/// <see cref="WriteMergedAsync"/> copies the original styles.xml with the new entries appended,
/// so every cell that kept its style keeps its index.
/// </para>
/// </summary>
internal sealed class StyleRegistry
{
    private readonly string baseFontName;
    private readonly double baseFontSize;
    private readonly int fontBase;
    private const string NoFill = "<fill><patternFill patternType=\"none\" /></fill>";
    private const string NoBorder = "<border><left /><right /><top /><bottom /><diagonal /></border>";
    private readonly int fillBase;
    private readonly int formatBase;
    private readonly int differentialBase;
    private readonly Dictionary<Style, int> differentialIds = [];
    private readonly List<Style> differentialFormats = [];
    private readonly bool fresh;
    private readonly Dictionary<(Style Style, string? Format), int> styleIndexes = [];
    private readonly Dictionary<CellFormat, int> formatIndexes = [];
    private readonly List<CellFormat> formats = [];

    /// <summary>The xfComplement index of the checkbox in the feature property bag part; set before the styles are written.</summary>
    public int CheckboxComplement { get; set; }

    /// <summary>Whether a cell format written here is a checkbox, so that the part with the bags is needed.</summary>
    public bool UsesCheckbox => formats.Exists(format => format.Checkbox == true);
    private readonly Dictionary<FontKey, int> fontIds = [];
    private readonly List<FontKey> fonts = [];
    private readonly Dictionary<string, int> fillIds = new(StringComparer.Ordinal);
    private readonly List<string> fills = [];
    private readonly Dictionary<string, int> customFormatIds = new(StringComparer.Ordinal);
    private readonly List<(int Id, string Code)> customFormats = [];
    private readonly int borderBase;
    private readonly int styleFormatBase;
    private readonly List<string> borders = [];
    private readonly Dictionary<string, int> borderIds = new(StringComparer.Ordinal);
    private readonly List<StyleFormat> styleFormats = [];
    private readonly List<(string Name, int XfId, int BuiltinId)> namedStyles = [];
    private readonly Dictionary<NamedStyle, NamedEntry> namedEntries = [];
    private readonly IReadOnlyList<(string Name, int XfId, int BuiltinId)> fileNamedStyles = [];
    private readonly IReadOnlyList<(int FormatId, int FontId, int FillId, int BorderId)> fileStyleFormats = [];
    private readonly IReadOnlySet<string> fileLists = new HashSet<string>();
    private readonly bool plainFill = true;
    private readonly bool plainBorder = true;
    private readonly bool canAddNamed = true;
    private readonly string majorFontName;
    private int nextCustomFormatId;

    /// <summary>A registry for a new file: Calibri 11 (or the theme's body font), and the two fills Excel requires first.</summary>
    public StyleRegistry(Theme? theme = null)
    {
        fresh = true;
        baseFontName = theme?.MinorFont ?? "Calibri";
        majorFontName = theme?.MajorFont ?? MajorFor(baseFontName);
        baseFontSize = 11;
        fontBase = 0;
        fillBase = 2;
        formatBase = 0;
        borderBase = 1;
        styleFormatBase = 1;
        nextCustomFormatId = NumberFormats.FirstCustomId;
        FontKey defaultFont = new(false, false, false, null, baseFontSize, baseFontName);
        fonts.Add(defaultFont);
        fontIds[defaultFont] = 0;
        CellFormat defaultFormat = new(0, 0, 0, HorizontalAlignment.General, VerticalAlignment.Bottom, false, false, false);
        formats.Add(defaultFormat);
        formatIndexes[defaultFormat] = 0;
        styleIndexes[(Style.Default, null)] = 0;
    }

    /// <summary>A registry that adds to the styles of an opened file; the theme gives the heading font of a new Title style.</summary>
    public StyleRegistry(StyleTable original, Theme? theme = null)
    {
        fresh = false;
        baseFontName = original.BaseFontName;
        majorFontName = theme?.MajorFont ?? MajorFor(baseFontName);
        baseFontSize = original.BaseFontSize;
        borderBase = original.BorderCount;
        styleFormatBase = original.StyleFormats.Count;
        fileNamedStyles = original.NamedStyles;
        fileStyleFormats = original.StyleFormats;
        canAddNamed = original.HasStyleLists;
        fontBase = original.FontCount;
        fillBase = original.FillCount;
        formatBase = original.CellFormatCount;
        differentialBase = original.DifferentialFormatCount;
        nextCustomFormatId = Math.Max(NumberFormats.FirstCustomId, original.MaxFormatId + 1);
        styleIndexes[(Style.Default, null)] = 0;
        fileLists = original.Lists;
        plainFill = original.HasPlainFill;
        plainBorder = original.HasPlainBorder;

        // Index 0 is the default in every list. In a damaged file that lacks one, what is added first would become it.
        if (fontBase == 0)
        {
            FontKey defaultFont = new(false, false, false, null, baseFontSize, baseFontName);
            fonts.Add(defaultFont);
            fontIds[defaultFont] = 0;
        }

        if (fillBase == 0)
        {
            fills.Add(NoFill);
            fills.Add("<fill><patternFill patternType=\"gray125\" /></fill>");
        }

        if (borderBase == 0)
        {
            borders.Add(NoBorder);
        }

        if (formatBase == 0)
        {
            int fontId = 0;
            int fillId = 0;
            int borderId = 0;

            if (original.HasPlainFont == false)
            {
                fontId = FontId(new FontKey(false, false, false, null, baseFontSize, baseFontName));
            }

            if (plainFill == false)
            {
                fillId = FillId(NoFill);
            }

            if (plainBorder == false)
            {
                borderId = BorderId(NoBorder);
            }

            CellFormat defaultFormat = new(fontId, fillId, 0, HorizontalAlignment.General, VerticalAlignment.Bottom, false, false, false) { BorderId = borderId };

            formats.Add(defaultFormat);
            formatIndexes[defaultFormat] = 0;
        }
    }

    /// <summary>The workbook's default font, which a run of formatted text takes what the cell's style leaves out from.</summary>
    public (string Name, double Size) BaseFont => (baseFontName, baseFontSize);

    /// <summary>True when styles were added that the file does not have yet.</summary>
    public bool HasNewEntries => fresh == true || formats.Count > 0 || customFormats.Count > 0 || differentialFormats.Count > 0 || borders.Count > 0 || styleFormats.Count > 0;

    /// <summary>The heading font Excel's Title style takes without a theme: the light or display cut of the body font.</summary>
    private static string MajorFor(string baseFont)
    {
        return baseFont switch
        {
            "Calibri" => "Calibri Light",
            "Aptos Narrow" or "Aptos" => "Aptos Display",
            _ => baseFont,
        };
    }

    /// <summary>
    /// The cellXfs index for a style. <paramref name="defaultFormat"/> is used when the style has
    /// no number format of its own; that is how dates without a format get yyyy-mm-dd.
    /// </summary>
    public int GetIndex(Style style, string defaultFormat)
    {
        string? format = style.NumberFormat;

        if (format is null && defaultFormat.Length > 0)
        {
            format = defaultFormat;
        }

        if (styleIndexes.TryGetValue((style, format), out int existing) == true)
        {
            return existing;
        }

        NamedEntry named = NamedEntry.None;

        if (style.NamedStyle is NamedStyle namedStyle)
        {
            named = Named(namedStyle);
        }

        // A named style's font, unless the cell's style changes it; then the two are merged.
        bool ownFont = style.Bold == true || style.Italic == true || style.Underline == true || style.DoubleUnderline == true || style.Strikethrough == true || style.FontColor is not null || style.FontSize is not null || style.FontName is not null;
        int fontId = named.FontId;

        if (style.NamedStyle is null || ownFont == true)
        {
            Style source = style.NamedStyle?.Style ?? Style.Default;
            string name = style.FontName ?? source.FontName ?? FontNameOf(style.NamedStyle);
            fontId = FontId(new FontKey(style.Bold || source.Bold, style.Italic || source.Italic, style.Underline || source.Underline, style.FontColor ?? source.FontColor, style.FontSize ?? source.FontSize ?? baseFontSize, name)
            {
                Strike = style.Strikethrough || source.Strikethrough,
                DoubleUnderline = style.DoubleUnderline || source.DoubleUnderline,
            });
        }

        int fillId = named.FillId;

        if (style.Pattern != CellPattern.Solid)
        {
            fillId = FillId(PatternFill(style));
        }
        else if (style.Background is not null)
        {
            fillId = FillId(style.Background);
        }
        else if (fillId == 0 && plainFill == false)
        {
            fillId = FillId(NoFill);
        }

        int borderId = named.BorderId;

        if (style.Border is CellBorder border && border.IsEmpty == false)
        {
            borderId = BorderId(BorderXml(border));
        }
        else if (borderId == 0 && plainBorder == false)
        {
            borderId = BorderId(NoBorder);
        }

        int formatId = GetFormatId(format);

        if (style.NumberFormat is null && named.FormatId != 0)
        {
            formatId = named.FormatId;
        }

        int rotation = style.TextRotation;

        if (style.VerticalText == true)
        {
            rotation = 255;
        }
        else if (rotation < 0)
        {
            rotation = 90 - rotation;
        }

        CellFormat cellFormat = new(fontId, fillId, formatId, style.Horizontal, style.Vertical, style.WrapText, style.Unlocked, style.HideFormula)
        {
            BorderId = borderId,
            XfId = named.XfId,
            Indent = style.Indent,
            Rotation = rotation,
            Shrink = style.ShrinkToFit,
            Checkbox = style.Checkbox,
        };

        if (formatIndexes.TryGetValue(cellFormat, out int index) == false)
        {
            index = formatBase + formats.Count;
            formats.Add(cellFormat);
            formatIndexes[cellFormat] = index;
        }

        styleIndexes[(style, format)] = index;

        return index;
    }

    /// <summary>The borderId of a border written as XML, added when new.</summary>
    private int BorderId(string border)
    {
        if (borderIds.TryGetValue(border, out int borderId) == false)
        {
            borderId = borderBase + borders.Count;
            borders.Add(border);
            borderIds[border] = borderId;
        }

        return borderId;
    }

    /// <summary>A border as Excel writes it: left, right, top, bottom and diagonal, an automatic colour as indexed 64.</summary>
    internal static string BorderXml(CellBorder border)
    {
        System.Text.StringBuilder xml = new("<border");

        if (border.DiagonalUp == true)
        {
            xml.Append(" diagonalUp=\"1\"");
        }

        if (border.DiagonalDown == true)
        {
            xml.Append(" diagonalDown=\"1\"");
        }

        xml.Append('>');

        foreach ((string side, BorderLine? line) in new[] { ("left", border.Left), ("right", border.Right), ("top", border.Top), ("bottom", border.Bottom), ("diagonal", border.Diagonal) })
        {
            if (line is null || line.Style == BorderStyle.None)
            {
                xml.Append('<').Append(side).Append("/>");

                continue;
            }

            xml.Append('<').Append(side).Append(" style=\"").Append(BorderStyleName(line.Style)).Append("\"><color ").Append(ColorAttribute(line.Color)).Append("/></").Append(side).Append('>');
        }

        return xml.Append("</border>").ToString();
    }

    /// <summary>A patterned fill as Excel writes it: the pattern's colour in fgColor, the colour behind it in bgColor.</summary>
    private static string PatternFill(Style style)
    {
        return "<fill><patternFill patternType=\"" + PatternName(style.Pattern) + "\"><fgColor " + ColorAttribute(style.PatternColor) + "/><bgColor " + ColorAttribute(style.Background) + "/></patternFill></fill>";
    }

    /// <summary>A colour's attribute as text: rgb="FF…", theme="N", or indexed="64" for automatic.</summary>
    private static string ColorAttribute(string? color)
    {
        if (color is null)
        {
            return "indexed=\"64\"";
        }

        int theme = ThemeColors.IndexOf(color);

        if (theme >= 0)
        {
            return "theme=\"" + Text(theme) + "\"";
        }

        return "rgb=\"FF" + color[1..] + "\"";
    }

    internal static string BorderStyleName(BorderStyle style)
    {
        return style switch
        {
            BorderStyle.Thin => "thin",
            BorderStyle.Medium => "medium",
            BorderStyle.Thick => "thick",
            BorderStyle.DoubleLine => "double",
            BorderStyle.Hair => "hair",
            BorderStyle.Dotted => "dotted",
            BorderStyle.Dashed => "dashed",
            BorderStyle.MediumDashed => "mediumDashed",
            BorderStyle.DashDot => "dashDot",
            BorderStyle.MediumDashDot => "mediumDashDot",
            BorderStyle.DashDotDot => "dashDotDot",
            BorderStyle.MediumDashDotDot => "mediumDashDotDot",
            BorderStyle.SlantDashDot => "slantDashDot",
            _ => "none",
        };
    }

    internal static string PatternName(CellPattern pattern)
    {
        return pattern switch
        {
            CellPattern.DarkGray => "darkGray",
            CellPattern.MediumGray => "mediumGray",
            CellPattern.LightGray => "lightGray",
            CellPattern.Gray125 => "gray125",
            CellPattern.Gray0625 => "gray0625",
            CellPattern.DarkHorizontal => "darkHorizontal",
            CellPattern.DarkVertical => "darkVertical",
            CellPattern.DarkDown => "darkDown",
            CellPattern.DarkUp => "darkUp",
            CellPattern.DarkGrid => "darkGrid",
            CellPattern.DarkTrellis => "darkTrellis",
            CellPattern.LightHorizontal => "lightHorizontal",
            CellPattern.LightVertical => "lightVertical",
            CellPattern.LightDown => "lightDown",
            CellPattern.LightUp => "lightUp",
            CellPattern.LightGrid => "lightGrid",
            CellPattern.LightTrellis => "lightTrellis",
            _ => "solid",
        };
    }

    private int FontId(FontKey font)
    {
        if (fontIds.TryGetValue(font, out int fontId) == false)
        {
            fontId = fontBase + fonts.Count;
            fonts.Add(font);
            fontIds[font] = fontId;
        }

        return fontId;
    }

    /// <summary>The fillId of a colour, or of a fill written as XML (it starts with &lt;).</summary>
    private int FillId(string fill)
    {
        if (fillIds.TryGetValue(fill, out int fillId) == false)
        {
            fillId = fillBase + fills.Count;
            fills.Add(fill);
            fillIds[fill] = fillId;
        }

        return fillId;
    }

    private string FontNameOf(NamedStyle? style)
    {
        if (style is not null && style.UsesMajorFont == true)
        {
            return majorFontName;
        }

        return baseFontName;
    }

    /// <summary>
    /// The cellStyleXfs entry of a named style: the file's own when it has one with the same builtinId
    /// (or name), otherwise a new one with its font, fill, border and number format, and a cellStyle.
    /// </summary>
    private NamedEntry Named(NamedStyle style)
    {
        if (namedEntries.TryGetValue(style, out NamedEntry existing) == true)
        {
            return existing;
        }

        int index = -1;

        for (int position = 0; position < fileNamedStyles.Count && index < 0; position++)
        {
            (string name, int xfId, int builtinId) = fileNamedStyles[position];
            bool same = (style.IsBuiltIn == true && builtinId == style.BuiltinId) || (style.IsBuiltIn == false && builtinId < 0 && string.Equals(name, style.Name, StringComparison.OrdinalIgnoreCase) == true);

            if (same == true && xfId >= 0 && xfId < fileStyleFormats.Count)
            {
                index = xfId;
            }
        }

        NamedEntry entry;

        if (index >= 0)
        {
            (int formatId, int fontId, int fillId, int borderId) = fileStyleFormats[index];
            entry = new NamedEntry(index, fontId, fillId, borderId, formatId);
        }
        else if (canAddNamed == false)
        {
            // A file without the lists a named style goes into gets the style's font and fill only.
            entry = NamedEntry.None with { FontId = FontId(FontOf(style)), FillId = FillOf(style), FormatId = GetFormatId(style.Style.NumberFormat) };
        }
        else
        {
            int borderId = 0;

            if (style.BorderXml is string border)
            {
                borderId = BorderId(border);
            }
            else if (style.Style.Border is CellBorder own && own.IsEmpty == false)
            {
                borderId = BorderId(BorderXml(own));
            }

            int fontId = FontId(FontOf(style));
            int fillId = FillOf(style);
            int formatId = GetFormatId(style.Style.NumberFormat);
            int xfId = styleFormatBase + styleFormats.Count;
            bool defaultFont = style.Style.Bold == false && style.Style.Italic == false && style.Style.Underline == false && style.Style.FontColor is null && style.Style.FontSize is null && style.Style.FontName is null && style.UsesMajorFont == false;
            styleFormats.Add(new StyleFormat(formatId, fontId, fillId, borderId, defaultFont));
            namedStyles.Add((style.Name, xfId, style.BuiltinId));
            entry = new NamedEntry(xfId, fontId, fillId, borderId, formatId);
        }

        namedEntries[style] = entry;

        return entry;
    }

    private FontKey FontOf(NamedStyle style)
    {
        Style source = style.Style;

        return new FontKey(source.Bold, source.Italic, source.Underline, source.FontColor, source.FontSize ?? baseFontSize, source.FontName ?? FontNameOf(style)) { Strike = source.Strikethrough, DoubleUnderline = source.DoubleUnderline };
    }

    private int FillOf(NamedStyle style)
    {
        if (style.FillXml is string fill)
        {
            return FillId(fill);
        }

        if (style.Style.Pattern != CellPattern.Solid)
        {
            return FillId(PatternFill(style.Style));
        }

        if (style.Style.Background is string color)
        {
            return FillId(color);
        }

        return 0;
    }

    /// <summary>
    /// The dxfs index for the style of a conditional format. Equal styles share an entry, and
    /// a file that was opened keeps its own entries in front of the new ones.
    /// </summary>
    public int GetDifferentialIndex(Style style)
    {
        if (differentialIds.TryGetValue(style, out int existing) == true)
        {
            return existing;
        }

        // The number format gets its id now, so that numFmts, which is written first, has it.
        if (style.NumberFormat is not null)
        {
            GetFormatId(style.NumberFormat);
        }

        int index = differentialBase + differentialFormats.Count;
        differentialFormats.Add(style);
        differentialIds[style] = index;

        return index;
    }

    /// <summary>Writes a complete styles.xml for a new file.</summary>
    public async Task WriteAsync(XmlWriter xml)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "styleSheet", Ooxml.SpreadsheetNamespace);

        if (customFormats.Count > 0)
        {
            await xml.WriteStartElementAsync(null, "numFmts", null);
            await xml.WriteAttributeStringAsync(null, "count", null, Text(customFormats.Count));
            await WriteCustomFormatsAsync(xml);
            await xml.WriteEndElementAsync();
        }

        await xml.WriteStartElementAsync(null, "fonts", null);
        await xml.WriteAttributeStringAsync(null, "count", null, Text(fonts.Count));
        await WriteFontsAsync(xml);
        await xml.WriteEndElementAsync();

        await xml.WriteStartElementAsync(null, "fills", null);
        await xml.WriteAttributeStringAsync(null, "count", null, Text(fills.Count + 2));

        foreach (string pattern in new[] { "none", "gray125" })
        {
            await xml.WriteStartElementAsync(null, "fill", null);
            await xml.WriteStartElementAsync(null, "patternFill", null);
            await xml.WriteAttributeStringAsync(null, "patternType", null, pattern);
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }

        await WriteFillsAsync(xml);
        await xml.WriteEndElementAsync();

        await xml.WriteStartElementAsync(null, "borders", null);
        await xml.WriteAttributeStringAsync(null, "count", null, Text(1 + borders.Count));
        await xml.WriteStartElementAsync(null, "border", null);
        await xml.WriteElementStringAsync(null, "left", null, string.Empty);
        await xml.WriteElementStringAsync(null, "right", null, string.Empty);
        await xml.WriteElementStringAsync(null, "top", null, string.Empty);
        await xml.WriteElementStringAsync(null, "bottom", null, string.Empty);
        await xml.WriteElementStringAsync(null, "diagonal", null, string.Empty);
        await xml.WriteEndElementAsync();
        await WriteBordersAsync(xml);
        await xml.WriteEndElementAsync();

        await xml.WriteStartElementAsync(null, "cellStyleXfs", null);
        await xml.WriteAttributeStringAsync(null, "count", null, Text(1 + styleFormats.Count));
        await xml.WriteStartElementAsync(null, "xf", null);
        await xml.WriteAttributeStringAsync(null, "numFmtId", null, "0");
        await xml.WriteAttributeStringAsync(null, "fontId", null, "0");
        await xml.WriteAttributeStringAsync(null, "fillId", null, "0");
        await xml.WriteAttributeStringAsync(null, "borderId", null, "0");
        await xml.WriteEndElementAsync();
        await WriteStyleFormatsAsync(xml);
        await xml.WriteEndElementAsync();

        await xml.WriteStartElementAsync(null, "cellXfs", null);
        await xml.WriteAttributeStringAsync(null, "count", null, Text(formats.Count));
        await WriteCellFormatsAsync(xml);
        await xml.WriteEndElementAsync();

        await xml.WriteStartElementAsync(null, "cellStyles", null);
        await xml.WriteAttributeStringAsync(null, "count", null, Text(1 + namedStyles.Count));
        await xml.WriteStartElementAsync(null, "cellStyle", null);
        await xml.WriteAttributeStringAsync(null, "name", null, "Normal");
        await xml.WriteAttributeStringAsync(null, "xfId", null, "0");
        await xml.WriteAttributeStringAsync(null, "builtinId", null, "0");
        await xml.WriteEndElementAsync();
        await WriteNamedStylesAsync(xml);
        await xml.WriteEndElementAsync();
        await WriteDifferentialListAsync(xml);

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>
    /// Copies an opened file's styles.xml and appends the new number formats, fonts, fills and
    /// cell formats to their lists, updating each list's count.
    /// </summary>
    public async Task WriteMergedAsync(XmlReader original, XmlWriter xml)
    {
        await original.MoveToContentAsync();
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(original.Prefix, original.LocalName, original.NamespaceURI);
        await xml.WriteAttributesAsync(original, true);
        int next = 0;
        HashSet<string> copied = new(StringComparer.Ordinal);

        if (original.IsEmptyElement == false)
        {
            await original.ReadAsync();

            while (XmlParts.IsEnd(original, 0) == false)
            {
                if (original.NodeType != XmlNodeType.Element || original.Depth != 1)
                {
                    await xml.WriteNodeAsync(original, true);

                    continue;
                }

                string name = original.LocalName;
                int position = Array.IndexOf(ListOrder, name);

                if (position < 0 && name is "tableStyles" or "colors" or "extLst")
                {
                    position = ListOrder.Length;
                }

                next = await WriteMissingListsAsync(xml, next, position);

                if (Array.IndexOf(ListOrder, name) < 0)
                {
                    await xml.WriteNodeAsync(original, true);
                }
                else if (copied.Add(name) == true)
                {
                    (int count, Func<XmlWriter, Task> write) = Added(name);
                    await CopyListAsync(original, xml, count, write);
                }
                else
                {
                    // The second list with a name (a damaged file) was not read, and nothing refers to it.
                    await original.SkipAsync();
                }
            }
        }

        await WriteMissingListsAsync(xml, next, ListOrder.Length);
        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>The lists of a stylesheet that things are added to, in the order the schema has them.</summary>
    private static readonly string[] ListOrder = ["numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs"];

    /// <summary>How many entries are added to a list, and what writes them.</summary>
    private (int Count, Func<XmlWriter, Task> Write) Added(string list)
    {
        return list switch
        {
            "numFmts" => (customFormats.Count, WriteCustomFormatsAsync),
            "fonts" => (fonts.Count, WriteFontsAsync),
            "fills" => (fills.Count, WriteFillsAsync),
            "borders" => (borders.Count, WriteBordersAsync),
            "cellStyleXfs" => (styleFormats.Count, WriteStyleFormatsAsync),
            "cellXfs" => (formats.Count, WriteCellFormatsAsync),
            "cellStyles" => (namedStyles.Count, WriteNamedStylesAsync),
            _ => (differentialFormats.Count, WriteDifferentialFormatsAsync),
        };
    }

    /// <summary>Writes the lists the file does not have but something is added to, from one place in the order up to another. Returns where to go on.</summary>
    private async Task<int> WriteMissingListsAsync(XmlWriter xml, int from, int to)
    {
        for (int index = from; index < to; index++)
        {
            (int count, Func<XmlWriter, Task> write) = Added(ListOrder[index]);

            if (count > 0 && fileLists.Contains(ListOrder[index]) == false)
            {
                await xml.WriteStartElementAsync(null, ListOrder[index], null);
                await xml.WriteAttributeStringAsync(null, "count", null, Text(count));
                await write(xml);
                await xml.WriteEndElementAsync();
            }
        }

        return Math.Max(from, to);
    }

    /// <summary>Copies a list element with its children, appends new children and adds their number to its count.</summary>
    private async Task CopyListAsync(XmlReader original, XmlWriter xml, int added, Func<XmlWriter, Task> writeAdded)
    {
        await xml.WriteStartElementAsync(original.Prefix, original.LocalName, original.NamespaceURI);

        if (original.MoveToFirstAttribute() == true)
        {
            do
            {
                string value = original.Value;

                // The count must match the children; the original count plus the ones added.
                if (string.Equals(original.LocalName, "count", StringComparison.Ordinal) == true
                    && int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int count) == true)
                {
                    value = Text(count + added);
                }

                await xml.WriteAttributeStringAsync(original.Prefix, original.LocalName, original.NamespaceURI, value);
            }
            while (original.MoveToNextAttribute() == true);

            original.MoveToElement();
        }

        int depth = original.Depth;

        if (original.IsEmptyElement == false)
        {
            await original.ReadAsync();

            while (XmlParts.IsEnd(original, depth) == false)
            {
                if (original.NodeType == XmlNodeType.Element && original.LocalName == "xf")
                {
                    await CopyFormatAsync(original, xml);

                    continue;
                }

                await xml.WriteNodeAsync(original, true);
            }
        }

        await original.ReadAsync();
        await writeAdded(xml);
        await xml.WriteEndElementAsync();
    }

    /// <summary>
    /// Copies an xf. An id that is not in the file (a damaged one) is read as 0, and is written so, or it would become
    /// the id of what is added.
    /// </summary>
    private async Task CopyFormatAsync(XmlReader original, XmlWriter xml)
    {
        int depth = original.Depth;
        bool empty = original.IsEmptyElement;
        await xml.WriteStartElementAsync(original.Prefix, original.LocalName, original.NamespaceURI);

        while (original.MoveToNextAttribute() == true)
        {
            int count = original.Name switch
            {
                "fontId" => fontBase,
                "fillId" => fillBase,
                "borderId" => borderBase,
                "xfId" => styleFormatBase,
                _ => int.MaxValue,
            };

            string value = original.Value;

            if (count != int.MaxValue && (int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int id) == false || id >= count))
            {
                value = "0";
            }

            await xml.WriteAttributeStringAsync(original.Prefix, original.LocalName, original.NamespaceURI, value);
        }

        original.MoveToElement();
        await original.ReadAsync();

        if (empty == false)
        {
            while (XmlParts.IsEnd(original, depth) == false)
            {
                await xml.WriteNodeAsync(original, true);
            }

            await original.ReadAsync();
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>The numFmtId of a number format: the built-in id, or a custom one added to numFmts. 0 for null.</summary>
    public int GetFormatId(string? format)
    {
        if (format is null)
        {
            return 0;
        }

        if (NumberFormats.TryGetBuiltInId(format, out int builtIn) == true)
        {
            return builtIn;
        }

        if (customFormatIds.TryGetValue(format, out int custom) == false)
        {
            custom = nextCustomFormatId;
            nextCustomFormatId++;
            customFormats.Add((custom, format));
            customFormatIds[format] = custom;
        }

        return custom;
    }

    private async Task WriteCustomFormatsAsync(XmlWriter xml)
    {
        foreach ((int id, string code) in customFormats)
        {
            await xml.WriteStartElementAsync(null, "numFmt", null);
            await xml.WriteAttributeStringAsync(null, "numFmtId", null, Text(id));
            await xml.WriteAttributeStringAsync(null, "formatCode", null, code);
            await xml.WriteEndElementAsync();
        }
    }

    private async Task WriteFontsAsync(XmlWriter xml)
    {
        foreach (FontKey font in fonts)
        {
            await xml.WriteStartElementAsync(null, "font", null);

            if (font.Bold == true)
            {
                await xml.WriteElementStringAsync(null, "b", null, string.Empty);
            }

            if (font.Italic == true)
            {
                await xml.WriteElementStringAsync(null, "i", null, string.Empty);
            }

            if (font.Strike == true)
            {
                await xml.WriteElementStringAsync(null, "strike", null, string.Empty);
            }

            if (font.DoubleUnderline == true)
            {
                await xml.WriteStartElementAsync(null, "u", null);
                await xml.WriteAttributeStringAsync(null, "val", null, "double");
                await xml.WriteEndElementAsync();
            }
            else if (font.Underline == true)
            {
                await xml.WriteElementStringAsync(null, "u", null, string.Empty);
            }

            await xml.WriteStartElementAsync(null, "sz", null);
            await xml.WriteAttributeStringAsync(null, "val", null, font.Size.ToString("R", CultureInfo.InvariantCulture));
            await xml.WriteEndElementAsync();

            if (font.Color is not null)
            {
                await ThemeColors.WriteElementAsync(xml, "color", font.Color);
            }

            await xml.WriteStartElementAsync(null, "name", null);
            await xml.WriteAttributeStringAsync(null, "val", null, font.Name);
            await xml.WriteEndElementAsync();
            await xml.WriteStartElementAsync(null, "family", null);
            await xml.WriteAttributeStringAsync(null, "val", null, "2");
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }
    }

    private async Task WriteFillsAsync(XmlWriter xml)
    {
        foreach (string color in fills)
        {
            if (color.StartsWith('<') == true)
            {
                await xml.WriteRawAsync(color);

                continue;
            }

            await xml.WriteStartElementAsync(null, "fill", null);
            await xml.WriteStartElementAsync(null, "patternFill", null);
            await xml.WriteAttributeStringAsync(null, "patternType", null, "solid");
            await ThemeColors.WriteElementAsync(xml, "fgColor", color);
            await xml.WriteStartElementAsync(null, "bgColor", null);
            await xml.WriteAttributeStringAsync(null, "indexed", null, "64");
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }
    }

    private async Task WriteCellFormatsAsync(XmlWriter xml)
    {
        foreach (CellFormat format in formats)
        {
            await xml.WriteStartElementAsync(null, "xf", null);
            await xml.WriteAttributeStringAsync(null, "numFmtId", null, Text(format.FormatId));
            await xml.WriteAttributeStringAsync(null, "fontId", null, Text(format.FontId));
            await xml.WriteAttributeStringAsync(null, "fillId", null, Text(format.FillId));
            await xml.WriteAttributeStringAsync(null, "borderId", null, Text(format.BorderId));
            await xml.WriteAttributeStringAsync(null, "xfId", null, Text(format.XfId));

            if (format.FormatId != 0)
            {
                await xml.WriteAttributeStringAsync(null, "applyNumberFormat", null, "1");
            }

            if (format.FontId != 0)
            {
                await xml.WriteAttributeStringAsync(null, "applyFont", null, "1");
            }

            if (format.FillId != 0)
            {
                await xml.WriteAttributeStringAsync(null, "applyFill", null, "1");
            }

            if (format.BorderId != 0)
            {
                await xml.WriteAttributeStringAsync(null, "applyBorder", null, "1");
            }

            bool hasAlignment = format.Horizontal != HorizontalAlignment.General || format.Vertical != VerticalAlignment.Bottom || format.Wrap == true || format.Indent > 0 || format.Rotation != 0 || format.Shrink == true;
            bool hasProtection = format.Unlocked == true || format.HideFormula == true;

            if (hasProtection == true)
            {
                await xml.WriteAttributeStringAsync(null, "applyProtection", null, "1");
            }

            if (hasAlignment == true)
            {
                await xml.WriteAttributeStringAsync(null, "applyAlignment", null, "1");
                await xml.WriteStartElementAsync(null, "alignment", null);

                // An indent goes with left alignment when none is given, as Excel writes it.
                if (format.Horizontal != HorizontalAlignment.General)
                {
                    await xml.WriteAttributeStringAsync(null, "horizontal", null, HorizontalName(format.Horizontal));
                }
                else if (format.Indent > 0)
                {
                    await xml.WriteAttributeStringAsync(null, "horizontal", null, "left");
                }

                if (format.Vertical != VerticalAlignment.Bottom)
                {
                    await xml.WriteAttributeStringAsync(null, "vertical", null, VerticalName(format.Vertical));
                }

                if (format.Rotation != 0)
                {
                    await xml.WriteAttributeStringAsync(null, "textRotation", null, Text(format.Rotation));
                }

                if (format.Wrap == true)
                {
                    await xml.WriteAttributeStringAsync(null, "wrapText", null, "1");
                }

                if (format.Indent > 0)
                {
                    await xml.WriteAttributeStringAsync(null, "indent", null, Text(format.Indent));
                }

                if (format.Shrink == true)
                {
                    await xml.WriteAttributeStringAsync(null, "shrinkToFit", null, "1");
                }

                await xml.WriteEndElementAsync();
            }

            // protection follows alignment in xf.
            if (hasProtection == true)
            {
                await xml.WriteStartElementAsync(null, "protection", null);

                if (format.Unlocked == true)
                {
                    await xml.WriteAttributeStringAsync(null, "locked", null, "0");
                }

                if (format.HideFormula == true)
                {
                    await xml.WriteAttributeStringAsync(null, "hidden", null, "1");
                }

                await xml.WriteEndElementAsync();
            }

            if (format.Checkbox == true)
            {
                await xml.WriteStartElementAsync(null, "extLst", null);
                await xml.WriteStartElementAsync(null, "ext", null);
                await xml.WriteAttributeStringAsync(null, "uri", null, FeaturePropertyBags.ExtensionUri);
                await xml.WriteAttributeStringAsync("xmlns", "xfpb", null, FeaturePropertyBags.Namespace);
                await xml.WriteStartElementAsync("xfpb", "xfComplement", FeaturePropertyBags.Namespace);
                await xml.WriteAttributeStringAsync(null, "i", null, Text(CheckboxComplement));
                await xml.WriteEndElementAsync();
                await xml.WriteEndElementAsync();
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
        }
    }

    private async Task WriteBordersAsync(XmlWriter xml)
    {
        foreach (string border in borders)
        {
            await xml.WriteRawAsync(border);
        }
    }

    /// <summary>The cellStyleXfs entries of the named styles added, with the apply attributes Excel writes: 0 for what the style leaves alone.</summary>
    private async Task WriteStyleFormatsAsync(XmlWriter xml)
    {
        foreach (StyleFormat format in styleFormats)
        {
            await xml.WriteStartElementAsync(null, "xf", null);
            await xml.WriteAttributeStringAsync(null, "numFmtId", null, Text(format.FormatId));
            await xml.WriteAttributeStringAsync(null, "fontId", null, Text(format.FontId));
            await xml.WriteAttributeStringAsync(null, "fillId", null, Text(format.FillId));
            await xml.WriteAttributeStringAsync(null, "borderId", null, Text(format.BorderId));

            if (format.FormatId == 0)
            {
                await xml.WriteAttributeStringAsync(null, "applyNumberFormat", null, "0");
            }

            if (format.DefaultFont == true)
            {
                await xml.WriteAttributeStringAsync(null, "applyFont", null, "0");
            }

            if (format.FillId == 0)
            {
                await xml.WriteAttributeStringAsync(null, "applyFill", null, "0");
            }

            if (format.BorderId == 0)
            {
                await xml.WriteAttributeStringAsync(null, "applyBorder", null, "0");
            }

            await xml.WriteAttributeStringAsync(null, "applyAlignment", null, "0");
            await xml.WriteAttributeStringAsync(null, "applyProtection", null, "0");
            await xml.WriteEndElementAsync();
        }
    }

    private async Task WriteNamedStylesAsync(XmlWriter xml)
    {
        foreach ((string name, int xfId, int builtinId) in namedStyles)
        {
            await xml.WriteStartElementAsync(null, "cellStyle", null);
            await xml.WriteAttributeStringAsync(null, "name", null, name);
            await xml.WriteAttributeStringAsync(null, "xfId", null, Text(xfId));

            if (builtinId >= 0)
            {
                await xml.WriteAttributeStringAsync(null, "builtinId", null, Text(builtinId));
            }

            await xml.WriteEndElementAsync();
        }
    }

    private async Task WriteDifferentialListAsync(XmlWriter xml)
    {
        if (differentialFormats.Count == 0)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, "dxfs", null);
        await xml.WriteAttributeStringAsync(null, "count", null, Text(differentialFormats.Count));
        await WriteDifferentialFormatsAsync(xml);
        await xml.WriteEndElementAsync();
    }

    /// <summary>
    /// The dxf entries. Children in schema order: font, numFmt, fill. A solid fill in a dxf is
    /// given as bgColor, unlike in a cell format; that is how Excel itself writes it.
    /// </summary>
    private async Task WriteDifferentialFormatsAsync(XmlWriter xml)
    {
        foreach (Style style in differentialFormats)
        {
            await xml.WriteStartElementAsync(null, "dxf", null);

            if (style.Bold == true || style.Italic == true || style.Underline == true || style.FontColor is not null)
            {
                await xml.WriteStartElementAsync(null, "font", null);

                if (style.Bold == true)
                {
                    await xml.WriteElementStringAsync(null, "b", null, string.Empty);
                }

                if (style.Italic == true)
                {
                    await xml.WriteElementStringAsync(null, "i", null, string.Empty);
                }

                if (style.Underline == true)
                {
                    await xml.WriteElementStringAsync(null, "u", null, string.Empty);
                }

                if (style.FontColor is not null)
                {
                    await ThemeColors.WriteElementAsync(xml, "color", style.FontColor);
                }

                await xml.WriteEndElementAsync();
            }

            if (style.NumberFormat is not null)
            {
                await xml.WriteStartElementAsync(null, "numFmt", null);
                await xml.WriteAttributeStringAsync(null, "numFmtId", null, Text(GetFormatId(style.NumberFormat)));
                await xml.WriteAttributeStringAsync(null, "formatCode", null, style.NumberFormat);
                await xml.WriteEndElementAsync();
            }

            if (style.Background is not null)
            {
                await xml.WriteStartElementAsync(null, "fill", null);
                await xml.WriteStartElementAsync(null, "patternFill", null);
                await ThemeColors.WriteElementAsync(xml, "bgColor", style.Background);
                await xml.WriteEndElementAsync();
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
        }
    }

    private static string HorizontalName(HorizontalAlignment alignment)
    {
        return alignment switch
        {
            HorizontalAlignment.Left => "left",
            HorizontalAlignment.Center => "center",
            HorizontalAlignment.Right => "right",
            HorizontalAlignment.Justify => "justify",
            _ => "general",
        };
    }

    private static string VerticalName(VerticalAlignment alignment)
    {
        return alignment switch
        {
            VerticalAlignment.Center => "center",
            VerticalAlignment.Top => "top",
            _ => "bottom",
        };
    }


    private static string Text(int number)
    {
        return number.ToString(CultureInfo.InvariantCulture);
    }

    private readonly record struct FontKey(bool Bold, bool Italic, bool Underline, string? Color, double Size, string Name)
    {
        public bool Strike { get; init; }

        public bool DoubleUnderline { get; init; }
    }

    private readonly record struct CellFormat(int FontId, int FillId, int FormatId, HorizontalAlignment Horizontal, VerticalAlignment Vertical, bool Wrap, bool Unlocked, bool HideFormula)
    {
        public int BorderId { get; init; }

        public int XfId { get; init; }

        public int Indent { get; init; }

        /// <summary>Excel's textRotation: 0 to 90 up, 91 to 180 down, 255 vertical.</summary>
        public int Rotation { get; init; }

        public bool Shrink { get; init; }

        public bool Checkbox { get; init; }
    }

    /// <summary>A cellStyleXfs entry of a named style; DefaultFont says the style leaves the font alone (applyFont="0").</summary>
    private readonly record struct StyleFormat(int FormatId, int FontId, int FillId, int BorderId, bool DefaultFont);

    /// <summary>A named style's cellStyleXfs index and the ids a cell format in it takes.</summary>
    private readonly record struct NamedEntry(int XfId, int FontId, int FillId, int BorderId, int FormatId)
    {
        public static NamedEntry None => new(0, 0, 0, 0, 0);
    }
}
