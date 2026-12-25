using System.Globalization;
using System.IO.Compression;
using System.Xml;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl.Reading;

/// <summary>
/// The cell formats (cellXfs) of a workbook turned into <see cref="Style"/> values, and whether
/// each one shows a date. Font, fill, number format, alignment and the named style (cellStyles) are
/// read, theme colours without a tint by name; borders, tinted theme colours and indexed colours are
/// not, but the document model keeps a cell's original format index, so they survive as long as the
/// cell's style is not changed. The named styles' formats and the border count are kept for the
/// registry, which reuses the file's own named styles.
/// </summary>
internal sealed class StyleTable
{
    private readonly Style[] styles;
    private readonly bool[] dates;

    private StyleTable(Style[] styles, bool[] dates, int fontCount, int fillCount, int maxFormatId, string baseFontName, double baseFontSize)
    {
        StyleFormats = [];
        NamedStyles = [];
        this.styles = styles;
        this.dates = dates;
        BaseFontName = baseFontName;
        BaseFontSize = baseFontSize;
        FontCount = fontCount;
        FillCount = fillCount;
        MaxFormatId = maxFormatId;
    }

    public static StyleTable Empty { get; } = new([], [], 0, 0, 0, "Calibri", 11);

    /// <summary>The number of cell formats in the file.</summary>
    public int CellFormatCount => styles.Length;

    /// <summary>The number of fonts in the file.</summary>
    public int FontCount { get; }

    /// <summary>The number of fills in the file.</summary>
    public int FillCount { get; }

    /// <summary>The name of the workbook's default font (the first font).</summary>
    public string BaseFontName { get; }

    /// <summary>The size of the workbook's default font.</summary>
    public double BaseFontSize { get; }

    /// <summary>The highest number format id in use, built-in or custom.</summary>
    public int MaxFormatId { get; }

    /// <summary>The number of differential formats (dxf), which conditional formatting and tables refer to by index.</summary>
    public int DifferentialFormatCount { get; private init; }

    /// <summary>The number of borders in the file.</summary>
    public int BorderCount { get; private init; }

    /// <summary>The formats of the named styles (cellStyleXfs): number format, font, fill and border ids.</summary>
    public IReadOnlyList<(int FormatId, int FontId, int FillId, int BorderId)> StyleFormats { get; private init; }

    /// <summary>The named styles (cellStyles): name, the cellStyleXfs index, and Excel's builtinId or -1.</summary>
    public IReadOnlyList<(string Name, int XfId, int BuiltinId)> NamedStyles { get; private init; }

    /// <summary>Whether the first font is plain: not bold, italic, underlined or struck through.</summary>
    public bool HasPlainFont { get; private init; } = true;

    /// <summary>Whether the first fill is no fill, as in every file but a damaged one.</summary>
    public bool HasPlainFill { get; private init; } = true;

    /// <summary>Whether the first border is no border.</summary>
    public bool HasPlainBorder { get; private init; } = true;

    /// <summary>The names of the lists the file has, the empty ones too.</summary>
    public IReadOnlySet<string> Lists { get; private init; } = new HashSet<string>(StringComparer.Ordinal);

    /// <summary>Whether the file has the lists a new named style goes into (borders, cellStyleXfs, cellStyles).</summary>
    public bool HasStyleLists { get; private init; }

    public bool IsDate(int index)
    {
        return dates.Length > 0 && dates[InRange(index, dates.Length)] == true;
    }

    /// <summary>Whether a row's or column's style attribute is one of the file's cell formats.</summary>
    public bool Has(string? index)
    {
        return int.TryParse(index, NumberStyles.None, CultureInfo.InvariantCulture, out int number) == true && number < styles.Length;
    }

    /// <summary>The index, or 0 (the default) when a damaged file has no entry with it.</summary>
    internal static int InRange(int index, int count)
    {
        if (index >= 0 && index < count)
        {
            return index;
        }

        return 0;
    }

    public Style StyleAt(int index)
    {
        if (styles.Length > 0)
        {
            return styles[InRange(index, styles.Length)];
        }

        return Style.Default;
    }

    public static async Task<StyleTable> ReadAsync(ZipArchiveEntry entry, CancellationToken cancellationToken, IReadOnlySet<int>? checkboxes = null)
    {
        Dictionary<int, string> customFormats = [];
        List<FontInfo> fonts = [];
        List<FillInfo> fills = [];
        List<CellBorder> borderList = [];
        List<FormatInfo> cellFormats = [];
        List<(int FormatId, int FontId, int FillId, int BorderId)> styleFormats = [];
        List<(string Name, int XfId, int BuiltinId)> namedStyles = [];
        int borders = 0;
        HashSet<string> lists = new(StringComparer.Ordinal);
        HashSet<string> filled = new(StringComparer.Ordinal);
        int differentialFormats = 0;
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);
        string section = string.Empty;
        int sectionDepth = -1;

        while (await reader.ReadAsync() == true)
        {
            if (section.Length > 0 && XmlParts.IsEnd(reader, sectionDepth) == true)
            {
                section = string.Empty;

                continue;
            }

            if (reader.NodeType != XmlNodeType.Element)
            {
                continue;
            }

            switch (reader.LocalName)
            {
                case "numFmt" when section == "numFmts" && reader.Depth == sectionDepth + 1:
                    if (int.TryParse(reader.GetAttribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) == true && id != 0)
                    {
                        // 0 is General in every file, and what a cell without a format of its own has.
                        customFormats[id] = reader.GetAttribute("formatCode") ?? string.Empty;
                    }

                    break;

                case "numFmts" or "fonts" or "fills" or "cellXfs" or "dxfs" or "borders" or "cellStyleXfs" or "cellStyles" when reader.Depth == 1:
                    // Only the first list counts when a damaged file has two; the second is not written back.
                    if (lists.Add(reader.LocalName) == true && reader.IsEmptyElement == false)
                    {
                        section = reader.LocalName;
                        sectionDepth = reader.Depth;
                        filled.Add(section);
                    }

                    break;

                case "border" when section == "borders" && reader.Depth == sectionDepth + 1:
                    borders++;
                    borderList.Add(await ReadBorderAsync(reader));

                    break;

                case "xf" when section == "cellStyleXfs" && reader.Depth == sectionDepth + 1:
                    styleFormats.Add((ReadInt(reader, "numFmtId"), ReadInt(reader, "fontId"), ReadInt(reader, "fillId"), ReadInt(reader, "borderId")));

                    break;

                case "cellStyle" when section == "cellStyles" && reader.Depth == sectionDepth + 1:
                    int builtinId = -1;

                    if (int.TryParse(reader.GetAttribute("builtinId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int builtin) == true)
                    {
                        builtinId = builtin;
                    }

                    namedStyles.Add((reader.GetAttribute("name") ?? string.Empty, ReadInt(reader, "xfId"), builtinId));

                    break;

                case "font" when section == "fonts" && reader.Depth == sectionDepth + 1:
                    fonts.Add(await ReadFontAsync(reader));

                    break;

                case "fill" when section == "fills" && reader.Depth == sectionDepth + 1:
                    fills.Add(await ReadFillAsync(reader));

                    break;

                case "xf" when section == "cellXfs" && reader.Depth == sectionDepth + 1:
                    cellFormats.Add(await ReadCellFormatAsync(reader));

                    break;

                case "dxf" when section == "dxfs" && reader.Depth == sectionDepth + 1:
                    differentialFormats++;

                    break;
            }
        }

        return Build(customFormats, fonts, fills, cellFormats, differentialFormats, namedStyles, (borders, styleFormats, filled.Contains("borders") == true && filled.Contains("cellStyleXfs") == true && filled.Contains("cellStyles") == true, lists), borderList, checkboxes ?? new HashSet<int>());
    }

    private static StyleTable Build(Dictionary<int, string> customFormats, List<FontInfo> fonts, List<FillInfo> fills, List<FormatInfo> cellFormats, int differentialFormats, List<(string Name, int XfId, int BuiltinId)> namedStyles, (int Borders, List<(int FormatId, int FontId, int FillId, int BorderId)> StyleFormats, bool HasLists, HashSet<string> Names) lists, List<CellBorder> borderList, IReadOnlySet<int> checkboxes)
    {
        Style[] styles = new Style[cellFormats.Count];
        bool[] dates = new bool[cellFormats.Count];
        FontInfo baseFont = new(false, false, false, null, null, null);

        if (fonts.Count > 0)
        {
            baseFont = fonts[0];
        }

        // What the font does not say is written into the fonts that are added.
        baseFont = baseFont with { Size = baseFont.Size ?? 11, Name = baseFont.Name ?? "Calibri" };

        int maxFormatId = 0;

        foreach (int customId in customFormats.Keys)
        {
            maxFormatId = Math.Max(maxFormatId, Sensible(customId));
        }

        for (int index = 0; index < cellFormats.Count; index++)
        {
            FormatInfo format = cellFormats[index];
            maxFormatId = Math.Max(maxFormatId, Sensible(format.FormatId));
            string? code = null;

            if (customFormats.TryGetValue(format.FormatId, out string? custom) == true)
            {
                code = custom;
                dates[index] = NumberFormats.IsDateFormat(custom);
            }
            else
            {
                if (NumberFormats.TryGetBuiltIn(format.FormatId, out string builtIn) == true)
                {
                    code = builtIn;
                }

                dates[index] = NumberFormats.IsDateId(format.FormatId);
            }

            if (code is not null && string.Equals(code, "General", StringComparison.OrdinalIgnoreCase) == true)
            {
                code = null;
            }

            FontInfo font = baseFont;

            if (format.FontId >= 0 && format.FontId < fonts.Count)
            {
                font = fonts[format.FontId];
            }

            FillInfo fill = default;

            if (fills.Count > 0)
            {
                fill = fills[InRange(format.FillId, fills.Count)];
            }

            CellBorder? border = null;

            if (format.BorderId > 0 && format.BorderId < borderList.Count && borderList[format.BorderId].IsEmpty == false)
            {
                border = borderList[format.BorderId];
            }

            // Excel's textRotation: 0 to 90 up, 91 to 180 down, 255 the letters stacked.
            int rotation = 0;

            if (format.Rotation is > 0 and <= 90)
            {
                rotation = format.Rotation;
            }
            else if (format.Rotation is > 90 and <= 180)
            {
                rotation = 90 - format.Rotation;
            }

            NamedStyle? named = NamedOf(InRange(format.XfId, lists.StyleFormats.Count), namedStyles);
            FontInfo reference = baseFont;

            // A cell whose font is not its named style's has a font of its own, also when it is the workbook's: a
            // changed cell would otherwise get the named style's.
            if (named is not null && lists.StyleFormats[format.XfId].FontId is int styleFont && styleFont >= 0 && styleFont < fonts.Count)
            {
                reference = fonts[styleFont];
            }

            Style style = new()
            {
                Bold = font.Bold,
                Italic = font.Italic,
                Underline = font.Underline && font.DoubleUnderline == false,
                DoubleUnderline = font.DoubleUnderline,
                Strikethrough = font.Strike,
                FontColor = Different(font.Color, baseFont.Color),
                FontSize = OwnSize(font, baseFont, reference),
                FontName = OwnName(font, baseFont, reference),
                Background = fill.Background,
                Pattern = fill.Pattern,
                PatternColor = fill.PatternColor,
                Border = border,
                Indent = Math.Clamp(format.Indent, 0, 250),
                TextRotation = rotation,
                VerticalText = format.Rotation == 255,
                ShrinkToFit = format.Shrink,
                NumberFormat = code,
                Horizontal = format.Horizontal,
                Vertical = format.Vertical,
                WrapText = format.Wrap,
                Unlocked = format.Unlocked,
                HideFormula = format.HideFormula,
                Checkbox = format.Complement >= 0 && checkboxes.Contains(format.Complement) == true,
                NamedStyle = named,
            };

            styles[index] = Intern(style);
        }

        return new StyleTable(styles, dates, fonts.Count, fills.Count, maxFormatId, baseFont.Name, baseFont.Size.Value)
        {
            DifferentialFormatCount = differentialFormats,
            BorderCount = lists.Borders,
            StyleFormats = lists.StyleFormats,
            NamedStyles = namedStyles,
            HasStyleLists = lists.HasLists,
            Lists = lists.Names,
            HasPlainFont = baseFont is { Bold: false, Italic: false, Underline: false, DoubleUnderline: false, Strike: false },
            HasPlainFill = fills.Count == 0 || fills[0] == default,
            HasPlainBorder = borderList.Count == 0 || borderList[0].IsEmpty == true,
        };
    }

    /// <summary>A number format id to count on from: 0 for one so high (in a damaged file) that there is no room after it.</summary>
    private static int Sensible(int formatId)
    {
        if (formatId > int.MaxValue / 2)
        {
            return 0;
        }

        return formatId;
    }

    /// <summary>The named style of a cell format's xfId; null for Normal or an xfId no cellStyle names.</summary>
    private static NamedStyle? NamedOf(int xfId, List<(string Name, int XfId, int BuiltinId)> namedStyles)
    {
        NamedStyle? named = null;

        if (xfId > 0)
        {
            int index = namedStyles.FindIndex(style => style.XfId == xfId);

            if (index >= 0 && namedStyles[index].Name.Length > 0)
            {
                named = NamedStyle.FromFile(namedStyles[index].Name, namedStyles[index].BuiltinId);
            }
        }

        return named;
    }

    /// <summary>The size a cell's font has by itself: null for the workbook's, unless the cell's named style has another font.</summary>
    private static double? OwnSize(FontInfo font, FontInfo baseFont, FontInfo styleFont)
    {
        double size = font.Size ?? 11;

        if (size == (styleFont.Size ?? 11) && (font.Name ?? "Calibri") == (styleFont.Name ?? "Calibri"))
        {
            return DifferentSize(size, baseFont.Size);
        }

        return size;
    }

    /// <summary>As <see cref="OwnSize"/>, for the font's name.</summary>
    private static string? OwnName(FontInfo font, FontInfo baseFont, FontInfo styleFont)
    {
        string name = font.Name ?? "Calibri";

        if ((font.Size ?? 11) == (styleFont.Size ?? 11) && name == (styleFont.Name ?? "Calibri"))
        {
            return Different(name, baseFont.Name);
        }

        return name;
    }

    /// <summary>The unstyled style shares the one <see cref="Style.Default"/> instance.</summary>
    private static Style Intern(Style style)
    {
        if (style.Equals(Style.Default) == true)
        {
            return Style.Default;
        }

        return style;
    }

    private static string? Different(string? value, string? baseValue)
    {
        string? result = value;

        if (string.Equals(value, baseValue, StringComparison.OrdinalIgnoreCase) == true)
        {
            result = null;
        }

        return result;
    }

    private static double? DifferentSize(double? value, double? baseValue)
    {
        double? result = value;

        if (value == baseValue)
        {
            result = null;
        }

        return result;
    }

    private static async Task<FontInfo> ReadFontAsync(XmlReader reader)
    {
        bool bold = false;
        bool italic = false;
        bool underline = false;
        bool doubleUnderline = false;
        bool strike = false;
        string? color = null;
        double? size = null;
        string? name = null;

        if (reader.IsEmptyElement == true)
        {
            return new FontInfo(bold, italic, underline, color, size, name) { Strike = strike, DoubleUnderline = doubleUnderline };
        }

        int depth = reader.Depth;

        while (await reader.ReadAsync() == true && XmlParts.IsEnd(reader, depth) == false)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                continue;
            }

            string? value = reader.GetAttribute("val");

            switch (reader.LocalName)
            {
                case "b":
                    bold = IsOn(value);

                    break;

                case "i":
                    italic = IsOn(value);

                    break;

                case "u":
                    underline = value is null || string.Equals(value, "none", StringComparison.Ordinal) == false;
                    doubleUnderline = value is "double" or "doubleAccounting";

                    break;

                case "strike":
                    strike = IsOn(value);

                    break;

                case "sz":
                    // A size Excel cannot show (it allows 1 to 409 points) is left out, as Style would refuse it.
                    if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double points) == true && points >= 1 && points <= 409)
                    {
                        size = points;
                    }

                    break;

                case "color":
                    if (TryReadColor(reader, out string read) == true)
                    {
                        color = read;
                    }

                    break;

                case "name":
                    name = value;

                    break;
            }
        }

        return new FontInfo(bold, italic, underline, color, size, name) { Strike = strike, DoubleUnderline = doubleUnderline };
    }

    /// <summary>A fill: solid (its fgColor the background), a pattern (fgColor the pattern's colour, bgColor the background), or none.</summary>
    private static async Task<FillInfo> ReadFillAsync(XmlReader reader)
    {
        FillInfo fill = default;

        if (reader.IsEmptyElement == true)
        {
            return fill;
        }

        int depth = reader.Depth;
        CellPattern? pattern = null;

        while (await reader.ReadAsync() == true && XmlParts.IsEnd(reader, depth) == false)
        {
            if (XmlParts.IsElement(reader, "patternFill") == true)
            {
                pattern = null;

                if (TryGetPattern(reader.GetAttribute("patternType"), out CellPattern read) == true)
                {
                    pattern = read;
                }
            }
            else if (XmlParts.IsElement(reader, "fgColor") == true && pattern is CellPattern foreground && TryReadColor(reader, out string read) == true)
            {
                if (foreground == CellPattern.Solid)
                {
                    fill = fill with { Background = read };
                }
                else
                {
                    fill = fill with { PatternColor = read };
                }
            }
            else if (XmlParts.IsElement(reader, "bgColor") == true && pattern is CellPattern background && background != CellPattern.Solid && TryReadColor(reader, out string behind) == true)
            {
                fill = fill with { Background = behind };
            }
        }

        if (pattern is CellPattern found && found != CellPattern.Solid)
        {
            fill = fill with { Pattern = found };
        }

        return fill;
    }

    /// <summary>The pattern of a patternType; false for none (the gray125 Excel puts second in every file is a pattern like any other).</summary>
    private static bool TryGetPattern(string? type, out CellPattern pattern)
    {
        foreach (CellPattern candidate in Enum.GetValues<CellPattern>())
        {
            if (string.Equals(Writing.StyleRegistry.PatternName(candidate), type, StringComparison.Ordinal) == true)
            {
                pattern = candidate;

                return true;
            }
        }

        pattern = CellPattern.Solid;

        return false;
    }

    /// <summary>A border: each side's style and colour; empty when it has no line.</summary>
    private static async Task<CellBorder> ReadBorderAsync(XmlReader reader)
    {
        if (reader.IsEmptyElement == true)
        {
            return new CellBorder();
        }

        bool up = reader.GetAttribute("diagonalUp") is "1" or "true";
        bool down = reader.GetAttribute("diagonalDown") is "1" or "true";
        Dictionary<string, BorderLine> lines = new(StringComparer.Ordinal);
        int depth = reader.Depth;
        string side = string.Empty;
        BorderStyle style = BorderStyle.None;

        while (await reader.ReadAsync() == true && XmlParts.IsEnd(reader, depth) == false)
        {
            if (reader.NodeType != XmlNodeType.Element)
            {
                continue;
            }

            if (reader.Depth == depth + 1)
            {
                side = reader.LocalName;
                style = BorderStyleOf(reader.GetAttribute("style"));

                if (style != BorderStyle.None)
                {
                    lines[side] = new BorderLine(style);
                }
            }
            else if (reader.LocalName == "color" && style != BorderStyle.None && TryReadColor(reader, out string color) == true)
            {
                lines[side] = new BorderLine(style, color);
            }
        }

        return new CellBorder
        {
            Left = lines.GetValueOrDefault("left") ?? lines.GetValueOrDefault("start"),
            Right = lines.GetValueOrDefault("right") ?? lines.GetValueOrDefault("end"),
            Top = lines.GetValueOrDefault("top"),
            Bottom = lines.GetValueOrDefault("bottom"),
            Diagonal = lines.GetValueOrDefault("diagonal"),
            DiagonalUp = up,
            DiagonalDown = down,
        };
    }

    private static BorderStyle BorderStyleOf(string? name)
    {
        foreach (BorderStyle style in Enum.GetValues<BorderStyle>())
        {
            if (string.Equals(Writing.StyleRegistry.BorderStyleName(style), name, StringComparison.Ordinal) == true)
            {
                return style;
            }
        }

        return BorderStyle.None;
    }

    private static async Task<FormatInfo> ReadCellFormatAsync(XmlReader reader)
    {
        int formatId = ReadInt(reader, "numFmtId");
        int fontId = ReadInt(reader, "fontId");
        int fillId = ReadInt(reader, "fillId");
        int borderId = ReadInt(reader, "borderId");
        int indent = 0;
        int rotation = 0;
        bool shrink = false;
        int xfId = ReadInt(reader, "xfId");
        HorizontalAlignment horizontal = HorizontalAlignment.General;
        VerticalAlignment vertical = VerticalAlignment.Bottom;
        bool wrap = false;
        bool unlocked = false;
        bool hideFormula = false;
        int complement = -1;

        if (reader.IsEmptyElement == false)
        {
            int depth = reader.Depth;

            while (await reader.ReadAsync() == true && XmlParts.IsEnd(reader, depth) == false)
            {
                if (XmlParts.IsElement(reader, "protection") == true)
                {
                    unlocked = reader.GetAttribute("locked") is "0" or "false";
                    hideFormula = reader.GetAttribute("hidden") is "1" or "true";

                    continue;
                }

                // Excel 365's link to the feature property bags, which may make the cell a checkbox.
                if (XmlParts.IsElement(reader, "xfComplement") == true)
                {
                    if (int.TryParse(reader.GetAttribute("i"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int found) == true)
                    {
                        complement = found;
                    }

                    continue;
                }

                if (XmlParts.IsElement(reader, "alignment") == false)
                {
                    continue;
                }

                horizontal = reader.GetAttribute("horizontal") switch
                {
                    "left" => HorizontalAlignment.Left,
                    "center" => HorizontalAlignment.Center,
                    "right" => HorizontalAlignment.Right,
                    "justify" => HorizontalAlignment.Justify,
                    _ => HorizontalAlignment.General,
                };

                vertical = reader.GetAttribute("vertical") switch
                {
                    "top" => VerticalAlignment.Top,
                    "center" => VerticalAlignment.Center,
                    _ => VerticalAlignment.Bottom,
                };

                wrap = reader.GetAttribute("wrapText") is "1" or "true";
                shrink = reader.GetAttribute("shrinkToFit") is "1" or "true";
                indent = ReadInt(reader, "indent");
                rotation = ReadInt(reader, "textRotation");
            }
        }

        return new FormatInfo(formatId, fontId, fillId, horizontal, vertical, wrap, unlocked, hideFormula, xfId) { BorderId = borderId, Indent = indent, Rotation = rotation, Shrink = shrink, Complement = complement };
    }

    private static int ReadInt(XmlReader reader, string name)
    {
        int.TryParse(reader.GetAttribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out int value);

        return value;
    }

    /// <summary>A boolean font attribute such as &lt;b/&gt; or &lt;b val="0"/&gt;: no value means on.</summary>
    private static bool IsOn(string? value)
    {
        return value is null or "1" or "true";
    }

    /// <summary>
    /// The colour of the element the reader is on (color, fgColor): an ARGB colour such as FF1F4E79
    /// as #1F4E79, or a theme colour without a tint as its name in <see cref="ThemeColors"/>.
    /// Indexed colours and tinted theme colours are not read.
    /// </summary>
    internal static bool TryReadColor(XmlReader reader, out string color)
    {
        color = string.Empty;
        string? argb = reader.GetAttribute("rgb");

        if (argb is not null && (argb.Length == 8 || argb.Length == 6) && argb.All(char.IsAsciiHexDigit) == true)
        {
            color = "#" + argb[^6..].ToUpperInvariant();

            return true;
        }

        string? tint = reader.GetAttribute("tint");
        bool untinted = tint is null || (double.TryParse(tint, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) == true && value == 0);

        return untinted == true && ThemeColors.TryFromIndex(reader.GetAttribute("theme"), out color) == true;
    }

    private readonly record struct FontInfo(bool Bold, bool Italic, bool Underline, string? Color, double? Size, string? Name)
    {
        public bool Strike { get; init; }

        public bool DoubleUnderline { get; init; }
    }

    private readonly record struct FillInfo(string? Background, CellPattern Pattern, string? PatternColor);

    private readonly record struct FormatInfo(int FormatId, int FontId, int FillId, HorizontalAlignment Horizontal, VerticalAlignment Vertical, bool Wrap, bool Unlocked, bool HideFormula, int XfId)
    {
        public int BorderId { get; init; }

        public int Indent { get; init; }

        public int Rotation { get; init; }

        public bool Shrink { get; init; }

        /// <summary>The xfComplement index, or -1.</summary>
        public int Complement { get; init; }
    }
}
