using System.Globalization;
using System.Xml.Linq;

namespace Avig.Kalkyl.Internal;

/// <summary>Writes a sheet's sparkline groups: the x14 extension Excel 2010 and later keep in the sheet's extLst.</summary>
internal static class SparklineXml
{
    public const string ExtensionUri = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}";

    public static readonly XNamespace X14 = PivotXml.X14Namespace;

    public static readonly XNamespace Xm = "http://schemas.microsoft.com/office/excel/2006/main";

    /// <summary>The ext element with the groups, as Excel writes it.</summary>
    public static XElement Extension(IReadOnlyList<SparklineGroupModel> groups)
    {
        XNamespace main = Ooxml.SpreadsheetNamespace;

        return new XElement(main + "ext", new XAttribute("uri", ExtensionUri), new XAttribute(XNamespace.Xmlns + "x14", X14.NamespaceName), Groups(groups));
    }

    /// <summary>The sparklineGroups element.</summary>
    public static XElement Groups(IReadOnlyList<SparklineGroupModel> groups)
    {
        return new XElement(X14 + "sparklineGroups", new XAttribute(XNamespace.Xmlns + "xm", Xm.NamespaceName), groups.Select(Group));
    }

    /// <summary>One sparklineGroup: the attributes that differ from the schema's defaults, the eight colours, and a sparkline per cell.</summary>
    public static XElement Group(SparklineGroupModel model)
    {
        Sparklines group = model.Definition;
        XElement element = new(X14 + "sparklineGroup");

        if (group.Maximum is double maximum)
        {
            element.Add(new XAttribute("manualMax", Number(maximum)));
        }

        if (group.Minimum is double minimum)
        {
            element.Add(new XAttribute("manualMin", Number(minimum)));
        }

        if (group.LineWeight != 0.75)
        {
            element.Add(new XAttribute("lineWeight", Number(group.LineWeight)));
        }

        if (group.Type == SparklineType.Column)
        {
            element.Add(new XAttribute("type", "column"));
        }
        else if (group.Type == SparklineType.WinLoss)
        {
            element.Add(new XAttribute("type", "stacked"));
        }

        if (group.EmptyCells == SparklineEmptyCells.Gap)
        {
            element.Add(new XAttribute("displayEmptyCellsAs", "gap"));
        }
        else if (group.EmptyCells == SparklineEmptyCells.Connect)
        {
            element.Add(new XAttribute("displayEmptyCellsAs", "span"));
        }

        Flag(element, "markers", group.ShowMarkers);
        Flag(element, "high", group.ShowHigh);
        Flag(element, "low", group.ShowLow);
        Flag(element, "first", group.ShowFirst);
        Flag(element, "last", group.ShowLast);
        Flag(element, "negative", group.ShowNegative);
        Flag(element, "displayXAxis", group.ShowAxis);
        Flag(element, "displayHidden", group.ShowHidden);
        AxisType(element, "minAxisType", group.MinimumScale, group.Minimum is not null);
        AxisType(element, "maxAxisType", group.MaximumScale, group.Maximum is not null);
        element.Add(
            Color("colorSeries", group.Color),
            Color("colorNegative", group.NegativeColor),
            Color("colorAxis", group.AxisColor),
            Color("colorMarkers", group.MarkerColor),
            Color("colorFirst", group.FirstColor),
            Color("colorLast", group.LastColor),
            Color("colorHigh", group.HighColor),
            Color("colorLow", group.LowColor),
            new XElement(X14 + "sparklines", model.Items.Select(item => new XElement(X14 + "sparkline", new XElement(Xm + "f", item.Data), new XElement(Xm + "sqref", item.Cell.ToString())))));

        return element;
    }

    /// <summary>The names of the colours in a sparklineGroup, in the schema's order.</summary>
    public static readonly string[] ColorNames = ["colorSeries", "colorNegative", "colorAxis", "colorMarkers", "colorFirst", "colorLast", "colorHigh", "colorLow"];

    /// <summary>
    /// Reads a group of a file: the schema's defaults for what it leaves out, the colours as #RRGGBB (a theme
    /// colour with its tint). False for a group with no sparklines or data this cannot read (another workbook's).
    /// </summary>
    public static bool TryRead(XElement element, Theme theme, out SparklineGroupInfo group)
    {
        group = new SparklineGroupInfo(new Sparklines(SparklineType.Line, "A1"), []);
        List<SparklineCell> cells = [];
        List<SheetReference> references = [];

        foreach (XElement sparkline in Children(Child(element, "sparklines"), "sparkline"))
        {
            string data = Child(sparkline, "f")?.Value ?? string.Empty;

            if (CellAddress.TryParse(Child(sparkline, "sqref")?.Value ?? string.Empty, out CellAddress cell) == false || SheetReference.TryParse(data, out SheetReference reference) == false)
            {
                return false;
            }

            cells.Add(new SparklineCell(cell, data));
            references.Add(reference);
        }

        if (cells.Count == 0)
        {
            return false;
        }

        SparklineType type = (string?)element.Attribute("type") switch
        {
            "column" => SparklineType.Column,
            "stacked" => SparklineType.WinLoss,
            _ => SparklineType.Line,
        };

        SparklineEmptyCells empty = (string?)element.Attribute("displayEmptyCellsAs") switch
        {
            "gap" => SparklineEmptyCells.Gap,
            "span" => SparklineEmptyCells.Connect,
            _ => SparklineEmptyCells.Zero,
        };

        Sparklines settings = new(type, Block(cells, references))
        {
            ShowMarkers = IsSet(element, "markers"),
            ShowHigh = IsSet(element, "high"),
            ShowLow = IsSet(element, "low"),
            ShowFirst = IsSet(element, "first"),
            ShowLast = IsSet(element, "last"),
            ShowNegative = IsSet(element, "negative"),
            ShowAxis = IsSet(element, "displayXAxis"),
            ShowHidden = IsSet(element, "displayHidden"),
            EmptyCells = empty,
            MinimumScale = Scale(element, "minAxisType"),
            MaximumScale = Scale(element, "maxAxisType"),
        };

        if (TryNumber(element, "lineWeight", out double weight) == true && weight >= 0 && weight <= 1584)
        {
            settings = settings with { LineWeight = weight };
        }

        if ((string?)element.Attribute("minAxisType") == "custom" && TryNumber(element, "manualMin", out double minimum) == true)
        {
            settings = settings with { Minimum = minimum };
        }

        if ((string?)element.Attribute("maxAxisType") == "custom" && TryNumber(element, "manualMax", out double maximum) == true)
        {
            settings = settings with { Maximum = maximum };
        }

        settings = settings with
        {
            Color = ReadColor(element, "colorSeries", theme, settings.Color),
            NegativeColor = ReadColor(element, "colorNegative", theme, settings.NegativeColor),
            AxisColor = ReadColor(element, "colorAxis", theme, settings.AxisColor),
            MarkerColor = ReadColor(element, "colorMarkers", theme, settings.MarkerColor),
            FirstColor = ReadColor(element, "colorFirst", theme, settings.FirstColor),
            LastColor = ReadColor(element, "colorLast", theme, settings.LastColor),
            HighColor = ReadColor(element, "colorHigh", theme, settings.HighColor),
            LowColor = ReadColor(element, "colorLow", theme, settings.LowColor),
        };

        group = new SparklineGroupInfo(settings, cells) { FromFile = true };

        return true;
    }

    /// <summary>The block of cells all the sparklines show, with the first one's sheet, or the first one's data when they are not one block.</summary>
    private static string Block(List<SparklineCell> cells, List<SheetReference> references)
    {
        string? sheet = references[0].Sheet;

        if (references.Exists(reference => string.Equals(reference.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == false) == true)
        {
            return cells[0].Data;
        }

        int top = references.Min(reference => reference.Range.First.Row);
        int left = references.Min(reference => reference.Range.First.Column);
        int bottom = references.Max(reference => reference.Range.Last.Row);
        int right = references.Max(reference => reference.Range.Last.Column);
        long covered = references.Sum(reference => (long)reference.Range.RowCount * reference.Range.ColumnCount);

        if (covered != (long)(bottom - top + 1) * (right - left + 1))
        {
            return cells[0].Data;
        }

        string block = new CellRange(new CellAddress(top, left), new CellAddress(bottom, right)).ToString();

        if (sheet is null)
        {
            return block;
        }

        return Formulas.FormulaLexer.QuoteSheet(sheet) + "!" + block;
    }

    private static string ReadColor(XElement group, string name, Theme theme, string fallback)
    {
        XElement? color = Child(group, name);

        if (color is null)
        {
            return fallback;
        }

        string? hex = null;

        if ((string?)color.Attribute("rgb") is string rgb && rgb.Length == 8)
        {
            hex = "#" + rgb[2..];
        }
        else if (ThemeColors.TryFromIndex((string?)color.Attribute("theme"), out string themeColor) == true)
        {
            hex = theme.ColorOf(themeColor);
            double.TryParse((string?)color.Attribute("tint"), NumberStyles.Float, CultureInfo.InvariantCulture, out double tint);
            hex = Tint(hex, tint);
        }

        if (hex is null || hex.Length != 7 || int.TryParse(hex.AsSpan(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _) == false)
        {
            return fallback;
        }

        return hex.ToUpperInvariant();
    }

    /// <summary>A colour lightened (tint above 0) or darkened (below 0) as Excel applies a tint: on the luminance.</summary>
    private static string Tint(string hex, double tint)
    {
        if (tint == 0 || double.IsFinite(tint) == false)
        {
            return hex;
        }

        double red = int.Parse(hex.AsSpan(1, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255.0;
        double green = int.Parse(hex.AsSpan(3, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255.0;
        double blue = int.Parse(hex.AsSpan(5, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture) / 255.0;
        double max = Math.Max(red, Math.Max(green, blue));
        double min = Math.Min(red, Math.Min(green, blue));
        double lightness = (max + min) / 2;
        double hue = 0;
        double saturation = 0;

        if (max != min)
        {
            double delta = max - min;
            saturation = delta / (1 - Math.Abs((2 * lightness) - 1));

            if (max == red)
            {
                hue = ((green - blue) / delta % 6 + 6) % 6;
            }
            else if (max == green)
            {
                hue = ((blue - red) / delta) + 2;
            }
            else
            {
                hue = ((red - green) / delta) + 4;
            }
        }

        if (tint < 0)
        {
            lightness *= 1 + tint;
        }
        else
        {
            lightness = (lightness * (1 - tint)) + tint;
        }

        double chroma = (1 - Math.Abs((2 * lightness) - 1)) * saturation;
        double second = chroma * (1 - Math.Abs((hue % 2) - 1));
        double match = lightness - (chroma / 2);
        (double redPart, double greenPart, double bluePart) = ((int)hue) switch
        {
            0 => (chroma, second, 0.0),
            1 => (second, chroma, 0.0),
            2 => (0.0, chroma, second),
            3 => (0.0, second, chroma),
            4 => (second, 0.0, chroma),
            _ => (chroma, 0.0, second),
        };

        return "#" + Byte(redPart + match) + Byte(greenPart + match) + Byte(bluePart + match);
    }

    private static string Byte(double value)
    {
        return ((int)Math.Round(Math.Clamp(value, 0, 1) * 255)).ToString("X2", CultureInfo.InvariantCulture);
    }

    private static bool IsSet(XElement element, string name)
    {
        return (string?)element.Attribute(name) is "1" or "true";
    }

    private static SparklineScale Scale(XElement element, string name)
    {
        if ((string?)element.Attribute(name) == "group")
        {
            return SparklineScale.Group;
        }

        return SparklineScale.Individual;
    }

    private static bool TryNumber(XElement element, string name, out double value)
    {
        return double.TryParse((string?)element.Attribute(name), NumberStyles.Float, CultureInfo.InvariantCulture, out value) == true && double.IsFinite(value) == true;
    }

    private static XElement? Child(XElement? parent, string name)
    {
        return parent?.Elements().FirstOrDefault(child => child.Name.LocalName == name);
    }

    private static IEnumerable<XElement> Children(XElement? parent, string name)
    {
        return parent?.Elements().Where(child => child.Name.LocalName == name) ?? [];
    }

    private static void Flag(XElement element, string name, bool value)
    {
        if (value == true)
        {
            element.Add(new XAttribute(name, "1"));
        }
    }

    private static void AxisType(XElement element, string name, SparklineScale scale, bool custom)
    {
        if (custom == true)
        {
            element.Add(new XAttribute(name, "custom"));
        }
        else if (scale == SparklineScale.Group)
        {
            element.Add(new XAttribute(name, "group"));
        }
    }

    private static XElement Color(string name, string color)
    {
        return new XElement(X14 + name, new XAttribute("rgb", "FF" + color[1..]));
    }

    private static string Number(double value)
    {
        return value.ToString("R", CultureInfo.InvariantCulture);
    }
}