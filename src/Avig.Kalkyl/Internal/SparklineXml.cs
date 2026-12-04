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