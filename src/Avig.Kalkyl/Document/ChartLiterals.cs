using System.Xml.Linq;

namespace Avig.Kalkyl.Document;

/// <summary>
/// For <see cref="Workbook.RemoveActiveContent"/>: the series of a chart drawn from another
/// workbook keep the values Excel cached for them, as fixed values. A numRef becomes a numLit,
/// a strRef a strLit (a series name becomes plain text), so the chart shows what it showed and
/// no longer points at a workbook that is gone.
/// </summary>
internal static class ChartLiterals
{
    public static void Convert(XElement chart)
    {
        foreach (XElement reference in chart.Descendants().Where(IsExternalReference).ToList())
        {
            XNamespace chartNamespace = reference.Name.Namespace;

            switch (reference.Name.LocalName)
            {
                case "numRef":
                    reference.ReplaceWith(Literal(chartNamespace + "numLit", reference.Element(chartNamespace + "numCache")));

                    break;

                case "strRef" when reference.Parent?.Name.LocalName == "tx":
                    string text = reference.Element(chartNamespace + "strCache")?.Elements(chartNamespace + "pt").FirstOrDefault()?.Element(chartNamespace + "v")?.Value ?? string.Empty;
                    reference.ReplaceWith(new XElement(chartNamespace + "v", text));

                    break;

                case "strRef":
                    reference.ReplaceWith(Literal(chartNamespace + "strLit", reference.Element(chartNamespace + "strCache")));

                    break;

                case "multiLvlStrRef":
                    // Only one level can be kept as a list of text: the one nearest the axis.
                    XElement? cache = reference.Element(chartNamespace + "multiLvlStrCache");
                    XElement level = new(chartNamespace + "strCache", cache?.Element(chartNamespace + "ptCount"), cache?.Elements(chartNamespace + "lvl").FirstOrDefault()?.Elements(chartNamespace + "pt"));
                    reference.ReplaceWith(Literal(chartNamespace + "strLit", level));

                    break;
            }
        }
    }

    /// <summary>A reference whose formula names another workbook: [1]Data!$A$1, or ['file:///…']Data!$A$1.</summary>
    private static bool IsExternalReference(XElement element)
    {
        if (element.Name.LocalName is not ("numRef" or "strRef" or "multiLvlStrRef"))
        {
            return false;
        }

        string formula = element.Element(element.Name.Namespace + "f")?.Value ?? string.Empty;

        return formula.Contains('[', StringComparison.Ordinal) == true;
    }

    /// <summary>A literal with what the cache holds: the format code, the count and the points, in schema order.</summary>
    private static XElement Literal(XName name, XElement? cache)
    {
        XElement literal = new(name);

        if (cache is null)
        {
            literal.Add(new XElement(name.Namespace + "ptCount", new XAttribute("val", "0")));

            return literal;
        }

        foreach (string part in new[] { "formatCode", "ptCount" })
        {
            if (cache.Element(name.Namespace + part) is XElement element)
            {
                literal.Add(new XElement(element));
            }
        }

        literal.Add(cache.Elements(name.Namespace + "pt").Select(point => new XElement(point)));

        return literal;
    }
}
