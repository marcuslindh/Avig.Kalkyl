using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// Excel 365's checkboxes in cells: a cell format points with &lt;xfpb:xfComplement i="N"/&gt; at entry N
/// of the XFComplements bag in the feature property bag part, which leads through an XFComplement
/// bag and an XFControls bag to a Checkbox bag. Written as Excel writes it for a new file (facit:
/// Range.CellControl.SetCheckbox via COM); in an opened file the file's own chain is used, or one is
/// added to its part.
/// </summary>
internal static class FeaturePropertyBags
{
    public const string Relationship = "http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag";
    public const string ContentType = "application/vnd.ms-excel.featurepropertybag+xml";
    public const string Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag";
    public const string ExtensionUri = "{C7286773-470A-42A8-94C5-96B5CB345126}";
    public const string DefaultTarget = "featurePropertyBag/featurePropertyBag.xml";

    /// <summary>The part of a new file, with the checkbox as entry 0.</summary>
    public const string NewPart = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <FeaturePropertyBags xmlns="http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>
        """;

    private static readonly XNamespace Bags = Namespace;

    /// <summary>Whether a relationship type is the feature property bag part's.</summary>
    public static bool IsRelationship(string type)
    {
        return type.EndsWith("/FeaturePropertyBag", StringComparison.OrdinalIgnoreCase) == true;
    }

    public static async Task<XDocument> LoadAsync(ZipArchiveEntry entry, CancellationToken cancellationToken)
    {
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);

        return await XDocument.LoadAsync(reader, LoadOptions.None, cancellationToken);
    }

    /// <summary>The xfComplement indexes that are checkboxes in a part.</summary>
    public static HashSet<int> CheckboxComplements(XDocument document)
    {
        List<XElement> bags = Bagged(document);
        HashSet<int> found = [];
        List<int> mapped = Mapped(bags);

        for (int index = 0; index < mapped.Count; index++)
        {
            if (IsCheckbox(bags, mapped[index]) == true)
            {
                found.Add(index);
            }
        }

        return found;
    }

    /// <summary>Adds a checkbox chain to a part and returns its xfComplement index.</summary>
    public static int AddCheckbox(XDocument document)
    {
        XElement root = document.Root ?? throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the feature property bag part is empty.");
        List<XElement> bags = Bagged(document);
        XElement? complements = bags.Find(bag => (string?)bag.Attribute("type") == "XFComplements");
        int first = bags.Count;

        // The new bags go before the XFComplements bag, which Excel writes last; it and every bag
        // after it move up three places, and the bagId values that point at them with them.
        if (complements is not null)
        {
            first = bags.IndexOf(complements);

            foreach (XElement id in root.Descendants().Where(element => element.Name.LocalName == "bagId"))
            {
                int value = Number(id);

                if (value >= first)
                {
                    id.Value = Text(value + 3);
                }
            }
        }

        XElement checkbox = new(Bags + "bag", new XAttribute("type", "Checkbox"));
        XElement controls = new(Bags + "bag", new XAttribute("type", "XFControls"), new XElement(Bags + "bagId", new XAttribute("k", "CellControl"), Text(first)));
        XElement complement = new(Bags + "bag", new XAttribute("type", "XFComplement"), new XElement(Bags + "bagId", new XAttribute("k", "XFControls"), Text(first + 1)));

        if (complements is not null)
        {
            complements.AddBeforeSelf(checkbox, controls, complement);
        }
        else
        {
            root.Add(checkbox, controls, complement);
            complements = new XElement(Bags + "bag", new XAttribute("type", "XFComplements"), new XAttribute("extRef", "XFComplementsMapperExtRef"));
            root.Add(complements);
        }

        XElement? list = complements.Elements().FirstOrDefault(element => element.Name.LocalName == "a");

        if (list is null)
        {
            list = new XElement(Bags + "a", new XAttribute("k", "MappedFeaturePropertyBags"));
            complements.Add(list);
        }

        list.Add(new XElement(list.Name.Namespace + "bagId", Text(first + 2)));

        return list.Elements().Count(element => element.Name.LocalName == "bagId") - 1;
    }

    private static List<XElement> Bagged(XDocument document)
    {
        if (document.Root is null)
        {
            return [];
        }

        return [.. document.Root.Elements().Where(element => element.Name.LocalName == "bag")];
    }

    private static List<int> Mapped(List<XElement> bags)
    {
        XElement? complements = bags.Find(bag => (string?)bag.Attribute("type") == "XFComplements");

        if (complements is null)
        {
            return [];
        }

        return [.. complements.Elements().Where(element => element.Name.LocalName == "a").Elements().Where(element => element.Name.LocalName == "bagId").Select(Number)];
    }

    /// <summary>Whether an XFComplement bag leads, through XFControls and CellControl, to a Checkbox bag.</summary>
    private static bool IsCheckbox(List<XElement> bags, int complement)
    {
        if (TryLink(bags, complement, "XFComplement", "XFControls", out int controls) == false || TryLink(bags, controls, "XFControls", "CellControl", out int control) == false)
        {
            return false;
        }

        return control >= 0 && control < bags.Count && (string?)bags[control].Attribute("type") == "Checkbox";
    }

    private static bool TryLink(List<XElement> bags, int index, string type, string key, out int target)
    {
        target = -1;

        if (index < 0 || index >= bags.Count || (string?)bags[index].Attribute("type") != type)
        {
            return false;
        }

        XElement? link = bags[index].Elements().FirstOrDefault(element => element.Name.LocalName == "bagId" && (string?)element.Attribute("k") == key);

        if (link is null)
        {
            return false;
        }

        target = Number(link);

        return true;
    }

    private static int Number(XElement element)
    {
        if (int.TryParse(element.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value) == true)
        {
            return value;
        }

        return -1;
    }

    private static string Text(int number)
    {
        return number.ToString(CultureInfo.InvariantCulture);
    }
}
