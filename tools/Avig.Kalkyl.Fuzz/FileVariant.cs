using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// Writes a workbook in another way that means exactly the same. Each rewrite is something ECMA-376 or XML says makes no
/// difference and that some program does: other prefixes, no cell addresses, texts in the cells, parts under other names.
/// </summary>
internal sealed class FileVariant
{
    private const string PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    private const string ContentTypes = "[Content_Types].xml";
    private static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    private static readonly XNamespace Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly XNamespace Types = "http://schemas.openxmlformats.org/package/2006/content-types";

    /// <summary>The attributes of the main namespace that are true or false, and nothing else, wherever they stand.</summary>
    private static readonly HashSet<string> Flags =
    [
        "hidden", "customWidth", "customHeight", "customFormat", "bestFit", "collapsed", "applyNumberFormat", "applyFont", "applyFill",
        "applyBorder", "applyAlignment", "applyProtection", "wrapText", "shrinkToFit", "locked", "quotePrefix", "showGridLines",
        "showRowColHeaders", "showZeros", "rightToLeft", "tabSelected", "date1904", "allowBlank", "showInputMessage", "showErrorMessage",
        "summaryBelow", "summaryRight", "fitToPage", "stopIfTrue",
    ];

    /// <summary>What the strict form of the format calls each namespace.</summary>
    private static readonly (string Transitional, string Strict)[] StrictNames =
    [
        ("http://schemas.openxmlformats.org/spreadsheetml/2006/main", "http://purl.oclc.org/ooxml/spreadsheetml/main"),
        ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties", "http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties"),
        ("http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties", "http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties"),
        ("http://schemas.openxmlformats.org/officeDocument/2006/relationships", "http://purl.oclc.org/ooxml/officeDocument/relationships"),
        ("http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing", "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing"),
        ("http://schemas.openxmlformats.org/drawingml/2006/chart", "http://purl.oclc.org/ooxml/drawingml/chart"),
        ("http://schemas.openxmlformats.org/drawingml/2006/main", "http://purl.oclc.org/ooxml/drawingml/main"),
    ];

    private readonly List<(string Name, byte[] Data)> others = [];
    private readonly List<(string Name, XDocument Document)> parts = [];
    private readonly Random random;
    private Encoding encoding = new UTF8Encoding(false);
    private bool reversed;
    private bool stored;

    private FileVariant(Random random)
    {
        this.random = random;
    }

    /// <summary>Every rewrite, in the order they are done: the ones on names come last, since the others look parts up.</summary>
    public static IReadOnlyList<(string Name, Action<FileVariant> Do)> Rewrites { get; } =
    [
        ("no addresses", variant => variant.DropAddresses()),
        ("texts in the cells", variant => variant.InlineTexts()),
        ("shared strings in another order", variant => variant.ShuffleTexts()),
        ("styles in another order", variant => variant.ReverseStyles()),
        ("flags as true and false", variant => variant.WordFlags()),
        ("numbers with an exponent", variant => variant.RewriteNumbers()),
        ("columns split", variant => variant.SplitColumns()),
        ("no hints", variant => variant.DropHints()),
        ("defaults written out", variant => variant.WriteDefaults()),
        ("attributes in another order", variant => variant.ReverseAttributes()),
        ("another prefix", variant => variant.ChangePrefixes()),
        ("white space", variant => variant.AddWhitespace(false)),
        ("comments", variant => variant.AddWhitespace(true)),
        ("texts as CDATA", variant => variant.UseCData()),
        ("other relationship ids", variant => variant.RenameIds()),
        ("absolute targets", variant => variant.MoveParts(false)),
        ("parts under other names", variant => variant.MoveParts(true)),
        ("a content type per part", variant => variant.OverrideTypes()),
        ("content types by extension", variant => variant.DefaultTypes()),
        ("UTF-16", variant => variant.encoding = Encoding.Unicode),
        ("UTF-8 with a byte order mark", variant => variant.encoding = new UTF8Encoding(true)),
        ("entries in another order", variant => variant.reversed = true),
        ("entries not compressed", variant => variant.stored = true),
    ];

    /// <summary>The file with the rewrites whose bit is set, or the file as it is when it cannot be taken apart.</summary>
    public static byte[] Write(byte[] file, uint rewrites, int seed)
    {
        if (FileDamage.TryUnpack(file, out List<(string Name, byte[] Data)> entries) == false)
        {
            return file;
        }

        FileVariant variant = new(new Random(seed));

        foreach ((string name, byte[] data) in entries)
        {
            if (FileDamage.IsXml(name) == true && name.EndsWith(".vml", StringComparison.OrdinalIgnoreCase) == false && TryLoad(data, out XDocument? document) == true)
            {
                variant.parts.Add((name, document));
            }
            else
            {
                variant.others.Add((name, data));
            }
        }

        for (int index = 0; index < Rewrites.Count; index++)
        {
            if ((rewrites & (1u << index)) != 0)
            {
                Rewrites[index].Do(variant);
            }
        }

        return variant.Pack();
    }

    /// <summary>The file in the strict form: other namespaces, the same elements.</summary>
    public static byte[] WriteStrict(byte[] file)
    {
        if (FileDamage.TryUnpack(file, out List<(string Name, byte[] Data)> entries) == false)
        {
            return file;
        }

        for (int index = 0; index < entries.Count; index++)
        {
            if (FileDamage.IsXml(entries[index].Name) == false)
            {
                continue;
            }

            // Another rewrite may have written the part in UTF-16.
            Encoding encoding = new UTF8Encoding(false);

            if (entries[index].Data.AsSpan().StartsWith(Encoding.Unicode.Preamble) == true)
            {
                encoding = Encoding.Unicode;
            }

            string text = encoding.GetString(entries[index].Data);

            foreach ((string transitional, string strict) in StrictNames)
            {
                text = text.Replace(transitional, strict, StringComparison.Ordinal);
            }

            entries[index] = (entries[index].Name, encoding.GetBytes(text));
        }

        return FileDamage.Pack(entries);
    }

    private static bool TryLoad(byte[] data, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out XDocument? document)
    {
        document = null;

        try
        {
            document = XDocument.Load(new MemoryStream(data), LoadOptions.PreserveWhitespace);

            return true;
        }
        catch (XmlException)
        {
            return false;
        }
    }

    private byte[] Pack()
    {
        List<(string Name, byte[] Data)> entries = [.. others];

        foreach ((string name, XDocument document) in parts)
        {
            using MemoryStream output = new();

            using (XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Encoding = encoding, NewLineHandling = NewLineHandling.Entitize }))
            {
                document.Save(writer);
            }

            entries.Add((name, output.ToArray()));
        }

        entries.Sort((left, right) => string.CompareOrdinal(left.Name, right.Name));

        if (reversed == true)
        {
            entries.Reverse();
        }

        if (stored == false)
        {
            return FileDamage.Pack(entries);
        }

        using MemoryStream file = new();

        using (ZipArchive archive = new(file, ZipArchiveMode.Create, true))
        {
            foreach ((string name, byte[] data) in entries)
            {
                using Stream stream = archive.CreateEntry(name, CompressionLevel.NoCompression).Open();
                stream.Write(data);
            }
        }

        return file.ToArray();
    }

    private IEnumerable<XElement> Roots(string name)
    {
        return parts.Select(part => part.Document.Root!).Where(root => root.Name == Main + name);
    }

    private IEnumerable<XElement> Cells => Roots("worksheet").SelectMany(sheet => sheet.Elements(Main + "sheetData").Elements(Main + "row").Elements(Main + "c"));

    /// <summary>A row or cell without an address comes after the one before it, so it can be left out where that is so.</summary>
    private void DropAddresses()
    {
        foreach (XElement data in Roots("worksheet").Elements(Main + "sheetData"))
        {
            int row = 0;

            foreach (XElement line in data.Elements(Main + "row"))
            {
                int number = (int?)line.Attribute("r") ?? row + 1;

                if (number == row + 1)
                {
                    line.Attribute("r")?.Remove();
                }

                row = number;
                int column = -1;

                foreach (XElement cell in line.Elements(Main + "c"))
                {
                    int place = column + 1;

                    if ((string?)cell.Attribute("r") is string address && CellAddress.Parse(address).IsSuccess(out CellAddress parsed) == true)
                    {
                        place = parsed.Column;
                    }

                    if (place == column + 1)
                    {
                        cell.Attribute("r")?.Remove();
                    }

                    column = place;
                }
            }
        }
    }

    private void InlineTexts()
    {
        if (Roots("sst").FirstOrDefault() is not XElement table)
        {
            return;
        }

        List<XElement> texts = [.. table.Elements(Main + "si")];

        foreach (XElement cell in Cells)
        {
            XElement? value = cell.Element(Main + "v");

            if ((string?)cell.Attribute("t") != "s" || value is null || int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) == false || index < 0 || index >= texts.Count)
            {
                continue;
            }

            cell.SetAttributeValue("t", "inlineStr");
            value.ReplaceWith(new XElement(Main + "is", texts[index].Nodes()));
        }
    }

    private void ShuffleTexts()
    {
        if (Roots("sst").FirstOrDefault() is not XElement table)
        {
            return;
        }

        XElement[] texts = [.. table.Elements(Main + "si")];
        int[] order = [.. Enumerable.Range(0, texts.Length)];
        random.Shuffle(order);
        table.Elements(Main + "si").Remove();
        int[] places = new int[order.Length];

        for (int index = 0; index < order.Length; index++)
        {
            places[order[index]] = index;
        }

        table.AddFirst(order.Select(index => texts[index]));

        foreach (XElement cell in Cells)
        {
            if ((string?)cell.Attribute("t") == "s" && cell.Element(Main + "v") is XElement value && int.TryParse(value.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int index) == true && index >= 0 && index < places.Length)
            {
                value.Value = places[index].ToString(CultureInfo.InvariantCulture);
            }
        }
    }

    /// <summary>All but the first, which is what a cell without a style has.</summary>
    private void ReverseStyles()
    {
        if (Roots("styleSheet").Elements(Main + "cellXfs").FirstOrDefault() is not XElement formats)
        {
            return;
        }

        XElement[] list = [.. formats.Elements(Main + "xf")];

        if (list.Length < 3)
        {
            return;
        }

        list[0].NodesAfterSelf().Remove();
        formats.Add(list.Skip(1).Reverse());
        IEnumerable<XAttribute?> uses = Cells.Select(cell => cell.Attribute("s"))
            .Concat(Roots("worksheet").Elements(Main + "sheetData").Elements(Main + "row").Select(row => row.Attribute("s")))
            .Concat(Roots("worksheet").Elements(Main + "cols").Elements(Main + "col").Select(column => column.Attribute("style")));

        foreach (XAttribute? use in uses.ToList())
        {
            if (use is not null && int.TryParse(use.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int style) == true && style > 0 && style < list.Length)
            {
                use.Value = (list.Length - style).ToString(CultureInfo.InvariantCulture);
            }
        }
    }

    private void WordFlags()
    {
        foreach (XAttribute flag in parts.SelectMany(part => part.Document.Descendants()).Where(element => element.Name.Namespace == Main).Attributes())
        {
            if (Flags.Contains(flag.Name.ToString()) == true)
            {
                flag.Value = flag.Value switch
                {
                    "1" => "true",
                    "0" => "false",
                    "true" => "1",
                    "false" => "0",
                    _ => flag.Value,
                };
            }
        }
    }

    private void RewriteNumbers()
    {
        string[] endings = [".0", "E0", "e+00", ".00E+0"];

        foreach (XElement cell in Cells)
        {
            string type = (string?)cell.Attribute("t") ?? "n";

            if (type == "n" && cell.Element(Main + "v") is XElement value && value.Value.Length is > 0 and < 15 && value.Value.All(char.IsAsciiDigit) == true)
            {
                value.Value += endings[random.Next(endings.Length)];
            }
        }
    }

    private void SplitColumns()
    {
        foreach (XElement column in Roots("worksheet").Elements(Main + "cols").Elements(Main + "col").ToList())
        {
            int first = (int?)column.Attribute("min") ?? 0;
            int last = (int?)column.Attribute("max") ?? 0;

            if (last <= first)
            {
                continue;
            }

            int middle = random.Next(first, last);
            XElement second = new(column);
            column.SetAttributeValue("max", middle);
            second.SetAttributeValue("min", middle + 1);
            column.AddAfterSelf(second);
        }
    }

    /// <summary>What only helps a reader to make room: the used range, the columns of a row, the number of texts and styles.</summary>
    private void DropHints()
    {
        Roots("worksheet").Elements(Main + "dimension").Remove();
        Roots("worksheet").Elements(Main + "sheetData").Elements(Main + "row").Attributes("spans").Remove();
        Roots("sst").Attributes().Where(attribute => attribute.Name == "count" || attribute.Name == "uniqueCount").Remove();
        Roots("styleSheet").Elements().Attributes("count").Remove();
        Roots("worksheet").Elements(Main + "mergeCells").Attributes("count").Remove();
        Roots("worksheet").Elements(Main + "dataValidations").Attributes("count").Remove();
    }

    private void WriteDefaults()
    {
        foreach (XElement cell in Cells)
        {
            if (cell.Attribute("t") is null)
            {
                cell.SetAttributeValue("t", "n");
            }

            if (cell.Attribute("s") is null)
            {
                cell.SetAttributeValue("s", "0");
            }
        }

        foreach (XElement row in Roots("worksheet").Elements(Main + "sheetData").Elements(Main + "row").Where(row => row.Attribute("hidden") is null))
        {
            row.SetAttributeValue("hidden", "0");
        }
    }

    private void ReverseAttributes()
    {
        foreach (XElement element in parts.SelectMany(part => part.Document.Descendants()))
        {
            XAttribute[] attributes = [.. element.Attributes()];
            element.ReplaceAttributes(attributes.Reverse());
        }
    }

    /// <summary>The main namespace gets a prefix instead of being the default, or the other way round, and r: becomes another.</summary>
    private void ChangePrefixes()
    {
        foreach (XElement root in parts.Select(part => part.Document.Root!))
        {
            // Every element of the default namespace takes the prefix; what stands under another default keeps that one.
            if (root.Attribute("xmlns") is XAttribute plain && root.Name.Namespace == plain.Value)
            {
                plain.Remove();
                root.Add(new XAttribute(XNamespace.Xmlns + "q", root.Name.NamespaceName));
            }
            else if (root.Attribute("xmlns") is null && root.GetPrefixOfNamespace(root.Name.Namespace) is string prefix && NamesPrefix(root, prefix) == false)
            {
                root.Attribute(XNamespace.Xmlns + prefix)?.Remove();
                root.Add(new XAttribute("xmlns", root.Name.NamespaceName));
            }

            if (root.Attribute(XNamespace.Xmlns + "r") is XAttribute relationships && relationships.Value == Relationships.NamespaceName && NamesPrefix(root, "r") == false)
            {
                relationships.Remove();
                root.Add(new XAttribute(XNamespace.Xmlns + "link", Relationships.NamespaceName));
            }
        }
    }

    /// <summary>Whether something in the document names a prefix in a value (mc:Ignorable, mc:Choice Requires), so that it cannot change.</summary>
    private static bool NamesPrefix(XElement root, string prefix)
    {
        return root.DescendantsAndSelf().Attributes().Any(attribute => attribute.Name.LocalName is "Ignorable" or "Requires" or "ProcessContent" or "MustUnderstand" or "type" && attribute.Value.Split(' ', ':').Contains(prefix) == true);
    }

    private void AddWhitespace(bool comments)
    {
        foreach (XElement element in parts.Where(part => part.Name != ContentTypes || comments == false).SelectMany(part => part.Document.Descendants()).ToList())
        {
            if (element.HasElements == false || element.Nodes().OfType<XText>().Any(text => string.IsNullOrWhiteSpace(text.Value) == false) == true)
            {
                continue;
            }

            foreach (XElement child in element.Elements().ToList())
            {
                if (comments == true)
                {
                    child.AddBeforeSelf(new XComment(" <c r=\"A1\"/> "));
                }
                else
                {
                    child.AddBeforeSelf(new XText("\n  "));
                }
            }
        }
    }

    private void UseCData()
    {
        foreach (XText text in parts.SelectMany(part => part.Document.DescendantNodes()).OfType<XText>().ToList())
        {
            // CDATA cannot hold a line break the reader must not fold.
            if (text is not XCData && text.Parent is not null && text.Parent.HasElements == false && text.Value.Contains('\r', StringComparison.Ordinal) == false)
            {
                int middle = text.Value.Length / 2;

                if (middle > 0 && char.IsLowSurrogate(text.Value[middle]) == true)
                {
                    middle++;
                }

                text.ReplaceWith(new XText(text.Value[..middle]), new XCData(text.Value[middle..]));
            }
        }
    }

    private void RenameIds()
    {
        foreach ((string name, XDocument document) in parts.Where(part => part.Name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) == true).ToList())
        {
            string owner = OwnerOf(name);
            XDocument? part = parts.Find(candidate => string.Equals(candidate.Name, owner, StringComparison.OrdinalIgnoreCase)).Document;

            // The ids of a part that is not XML here (a VML drawing) stay: they are named in it.
            if (part is null && owner.Length > 0)
            {
                continue;
            }

            Dictionary<string, string> ids = new(StringComparer.Ordinal);
            int count = document.Root!.Elements().Count();

            foreach (XElement relationship in document.Root.Elements())
            {
                string id = (string?)relationship.Attribute("Id") ?? string.Empty;
                string other = string.Create(CultureInfo.InvariantCulture, $"link{count - ids.Count}");

                if (ids.TryAdd(id, other) == true)
                {
                    relationship.SetAttributeValue("Id", other);
                }
            }

            foreach (XAttribute use in part?.Descendants().Attributes().Where(attribute => attribute.Name.Namespace == Relationships) ?? [])
            {
                if (ids.TryGetValue(use.Value, out string? other) == true)
                {
                    use.Value = other;
                }
            }
        }
    }

    /// <summary>Writes every target from the root of the package, and with <paramref name="rename"/> puts every part in a folder of another name.</summary>
    private void MoveParts(bool rename)
    {
        Dictionary<string, string> names = new(StringComparer.OrdinalIgnoreCase);

        foreach (string name in parts.Select(part => part.Name).Concat(others.Select(part => part.Name)).Order(StringComparer.Ordinal))
        {
            if (name == ContentTypes || name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) == true || rename == false)
            {
                names[name] = name;
            }
            else
            {
                names[name] = string.Create(CultureInfo.InvariantCulture, $"parts/{names.Count % 3}/part{names.Count}{Path.GetExtension(name)}");
            }
        }

        foreach ((string name, XDocument document) in parts.Where(part => part.Document.Root!.Name == XName.Get("Relationships", PackageRelationships)))
        {
            Uri folder = new(new Uri("http://package/"), OwnerOf(name));

            foreach (XElement relationship in document.Root!.Elements())
            {
                string target = (string?)relationship.Attribute("Target") ?? string.Empty;

                if ((string?)relationship.Attribute("TargetMode") == "External" || target.Length == 0 || target.StartsWith('#') == true || Uri.TryCreate(folder, target, out Uri? place) == false)
                {
                    continue;
                }

                string path = Uri.UnescapeDataString(place.AbsolutePath)[1..];
                relationship.SetAttributeValue("Target", "/" + names.GetValueOrDefault(path, path));
            }
        }

        foreach (XElement type in parts.Find(part => part.Name == ContentTypes).Document?.Root!.Elements(Types + "Override") ?? [])
        {
            string path = ((string?)type.Attribute("PartName") ?? string.Empty).TrimStart('/');
            type.SetAttributeValue("PartName", "/" + Moved(path, names));
        }

        for (int index = 0; index < parts.Count; index++)
        {
            parts[index] = (Moved(parts[index].Name, names), parts[index].Document);
        }

        for (int index = 0; index < others.Count; index++)
        {
            others[index] = (Moved(others[index].Name, names), others[index].Data);
        }
    }

    private static string Moved(string name, Dictionary<string, string> names)
    {
        string owner = OwnerOf(name);

        if (name.EndsWith(".rels", StringComparison.OrdinalIgnoreCase) == false || owner.Length == 0)
        {
            return names.GetValueOrDefault(name, name);
        }

        string moved = names.GetValueOrDefault(owner, owner);
        int slash = moved.LastIndexOf('/') + 1;

        return $"{moved[..slash]}_rels/{moved[slash..]}.rels";
    }

    /// <summary>The part a relationship part belongs to; empty for the package's own.</summary>
    private static string OwnerOf(string relationships)
    {
        return relationships.Replace("_rels/", string.Empty, StringComparison.OrdinalIgnoreCase).Replace(".rels", string.Empty, StringComparison.OrdinalIgnoreCase);
    }

    private void OverrideTypes()
    {
        if (parts.Find(part => part.Name == ContentTypes).Document?.Root is not XElement types)
        {
            return;
        }

        foreach (string name in parts.Select(part => part.Name).Concat(others.Select(part => part.Name)).Where(name => name != ContentTypes && name.EndsWith('/') == false))
        {
            if (TypeOf(types, name, out bool own) is string type && own == false)
            {
                types.Add(new XElement(Types + "Override", new XAttribute("PartName", "/" + name), new XAttribute("ContentType", type)));
            }
        }

        types.Elements(Types + "Default").Remove();
    }

    private void DefaultTypes()
    {
        if (parts.Find(part => part.Name == ContentTypes).Document?.Root is not XElement types)
        {
            return;
        }

        List<string> names = [.. parts.Select(part => part.Name).Concat(others.Select(part => part.Name)).Where(name => name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) == true && name != ContentTypes)];
        List<(string Name, string Type)> known = [.. names.Select(name => (name, TypeOf(types, name, out _))).Where(pair => pair.Item2 is not null).Select(pair => (pair.name, pair.Item2!))];

        if (known.Count < names.Count || names.Count == 0)
        {
            return;
        }

        string common = known.GroupBy(pair => pair.Type).OrderByDescending(group => group.Count()).ThenBy(group => group.Key, StringComparer.Ordinal).First().Key;
        types.Elements(Types + "Default").Where(type => string.Equals((string?)type.Attribute("Extension"), "xml", StringComparison.OrdinalIgnoreCase)).Remove();
        types.Elements(Types + "Override").Where(type => ((string?)type.Attribute("PartName") ?? string.Empty).EndsWith(".xml", StringComparison.OrdinalIgnoreCase)).Remove();
        types.AddFirst(new XElement(Types + "Default", new XAttribute("Extension", "XML"), new XAttribute("ContentType", common)));
        types.Add(known.Where(pair => pair.Type != common).Select(pair => new XElement(Types + "Override", new XAttribute("PartName", "/" + pair.Name), new XAttribute("ContentType", pair.Type))));
    }

    private static string? TypeOf(XElement types, string name, out bool own)
    {
        XElement? given = types.Elements(Types + "Override").FirstOrDefault(type => string.Equals((string?)type.Attribute("PartName"), "/" + name, StringComparison.OrdinalIgnoreCase));
        own = given is not null;
        given ??= types.Elements(Types + "Default").FirstOrDefault(type => string.Equals((string?)type.Attribute("Extension"), Path.GetExtension(name).TrimStart('.'), StringComparison.OrdinalIgnoreCase));

        return (string?)given?.Attribute("ContentType");
    }
}
