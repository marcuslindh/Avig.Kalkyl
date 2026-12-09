using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>A properties part of a file: its path and its XML, or null when it cannot be read (then it is copied as it is until something changes).</summary>
internal sealed record PropertyPart(string Path, XElement? Root);

/// <summary>The properties parts a file has, found through the package's relationships.</summary>
internal sealed class PropertyParts
{
    /// <summary>A new workbook's: none.</summary>
    public static PropertyParts None { get; } = new();

    public PropertyPart? Core { get; init; }

    public PropertyPart? App { get; init; }

    public PropertyPart? Custom { get; init; }

    /// <summary>A Strict OOXML file, whose new parts get Strict namespaces and relationship types.</summary>
    public bool Strict { get; init; }
}

/// <summary>A properties part to write: a file's own changed, or a new one that needs a relationship from the package and a content type.</summary>
internal sealed record PropertyWrite(string Path, XElement Root, bool IsNew, string RelationshipType, string ContentType);

/// <summary>
/// Reads and writes docProps/core.xml, app.xml and custom.xml, as Excel 365 writes them. A file's part is changed
/// field by field, so what the model does not know (the sheet list in app.xml, a custom property of another kind)
/// stays.
/// </summary>
internal static class DocumentPropertiesXml
{
    public const string CoreContentType = "application/vnd.openxmlformats-package.core-properties+xml";
    public const string AppContentType = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
    public const string CustomContentType = "application/vnd.openxmlformats-officedocument.custom-properties+xml";
    public const string CoreRelationship = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";

    /// <summary>The format id of every custom property Excel writes.</summary>
    public const string CustomFormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";

    private const string AppRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
    private const string CustomRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";
    private const string StrictAppRelationship = "http://purl.oclc.org/ooxml/officeDocument/relationships/extendedProperties";
    private const string StrictCustomRelationship = "http://purl.oclc.org/ooxml/officeDocument/relationships/customProperties";

    private static readonly XNamespace Cp = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
    private static readonly XNamespace Dc = "http://purl.org/dc/elements/1.1/";
    private static readonly XNamespace DcTerms = "http://purl.org/dc/terms/";
    private static readonly XNamespace DcmiType = "http://purl.org/dc/dcmitype/";
    private static readonly XNamespace Xsi = "http://www.w3.org/2001/XMLSchema-instance";
    private static readonly XNamespace App = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
    private static readonly XNamespace CustomNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
    private static readonly XNamespace VTypes = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
    private static readonly XNamespace StrictApp = "http://purl.oclc.org/ooxml/officeDocument/extendedProperties";
    private static readonly XNamespace StrictCustom = "http://purl.oclc.org/ooxml/officeDocument/customProperties";
    private static readonly XNamespace StrictVTypes = "http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes";

    /// <summary>The elements of the core part that are in the Dublin Core namespace; the others are cp's.</summary>
    private static readonly HashSet<string> DublinCore = new(StringComparer.Ordinal) { "title", "subject", "creator", "description" };

    /// <summary>The properties of a package and the parts they came from. A part that is not valid XML reads as empty.</summary>
    public static async Task<(DocumentProperties Properties, PropertyParts Parts)> ReadAsync(ZipArchive archive, CancellationToken cancellationToken)
    {
        DocumentProperties properties = new();
        PropertyPart? core = null;
        PropertyPart? app = null;
        PropertyPart? custom = null;
        bool strict = false;

        foreach ((string type, string target) in (await XmlParts.ReadRelationshipsAsync(archive, "_rels/.rels", cancellationToken)).Values)
        {
            if (Ooxml.IsRelationship(type, "officeDocument") == true && type.StartsWith("http://purl.oclc.org/", StringComparison.Ordinal) == true)
            {
                strict = true;
            }

            bool isCore = Ooxml.IsRelationship(type, "core-properties");
            bool isApp = Ooxml.IsRelationship(type, "extended-properties") || Ooxml.IsRelationship(type, "extendedProperties");
            bool isCustom = Ooxml.IsRelationship(type, "custom-properties") || Ooxml.IsRelationship(type, "customProperties");

            if (isCore == false && isApp == false && isCustom == false)
            {
                continue;
            }

            string path = Ooxml.ResolveTarget(string.Empty, target);

            if (XmlParts.TryFindEntry(archive, path, out ZipArchiveEntry? entry) == false)
            {
                continue;
            }

            (bool valid, XElement loadedRoot) = await LoadAsync(entry, cancellationToken);
            XElement? root = null;

            if (valid == true)
            {
                root = loadedRoot;
            }

            PropertyPart part = new(entry.FullName.Replace('\\', '/'), root);

            if (isCore == true && core is null)
            {
                core = part;
                ReadCore(part.Root, properties);
            }
            else if (isApp == true && app is null)
            {
                app = part;
                ReadApp(part.Root, properties);
            }
            else if (isCustom == true && custom is null)
            {
                custom = part;
                ReadCustom(part.Root, properties);
            }
        }

        return (properties, new PropertyParts { Core = core, App = app, Custom = custom, Strict = strict });
    }

    /// <summary>
    /// The parts to write for what changed since the file was read: a file's own part with the changed fields, or
    /// a new part when the file has none and there is something to put in it.
    /// </summary>
    /// <param name="properties">The properties now.</param>
    /// <param name="loaded">The properties as they were read (empty for a new workbook).</param>
    /// <param name="parts">The file's parts.</param>
    /// <param name="taken">Whether a path is already in the package, for the names of new parts.</param>
    public static IReadOnlyList<PropertyWrite> Plan(DocumentProperties properties, DocumentProperties loaded, PropertyParts parts, Func<string, bool> taken)
    {
        List<PropertyWrite> writes = [];
        bool coreChanged = SameCore(properties, loaded) == false;
        bool appChanged = SameApp(properties, loaded) == false;
        bool customChanged = SameCustom(properties, loaded) == false;

        if (parts.Core is PropertyPart core)
        {
            if (coreChanged == true)
            {
                writes.Add(new PropertyWrite(core.Path, Core(properties, loaded, core.Root), false, CoreRelationship, CoreContentType));
            }
        }
        else if (HasCore(properties) == true)
        {
            writes.Add(new PropertyWrite(Free("docProps/core", taken), Core(properties, loaded, null), true, CoreRelationship, CoreContentType));
        }

        string appRelationship = AppRelationship;
        string customRelationship = CustomRelationship;

        if (parts.Strict == true)
        {
            appRelationship = StrictAppRelationship;
            customRelationship = StrictCustomRelationship;
        }

        if (parts.App is PropertyPart app)
        {
            if (appChanged == true)
            {
                writes.Add(new PropertyWrite(app.Path, AppPart(properties, loaded, app.Root, parts.Strict), false, appRelationship, AppContentType));
            }
        }
        else if (properties.AppTexts().Any(field => field.Value.Length > 0) == true)
        {
            writes.Add(new PropertyWrite(Free("docProps/app", taken), AppPart(properties, loaded, null, parts.Strict), true, appRelationship, AppContentType));
        }

        if (parts.Custom is PropertyPart custom)
        {
            if (customChanged == true)
            {
                writes.Add(new PropertyWrite(custom.Path, CustomPart(properties, loaded, custom.Root, parts.Strict), false, customRelationship, CustomContentType));
            }
        }
        else if (properties.Custom.Count > 0)
        {
            writes.Add(new PropertyWrite(Free("docProps/custom", taken), CustomPart(properties, loaded, null, parts.Strict), true, customRelationship, CustomContentType));
        }

        return writes;
    }

    /// <summary>Writes a part.</summary>
    public static async Task WriteAsync(XmlWriter xml, XElement root, CancellationToken cancellationToken)
    {
        await xml.WriteStartDocumentAsync(true);
        await root.WriteToAsync(xml, cancellationToken);
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>The text of a date in the core part and of a custom date: UTC to the second, as Excel writes it.</summary>
    public static string Utc(DateTime utc)
    {
        return utc.ToString("yyyy-MM-dd'T'HH:mm:ss'Z'", CultureInfo.InvariantCulture);
    }

    private static async Task<(bool Valid, XElement Root)> LoadAsync(ZipArchiveEntry entry, CancellationToken cancellationToken)
    {
        try
        {
            await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            using XmlReader reader = XmlParts.CreateReader(stream);

            return (true, await XElement.LoadAsync(reader, LoadOptions.None, cancellationToken));
        }
        catch (XmlException)
        {
            return (false, new XElement("none"));
        }
    }

    private static void ReadCore(XElement? root, DocumentProperties properties)
    {
        if (root is null)
        {
            return;
        }

        foreach (XElement element in root.Elements())
        {
            string name = element.Name.LocalName;

            if (name == "created")
            {
                if (TryReadDate(element.Value, out DateTimeOffset created) == true)
                {
                    properties.Created = created;
                }
            }
            else if (name == "modified")
            {
                if (TryReadDate(element.Value, out DateTimeOffset modified) == true)
                {
                    properties.Modified = modified;
                }
            }
            else if (IsText(element.Value) == true)
            {
                properties.SetCoreText(name, element.Value);
            }
        }
    }

    private static void ReadApp(XElement? root, DocumentProperties properties)
    {
        if (root is null)
        {
            return;
        }

        foreach (XElement element in root.Elements())
        {
            if (element.HasElements == false && IsText(element.Value) == true)
            {
                properties.SetAppText(element.Name.LocalName, element.Value);
            }
        }
    }

    private static void ReadCustom(XElement? root, DocumentProperties properties)
    {
        if (root is null)
        {
            return;
        }

        foreach (XElement property in root.Elements())
        {
            if (property.Name.LocalName == "property" && property.Attribute("name")?.Value is string name && name.Length > 0 && IsText(name) == true && TryReadValue(property, out CellValue value) == true)
            {
                properties.AddRead(name, value);
            }
        }
    }

    /// <summary>A custom property's value, for the kinds Excel makes and those that read as one of them.</summary>
    private static bool TryReadValue(XElement property, out CellValue value)
    {
        value = CellValue.Empty;
        XElement? element = property.Elements().FirstOrDefault();

        if (element is null || element.HasElements == true)
        {
            return false;
        }

        string text = element.Value;

        switch (element.Name.LocalName)
        {
            case "lpwstr" or "lpstr" or "bstr":
                if (text.Length > CellValue.MaxTextLength || IsText(text) == false)
                {
                    return false;
                }

                value = CellValue.Text(text);

                return true;
            case "i1" or "i2" or "i4" or "i8" or "int" or "ui1" or "ui2" or "ui4" or "ui8" or "uint" or "r4" or "r8" or "decimal":
                if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) == false || double.IsFinite(number) == false)
                {
                    return false;
                }

                value = CellValue.Number(number);

                return true;
            case "bool":
                string trimmed = text.Trim();

                if (trimmed is "true" or "1")
                {
                    value = CellValue.Bool(true);

                    return true;
                }

                if (trimmed is "false" or "0")
                {
                    value = CellValue.Bool(false);

                    return true;
                }

                return false;
            case "filetime" or "date":
                if (TryReadDate(text, out DateTimeOffset date) == false)
                {
                    return false;
                }

                DateTime local = date.LocalDateTime;

                if (local.Year < 1900)
                {
                    return false;
                }

                value = CellValue.Date(local);

                return true;
            default:
                return false;
        }
    }

    /// <summary>A W3C date as the core part and a filetime hold it, in UTC; without a zone it is UTC.</summary>
    private static bool TryReadDate(string text, out DateTimeOffset date)
    {
        if (DateTimeOffset.TryParse(text.Trim(), CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal, out date) == false)
        {
            return false;
        }

        date = date.ToUniversalTime();

        return true;
    }

    private static bool IsText(string text)
    {
        try
        {
            DrawingValues.XmlText(text, nameof(text));

            return true;
        }
        catch (ArgumentException)
        {
            return false;
        }
    }

    private static string Free(string stem, Func<string, bool> taken)
    {
        string path = stem + ".xml";
        int number = 1;

        while (taken(path) == true)
        {
            path = stem + number.ToString(CultureInfo.InvariantCulture) + ".xml";
            number++;
        }

        return path;
    }

    private static bool HasCore(DocumentProperties properties)
    {
        return properties.CoreTexts().Any(field => field.Value.Length > 0) || properties.Created is not null || properties.Modified is not null;
    }

    private static bool SameCore(DocumentProperties properties, DocumentProperties loaded)
    {
        return properties.CoreTexts().SequenceEqual(loaded.CoreTexts()) && properties.Created == loaded.Created && properties.Modified == loaded.Modified;
    }

    private static bool SameApp(DocumentProperties properties, DocumentProperties loaded)
    {
        return properties.AppTexts().SequenceEqual(loaded.AppTexts());
    }

    private static bool SameCustom(DocumentProperties properties, DocumentProperties loaded)
    {
        return properties.Custom.SequenceEqual(loaded.Custom);
    }

    private static XElement Core(DocumentProperties properties, DocumentProperties loaded, XElement? original)
    {
        // A file's part is copied: it is read once and may be saved more than once.
        XElement root = new(original ?? new XElement(Cp + "coreProperties",
            new XAttribute(XNamespace.Xmlns + "cp", Cp.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "dc", Dc.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "dcterms", DcTerms.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "dcmitype", DcmiType.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "xsi", Xsi.NamespaceName)));
        bool changesAll = original is null;
        IReadOnlyList<(string Name, string Value)> texts = properties.CoreTexts();
        IReadOnlyList<(string Name, string Value)> before = loaded.CoreTexts();

        for (int index = 0; index < texts.Count; index++)
        {
            (string name, string value) = texts[index];

            if (changesAll == true || string.Equals(value, before[index].Value, StringComparison.Ordinal) == false)
            {
                XNamespace space = Cp;

                if (DublinCore.Contains(name) == true)
                {
                    space = Dc;
                }

                SetField(root, space, name, value, null);
            }

            // Excel writes the dates after lastModifiedBy.
            if (name == "lastModifiedBy")
            {
                if (changesAll == true || properties.Created != loaded.Created)
                {
                    SetDate(root, "created", properties.Created);
                }

                if (changesAll == true || properties.Modified != loaded.Modified)
                {
                    SetDate(root, "modified", properties.Modified);
                }
            }
        }

        return root;
    }

    private static void SetDate(XElement root, string name, DateTimeOffset? date)
    {
        string value = string.Empty;

        if (date is DateTimeOffset set)
        {
            value = Utc(set.UtcDateTime);
            Declare(root, "dcterms", DcTerms);
            Declare(root, "xsi", Xsi);
        }

        SetField(root, DcTerms, name, value, new XAttribute(Xsi + "type", "dcterms:W3CDTF"));
    }

    /// <summary>Sets an element found by its local name, adds it at the end, or removes it for an empty value.</summary>
    private static void SetField(XElement root, XNamespace space, string name, string value, XAttribute? attribute)
    {
        XElement? element = root.Elements().FirstOrDefault(child => child.Name.LocalName == name && child.HasElements == false);

        if (value.Length == 0)
        {
            element?.Remove();

            return;
        }

        if (element is null)
        {
            element = new XElement(space + name);

            if (attribute is not null)
            {
                element.Add(attribute);
            }

            root.Add(element);
        }

        element.Value = value;
    }

    /// <summary>Declares a prefix on the root of a file's part that lacks it, so that a new element does not get a made-up one.</summary>
    private static void Declare(XElement root, string prefix, XNamespace space)
    {
        if (root.Attributes().Any(attribute => attribute.IsNamespaceDeclaration == true && attribute.Value == space.NamespaceName) == false && root.Attribute(XNamespace.Xmlns + prefix) is null)
        {
            root.Add(new XAttribute(XNamespace.Xmlns + prefix, space.NamespaceName));
        }
    }

    private static XElement AppPart(DocumentProperties properties, DocumentProperties loaded, XElement? original, bool strict)
    {
        XNamespace space = App;
        XNamespace types = VTypes;

        if (strict == true)
        {
            space = StrictApp;
            types = StrictVTypes;
        }

        XElement root = new(original ?? new XElement(space + "Properties", new XAttribute("xmlns", space.NamespaceName), new XAttribute(XNamespace.Xmlns + "vt", types.NamespaceName)));
        space = root.Name.Namespace;
        IReadOnlyList<(string Name, string Value)> texts = properties.AppTexts();
        IReadOnlyList<(string Name, string Value)> before = loaded.AppTexts();

        for (int index = 0; index < texts.Count; index++)
        {
            if (original is null || string.Equals(texts[index].Value, before[index].Value, StringComparison.Ordinal) == false)
            {
                SetField(root, space, texts[index].Name, texts[index].Value, null);
            }
        }

        return root;
    }

    private static XElement CustomPart(DocumentProperties properties, DocumentProperties loaded, XElement? original, bool strict)
    {
        XNamespace space = CustomNamespace;
        XNamespace types = VTypes;

        if (strict == true)
        {
            space = StrictCustom;
            types = StrictVTypes;
        }

        XElement root = new(original ?? new XElement(space + "Properties", new XAttribute("xmlns", space.NamespaceName), new XAttribute(XNamespace.Xmlns + "vt", types.NamespaceName)));
        space = root.Name.Namespace;

        // The value types of a file's part are in the namespace its values use.
        XElement? sample = root.Elements().SelectMany(property => property.Elements()).FirstOrDefault();

        if (sample is not null)
        {
            types = sample.Name.Namespace;
        }
        else
        {
            Declare(root, "vt", types);
        }

        HashSet<string> done = new(StringComparer.OrdinalIgnoreCase);
        int lastId = 1;

        foreach (XElement property in root.Elements().ToList())
        {
            if (int.TryParse(property.Attribute("pid")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) == true)
            {
                lastId = Math.Max(lastId, id);
            }

            if (property.Name.LocalName != "property" || property.Attribute("name")?.Value is not string name)
            {
                continue;
            }

            if (properties.TryGetCustom(name, out CellValue value) == true)
            {
                if (done.Add(name) == false)
                {
                    property.Remove();

                    continue;
                }

                CustomProperty current = properties.Custom.First(item => string.Equals(item.Name, name, StringComparison.OrdinalIgnoreCase) == true);

                if (loaded.TryGetCustom(name, out CellValue old) == true && old == value && string.Equals(current.Name, name, StringComparison.Ordinal) == true)
                {
                    continue;
                }

                property.SetAttributeValue("name", current.Name);
                property.ReplaceNodes(Value(types, value));

                continue;
            }

            // A property that was read and is not here any more was removed; one of a kind the model does not read stays.
            if (loaded.TryGetCustom(name, out _) == true)
            {
                property.Remove();
            }
        }

        foreach (CustomProperty property in properties.Custom)
        {
            if (done.Contains(property.Name) == true)
            {
                continue;
            }

            lastId++;
            root.Add(new XElement(space + "property",
                new XAttribute("fmtid", CustomFormatId),
                new XAttribute("pid", lastId.ToString(CultureInfo.InvariantCulture)),
                new XAttribute("name", property.Name),
                Value(types, property.Value)));
        }

        return root;
    }

    /// <summary>A custom property's value as Excel writes it: a whole number as vt:i4, other numbers as vt:r8, a date in UTC.</summary>
    private static XElement Value(XNamespace types, CellValue value)
    {
        switch (value.Kind)
        {
            case CellKind.Text:
                value.TryGetText(out string? text);

                return new XElement(types + "lpwstr", text);
            case CellKind.Bool:
                value.TryGetBool(out bool flag);

                if (flag == true)
                {
                    return new XElement(types + "bool", "true");
                }

                return new XElement(types + "bool", "false");
            case CellKind.Date:
                value.TryGetDate(out DateTime date);

                return new XElement(types + "filetime", Utc(DateTime.SpecifyKind(date, DateTimeKind.Local).ToUniversalTime()));
            default:
                value.TryGetNumber(out double number);

                if (number == Math.Floor(number) && number >= int.MinValue && number <= int.MaxValue)
                {
                    return new XElement(types + "i4", ((int)number).ToString(CultureInfo.InvariantCulture));
                }

                return new XElement(types + "r8", number.ToString("R", CultureInfo.InvariantCulture));
        }
    }
}
