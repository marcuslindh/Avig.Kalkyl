using System.Globalization;
using System.IO.Compression;
using System.Xml;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// xl/metadata.xml, which marks dynamic array formulas. A formula cell's cm attribute is a
/// 1-based index into the part's cellMetadata; the entry points at the metadata type XLDAPR,
/// whose dynamicArrayProperties say fDynamic="1". Without the mark Excel reads an array formula
/// as an older one, of the kind entered with Ctrl+Shift+Enter, that does not spill.
/// </summary>
internal static class DynamicArrayMetadata
{
    public const string Relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata";

    public const string ContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml";

    /// <summary>The cm value of the part this package writes, which has the dynamic array entry only.</summary>
    public const int WrittenIndex = 1;

    private const string DynamicArrayNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray";

    private const string DynamicArrayExtension = "{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}";

    /// <summary>
    /// The cm values that mark a dynamic array, and whether the file has a metadata part at all
    /// (then the package cannot add one of its own, and reuses the file's entry when it has one).
    /// </summary>
    public static async Task<(HashSet<int> Dynamic, bool HasPart)> ReadAsync(ZipArchive archive, string workbookPath, CancellationToken cancellationToken)
    {
        HashSet<int> dynamic = [];
        Dictionary<string, (string Type, string Target)> relationships = await XmlParts.ReadRelationshipsAsync(archive, Ooxml.RelationshipsPath(workbookPath), cancellationToken);
        string? path = null;

        foreach ((string type, string target) in relationships.Values)
        {
            if (Ooxml.IsRelationship(type, "sheetMetadata") == true)
            {
                path = Ooxml.ResolveTarget(workbookPath, target);
            }
        }

        if (path is null || XmlParts.TryFindEntry(archive, path, out ZipArchiveEntry? entry) == false)
        {
            return (dynamic, false);
        }

        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);
        int typeCount = 0;
        int dynamicType = -1;
        int block = 0;
        bool inCellMetadata = false;

        while (await reader.ReadAsync() == true)
        {
            if (reader.NodeType == XmlNodeType.EndElement && reader.LocalName == "cellMetadata")
            {
                inCellMetadata = false;

                continue;
            }

            if (reader.NodeType != XmlNodeType.Element)
            {
                continue;
            }

            switch (reader.LocalName)
            {
                case "metadataType":
                    typeCount++;

                    if (reader.GetAttribute("name") == "XLDAPR")
                    {
                        dynamicType = typeCount;
                    }

                    break;

                case "cellMetadata":
                    inCellMetadata = reader.IsEmptyElement == false;

                    break;

                case "bk" when inCellMetadata == true:
                    block++;

                    break;

                case "rc" when inCellMetadata == true:
                    if (int.TryParse(reader.GetAttribute("t"), NumberStyles.None, CultureInfo.InvariantCulture, out int type) == true && type == dynamicType)
                    {
                        dynamic.Add(block);
                    }

                    break;
            }
        }

        return (dynamic, true);
    }

    /// <summary>The metadata part with one entry, the dynamic array one, at cm index 1, as Excel writes it.</summary>
    public static Task WriteAsync(XmlWriter xml)
    {
        return WriteAsync(xml, true, 0);
    }

    /// <summary>
    /// The metadata part: the dynamic array entry at cm index 1 when <paramref name="dynamic"/>, and
    /// a rich value entry for each picture placed in a cell at vm 1, 2 …, as Excel writes them.
    /// </summary>
    public static async Task WriteAsync(XmlWriter xml, bool dynamic, int pictures)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "metadata", Ooxml.SpreadsheetNamespace);

        if (dynamic == true)
        {
            await xml.WriteAttributeStringAsync("xmlns", "xda", null, DynamicArrayNamespace);
        }

        if (pictures > 0)
        {
            await xml.WriteAttributeStringAsync("xmlns", "xlrd", null, RichDataNamespace);
        }

        int types = 0;

        if (dynamic == true)
        {
            types++;
        }

        if (pictures > 0)
        {
            types++;
        }

        await xml.WriteStartElementAsync(null, "metadataTypes", null);
        await xml.WriteAttributeStringAsync(null, "count", null, types.ToString(System.Globalization.CultureInfo.InvariantCulture));

        if (dynamic == false)
        {
            await WriteRichValuesAsync(xml, pictures, 1);

            return;
        }

        await xml.WriteStartElementAsync(null, "metadataType", null);
        await xml.WriteAttributeStringAsync(null, "name", null, "XLDAPR");
        await xml.WriteAttributeStringAsync(null, "minSupportedVersion", null, "120000");

        foreach (string flag in new[] { "copy", "pasteAll", "pasteValues", "merge", "splitFirst", "rowColShift", "clearFormats", "clearComments", "assign", "coerce", "cellMeta" })
        {
            await xml.WriteAttributeStringAsync(null, flag, null, "1");
        }

        await xml.WriteEndElementAsync();

        if (pictures > 0)
        {
            await WriteRichValueTypeAsync(xml);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteStartElementAsync(null, "futureMetadata", null);
        await xml.WriteAttributeStringAsync(null, "name", null, "XLDAPR");
        await xml.WriteAttributeStringAsync(null, "count", null, "1");
        await xml.WriteStartElementAsync(null, "bk", null);
        await xml.WriteStartElementAsync(null, "extLst", null);
        await xml.WriteStartElementAsync(null, "ext", null);
        await xml.WriteAttributeStringAsync(null, "uri", null, DynamicArrayExtension);
        await xml.WriteStartElementAsync("xda", "dynamicArrayProperties", DynamicArrayNamespace);
        await xml.WriteAttributeStringAsync(null, "fDynamic", null, "1");
        await xml.WriteAttributeStringAsync(null, "fCollapsed", null, "0");
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();
        if (pictures > 0)
        {
            await WriteRichValueFutureAsync(xml, pictures);
        }

        await xml.WriteStartElementAsync(null, "cellMetadata", null);
        await xml.WriteAttributeStringAsync(null, "count", null, "1");
        await xml.WriteStartElementAsync(null, "bk", null);
        await xml.WriteStartElementAsync(null, "rc", null);
        await xml.WriteAttributeStringAsync(null, "t", null, "1");
        await xml.WriteAttributeStringAsync(null, "v", null, "0");
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();

        if (pictures > 0)
        {
            await WriteValueMetadataAsync(xml, pictures, 2);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private const string RichDataNamespace = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

    private const string RichValueExtension = "{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}";

    /// <summary>The rest of a part with the rich values alone: their type, future metadata and value metadata (XLRICHVALUE is type 1).</summary>
    private static async Task WriteRichValuesAsync(XmlWriter xml, int pictures, int type)
    {
        await WriteRichValueTypeAsync(xml);
        await xml.WriteEndElementAsync();
        await WriteRichValueFutureAsync(xml, pictures);
        await WriteValueMetadataAsync(xml, pictures, type);
        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private static async Task WriteRichValueTypeAsync(XmlWriter xml)
    {
        await xml.WriteStartElementAsync(null, "metadataType", null);
        await xml.WriteAttributeStringAsync(null, "name", null, "XLRICHVALUE");
        await xml.WriteAttributeStringAsync(null, "minSupportedVersion", null, "120000");

        foreach (string flag in new[] { "copy", "pasteAll", "pasteValues", "merge", "splitFirst", "rowColShift", "clearFormats", "clearComments", "assign", "coerce" })
        {
            await xml.WriteAttributeStringAsync(null, flag, null, "1");
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>One bk per rich value, pointing at it (xlrd:rvb i).</summary>
    private static async Task WriteRichValueFutureAsync(XmlWriter xml, int pictures)
    {
        await xml.WriteStartElementAsync(null, "futureMetadata", null);
        await xml.WriteAttributeStringAsync(null, "name", null, "XLRICHVALUE");
        await xml.WriteAttributeStringAsync(null, "count", null, pictures.ToString(System.Globalization.CultureInfo.InvariantCulture));

        for (int index = 0; index < pictures; index++)
        {
            await xml.WriteStartElementAsync(null, "bk", null);
            await xml.WriteStartElementAsync(null, "extLst", null);
            await xml.WriteStartElementAsync(null, "ext", null);
            await xml.WriteAttributeStringAsync(null, "uri", null, RichValueExtension);
            await xml.WriteStartElementAsync("xlrd", "rvb", RichDataNamespace);
            await xml.WriteAttributeStringAsync(null, "i", null, index.ToString(System.Globalization.CultureInfo.InvariantCulture));
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>One bk per rich value: the metadata type (1-based) and the future metadata's bk (0-based); a cell's vm is this list's index, 1-based.</summary>
    private static async Task WriteValueMetadataAsync(XmlWriter xml, int pictures, int type)
    {
        await xml.WriteStartElementAsync(null, "valueMetadata", null);
        await xml.WriteAttributeStringAsync(null, "count", null, pictures.ToString(System.Globalization.CultureInfo.InvariantCulture));

        for (int index = 0; index < pictures; index++)
        {
            await xml.WriteStartElementAsync(null, "bk", null);
            await xml.WriteStartElementAsync(null, "rc", null);
            await xml.WriteAttributeStringAsync(null, "t", null, type.ToString(System.Globalization.CultureInfo.InvariantCulture));
            await xml.WriteAttributeStringAsync(null, "v", null, index.ToString(System.Globalization.CultureInfo.InvariantCulture));
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }
}
