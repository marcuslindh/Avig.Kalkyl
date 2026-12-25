using System.Globalization;
using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The pictures an opened file has placed in cells (Excel 365's Place in Cell): a cell's vm attribute is a
/// 1-based index into the valueMetadata of xl/metadata.xml, whose entry points through the XLRICHVALUE
/// future metadata to a rich value in xl/richData/rdrichvalue.xml; a _localImage rich value's
/// _rvRel:LocalImageIdentifier is a place in richValueRel.xml, whose relationship is the image.
/// </summary>
internal static class FileCellPictures
{
    /// <summary>What the file's rich data is, for reading its pictures and for adding new ones to it.</summary>
    /// <param name="Pictures">The pictures by vm value.</param>
    /// <param name="OnlyPictures">
    /// True when the metadata part has nothing but dynamic arrays (at cm 1) and pictures in cells, so that
    /// the saver may write it and the rich data parts again with the pictures of the model.
    /// </param>
    /// <param name="Parts">The rich data parts and the metadata part, to leave out when they are written again.</param>
    internal sealed record Found(Dictionary<int, Picture> Pictures, bool OnlyPictures, IReadOnlyList<string> Parts);

    private static readonly Found Nothing = new([], false, []);

    private const string Missing = "missing";

    public static async Task<Found> ReadAsync(ZipArchive archive, string workbookPath, CancellationToken cancellationToken)
    {
        try
        {
            return await TryReadAsync(archive, workbookPath, cancellationToken);
        }
        catch (Exception exception) when (exception is XmlException or InvalidDataException or FormatException)
        {
            // Rich data that cannot be read gives no pictures; the cells and parts are kept as they are.
            return Nothing;
        }
    }

    private static async Task<Found> TryReadAsync(ZipArchive archive, string workbookPath, CancellationToken cancellationToken)
    {
        Dictionary<string, (string Type, string Target)> relationships = await XmlParts.ReadRelationshipsAsync(archive, Ooxml.RelationshipsPath(workbookPath), cancellationToken);
        string? metadataPath = null;
        string? valuesPath = null;
        string? structuresPath = null;
        string? relsPath = null;
        List<string> parts = [];

        foreach ((string type, string target) in relationships.Values)
        {
            string path = Ooxml.ResolveTarget(workbookPath, target);

            if (Ooxml.IsRelationship(type, "sheetMetadata") == true)
            {
                metadataPath = path;
            }
            else if (type == CellPictureTable.RichValueRelationship)
            {
                valuesPath = path;
            }
            else if (type == CellPictureTable.StructureRelationship)
            {
                structuresPath = path;
            }
            else if (type == CellPictureTable.RelRelationship)
            {
                relsPath = path;
            }
            else if (type == CellPictureTable.TypesRelationship)
            {
                parts.Add(path);
            }
        }

        if (metadataPath is null)
        {
            return Nothing;
        }

        XElement metadata = await LoadAsync(archive, metadataPath, cancellationToken);

        if (metadata.Name.LocalName == Missing)
        {
            return Nothing;
        }

        parts.Add(metadataPath);
        List<string> typeNames = [.. metadata.Descendants().Where(element => element.Name.LocalName == "metadataType").Select(element => (string?)element.Attribute("name") ?? string.Empty)];
        int richType = typeNames.IndexOf("XLRICHVALUE") + 1;
        int dynamicType = typeNames.IndexOf("XLDAPR") + 1;
        List<XElement> cellBlocks = [.. Child(metadata, "cellMetadata")?.Elements().Where(element => element.Name.LocalName == "bk") ?? []];
        bool onlyPictures = typeNames.All(name => name is "XLDAPR" or "XLRICHVALUE") == true
            && cellBlocks.Count <= 1
            && cellBlocks.All(block => block.Descendants().Where(element => element.Name.LocalName == "rc").All(rc => XmlParts.Number(rc.Attribute("t"), int.MinValue) == dynamicType && XmlParts.Number(rc.Attribute("v"), int.MinValue) == 0) == true) == true;
        Dictionary<int, Picture> pictures = [];

        if (richType == 0 || valuesPath is null || structuresPath is null)
        {
            return new Found(pictures, onlyPictures && richType == 0, parts);
        }

        XElement values = await LoadAsync(archive, valuesPath, cancellationToken);
        XElement structures = await LoadAsync(archive, structuresPath, cancellationToken);
        parts.Add(valuesPath);
        parts.Add(structuresPath);

        if (values.Name.LocalName == Missing || structures.Name.LocalName == Missing)
        {
            return new Found(pictures, false, parts);
        }

        List<List<string>> keys = [.. structures.Elements().Where(element => element.Name.LocalName == "s").Select(structure => structure.Elements().Where(key => key.Name.LocalName == "k").Select(key => (string?)key.Attribute("n") ?? string.Empty).ToList())];
        List<string?> structureTypes = [.. structures.Elements().Where(element => element.Name.LocalName == "s").Select(structure => (string?)structure.Attribute("t"))];
        onlyPictures &= structureTypes.All(type => type == "_localImage") == true;
        List<XElement> richValues = [.. values.Elements().Where(element => element.Name.LocalName == "rv")];
        List<string> images = [];

        if (relsPath is not null)
        {
            parts.Add(relsPath);
            XElement rels = await LoadAsync(archive, relsPath, cancellationToken);
            Dictionary<string, (string Type, string Target)> targets = await XmlParts.ReadRelationshipsAsync(archive, Ooxml.RelationshipsPath(relsPath), cancellationToken);

            foreach (XElement rel in rels.Elements().Where(element => element.Name.LocalName == "rel"))
            {
                string? id = rel.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == "id")?.Value;
                string path = string.Empty;

                if (id is not null && targets.TryGetValue(id, out (string Type, string Target) target) == true)
                {
                    path = Ooxml.ResolveTarget(relsPath, target.Target);
                }

                images.Add(path);
            }
        }

        List<int> futureValues = [.. metadata.Elements().Where(element => element.Name.LocalName == "futureMetadata" && (string?)element.Attribute("name") == "XLRICHVALUE").SelectMany(future => future.Elements().Where(block => block.Name.LocalName == "bk")).Select(block => (int?)block.Descendants().FirstOrDefault(element => element.Name.LocalName == "rvb")?.Attribute("i") ?? -1)];
        List<XElement> valueBlocks = [.. Child(metadata, "valueMetadata")?.Elements().Where(element => element.Name.LocalName == "bk") ?? []];

        for (int vm = 1; vm <= valueBlocks.Count; vm++)
        {
            XElement? record = valueBlocks[vm - 1].Elements().FirstOrDefault(element => element.Name.LocalName == "rc" && XmlParts.Number(element.Attribute("t"), int.MinValue) == richType);

            int future = XmlParts.Number(record?.Attribute("v"), -1);

            if (future < 0 || future >= futureValues.Count)
            {
                continue;
            }

            int valueIndex = futureValues[future];

            if (valueIndex < 0 || valueIndex >= richValues.Count || TryImage(richValues[valueIndex], keys, structureTypes, images, archive, out Picture? picture) == false)
            {
                continue;
            }

            pictures[vm] = picture;
        }

        return new Found(pictures, onlyPictures, parts);
    }

    private static bool TryImage(XElement value, List<List<string>> keys, List<string?> structureTypes, List<string> images, ZipArchive archive, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out Picture? picture)
    {
        picture = null;

        int structure = XmlParts.Number(value.Attribute("s"), -1);

        if (structure < 0 || structure >= keys.Count || structureTypes[structure] != "_localImage")
        {
            return false;
        }

        int key = keys[structure].IndexOf("_rvRel:LocalImageIdentifier");
        List<XElement> items = [.. value.Elements().Where(element => element.Name.LocalName == "v")];

        if (key < 0 || key >= items.Count || int.TryParse(items[key].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int rel) == false || rel >= images.Count)
        {
            return false;
        }

        if (images[rel].Length == 0 || XmlParts.TryFindEntry(archive, images[rel], out ZipArchiveEntry? entry) == false || entry.Length > 64L * 1024 * 1024)
        {
            return false;
        }

        using Stream stream = entry.Open();
        using MemoryStream bytes = new();
        stream.CopyTo(bytes);

        return Picture.FromBytes(bytes.ToArray()).IsSuccess(out picture);
    }

    /// <summary>A part's root element; an element named "missing" when the part is not there.</summary>
    private static async Task<XElement> LoadAsync(ZipArchive archive, string path, CancellationToken cancellationToken)
    {
        if (XmlParts.TryFindEntry(archive, path, out ZipArchiveEntry? entry) == false)
        {
            return new XElement(Missing);
        }

        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);

        return (await XDocument.LoadAsync(reader, LoadOptions.None, cancellationToken)).Root ?? new XElement(Missing);
    }

    private static XElement? Child(XElement parent, string name)
    {
        return parent.Elements().FirstOrDefault(element => element.Name.LocalName == name);
    }
}
