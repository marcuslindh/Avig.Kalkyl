using System.Globalization;
using System.Xml;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The pictures placed in cells (Excel 365's Place in Cell) of a new file: each a rich value of the
/// structure _localImage (the picture's relationship and CalcOrigin 5), which a cell points to with
/// vm, through valueMetadata and futureMetadata XLRICHVALUE in metadata.xml. The parts are written as
/// Excel writes them; Excel opened such a file and saved it again with the same parts.
/// </summary>
internal sealed class CellPictureTable
{
    public const string RichValueRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValue";
    public const string StructureRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueStructure";
    public const string TypesRelationship = "http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes";
    public const string RelRelationship = "http://schemas.microsoft.com/office/2022/10/relationships/richValueRel";

    private const string RichData = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata";

    private const string Types = """
        <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
        <rvTypesInfo xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><global><keyFlags><key name="_Self"><flag name="ExcludeFromFile" value="1"/><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_DisplayString"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Flags"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Format"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_SubLabel"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Attribution"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Icon"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_Display"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_CanonicalPropertyNames"><flag name="ExcludeFromCalcComparison" value="1"/></key><key name="_ClassificationId"><flag name="ExcludeFromCalcComparison" value="1"/></key></keyFlags></global></rvTypesInfo>
        """;

    private static readonly string[] Keys = ["_rvRel:LocalImageIdentifier", "CalcOrigin"];

    private readonly List<Picture> pictures = [];
    private readonly Dictionary<Picture, int> indexes = new(ReferenceEqualityComparer.Instance);

    /// <summary>How many pictures; each is one rich value and one vm index.</summary>
    public int Count => pictures.Count;

    /// <summary>The vm index (1-based) of a picture, added when it is new; the same picture placed in several cells shares one.</summary>
    public int Add(Picture picture)
    {
        if (indexes.TryGetValue(picture, out int index) == false)
        {
            pictures.Add(picture);
            index = pictures.Count;
            indexes[picture] = index;
        }

        return index;
    }

    /// <summary>
    /// Writes the rich value parts into the folder (xl/richData/) and the pictures through
    /// <paramref name="writeImage"/>; returns the parts with their content types and workbook relationships.
    /// </summary>
    public async Task<List<(string Path, string ContentType, string Relationship)>> WriteAsync(Func<string, Func<XmlWriter, Task>, Task> writePart, Func<string, string, Task> writeText, Func<Picture, Task<string>> writeImage, string folder)
    {
        List<string> images = [];

        foreach (Picture picture in pictures)
        {
            images.Add(await writeImage(picture));
        }

        await writePart(folder + "richData/rdrichvalue.xml", async xml =>
        {
            await xml.WriteStartDocumentAsync(true);
            await xml.WriteStartElementAsync(null, "rvData", RichData);
            await xml.WriteAttributeStringAsync(null, "count", null, Text(pictures.Count));

            for (int index = 0; index < pictures.Count; index++)
            {
                await xml.WriteStartElementAsync(null, "rv", null);
                await xml.WriteAttributeStringAsync(null, "s", null, "0");
                await xml.WriteElementStringAsync(null, "v", null, Text(index));
                await xml.WriteElementStringAsync(null, "v", null, "5");
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
            await xml.WriteEndDocumentAsync();
        });

        await writePart(folder + "richData/rdrichvaluestructure.xml", async xml =>
        {
            await xml.WriteStartDocumentAsync(true);
            await xml.WriteStartElementAsync(null, "rvStructures", RichData);
            await xml.WriteAttributeStringAsync(null, "count", null, "1");
            await xml.WriteStartElementAsync(null, "s", null);
            await xml.WriteAttributeStringAsync(null, "t", null, "_localImage");

            foreach (string key in Keys)
            {
                await xml.WriteStartElementAsync(null, "k", null);
                await xml.WriteAttributeStringAsync(null, "n", null, key);
                await xml.WriteAttributeStringAsync(null, "t", null, "i");
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
            await xml.WriteEndDocumentAsync();
        });

        await writeText(folder + "richData/rdRichValueTypes.xml", Types);

        await writePart(folder + "richData/richValueRel.xml", async xml =>
        {
            await xml.WriteStartDocumentAsync(true);
            await xml.WriteStartElementAsync(null, "richValueRels", "http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel");
            await xml.WriteAttributeStringAsync("xmlns", "r", null, Ooxml.RelationshipsNamespace);

            for (int index = 0; index < pictures.Count; index++)
            {
                await xml.WriteStartElementAsync(null, "rel", null);
                await xml.WriteAttributeStringAsync("r", "id", Ooxml.RelationshipsNamespace, "rId" + Text(index + 1));
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
            await xml.WriteEndDocumentAsync();
        });

        List<PartRelationship> relationships = [.. images.Select((image, index) => new PartRelationship("rId" + Text(index + 1), DrawingXml.ImageRelationship, "/" + image))];
        await writePart(folder + "richData/_rels/richValueRel.xml.rels", xml => DrawingXml.WriteRelationshipsAsync(xml, relationships));

        return
        [
            (folder + "richData/rdrichvalue.xml", "application/vnd.ms-excel.rdrichvalue+xml", RichValueRelationship),
            (folder + "richData/rdrichvaluestructure.xml", "application/vnd.ms-excel.rdrichvaluestructure+xml", StructureRelationship),
            (folder + "richData/rdRichValueTypes.xml", "application/vnd.ms-excel.rdrichvaluetypes+xml", TypesRelationship),
            (folder + "richData/richValueRel.xml", "application/vnd.ms-excel.richvaluerel+xml", RelRelationship),
        ];
    }

    private static string Text(int number)
    {
        return number.ToString(CultureInfo.InvariantCulture);
    }
}
