using System.Xml;
using System.Xml.Linq;

namespace Avig.Kalkyl.Internal;

/// <summary>Writes the table parts (xl/tables/tableN.xml) and a sheet's tableParts element, as Excel 365 writes them.</summary>
internal static class TableXml
{
    public const string TableRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table";

    public const string TableContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml";

    public static async Task WriteTableAsync(XmlWriter xml, CreatedTable table)
    {
        Table definition = table.Definition;
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "table", Ooxml.SpreadsheetNamespace);
        await xml.WriteAttributeStringAsync(null, "id", null, SheetXml.Text(table.Id));
        await xml.WriteAttributeStringAsync(null, "name", null, definition.Name);
        await xml.WriteAttributeStringAsync(null, "displayName", null, definition.Name);
        await xml.WriteAttributeStringAsync(null, "ref", null, table.Range.ToString());

        if (table.HeaderRows == 0)
        {
            await xml.WriteAttributeStringAsync(null, "headerRowCount", null, "0");
        }

        if (table.TotalsRows == 1)
        {
            await xml.WriteAttributeStringAsync(null, "totalsRowCount", null, "1");
        }
        else
        {
            await xml.WriteAttributeStringAsync(null, "totalsRowShown", null, "0");
        }

        if (table.HeaderRows == 1 && definition.FilterButtons == true)
        {
            await xml.WriteStartElementAsync(null, "autoFilter", null);
            await xml.WriteAttributeStringAsync(null, "ref", null, table.FilterRange.ToString());
            await xml.WriteEndElementAsync();
        }

        await xml.WriteStartElementAsync(null, "tableColumns", null);
        await xml.WriteAttributeStringAsync(null, "count", null, SheetXml.Text(table.Columns.Count));

        for (int index = 0; index < table.Columns.Count; index++)
        {
            await xml.WriteStartElementAsync(null, "tableColumn", null);
            await xml.WriteAttributeStringAsync(null, "id", null, SheetXml.Text(index + 1));
            await xml.WriteAttributeStringAsync(null, "name", null, CellText.Encode(table.Columns[index]));

            if (table.TotalsRows == 1)
            {
                TotalsFunction function = table.Functions[index];

                if (TableRegistry.FunctionName(function) is { Length: > 0 } name)
                {
                    await xml.WriteAttributeStringAsync(null, "totalsRowFunction", null, name);
                }
                else if (index == 0 && definition.TotalsLabel.Length > 0)
                {
                    await xml.WriteAttributeStringAsync(null, "totalsRowLabel", null, CellText.Encode(definition.TotalsLabel));
                }
            }

            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
        await xml.WriteStartElementAsync(null, "tableStyleInfo", null);

        if (definition.StyleName is string style)
        {
            await xml.WriteAttributeStringAsync(null, "name", null, style);
        }

        await xml.WriteAttributeStringAsync(null, "showFirstColumn", null, Flag(definition.FirstColumn));
        await xml.WriteAttributeStringAsync(null, "showLastColumn", null, Flag(definition.LastColumn));
        await xml.WriteAttributeStringAsync(null, "showRowStripes", null, Flag(definition.BandedRows));
        await xml.WriteAttributeStringAsync(null, "showColumnStripes", null, Flag(definition.BandedColumns));
        await xml.WriteEndElementAsync();
        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>
    /// The sheet's tableParts: the file's own entries, when it had the element, then the new
    /// tables. The count is written again.
    /// </summary>
    public static async Task WriteTablePartsAsync(XmlWriter xml, IReadOnlyList<string> relationshipIds, XElement? original)
    {
        List<XElement> kept = [];

        if (original is not null)
        {
            kept.AddRange(original.Elements().Where(element => element.Name.LocalName == "tablePart"));
        }

        await xml.WriteStartElementAsync(null, "tableParts", Ooxml.SpreadsheetNamespace);
        await xml.WriteAttributeStringAsync(null, "count", null, SheetXml.Text(kept.Count + relationshipIds.Count));

        foreach (XElement element in kept)
        {
            await xml.WriteStartElementAsync(null, "tablePart", Ooxml.SpreadsheetNamespace);

            foreach (XAttribute attribute in element.Attributes().Where(attribute => attribute.IsNamespaceDeclaration == false))
            {
                if (attribute.Name.NamespaceName.Length == 0)
                {
                    await xml.WriteAttributeStringAsync(null, attribute.Name.LocalName, null, attribute.Value);
                }
                else
                {
                    await xml.WriteAttributeStringAsync(null, attribute.Name.LocalName, attribute.Name.NamespaceName, attribute.Value);
                }
            }

            await xml.WriteEndElementAsync();
        }

        foreach (string id in relationshipIds)
        {
            await xml.WriteStartElementAsync(null, "tablePart", Ooxml.SpreadsheetNamespace);
            await xml.WriteAttributeStringAsync("r", "id", Ooxml.RelationshipsNamespace, id);
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    private static string Flag(bool value)
    {
        if (value == true)
        {
            return "1";
        }

        return "0";
    }
}
