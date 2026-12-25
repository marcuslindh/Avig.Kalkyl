using System.Globalization;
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

    private static int ColumnId(XElement column)
    {
        if (int.TryParse((string?)column.Attribute("id"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) == true)
        {
            return id;
        }

        return 0;
    }

    /// <summary>The formulas in the columns' elements follow the names the headings have now.</summary>
    private static void RenameInColumns(List<XElement> kept, Dictionary<XElement, string> oldNames, Formulas.TableDefinition definition)
    {
        Dictionary<string, string> names = new(StringComparer.OrdinalIgnoreCase);

        for (int index = 0; index < kept.Count; index++)
        {
            if (oldNames.TryGetValue(kept[index], out string? old) == true && string.Equals(old, definition.Columns[index], StringComparison.Ordinal) == false)
            {
                names.TryAdd(old.Trim(), definition.Columns[index]);
            }
        }

        if (names.Count == 0)
        {
            return;
        }

        // The formulas of calculated columns and totals follow the names, as those in the cells do.
        foreach (XElement formula in kept.Elements().Where(element => element.Name.LocalName is "calculatedColumnFormula" or "totalsRowFormula"))
        {
            formula.Value = Formulas.StructuredReferences.RenameColumns(formula.Value, definition, names, definition.Sheet, definition.FirstDataRow, definition.Range.First.Column);
        }
    }

    /// <summary>
    /// A table part of the opened file with the range and columns the table has now (ResizeTable,
    /// AddTableRow). The ref the part has, already moved by rows inserted and deleted, says which of
    /// its columns the table keeps: those keep their element (totals function, calculated formula,
    /// formats) and get the heading the cell has now; a new column gets an element of its own. The
    /// sort state, which may no longer fit, goes.
    /// </summary>
    public static void ApplyChange(XElement table, Formulas.TableDefinition definition)
    {
        XNamespace main = table.Name.Namespace;
        bool hasOld = CellRange.TryParse((string?)table.Attribute("ref"), out CellRange old);
        table.SetAttributeValue("ref", definition.Range.ToString());
        XElement? filter = table.Elements().FirstOrDefault(element => element.Name.LocalName == "autoFilter");

        if (filter is not null)
        {
            CellRange filtered = new(definition.Range.First, new CellAddress(definition.Range.Last.Row - definition.TotalsRows, definition.Range.Last.Column));
            filter.SetAttributeValue("ref", filtered.ToString());
            filter.Elements().Where(element => element.Name.LocalName == "sortState").Remove();
        }

        table.Elements().Where(element => element.Name.LocalName == "sortState").Remove();
        XElement? columns = table.Elements().FirstOrDefault(element => element.Name.LocalName == "tableColumns");

        if (columns is null)
        {
            return;
        }

        List<XElement> existing = [.. columns.Elements().Where(element => element.Name.LocalName == "tableColumn")];
        int nextId = existing.Select(ColumnId).DefaultIfEmpty(0).Max() + 1;
        List<XElement> kept = [];
        Dictionary<XElement, string> oldNames = existing.ToDictionary(element => element, element => CellText.Decode((string?)element.Attribute("name") ?? string.Empty));

        for (int index = 0; index < definition.Columns.Count; index++)
        {
            int column = definition.Range.First.Column + index;
            int oldIndex = column - old.First.Column;
            XElement element;

            if (hasOld == true && oldIndex >= 0 && column <= old.Last.Column && oldIndex < existing.Count)
            {
                element = existing[oldIndex];
            }
            else
            {
                element = new XElement(main + "tableColumn", new XAttribute("id", nextId.ToString(CultureInfo.InvariantCulture)));
                nextId++;
            }

            element.SetAttributeValue("name", CellText.Encode(definition.Columns[index]));
            kept.Add(element);
        }

        RenameInColumns(kept, oldNames, definition);
        columns.ReplaceNodes(kept);
        columns.SetAttributeValue("count", kept.Count.ToString(CultureInfo.InvariantCulture));

        // Filter columns past the new last column no longer have a column.
        filter?.Elements().Where(element => element.Name.LocalName == "filterColumn" && int.TryParse((string?)element.Attribute("colId"), out int id) == true && id >= kept.Count).Remove();
    }
}