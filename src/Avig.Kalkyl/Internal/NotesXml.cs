using System.Globalization;
using System.Security;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The parts behind notes, as Excel 365 writes them: the comments part (authors and texts) and the
/// VML drawing with a box per note, which Excel still uses for them. A sheet points to the VML with
/// legacyDrawing.
/// </summary>
internal static partial class NotesXml
{
    public const string CommentsRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
    public const string VmlRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing";
    public const string CommentsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml";
    public const string VmlContentType = "application/vnd.openxmlformats-officedocument.vmlDrawing";

    private static readonly XNamespace Main = Ooxml.SpreadsheetNamespace;

    /// <summary>A new comments part.</summary>
    public static async Task WriteCommentsAsync(XmlWriter xml, IReadOnlyList<(CellAddress Cell, Note Note)> notes)
    {
        await xml.WriteStartDocumentAsync(true);
        XElement comments = new(Main + "comments", new XElement(Main + "authors"), new XElement(Main + "commentList"));
        AddComments(comments, notes);
        await comments.WriteToAsync(xml, CancellationToken.None);
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>Adds comments to a comments part, the file's own or a new one: authors that are new go at the end of the list.</summary>
    public static void AddComments(XElement comments, IReadOnlyList<(CellAddress Cell, Note Note)> notes)
    {
        XNamespace main = comments.Name.Namespace;
        XElement authors = comments.Element(main + "authors") ?? AddFirst(comments, new XElement(main + "authors"));
        XElement list = comments.Element(main + "commentList") ?? Add(comments, new XElement(main + "commentList"));
        List<string> names = [.. authors.Elements(main + "author").Select(author => author.Value)];

        foreach ((CellAddress cell, Note note) in notes)
        {
            string author = note.Author ?? string.Empty;
            int authorId = names.IndexOf(author);

            if (authorId < 0)
            {
                authorId = names.Count;
                names.Add(author);
                authors.Add(new XElement(main + "author", author));
            }

            XElement run = new(
                main + "r",
                new XElement(main + "rPr", new XElement(main + "sz", new XAttribute("val", "9")), new XElement(main + "color", new XAttribute("indexed", "81")), new XElement(main + "rFont", new XAttribute("val", "Tahoma")), new XElement(main + "family", new XAttribute("val", "2"))),
                new XElement(main + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), CellText.Encode(note.Text)));
            list.Add(new XElement(main + "comment", new XAttribute("ref", cell.ToString()), new XAttribute("authorId", SheetXml.Text(authorId)), new XElement(main + "text", run)));
        }
    }

    /// <summary>A new VML drawing with a box per note; shape ids start at <paramref name="firstShapeId"/>.</summary>
    public static string Vml(IReadOnlyList<(CellAddress Cell, Note Note)> notes, int firstShapeId, int idMap)
    {
        StringBuilder vml = new();
        vml.Append("<xml xmlns:v=\"urn:schemas-microsoft-com:vml\" xmlns:o=\"urn:schemas-microsoft-com:office:office\" xmlns:x=\"urn:schemas-microsoft-com:office:excel\">");
        vml.Append("<o:shapelayout v:ext=\"edit\"><o:idmap v:ext=\"edit\" data=\"").Append(SheetXml.Text(idMap)).Append("\"/></o:shapelayout>");
        vml.Append(ShapeType);
        vml.Append(Shapes(notes, firstShapeId));
        vml.Append("</xml>");

        return vml.ToString();
    }

    /// <summary>The file's VML with the new boxes before its end, numbered after its highest shape id.</summary>
    public static string AppendToVml(string vml, IReadOnlyList<(CellAddress Cell, Note Note)> notes)
    {
        int highest = ShapeIdPattern().Matches(vml).Select(match => int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture)).DefaultIfEmpty(1024).Max();
        string shapes = Shapes(notes, highest + 1);

        // The note shape type, when the drawing has only form controls.
        if (vml.Contains("_x0000_t202", StringComparison.Ordinal) == false)
        {
            shapes = ShapeType + shapes;
        }

        int end = vml.LastIndexOf("</xml>", StringComparison.OrdinalIgnoreCase);

        if (end < 0)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the VML drawing of a sheet has no </xml> end, so notes cannot be added to it.");
        }

        return vml[..end] + shapes + vml[end..];
    }

    /// <summary>The notes of a comments part: cell, text (the runs together) and author.</summary>
    public static List<NoteInfo> Read(XElement comments)
    {
        XNamespace main = comments.Name.Namespace;
        List<string> authors = [.. comments.Elements(main + "authors").Elements(main + "author").Select(author => author.Value)];
        List<NoteInfo> notes = [];

        foreach (XElement comment in comments.Elements(main + "commentList").Elements(main + "comment"))
        {
            if (CellAddress.TryParse((string?)comment.Attribute("ref"), out CellAddress cell) == false)
            {
                continue;
            }

            int.TryParse((string?)comment.Attribute("authorId"), NumberStyles.None, CultureInfo.InvariantCulture, out int authorId);
            string author = string.Empty;

            if (authorId >= 0 && authorId < authors.Count)
            {
                author = authors[authorId];
            }

            string text = string.Concat(comment.Descendants(main + "t").Where(element => element.Parent?.Name.LocalName != "rPh").Select(element => CellText.Decode(element.Value)));
            notes.Add(new NoteInfo(cell, text, author));
        }

        return notes;
    }

    private const string ShapeType = "<v:shapetype id=\"_x0000_t202\" coordsize=\"21600,21600\" o:spt=\"202\" path=\"m,l,21600r21600,l21600,xe\"><v:stroke joinstyle=\"miter\"/><v:path gradientshapeok=\"t\" o:connecttype=\"rect\"/></v:shapetype>";

    /// <summary>A box per note, anchored as Excel anchors a new one: from the next column, a row above, three columns wide and four rows tall.</summary>
    private static string Shapes(IReadOnlyList<(CellAddress Cell, Note Note)> notes, int firstShapeId)
    {
        StringBuilder vml = new();
        int id = firstShapeId;

        foreach ((CellAddress cell, Note note) in notes)
        {
            string visibility = "hidden";

            if (note.Visible == true)
            {
                visibility = "visible";
            }

            int top = Math.Max(0, cell.Row - 1);
            vml.Append("<v:shape id=\"_x0000_s").Append(SheetXml.Text(id)).Append("\" type=\"#_x0000_t202\" style='position:absolute;margin-left:0;margin-top:0;width:108pt;height:59.25pt;z-index:")
                .Append(SheetXml.Text(id - firstShapeId + 1)).Append(";visibility:").Append(visibility).Append("' fillcolor=\"infoBackground [80]\" strokecolor=\"none [81]\" o:insetmode=\"auto\">")
                .Append("<v:fill color2=\"infoBackground [80]\"/><v:shadow color=\"none [81]\" obscured=\"t\"/><v:path o:connecttype=\"none\"/>")
                .Append("<v:textbox style='mso-direction-alt:auto'><div style='text-align:left'></div></v:textbox>")
                .Append("<x:ClientData ObjectType=\"Note\"><x:MoveWithCells/><x:SizeWithCells/><x:Anchor>")
                .Append(SheetXml.Text(Math.Min(cell.Column + 1, CellAddress.MaxColumns - 1))).Append(", 15, ").Append(SheetXml.Text(top)).Append(", 10, ")
                .Append(SheetXml.Text(Math.Min(cell.Column + 3, CellAddress.MaxColumns - 1))).Append(", 31, ").Append(SheetXml.Text(Math.Min(top + 4, CellAddress.MaxRows - 1))).Append(", 9</x:Anchor>")
                .Append("<x:AutoFill>False</x:AutoFill><x:Row>").Append(SheetXml.Text(cell.Row)).Append("</x:Row><x:Column>").Append(SheetXml.Text(cell.Column)).Append("</x:Column>");

            if (note.Visible == true)
            {
                vml.Append("<x:Visible/>");
            }

            vml.Append("</x:ClientData></v:shape>");
            id++;
        }

        return vml.ToString();
    }

    private static XElement AddFirst(XElement parent, XElement child)
    {
        parent.AddFirst(child);

        return child;
    }

    private static XElement Add(XElement parent, XElement child)
    {
        parent.Add(child);

        return child;
    }

    [GeneratedRegex("_x0000_s([0-9]{1,9})")]
    private static partial Regex ShapeIdPattern();
}

/// <summary>The sheet's element that points to the VML drawing of its notes.</summary>
internal static class NotesXmlWriter
{
    public static async Task WriteLegacyDrawingAsync(XmlWriter xml, string relationshipId)
    {
        await xml.WriteStartElementAsync(null, "legacyDrawing", null);
        await xml.WriteAttributeStringAsync("r", "id", Ooxml.RelationshipsNamespace, relationshipId);
        await xml.WriteEndElementAsync();
    }
}