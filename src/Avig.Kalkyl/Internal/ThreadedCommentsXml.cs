using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The parts behind Excel 365's comments, as Excel writes them: a threadedComments part per sheet
/// (each thread's first comment, and its replies with parentId), a person list for the workbook,
/// and for each thread a note in the sheet's comments part whose author is tc={thread id} and whose
/// text is the thread, which is what older Excel shows.
/// </summary>
internal static class ThreadedCommentsXml
{
    public const string Namespace = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments";
    public const string ThreadedRelationship = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment";
    public const string PersonRelationship = "http://schemas.microsoft.com/office/2017/10/relationships/person";
    public const string ThreadedContentType = "application/vnd.ms-excel.threadedcomments+xml";
    public const string PersonContentType = "application/vnd.ms-excel.person+xml";
    public const string PlaceholderPrefix = "tc=";

    private static readonly XNamespace Threaded = Namespace;

    /// <summary>The note older Excel shows for a thread: Excel's own words, then the comment and the replies.</summary>
    public static Note Placeholder(Comment comment, Guid id)
    {
        StringBuilder text = new("[Threaded comment]\n\nYour version of Excel allows you to read this threaded comment; however, any edits to it will get removed if the file is opened in a newer version of Excel. Learn more: https://go.microsoft.com/fwlink/?linkid=870924\n\nComment:\n    ");
        text.Append(comment.Text);

        foreach (CommentReply reply in comment.Replies)
        {
            text.Append("\nReply:\n    ").Append(reply.Text);
        }

        string body = text.ToString();

        if (body.Length > CellValue.MaxTextLength)
        {
            body = body[..CellValue.MaxTextLength];
        }

        return new Note(body) { Author = PlaceholderPrefix + Id(id) };
    }

    /// <summary>The id of a person, the same for the same name in every file, so that a file's people and new ones match.</summary>
    public static Guid PersonId(string author)
    {
        byte[] hash = SHA256.HashData(Encoding.UTF8.GetBytes("Avig.Kalkyl person " + author));

        return new Guid(hash.AsSpan(0, 16));
    }

    public static string Id(Guid id)
    {
        return "{" + id.ToString("D", CultureInfo.InvariantCulture).ToUpperInvariant() + "}";
    }

    /// <summary>A new threadedComments part.</summary>
    public static XElement Part(IEnumerable<(CellAddress Cell, Comment Comment, Guid Id)> comments, DateTime now)
    {
        XElement root = new(Threaded + "ThreadedComments", new XAttribute(XNamespace.Xmlns + "x", Ooxml.SpreadsheetNamespace));
        Add(root, comments, now);

        return root;
    }

    /// <summary>Adds threads to a threadedComments part, the file's own or a new one.</summary>
    public static void Add(XElement root, IEnumerable<(CellAddress Cell, Comment Comment, Guid Id)> comments, DateTime now)
    {
        XNamespace ns = root.Name.Namespace;

        foreach ((CellAddress cell, Comment comment, Guid id) in comments)
        {
            root.Add(Element(ns, cell, comment.Author, comment.Text, comment.Date ?? now, id, null, comment.Done));
            int index = 0;

            foreach (CommentReply reply in comment.Replies)
            {
                index++;
                // Excel orders a thread by time: replies without one follow each other 10 ms apart, as Excel's own do.
                root.Add(Element(ns, cell, reply.Author, reply.Text, reply.Date ?? now.AddMilliseconds(10 * index), ReplyId(id, index), id, false));
            }
        }
    }

    /// <summary>The person list with the authors it does not have yet added.</summary>
    public static XElement Persons(XElement? existing, IEnumerable<string> authors)
    {
        XElement list = existing ?? new XElement(Threaded + "personList", new XAttribute(XNamespace.Xmlns + "x", Ooxml.SpreadsheetNamespace));
        XNamespace ns = list.Name.Namespace;
        HashSet<string> ids = new(list.Elements(ns + "person").Select(person => (string?)person.Attribute("id") ?? string.Empty), StringComparer.OrdinalIgnoreCase);

        foreach (string author in authors.Distinct(StringComparer.Ordinal))
        {
            string id = Id(PersonId(author));

            if (ids.Add(id) == true)
            {
                list.Add(new XElement(ns + "person", new XAttribute("displayName", author), new XAttribute("id", id), new XAttribute("userId", author), new XAttribute("providerId", "None")));
            }
        }

        return list;
    }

    /// <summary>The people of a person list: id to name.</summary>
    public static Dictionary<string, string> ReadPersons(XElement list)
    {
        Dictionary<string, string> persons = new(StringComparer.OrdinalIgnoreCase);

        foreach (XElement person in list.Elements().Where(element => element.Name.LocalName == "person"))
        {
            if ((string?)person.Attribute("id") is string id)
            {
                persons[id] = (string?)person.Attribute("displayName") ?? string.Empty;
            }
        }

        return persons;
    }

    /// <summary>The threads of a threadedComments part, with their replies; a comment whose text or cell cannot be read is left out.</summary>
    public static List<CommentInfo> Read(XElement root, IReadOnlyDictionary<string, string> persons)
    {
        List<CommentInfo> threads = [];
        Dictionary<string, int> byId = new(StringComparer.OrdinalIgnoreCase);

        foreach (XElement element in root.Elements().Where(element => element.Name.LocalName == "threadedComment"))
        {
            if (CellAddress.TryParse((string?)element.Attribute("ref"), out CellAddress cell) == false)
            {
                continue;
            }

            string text = string.Concat(element.Elements().Where(child => child.Name.LocalName == "text").Select(child => child.Value));
            string author = "Unknown";

            if ((string?)element.Attribute("personId") is string personId && persons.TryGetValue(personId, out string? name) == true && name.Trim().Length > 0)
            {
                author = name.Length switch
                {
                    > 255 => name[..255],
                    _ => name,
                };
            }

            if (text.Length == 0 || text.Length > CellValue.MaxTextLength)
            {
                continue;
            }

            DateTime? date = null;

            if (DateTime.TryParse((string?)element.Attribute("dT"), CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime written) == true)
            {
                date = written;
            }

            string? parent = (string?)element.Attribute("parentId");

            if (parent is not null && byId.TryGetValue(parent, out int index) == true)
            {
                Comment thread = threads[index].Comment;
                threads[index] = threads[index] with { Comment = thread with { Replies = [.. thread.Replies, new CommentReply(author, text) { Date = date }] } };

                continue;
            }

            if ((string?)element.Attribute("id") is string id)
            {
                byId[id] = threads.Count;
            }

            threads.Add(new CommentInfo(cell, new Comment(author, text) { Date = date, Done = (string?)element.Attribute("done") is "1" or "true" }));
        }

        return threads;
    }

    /// <summary>A reply's id: derived from the thread's, so that the same thread written twice gets the same ids.</summary>
    private static Guid ReplyId(Guid thread, int index)
    {
        byte[] bytes = thread.ToByteArray();
        bytes[15] ^= (byte)index;
        bytes[14] ^= (byte)(index >> 8);

        return new Guid(bytes);
    }

    private static XElement Element(XNamespace ns, CellAddress cell, string author, string text, DateTime date, Guid id, Guid? parent, bool done)
    {
        XElement element = new(
            ns + "threadedComment",
            new XAttribute("ref", cell.ToString()),
            new XAttribute("dT", date.ToString("yyyy-MM-ddTHH:mm:ss.ff", CultureInfo.InvariantCulture)),
            new XAttribute("personId", Id(PersonId(author))),
            new XAttribute("id", Id(id)));

        if (parent is Guid parentId)
        {
            element.Add(new XAttribute("parentId", Id(parentId)));
        }

        if (done == true)
        {
            element.Add(new XAttribute("done", "1"));
        }

        element.Add(new XElement(ns + "text", text));

        return element;
    }
}
