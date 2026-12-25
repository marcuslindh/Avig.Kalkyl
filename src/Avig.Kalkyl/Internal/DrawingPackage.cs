using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Document;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// Writes the parts behind charts and pictures into a package, picking names no other part has,
/// and remembers the content types they need. Targets are written from the package root
/// (<c>/xl/charts/chart1.xml</c>), so they are right whichever folder the drawing is in.
/// </summary>
internal sealed class DrawingPackage
{
    private readonly ZipArchive archive;
    private readonly HashSet<string> paths;
    private readonly HashSet<int> mediaNumbers = [];

    public DrawingPackage(ZipArchive archive, IEnumerable<string> existingPaths)
    {
        this.archive = archive;
        paths = new HashSet<string>(existingPaths, StringComparer.OrdinalIgnoreCase);

        foreach (string path in paths)
        {
            // xl/media/image12.png: the number is taken, whatever the format.
            if (path.StartsWith("xl/media/image", StringComparison.OrdinalIgnoreCase) == true)
            {
                string rest = path["xl/media/image".Length..];
                int dot = rest.IndexOf('.', StringComparison.Ordinal);

                if (dot > 0 && int.TryParse(rest[..dot], System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int number) == true)
                {
                    mediaNumbers.Add(number);
                }
            }
        }
    }

    /// <summary>What a save after <see cref="Workbook.RemoveActiveContent"/> leaves out, which also applies to the drawings added to.</summary>
    public ActiveContentRemoval Removal { get; init; } = ActiveContentRemoval.None;

    /// <summary>Overrides for [Content_Types].xml: part name (with a leading /) and content type.</summary>
    public List<(string PartName, string ContentType)> Overrides { get; } = [];

    /// <summary>Defaults for [Content_Types].xml: image extension and content type.</summary>
    public SortedDictionary<string, string> ImageTypes { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>Writes a new drawing part with its charts and pictures, and returns the drawing's path.</summary>
    public async Task<string> WriteDrawingAsync(IReadOnlyList<DrawingItem> items, CancellationToken cancellationToken)
    {
        string drawingPath = Unused("xl/drawings/drawing", ".xml");
        DrawingContext context = DrawingXml.NewContext([], 2);
        await WritePartAsync(drawingPath, xml => DrawingXml.WriteDrawingAsync(xml, items, context), cancellationToken);
        List<PartRelationship> relationships = await WriteTargetsAsync(context, cancellationToken);
        await WritePartAsync(Ooxml.RelationshipsPath(drawingPath), xml => DrawingXml.WriteRelationshipsAsync(xml, relationships), cancellationToken);
        Overrides.Add(("/" + drawingPath, DrawingXml.DrawingContentType));

        return drawingPath;
    }

    /// <summary>Writes the comments part and the VML drawing of a sheet's notes, and returns their paths.</summary>
    public async Task<(string Comments, string Vml)> WriteNotesAsync(IReadOnlyList<(CellAddress Cell, Note Note)> notes, CancellationToken cancellationToken)
    {
        string commentsPath = Unused("xl/comments", ".xml");
        string vmlPath = Unused("xl/drawings/vmlDrawing", ".vml");
        int number = int.Parse(vmlPath["xl/drawings/vmlDrawing".Length..^4], System.Globalization.CultureInfo.InvariantCulture);
        await WritePartAsync(commentsPath, xml => NotesXml.WriteCommentsAsync(xml, notes), cancellationToken);
        await WriteTextAsync(vmlPath, NotesXml.Vml(notes, number * 1024 + 1, number), cancellationToken);
        Overrides.Add(("/" + commentsPath, NotesXml.CommentsContentType));
        Overrides.Add(("/" + vmlPath, NotesXml.VmlContentType));

        return (commentsPath, vmlPath);
    }

    /// <summary>Writes the threadedComments part of a sheet's comment threads, and returns its path.</summary>
    public async Task<string> WriteThreadedCommentsAsync(IReadOnlyList<(CellAddress Cell, Comment Comment, Guid Id)> comments, DateTime now, CancellationToken cancellationToken)
    {
        string path = Unused("xl/threadedComments/threadedComment", ".xml");
        XElement part = ThreadedCommentsXml.Part(comments, now);
        await WritePartAsync(path, xml => part.WriteToAsync(xml, cancellationToken), cancellationToken);
        Overrides.Add(("/" + path, ThreadedCommentsXml.ThreadedContentType));

        return path;
    }

    /// <summary>Writes a part as text, for VML, which is not written with an XmlWriter.</summary>
    public async Task WriteTextAsync(string path, string text, CancellationToken cancellationToken)
    {
        ZipArchiveEntry entry = archive.CreateEntry(path, CompressionLevel.Optimal);
        await using Stream stream = await entry.OpenAsync(cancellationToken);
        byte[] bytes = System.Text.Encoding.UTF8.GetBytes(text);
        await stream.WriteAsync(bytes, cancellationToken);
    }

    /// <summary>
    /// Writes an opened file's drawing part with new anchors after its own, and its .rels with
    /// the new relationships after its own. Returns the two paths, which the caller must not copy.
    /// </summary>
    public async Task<string[]> AppendToDrawingAsync(ZipArchive original, ZipArchiveEntry drawing, IReadOnlyList<DrawingItem> items, CancellationToken cancellationToken, Action<XElement>? transform = null)
    {
        string drawingPath = drawing.FullName.Replace('\\', '/');
        string relsPath = Ooxml.RelationshipsPath(drawingPath);
        HashSet<string> usedIds = await ReadRelationshipIdsAsync(original, relsPath, cancellationToken);
        await AddReferencedIdsAsync(original, drawingPath, usedIds, cancellationToken);
        int firstShapeId;

        // The drawing is read here for the first time: the package copies drawings it does not
        // add to without looking at them. Reading it whole before writing anything means the
        // copy below cannot fail half-way.
        try
        {
            firstShapeId = await MaxShapeIdAsync(drawing, cancellationToken) + 1;
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the drawing {drawingPath} is not valid XML ({exception.Message}), so nothing can be added to it.", exception);
        }

        DrawingContext context = DrawingXml.NewContext(usedIds, firstShapeId);

        await WritePartAsync(drawingPath, async xml =>
        {
            await using Stream stream = await XmlParts.OpenEntryAsync(drawing, cancellationToken);
            using XmlReader reader = XmlParts.CreateReader(stream);
            await reader.MoveToContentAsync();
            await xml.WriteStartDocumentAsync(true);
            await xml.WriteStartElementAsync(reader.Prefix, reader.LocalName, reader.NamespaceURI);
            await xml.WriteAttributesAsync(reader, true);

            if (reader.IsEmptyElement == false)
            {
                await reader.ReadAsync();

                IReadOnlySet<string> removedIds = Removal.RemovedIds(drawingPath);
                IReadOnlySet<string> removedShapes = Removal.RemovedShapesOf(drawingPath);

                // The file's own anchors moved, or taken away, by what was changed since it was opened.
                if (transform is not null)
                {
                    XElement anchors = new(XName.Get(reader.LocalName, reader.NamespaceURI));

                    while (reader.EOF == false && XmlParts.IsEnd(reader, 0) == false)
                    {
                        if (reader.NodeType == XmlNodeType.Element)
                        {
                            anchors.Add(await XNode.ReadFromAsync(reader, cancellationToken));

                            continue;
                        }

                        await reader.ReadAsync();
                    }

                    transform(anchors);

                    foreach (XElement anchor in anchors.Elements())
                    {
                        await anchor.WriteToAsync(xml, cancellationToken);
                    }
                }

                while (reader.EOF == false && XmlParts.IsEnd(reader, 0) == false)
                {
                    // When active content is removed, the anchors are cleaned as the copy would have cleaned them.
                    if (Removal.IsActive == true && reader.NodeType == XmlNodeType.Element)
                    {
                        XElement anchor = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);

                        if (ActiveContentRemoval.Clean(anchor, removedIds, removedShapes) == true)
                        {
                            await anchor.WriteToAsync(xml, cancellationToken);
                        }

                        continue;
                    }

                    await xml.WriteNodeAsync(reader, true);
                }
            }

            await DrawingXml.WriteAnchorsAsync(xml, items, context);
            await xml.WriteEndElementAsync();
            await xml.WriteEndDocumentAsync();
        }, cancellationToken);

        List<PartRelationship> relationships = await WriteTargetsAsync(context, cancellationToken);

        await WritePartAsync(relsPath, async xml =>
        {
            await xml.WriteStartDocumentAsync(true);
            await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);
            await CopyRelationshipsAsync(original, relsPath, xml, Removal.RemovedIds(drawingPath), cancellationToken);
            await DrawingXml.WriteRelationshipElementsAsync(xml, relationships);
            await xml.WriteEndElementAsync();
            await xml.WriteEndDocumentAsync();
        }, cancellationToken);

        paths.Add(relsPath);

        return [drawingPath, relsPath];
    }

    /// <summary>The Relationship elements of an opened .rels part, copied as they are, except those whose Id is in <paramref name="removedIds"/>.</summary>
    public static async Task CopyRelationshipsAsync(ZipArchive original, string relsPath, XmlWriter xml, IReadOnlySet<string> removedIds, CancellationToken cancellationToken)
    {
        if (XmlParts.TryFindEntry(original, relsPath, out ZipArchiveEntry? entry) == false)
        {
            return;
        }

        await ActiveContentRemoval.CopyRelationshipsAsync(entry, xml, removedIds, cancellationToken);
    }

    /// <summary>Every Id in a .rels part, external relationships included, so that none is reused.</summary>
    public static async Task<HashSet<string>> ReadRelationshipIdsAsync(ZipArchive original, string relsPath, CancellationToken cancellationToken)
    {
        HashSet<string> ids = new(StringComparer.Ordinal);

        if (XmlParts.TryFindEntry(original, relsPath, out ZipArchiveEntry? entry) == false)
        {
            return ids;
        }

        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);

        while (await reader.ReadAsync() == true)
        {
            if (XmlParts.IsElement(reader, "Relationship") == true && reader.GetAttribute("Id") is string id)
            {
                ids.Add(id);
            }
        }

        return ids;
    }

    /// <summary>
    /// Adds the relationship ids a part refers to, whether they are in its .rels or not: an element whose relationship
    /// is lost in a damaged file must not get one that is added. The cells of a sheet have none, and are passed over.
    /// </summary>
    public static async Task AddReferencedIdsAsync(ZipArchive original, string partPath, HashSet<string> ids, CancellationToken cancellationToken)
    {
        if (XmlParts.TryFindEntry(original, partPath, out ZipArchiveEntry? entry) == false)
        {
            return;
        }

        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);
        await reader.ReadAsync();

        while (reader.EOF == false)
        {
            if (XmlParts.IsElement(reader, "sheetData") == true)
            {
                await reader.SkipAsync();

                continue;
            }

            while (reader.MoveToNextAttribute() == true)
            {
                if (reader.NamespaceURI.EndsWith("/relationships", StringComparison.Ordinal) == true)
                {
                    ids.Add(reader.Value);
                }
            }

            await reader.ReadAsync();
        }
    }

    /// <summary>The first "rIdN" not in the set, which is then added to it.</summary>
    public static string NextId(HashSet<string> used)
    {
        int number = 1;

        while (used.Contains("rId" + SheetXml.Text(number)) == true)
        {
            number++;
        }

        string id = "rId" + SheetXml.Text(number);
        used.Add(id);

        return id;
    }

    /// <summary>Writes the chart parts and images a drawing refers to, and returns the drawing's relationships to them and to its links.</summary>
    private async Task<List<PartRelationship>> WriteTargetsAsync(DrawingContext context, CancellationToken cancellationToken)
    {
        List<PartRelationship> relationships = [];

        foreach (DrawingTarget target in context.Targets)
        {
            if (target.Chart is not null)
            {
                string chartPath = Unused("xl/charts/chart", ".xml");
                await WritePartAsync(chartPath, xml => ChartXml.WriteChartAsync(xml, (DrawingItem)target.Chart), cancellationToken);
                relationships.Add(new PartRelationship(target.Id, DrawingXml.ChartRelationship, "/" + chartPath));
                Overrides.Add(("/" + chartPath, DrawingXml.ChartContentType));

                continue;
            }

            if (target.Link is Hyperlink link)
            {
                if (link.IsExternal == true)
                {
                    relationships.Add(new PartRelationship(target.Id, DrawingXml.HyperlinkRelationship, link.Url!, true));
                }
                else
                {
                    // A link inside the workbook is a fragment, as Excel writes it, not a part.
                    relationships.Add(new PartRelationship(target.Id, DrawingXml.HyperlinkRelationship, "#" + link.Location));
                }

                continue;
            }

            Picture picture = target.Image!;
            string imagePath = UnusedMedia(picture.Extension);

            // Images are compressed already; deflating them again costs time and saves nothing.
            // An SVG is text and does shrink.
            CompressionLevel level = CompressionLevel.NoCompression;

            if (picture.Format == PictureFormat.Svg)
            {
                level = CompressionLevel.Optimal;
            }

            ZipArchiveEntry entry = archive.CreateEntry(imagePath, level);

            await using (Stream entryStream = await entry.OpenAsync(cancellationToken))
            {
                await entryStream.WriteAsync(picture.Data, cancellationToken);
            }

            relationships.Add(new PartRelationship(target.Id, DrawingXml.ImageRelationship, "/" + imagePath));
            ImageTypes[picture.Extension] = picture.ContentType;
        }

        return relationships;
    }

    /// <summary>The highest cNvPr id in a drawing: shape ids must be unique within it.</summary>
    private static async Task<int> MaxShapeIdAsync(ZipArchiveEntry drawing, CancellationToken cancellationToken)
    {
        int max = 1;
        await using Stream stream = await XmlParts.OpenEntryAsync(drawing, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);

        while (await reader.ReadAsync() == true)
        {
            if (XmlParts.IsElement(reader, "cNvPr") == true
                && int.TryParse(reader.GetAttribute("id"), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int id) == true)
            {
                max = Math.Max(max, id);
            }
        }

        return max;
    }

    /// <summary>
    /// Copies a part of the opened file and what it leads to (a drawing's charts, a chart's style,
    /// colours, embedded workbook and shapes) under new names, for a copy of a sheet. Pictures are
    /// shared, not copied, and external targets stay. <paramref name="transform"/> changes an XML part
    /// before it is written (a chart's series formulas); <paramref name="copied"/> maps the parts copied
    /// so far to their copies. Returns the copy's path.
    /// </summary>
    public async Task<string> CopyTreeAsync(ZipArchive original, string source, IReadOnlyDictionary<string, string> contentTypes, Action<string, XDocument> transform, Dictionary<string, string> copied, CancellationToken cancellationToken, IReadOnlyList<DrawingItem>? added = null)
    {
        List<PartRelationship> addedRelationships = [];

        if (copied.TryGetValue(source, out string? done) == true)
        {
            return done;
        }

        string name = Path.GetFileNameWithoutExtension(source);
        string folder = source[..(source.Length - Path.GetFileName(source).Length)];
        string suffix = Path.GetExtension(source);
        string target = Unused(folder + name.TrimEnd("0123456789".ToCharArray()), suffix);
        copied[source] = target;

        if (XmlParts.TryFindEntry(original, source, out ZipArchiveEntry? entry) == false)
        {
            return target;
        }

        if (string.Equals(suffix, ".xml", StringComparison.OrdinalIgnoreCase) == true)
        {
            XDocument document;

            await using (Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken))
            {
                using XmlReader reader = XmlParts.CreateReader(stream);
                document = await XDocument.LoadAsync(reader, LoadOptions.None, cancellationToken);
            }

            transform(source, document);

            if (added is { Count: > 0 } && document.Root is XElement root)
            {
                addedRelationships = await WriteWithAddedAsync(original, source, target, root, added, cancellationToken);
            }
            else
            {
                await WritePartAsync(target, xml => document.SaveAsync(xml, cancellationToken), cancellationToken);
            }
        }
        else
        {
            ZipArchiveEntry copy = archive.CreateEntry(target, CompressionLevel.Optimal);
            await using Stream input = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            await using Stream output = await copy.OpenAsync(cancellationToken);
            await input.CopyToAsync(output, cancellationToken);
        }

        if (contentTypes.TryGetValue(source, out string? contentType) == true)
        {
            Overrides.Add(("/" + target, contentType));
        }

        string relsPath = Ooxml.RelationshipsPath(source);

        if (XmlParts.TryFindEntry(original, relsPath, out ZipArchiveEntry? relsEntry) == false)
        {
            if (addedRelationships.Count > 0)
            {
                await WritePartAsync(Ooxml.RelationshipsPath(target), xml => DrawingXml.WriteRelationshipsAsync(xml, addedRelationships), cancellationToken);
            }

            return target;
        }

        XElement relationships;

        await using (Stream stream = await XmlParts.OpenEntryAsync(relsEntry, cancellationToken))
        {
            using XmlReader reader = XmlParts.CreateReader(stream);
            relationships = await XElement.LoadAsync(reader, LoadOptions.None, cancellationToken);
        }

        foreach (XElement relationship in relationships.Elements().Where(element => element.Name.LocalName == "Relationship").ToList())
        {
            if ((string?)relationship.Attribute("TargetMode") == "External" || (string?)relationship.Attribute("Target") is not string relative)
            {
                continue;
            }

            // A link to a place in the workbook (#'Data'!A1) is no part.
            if (relative.StartsWith('#') == true)
            {
                continue;
            }

            string resolved = Ooxml.ResolveTarget(source, relative);
            string child = resolved;

            // Pictures are shared by the copies, as Excel shares them.
            if (resolved.StartsWith("xl/media/", StringComparison.OrdinalIgnoreCase) == false)
            {
                child = await CopyTreeAsync(original, resolved, contentTypes, transform, copied, cancellationToken);
            }

            relationship.SetAttributeValue("Target", "/" + child);
        }

        await WritePartAsync(Ooxml.RelationshipsPath(target), async xml =>
        {
            await xml.WriteStartDocumentAsync(true);
            await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);

            foreach (XElement relationship in relationships.Elements())
            {
                await relationship.WriteToAsync(xml, cancellationToken);
            }

            await DrawingXml.WriteRelationshipElementsAsync(xml, addedRelationships);
            await xml.WriteEndElementAsync();
            await xml.WriteEndDocumentAsync();
        }, cancellationToken);

        return target;
    }

    /// <summary>A copy of a drawing part with new anchors after its own; returns the relationships they need.</summary>
    private async Task<List<PartRelationship>> WriteWithAddedAsync(ZipArchive original, string source, string target, XElement root, IReadOnlyList<DrawingItem> added, CancellationToken cancellationToken)
    {
        HashSet<string> usedIds = await ReadRelationshipIdsAsync(original, Ooxml.RelationshipsPath(source), cancellationToken);
        await AddReferencedIdsAsync(original, source, usedIds, cancellationToken);
        int lastShapeId = 1;

        foreach (XAttribute id in root.Descendants().Where(element => element.Name.LocalName == "cNvPr").Attributes("id"))
        {
            if (int.TryParse(id.Value, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int number) == true)
            {
                lastShapeId = Math.Max(lastShapeId, number);
            }
        }

        DrawingContext context = DrawingXml.NewContext(usedIds, lastShapeId + 1);

        await WritePartAsync(target, async xml =>
        {
            await xml.WriteStartDocumentAsync(true);
            await xml.WriteStartElementAsync(root.GetPrefixOfNamespace(root.Name.Namespace), root.Name.LocalName, root.Name.NamespaceName);

            foreach (XAttribute attribute in root.Attributes())
            {
                string? prefix = root.GetPrefixOfNamespace(attribute.Name.Namespace);

                if (attribute.IsNamespaceDeclaration == true && attribute.Name.LocalName == "xmlns")
                {
                    continue;
                }

                await xml.WriteAttributeStringAsync(prefix, attribute.Name.LocalName, attribute.Name.NamespaceName, attribute.Value);
            }

            foreach (XElement anchor in root.Elements())
            {
                await anchor.WriteToAsync(xml, cancellationToken);
            }

            await DrawingXml.WriteAnchorsAsync(xml, added, context);
            await xml.WriteEndElementAsync();
            await xml.WriteEndDocumentAsync();
        }, cancellationToken);

        return await WriteTargetsAsync(context, cancellationToken);
    }

    /// <summary>Writes a picture into xl/media and returns its path; its type goes into the defaults.</summary>
    public async Task<string> WriteImageAsync(Picture picture, CancellationToken cancellationToken)
    {
        string imagePath = UnusedMedia(picture.Extension);
        ZipArchiveEntry entry = archive.CreateEntry(imagePath, CompressionLevel.NoCompression);

        await using (Stream entryStream = await entry.OpenAsync(cancellationToken))
        {
            await entryStream.WriteAsync(picture.Data, cancellationToken);
        }

        ImageTypes[picture.Extension] = picture.ContentType;

        return imagePath;
    }

    /// <summary>Writes a part with an XmlWriter, for parts this package does not own (the rich values of pictures in cells).</summary>
    public Task WriteXmlPartAsync(string path, Func<XmlWriter, Task> write, CancellationToken cancellationToken)
    {
        return WritePartAsync(path, write, cancellationToken);
    }

    /// <summary>A new entry in the package being written.</summary>
    public ZipArchiveEntry CreateEntry(string path)
    {
        return archive.CreateEntry(path, CompressionLevel.Optimal);
    }

    /// <summary>A new part name for a copy of a table part.</summary>
    public string UnusedTablePath()
    {
        return Unused("xl/tables/table", ".xml");
    }

    /// <summary>Names that parts written elsewhere have (the new tables), which a part written here must not get.</summary>
    public void Reserve(IEnumerable<string> names)
    {
        paths.UnionWith(names);
    }

    private string Unused(string prefix, string suffix)
    {
        int number = 1;

        while (paths.Contains(prefix + SheetXml.Text(number) + suffix) == true)
        {
            number++;
        }

        string path = prefix + SheetXml.Text(number) + suffix;
        paths.Add(path);

        return path;
    }

    /// <summary>A media path whose number no image of any format has, as Excel numbers them: image1.png, image2.svg.</summary>
    private string UnusedMedia(string extension)
    {
        int number = 1;

        while (paths.Contains("xl/media/image" + SheetXml.Text(number) + "." + extension) == true || mediaNumbers.Contains(number) == true)
        {
            number++;
        }

        mediaNumbers.Add(number);
        string path = "xl/media/image" + SheetXml.Text(number) + "." + extension;
        paths.Add(path);

        return path;
    }

    private async Task WritePartAsync(string path, Func<XmlWriter, Task> write, CancellationToken cancellationToken)
    {
        ZipArchiveEntry entry = archive.CreateEntry(path, CompressionLevel.Optimal);
        await using Stream entryStream = await entry.OpenAsync(cancellationToken);
        await using XmlWriter xml = XmlWriter.Create(entryStream, XlsxWriter.XmlSettings);
        await write(xml);
        await xml.FlushAsync();
    }
}
