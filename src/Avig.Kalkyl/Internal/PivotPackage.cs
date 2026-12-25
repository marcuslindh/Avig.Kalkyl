using Avig.Kalkyl.Reading;
using System.Xml.Linq;
using System.IO.Compression;
using System.Xml;
using Avig.Kalkyl.Writing;

namespace Avig.Kalkyl.Internal;

/// <summary>What a sheet needs for the pivot tables, slicers and tables on it: relationships, and the slicers part for its extLst.</summary>
internal sealed class SheetPivotParts
{
    /// <summary>Relationship types and targets, from the package root, to add to the sheet's .rels.</summary>
    public List<(string Type, string Target)> Relationships { get; } = [];

    /// <summary>The slicers part, when the sheet shows slicers; its relationship must be listed in the sheet's extLst.</summary>
    public string? SlicersTarget { get; set; }

    /// <summary>The table parts on the sheet, in order; each needs a tablePart in the sheet.</summary>
    public List<string> TableTargets { get; } = [];

    /// <summary>The relationship id each target got in the sheet's .rels, filled in when the .rels is written.</summary>
    public Dictionary<string, string> Ids { get; } = new(StringComparer.Ordinal);

    /// <summary>A new VML drawing for the notes, which the sheet must point to with legacyDrawing.</summary>
    public string? LegacyDrawingTarget { get; set; }

    /// <summary>The relationship ids of the new table parts, for tableParts.</summary>
    public IReadOnlyList<string> TableIds => [.. TableTargets.Select(target => Ids[target])];
}

/// <summary>
/// Writes the parts of the pivot tables, slicers and tables the package adds, picking names no other
/// part has, and collects what the workbook, the sheets and [Content_Types].xml must point to.
/// </summary>
internal sealed class PivotPackage
{
    private readonly ZipArchive archive;
    private readonly HashSet<string> paths;

    public PivotPackage(ZipArchive archive, IEnumerable<string> existingPaths)
    {
        this.archive = archive;
        paths = new HashSet<string>(existingPaths, StringComparer.OrdinalIgnoreCase);
    }

    /// <summary>The names of the parts, those of the file and those written here.</summary>
    public IEnumerable<string> Paths => paths;

    /// <summary>Workbook relationships to add: type and target from the package root.</summary>
    public List<(string Type, string Target)> WorkbookRelationships { get; } = [];

    /// <summary>The pivotCache entries for workbook.xml: cache id and the index of its relationship in <see cref="WorkbookRelationships"/>.</summary>
    public List<(int CacheId, int Relationship)> PivotCaches { get; } = [];

    /// <summary>The indexes in <see cref="WorkbookRelationships"/> of the slicer caches, for the workbook's extLst.</summary>
    public List<int> SlicerCaches { get; } = [];

    /// <summary>The defined names Excel keeps for slicer caches (Slicer_Year), each #N/A.</summary>
    public List<string> DefinedNames { get; } = [];

    public Dictionary<Worksheet, SheetPivotParts> Sheets { get; } = [];

    /// <summary>Overrides for [Content_Types].xml.</summary>
    public List<(string PartName, string ContentType)> Overrides { get; } = [];

    public bool IsEmpty => WorkbookRelationships.Count == 0 && Sheets.Count == 0;

    /// <summary>Parts of the opened file written again with the new notes in them, which the copy must skip.</summary>
    public List<string> ReplacedPaths { get; } = [];

    /// <summary>Writes every part. The pivot tables are rendered already, by <see cref="PivotRegistry.RenderAll"/>.</summary>
    public async Task WriteAsync(Workbook book, StyleRegistry styles, Func<Worksheet, int> sheetId, CancellationToken cancellationToken, ZipArchive? original = null)
    {
        // A sheet with rows or columns inserted or deleted gets its own notes moved, new ones or not.
        foreach (Worksheet sheet in book.Sheets.Where(sheet => sheet.Extras.LegacyNotes.Count > 0 || (book.StructureChanges.Count > 0 && sheet.CommentsPath is not null)))
        {
            await WriteNotesAsync(sheet, original, cancellationToken);
        }

        await WriteThreadsAsync(book, original, cancellationToken);

        PivotRegistry registry = book.Pivots;
        Dictionary<string, (PivotCacheData Data, long PivotCacheId)> caches = new(StringComparer.Ordinal);
        HashSet<long> usedIds = [.. registry.Loaded.PivotCacheIds];

        foreach ((int cacheId, PivotSource source, List<CreatedPivot> pivots) in registry.CacheGroups)
        {
            Result<PivotCacheData> read = PivotCacheData.Read(source);

            if (read.IsFailure(out string? error, out _, out PivotCacheData? data) == true)
            {
                throw new InvalidOperationException($"The pivot table cache for {source.Display} cannot be written: {error}");
            }

            long pivotCacheId = 1_000_000L + cacheId;

            while (usedIds.Add(pivotCacheId) == false)
            {
                pivotCacheId++;
            }

            caches[source.Key] = (data, pivotCacheId);
            bool[] shared = new bool[data.FieldNames.Count];

            for (int field = 0; field < shared.Length; field++)
            {
                shared[field] = data.SharedItems[field].Exists(value => value.Kind == CellKind.Text) == true
                    || pivots.Exists(pivot => pivot.Rendering is not null && (pivot.Rendering.Axes[field] != PivotAxis.None || pivot.Rendering.Grid.Items[field].Count > 0)) == true;
            }

            string definitionPath = Unused("xl/pivotCache/pivotCacheDefinition", ".xml");
            string recordsPath = Unused("xl/pivotCache/pivotCacheRecords", ".xml");
            await WritePartAsync(definitionPath, xml => PivotXml.WriteCacheDefinitionAsync(xml, data, source, shared, "rId1", pivotCacheId, format => FormatId(styles, format)), cancellationToken);
            await WritePartAsync(Ooxml.RelationshipsPath(definitionPath), xml => DrawingXml.WriteRelationshipsAsync(xml, [new PartRelationship("rId1", PivotXml.PivotCacheRecordsRelationship, "/" + recordsPath)]), cancellationToken);
            await WritePartAsync(recordsPath, xml => PivotXml.WriteCacheRecordsAsync(xml, data, shared), cancellationToken);
            Overrides.Add(("/" + definitionPath, PivotXml.PivotCacheDefinitionContentType));
            Overrides.Add(("/" + recordsPath, PivotXml.PivotCacheRecordsContentType));
            PivotCaches.Add((cacheId, WorkbookRelationships.Count));
            WorkbookRelationships.Add((PivotXml.PivotCacheDefinitionRelationship, "/" + definitionPath));

            foreach (CreatedPivot pivot in pivots)
            {
                PivotRendering rendering = pivot.Rendering!;
                string tablePath = Unused("xl/pivotTables/pivotTable", ".xml");
                await WritePartAsync(tablePath, xml => PivotXml.WritePivotTableAsync(xml, pivot, rendering, format => FormatId(styles, format)), cancellationToken);
                await WritePartAsync(Ooxml.RelationshipsPath(tablePath), xml => DrawingXml.WriteRelationshipsAsync(xml, [new PartRelationship("rId1", PivotXml.PivotCacheDefinitionRelationship, "/" + definitionPath)]), cancellationToken);
                Overrides.Add(("/" + tablePath, PivotXml.PivotTableContentType));
                SheetParts(pivot.Sheet).Relationships.Add((PivotXml.PivotTableRelationship, "/" + tablePath));
            }
        }

        foreach (SlicerCacheModel slicerCache in registry.SlicerCaches)
        {
            (PivotCacheData data, long pivotCacheId) = caches[slicerCache.SourceKey];
            string path = Unused("xl/slicerCaches/slicerCache", ".xml");
            await WritePartAsync(path, xml => PivotXml.WriteSlicerCacheAsync(xml, slicerCache, data, sheetId, pivotCacheId), cancellationToken);
            Overrides.Add(("/" + path, PivotXml.SlicerCacheContentType));
            SlicerCaches.Add(WorkbookRelationships.Count);
            WorkbookRelationships.Add((PivotXml.SlicerCacheRelationship, "/" + path));
            DefinedNames.Add(slicerCache.Name);
        }

        foreach (CreatedTable table in book.TableList.Created)
        {
            string path = Unused("xl/tables/table", ".xml");
            await WritePartAsync(path, xml => TableXml.WriteTableAsync(xml, table), cancellationToken);
            Overrides.Add(("/" + path, TableXml.TableContentType));
            SheetPivotParts parts = SheetParts(table.Sheet);
            parts.Relationships.Add((TableXml.TableRelationship, "/" + path));
            parts.TableTargets.Add("/" + path);
        }

        foreach (IGrouping<Worksheet, CreatedSlicer> sheet in registry.Slicers.GroupBy(slicer => slicer.Sheet))
        {
            string path = Unused("xl/slicers/slicer", ".xml");
            await WritePartAsync(path, xml => PivotXml.WriteSlicersAsync(xml, sheet), cancellationToken);
            Overrides.Add(("/" + path, PivotXml.SlicerContentType));
            SheetPivotParts parts = SheetParts(sheet.Key);
            parts.SlicersTarget = "/" + path;
            parts.Relationships.Add((PivotXml.SlicerRelationship, "/" + path));
        }
    }

    /// <summary>
    /// The parts of a sheet's new notes. A sheet of the opened file that has a comments part or a
    /// VML drawing gets the new notes added to them, written again at their own paths; otherwise
    /// the parts are new and the sheet gets relationships to them.
    /// </summary>
    private async Task WriteNotesAsync(Worksheet sheet, ZipArchive? original, CancellationToken cancellationToken)
    {
        IReadOnlyList<(CellAddress Cell, Note Note)> notes = sheet.Extras.LegacyNotes;
        List<Formulas.FormulaMover.Change> moves = sheet.Workbook.CurrentStructureChanges();

        if (notes.Count == 0 && (original is null || sheet.CommentsPath is null))
        {
            return;
        }

        SheetPivotParts parts = SheetParts(sheet);
        ZipArchiveEntry? entry = null;

        if (original is not null && sheet.CommentsPath is string commentsPath && XmlParts.TryFindEntry(original, commentsPath, out entry) == true)
        {
            XElement comments;

            await using (Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken))
            {
                using XmlReader reader = XmlParts.CreateReader(stream);
                comments = XElement.Load(reader);
            }

            StructureXml.MoveComments(comments, sheet.Name, moves);
            NotesXml.AddComments(comments, notes);
            await WritePartAsync(commentsPath, xml => comments.WriteToAsync(xml, cancellationToken), cancellationToken);
            ReplacedPaths.Add(commentsPath);
        }
        else
        {
            string path = Unused("xl/comments", ".xml");
            await WritePartAsync(path, xml => NotesXml.WriteCommentsAsync(xml, notes), cancellationToken);
            Overrides.Add(("/" + path, NotesXml.CommentsContentType));
            parts.Relationships.Add((NotesXml.CommentsRelationship, "/" + path));
        }

        if (original is not null && sheet.VmlPath is string vmlPath && XmlParts.TryFindEntry(original, vmlPath, out entry) == true)
        {
            string vml;

            await using (Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken))
            {
                using StreamReader reader = new(stream);
                vml = await reader.ReadToEndAsync(cancellationToken);
            }

            await WriteTextAsync(vmlPath, NotesXml.AppendToVml(StructureXml.MoveVml(vml, sheet.Name, moves), notes), cancellationToken);
            ReplacedPaths.Add(vmlPath);
        }
        else
        {
            string path = Unused("xl/drawings/vmlDrawing", ".vml");
            int number = int.Parse(path["xl/drawings/vmlDrawing".Length..^4], System.Globalization.CultureInfo.InvariantCulture);
            await WriteTextAsync(path, NotesXml.Vml(notes, number * 1024 + 1, number), cancellationToken);
            Overrides.Add(("/" + path, NotesXml.VmlContentType));
            parts.Relationships.Add((NotesXml.VmlRelationship, "/" + path));
            parts.LegacyDrawingTarget = "/" + path;
        }
    }

    /// <summary>
    /// The threadedComments parts of the sheets with new comment threads (added to the file's own part
    /// when the sheet has one) and the workbook's person list with their authors.
    /// </summary>
    private async Task WriteThreadsAsync(Workbook book, ZipArchive? original, CancellationToken cancellationToken)
    {
        DateTime now = book.Clock.GetLocalNow().DateTime;
        SortedSet<string> authors = new(StringComparer.Ordinal);

        foreach (Worksheet sheet in book.Sheets.Where(sheet => sheet.Extras.Comments.Count > 0))
        {
            authors.UnionWith(sheet.Extras.Comments.SelectMany(item => item.Comment.Replies.Select(reply => reply.Author).Prepend(item.Comment.Author)));

            if (original is not null && sheet.ThreadedCommentsPath is string threadedPath && (await ReadAsync(original, threadedPath, cancellationToken)).IsSuccess(out XElement? threads) == true)
            {
                // The file's threads move with rows and columns inserted or deleted; the new ones are where they are.
                StructureXml.MoveSheetElement(threads, sheet.Name, book.CurrentStructureChanges());
                ThreadedCommentsXml.Add(threads, sheet.Extras.Comments, now);
                await WritePartAsync(threadedPath, xml => threads.WriteToAsync(xml, cancellationToken), cancellationToken);
                ReplacedPaths.Add(threadedPath);

                continue;
            }

            string path = Unused("xl/threadedComments/threadedComment", ".xml");
            XElement part = ThreadedCommentsXml.Part(sheet.Extras.Comments, now);
            await WritePartAsync(path, xml => part.WriteToAsync(xml, cancellationToken), cancellationToken);
            Overrides.Add(("/" + path, ThreadedCommentsXml.ThreadedContentType));
            SheetParts(sheet).Relationships.Add((ThreadedCommentsXml.ThreadedRelationship, "/" + path));
        }

        if (authors.Count == 0)
        {
            return;
        }

        if (original is not null && book.Pivots.Loaded.PersonsPath is string personsPath && (await ReadAsync(original, personsPath, cancellationToken)).IsSuccess(out XElement? existing) == true)
        {
            XElement merged = ThreadedCommentsXml.Persons(existing, authors);
            await WritePartAsync(personsPath, xml => merged.WriteToAsync(xml, cancellationToken), cancellationToken);
            ReplacedPaths.Add(personsPath);

            return;
        }

        string persons = Unused("xl/persons/person", ".xml");
        XElement list = ThreadedCommentsXml.Persons(null, authors);
        await WritePartAsync(persons, xml => list.WriteToAsync(xml, cancellationToken), cancellationToken);
        Overrides.Add(("/" + persons, ThreadedCommentsXml.PersonContentType));
        WorkbookRelationships.Add((ThreadedCommentsXml.PersonRelationship, "/" + persons));
    }

    /// <summary>A part of the opened file, read whole; NotFound when it is missing.</summary>
    private static async Task<Result<XElement>> ReadAsync(ZipArchive original, string path, CancellationToken cancellationToken)
    {
        if (XmlParts.TryFindEntry(original, path, out ZipArchiveEntry? entry) == false)
        {
            return Result<XElement>.NotFound($"{path} is not in the file.");
        }

        try
        {
            await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            using XmlReader reader = XmlParts.CreateReader(stream);

            return XElement.Load(reader);
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: {path} is not valid XML ({exception.Message}), so comments cannot be added to it.", exception);
        }
    }

    private async Task WriteTextAsync(string path, string text, CancellationToken cancellationToken)
    {
        ZipArchiveEntry entry = archive.CreateEntry(path, CompressionLevel.Optimal);
        await using Stream stream = await entry.OpenAsync(cancellationToken);
        await stream.WriteAsync(System.Text.Encoding.UTF8.GetBytes(text), cancellationToken);
    }

    /// <summary>The numFmtId of a number format, registered in the styles when it is new; 0 for General.</summary>
    private static int FormatId(StyleRegistry styles, string? format)
    {
        if (format is null)
        {
            return 0;
        }

        return styles.GetFormatId(format);
    }

    private SheetPivotParts SheetParts(Worksheet sheet)
    {
        if (Sheets.TryGetValue(sheet, out SheetPivotParts? parts) == false)
        {
            parts = new SheetPivotParts();
            Sheets[sheet] = parts;
        }

        return parts;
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

    private async Task WritePartAsync(string path, Func<XmlWriter, Task> write, CancellationToken cancellationToken)
    {
        ZipArchiveEntry entry = archive.CreateEntry(path, CompressionLevel.Optimal);
        await using Stream entryStream = await entry.OpenAsync(cancellationToken);
        await using XmlWriter xml = XmlWriter.Create(entryStream, XlsxWriter.XmlSettings);
        await write(xml);
        await xml.FlushAsync();
    }
}
