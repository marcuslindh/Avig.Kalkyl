using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;
using Avig.Kalkyl.Writing;

namespace Avig.Kalkyl.Document;

/// <summary>
/// Writes the document model to a new .xlsx package.
/// <para>
/// For an opened file the original package is the starting point. Every part the model does
/// not own is copied byte for byte. The worksheets are copied element by element with only
/// &lt;sheetData&gt; rewritten (and the panes, columns and filter when they changed), so
/// conditional formatting, merged cells, drawings and the like stay where they were. Unchanged
/// cells are written from their original XML. styles.xml gets new entries appended; the
/// workbook part gets a fresh sheet list. calcChain.xml is dropped, since it may name cells that
/// no longer hold formulas; Excel rebuilds it, and fullCalcOnLoad makes Excel recalculate.
/// </para>
/// </summary>
internal static class DocumentSaver
{
    private static readonly HashSet<string> NoShapes = new(StringComparer.Ordinal);

    /// <summary>The relationships from the sheets of the opened file to the tables taken away (RemoveTable), as (sheet part, id).</summary>
    private static IEnumerable<(string Source, string Id)> RemovedTableRelationships(Workbook book)
    {
        foreach ((Worksheet sheet, FileTablePart part, Formulas.TableDefinition _) in book.RemovedTables)
        {
            if (sheet.Source is SheetSource source && book.Sheets.Contains(sheet) == true)
            {
                yield return (source.Path, part.RelationshipId);
            }
        }
    }

    /// <summary>
    /// The drawing and table parts of the opened file's sheets that had rows or columns inserted or
    /// deleted, and the parts of tables whose range changed, with their sheet.
    /// </summary>
    private static async Task<Dictionary<string, (Worksheet Sheet, bool Table)>> MovedPartsAsync(Workbook book, ZipArchive original, CancellationToken cancellationToken)
    {
        Dictionary<string, (Worksheet Sheet, bool Table)> parts = new(StringComparer.OrdinalIgnoreCase);

        foreach (string name in book.EditedTables)
        {
            if (book.Pivots.Loaded.TableParts.TryGetValue(name, out FileTablePart? part) == true && book.Pivots.Loaded.TableDefinitions.TryGetValue(name, out Formulas.TableDefinition? table) == true && book.Sheets.Contains(table.Sheet) == true)
            {
                parts[part.Path] = (table.Sheet, true);
            }
        }

        HashSet<Worksheet> changed = [.. book.StructureChanges.Select(pair => pair.Sheet)];
        HashSet<string> tables = new(StringComparer.OrdinalIgnoreCase);

        if (changed.Count == 0)
        {
            return parts;
        }

        foreach (Worksheet sheet in book.Sheets.Where(sheet => sheet.Source is not null))
        {
            string sheetPath = sheet.Source!.Path;

            foreach ((string type, string target) in (await XmlParts.ReadRelationshipsAsync(original, Ooxml.RelationshipsPath(sheetPath), cancellationToken)).Values)
            {
                string path = Ooxml.ResolveTarget(sheetPath, target);

                // A table that two sheets point to, in a damaged file, is the first one's, as when it is read.
                if (type.EndsWith("/table", StringComparison.Ordinal) == true && tables.Add(path) == false)
                {
                    continue;
                }

                if (changed.Contains(sheet) == false)
                {
                    continue;
                }

                if (type.EndsWith("/drawing", StringComparison.Ordinal) == true)
                {
                    parts[path] = (sheet, false);
                }
                else if (type.EndsWith("/table", StringComparison.Ordinal) == true || type == ThreadedCommentsXml.ThreadedRelationship)
                {
                    parts[path] = (sheet, true);
                }
            }
        }

        return parts;
    }

    /// <summary>Copies the opened file's theme part with the colours and fonts of the theme set since.</summary>
    private static async Task CopyThemeAsync(ZipArchiveEntry entry, Stream target, Theme theme, CancellationToken cancellationToken)
    {
        XDocument document;

        await using (Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken))
        {
            using XmlReader reader = XmlParts.CreateReader(stream);
            document = await XDocument.LoadAsync(reader, LoadOptions.None, cancellationToken);
        }

        ThemeXml.Apply(document.Root!, theme);
        await using XmlWriter writer = XmlWriter.Create(target, new XmlWriterSettings { Async = true, Encoding = new UTF8Encoding(false) });
        await document.SaveAsync(writer, cancellationToken);
    }

    /// <summary>Copies a drawing or table part of a sheet with its anchors or ranges moved by the rows and columns inserted and deleted.</summary>
    private static async Task CopyMovedAsync(ZipArchiveEntry entry, Stream target, Worksheet sheet, bool table, CancellationToken cancellationToken)
    {
        XDocument document;

        await using (Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken))
        {
            using XmlReader reader = XmlParts.CreateReader(stream);
            document = await XDocument.LoadAsync(reader, LoadOptions.None, cancellationToken);
        }

        List<Formulas.FormulaMover.Change> moves = sheet.Workbook.CurrentStructureChanges();

        if (document.Root is XElement threads && threads.Name.LocalName == "ThreadedComments")
        {
            StructureXml.MoveSheetElement(threads, sheet.Name, moves);
        }
        else if (document.Root is XElement root && table == true)
        {
            StructureXml.MoveTable(root, sheet.Name, moves);
            string partName = entry.FullName.Replace('\\', '/');
            LoadedPivots loaded = sheet.Workbook.Pivots.Loaded;

            foreach (string name in sheet.Workbook.EditedTables)
            {
                if (loaded.TableParts.TryGetValue(name, out FileTablePart? part) == true && string.Equals(part.Path, partName, StringComparison.OrdinalIgnoreCase) == true && loaded.TableDefinitions.TryGetValue(name, out Formulas.TableDefinition? definition) == true)
                {
                    TableXml.ApplyChange(root, definition);
                }
            }
        }
        else if (document.Root is XElement drawing)
        {
            StructureXml.MoveDrawing(drawing, sheet.Name, moves);
        }

        await using XmlWriter writer = XmlWriter.Create(target, new XmlWriterSettings { Async = true, Encoding = new UTF8Encoding(false) });
        await document.SaveAsync(writer, cancellationToken);
    }

    /// <summary>The parts of an opened file that name sheets in formulas or attributes: charts (c:f) and pivot caches (worksheetSource).</summary>
    private static bool RefersToSheetsByName(string partName)
    {
        string lower = partName.ToLowerInvariant();

        return lower.EndsWith(".xml", StringComparison.Ordinal) == true && (lower.Contains("/charts/chart", StringComparison.Ordinal) == true || lower.Contains("/pivotcache/pivotcachedefinition", StringComparison.Ordinal) == true);
    }

    /// <summary>
    /// Copies a chart or pivot cache with the sheets renamed or removed since the file was opened:
    /// the series formulas (c:f) and the source sheet (worksheetSource sheet="…") follow the name.
    /// </summary>
    private static async Task CopyWithSheetNamesAsync(ZipArchiveEntry entry, Stream target, Workbook book, bool refreshOnLoad, CancellationToken cancellationToken, string? part = null)
    {
        XDocument document;

        try
        {
            await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            using XmlReader reader = XmlParts.CreateReader(stream);
            document = await XDocument.LoadAsync(reader, LoadOptions.None, cancellationToken);
        }
        catch (XmlException)
        {
            await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            await stream.CopyToAsync(target, cancellationToken);

            return;
        }

        foreach (XElement formula in document.Descendants().Where(element => element.Name.LocalName == "f" && element.HasElements == false).ToList())
        {
            formula.Value = book.ApplySheetNameChanges(formula.Value);
        }

        StructureXml.MoveChart(document, book.CurrentStructureChanges(), part);

        foreach (XElement source in document.Descendants().Where(element => element.Name.LocalName == "worksheetSource").ToList())
        {
            if ((string?)source.Attribute("sheet") is string sheet)
            {
                foreach ((string oldName, string? newName, _) in book.SheetNameChanges)
                {
                    if (newName is not null && string.Equals(sheet, oldName, StringComparison.OrdinalIgnoreCase) == true)
                    {
                        sheet = newName;
                    }
                }

                source.SetAttributeValue("sheet", sheet);
            }
        }

        if (refreshOnLoad == true && document.Root is not null)
        {
            document.Root.SetAttributeValue("refreshOnLoad", "1");
        }

        await using XmlWriter writer = XmlWriter.Create(target, new XmlWriterSettings { Async = true, Encoding = new UTF8Encoding(false) });
        await document.SaveAsync(writer, cancellationToken);
    }

    /// <summary>The metadata part the package adds for dynamic array formulas: its relationship id, path and target.</summary>
    private sealed record MetadataPart(string Id, string Path, string Target)
    {
        /// <summary>The rich value parts of the pictures placed in cells, written beside it: relationship id, path, target, content type and relationship type.</summary>
        public IReadOnlyList<(string Id, string Path, string Target, string ContentType, string Relationship)> RichParts { get; init; } = [];
    }

    /// <summary>
    /// The metadata part with the dynamic array entry and the pictures placed in cells, and the rich
    /// value parts of those pictures, written into the folder of the workbook part.
    /// </summary>
    private static async Task<MetadataPart> WriteMetadataAsync(ZipArchive archive, DrawingPackage drawings, MetadataPart part, bool dynamic, CellPictureTable pictures, string folder, Func<string> nextId, CancellationToken cancellationToken)
    {
        await WritePartAsync(archive, part.Path, xml => DynamicArrayMetadata.WriteAsync(xml, dynamic, pictures.Count), cancellationToken);

        if (pictures.Count == 0)
        {
            return part;
        }

        List<(string Path, string ContentType, string Relationship)> written = await pictures.WriteAsync(
            (path, write) => WritePartAsync(archive, path, write, cancellationToken),
            (path, content) => drawings.WriteTextAsync(path, content, cancellationToken),
            picture => drawings.WriteImageAsync(picture, cancellationToken),
            folder);

        return part with { RichParts = [.. written.Select(item => (nextId(), item.Path, item.Path[folder.Length..], item.ContentType, item.Relationship))] };
    }

    /// <summary>
    /// Sets the checkbox's xfComplement index for an opened file: the file's own chain when it has
    /// one, else a chain added to its feature property bag part (written here), else a new part.
    /// Returns the path of a new part, which the workbook's relationships and content types then
    /// get, or an empty string.
    /// </summary>
    private static async Task<string> PrepareCheckboxBagsAsync(ZipArchive original, ZipArchive archive, string workbookPath, string relsPath, HashSet<string> partPaths, HashSet<string> written, StyleRegistry styles, CancellationToken cancellationToken)
    {
        Dictionary<string, (string Type, string Target)> relationships = await XmlParts.ReadRelationshipsAsync(original, relsPath, cancellationToken);

        foreach ((string type, string target) in relationships.Values)
        {
            string path = Ooxml.ResolveTarget(workbookPath, target);

            if (FeaturePropertyBags.IsRelationship(type) == false || XmlParts.TryFindEntry(original, path, out ZipArchiveEntry? entry) == false)
            {
                continue;
            }

            XDocument document;

            try
            {
                document = await FeaturePropertyBags.LoadAsync(entry, cancellationToken);
            }
            catch (XmlException exception)
            {
                throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the feature property bags ({path}) are not valid XML ({exception.Message}), so no checkbox can be added.", exception);
            }

            HashSet<int> found = FeaturePropertyBags.CheckboxComplements(document);

            if (found.Count > 0)
            {
                styles.CheckboxComplement = found.Min();

                return string.Empty;
            }

            styles.CheckboxComplement = FeaturePropertyBags.AddCheckbox(document);
            written.Add(entry.FullName.Replace('\\', '/'));
            await WritePartAsync(archive, entry.FullName.Replace('\\', '/'), xml => document.SaveAsync(xml, cancellationToken), cancellationToken);

            return string.Empty;
        }

        string folder = Folder(workbookPath);
        string newPath = folder + FeaturePropertyBags.DefaultTarget;
        int number = 1;

        while (partPaths.Contains(newPath) == true)
        {
            newPath = folder + "featurePropertyBag/featurePropertyBag" + SheetXml.Text(number) + ".xml";
            number++;
        }

        styles.CheckboxComplement = 0;
        written.Add(newPath);
        ZipArchiveEntry created = archive.CreateEntry(newPath, CompressionLevel.Optimal);
        await using Stream stream = await created.OpenAsync(cancellationToken);
        await stream.WriteAsync(Encoding.UTF8.GetBytes(FeaturePropertyBags.NewPart), cancellationToken);

        return newPath;
    }

    /// <summary>The defined names that start Excel 4.0 macros when the workbook opens or closes; Excel runs any name that begins so.</summary>
    private static readonly string[] AutoMacroNames = ["Auto_Open", "Auto_Close", "Auto_Activate", "Auto_Deactivate"];

    private static readonly string[] WorkbookOrder =
    [
        "fileVersion", "fileSharing", "workbookPr", "workbookProtection", "bookViews", "sheets", "functionGroups",
        "externalReferences", "definedNames", "calcPr", "oleSize", "customWorkbookViews", "pivotCaches", "smartTagPr",
        "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst",
    ];

    public static async Task SaveAsync(Workbook book, Stream output, CancellationToken cancellationToken)
    {
        book.TableList.Refresh();

        // The pivot tables the package added are written as their sources are now.
        book.RenderPivotTables();
        await using ZipArchive archive = await ZipArchive.CreateAsync(output, ZipArchiveMode.Create, true, null, cancellationToken);
        bool addMetadata = ChooseArrayMetadata(book);

        if (book.Package is null || book.WorkbookPath is null)
        {
            await SaveNewAsync(book, archive, addMetadata, cancellationToken);

            return;
        }

        await using ZipArchive original = await ZipArchive.CreateAsync(new MemoryStream(book.Package, false), ZipArchiveMode.Read, false, null, cancellationToken);

        try
        {
            await SaveOpenedAsync(book, original, book.WorkbookPath, archive, addMetadata, cancellationToken);
        }
        catch (XmlException exception)
        {
            // Parts the model does not need (drawings, tables, comments) are read for the first time here, when they must change.
            throw new InvalidDataException($"{KalkylError.DamagedPrefix}: a part that has to change when the workbook is saved is not valid XML ({exception.Message}).", exception);
        }
    }

    /// <summary>Finds the formulas put in since the last recalculation that work on arrays, which are otherwise only known when they are calculated.</summary>
    private static void MarkUncalculatedArrays(Workbook book)
    {
        Formulas.ArrayFormulaCheck? check = null;
        IEnumerable<(Worksheet Sheet, int Row, int Column)> cells = book.ChangedCells;

        // A formula that was moved, or copied with its sheet, before it was calculated is not among the changed cells.
        if (book.EverythingChanged == true)
        {
            cells = book.Sheets.SelectMany(sheet => sheet.RowEntries.SelectMany(row => row.Value.Cells.Select(cell => (sheet, row.Key, cell.Key))));
        }

        foreach ((Worksheet sheet, int row, int column) in cells)
        {
            if (sheet.TryGetEntry(row, column, out CellEntry? entry) == true && entry.Cell.Dynamic == true && entry.Cell.Formula is string formula && sheet.IsArrayFormula(row, column) == false && book.Sheets.Contains(sheet) == true)
            {
                check ??= new Formulas.ArrayFormulaCheck(book, null, CancellationToken.None);

                if (check.WorksOnArrays(formula, sheet, row, column) == true)
                {
                    sheet.SetArrayFormula(row, column, true);
                }
            }
        }
    }

    /// <summary>
    /// Which cm value marks a dynamic array formula in the saved file, and whether the package
    /// writes the metadata part for it. A file that has a metadata part keeps it: its own
    /// dynamic array entry is reused, and without one formulas are written as ordinary ones.
    /// </summary>
    private static bool ChooseArrayMetadata(Workbook book)
    {
        book.ArrayMetadataIndex = 0;
        MarkUncalculatedArrays(book);

        if (book.Sheets.Any(sheet => sheet.HasArrayFormulas) == false)
        {
            return false;
        }

        if (book.HasSheetMetadata == true)
        {
            book.ArrayMetadataIndex = book.DynamicArrayIndexes.DefaultIfEmpty(0).Min();

            // A part with only the pictures in cells is written again, with the entry for dynamic arrays.
            if (book.ArrayMetadataIndex > 0 || book.FilePictures is not { OnlyPictures: true })
            {
                return false;
            }
        }

        book.ArrayMetadataIndex = DynamicArrayMetadata.WrittenIndex;

        return true;
    }

    private static async Task SaveNewAsync(Workbook book, ZipArchive archive, bool addMetadata, CancellationToken cancellationToken)
    {
        StyleRegistry styles = new(book.Theme);
        SharedStringTable strings = new();
        CellPictureTable cellPictures = new();
        List<Worksheet> sheets = book.Sheets.ToList();

        if (sheets.Count == 0)
        {
            // Excel does not open a workbook without sheets, so the workbook gets one, as Excel would show it.
            book.AddSheet("Sheet1");
            sheets = book.Sheets.ToList();
        }

        List<NewSheet> parts = [];
        DrawingPackage drawings = new(archive, []);
        PivotPackage pivots = new(archive, []);
        await pivots.WriteAsync(book, styles, sheet => sheet.Index + 1, cancellationToken);
        drawings.Reserve(pivots.Paths);

        foreach (Worksheet sheet in sheets)
        {
            string number = SheetXml.Text(sheet.Index + 1);
            NewSheet part = new(sheet, "xl/worksheets/sheet" + number + ".xml", "worksheets/sheet" + number + ".xml", "rId" + number, sheet.Index + 1);
            parts.Add(part);
            (string? drawingId, List<string> linkIds, string? slicersId) = await WriteNewSheetRelationshipsAsync(archive, drawings, pivots, sheet, part.Path, cancellationToken);
            await WritePartAsync(archive, part.Path, xml => WriteNewSheetAsync(xml, sheet, styles, sheet.Index == 0, false, drawingId, linkIds, slicersId, TableIds(pivots, sheet), LegacyDrawingId(pivots, sheet), strings, null, cellPictures), cancellationToken);
        }

        await WritePartAsync(archive, "xl/styles.xml", styles.WriteAsync, cancellationToken);
        List<(string Id, string Type, string Target)> extraRelationships = [];

        // Checkboxes in cells point at entry 0 of the feature property bags.
        if (styles.UsesCheckbox == true)
        {
            await drawings.WriteTextAsync("xl/" + FeaturePropertyBags.DefaultTarget, FeaturePropertyBags.NewPart, cancellationToken);
            drawings.Overrides.Add(("/xl/" + FeaturePropertyBags.DefaultTarget, FeaturePropertyBags.ContentType));
            extraRelationships.Add(("rIdBags", FeaturePropertyBags.Relationship, FeaturePropertyBags.DefaultTarget));
        }

        if (strings.HasStrings == true)
        {
            await WritePartAsync(archive, "xl/sharedStrings.xml", strings.WriteAsync, cancellationToken);
        }

        SheetList sheetList = SheetList.Create(book, new HashSet<string>(StringComparer.Ordinal));
        List<string> pivotIds = [.. pivots.WorkbookRelationships.Select((_, index) => "rId" + SheetXml.Text(parts.Count + 2 + index))];
        await WritePartAsync(archive, "xl/workbook.xml", xml => WriteNewWorkbookAsync(xml, book, parts, sheetList, pivots, pivotIds), cancellationToken);
        string stylesId = "rId" + SheetXml.Text(parts.Count + 1);
        MetadataPart? metadata = null;

        if (addMetadata == true || cellPictures.Count > 0)
        {
            int richId = 0;
            metadata = new MetadataPart("rId" + SheetXml.Text(parts.Count + 2 + pivotIds.Count), "xl/metadata.xml", "metadata.xml");
            metadata = await WriteMetadataAsync(archive, drawings, metadata, addMetadata, cellPictures, "xl/", () => "rIdRich" + SheetXml.Text(++richId), cancellationToken);
        }

        bool theme = book.Theme is not null;

        if (book.Theme is Theme chosen)
        {
            await WritePartAsync(archive, "xl/theme/theme1.xml", xml => ThemeXml.Create(chosen).SaveAsync(xml, cancellationToken), cancellationToken);
        }

        IReadOnlyList<PropertyWrite> propertyWrites = DocumentPropertiesXml.Plan(book.Properties, book.LoadedProperties, book.PropertyParts, path => false);

        foreach (PropertyWrite write in propertyWrites)
        {
            await WritePartAsync(archive, write.Path, xml => DocumentPropertiesXml.WriteAsync(xml, write.Root, cancellationToken), cancellationToken);
            drawings.Overrides.Add(("/" + write.Path, write.ContentType));
        }

        await WritePartAsync(archive, "xl/_rels/workbook.xml.rels", xml => WriteNewWorkbookRelationshipsAsync(xml, parts, stylesId, pivots, pivotIds, metadata, theme, strings.HasStrings, extraRelationships), cancellationToken);
        await WritePartAsync(archive, "[Content_Types].xml", xml => WriteNewContentTypesAsync(xml, parts, drawings, pivots, metadata, theme, strings.HasStrings), cancellationToken);
        await WritePartAsync(archive, "_rels/.rels", xml => WriteRootRelationshipsAsync(xml, propertyWrites), cancellationToken);
    }

    private static async Task SaveOpenedAsync(Workbook book, ZipArchive original, string workbookPath, ZipArchive archive, bool addMetadata, CancellationToken cancellationToken)
    {
        string workbookRelsPath = Ooxml.RelationshipsPath(workbookPath);
        (string? stylesPath, string? calcChainPath, HashSet<string> relationshipIds, HashSet<string> partPaths) = await ReadWorkbookRelationshipsAsync(original, workbookPath, workbookRelsPath, cancellationToken);
        ActiveContentRemoval removal = ActiveContentRemoval.None;

        if (book.RemovingActiveContent == true)
        {
            removal = await ActiveContentRemoval.CreateAsync(original, book.Scan, workbookPath, cancellationToken);
        }

        removal = removal.WithoutRelationships(book.Scan, workbookPath, [.. book.RemovedSheetRelationships.Select(id => (workbookPath, id)), .. RemovedTableRelationships(book), .. book.RemovedPivotRelationships]);

        SheetList sheetList = SheetList.Create(book, removal.RemovedIds(workbookPath));
        bool mergeStyles = stylesPath is not null && XmlParts.TryFindEntry(original, stylesPath, out _);
        StyleRegistry styles = new(book.Theme);

        if (mergeStyles == true)
        {
            styles = new StyleRegistry(book.Styles, book.Theme);
        }

        HashSet<string> written = new(StringComparer.OrdinalIgnoreCase) { workbookPath, workbookRelsPath, "[Content_Types].xml" };

        if (calcChainPath is not null)
        {
            written.Add(calcChainPath);
        }

        List<NewSheet> added = [];
        int nextSheetId = book.Sheets.Where(sheet => sheet.Source is not null).Select(sheet => sheet.Source!.SheetId).DefaultIfEmpty(0).Max() + 1;
        string workbookFolder = Folder(workbookPath);
        bool hasFormulas = book.Sheets.Any(sheet => sheet.RowEntries.Values.Any(row => row.Cells.Values.Any(cell => cell.Cell.Formula is not null)));
        DrawingPackage drawings = new(archive, partPaths) { Removal = removal };

        Dictionary<Worksheet, int> sheetIds = SheetIds(book, original, nextSheetId);
        IReadOnlyDictionary<string, string> contentTypes = await ReadOverridesAsync(original, cancellationToken);
        CellPictureTable? cellPictures = null;

        if (book.HasSheetMetadata == false && partPaths.Any(path => path.Contains("/richData/", StringComparison.OrdinalIgnoreCase) == true) == false)
        {
            cellPictures = new CellPictureTable();
        }

        // A file whose metadata part has only dynamic arrays and pictures in cells takes new pictures: its
        // metadata and rich data parts are written again from the model, every picture with a new vm.
        HashSet<string> droppedRich = new(StringComparer.OrdinalIgnoreCase);
        HashSet<string> droppedRichIds = new(StringComparer.Ordinal);
        bool rewritesRich = false;

        if (cellPictures is null && book.FilePictures is { OnlyPictures: true } filePictures && (addMetadata == true || book.Sheets.Any(sheet => sheet.HasNewCellPictures) == true))
        {
            cellPictures = new CellPictureTable();
            rewritesRich = true;

            foreach (Worksheet sheet in book.Sheets)
            {
                sheet.ForgetCellPictureXml();
            }

            foreach (string part in filePictures.Parts)
            {
                droppedRich.Add(part);
                droppedRich.Add(Ooxml.RelationshipsPath(part));
            }

            foreach ((string id, (string type, string _)) in await XmlParts.ReadRelationshipsAsync(original, workbookRelsPath, cancellationToken))
            {
                if (Ooxml.IsRelationship(type, "sheetMetadata") == true || type is CellPictureTable.RichValueRelationship or CellPictureTable.StructureRelationship or CellPictureTable.TypesRelationship or CellPictureTable.RelRelationship)
                {
                    droppedRichIds.Add(id);
                }
            }

            partPaths.ExceptWith(droppedRich);
            written.UnionWith(droppedRich);
        }

        int[] nextTableId = [Math.Max(book.Pivots.Loaded.MaxTableId, book.TableList.Created.Select(table => table.Id).DefaultIfEmpty(0).Max()) + 1];
        PivotPackage pivots = new(archive, partPaths);
        await pivots.WriteAsync(book, styles, sheet => sheetIds[sheet], cancellationToken, original);
        drawings.Reserve(pivots.Paths);
        written.UnionWith(pivots.ReplacedPaths);

        foreach (Worksheet sheet in book.Sheets)
        {
            if (sheet.Source is SheetSource source && XmlParts.TryFindEntry(original, source.Path, out ZipArchiveEntry? sheetEntry) == true)
            {
                // A name with a backslash (xl\worksheets\sheet1.xml) is written with a slash, as OPC
                // requires, and marked written by that name, so that it is not copied a second time.
                string sheetPartName = sheetEntry.FullName.Replace('\\', '/');
                written.Add(sheetPartName);
                string? drawingId = null;
                List<string> linkIds = [];
                string? slicersId = null;

                if (sheet.Extras.Drawings.Count > 0 || sheet.Extras.ExternalHyperlinks.Any() == true || pivots.Sheets.ContainsKey(sheet) == true)
                {
                    string sheetPath = sheetEntry.FullName.Replace('\\', '/');

                    // The sheet's .rels and its drawing are read for the first time here.
                    try
                    {
                        (string? openedId, List<string> openedLinks, string? openedSlicersId, List<string> drawingParts) = await WriteOpenedSheetRelationshipsAsync(original, archive, drawings, pivots, sheetPath, sheet, cancellationToken);
                        drawingId = openedId;
                        linkIds = openedLinks;
                        slicersId = openedSlicersId;
                        written.UnionWith(drawingParts);
                    }
                    catch (XmlException exception)
                    {
                        throw new InvalidDataException($"{KalkylError.DamagedPrefix}: the relationships or the drawing of {sheetPath} are not valid XML ({exception.Message}), so nothing can be added to them.", exception);
                    }
                }

                int firstPriority = 1;

                if (sheet.Extras.ConditionalFormats.Count > 0)
                {
                    firstPriority = await MaxPriorityAsync(sheetEntry, cancellationToken) + 1;
                }

                await WritePartAsync(archive, sheetPartName, xml => WritePatchedSheetAsync(xml, sheetEntry, sheet, styles, book.Uses1904Dates, new SheetTargets(drawingId, linkIds, slicersId, TableIds(pivots, sheet), LegacyDrawingId(pivots, sheet)) { Pictures = cellPictures }, firstPriority, removal, cancellationToken), cancellationToken);

                continue;
            }

            int number = 1;

            while (partPaths.Contains(workbookFolder + "worksheets/sheet" + SheetXml.Text(number) + ".xml") == true)
            {
                number++;
            }

            string target = "worksheets/sheet" + SheetXml.Text(number) + ".xml";
            partPaths.Add(workbookFolder + target);
            int idNumber = 1;

            while (relationshipIds.Contains("rId" + SheetXml.Text(idNumber)) == true)
            {
                idNumber++;
            }

            string relationshipId = "rId" + SheetXml.Text(idNumber);
            relationshipIds.Add(relationshipId);
            NewSheet part = new(sheet, workbookFolder + target, target, relationshipId, nextSheetId);
            nextSheetId++;
            added.Add(part);
            written.Add(part.Path);
            (List<PartRelationship> copiedRelationships, Dictionary<string, string> copiedIds) = await CopySheetPartsAsync(original, drawings, sheet, contentTypes, nextTableId, cancellationToken);
            (string? newDrawingId, List<string> newLinkIds, string? newSlicersId) = await WriteNewSheetRelationshipsAsync(archive, drawings, pivots, sheet, part.Path, cancellationToken, copiedRelationships);

            if (newDrawingId is not null || newLinkIds.Count > 0 || newSlicersId is not null || pivots.Sheets.ContainsKey(sheet) == true || copiedRelationships.Count > 0)
            {
                written.Add(Ooxml.RelationshipsPath(part.Path));
            }

            await WritePartAsync(archive, part.Path, xml => WriteNewSheetAsync(xml, sheet, styles, false, book.Uses1904Dates, newDrawingId, newLinkIds, newSlicersId, TableIds(pivots, sheet), LegacyDrawingId(pivots, sheet), null, copiedIds, cellPictures), cancellationToken);
        }

        string? addedStylesId = null;
        string newBagsPath = string.Empty;

        if (styles.UsesCheckbox == true)
        {
            newBagsPath = await PrepareCheckboxBagsAsync(original, archive, workbookPath, workbookRelsPath, partPaths, written, styles, cancellationToken);
        }

        if (mergeStyles == true)
        {
            written.Add(stylesPath!);
            XmlParts.TryFindEntry(original, stylesPath!, out ZipArchiveEntry? stylesEntry);
            await WritePartAsync(archive, stylesPath!, async xml =>
            {
                await using Stream stream = await XmlParts.OpenEntryAsync(stylesEntry!, cancellationToken);
                using XmlReader reader = XmlParts.CreateReader(stream);
                await styles.WriteMergedAsync(reader, xml);
            }, cancellationToken);
        }
        else
        {
            stylesPath = workbookFolder + "styles.xml";

            // In a damaged file a sheet can have that name.
            for (int number = 2; book.Sheets.Any(sheet => string.Equals(sheet.Source?.Path, stylesPath, StringComparison.OrdinalIgnoreCase) == true) == true; number++)
            {
                stylesPath = workbookFolder + "styles" + SheetXml.Text(number) + ".xml";
            }

            written.Add(stylesPath);
            int idNumber = 1;

            while (relationshipIds.Contains("rId" + SheetXml.Text(idNumber)) == true)
            {
                idNumber++;
            }

            addedStylesId = "rId" + SheetXml.Text(idNumber);
            await WritePartAsync(archive, stylesPath, styles.WriteAsync, cancellationToken);
        }

        if (addedStylesId is not null)
        {
            relationshipIds.Add(addedStylesId);
        }

        List<string> pivotIds = [.. pivots.WorkbookRelationships.Select(_ => DrawingPackage.NextId(relationshipIds))];
        MetadataPart? metadata = null;
        List<(string Id, string Type, string Target)> extraRelationships = [];

        if (newBagsPath.Length > 0)
        {
            drawings.Overrides.Add(("/" + newBagsPath, FeaturePropertyBags.ContentType));
            extraRelationships.Add((DrawingPackage.NextId(relationshipIds), FeaturePropertyBags.Relationship, newBagsPath[workbookFolder.Length..]));
        }

        if (addMetadata == true || cellPictures?.Count > 0)
        {
            string target = "metadata.xml";
            int number = 1;

            while (partPaths.Contains(workbookFolder + target) == true)
            {
                target = "metadata" + SheetXml.Text(number) + ".xml";
                number++;
            }

            metadata = new MetadataPart(DrawingPackage.NextId(relationshipIds), workbookFolder + target, target);
            written.Add(metadata.Path);
            metadata = await WriteMetadataAsync(archive, drawings, metadata, addMetadata || (rewritesRich == true && book.DynamicArrayIndexes.Count > 0), cellPictures ?? new CellPictureTable(), workbookFolder, () => DrawingPackage.NextId(relationshipIds), cancellationToken);
            written.UnionWith(metadata.RichParts.Select(part => part.Path));
        }

        IReadOnlyList<PropertyWrite> propertyWrites = DocumentPropertiesXml.Plan(book.Properties, book.LoadedProperties, book.PropertyParts, partPaths.Contains);

        foreach (PropertyWrite write in propertyWrites)
        {
            written.Add(write.Path);
            await WritePartAsync(archive, write.Path, xml => DocumentPropertiesXml.WriteAsync(xml, write.Root, cancellationToken), cancellationToken);

            if (write.IsNew == true)
            {
                drawings.Overrides.Add(("/" + write.Path, write.ContentType));
            }
        }

        // A new properties part needs a relationship from the package.
        if (propertyWrites.Any(write => write.IsNew == true) == true)
        {
            written.Add("_rels/.rels");
            IReadOnlySet<string> removedRootIds = removal.RemovedIds(string.Empty);
            await WritePartAsync(archive, "_rels/.rels", xml => WritePatchedRootRelationshipsAsync(xml, original, workbookPath, removedRootIds, propertyWrites, cancellationToken), cancellationToken);
        }

        XmlParts.TryFindEntry(original, workbookPath, out ZipArchiveEntry? workbookEntry);
        await WritePartAsync(archive, workbookPath, xml => WritePatchedWorkbookAsync(xml, workbookEntry!, book, added, hasFormulas, sheetList, removal, pivots, pivotIds, cancellationToken), cancellationToken);
        await WritePartAsync(archive, workbookRelsPath, xml => WritePatchedWorkbookRelationshipsAsync(xml, original, workbookRelsPath, added, addedStylesId, stylesPath, book.DropsVba, new HashSet<string>([.. removal.RemovedIds(workbookPath), .. droppedRichIds], StringComparer.Ordinal), pivots, pivotIds, metadata, extraRelationships, cancellationToken), cancellationToken);
        await WritePartAsync(archive, "[Content_Types].xml", xml => WritePatchedContentTypesAsync(xml, original, book, workbookPath, added, calcChainPath, addedStylesId is not null, stylesPath, drawings, pivots, removal, metadata, droppedRich, cancellationToken), cancellationToken);
        Dictionary<string, (Worksheet Sheet, bool Table)> movedParts = await MovedPartsAsync(book, original, cancellationToken);

        foreach (ZipArchiveEntry entry in original.Entries)
        {
            string name = entry.FullName.Replace('\\', '/');

            if (written.Contains(name) == true || name.EndsWith('/') == true)
            {
                continue;
            }

            if ((book.DropsVba == true && Workbook.IsVbaPart(name) == true) || removal.Keeps(name) == false)
            {
                continue;
            }

            if (Avig.OpenXml.OpcPath.TryGetSourcePart(name, out string? sourcePart) == true && removal.RemovedIds(sourcePart).Count > 0)
            {
                IReadOnlySet<string> removedIds = removal.RemovedIds(sourcePart);
                await WritePartAsync(archive, name, async xml =>
                {
                    await xml.WriteStartDocumentAsync(true);
                    await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);
                    await ActiveContentRemoval.CopyRelationshipsAsync(entry, xml, removedIds, cancellationToken);
                    await xml.WriteEndElementAsync();
                    await xml.WriteEndDocumentAsync();
                }, cancellationToken);

                continue;
            }

            ZipArchiveEntry copy = archive.CreateEntry(name, CompressionLevel.Optimal);
            await using Stream target = await copy.OpenAsync(cancellationToken);

            if (removal.Rewrites(name) == true)
            {
                await removal.WriteCleanedAsync(entry, target, cancellationToken);

                continue;
            }

            if (book.ThemeChanged == true && book.Theme is Theme changed && string.Equals(name, book.ThemePath, StringComparison.OrdinalIgnoreCase) == true)
            {
                await CopyThemeAsync(entry, target, changed, cancellationToken);

                continue;
            }

            if (movedParts.TryGetValue(name, out (Worksheet Sheet, bool Table) owner) == true)
            {
                await CopyMovedAsync(entry, target, owner.Sheet, owner.Table, cancellationToken);

                continue;
            }

            if ((book.SheetNameChanges.Count > 0 || book.StructureChanges.Count > 0) && RefersToSheetsByName(name) == true)
            {
                bool refresh = book.RefreshPivotTablesOnOpen == true && book.Pivots.Loaded.CacheDefinitionPaths.Contains(name, StringComparer.OrdinalIgnoreCase) == true;
                await CopyWithSheetNamesAsync(entry, target, book, refresh, cancellationToken, name);

                continue;
            }

            if (book.RefreshPivotTablesOnOpen == true && book.Pivots.Loaded.CacheDefinitionPaths.Contains(name, StringComparer.OrdinalIgnoreCase) == true)
            {
                await CopyWithRefreshOnLoadAsync(entry, target, cancellationToken);

                continue;
            }

            await using Stream source = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            await source.CopyToAsync(target, cancellationToken);
        }
    }

    private static async Task<(string? Styles, string? CalcChain, HashSet<string> Ids, HashSet<string> Paths)> ReadWorkbookRelationshipsAsync(ZipArchive original, string workbookPath, string relsPath, CancellationToken cancellationToken)
    {
        Dictionary<string, (string Type, string Target)> relationships = await XmlParts.ReadRelationshipsAsync(original, relsPath, cancellationToken);
        string? stylesPath = null;
        string? calcChainPath = null;
        HashSet<string> ids = new(relationships.Keys, StringComparer.Ordinal);
        HashSet<string> paths = new(StringComparer.OrdinalIgnoreCase);

        foreach ((string type, string target) in relationships.Values)
        {
            string path = Ooxml.ResolveTarget(workbookPath, target);
            paths.Add(path);

            if (Ooxml.IsRelationship(type, "styles") == true)
            {
                // Of two, in a damaged file, the reader takes one whose part is there.
                if (stylesPath is null || XmlParts.TryFindEntry(original, path, out _) == true)
                {
                    stylesPath = path;
                }
            }
            else if (Ooxml.IsRelationship(type, "calcChain") == true)
            {
                calcChainPath = path;
            }
        }

        // The calculation chain is left out, but not when it is, in a damaged file, a part with another role too.
        if (calcChainPath is not null && relationships.Values.Any(item => Ooxml.IsRelationship(item.Type, "calcChain") == false && string.Equals(Ooxml.ResolveTarget(workbookPath, item.Target), calcChainPath, StringComparison.OrdinalIgnoreCase) == true) == true)
        {
            calcChainPath = null;
        }

        foreach (ZipArchiveEntry entry in original.Entries)
        {
            paths.Add(entry.FullName.Replace('\\', '/'));
        }

        // Ids of external relationships are not in the dictionary but must not be reused either.
        if (XmlParts.TryFindEntry(original, relsPath, out ZipArchiveEntry? relsEntry) == true)
        {
            await using Stream stream = await XmlParts.OpenEntryAsync(relsEntry, cancellationToken);
            using XmlReader reader = XmlParts.CreateReader(stream);

            while (await reader.ReadAsync() == true)
            {
                if (XmlParts.IsElement(reader, "Relationship") == true && reader.GetAttribute("Id") is string id)
                {
                    ids.Add(id);
                }
            }
        }

        await DrawingPackage.AddReferencedIdsAsync(original, workbookPath, ids, cancellationToken);

        return (stylesPath, calcChainPath, ids, paths);
    }

    /// <summary>
    /// The drawing of a sheet the package writes from scratch, and the sheet's .rels pointing to
    /// it and to the web addresses its cells link to. Returns the relationship id for
    /// &lt;drawing&gt; (null without drawings) and one per web link, in order. The pivot tables
    /// and slicers on the sheet get theirs after them, and the slicers part's id is returned for
    /// the sheet's extLst.
    /// </summary>
    /// <summary>The Override content types of the opened package, by part name without the leading slash.</summary>
    private static async Task<IReadOnlyDictionary<string, string>> ReadOverridesAsync(ZipArchive original, CancellationToken cancellationToken)
    {
        Dictionary<string, string> types = new(StringComparer.OrdinalIgnoreCase);

        if (XmlParts.TryFindEntry(original, "[Content_Types].xml", out ZipArchiveEntry? entry) == false)
        {
            return types;
        }

        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);

        while (await reader.ReadAsync() == true)
        {
            if (XmlParts.IsElement(reader, "Override") == true && reader.GetAttribute("PartName") is string name && reader.GetAttribute("ContentType") is string type)
            {
                types[name.TrimStart('/')] = type;
            }
        }

        return types;
    }

    /// <summary>
    /// The parts a copy of an opened sheet takes from the file, copied under new names: its drawing
    /// (charts, their parts; pictures shared), its tables (the copy's name, a new id, the range the
    /// copy's table has) and its links to web pages. The relationships for the copy's .rels, with ids
    /// of their own, and how the ids of the copied elements change.
    /// </summary>
    private static async Task<(List<PartRelationship> Relationships, Dictionary<string, string> Ids)> CopySheetPartsAsync(ZipArchive original, DrawingPackage drawings, Worksheet sheet, IReadOnlyDictionary<string, string> contentTypes, int[] nextTableId, CancellationToken cancellationToken)
    {
        List<PartRelationship> relationships = [];
        Dictionary<string, string> ids = new(StringComparer.Ordinal);

        if (sheet.CopiedSourcePath is not string source || XmlParts.TryFindEntry(original, Ooxml.RelationshipsPath(source), out ZipArchiveEntry? relsEntry) == false)
        {
            return (relationships, ids);
        }

        HashSet<string> used = [.. sheet.CopiedElements.SelectMany(element => element.DescendantsAndSelf()).SelectMany(element => element.Attributes()).Where(attribute => attribute.Name.LocalName == "id" && attribute.Name.Namespace == Ooxml.RelationshipsNamespace).Select(attribute => attribute.Value)];
        XElement rels;

        await using (Stream stream = await XmlParts.OpenEntryAsync(relsEntry, cancellationToken))
        {
            using XmlReader reader = XmlParts.CreateReader(stream);
            rels = await XElement.LoadAsync(reader, LoadOptions.None, cancellationToken);
        }

        Dictionary<string, string> copied = new(StringComparer.OrdinalIgnoreCase);
        string drawingSource = string.Empty;

        // A chart's series that pointed at the sheet point at the copy, as Excel copies them; the
        // drawing's anchors and the series follow the rows and columns changed before and after.
        void Transform(string path, XDocument document)
        {
            if (document.Root is null)
            {
                return;
            }

            if (string.Equals(path, drawingSource, StringComparison.OrdinalIgnoreCase) == true)
            {
                sheet.MoveFileDrawing(document.Root);
            }
            else if (document.Root.Name.LocalName == "chartSpace")
            {
                sheet.MoveFileChart(document.Root, path);
            }
        }

        int number = 1;

        foreach (XElement relationship in rels.Elements().Where(element => element.Name.LocalName == "Relationship"))
        {
            if ((string?)relationship.Attribute("Id") is not string id || used.Contains(id) == false || (string?)relationship.Attribute("Type") is not string type || (string?)relationship.Attribute("Target") is not string target)
            {
                continue;
            }

            string newId = "rIdc" + SheetXml.Text(number);
            number++;

            if ((string?)relationship.Attribute("TargetMode") == "External")
            {
                relationships.Add(new PartRelationship(newId, type, target, true));
                ids[id] = newId;

                continue;
            }

            string resolved = Ooxml.ResolveTarget(source, target);

            if (type.EndsWith("/drawing", StringComparison.Ordinal) == true)
            {
                // Without the part there is nothing to copy, and what was added gets a drawing of its own.
                if (XmlParts.TryFindEntry(original, resolved, out _) == false)
                {
                    continue;
                }

                drawingSource = resolved;
                string drawing = await drawings.CopyTreeAsync(original, resolved, contentTypes, Transform, copied, cancellationToken, sheet.Extras.Drawings);
                relationships.Add(new PartRelationship(newId, type, "/" + drawing));
                ids[id] = newId;
            }
            else if (type.EndsWith("/table", StringComparison.Ordinal) == true && sheet.CopiedTables.FindIndex(table => string.Equals(table.Part, resolved, StringComparison.OrdinalIgnoreCase) == true) is int index && index >= 0)
            {
                string table = await CopyTablePartAsync(original, drawings, resolved, sheet.Workbook.Pivots.Loaded.TableDefinitions[sheet.CopiedTables[index].Name], nextTableId[0], cancellationToken);
                nextTableId[0]++;
                relationships.Add(new PartRelationship(newId, type, "/" + table));
                ids[id] = newId;
            }
        }

        return (relationships, ids);
    }

    /// <summary>A copy of a table part for a copied sheet: the copy's name and id, its range and columns now, and no revision ids, which would be the original's.</summary>
    private static async Task<string> CopyTablePartAsync(ZipArchive original, DrawingPackage drawings, string source, Formulas.TableDefinition definition, int id, CancellationToken cancellationToken)
    {
        XDocument document;

        XmlParts.TryFindEntry(original, source, out ZipArchiveEntry? entry);

        await using (Stream stream = await XmlParts.OpenEntryAsync(entry!, cancellationToken))
        {
            using XmlReader reader = XmlParts.CreateReader(stream);
            document = await XDocument.LoadAsync(reader, LoadOptions.None, cancellationToken);
        }

        XElement root = document.Root!;
        TableXml.ApplyChange(root, definition);
        root.SetAttributeValue("id", SheetXml.Text(id));
        root.SetAttributeValue("name", definition.Name);
        root.SetAttributeValue("displayName", definition.Name);
        root.DescendantsAndSelf().Attributes().Where(attribute => attribute.Name.LocalName == "uid").Remove();
        string path = drawings.UnusedTablePath();
        drawings.Overrides.Add(("/" + path, TableXml.TableContentType));
        ZipArchiveEntry copy = drawings.CreateEntry(path);
        await using Stream output = await copy.OpenAsync(cancellationToken);
        await using XmlWriter writer = XmlWriter.Create(output, new XmlWriterSettings { Async = true, Encoding = new UTF8Encoding(false) });
        await document.SaveAsync(writer, cancellationToken);

        return path;
    }

    private static async Task<(string? DrawingId, List<string> LinkIds, string? SlicersId)> WriteNewSheetRelationshipsAsync(ZipArchive archive, DrawingPackage drawings, PivotPackage pivots, Worksheet sheet, string sheetPath, CancellationToken cancellationToken, IReadOnlyList<PartRelationship>? copied = null)
    {
        List<PartRelationship> relationships = [.. copied ?? []];
        string? drawingId = null;

        // What was added to a copy of a sheet with a drawing is in the copy of that drawing.
        if (sheet.Extras.Drawings.Count > 0 && relationships.Exists(relationship => relationship.Type.EndsWith("/drawing", StringComparison.Ordinal) == true) == false)
        {
            string drawingPath = await drawings.WriteDrawingAsync(sheet.Extras.Drawings, cancellationToken);
            drawingId = "rId1";
            relationships.Add(new PartRelationship(drawingId, DrawingXml.DrawingRelationship, "/" + drawingPath));
        }

        List<string> linkIds = [];
        int number = 2;

        foreach (Hyperlink link in sheet.Extras.ExternalHyperlinks)
        {
            string id = "rId" + SheetXml.Text(number);
            number++;
            linkIds.Add(id);
            relationships.Add(new PartRelationship(id, DrawingXml.HyperlinkRelationship, link.Url!, true));
        }

        string? slicersId = null;

        if (pivots.Sheets.TryGetValue(sheet, out SheetPivotParts? parts) == true)
        {
            foreach ((string type, string target) in parts.Relationships)
            {
                string id = "rId" + SheetXml.Text(number);
                number++;
                relationships.Add(new PartRelationship(id, type, target));
                parts.Ids[target] = id;

                if (string.Equals(target, parts.SlicersTarget, StringComparison.Ordinal) == true)
                {
                    slicersId = id;
                }
            }
        }

        if (relationships.Count > 0)
        {
            await WritePartAsync(archive, Ooxml.RelationshipsPath(sheetPath), xml => DrawingXml.WriteRelationshipsAsync(xml, relationships), cancellationToken);
        }

        return (drawingId, linkIds, slicersId);
    }

    /// <summary>
    /// The new drawings and web links of an opened sheet. A sheet that has a drawing already gets
    /// the new anchors added to it, since a sheet has at most one; the drawing id is then null.
    /// Otherwise a new drawing part is added to the sheet's .rels, and the id is what
    /// &lt;drawing&gt; must refer to. Each web link gets a relationship too. Also returns the
    /// parts written in place of the original ones.
    /// </summary>
    private static async Task<(string? DrawingId, List<string> LinkIds, string? SlicersId, List<string> Written)> WriteOpenedSheetRelationshipsAsync(ZipArchive original, ZipArchive archive, DrawingPackage drawings, PivotPackage pivots, string sheetPath, Worksheet sheet, CancellationToken cancellationToken)
    {
        string relsPath = Ooxml.RelationshipsPath(sheetPath);
        HashSet<string> ids = await DrawingPackage.ReadRelationshipIdsAsync(original, relsPath, cancellationToken);

        if (sheet.Extras.Drawings.Count > 0 || sheet.Extras.ExternalHyperlinks.Any() == true || pivots.Sheets.ContainsKey(sheet) == true)
        {
            await DrawingPackage.AddReferencedIdsAsync(original, sheetPath, ids, cancellationToken);
        }

        List<PartRelationship> added = [];
        List<string> written = [];
        string? drawingId = null;

        if (sheet.Extras.Drawings.Count > 0)
        {
            bool appended = false;
            Dictionary<string, (string Type, string Target)> relationships = await XmlParts.ReadRelationshipsAsync(original, relsPath, cancellationToken);

            foreach ((string type, string target) in relationships.Values)
            {
                if (Ooxml.IsRelationship(type, "drawing") == true && XmlParts.TryFindEntry(original, Ooxml.ResolveTarget(sheetPath, target), out ZipArchiveEntry? drawing) == true)
                {
                    List<Formulas.FormulaMover.Change> drawingMoves = sheet.Workbook.CurrentStructureChanges();
                    Action<XElement>? transform = null;

                    if (drawingMoves.Count > 0)
                    {
                        transform = anchors => StructureXml.MoveDrawing(anchors, sheet.Name, drawingMoves);
                    }

                    written.AddRange(await drawings.AppendToDrawingAsync(original, drawing, sheet.Extras.Drawings, cancellationToken, transform));
                    appended = true;

                    break;
                }
            }

            if (appended == false)
            {
                string drawingPath = await drawings.WriteDrawingAsync(sheet.Extras.Drawings, cancellationToken);
                drawingId = DrawingPackage.NextId(ids);
                added.Add(new PartRelationship(drawingId, DrawingXml.DrawingRelationship, "/" + drawingPath));
            }
        }

        List<string> linkIds = [];

        foreach (Hyperlink link in sheet.Extras.ExternalHyperlinks)
        {
            string id = DrawingPackage.NextId(ids);
            linkIds.Add(id);
            added.Add(new PartRelationship(id, DrawingXml.HyperlinkRelationship, link.Url!, true));
        }

        // The pivot tables and slicers added to the sheet.
        string? slicersId = null;

        if (pivots.Sheets.TryGetValue(sheet, out SheetPivotParts? parts) == true)
        {
            foreach ((string type, string target) in parts.Relationships)
            {
                string pivotId = DrawingPackage.NextId(ids);
                added.Add(new PartRelationship(pivotId, type, target));
                parts.Ids[target] = pivotId;

                if (string.Equals(target, parts.SlicersTarget, StringComparison.Ordinal) == true)
                {
                    slicersId = pivotId;
                }
            }
        }

        if (added.Count > 0)
        {
            await WritePartAsync(archive, relsPath, async xml =>
            {
                await xml.WriteStartDocumentAsync(true);
                await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);
                await DrawingPackage.CopyRelationshipsAsync(original, relsPath, xml, drawings.Removal.RemovedIds(sheetPath), cancellationToken);
                await DrawingXml.WriteRelationshipElementsAsync(xml, added);
                await xml.WriteEndElementAsync();
                await xml.WriteEndDocumentAsync();
            }, cancellationToken);

            written.Add(relsPath);
        }

        return (drawingId, linkIds, slicersId, written);
    }

    /// <summary>
    /// What a saved sheet refers to through its .rels: the drawing (null when none is new), the
    /// web links, in order, and the slicers part (null when the sheet gets no slicers), and the new tables.
    /// </summary>
    private sealed record SheetTargets(string? DrawingId, IReadOnlyList<string> LinkIds, string? SlicersId, IReadOnlyList<string> TableIds, string? LegacyDrawingId)
    {
        /// <summary>The pictures placed in cells, or null when the file has a metadata part of its own and none can be added.</summary>
        public CellPictureTable? Pictures { get; init; }
    }

    /// <summary>The relationship id of a new VML drawing for the sheet's notes, once its .rels is written; null when it has none.</summary>
    private static string? LegacyDrawingId(PivotPackage pivots, Worksheet sheet)
    {
        string? id = null;

        if (pivots.Sheets.TryGetValue(sheet, out SheetPivotParts? parts) == true && parts.LegacyDrawingTarget is string target)
        {
            id = parts.Ids[target];
        }

        return id;
    }

    /// <summary>The relationship ids of the tables added to a sheet, once its .rels is written.</summary>
    private static IReadOnlyList<string> TableIds(PivotPackage pivots, Worksheet sheet)
    {
        if (pivots.Sheets.TryGetValue(sheet, out SheetPivotParts? parts) == true)
        {
            return parts.TableIds;
        }

        return [];
    }

    /// <summary>
    /// The sheetId each sheet gets in the saved file: its own for a sheet the file had, and the
    /// next free ones, in tab order, for the sheets added, as the save gives them out.
    /// </summary>
    private static Dictionary<Worksheet, int> SheetIds(Workbook book, ZipArchive original, int nextSheetId)
    {
        Dictionary<Worksheet, int> ids = [];

        foreach (Worksheet sheet in book.Sheets)
        {
            if (sheet.Source is SheetSource source && XmlParts.TryFindEntry(original, source.Path, out _) == true)
            {
                ids[sheet] = source.SheetId;

                continue;
            }

            ids[sheet] = nextSheetId;
            nextSheetId++;
        }

        return ids;
    }

    /// <summary>Copies a pivot cache definition with refreshOnLoad="1" on its root, so that Excel refreshes it when it opens the file.</summary>
    private static async Task CopyWithRefreshOnLoadAsync(ZipArchiveEntry entry, Stream target, CancellationToken cancellationToken)
    {
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);
        await using XmlWriter xml = XmlWriter.Create(target, XlsxWriter.XmlSettings);
        await reader.MoveToContentAsync();
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(reader.Prefix, reader.LocalName, reader.NamespaceURI);
        bool empty = reader.IsEmptyElement;

        if (reader.MoveToFirstAttribute() == true)
        {
            do
            {
                if (reader.LocalName == "refreshOnLoad" && reader.NamespaceURI.Length == 0)
                {
                    continue;
                }

                await xml.WriteAttributeStringAsync(NullIfEmpty(reader.Prefix), reader.LocalName, NullIfEmpty(reader.NamespaceURI), reader.Value);
            }
            while (reader.MoveToNextAttribute() == true);

            reader.MoveToElement();
        }

        await xml.WriteAttributeStringAsync(null, "refreshOnLoad", null, "1");

        if (empty == false)
        {
            await reader.ReadAsync();

            while (reader.EOF == false && XmlParts.IsEnd(reader, 0) == false)
            {
                await xml.WriteNodeAsync(reader, true);
            }
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
        await xml.FlushAsync();
    }

    /// <summary>The highest priority of the sheet's conditional formatting rules, extensions (x14) included; 0 when it has none.</summary>
    private static async Task<int> MaxPriorityAsync(ZipArchiveEntry sheetEntry, CancellationToken cancellationToken)
    {
        int max = 0;
        await using Stream stream = await XmlParts.OpenEntryAsync(sheetEntry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);

        while (await reader.ReadAsync() == true)
        {
            if (XmlParts.IsElement(reader, "sheetData") == true)
            {
                // The cells are most of a sheet and hold no rules.
                await reader.SkipAsync();

                continue;
            }

            if (XmlParts.IsElement(reader, "cfRule") == true
                && int.TryParse(reader.GetAttribute("priority"), NumberStyles.None, CultureInfo.InvariantCulture, out int priority) == true)
            {
                max = Math.Max(max, priority);
            }
        }

        return max;
    }

    private static async Task WriteNewSheetAsync(XmlWriter xml, Worksheet sheet, StyleRegistry styles, bool selected, bool uses1904, string? drawingId, IReadOnlyList<string> linkIds, string? slicersId, IReadOnlyList<string> tableIds, string? legacyDrawingId, SharedStringTable? strings = null, Dictionary<string, string>? copiedIds = null, CellPictureTable? pictures = null)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "worksheet", Ooxml.SpreadsheetNamespace);
        await xml.WriteAttributeStringAsync("xmlns", "r", null, Ooxml.RelationshipsNamespace);
        bool? summaryBelow = null;

        if (sheet.SummaryRowsBelow == false)
        {
            summaryBelow = false;
        }

        await SheetXml.WriteSheetPropertiesAsync(xml, sheet.View.TabColor, null, sheet.PageSetup?.FitsToPage, summaryBelow);
        await SheetXml.WriteSheetViewsAsync(xml, selected, sheet.FrozenRows, sheet.FrozenColumns, sheet.View, null, sheet.SplitPane());
        (int rowLevel, int columnLevel) = sheet.OutlineLevels();

        if (rowLevel > 0 || columnLevel > 0)
        {
            await SheetXml.WriteSheetFormatAsync(xml, rowLevel, columnLevel, null);
        }

        await SheetXml.WriteColumnsAsync(xml, sheet.Columns);
        await WriteSheetDataAsync(xml, sheet, styles, Ooxml.SpreadsheetNamespace, uses1904, strings, pictures);

        // A copy of an opened sheet writes the parts of the file's sheet it took as they are, in their
        // places, pointing at the copies of the drawing, tables and links its .rels has.
        List<XElement> copied = sheet.CopiedElementsNow();

        // A table taken away from the copy, or a part the file does not have, is not pointed at.
        foreach (XElement element in copied.Where(element => element.Name.LocalName is "drawing" or "tableParts").ToList())
        {
            element.Elements().Where(part => PointsAtCopy(part, copiedIds) == false).Remove();

            if (element.HasElements == false && (element.Name.LocalName == "tableParts" || PointsAtCopy(element, copiedIds) == false))
            {
                copied.Remove(element);
            }
        }

        foreach (XAttribute attribute in copied.SelectMany(element => element.DescendantsAndSelf()).SelectMany(element => element.Attributes()).Where(attribute => attribute.Name.LocalName == "id" && attribute.Name.Namespace == Ooxml.RelationshipsNamespace))
        {
            if (copiedIds is not null && copiedIds.TryGetValue(attribute.Value, out string? copiedId) == true)
            {
                attribute.Value = copiedId;
            }
        }

        async Task WriteCopiedAsync(string name)
        {
            foreach (XElement element in copied.Where(element => element.Name.LocalName == name))
            {
                await element.WriteToAsync(xml, CancellationToken.None);
            }
        }

        if (sheet.Protection is not null)
        {
            await ProtectionXml.WriteAsync(xml, sheet.Protection);
        }
        else
        {
            await WriteCopiedAsync("sheetProtection");
        }

        await WriteCopiedAsync("protectedRanges");

        if (sheet.HasCopiedFilter == true)
        {
            if (sheet.FileFilterCleared == true)
            {
                copied.Where(element => element.Name.LocalName == "autoFilter").Elements().Where(child => child.Name.LocalName == "filterColumn").Remove();
            }

            await WriteCopiedAsync("autoFilter");
        }
        else if (TryGetFilterEnd(sheet, out CellAddress end) == true)
        {
            await SheetXml.WriteAutoFilterAsync(xml, end, sheet.FilterColumns);
        }

        await sheet.Merges.WriteAsync(xml);
        await WriteCopiedAsync("conditionalFormatting");

        if (sheet.Extras.ConditionalFormats.Count > 0)
        {
            int firstPriority = 1;

            foreach (XElement rule in copied.SelectMany(element => element.Descendants()).Where(element => element.Name.LocalName == "cfRule"))
            {
                if (int.TryParse((string?)rule.Attribute("priority"), NumberStyles.Integer, CultureInfo.InvariantCulture, out int priority) == true)
                {
                    firstPriority = Math.Max(firstPriority, priority + 1);
                }
            }

            await ConditionalFormatXml.WriteAsync(xml, sheet.Extras.ConditionalFormats, styles, firstPriority);
        }

        await DataValidationXml.WriteAsync(xml, sheet.Extras.Validations, copied.Find(element => element.Name.LocalName == "dataValidations"));
        XElement? copiedLinks = copied.Find(element => element.Name.LocalName == "hyperlinks");

        if (sheet.Extras.Hyperlinks.Count > 0)
        {
            await SheetXml.WriteHyperlinksAsync(xml, sheet.Extras.Hyperlinks, linkIds, copiedLinks);
        }
        else if (copiedLinks is not null)
        {
            await copiedLinks.WriteToAsync(xml, CancellationToken.None);
        }

        if (sheet.PageSetup is not null)
        {
            await PageSetupXml.WriteAllAsync(xml, sheet.PageSetup);
        }
        else
        {
            foreach (string element in PageSetupXml.Elements)
            {
                await WriteCopiedAsync(element);
            }
        }

        await WriteCopiedAsync("ignoredErrors");

        if (drawingId is not null)
        {
            await DrawingXml.WriteSheetDrawingAsync(xml, drawingId);
        }
        else
        {
            await WriteCopiedAsync("drawing");
        }

        if (legacyDrawingId is not null)
        {
            await NotesXmlWriter.WriteLegacyDrawingAsync(xml, legacyDrawingId);
        }

        XElement? copiedTables = copied.Find(element => element.Name.LocalName == "tableParts");

        if (tableIds.Count > 0 || copiedTables is not null)
        {
            await TableXml.WriteTablePartsAsync(xml, tableIds, copiedTables);
        }

        List<XElement> copiedExtensions = [.. copied.Where(element => element.Name.LocalName == "extLst").SelectMany(element => element.Elements())];

        if (slicersId is not null || sheet.Extras.Sparklines.Count > 0 || copiedExtensions.Count > 0)
        {
            await xml.WriteStartElementAsync(null, "extLst", null);

            foreach (XElement extension in copiedExtensions)
            {
                await extension.WriteToAsync(xml, CancellationToken.None);
            }

            if (slicersId is not null)
            {
                await PivotXml.WriteSheetSlicerListAsync(xml, slicersId);
            }

            if (sheet.Extras.Sparklines.Count > 0)
            {
                await SparklineXml.Extension(sheet.Extras.Sparklines).WriteToAsync(xml, CancellationToken.None);
            }

            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>Whether an element that names a relationship (drawing, tablePart) names one the copy's .rels has.</summary>
    private static bool PointsAtCopy(XElement element, Dictionary<string, string>? copiedIds)
    {
        string id = element.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == "id" && attribute.Name.Namespace == Ooxml.RelationshipsNamespace)?.Value ?? string.Empty;

        return copiedIds is not null && copiedIds.ContainsKey(id) == true;
    }

    /// <summary>The names local to the sheets copied from an opened file's, as definedName elements with the copy's position.</summary>
    private static List<string> CopiedNames(Workbook book, SheetList sheetList)
    {
        List<string> names = [];

        for (int position = 0; position < sheetList.Slots.Count; position++)
        {
            if (sheetList.Slots[position].Model is not Worksheet sheet)
            {
                continue;
            }

            List<Formulas.FormulaMover.Change> moves = [.. book.StructureChanges.Skip(sheet.CopiedAt.Changes).Where(pair => book.Sheets.Contains(pair.Sheet) == true).Select(pair => pair.Change with { Sheet = pair.Sheet.Name })];

            foreach ((string name, string copied) in sheet.CopiedNames)
            {
                string formula = copied;

                foreach ((string oldName, string? newName, IReadOnlyList<string> order) in book.SheetNameChanges.Skip(sheet.CopiedAt.Renames))
                {
                    formula = Formulas.SheetNames.Rename(formula, oldName, newName, order);
                }

                formula = StructureXml.MoveFormula(formula, sheet.Name, moves);
                names.Add("<definedName name=\"" + System.Security.SecurityElement.Escape(name) + "\" localSheetId=\"" + SheetXml.Text(position) + "\">" + System.Security.SecurityElement.Escape(formula) + "</definedName>");
            }
        }

        return names;
    }

    private static async Task WritePatchedSheetAsync(XmlWriter xml, ZipArchiveEntry entry, Worksheet sheet, StyleRegistry styles, bool uses1904, SheetTargets targets, int firstPriority, ActiveContentRemoval removal, CancellationToken cancellationToken)
    {
        string? drawingId = targets.DrawingId;
        string? slicersId = targets.SlicersId;
        bool sparklines = sheet.Extras.Sparklines.Count > 0;
        SheetSource source = sheet.Source!;
        List<Formulas.FormulaMover.Change> moves = sheet.Workbook.CurrentStructureChanges();
        IReadOnlySet<string> removedIds = removal.RemovedIds(entry.FullName.Replace('\\', '/'));
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);
        await reader.MoveToContentAsync();
        await xml.WriteStartDocumentAsync(true);
        await RootXml.WriteStartAsync(xml, reader);

        // Elements to write in place of the original ones (or insert where they belong when the
        // original has none), keyed by element name. dimension is dropped: it is optional and
        // may no longer match.
        Dictionary<string, Func<Task>> replacements = new(StringComparer.Ordinal)
        {
            ["dimension"] = () => Task.CompletedTask,
            ["sheetData"] = () => WriteSheetDataAsync(xml, sheet, styles, source.Namespace, uses1904, null, targets.Pictures),
        };

        // Elements written from the model and the file's own element together; the file's one
        // is passed in, or null when it has none.
        Dictionary<string, Func<XElement?, Task>> patches = new(StringComparer.Ordinal);

        if (sheet.ViewChanged == true)
        {
            patches["sheetViews"] = original => SheetXml.WriteSheetViewsAsync(xml, source.TabSelected, sheet.FrozenRows, sheet.FrozenColumns, sheet.View, original, sheet.SplitPane());
        }

        if (sheet.OutlineChanged == true)
        {
            (int rowLevel, int columnLevel) = sheet.OutlineLevels();
            patches["sheetFormatPr"] = original => SheetXml.WriteSheetFormatAsync(xml, rowLevel, columnLevel, original);
        }

        if (sheet.TabColorChanged == true || sheet.PageSetupChanged == true || sheet.SummaryRowsChanged == true)
        {
            bool? fitToPage = null;
            bool? summaryBelow = null;

            if (sheet.SummaryRowsChanged == true)
            {
                summaryBelow = sheet.SummaryRowsBelow;
            }

            if (sheet.PageSetupChanged == true)
            {
                fitToPage = sheet.PageSetup?.FitsToPage == true;
            }

            patches["sheetPr"] = original => SheetXml.WriteSheetPropertiesAsync(xml, sheet.View.TabColor, original, fitToPage, summaryBelow);
        }

        if (sheet.MergesChanged == true)
        {
            replacements["mergeCells"] = () => sheet.Merges.WriteAsync(xml);
        }

        if (sheet.ProtectionChanged == true)
        {
            replacements["sheetProtection"] = () => WriteProtectionAsync(xml, sheet.Protection);
        }

        // New print settings replace the file's, element by element; none left means none.
        if (sheet.PageSetupChanged == true)
        {
            foreach (string element in PageSetupXml.Elements)
            {
                replacements[element] = () => WritePageElementAsync(xml, sheet.PageSetup, element);
            }
        }

        // The tables taken away leave tableParts; the element goes when none is left.
        if (targets.TableIds.Count > 0 || sheet.Workbook.RemovedTables.Any(removed => ReferenceEquals(removed.Sheet, sheet) == true) == true)
        {
            patches["tableParts"] = original =>
            {
                original?.Elements().Where(part => part.Attributes().Any(attribute => attribute.Name.LocalName == "id" && removedIds.Contains(attribute.Value) == true) == true).Remove();

                if (targets.TableIds.Count == 0 && (original is null || original.HasElements == false))
                {
                    return Task.CompletedTask;
                }

                return TableXml.WriteTablePartsAsync(xml, targets.TableIds, original);
            };
        }

        if (sheet.Extras.Hyperlinks.Count > 0)
        {
            patches["hyperlinks"] = original =>
            {
                if (original is not null && StructureXml.MoveSheetElement(original, sheet.Name, moves) == false)
                {
                    original = null;
                }

                return SheetXml.WriteHyperlinksAsync(xml, sheet.Extras.Hyperlinks, targets.LinkIds, original);
            };
        }

        if (sheet.Extras.Validations.Count > 0)
        {
            patches["dataValidations"] = original =>
            {
                if (original is not null)
                {
                    RenameSheetsIn(original, sheet.Workbook);

                    if (StructureXml.MoveSheetElement(original, sheet.Name, moves) == false || (removal.IsActive == true && ActiveContentRemoval.Clean(original, removedIds, NoShapes) == false))
                    {
                        original = null;
                    }
                }

                return DataValidationXml.WriteAsync(xml, sheet.Extras.Validations, original);
            };
        }

        foreach ((string name, Func<XElement?, Task> patch) in patches)
        {
            replacements[name] = () => patch(null);
        }

        if (sheet.ColumnsChanged == true)
        {
            replacements["cols"] = () => SheetXml.WriteColumnsAsync(xml, sheet.Columns);
        }

        if (sheet.FilterChanged == true)
        {
            replacements["autoFilter"] = () => WriteFilterAsync(xml, sheet);
        }

        if (drawingId is not null)
        {
            replacements["drawing"] = () => DrawingXml.WriteSheetDrawingAsync(xml, drawingId);
        }

        if (targets.LegacyDrawingId is string legacyDrawingId)
        {
            replacements["legacyDrawing"] = () => NotesXmlWriter.WriteLegacyDrawingAsync(xml, legacyDrawingId);
        }

        // New rules go after the sheet's own: they are pending like the replacements, so they are
        // written in schema order with them, but the original elements of that name are kept.
        HashSet<string> insertOnly = new(StringComparer.Ordinal);

        if (sheet.Extras.ConditionalFormats.Count > 0)
        {
            replacements["conditionalFormatting"] = () => ConditionalFormatXml.WriteAsync(xml, sheet.Extras.ConditionalFormats, styles, firstPriority);
            insertOnly.Add("conditionalFormatting");
        }

        // As in the workbook part: what the file has itself is written where the file has it, or its own entries would be lost
        // when its elements are out of order.
        int orderOf(string name)
        {
            if (source.Elements.Contains(name) == true && insertOnly.Contains(name) == false)
            {
                return int.MaxValue;
            }

            return SheetXml.OrderOf(name);
        }

        HashSet<string> owned = [.. replacements.Keys.Where(key => insertOnly.Contains(key) == false)];

        if (reader.IsEmptyElement == false)
        {
            await reader.ReadAsync();

            while (reader.EOF == false && XmlParts.IsEnd(reader, 0) == false)
            {
                if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1)
                {
                    await reader.ReadAsync();

                    continue;
                }

                string name = reader.LocalName;

                // An element the schema does not name (mc:AlternateContent, another program's
                // extension, damage) says nothing about where the replacements belong. Treating
                // it as "after everything" wrote sheetData before it and then copied the
                // original sheetData as well, so the file held two and the edit was lost.
                if (SheetXml.IsKnown(name) == true)
                {
                    await WritePendingBeforeAsync(replacements, SheetXml.OrderOf(name), orderOf);
                }

                if (patches.Remove(name, out Func<XElement?, Task>? patch) == true)
                {
                    replacements.Remove(name);
                    XElement element = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);
                    await patch(element);

                    continue;
                }

                // The slicers and sparklines go into the sheet's own extension list, next to what it has.
                if ((slicersId is not null || sparklines == true) && name == "extLst")
                {
                    XElement extensions = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);
                    RenameSheetsIn(extensions, sheet.Workbook);

                    if (StructureXml.MoveSheetElement(extensions, sheet.Name, moves) == false)
                    {
                        extensions = new XElement(extensions.Name);
                    }

                    if (removal.IsActive == true && ActiveContentRemoval.Clean(extensions, removedIds, NoShapes) == false)
                    {
                        extensions = new XElement(extensions.Name);
                    }

                    if (slicersId is not null)
                    {
                        AddExtension(extensions, PivotXml.SheetSlicerListUri, "slicerList", "slicer", slicersId);
                    }

                    if (sparklines == true)
                    {
                        AddSparklines(extensions, sheet.Extras.Sparklines);
                    }

                    await extensions.WriteToAsync(xml, cancellationToken);
                    slicersId = null;
                    sparklines = false;

                    continue;
                }

                if (insertOnly.Contains(name) == false && replacements.Remove(name, out Func<Task>? replacement) == true)
                {
                    await replacement();
                    await reader.SkipAsync();

                    continue;
                }

                // A second copy of an element already written from the model is dropped.
                if (owned.Contains(name) == true)
                {
                    await reader.SkipAsync();

                    continue;
                }

                // Without active content the OLE objects and ActiveX controls go, and elements that
                // need a relationship that is left out (see ActiveContentRemoval). The rules of
                // conditional formats and data validations, and the x14 ones in the extension list,
                // follow a sheet renamed or removed since the file was opened, as Excel's do.
                bool renames = sheet.Workbook.SheetNameChanges.Count > 0 && name is "conditionalFormatting" or "dataValidations" or "extLst";

                // Rows and columns inserted or deleted move what the file keeps of its own over cells.
                bool moved = moves.Count > 0 && name is "conditionalFormatting" or "dataValidations" or "hyperlinks" or "extLst" or "protectedRanges" or "ignoredErrors" or "autoFilter";
                bool cleared = name == "autoFilter" && sheet.FileFilterCleared == true;

                if (removal.IsActive == true || renames == true || moved == true || cleared == true)
                {
                    XElement element = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);

                    if (cleared == true)
                    {
                        element.Elements().Where(child => child.Name.LocalName == "filterColumn").Remove();
                    }

                    RenameSheetsIn(element, sheet.Workbook);

                    if (StructureXml.MoveSheetElement(element, sheet.Name, moves) == false)
                    {
                        continue;
                    }

                    if (removal.IsActive == false || ActiveContentRemoval.Clean(element, removedIds, NoShapes) == true)
                    {
                        await element.WriteToAsync(xml, cancellationToken);
                    }

                    continue;
                }

                await xml.WriteNodeAsync(reader, true);
            }
        }

        await WritePendingBeforeAsync(replacements, int.MaxValue, SheetXml.OrderOf);

        if (slicersId is not null || sparklines == true)
        {
            await xml.WriteStartElementAsync(null, "extLst", null);

            if (slicersId is not null)
            {
                await PivotXml.WriteSheetSlicerListAsync(xml, slicersId);
            }

            if (sparklines == true)
            {
                await SparklineXml.Extension(sheet.Extras.Sparklines).WriteToAsync(xml, cancellationToken);
            }

            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>
    /// The formulas of the conditional formats, data validations and x14 extensions in an element
    /// of an opened sheet (formula, formula1, formula2 and xm:f) with the sheets renamed or removed
    /// since; a removed sheet's references become #REF!. Links (hyperlink location) are left as
    /// they are: Excel does not change them either.
    /// </summary>
    private static void RenameSheetsIn(XElement element, Workbook book)
    {
        if (book.SheetNameChanges.Count == 0)
        {
            return;
        }

        foreach (XElement formula in element.DescendantsAndSelf().Where(item => item.Name.LocalName is "formula" or "formula1" or "formula2" or "f" && item.HasElements == false).ToList())
        {
            formula.Value = book.ApplySheetNameChanges(formula.Value);
        }
    }

    /// <summary>
    /// Adds an x14 list entry (a slicer, a slicer cache) to an extension list: to the extension
    /// with that uri when there is one, and in a new one otherwise.
    /// </summary>
    private static void AddExtension(XElement extensions, string uri, string listName, string itemName, string relationshipId)
    {
        XNamespace main = extensions.Name.Namespace;
        XNamespace x14 = PivotXml.X14Namespace;
        XNamespace relationships = Ooxml.RelationshipsNamespace;
        XElement item = new(x14 + itemName, new XAttribute(relationships + "id", relationshipId));
        XElement? extension = extensions.Elements().FirstOrDefault(element => element.Name.LocalName == "ext" && string.Equals((string?)element.Attribute("uri"), uri, StringComparison.OrdinalIgnoreCase) == true);
        XElement? list = extension?.Elements().FirstOrDefault(element => element.Name.LocalName == listName);

        if (list is not null)
        {
            list.Add(item);

            return;
        }

        extensions.AddFirst(new XElement(main + "ext", new XAttribute("uri", uri), new XAttribute(XNamespace.Xmlns + "x14", PivotXml.X14Namespace), new XElement(x14 + listName, item)));
    }

    /// <summary>Writes the pending elements that belong before an element of the given order, in schema order.</summary>
    /// <summary>
    /// The new sparkline groups in a sheet's own extension list: in its x14 sparklineGroups when it
    /// has one, after the groups there, or in an ext of their own.
    /// </summary>
    private static void AddSparklines(XElement extensions, IReadOnlyList<SparklineGroupModel> groups)
    {
        XElement? existing = extensions.Elements()
            .Where(element => element.Name.LocalName == "ext" && (string?)element.Attribute("uri") == SparklineXml.ExtensionUri)
            .Elements()
            .FirstOrDefault(element => element.Name.LocalName == "sparklineGroups");

        if (existing is not null)
        {
            existing.Add(groups.Select(SparklineXml.Group));

            return;
        }

        extensions.Add(SparklineXml.Extension(groups));
    }

    private static async Task WritePendingBeforeAsync(Dictionary<string, Func<Task>> pending, int order, Func<string, int> orderOf)
    {
        foreach (string name in pending.Keys.Where(key => orderOf(key) < order).OrderBy(orderOf).ToList())
        {
            await pending[name]();
            pending.Remove(name);
        }
    }

    private static async Task WriteFilterAsync(XmlWriter xml, Worksheet sheet)
    {
        if (TryGetFilterEnd(sheet, out CellAddress end) == true)
        {
            await SheetXml.WriteAutoFilterAsync(xml, end, sheet.FilterColumns);
        }
    }

    private static bool TryGetFilterEnd(Worksheet sheet, out CellAddress end)
    {
        end = default;
        int rows = sheet.RowCount;
        int columns = sheet.ColumnCount;

        if (sheet.AutoFilter == false || rows == 0 || columns == 0)
        {
            return false;
        }

        end = new CellAddress(rows - 1, columns - 1);

        return true;
    }

    /// <summary>
    /// How a cell's formula is written: with the prefixes, and as a dynamic array formula when it
    /// spills or works on arrays and the file has a cm value for it.
    /// </summary>
    private static FormulaOptions FormulaOptionsFor(Worksheet sheet, int row, int column, Cell cell)
    {
        Workbook book = sheet.Workbook;
        FormulaOptions options = new(name => book.DefinedNames.Exists(defined => string.Equals(defined.Name, name, StringComparison.OrdinalIgnoreCase) == true), null, 0);

        if (cell.Formula is null || book.ArrayMetadataIndex <= 0 || sheet.IsArrayFormula(row, column) == false)
        {
            return options;
        }

        string range = new CellAddress(row, column).ToString();

        if (sheet.Spills.TryGetValue((row, column), out (int LastRow, int LastColumn) end) == true)
        {
            range += ":" + new CellAddress(end.LastRow, end.LastColumn).ToString();
        }

        return options with { ArrayRange = range, CellMetadata = book.ArrayMetadataIndex };
    }

    private static async Task WriteSheetDataAsync(XmlWriter xml, Worksheet sheet, StyleRegistry styles, string sheetNamespace, bool uses1904, SharedStringTable? strings = null, CellPictureTable? pictures = null)
    {
        string declaration = " xmlns=\"" + sheetNamespace + "\"";
        await xml.WriteStartElementAsync(null, "sheetData", null);

        foreach ((int rowIndex, RowEntry row) in sheet.RowEntries)
        {
            if (row.Cells.Count == 0 && row.Attributes.Count == 0)
            {
                continue;
            }

            string rowNumber = SheetXml.Text(rowIndex + 1);
            await xml.WriteStartElementAsync(null, "row", null);
            await xml.WriteAttributeStringAsync(null, "r", null, rowNumber);

            foreach ((string prefix, string localName, string ns, string value) in row.Attributes)
            {
                await xml.WriteAttributeStringAsync(NullIfEmpty(prefix), localName, NullIfEmpty(ns), value);
            }

            foreach ((int column, CellEntry entry) in row.Cells)
            {
                if (entry.RawXml is not null)
                {
                    await xml.WriteRawAsync(RemoveFirst(entry.RawXml, declaration));

                    continue;
                }

                if (entry.Cell.IsEmpty == true)
                {
                    continue;
                }

                int styleIndex = entry.StyleIndex;

                if (entry.StyleFromFile == false)
                {
                    styleIndex = styles.GetIndex(entry.Cell.Style, CellXml.DefaultFormat(entry.Cell.Value));
                }

                await CellXml.WriteCellAsync(xml, entry.Cell, CellAddress.ColumnName(column) + rowNumber, styleIndex, uses1904, FormulaOptionsFor(sheet, rowIndex, column, entry.Cell), styles.BaseFont, strings, pictures);
            }

            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    private static async Task WriteNewWorkbookAsync(XmlWriter xml, Workbook book, List<NewSheet> parts, SheetList sheetList, PivotPackage pivots, List<string> pivotIds)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "workbook", Ooxml.SpreadsheetNamespace);
        await xml.WriteAttributeStringAsync("xmlns", "r", null, Ooxml.RelationshipsNamespace);
        await WriteWorkbookProtectionAsync(xml, book.Protection);
        await xml.WriteStartElementAsync(null, "bookViews", null);
        await xml.WriteElementStringAsync(null, "workbookView", null, string.Empty);
        await xml.WriteEndElementAsync();
        await WriteSheetListAsync(xml, sheetList, parts, Ooxml.RelationshipsNamespace);
        await WriteFilterNamesAsync(xml, book, sheetList, [.. SlicerNames(pivots), .. book.ChangedNameElements(sheetList.WrittenIndexOf)], true);

        if (book.Sheets.Any(sheet => sheet.RowEntries.Values.Any(row => row.Cells.Values.Any(cell => cell.Cell.Formula is not null))) == true || book.Iteration is not null)
        {
            await WriteCalcPropertiesAsync(xml, null, book.Iteration, true);
        }

        await WritePivotCachesAsync(xml, null, pivots, pivotIds, Ooxml.RelationshipsNamespace, CancellationToken.None);
        await WriteWorkbookExtensionsAsync(xml, null, pivots, pivotIds, CancellationToken.None);
        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>The names of the elements directly in a part's root.</summary>
    private static async Task<HashSet<string>> ReadChildNamesAsync(ZipArchiveEntry entry, CancellationToken cancellationToken)
    {
        HashSet<string> names = new(StringComparer.Ordinal);
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);

        while (await reader.ReadAsync() == true)
        {
            if (reader.NodeType == XmlNodeType.Element && reader.Depth == 1)
            {
                names.Add(reader.LocalName);
            }
        }

        return names;
    }

    private static async Task WritePatchedWorkbookAsync(XmlWriter xml, ZipArchiveEntry entry, Workbook book, List<NewSheet> added, bool hasFormulas, SheetList sheetList, ActiveContentRemoval removal, PivotPackage pivots, List<string> pivotIds, CancellationToken cancellationToken)
    {
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader reader = XmlParts.CreateReader(stream);
        await reader.MoveToContentAsync();
        string relationshipsNamespace = Ooxml.RelationshipsNamespace;
        string workbookPart = entry.FullName.Replace('\\', '/');

        if (reader.MoveToFirstAttribute() == true)
        {
            do
            {
                if (reader.Value.EndsWith("/relationships", StringComparison.Ordinal) == true && reader.Value.Contains("package", StringComparison.Ordinal) == false)
                {
                    relationshipsNamespace = reader.Value;
                }
            }
            while (reader.MoveToNextAttribute() == true);

            reader.MoveToElement();
        }

        await xml.WriteStartDocumentAsync(true);
        await RootXml.WriteStartAsync(xml, reader);
        Dictionary<string, Func<Task>> pending = new(StringComparer.Ordinal)
        {
            ["sheets"] = () => WriteSheetListAsync(xml, sheetList, added, relationshipsNamespace),
            ["definedNames"] = () => WriteFilterNamesAsync(xml, book, sheetList, [.. SlicerNames(pivots), .. CopiedNames(book, sheetList), .. book.ChangedNameElements(sheetList.WrittenIndexOf)], true),
        };

        if (hasFormulas == true || book.IterationChanged == true)
        {
            pending["calcPr"] = () => WriteCalcPropertiesAsync(xml, null, book.Iteration, true);
        }

        if (book.ProtectionChanged == true)
        {
            pending["workbookProtection"] = () => WriteWorkbookProtectionAsync(xml, book.Protection);
        }

        if (pivots.PivotCaches.Count > 0)
        {
            pending["pivotCaches"] = () => WritePivotCachesAsync(xml, null, pivots, pivotIds, relationshipsNamespace, cancellationToken);
        }

        if (pivots.SlicerCaches.Count > 0)
        {
            pending["extLst"] = () => WriteWorkbookExtensionsAsync(xml, null, pivots, pivotIds, cancellationToken);
        }

        // What the file has itself is written where the file has it, not before: in a file with its elements out of order
        // the names were written without the file's own, and those were then skipped.
        HashSet<string> present = await ReadChildNamesAsync(entry, cancellationToken);

        int orderOf(string name)
        {
            if (present.Contains(name) == true)
            {
                return int.MaxValue;
            }

            return OrderIn(WorkbookOrder, name);
        }

        HashSet<string> owned = [.. pending.Keys];

        if (reader.IsEmptyElement == false)
        {
            await reader.ReadAsync();

            while (reader.EOF == false && XmlParts.IsEnd(reader, 0) == false)
            {
                if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1)
                {
                    await reader.ReadAsync();

                    continue;
                }

                string name = reader.LocalName;

                // As for worksheets: an element the schema does not name must not pull the sheet
                // list in front of it, or the original list is copied too and every sheet appears twice.
                if (Array.IndexOf(WorkbookOrder, name) >= 0)
                {
                    await WritePendingBeforeAsync(pending, OrderIn(WorkbookOrder, name), orderOf);
                }

                if (owned.Contains(name) == true && pending.ContainsKey(name) == false)
                {
                    await reader.SkipAsync();

                    continue;
                }

                switch (name)
                {
                    case "sheets":
                        pending.Remove(name);
                        await WriteSheetListAsync(xml, sheetList, added, relationshipsNamespace);
                        await reader.SkipAsync();

                        break;

                    case "definedNames":
                        pending.Remove(name);
                        await CopyDefinedNamesAsync(xml, reader, book, sheetList, removal, [.. SlicerNames(pivots), .. CopiedNames(book, sheetList), .. book.ChangedNameElements(sheetList.WrittenIndexOf)]);

                        break;

                    // The caches of pivot tables on a connection go with the connection.
                    case "pivotCaches" when removal.RemovedIds(workbookPart).Count > 0:
                        pending.Remove(name);
                        XElement caches = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);
                        caches.Elements().Where(cache => cache.Attributes().Any(attribute => attribute.Name.LocalName == "id" && removal.RemovedIds(workbookPart).Contains(attribute.Value) == true) == true).Remove();

                        if (caches.HasElements == true)
                        {
                            await WritePivotCachesAsync(xml, caches, pivots, pivotIds, relationshipsNamespace, cancellationToken);
                        }
                        else if (pivots.PivotCaches.Count > 0)
                        {
                            await WritePivotCachesAsync(xml, null, pivots, pivotIds, relationshipsNamespace, cancellationToken);
                        }

                        break;

                    case "pivotCaches" when pivots.PivotCaches.Count > 0:
                        pending.Remove(name);
                        await WritePivotCachesAsync(xml, (XElement)await XNode.ReadFromAsync(reader, cancellationToken), pivots, pivotIds, relationshipsNamespace, cancellationToken);

                        break;

                    // Without its connections the data model goes, and so does its description here.
                    case "extLst" when removal.IsActive == true && book.Scan.HasDataModel == true:
                        pending.Remove(name);
                        XElement extensions = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);
                        extensions.Elements().Where(extension => extension.Descendants().Any(element => element.Name.LocalName == "dataModel") == true).Remove();

                        if (pivots.SlicerCaches.Count > 0)
                        {
                            await WriteWorkbookExtensionsAsync(xml, extensions, pivots, pivotIds, cancellationToken);
                        }
                        else if (extensions.HasElements == true)
                        {
                            await extensions.WriteToAsync(xml, cancellationToken);
                        }

                        break;

                    case "extLst" when pivots.SlicerCaches.Count > 0:
                        pending.Remove(name);
                        await WriteWorkbookExtensionsAsync(xml, (XElement)await XNode.ReadFromAsync(reader, cancellationToken), pivots, pivotIds, cancellationToken);

                        break;

                    // With defaultThemeVersion Excel shows its own theme of that version and not the part, so a theme set here would not show.
                    case "workbookPr" when book.ThemeChanged == true:
                        XElement properties = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);
                        properties.Attribute("defaultThemeVersion")?.Remove();
                        await properties.WriteToAsync(xml, cancellationToken);

                        break;

                    case "workbookProtection" when book.ProtectionChanged == true:
                        pending.Remove(name);
                        await WriteWorkbookProtectionAsync(xml, book.Protection);
                        await reader.SkipAsync();

                        break;

                    case "calcPr" when hasFormulas == true || book.IterationChanged == true:
                        pending.Remove(name);
                        await WriteCalcPropertiesAsync(xml, reader, book.Iteration, book.IterationChanged);
                        await reader.SkipAsync();

                        break;

                    // Every external link is left out, so the list of them goes too.
                    case "externalReferences" when removal.IsActive == true:
                        await reader.SkipAsync();

                        break;

                    // The active tab and the first tab shown count positions in the sheet list.
                    case "bookViews" when sheetList.HasDropped == true:
                        XElement views = (XElement)await XNode.ReadFromAsync(reader, cancellationToken);
                        MoveTabs(views, sheetList);
                        await views.WriteToAsync(xml, cancellationToken);

                        break;

                    default:
                        await xml.WriteNodeAsync(reader, true);

                        break;
                }
            }
        }

        await WritePendingBeforeAsync(pending, int.MaxValue, orderOf);
        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>The defined names of the new slicer caches, as raw definedName elements: Excel keeps one per cache, with #N/A.</summary>
    private static List<string> SlicerNames(PivotPackage pivots)
    {
        return [.. pivots.DefinedNames.Select(name => "<definedName name=\"" + System.Security.SecurityElement.Escape(name) + "\">#N/A</definedName>")];
    }

    /// <summary>pivotCaches: the original's entries, when it has the element, and one per new cache.</summary>
    private static async Task WritePivotCachesAsync(XmlWriter xml, XElement? original, PivotPackage pivots, List<string> pivotIds, string relationshipsNamespace, CancellationToken cancellationToken)
    {
        if (pivots.PivotCaches.Count == 0)
        {
            if (original is not null)
            {
                await original.WriteToAsync(xml, cancellationToken);
            }

            return;
        }

        XNamespace relationships = relationshipsNamespace;
        XElement caches = original ?? new XElement(XName.Get("pivotCaches", Ooxml.SpreadsheetNamespace));
        XNamespace main = caches.Name.Namespace;

        foreach ((int cacheId, int relationship) in pivots.PivotCaches)
        {
            caches.Add(new XElement(main + "pivotCache", new XAttribute("cacheId", SheetXml.Text(cacheId)), new XAttribute(relationships + "id", pivotIds[relationship])));
        }

        await caches.WriteToAsync(xml, cancellationToken);
    }

    /// <summary>The workbook's extLst: the original's extensions, with the new slicer caches in the x14 list of them.</summary>
    private static async Task WriteWorkbookExtensionsAsync(XmlWriter xml, XElement? original, PivotPackage pivots, List<string> pivotIds, CancellationToken cancellationToken)
    {
        if (pivots.SlicerCaches.Count == 0)
        {
            if (original is not null)
            {
                await original.WriteToAsync(xml, cancellationToken);
            }

            return;
        }

        XElement extensions = original ?? new XElement(XName.Get("extLst", Ooxml.SpreadsheetNamespace));

        foreach (int relationship in pivots.SlicerCaches)
        {
            AddExtension(extensions, PivotXml.WorkbookSlicerCachesUri, "slicerCaches", "slicerCache", pivotIds[relationship]);
        }

        await extensions.WriteToAsync(xml, cancellationToken);
    }

    /// <summary>Points activeTab and firstSheet at the positions their sheets have in the list written, or at the next sheet kept.</summary>
    private static void MoveTabs(XElement views, SheetList sheetList)
    {
        foreach (XElement view in views.Elements().Where(element => element.Name.LocalName == "workbookView"))
        {
            foreach (string attribute in new[] { "activeTab", "firstSheet" })
            {
                if (int.TryParse((string?)view.Attribute(attribute), NumberStyles.None, CultureInfo.InvariantCulture, out int position) == true)
                {
                    view.SetAttributeValue(attribute, SheetXml.Text(sheetList.MapNearest(position)));
                }
            }
        }
    }

    private static async Task WriteSheetListAsync(XmlWriter xml, SheetList sheetList, List<NewSheet> added, string relationshipsNamespace)
    {
        await xml.WriteStartElementAsync(null, "sheets", null);

        foreach (SheetSlot slot in sheetList.Slots)
        {
            string name;
            string relationshipId;
            int sheetId;
            SheetVisibility visibility;

            if (slot.Model is Worksheet sheet)
            {
                NewSheet? newPart = added.Find(part => ReferenceEquals(part.Sheet, sheet) == true);

                if (newPart is not null)
                {
                    relationshipId = newPart.RelationshipId;
                    sheetId = newPart.SheetId;
                }
                else if (sheet.Source is not null)
                {
                    relationshipId = sheet.Source.RelationshipId;
                    sheetId = sheet.Source.SheetId;
                }
                else
                {
                    continue;
                }

                name = sheet.Name;
                visibility = sheet.Visibility;
            }
            else if (slot.Original is DeclaredSheet original)
            {
                // A chart, macro or dialog sheet the model does not hold, written as it was.
                name = original.Name;
                relationshipId = original.RelationshipId;
                sheetId = original.SheetId;
                visibility = original.Visibility;
            }
            else
            {
                continue;
            }

            await xml.WriteStartElementAsync(null, "sheet", null);
            await xml.WriteAttributeStringAsync(null, "name", null, name);
            await xml.WriteAttributeStringAsync(null, "sheetId", null, SheetXml.Text(sheetId));

            if (visibility == SheetVisibility.Hidden)
            {
                await xml.WriteAttributeStringAsync(null, "state", null, "hidden");
            }
            else if (visibility == SheetVisibility.VeryHidden)
            {
                await xml.WriteAttributeStringAsync(null, "state", null, "veryHidden");
            }

            await xml.WriteAttributeStringAsync("r", "id", relationshipsNamespace, relationshipId);
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>
    /// Copies the defined names, except the filter ranges of sheets whose filter changed, and
    /// adds the filter ranges the model needs. localSheetId is moved to the sheet's position in
    /// the list written, and a name of a sheet left out goes with it. When active content is
    /// removed, so are the names that start macros, and a name that refers to another workbook
    /// becomes #REF!.
    /// </summary>
    private static async Task CopyDefinedNamesAsync(XmlWriter xml, XmlReader reader, Workbook book, SheetList sheetList, ActiveContentRemoval removal, List<string> added)
    {
        List<string> kept = [];
        int depth = reader.Depth;
        HashSet<int> filterNamesPresent = [];

        if (reader.IsEmptyElement == false)
        {
            await reader.ReadAsync();

            while (XmlParts.IsEnd(reader, depth) == false)
            {
                if (XmlParts.IsElement(reader, "definedName") == false)
                {
                    await reader.ReadAsync();

                    continue;
                }

                bool isFilter = string.Equals(reader.GetAttribute("name"), "_xlnm._FilterDatabase", StringComparison.Ordinal);
                bool hasSheet = int.TryParse(reader.GetAttribute("localSheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out int localSheet);
                int written = -1;
                bool keep = true;

                if (hasSheet == true)
                {
                    keep = sheetList.TryMapOriginal(localSheet, out written);
                }

                bool replace = (isFilter == true && keep == true && IsFilterChanged(sheetList, written) == true)
                    || (keep == true && IsPrintNameReplaced(sheetList, reader.GetAttribute("name"), written) == true);

                if (isFilter == true && keep == true)
                {
                    filterNamesPresent.Add(written);
                }

                string declaration = " xmlns=\"" + reader.NamespaceURI + "\"";
                string outer = await reader.ReadOuterXmlAsync();

                if (keep == false || replace == true)
                {
                    continue;
                }

                XElement name = XElement.Parse(outer);
                Worksheet? scopeSheet = null;

                if (hasSheet == true && written >= 0 && written < sheetList.Slots.Count)
                {
                    scopeSheet = sheetList.Slots[written].Model;
                }

                // A name taken away or defined again since is written from the model, or not at all.
                if (book.ReplacesFileName((string?)name.Attribute("name") ?? string.Empty, scopeSheet) == true)
                {
                    continue;
                }

                bool changed = false;

                if (removal.IsActive == true)
                {
                    if (StartsMacro(name, sheetList) == true)
                    {
                        continue;
                    }

                    // The hidden names Excel gives the tables of the data model's connections.
                    if (book.Scan.Found.HasFlag(ActiveContent.DataConnections) == true && ((string?)name.Attribute("name") ?? string.Empty).StartsWith("_xlcn.", StringComparison.Ordinal) == true)
                    {
                        continue;
                    }

                    if (ActiveContentRules.HasExternalReference(name.Value) == true)
                    {
                        name.Value = "#REF!";
                        changed = true;
                    }
                }

                if (hasSheet == true && written != localSheet)
                {
                    name.SetAttributeValue("localSheetId", SheetXml.Text(written));
                    changed = true;
                }

                // A sheet renamed or removed since the file was opened.
                string renamed = book.ApplySheetNameChanges(name.Value);

                if (string.Equals(renamed, name.Value, StringComparison.Ordinal) == false)
                {
                    name.Value = renamed;
                    changed = true;
                }

                // Rows and columns inserted or deleted since: the name follows its cells, as in the model.
                if (book.StructureChanges.Count > 0)
                {
                    string? scope = null;

                    if (hasSheet == true && written >= 0 && written < sheetList.Slots.Count && sheetList.Slots[written].Model is Worksheet local)
                    {
                        scope = local.Name;
                    }

                    string moved = StructureXml.MoveFormula(name.Value, scope, book.CurrentStructureChanges());

                    if (string.Equals(moved, name.Value, StringComparison.Ordinal) == false)
                    {
                        name.Value = moved;
                        changed = true;
                    }
                }

                // Tables taken away since: a name that referred to one gets its cells, as in the model.
                foreach ((Worksheet _, FileTablePart _, Formulas.TableDefinition table) in book.RemovedTables)
                {
                    string converted = Formulas.StructuredReferences.ToRanges(name.Value, table, table.Sheet, -1, -1);

                    if (string.Equals(converted, name.Value, StringComparison.Ordinal) == false)
                    {
                        name.Value = converted;
                        changed = true;
                    }
                }

                if (changed == true)
                {
                    outer = name.ToString(SaveOptions.DisableFormatting);
                }

                kept.Add(RemoveFirst(outer, declaration));
            }
        }

        await reader.ReadAsync();
        kept.AddRange(added);
        await WriteFilterNamesAsync(xml, book, sheetList, kept, false, filterNamesPresent);
    }

    private static bool IsFilterChanged(SheetList sheetList, int written)
    {
        return written >= 0 && written < sheetList.Slots.Count && sheetList.Slots[written].Model is Worksheet sheet && sheet.FilterChanged == true;
    }

    /// <summary>
    /// True for a defined name that starts or belongs to a macro: Auto_Open and its kin, a name
    /// marked as an Excel 4.0 macro, function or VBA procedure, or one that points into a macro
    /// or dialog sheet that is left out.
    /// </summary>
    private static bool StartsMacro(XElement name, SheetList sheetList)
    {
        string text = (string?)name.Attribute("name") ?? string.Empty;

        if (AutoMacroNames.Any(prefix => text.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) == true) == true)
        {
            return true;
        }

        foreach (string flag in new[] { "xlm", "function", "vbProcedure" })
        {
            if ((string?)name.Attribute(flag) is "1" or "true")
            {
                return true;
            }
        }

        return sheetList.DroppedNames.Any(sheet => RefersToSheet(name.Value, sheet) == true);
    }

    /// <summary>True when a formula refers to the sheet by name: Sheet1!A1 or 'Sheet 1'!A1.</summary>
    private static bool RefersToSheet(string formula, string sheet)
    {
        if (formula.Contains("'" + sheet.Replace("'", "''", StringComparison.Ordinal) + "'!", StringComparison.OrdinalIgnoreCase) == true)
        {
            return true;
        }

        string plain = sheet + "!";
        int index = formula.IndexOf(plain, StringComparison.OrdinalIgnoreCase);

        while (index >= 0)
        {
            if (index == 0 || (char.IsLetterOrDigit(formula[index - 1]) == false && formula[index - 1] is not ('_' or '.')))
            {
                return true;
            }

            index = formula.IndexOf(plain, index + 1, StringComparison.OrdinalIgnoreCase);
        }

        return false;
    }

    private static Task WriteWorkbookProtectionAsync(XmlWriter xml, WorkbookProtection? protection)
    {
        if (protection is null)
        {
            return Task.CompletedTask;
        }

        return ProtectionXml.WriteWorkbookAsync(xml, protection);
    }

    private static Task WriteProtectionAsync(XmlWriter xml, SheetProtection? protection)
    {
        if (protection is null)
        {
            return Task.CompletedTask;
        }

        return ProtectionXml.WriteAsync(xml, protection);
    }

    private static Task WritePageElementAsync(XmlWriter xml, PageSetup? setup, string element)
    {
        if (setup is null)
        {
            return Task.CompletedTask;
        }

        return PageSetupXml.WriteElementAsync(xml, setup, element);
    }

    /// <summary>Whether a print name of the file belongs to a sheet whose print settings were set since, which replaces it.</summary>
    private static bool IsPrintNameReplaced(SheetList sheetList, string? name, int written)
    {
        return name is PageSetupXml.PrintArea or PageSetupXml.PrintTitles
            && written >= 0 && written < sheetList.Slots.Count && sheetList.Slots[written].Model is Worksheet sheet && sheet.PageSetupChanged == true;
    }

    /// <summary>
    /// definedNames: the names kept from the file, the filter names (_xlnm._FilterDatabase) and the
    /// print names (_xlnm.Print_Area, _xlnm.Print_Titles) of the sheets that need them written.
    /// </summary>
    private static async Task WriteFilterNamesAsync(XmlWriter xml, Workbook book, SheetList sheetList, List<string> kept, bool all, HashSet<int>? present = null)
    {
        List<(int Index, string Range)> filters = [];
        List<(int Index, string Name, string Formula)> printNames = [];

        foreach (Worksheet sheet in book.Sheets.Where(sheet => sheet.PageSetup is not null && (all == true || sheet.PageSetupChanged == true || sheet.Source is null)))
        {
            int position = sheetList.WrittenIndexOf(sheet);
            printNames.AddRange(PageSetupXml.Names(sheet.PageSetup!, sheet.Name).Select(name => (position, name.Name, name.Formula)));
        }

        foreach (Worksheet sheet in book.Sheets)
        {
            int position = sheetList.WrittenIndexOf(sheet);
            bool needsName = all == true || sheet.FilterChanged == true || sheet.Source is null || present?.Contains(position) == false;

            if (needsName == true && sheet.HasCopiedFilter == true && sheet.FileFilterRange is CellRange filtered)
            {
                filters.Add((position, "'" + sheet.Name.Replace("'", "''", StringComparison.Ordinal) + "'!$" + CellAddress.ColumnName(filtered.First.Column) + "$" + SheetXml.Text(filtered.First.Row + 1) + ":$" + CellAddress.ColumnName(filtered.Last.Column) + "$" + SheetXml.Text(filtered.Last.Row + 1)));
            }
            else if (needsName == true && sheet.AutoFilter == true && TryGetFilterEnd(sheet, out CellAddress end) == true)
            {
                filters.Add((position, "'" + sheet.Name.Replace("'", "''", StringComparison.Ordinal) + "'!$A$1:$" + CellAddress.ColumnName(end.Column) + "$" + SheetXml.Text(end.Row + 1)));
            }
        }

        if (kept.Count == 0 && filters.Count == 0 && printNames.Count == 0)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, "definedNames", null);

        foreach (string raw in kept)
        {
            await xml.WriteRawAsync(raw);
        }

        foreach ((int index, string name, string formula) in printNames)
        {
            await xml.WriteStartElementAsync(null, "definedName", null);
            await xml.WriteAttributeStringAsync(null, "name", null, name);
            await xml.WriteAttributeStringAsync(null, "localSheetId", null, SheetXml.Text(index));
            await xml.WriteStringAsync(formula);
            await xml.WriteEndElementAsync();
        }

        foreach ((int index, string range) in filters)
        {
            await xml.WriteStartElementAsync(null, "definedName", null);
            await xml.WriteAttributeStringAsync(null, "name", null, "_xlnm._FilterDatabase");
            await xml.WriteAttributeStringAsync(null, "localSheetId", null, SheetXml.Text(index));
            await xml.WriteAttributeStringAsync(null, "hidden", null, "1");
            await xml.WriteStringAsync(range);
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>
    /// calcPr with fullCalcOnLoad, keeping the original's other attributes; with <paramref name="replaceIteration"/>
    /// the iteration settings are the workbook's instead of the file's.
    /// </summary>
    private static async Task WriteCalcPropertiesAsync(XmlWriter xml, XmlReader? original, IterativeCalculation? iteration, bool replaceIteration)
    {
        await xml.WriteStartElementAsync(null, "calcPr", null);
        bool hasCalcId = false;

        if (original is not null && original.MoveToFirstAttribute() == true)
        {
            do
            {
                if (original.LocalName == "fullCalcOnLoad" || original.Prefix == "xmlns" || original.LocalName == "xmlns" || (replaceIteration == true && original.LocalName is "iterate" or "iterateCount" or "iterateDelta"))
                {
                    continue;
                }

                hasCalcId |= original.LocalName == "calcId";
                await xml.WriteAttributeStringAsync(NullIfEmpty(original.Prefix), original.LocalName, NullIfEmpty(original.NamespaceURI), original.Value);
            }
            while (original.MoveToNextAttribute() == true);

            original.MoveToElement();
        }

        if (hasCalcId == false)
        {
            await xml.WriteAttributeStringAsync(null, "calcId", null, "191029");
        }

        await xml.WriteAttributeStringAsync(null, "fullCalcOnLoad", null, "1");

        if (replaceIteration == true && iteration is not null)
        {
            await xml.WriteAttributeStringAsync(null, "iterate", null, "1");
            await xml.WriteAttributeStringAsync(null, "iterateCount", null, SheetXml.Text(iteration.MaxIterations));
            await xml.WriteAttributeStringAsync(null, "iterateDelta", null, iteration.MaxChange.ToString("R", CultureInfo.InvariantCulture));
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>
    /// Whether another relationship with the same id counts instead: in a damaged file with an id twice the last one is
    /// read. Copying both brought the first one back when the last was one that is left out (calcChain).
    /// </summary>
    private static bool IsReplaced(XmlReader relationship, string id, Dictionary<string, (string Type, string Target)> read)
    {
        return string.Equals(relationship.GetAttribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase) == false
            && relationship.GetAttribute("Type") is string type
            && relationship.GetAttribute("Target") is string target
            && read.TryGetValue(id, out (string Type, string Target) counts) == true
            && (counts.Type != type || counts.Target != target);
    }

    private static async Task WritePatchedWorkbookRelationshipsAsync(XmlWriter xml, ZipArchive original, string relsPath, List<NewSheet> added, string? addedStylesId, string? stylesPath, bool removeMacros, HashSet<string> removedIds, PivotPackage pivots, List<string> pivotIds, MetadataPart? metadata, List<(string Id, string Type, string Target)> extraRelationships, CancellationToken cancellationToken)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);

        if (XmlParts.TryFindEntry(original, relsPath, out ZipArchiveEntry? entry) == true)
        {
            Dictionary<string, (string Type, string Target)> read = await XmlParts.ReadRelationshipsAsync(original, relsPath, cancellationToken);
            await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            using XmlReader reader = XmlParts.CreateReader(stream);

            while (reader.EOF == false)
            {
                if (XmlParts.IsElement(reader, "Relationship") == false)
                {
                    await reader.ReadAsync();

                    continue;
                }

                string relationshipType = reader.GetAttribute("Type") ?? string.Empty;

                bool removed = reader.GetAttribute("Id") is string id && (removedIds.Contains(id) == true || IsReplaced(reader, id, read) == true);

                if (removed == true || Ooxml.IsRelationship(relationshipType, "calcChain") == true || (removeMacros == true && relationshipType.EndsWith("/vbaProject", StringComparison.Ordinal) == true))
                {
                    await reader.SkipAsync();

                    continue;
                }

                // Copied exactly. Rebuilding it filled a missing Target with "", which the reader
                // takes as a real target, so a relationship it had skipped now replaced another
                // with the same Id and a sheet disappeared on the next open.
                await xml.WriteNodeAsync(reader, true);
            }
        }

        foreach (NewSheet part in added)
        {
            await WriteRelationshipAsync(xml, part.RelationshipId, Ooxml.WorksheetRelationship, part.Target, null);
        }

        if (addedStylesId is not null && stylesPath is not null)
        {
            await WriteRelationshipAsync(xml, addedStylesId, Ooxml.StylesRelationship, stylesPath[(stylesPath.LastIndexOf('/') + 1)..], null);
        }

        await WritePivotRelationshipsAsync(xml, pivots, pivotIds);

        if (metadata is not null)
        {
            await WriteRelationshipAsync(xml, metadata.Id, DynamicArrayMetadata.Relationship, metadata.Target, null);

            foreach ((string id, string _, string target, string _, string relationship) in metadata.RichParts)
            {
                await WriteRelationshipAsync(xml, id, relationship, target, null);
            }
        }

        foreach ((string id, string type, string target) in extraRelationships)
        {
            await WriteRelationshipAsync(xml, id, type, target, null);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private const string VbaProjectContentType = "application/vnd.ms-office.vbaProject";

    private const string SharedStringsContentType = "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml";

    /// <summary>The macro-enabled workbook types and the plain types they become when the VBA project is removed.</summary>
    private static readonly Dictionary<string, string> MacroEnabledTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        ["application/vnd.ms-excel.sheet.macroEnabled.main+xml"] = Ooxml.WorkbookContentType,
        ["application/vnd.ms-excel.template.macroEnabled.main+xml"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    };

    private static async Task WriteDefaultAsync(XmlWriter xml, string extension, string contentType)
    {
        await xml.WriteStartElementAsync(null, "Default", null);
        await xml.WriteAttributeStringAsync(null, "Extension", null, extension);
        await xml.WriteAttributeStringAsync(null, "ContentType", null, contentType);
        await xml.WriteEndElementAsync();
    }

    private static async Task WritePatchedContentTypesAsync(XmlWriter xml, ZipArchive original, Workbook book, string workbookPath, List<NewSheet> added, string? calcChainPath, bool addStyles, string? stylesPath, DrawingPackage drawings, PivotPackage pivots, ActiveContentRemoval removal, MetadataPart? metadata, HashSet<string> dropped, CancellationToken cancellationToken)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Types", Ooxml.ContentTypesNamespace);
        HashSet<string> defaults = new(StringComparer.OrdinalIgnoreCase);
        string? calcChainPart = null;

        if (calcChainPath is not null)
        {
            calcChainPart = "/" + calcChainPath;
        }

        if (XmlParts.TryFindEntry(original, "[Content_Types].xml", out ZipArchiveEntry? entry) == true)
        {
            await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
            using XmlReader reader = XmlParts.CreateReader(stream);

            while (reader.EOF == false)
            {
                if (reader.NodeType != XmlNodeType.Element || (reader.LocalName != "Default" && reader.LocalName != "Override"))
                {
                    await reader.ReadAsync();

                    continue;
                }

                string? partName = reader.GetAttribute("PartName");
                string contentType = reader.GetAttribute("ContentType") ?? string.Empty;
                bool calcChain = reader.LocalName == "Override" && calcChainPart is not null && string.Equals(partName, calcChainPart, StringComparison.OrdinalIgnoreCase) == true;
                bool macro = book.DropsVba == true && (string.Equals(contentType, VbaProjectContentType, StringComparison.OrdinalIgnoreCase) == true || (partName is not null && Workbook.IsVbaPart(partName) == true));

                // An override for a part that is left out would name a part the package does not have.
                bool removed = reader.LocalName == "Override" && partName is not null && (removal.Keeps(partName.TrimStart('/')) == false || dropped.Contains(partName.TrimStart('/')) == true);

                if (calcChain == true || macro == true || removed == true)
                {
                    await reader.SkipAsync();

                    continue;
                }

                // Without its VBA project the workbook is a plain one, and says so.
                if (book.DropsVba == true && MacroEnabledTypes.TryGetValue(contentType, out string? plain) == true)
                {
                    contentType = plain;
                }

                await xml.WriteStartElementAsync(null, reader.LocalName, null);

                if (reader.LocalName == "Default")
                {
                    string extension = reader.GetAttribute("Extension") ?? string.Empty;
                    defaults.Add(extension);
                    await xml.WriteAttributeStringAsync(null, "Extension", null, extension);
                }
                else
                {
                    await xml.WriteAttributeStringAsync(null, "PartName", null, partName ?? string.Empty);
                }

                await xml.WriteAttributeStringAsync(null, "ContentType", null, contentType);
                await xml.WriteEndElementAsync();
                await reader.SkipAsync();
            }
        }
        else
        {
            // A file without content types (some tools write none) still opens here; written
            // back as it was, Excel could not open it, so the package's own parts are declared.
            await WriteDefaultAsync(xml, "rels", Ooxml.RelationshipsContentType);
            await WriteDefaultAsync(xml, "xml", "application/xml");
            defaults.UnionWith(["rels", "xml"]);
            await WriteOverrideAsync(xml, "/" + workbookPath, Ooxml.WorkbookContentType);

            foreach (Worksheet sheet in book.Sheets.Where(sheet => sheet.Source is not null))
            {
                await WriteOverrideAsync(xml, "/" + sheet.Source!.Path, Ooxml.WorksheetContentType);
            }

            if (addStyles == false && stylesPath is not null)
            {
                await WriteOverrideAsync(xml, "/" + stylesPath, Ooxml.StylesContentType);
            }

            foreach (ZipArchiveEntry part in original.Entries.Where(part => part.Name.Equals("sharedStrings.xml", StringComparison.OrdinalIgnoreCase) == true))
            {
                await WriteOverrideAsync(xml, "/" + part.FullName.Replace('\\', '/'), SharedStringsContentType);
            }
        }

        foreach (NewSheet part in added)
        {
            await WriteOverrideAsync(xml, "/" + part.Path, Ooxml.WorksheetContentType);
        }

        if (addStyles == true && stylesPath is not null)
        {
            await WriteOverrideAsync(xml, "/" + stylesPath, Ooxml.StylesContentType);
        }

        // Older LibreOffice names each relationships part in an override instead, so one that is added here had no type and Excel
        // refused the file.
        if (defaults.Add("rels") == true)
        {
            await WriteDefaultAsync(xml, "rels", Ooxml.RelationshipsContentType);
        }

        // A second Default for an extension makes the package invalid, so only missing ones are added.
        foreach ((string extension, string contentType) in drawings.ImageTypes)
        {
            if (defaults.Contains(extension) == false)
            {
                await WriteDefaultAsync(xml, extension, contentType);
            }
        }

        foreach ((string partName, string contentType) in drawings.Overrides.Concat(pivots.Overrides))
        {
            await WriteOverrideAsync(xml, partName, contentType);
        }

        if (metadata is not null)
        {
            await WriteOverrideAsync(xml, "/" + metadata.Path, DynamicArrayMetadata.ContentType);

            foreach ((string _, string path, string _, string contentType, string _) in metadata.RichParts)
            {
                await WriteOverrideAsync(xml, "/" + path, contentType);
            }
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>The workbook's relationships to the new pivot caches and slicer caches.</summary>
    private static async Task WritePivotRelationshipsAsync(XmlWriter xml, PivotPackage pivots, List<string> pivotIds)
    {
        for (int index = 0; index < pivots.WorkbookRelationships.Count; index++)
        {
            (string type, string target) = pivots.WorkbookRelationships[index];
            await WriteRelationshipAsync(xml, pivotIds[index], type, target, null);
        }
    }

    private static async Task WriteNewWorkbookRelationshipsAsync(XmlWriter xml, List<NewSheet> parts, string stylesId, PivotPackage pivots, List<string> pivotIds, MetadataPart? metadata, bool theme, bool sharedStrings, List<(string Id, string Type, string Target)> extraRelationships)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);

        foreach (NewSheet part in parts)
        {
            await WriteRelationshipAsync(xml, part.RelationshipId, Ooxml.WorksheetRelationship, part.Target, null);
        }

        await WriteRelationshipAsync(xml, stylesId, Ooxml.StylesRelationship, "styles.xml", null);
        await WritePivotRelationshipsAsync(xml, pivots, pivotIds);

        if (metadata is not null)
        {
            await WriteRelationshipAsync(xml, metadata.Id, DynamicArrayMetadata.Relationship, metadata.Target, null);

            foreach ((string id, string _, string target, string _, string relationship) in metadata.RichParts)
            {
                await WriteRelationshipAsync(xml, id, relationship, target, null);
            }
        }

        if (theme == true)
        {
            await WriteRelationshipAsync(xml, "rIdTheme", ThemeXml.Relationship, "theme/theme1.xml", null);
        }

        if (sharedStrings == true)
        {
            await WriteRelationshipAsync(xml, "rIdStrings", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings", "sharedStrings.xml", null);
        }

        foreach ((string id, string type, string target) in extraRelationships)
        {
            await WriteRelationshipAsync(xml, id, type, target, null);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private static async Task WriteNewContentTypesAsync(XmlWriter xml, List<NewSheet> parts, DrawingPackage drawings, PivotPackage pivots, MetadataPart? metadata, bool theme, bool sharedStrings)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Types", Ooxml.ContentTypesNamespace);

        foreach ((string extension, string contentType) in new[] { ("rels", Ooxml.RelationshipsContentType), ("xml", "application/xml") }.Concat(drawings.ImageTypes.Select(pair => (pair.Key, pair.Value))))
        {
            await xml.WriteStartElementAsync(null, "Default", null);
            await xml.WriteAttributeStringAsync(null, "Extension", null, extension);
            await xml.WriteAttributeStringAsync(null, "ContentType", null, contentType);
            await xml.WriteEndElementAsync();
        }

        await WriteOverrideAsync(xml, "/xl/workbook.xml", Ooxml.WorkbookContentType);

        foreach (NewSheet part in parts)
        {
            await WriteOverrideAsync(xml, "/" + part.Path, Ooxml.WorksheetContentType);
        }

        await WriteOverrideAsync(xml, "/xl/styles.xml", Ooxml.StylesContentType);

        if (theme == true)
        {
            await WriteOverrideAsync(xml, "/xl/theme/theme1.xml", ThemeXml.ContentType);
        }

        if (sharedStrings == true)
        {
            await WriteOverrideAsync(xml, "/xl/sharedStrings.xml", SharedStringsContentType);
        }

        foreach ((string partName, string contentType) in drawings.Overrides.Concat(pivots.Overrides))
        {
            await WriteOverrideAsync(xml, partName, contentType);
        }

        if (metadata is not null)
        {
            await WriteOverrideAsync(xml, "/" + metadata.Path, DynamicArrayMetadata.ContentType);

            foreach ((string _, string path, string _, string contentType, string _) in metadata.RichParts)
            {
                await WriteOverrideAsync(xml, "/" + path, contentType);
            }
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private static async Task WriteRootRelationshipsAsync(XmlWriter xml, IReadOnlyList<PropertyWrite> propertyWrites)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);
        await WriteRelationshipAsync(xml, "rId1", Ooxml.OfficeDocumentRelationship, "xl/workbook.xml", null);

        for (int index = 0; index < propertyWrites.Count; index++)
        {
            await WriteRelationshipAsync(xml, "rId" + SheetXml.Text(index + 2), propertyWrites[index].RelationshipType, propertyWrites[index].Path, null);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    /// <summary>A file's package relationships, without those of removed active content, and the new properties parts'.</summary>
    private static async Task WritePatchedRootRelationshipsAsync(XmlWriter xml, ZipArchive original, string workbookPath, IReadOnlySet<string> removedIds, IReadOnlyList<PropertyWrite> propertyWrites, CancellationToken cancellationToken)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);
        (string? _, string? _, HashSet<string> ids, HashSet<string> _) = await ReadWorkbookRelationshipsAsync(original, string.Empty, "_rels/.rels", cancellationToken);

        if (XmlParts.TryFindEntry(original, "_rels/.rels", out ZipArchiveEntry? entry) == true)
        {
            await ActiveContentRemoval.CopyRelationshipsAsync(entry, xml, removedIds, cancellationToken);
        }
        else
        {
            ids.Add("rId1");
            await WriteRelationshipAsync(xml, "rId1", Ooxml.OfficeDocumentRelationship, workbookPath, null);
        }

        foreach (PropertyWrite write in propertyWrites.Where(write => write.IsNew == true))
        {
            await WriteRelationshipAsync(xml, DrawingPackage.NextId(ids), write.RelationshipType, write.Path, null);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private static async Task WriteRelationshipAsync(XmlWriter xml, string id, string type, string target, string? targetMode)
    {
        await xml.WriteStartElementAsync(null, "Relationship", null);
        await xml.WriteAttributeStringAsync(null, "Id", null, id);
        await xml.WriteAttributeStringAsync(null, "Type", null, type);
        await xml.WriteAttributeStringAsync(null, "Target", null, target);

        if (targetMode is not null)
        {
            await xml.WriteAttributeStringAsync(null, "TargetMode", null, targetMode);
        }

        await xml.WriteEndElementAsync();
    }

    private static async Task WriteOverrideAsync(XmlWriter xml, string partName, string contentType)
    {
        await xml.WriteStartElementAsync(null, "Override", null);
        await xml.WriteAttributeStringAsync(null, "PartName", null, partName);
        await xml.WriteAttributeStringAsync(null, "ContentType", null, contentType);
        await xml.WriteEndElementAsync();
    }

    private static async Task WritePartAsync(ZipArchive archive, string path, Func<XmlWriter, Task> write, CancellationToken cancellationToken)
    {
        ZipArchiveEntry entry = archive.CreateEntry(path, CompressionLevel.Optimal);
        await using Stream entryStream = await entry.OpenAsync(cancellationToken);
        await using XmlWriter xml = XmlWriter.Create(entryStream, XlsxWriter.XmlSettings);
        await write(xml);
        await xml.FlushAsync();
    }

    private static int OrderIn(string[] order, string name)
    {
        int index = Array.IndexOf(order, name);

        if (index < 0)
        {
            return order.Length;
        }

        return index;
    }

    private static string Folder(string path)
    {
        int slash = path.LastIndexOf('/');

        if (slash < 0)
        {
            return string.Empty;
        }

        return path[..(slash + 1)];
    }

    private static string RemoveFirst(string text, string part)
    {
        int index = text.IndexOf(part, StringComparison.Ordinal);

        if (index < 0)
        {
            return text;
        }

        StringBuilder builder = new(text.Length);
        builder.Append(text, 0, index).Append(text, index + part.Length, text.Length - index - part.Length);

        return builder.ToString();
    }

    private static string? NullIfEmpty(string value)
    {
        string? result = value;

        if (value.Length == 0)
        {
            result = null;
        }

        return result;
    }

    private sealed record NewSheet(Worksheet Sheet, string Path, string Target, string RelationshipId, int SheetId);
}
