using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Document;

/// <summary>
/// Reads every worksheet of an opened file into the document model. Each cell keeps its
/// original XML, so a cell that is not changed is written back exactly as it was. Cells in a
/// shared formula are the exception: they get their own formula text and are written out
/// explicitly, so that editing the first cell of the group cannot break the others.
/// </summary>
/// <summary>
/// Counts the cells loaded into the document model across all sheets and stops at
/// KalkylLimits.MaxCells, before the cells fill memory rather than after.
/// </summary>
internal sealed class CellBudget(long limit)
{
    private long used;

    public void Take()
    {
        used++;

        if (used > limit)
        {
            throw new InvalidDataException($"The workbook has more than {limit:N0} cells, the limit set in KalkylLimits.MaxCells. If it is a file you trust, open it with larger limits, or read it with XlsxReader, which holds one row at a time.");
        }
    }
}

internal static class DocumentLoader
{
    /// <summary>The theme part the workbook points to, read into Workbook.Theme. A broken one is left as it is and read as none.</summary>
    private static async Task LoadThemeAsync(Workbook book, XlsxReader reader, CancellationToken cancellationToken)
    {
        foreach ((string type, string target) in (await XmlParts.ReadRelationshipsAsync(reader.Archive, Ooxml.RelationshipsPath(reader.WorkbookPath), cancellationToken)).Values)
        {
            string path = Ooxml.ResolveTarget(reader.WorkbookPath, target);

            if (Ooxml.IsRelationship(type, "theme") == false || XmlParts.TryFindEntry(reader.Archive, path, out ZipArchiveEntry? entry) == false)
            {
                continue;
            }

            try
            {
                await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
                using XmlReader xml = XmlParts.CreateReader(stream);
                XElement root = await XElement.LoadAsync(xml, LoadOptions.None, cancellationToken);
                book.LoadTheme(ThemeXml.Read(root), path);
            }
            catch (XmlException)
            {
                // The part is copied as it is.
            }
            catch (ArgumentException)
            {
                // A colour or a font name no theme can have: the part is copied as it is.
            }

            return;
        }
    }

    public static async Task<Result> LoadAsync(Workbook book, XlsxReader reader, CancellationToken cancellationToken)
    {
        CellBudget budget = new(book.Limits.MaxCells);

        try
        {
            (HashSet<int> dynamic, bool hasPart) = await DynamicArrayMetadata.ReadAsync(reader.Archive, reader.WorkbookPath, cancellationToken);
            book.DynamicArrayIndexes = dynamic;
            book.HasSheetMetadata = hasPart;
        }
        catch (XmlException)
        {
            // A broken metadata part: the dynamic arrays read as older array formulas, and the
            // part is copied as it is, so nothing marks new ones.
            book.HasSheetMetadata = true;
        }

        if (book.HasSheetMetadata == true)
        {
            book.FilePictures = await FileCellPictures.ReadAsync(reader.Archive, reader.WorkbookPath, cancellationToken);
        }

        await LoadThemeAsync(book, reader, cancellationToken);

        try
        {
            (DocumentProperties properties, PropertyParts propertyParts) = await DocumentPropertiesXml.ReadAsync(reader.Archive, cancellationToken);
            book.LoadProperties(properties, propertyParts);
        }
        catch (InvalidDataException exception)
        {
            return Result.Invalid(KalkylError.Describe(exception));
        }

        foreach (SheetPart part in reader.SheetParts)
        {
            if (XmlParts.TryFindEntry(reader.Archive, part.Path, out ZipArchiveEntry? entry) == false)
            {
                return Result.Invalid($"The file is damaged: the sheet '{part.Info.Name}' points to '{part.Path}', which is not in the file.");
            }

            try
            {
                Worksheet sheet = await LoadSheetAsync(book, part, entry, reader, budget, cancellationToken);
                book.AddLoadedSheet(sheet);
            }
            catch (XmlException exception)
            {
                return Result.Invalid($"The file is damaged: the sheet '{part.Info.Name}' has broken XML ({exception.Message}).");
            }
            catch (InvalidDataException exception)
            {
                return Result.Invalid(KalkylError.Describe(exception));
            }
        }

        try
        {
            await LoadNamesAsync(book, reader, cancellationToken);
        }
        catch (XmlException exception)
        {
            return Result.Invalid($"The file is damaged: the workbook part has broken XML ({exception.Message}).");
        }

        try
        {
            book.Pivots.Loaded = await PivotReader.LoadAsync(book, reader, cancellationToken);
            book.TableList.RememberHeadings();
        }
        catch (XmlException)
        {
            // A broken .rels or workbook part: the file opens without the list of its pivot
            // tables, as it did before the package read them, and the parts are kept as they are.
            book.Pivots.Loaded = new LoadedPivots();
        }
        catch (InvalidDataException exception)
        {
            return Result.Invalid(KalkylError.Describe(exception));
        }

        try
        {
            await CheckWellFormedAsync(reader.Archive, "[Content_Types].xml", cancellationToken);
        }
        catch (XmlException exception)
        {
            return Result.Invalid($"The file is damaged: [Content_Types].xml has broken XML ({exception.Message}).");
        }

        // Loading is not a change; the formula engine starts from a clean slate.
        book.ChangedCells.Clear();
        book.EverythingChanged = false;

        return Result.Success();
    }

    /// <summary>
    /// Reads a part through once without keeping anything. The model does not need the content
    /// types, but saving rewrites them, and a broken part has to be reported when the file is
    /// opened rather than thrown when it is saved.
    /// </summary>
    private static async Task CheckWellFormedAsync(ZipArchive archive, string path, CancellationToken cancellationToken)
    {
        if (XmlParts.TryFindEntry(archive, path, out ZipArchiveEntry? entry) == false)
        {
            return;
        }

        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader xml = XmlParts.CreateReader(stream);
        bool more = await xml.ReadAsync();

        while (more == true)
        {
            more = await xml.ReadAsync();
        }
    }

    /// <summary>The defined names, which the formula engine resolves. The file keeps its own copy, which is saved as it was.</summary>
    private static async Task LoadNamesAsync(Workbook book, XlsxReader reader, CancellationToken cancellationToken)
    {
        if (XmlParts.TryFindEntry(reader.Archive, reader.WorkbookPath, out ZipArchiveEntry? entry) == false)
        {
            return;
        }

        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader xml = XmlParts.CreateReader(stream);

        // Only the names in <definedNames>, the element the saver copies them from (see ReadWorkbookAsync).
        string section = string.Empty;
        int sections = 0;

        while (xml.EOF == false)
        {
            if (xml.NodeType == XmlNodeType.Element && xml.Depth == 1)
            {
                section = xml.LocalName;

                if (section == "definedNames")
                {
                    sections++;
                }

                // A damaged file can have the list twice; the saver writes the first one.
                if (sections > 1)
                {
                    return;
                }
            }

            if (section != "definedNames" || xml.Depth != 2 || XmlParts.IsElement(xml, "definedName") == false)
            {
                await xml.ReadAsync();

                continue;
            }

            string? name = xml.GetAttribute("name");
            int scope = -1;

            if (int.TryParse(xml.GetAttribute("localSheetId"), NumberStyles.None, CultureInfo.InvariantCulture, out int sheetIndex) == true)
            {
                scope = ScopeOf(reader, sheetIndex);
            }

            string formula = await xml.ReadElementContentAsStringAsync();

            // The name of a sheet that is not there is not a name of the workbook, and is left out when it is saved.
            if (sheetIndex >= reader.DeclaredSheets.Count || (scope == -2 && reader.DeclaredSheets[sheetIndex].Kind.Length == 0))
            {
                continue;
            }

            if (name is not null && formula.Length > 0)
            {
                book.DefinedNames.Add(new Formulas.DefinedName(name, scope, formula));
            }
        }
    }

    /// <summary>
    /// The worksheet a name belongs to. localSheetId counts every sheet in the sheet list, macro
    /// and chart sheets too, and the model only holds the worksheets. A name of another kind of
    /// sheet gets -2, which no formula looks up.
    /// </summary>
    private static int ScopeOf(XlsxReader reader, int localSheetId)
    {
        if (localSheetId >= reader.DeclaredSheets.Count)
        {
            return localSheetId;
        }

        int worksheet = reader.DeclaredSheets[localSheetId].WorksheetIndex;

        if (worksheet < 0)
        {
            return -2;
        }

        return worksheet;
    }

    /// <summary>The vm attribute of a cell's XML.</summary>
    private static bool TryValueMetadata(string raw, out int vm)
    {
        vm = 0;
        int start = raw.IndexOf(" vm=\"", StringComparison.Ordinal);
        int end = raw.IndexOf('>');

        if (start < 0 || (end >= 0 && start > end))
        {
            return false;
        }

        int close = raw.IndexOf('"', start + 5);

        return close > start + 5 && int.TryParse(raw.AsSpan(start + 5, close - start - 5), NumberStyles.None, CultureInfo.InvariantCulture, out vm) == true;
    }

    private static async Task<Worksheet> LoadSheetAsync(Workbook book, SheetPart part, ZipArchiveEntry entry, XlsxReader reader, CellBudget budget, CancellationToken cancellationToken)
    {
        await using Stream stream = await XmlParts.OpenEntryAsync(entry, cancellationToken);
        using XmlReader xml = XmlParts.CreateReader(stream);
        await xml.MoveToContentAsync();
        string sheetNamespace = xml.NamespaceURI;
        XmlNamespaceManager namespaces = new(new NameTable());

        if (xml.MoveToFirstAttribute() == true)
        {
            do
            {
                if (string.Equals(xml.Prefix, "xmlns", StringComparison.Ordinal) == true)
                {
                    namespaces.AddNamespace(xml.LocalName, xml.Value);
                }
                else if (string.Equals(xml.LocalName, "xmlns", StringComparison.Ordinal) == true && xml.Prefix.Length == 0)
                {
                    namespaces.AddNamespace(string.Empty, xml.Value);
                }
            }
            while (xml.MoveToNextAttribute() == true);

            xml.MoveToElement();
        }

        List<ColumnRange> columns = [];
        bool rowsRead = false;
        HashSet<string> elements = new(StringComparer.Ordinal);
        List<CellRange> merges = [];
        int frozenRows = 0;
        int frozenColumns = 0;
        bool autoFilter = false;
        CellRange? filterRange = null;
        bool tabSelected = false;
        SheetView view = SheetView.Default;
        string? tabColor = null;
        bool summaryBelow = true;
        (double X, double Y) split = (0, 0);
        List<(int Row, int Column, CellEntry Entry)> cells = [];
        List<(int Row, IReadOnlyList<(string, string, string, string)> Attributes)> rowAttributes = [];
        CellContext context = new(reader.SharedStrings, reader.Styles, reader.Uses1904Dates, part.Info.Name) { DynamicArrayMetadata = book.DynamicArrayIndexes, RichStrings = reader.RichStrings, Pictures = book.FilePictures?.Pictures ?? [] };

        XmlParserContext fragmentContext = new(null, namespaces, null, XmlSpace.None);
        await xml.ReadAsync();

        while (xml.EOF == false && XmlParts.IsEnd(xml, 0) == false)
        {
            if (xml.NodeType != XmlNodeType.Element || xml.Depth != 1)
            {
                await xml.ReadAsync();

                continue;
            }

            elements.Add(xml.LocalName);

            switch (xml.LocalName)
            {
                case "cols":
                    columns = ReadColumns((XElement)await XNode.ReadFromAsync(xml, cancellationToken), book.Styles);

                    break;

                case "sheetPr":
                    XElement properties = (XElement)await XNode.ReadFromAsync(xml, cancellationToken);

                    if (TryReadTabColor(properties, out string? rgb) == true)
                    {
                        tabColor = rgb;
                    }

                    summaryBelow = properties.Elements().FirstOrDefault(element => element.Name.LocalName == "outlinePr")?.Attribute("summaryBelow")?.Value is not ("0" or "false");

                    break;

                case "sheetViews":
                    XElement views = (XElement)await XNode.ReadFromAsync(xml, cancellationToken);
                    (frozenRows, frozenColumns, tabSelected) = ReadPanes(views);
                    view = ReadView(views);
                    split = ReadSplit(views);

                    break;

                case "mergeCells":
                    foreach (XElement merge in ((XElement)await XNode.ReadFromAsync(xml, cancellationToken)).Elements().Where(element => element.Name.LocalName == "mergeCell"))
                    {
                        if (CellRange.TryParse((string?)merge.Attribute("ref"), out CellRange merged) == true)
                        {
                            merges.Add(merged);
                        }
                    }

                    break;

                case "autoFilter":
                    autoFilter = true;

                    if (CellRange.TryParse(xml.GetAttribute("ref")?.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange filtered) == true)
                    {
                        filterRange = filtered;
                    }

                    await xml.SkipAsync();

                    break;

                case "sheetData" when rowsRead == false:
                    rowsRead = true;
                    await ReadSheetDataAsync(xml, context, fragmentContext, cells, rowAttributes, budget, cancellationToken);

                    break;

                default:
                    await xml.SkipAsync();

                    break;
            }
        }

        SheetSource source = new(part.Path, part.RelationshipId, part.SheetId, sheetNamespace, columns, frozenRows, frozenColumns, autoFilter, part.Info.Visibility, tabSelected)
        {
            Elements = elements,
            View = view with { TabColor = tabColor },
            SummaryBelow = summaryBelow,
            FilterRange = filterRange,
            Split = split,
        };

        Worksheet sheet = new(book, part.Info.Name, part.Info.Index, source);

        foreach (CellRange merged in merges)
        {
            sheet.Merges.Load(merged);
        }

        foreach ((int row, IReadOnlyList<(string, string, string, string)> attributes) in rowAttributes)
        {
            sheet.GetRow(row).Attributes = attributes;
        }

        foreach ((int row, int column, CellEntry cellEntry) in cells)
        {
            sheet.Load(row, column, cellEntry);
        }

        // The cells a dynamic array spilled into hold its values; they belong to it until it is
        // calculated again, and a value typed into one of them makes it #SPILL!.
        foreach ((int row, int column, string range) in context.DynamicArrays)
        {
            sheet.SetArrayFormula(row, column, true);

            if (CellRange.TryParse(range, out CellRange spill) == true && spill.First.Row == row && spill.First.Column == column && (spill.RowCount > 1 || spill.Last.Column > column))
            {
                sheet.LoadSpill(row, column, spill.Last.Row, spill.Last.Column);
            }
        }

        return sheet;
    }

    private static async Task ReadSheetDataAsync(
        XmlReader xml,
        CellContext context,
        XmlParserContext fragmentContext,
        List<(int Row, int Column, CellEntry Entry)> cells,
        List<(int Row, IReadOnlyList<(string, string, string, string)> Attributes)> rowAttributes,
        CellBudget budget,
        CancellationToken cancellationToken)
    {
        if (xml.IsEmptyElement == true)
        {
            xml.Read();

            return;
        }

        int depth = xml.Depth;
        int previousRow = -1;
        XmlReaderSettings fragmentSettings = XmlParts.Settings.Clone();
        fragmentSettings.ConformanceLevel = ConformanceLevel.Fragment;
        fragmentSettings.Async = false;

        // One writer for the sheet copies each cell's XML into one buffer. ReadOuterXml made a
        // new writer and string writer for every cell, which with the reader for the fragment
        // came to 67 kB of allocations per cell: 6.7 GB to open 100 000 formulas.
        StringBuilder rawText = new();
        using StringWriter rawWriter = new(rawText, CultureInfo.InvariantCulture);
        XmlWriterSettings rawSettings = new() { ConformanceLevel = ConformanceLevel.Fragment, NewLineHandling = NewLineHandling.None };

        // The cells are read with the synchronous methods. The workbook's bytes are in memory
        // (OpenAsync reads the whole file first), so a read never waits for I/O, and an await for
        // every node of every cell was a third of the time it took to open a large sheet.
        using XmlWriter copier = XmlWriter.Create(rawWriter, rawSettings);
        xml.Read();

        while (XmlParts.IsEnd(xml, depth) == false)
        {
            if (XmlParts.IsElement(xml, "row") == false)
            {
                xml.Read();

                continue;
            }

            cancellationToken.ThrowIfCancellationRequested();
            int rowIndex = CellXml.RowIndex(xml, previousRow, context);

            previousRow = rowIndex;
            rowAttributes.Add((rowIndex, ReadRowAttributes(xml, context.Styles)));

            if (xml.IsEmptyElement == true)
            {
                xml.Read();

                continue;
            }

            int rowDepth = xml.Depth;
            int previousColumn = -1;
            xml.Read();

            while (XmlParts.IsEnd(xml, rowDepth) == false)
            {
                if (XmlParts.IsElement(xml, "c") == false)
                {
                    xml.Read();

                    continue;
                }

                string? reference = xml.GetAttribute("r");
                rawText.Clear();
                copier.WriteNode(xml, true);
                copier.Flush();
                string raw = rawText.ToString();

                if (CellXml.TryParseSimple(raw, rowIndex, previousColumn, context, out ParsedCell parsed) == false)
                {
                    using XmlReader fragment = XmlParts.CreateReader(new StringReader(raw), fragmentSettings, fragmentContext);
                    await fragment.MoveToContentAsync();
                    parsed = await CellXml.ReadCellAsync(fragment, rowIndex, previousColumn, context);
                }

                previousColumn = parsed.Column;
                string? kept = raw;

                // A cell may leave out its address, or have a damaged one, and is then the one after the cell before it in the
                // file. That cell may be gone or another one when the sheet is saved, so the address is written out.
                if (CellAddress.TryParse(reference, out CellAddress written) == false || written.Row != rowIndex || written.Column != parsed.Column)
                {
                    kept = WithAddress(raw, new CellAddress(rowIndex, parsed.Column));
                }

                int styleIndex = parsed.StyleIndex;

                // A format that is not in the file (a damaged one) would become the first one added to it.
                if (styleIndex > 0 && styleIndex >= context.Styles.CellFormatCount)
                {
                    styleIndex = 0;
                    kept = null;
                }

                if (parsed.SharedFormula == true)
                {
                    kept = null;
                }

                Cell cell = parsed.Cell;

                // A picture the file placed in the cell: the cell shows it, and is written back as it was while unchanged.
                if (context.Pictures.Count > 0 && cell.Formula is null && cell.Value.TryGetError(out string? code) == true && code == "#VALUE!" && TryValueMetadata(raw, out int vm) == true && context.Pictures.TryGetValue(vm, out Picture? picture) == true)
                {
                    cell = Cell.FromPicture(picture).WithStyle(cell.Style);
                }

                budget.Take();
                cells.Add((rowIndex, parsed.Column, new CellEntry(cell, kept, styleIndex, true)));
            }

            xml.Read();
        }

        xml.Read();
    }

    /// <summary>A cell's XML, as the sheet's copier wrote it, with this address in place of the one it has or lacks.</summary>
    private static string WithAddress(string raw, CellAddress address)
    {
        // The writer escapes > and " in attributes, so the first > ends the tag, and r=" after a space is the attribute.
        int end = raw.IndexOf('>', StringComparison.Ordinal);
        int at = raw.IndexOf(" r=\"", 0, end, StringComparison.Ordinal);

        if (at >= 0)
        {
            int close = raw.IndexOf('"', at + 4);
            raw = raw.Remove(at, close + 1 - at);
        }

        int name = raw.AsSpan().IndexOfAny(" />");

        return raw.Insert(name, " r=\"" + address + "\"");
    }

    /// <summary>The row's attributes except r (rewritten) and spans (only a hint, and it may no longer be right).</summary>
    private static List<(string, string, string, string)> ReadRowAttributes(XmlReader xml, StyleTable styles)
    {
        List<(string, string, string, string)> attributes = [];

        if (xml.MoveToFirstAttribute() == true)
        {
            do
            {
                bool isDeclaration = string.Equals(xml.Prefix, "xmlns", StringComparison.Ordinal) == true || (xml.Prefix.Length == 0 && string.Equals(xml.LocalName, "xmlns", StringComparison.Ordinal) == true);

                if (isDeclaration == false && (xml.Prefix.Length > 0 || (xml.LocalName != "r" && xml.LocalName != "spans" && (xml.LocalName != "s" || styles.Has(xml.Value) == true))))
                {
                    attributes.Add((xml.Prefix, xml.LocalName, xml.NamespaceURI, xml.Value));
                }
            }
            while (xml.MoveToNextAttribute() == true);

            xml.MoveToElement();
        }

        return attributes;
    }

    private static List<ColumnRange> ReadColumns(XElement cols, StyleTable styles)
    {
        List<ColumnRange> columns = [];

        foreach (XElement col in cols.Elements().Where(element => element.Name.LocalName == "col"))
        {
            if (int.TryParse((string?)col.Attribute("min"), NumberStyles.None, CultureInfo.InvariantCulture, out int min) == false
                || int.TryParse((string?)col.Attribute("max"), NumberStyles.None, CultureInfo.InvariantCulture, out int max) == false
                || min < 1 || max < min)
            {
                continue;
            }

            double? width = null;

            if (double.TryParse((string?)col.Attribute("width"), NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) == true)
            {
                width = parsed;
            }

            List<KeyValuePair<string, string>> others = col.Attributes()
                .Where(attribute => attribute.IsNamespaceDeclaration == false && attribute.Name.LocalName is not ("min" or "max" or "width" or "customWidth"))
                .Where(attribute => attribute.Name.LocalName != "style" || styles.Has(attribute.Value) == true)
                .Select(attribute => new KeyValuePair<string, string>(attribute.Name.LocalName, attribute.Value))
                .ToList();

            columns.Add(new ColumnRange(min - 1, Math.Min(max, CellAddress.MaxColumns) - 1, width, others));
        }

        return columns;
    }

    /// <summary>
    /// The first view's settings. Values the model cannot hold (a zoom outside 10 to 400, an
    /// active cell that is not an address) are read as the default.
    /// </summary>
    /// <summary>A split of the window that is not frozen (a pane with no state or state="split"): its distances in twips, 0 and 0 for none.</summary>
    private static (double X, double Y) ReadSplit(XElement views)
    {
        XElement? pane = views.Elements().FirstOrDefault(element => element.Name.LocalName == "sheetView")?.Elements().FirstOrDefault(element => element.Name.LocalName == "pane");

        if (pane is null || ((string?)pane.Attribute("state") ?? "split") != "split")
        {
            return (0, 0);
        }

        double.TryParse((string?)pane.Attribute("xSplit"), NumberStyles.Float, CultureInfo.InvariantCulture, out double across);
        double.TryParse((string?)pane.Attribute("ySplit"), NumberStyles.Float, CultureInfo.InvariantCulture, out double down);

        return (Math.Max(across, 0), Math.Max(down, 0));
    }

    private static SheetView ReadView(XElement views)
    {
        XElement? element = views.Elements().FirstOrDefault(candidate => candidate.Name.LocalName == "sheetView");

        if (element is null)
        {
            return SheetView.Default;
        }

        int zoom = 100;

        if (int.TryParse((string?)element.Attribute("zoomScale"), NumberStyles.None, CultureInfo.InvariantCulture, out int scale) == true && scale >= 10 && scale <= 400)
        {
            zoom = scale;
        }

        CellAddress? active = null;
        XElement? selection = element.Elements().LastOrDefault(candidate => candidate.Name.LocalName == "selection");

        if (selection is not null && CellAddress.TryParse((string?)selection.Attribute("activeCell") ?? string.Empty, out CellAddress cell) == true)
        {
            active = cell;
        }

        return new SheetView
        {
            ShowGridLines = IsOff((string?)element.Attribute("showGridLines")) == false,
            ShowHeaders = IsOff((string?)element.Attribute("showRowColHeaders")) == false,
            RightToLeft = (string?)element.Attribute("rightToLeft") is "1" or "true",
            Zoom = zoom,
            ActiveCell = active,
        };
    }

    private static bool IsOff(string? value)
    {
        return value is "0" or "false";
    }

    /// <summary>The tab's colour when sheetPr gives it as RGB; a theme or indexed colour reads as none and is kept in the file.</summary>
    private static bool TryReadTabColor(XElement properties, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out string? tabColor)
    {
        tabColor = null;
        XElement? color = properties.Elements().FirstOrDefault(candidate => candidate.Name.LocalName == "tabColor");
        string? rgb = (string?)color?.Attribute("rgb");

        if (rgb is null || (rgb.Length != 8 && rgb.Length != 6) || int.TryParse(rgb, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out _) == false)
        {
            return false;
        }

        tabColor = "#" + rgb[^6..].ToUpperInvariant();

        return true;
    }

    private static (int Rows, int Columns, bool Selected) ReadPanes(XElement views)
    {
        XElement? view = views.Elements().FirstOrDefault(element => element.Name.LocalName == "sheetView");

        if (view is null)
        {
            return (0, 0, false);
        }

        bool selected = (string?)view.Attribute("tabSelected") is "1" or "true";
        XElement? pane = view.Elements().FirstOrDefault(element => element.Name.LocalName == "pane");

        if (pane is null || ((string?)pane.Attribute("state") is "frozen" or "frozenSplit") == false)
        {
            return (0, 0, selected);
        }

        double.TryParse((string?)pane.Attribute("xSplit"), NumberStyles.Float, CultureInfo.InvariantCulture, out double columns);
        double.TryParse((string?)pane.Attribute("ySplit"), NumberStyles.Float, CultureInfo.InvariantCulture, out double rows);

        // Panes frozen beyond the sheet, in a damaged file, freeze nothing.
        if ((rows < CellAddress.MaxRows) == false)
        {
            rows = 0;
        }

        if ((columns < CellAddress.MaxColumns) == false)
        {
            columns = 0;
        }

        return ((int)rows, (int)columns, selected);
    }
}
