using System.Buffers;
using System.Globalization;
using System.IO.Compression;
using Avig.OpenXml.Encryption;
using System.Text;
using System.Xml;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Writing;

namespace Avig.Kalkyl;

/// <summary>
/// Writes an .xlsx file from the top down: add a sheet, write its rows, add the next sheet.
/// Memory use stays flat however many rows are written. Complete the workbook with
/// <see cref="CompleteAsync"/>, or dispose it, which completes it.
/// </summary>
/// <example>
/// <code>
/// await using XlsxWriter writer = await XlsxWriter.CreateAsync(stream);
/// Result&lt;SheetWriter&gt; added = await writer.AddSheetAsync("Customers");
///
/// if (added.IsSuccess(out SheetWriter? sheet))
/// {
///     sheet.FreezePanes(1);
///     await sheet.WriteRowAsync([Cell.Of("Name").Bold(), Cell.Of("Amount").Bold()]);
///     await sheet.WriteRowAsync(["Ada", 42.5]);
/// }
/// </code>
/// </example>
public sealed class XlsxWriter : IAsyncDisposable
{
    internal static readonly XmlWriterSettings XmlSettings = new()
    {
        Async = true,
        Encoding = new UTF8Encoding(false),
        Indent = false,
        CloseOutput = false,

        // The default, Replace, writes every \n in a cell as Environment.NewLine: "a\nb" became
        // "a\r\nb" on Windows, and ClosedXML read it back that way. Entitize leaves text as it
        // is and writes line breaks in attributes as references, which a reader cannot fold away.
        NewLineHandling = NewLineHandling.Entitize,
    };

    private static readonly SearchValues<char> ForbiddenNameCharacters = SearchValues.Create(":\\/?*[]");

    private const string SharedStringsRelationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings";

    private readonly Stream stream;
    private readonly bool leaveOpen;
    private readonly ZipArchive archive;
    private readonly StyleRegistry styles = new();
    private readonly SharedStringTable strings = new();
    private readonly CellPictureTable cellPictures = new();
    private readonly Formulas.ArrayFormulaCheck arrayFormulas = Formulas.ArrayFormulaCheck.ForStream(CancellationToken.None);

    /// <summary>Whether the file gets a metadata part: for pictures in cells or for dynamic array formulas.</summary>
    private bool HasMetadata => cellPictures.Count > 0 || sheets.Exists(sheet => sheet.HasArrayFormulas == true) == true;
    private List<(string Path, string ContentType, string Relationship)> richParts = [];
    private readonly List<SheetWriter> sheets = [];
    private readonly DrawingPackage drawings;
    private bool completed;

    /// <summary>Set while parts are finished and written; still set afterwards when that failed or was cancelled.</summary>
    private bool finishing;
    private readonly SortedSet<string> authors = new(StringComparer.Ordinal);

    private IReadOnlyList<PropertyWrite> propertyWrites = [];

    private XlsxWriter(Stream stream, bool leaveOpen, ZipArchive archive, DeferredStream deferred)
    {
        this.deferred = deferred;
        this.stream = stream;
        this.leaveOpen = leaveOpen;
        this.archive = archive;
        drawings = new DrawingPackage(archive, []);
    }

    /// <summary>The sheets added so far, in order.</summary>
    public IReadOnlyList<SheetWriter> Sheets => sheets;

    /// <summary>
    /// The workbook's properties: title, author, company, dates and custom properties, as File, Info shows them.
    /// Can be set until <see cref="CompleteAsync"/>; empty properties are not written.
    /// </summary>
    public DocumentProperties Properties { get; } = new();

    /// <summary>Protects the workbook's structure, as Review, Protect Workbook does; null for none. Can be set until <see cref="CompleteAsync"/>.</summary>
    public WorkbookProtection? Protection { get; set; }

    /// <summary>
    /// Whether text goes into the shared strings, as Excel writes it: each text once, so a column of
    /// repeated values makes a smaller file. True by default. The table is kept in memory until the
    /// file is finished, up to a million texts or 50 million characters; text after that goes into
    /// the cells. False puts all text into the cells (inline strings). Set it before the first sheet.
    /// </summary>
    public bool SharedStrings
    {
        get => sharedStrings;
        set
        {
            if (sheets.Count > 0)
            {
                throw new InvalidOperationException("SharedStrings is set before the first sheet is added.");
            }

            sharedStrings = value;
        }
    }

    private bool sharedStrings = true;

    private readonly DeferredStream deferred;
    private string? password;

    /// <summary>
    /// The password the file is encrypted with, as Excel 365 encrypts it (AES-256, SHA-512); null for
    /// none. Excel asks for it when the file is opened. The package is then kept in memory until
    /// <see cref="CompleteAsync"/>, which encrypts it as a whole. Set it before the first sheet.
    /// </summary>
    public string? Password
    {
        get => password;
        set
        {
            if (sheets.Count > 0)
            {
                throw new InvalidOperationException("Password is set before the first sheet is added.");
            }

            if (value is not null && (value.Length == 0 || value.Length > 255))
            {
                throw new ArgumentException("A password holds 1 to 255 characters.", nameof(value));
            }

            password = value;
        }
    }

    /// <summary>Creates a file, replacing one that already exists.</summary>
    /// <param name="path">Where to write the file.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>
    /// The writer, or NotFound when the folder does not exist, Forbidden when the file may not be
    /// written, and Conflict when another program has it open.
    /// </returns>
    public static async Task<Result<XlsxWriter>> CreateAsync(string path, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        FileStream file;

        try
        {
            file = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None, 65_536, FileOptions.Asynchronous);
        }
        catch (DirectoryNotFoundException)
        {
            return Result<XlsxWriter>.NotFound($"The folder for '{path}' does not exist.");
        }
        catch (UnauthorizedAccessException)
        {
            return Result<XlsxWriter>.Forbidden($"'{path}' may not be written.");
        }
        catch (IOException exception)
        {
            return Result<XlsxWriter>.Conflict($"'{path}' could not be created: {exception.Message}");
        }

        return await CreateAsync(file, false, cancellationToken);
    }

    /// <summary>Writes to a stream. The stream must be writable; it does not need to be seekable.</summary>
    /// <param name="output">The stream.</param>
    /// <param name="leaveOpen">Leave the stream open when the writer is disposed.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>The writer.</returns>
    public static async Task<XlsxWriter> CreateAsync(Stream output, bool leaveOpen = false, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(output);

        if (output.CanWrite == false)
        {
            throw new ArgumentException("The stream is not writable.", nameof(output));
        }

        DeferredStream deferred = new(output);
        ZipArchive archive = await ZipArchive.CreateAsync(deferred, ZipArchiveMode.Create, true, null, cancellationToken);

        return new XlsxWriter(output, leaveOpen, archive, deferred);
    }

    /// <summary>Adds a sheet and finishes the one before it.</summary>
    /// <param name="name">
    /// The name shown on the tab: 1 to 31 characters, none of <c>: \ / ? * [ ]</c>, not starting
    /// or ending with an apostrophe, and different from the other sheets regardless of case.
    /// </param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>The sheet, or Invalid for a name Excel would refuse.</returns>
    public async Task<Result<SheetWriter>> AddSheetAsync(string name, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(name);
        ThrowIfCompleted();
        Result validation = ValidateName(name);

        if (validation.IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result<SheetWriter>.Failure(error, status);
        }

        if (sheets.Exists(existing => string.Equals(existing.Name, name, StringComparison.OrdinalIgnoreCase) == true))
        {
            return Result<SheetWriter>.Conflict($"A sheet named '{name}' already exists. Excel compares sheet names without regard to case.");
        }

        ThrowIfAbandoned();
        cancellationToken.ThrowIfCancellationRequested();
        finishing = true;
        await FinishCurrentAsync(cancellationToken);
        SheetWriter sheet = await AddSheetCoreAsync(name, cancellationToken);
        finishing = false;

        return sheet;
    }

    /// <summary>Whether a write failed or was cancelled in the middle of a part, so that the file cannot be finished.</summary>
    private bool Abandoned => finishing == true || deferred.Broken == true;

    private void ThrowIfAbandoned()
    {
        if (Abandoned == true)
        {
            throw new InvalidOperationException("The workbook cannot be finished: writing it failed or was cancelled before.");
        }
    }

    /// <summary>Finishes the last sheet and writes the workbook parts. The writer cannot be used afterwards.</summary>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>A task that completes when the file is written.</returns>
    public async Task CompleteAsync(CancellationToken cancellationToken = default)
    {
        if (completed == true)
        {
            return;
        }

        ThrowIfAbandoned();
        cancellationToken.ThrowIfCancellationRequested();
        finishing = true;
        await FinishCurrentAsync(cancellationToken);

        if (sheets.Count == 0)
        {
            // Excel does not open a workbook without sheets.
            SheetWriter empty = await AddSheetCoreAsync("Sheet1", cancellationToken);
            await empty.FinishAsync(cancellationToken);
        }

        if (authors.Count > 0)
        {
            await WritePartAsync("xl/persons/person.xml", xml => ThreadedCommentsXml.Persons(null, authors).WriteToAsync(xml, cancellationToken), cancellationToken);
            drawings.Overrides.Add(("/xl/persons/person.xml", ThreadedCommentsXml.PersonContentType));
        }

        // The pictures in cells first: the workbook's relationships name their parts.
        if (HasMetadata == true)
        {
            await WritePartAsync("xl/metadata.xml", xml => DynamicArrayMetadata.WriteAsync(xml, sheets.Exists(sheet => sheet.HasArrayFormulas == true), cellPictures.Count), cancellationToken);
        }

        if (cellPictures.Count > 0)
        {
            richParts = await cellPictures.WriteAsync((path, write) => WritePartAsync(path, write, cancellationToken), (path, content) => drawings.WriteTextAsync(path, content, cancellationToken), picture => drawings.WriteImageAsync(picture, cancellationToken), "xl/");
        }

        // Checkboxes in cells point at entry 0 of the feature property bags.
        if (styles.UsesCheckbox == true)
        {
            await drawings.WriteTextAsync("xl/" + FeaturePropertyBags.DefaultTarget, FeaturePropertyBags.NewPart, cancellationToken);
        }

        await WritePartAsync("xl/workbook.xml", WriteWorkbookAsync, cancellationToken);
        await WritePartAsync("xl/_rels/workbook.xml.rels", WriteWorkbookRelationshipsAsync, cancellationToken);
        await WritePartAsync("xl/styles.xml", styles.WriteAsync, cancellationToken);

        if (strings.HasStrings == true)
        {
            await WritePartAsync("xl/sharedStrings.xml", strings.WriteAsync, cancellationToken);
        }

        propertyWrites = DocumentPropertiesXml.Plan(Properties, new DocumentProperties(), PropertyParts.None, path => false);

        foreach (PropertyWrite write in propertyWrites)
        {
            await WritePartAsync(write.Path, xml => DocumentPropertiesXml.WriteAsync(xml, write.Root, cancellationToken), cancellationToken);
            drawings.Overrides.Add(("/" + write.Path, write.ContentType));
        }

        await WritePartAsync("[Content_Types].xml", WriteContentTypesAsync, cancellationToken);
        await WritePartAsync("_rels/.rels", WriteRootRelationshipsAsync, cancellationToken);
        await archive.DisposeAsync();

        if (password is not null)
        {
            await stream.WriteAsync(PackageEncryption.Encrypt(deferred.Kept, password), cancellationToken);
        }

        await deferred.DisposeAsync();

        completed = true;
        finishing = false;

        if (leaveOpen == false)
        {
            await stream.DisposeAsync();
        }
    }

    /// <summary>
    /// Completes the workbook if that has not been done. After a write that failed or was cancelled the file cannot be
    /// completed: it is closed as it is, unfinished, and the exception of that write is the one the caller sees.
    /// </summary>
    /// <returns>A task that completes when the file is written and closed.</returns>
    public async ValueTask DisposeAsync()
    {
        if (completed == true || Abandoned == false)
        {
            await CompleteAsync(CancellationToken.None);

            return;
        }

        completed = true;
        await deferred.DisposeAsync();

        if (leaveOpen == false)
        {
            await stream.DisposeAsync();
        }
    }

    /// <summary>Whether Excel accepts a sheet name. Shared with the document model.</summary>
    internal static Result ValidateName(string name)
    {
        if (name.Length == 0 || name.Length > 31)
        {
            return Result.Invalid($"The sheet name '{name}' must be 1 to 31 characters long.");
        }

        if (name.AsSpan().IndexOfAny(ForbiddenNameCharacters) >= 0)
        {
            return Result.Invalid($"The sheet name '{name}' contains one of : \\ / ? * [ ], which Excel does not allow.");
        }

        if (name.StartsWith('\'') == true || name.EndsWith('\'') == true)
        {
            return Result.Invalid($"The sheet name '{name}' starts or ends with an apostrophe, which Excel does not allow.");
        }

        if (string.Equals(name, "History", StringComparison.OrdinalIgnoreCase) == true)
        {
            return Result.Invalid("'History' is reserved by Excel and cannot be a sheet name.");
        }

        return Result.Success();
    }

    private async Task<SheetWriter> AddSheetCoreAsync(string name, CancellationToken cancellationToken)
    {
        deferred.Decide(password is not null);
        int index = sheets.Count;
        ZipArchiveEntry entry = archive.CreateEntry(SheetPath(index), CompressionLevel.Optimal);
        Stream entryStream = await entry.OpenAsync(cancellationToken);
        SharedStringTable? table = null;

        if (sharedStrings == true)
        {
            table = strings;
        }

        SheetWriter sheet = new(name, index, entryStream, styles, SheetExists, table, cellPictures) { ArrayFormulas = arrayFormulas };

        sheets.Add(sheet);

        return sheet;
    }

    private async Task FinishCurrentAsync(CancellationToken cancellationToken)
    {
        if (sheets.Count == 0 || sheets[^1].IsFinished == true)
        {
            return;
        }

        SheetWriter sheet = sheets[^1];
        await sheet.FinishAsync(cancellationToken);

        // The sheet's entry is closed now, so the parts its drawing points to can follow it in the zip.
        if (sheet.Extras.Drawings.Count > 0 || sheet.Extras.ExternalHyperlinks.Any() == true || sheet.Extras.LegacyNotes.Count > 0)
        {
            await WriteSheetPartsAsync(sheet, cancellationToken);
        }
    }

    /// <summary>A sheet's drawing with its charts and pictures, and the relationships from the sheet to the drawing and its web links.</summary>
    private async Task WriteSheetPartsAsync(SheetWriter sheet, CancellationToken cancellationToken)
    {
        string drawingPath = string.Empty;

        if (sheet.Extras.Drawings.Count > 0)
        {
            drawingPath = await drawings.WriteDrawingAsync(sheet.Extras.Drawings, cancellationToken);
        }

        string vmlPath = string.Empty;
        string commentsPath = string.Empty;

        if (sheet.Extras.LegacyNotes.Count > 0)
        {
            (commentsPath, vmlPath) = await drawings.WriteNotesAsync(sheet.Extras.LegacyNotes, cancellationToken);
        }

        string threadedPath = string.Empty;

        if (sheet.Extras.Comments.Count > 0)
        {
            threadedPath = await drawings.WriteThreadedCommentsAsync(sheet.Extras.Comments, TimeProvider.System.GetLocalNow().DateTime, cancellationToken);
            authors.UnionWith(sheet.Extras.Comments.SelectMany(item => item.Comment.Replies.Select(reply => reply.Author).Prepend(item.Comment.Author)));
        }

        List<PartRelationship> relationships = sheet.Relationships("/" + drawingPath, "/" + vmlPath, "/" + commentsPath, "/" + threadedPath);
        await WritePartAsync("xl/worksheets/_rels/sheet" + Text(sheet.Index + 1) + ".xml.rels", xml => DrawingXml.WriteRelationshipsAsync(xml, relationships), cancellationToken);
    }

    private bool SheetExists(string name)
    {
        return sheets.Exists(sheet => string.Equals(sheet.Name, name, StringComparison.OrdinalIgnoreCase) == true);
    }

    private async Task WritePartAsync(string path, Func<XmlWriter, Task> write, CancellationToken cancellationToken)
    {
        ZipArchiveEntry entry = archive.CreateEntry(path, CompressionLevel.Optimal);
        await using Stream entryStream = await entry.OpenAsync(cancellationToken);
        await using XmlWriter xml = XmlWriter.Create(entryStream, XmlSettings);
        await write(xml);
        await xml.FlushAsync();
    }

    private async Task WriteWorkbookAsync(XmlWriter xml)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "workbook", Ooxml.SpreadsheetNamespace);
        await xml.WriteAttributeStringAsync("xmlns", "r", null, Ooxml.RelationshipsNamespace);

        if (Protection is not null)
        {
            await ProtectionXml.WriteWorkbookAsync(xml, Protection);
        }

        await xml.WriteStartElementAsync(null, "bookViews", null);
        await xml.WriteElementStringAsync(null, "workbookView", null, string.Empty);
        await xml.WriteEndElementAsync();
        await xml.WriteStartElementAsync(null, "sheets", null);

        foreach (SheetWriter sheet in sheets)
        {
            await xml.WriteStartElementAsync(null, "sheet", null);
            await xml.WriteAttributeStringAsync(null, "name", null, sheet.Name);
            await xml.WriteAttributeStringAsync(null, "sheetId", null, Text(sheet.Index + 1));
            await xml.WriteAttributeStringAsync("r", "id", Ooxml.RelationshipsNamespace, "rId" + Text(sheet.Index + 1));
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();

        List<SheetWriter> filtered = sheets.FindAll(sheet => sheet.AutoFilterEnd is not null);
        List<(SheetWriter Sheet, string Name, string Formula)> printNames = [];

        foreach (SheetWriter sheet in sheets.Where(sheet => sheet.PageSetup is not null))
        {
            printNames.AddRange(PageSetupXml.Names(sheet.PageSetup!, sheet.Name).Select(name => (sheet, name.Name, name.Formula)));
        }

        if (filtered.Count > 0 || printNames.Count > 0)
        {
            await xml.WriteStartElementAsync(null, "definedNames", null);

            foreach ((SheetWriter sheet, string name, string formula) in printNames)
            {
                await xml.WriteStartElementAsync(null, "definedName", null);
                await xml.WriteAttributeStringAsync(null, "name", null, name);
                await xml.WriteAttributeStringAsync(null, "localSheetId", null, Text(sheet.Index));
                await xml.WriteStringAsync(formula);
                await xml.WriteEndElementAsync();
            }

            foreach (SheetWriter sheet in filtered)
            {
                await xml.WriteStartElementAsync(null, "definedName", null);
                await xml.WriteAttributeStringAsync(null, "name", null, "_xlnm._FilterDatabase");
                await xml.WriteAttributeStringAsync(null, "localSheetId", null, Text(sheet.Index));
                await xml.WriteAttributeStringAsync(null, "hidden", null, "1");
                await xml.WriteStringAsync(AbsoluteRange(sheet.Name, sheet.AutoFilterEnd!.Value));
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
        }

        if (sheets.Exists(sheet => sheet.HasFormulas == true) == true)
        {
            // Formulas without a stored result are to be calculated when the file is opened.
            await xml.WriteStartElementAsync(null, "calcPr", null);
            await xml.WriteAttributeStringAsync(null, "calcId", null, "191029");
            await xml.WriteAttributeStringAsync(null, "fullCalcOnLoad", null, "1");
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private async Task WriteWorkbookRelationshipsAsync(XmlWriter xml)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);

        foreach (SheetWriter sheet in sheets)
        {
            await WriteRelationshipAsync(xml, "rId" + Text(sheet.Index + 1), Ooxml.WorksheetRelationship, "worksheets/sheet" + Text(sheet.Index + 1) + ".xml");
        }

        await WriteRelationshipAsync(xml, "rId" + Text(sheets.Count + 1), Ooxml.StylesRelationship, "styles.xml");

        if (authors.Count > 0)
        {
            await WriteRelationshipAsync(xml, "rId" + Text(sheets.Count + 2), ThreadedCommentsXml.PersonRelationship, "persons/person.xml");
        }

        if (strings.HasStrings == true)
        {
            await WriteRelationshipAsync(xml, "rId" + Text(sheets.Count + 3), SharedStringsRelationship, "sharedStrings.xml");
        }

        if (styles.UsesCheckbox == true)
        {
            await WriteRelationshipAsync(xml, "rIdBags", FeaturePropertyBags.Relationship, FeaturePropertyBags.DefaultTarget);
        }

        if (HasMetadata == true)
        {
            await WriteRelationshipAsync(xml, "rIdMeta", DynamicArrayMetadata.Relationship, "metadata.xml");

            for (int index = 0; index < richParts.Count; index++)
            {
                await WriteRelationshipAsync(xml, "rIdRich" + Text(index + 1), richParts[index].Relationship, richParts[index].Path["xl/".Length..]);
            }
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private async Task WriteContentTypesAsync(XmlWriter xml)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Types", Ooxml.ContentTypesNamespace);
        await WriteDefaultTypeAsync(xml, "rels", Ooxml.RelationshipsContentType);
        await WriteDefaultTypeAsync(xml, "xml", "application/xml");

        foreach ((string extension, string contentType) in drawings.ImageTypes)
        {
            await WriteDefaultTypeAsync(xml, extension, contentType);
        }

        await WriteOverrideTypeAsync(xml, "/xl/workbook.xml", Ooxml.WorkbookContentType);

        foreach (SheetWriter sheet in sheets)
        {
            await WriteOverrideTypeAsync(xml, "/" + SheetPath(sheet.Index), Ooxml.WorksheetContentType);
        }

        await WriteOverrideTypeAsync(xml, "/xl/styles.xml", Ooxml.StylesContentType);

        if (strings.HasStrings == true)
        {
            await WriteOverrideTypeAsync(xml, "/xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
        }

        if (styles.UsesCheckbox == true)
        {
            await WriteOverrideTypeAsync(xml, "/xl/" + FeaturePropertyBags.DefaultTarget, FeaturePropertyBags.ContentType);
        }

        if (HasMetadata == true)
        {
            await WriteOverrideTypeAsync(xml, "/xl/metadata.xml", DynamicArrayMetadata.ContentType);

            foreach ((string path, string contentType, string _) in richParts)
            {
                await WriteOverrideTypeAsync(xml, "/" + path, contentType);
            }
        }

        foreach ((string partName, string contentType) in drawings.Overrides)
        {
            await WriteOverrideTypeAsync(xml, partName, contentType);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private async Task WriteRootRelationshipsAsync(XmlWriter xml)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "Relationships", Ooxml.PackageRelationshipsNamespace);
        await WriteRelationshipAsync(xml, "rId1", Ooxml.OfficeDocumentRelationship, "xl/workbook.xml");

        for (int index = 0; index < propertyWrites.Count; index++)
        {
            await WriteRelationshipAsync(xml, "rId" + SheetXml.Text(index + 2), propertyWrites[index].RelationshipType, propertyWrites[index].Path);
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }

    private static async Task WriteRelationshipAsync(XmlWriter xml, string id, string type, string target)
    {
        await xml.WriteStartElementAsync(null, "Relationship", null);
        await xml.WriteAttributeStringAsync(null, "Id", null, id);
        await xml.WriteAttributeStringAsync(null, "Type", null, type);
        await xml.WriteAttributeStringAsync(null, "Target", null, target);
        await xml.WriteEndElementAsync();
    }

    private static async Task WriteDefaultTypeAsync(XmlWriter xml, string extension, string contentType)
    {
        await xml.WriteStartElementAsync(null, "Default", null);
        await xml.WriteAttributeStringAsync(null, "Extension", null, extension);
        await xml.WriteAttributeStringAsync(null, "ContentType", null, contentType);
        await xml.WriteEndElementAsync();
    }

    private static async Task WriteOverrideTypeAsync(XmlWriter xml, string partName, string contentType)
    {
        await xml.WriteStartElementAsync(null, "Override", null);
        await xml.WriteAttributeStringAsync(null, "PartName", null, partName);
        await xml.WriteAttributeStringAsync(null, "ContentType", null, contentType);
        await xml.WriteEndElementAsync();
    }

    private static string AbsoluteRange(string sheetName, CellAddress end)
    {
        StringBuilder builder = new();
        builder.Append('\'').Append(sheetName.Replace("'", "''", StringComparison.Ordinal)).Append("'!$A$1:");
        builder.Append('$').Append(CellAddress.ColumnName(end.Column)).Append('$').Append(Text(end.Row + 1));

        return builder.ToString();
    }

    private static string SheetPath(int index)
    {
        return "xl/worksheets/sheet" + Text(index + 1) + ".xml";
    }

    private static string Text(int number)
    {
        return number.ToString(CultureInfo.InvariantCulture);
    }

    private void ThrowIfCompleted()
    {
        if (completed == true)
        {
            throw new InvalidOperationException("The workbook is complete. Create a new writer to write another file.");
        }
    }
}
