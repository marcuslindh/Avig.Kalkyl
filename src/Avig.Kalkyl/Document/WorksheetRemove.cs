using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl;

/// <summary>A link on a cell: to a web page or file (<paramref name="Url"/>) or a place in the workbook (<paramref name="Location"/>).</summary>
/// <param name="Cell">The cell.</param>
/// <param name="Url">The address of a web page or file, or null.</param>
/// <param name="Location">A place in the workbook such as <c>'Data'!A1</c>, or null.</param>
/// <param name="Tooltip">The text shown when pointing at it, or null.</param>
public sealed record HyperlinkInfo(CellAddress Cell, string? Url, string? Location, string? Tooltip);

/// <summary>A conditional format: the cells it covers (one or more ranges, space-separated) and its kind as the file names it (cellIs, colorScale, dataBar …).</summary>
/// <param name="Ranges">The cells, such as <c>B2:B10 D2:D10</c>.</param>
/// <param name="Type">The rule's type.</param>
public sealed record ConditionalFormatInfo(string Ranges, string Type)
{
    /// <summary>The rule's priority in the file (1 is applied first), or 0 for a rule added in the model.</summary>
    public int Priority { get; init; }

    /// <summary>The rule's formulas, such as the limits of a cellIs rule or the formula of an expression rule.</summary>
    public IReadOnlyList<string> Formulas { get; init; } = [];

    /// <summary>The id that ties a rule of the file to its x14 twin, or null.</summary>
    internal string? LinkId { get; init; }

    /// <summary>Equal when the cells, type, priority and formulas are.</summary>
    /// <param name="other">The other rule.</param>
    /// <returns>Whether they are equal.</returns>
    public bool Equals(ConditionalFormatInfo? other)
    {
        return other is not null && Ranges == other.Ranges && Type == other.Type && Priority == other.Priority && Formulas.SequenceEqual(other.Formulas) == true;
    }

    /// <inheritdoc/>
    public override int GetHashCode()
    {
        return HashCode.Combine(Ranges, Type, Priority, Formulas.Count);
    }
}

/// <summary>A data validation: the cells it covers, its type as the file names it (list, whole, decimal, date, time, textLength, custom) and its formulas.</summary>
/// <param name="Ranges">The cells, such as <c>B2:B10</c>.</param>
/// <param name="Type">The rule's type.</param>
/// <param name="Formula1">The first formula, or null.</param>
/// <param name="Formula2">The second formula, or null.</param>
public sealed record DataValidationInfo(string Ranges, string Type, string? Formula1, string? Formula2);

/// <content>Listing and taking away notes, comments, links, conditional formats and data validation.</content>
public sealed partial class Worksheet
{
    /// <summary>The links on the sheet's cells: the file's, where they are now, and those added.</summary>
    public IReadOnlyList<HyperlinkInfo> Hyperlinks
    {
        get
        {
            // A link added to a cell takes the place of the one the file has there.
            HashSet<string> added = new(extras.Hyperlinks.Select(pair => pair.Cell.ToString()), StringComparer.OrdinalIgnoreCase);
            List<HyperlinkInfo> links = FileHyperlinks(added);
            links.AddRange(extras.Hyperlinks.Select(pair => new HyperlinkInfo(pair.Cell, pair.Link.Url, pair.Link.Location, pair.Link.Tooltip)));

            return links;
        }
    }

    /// <summary>The links of the file's sheet part, where they are now, but those on the cells in <paramref name="replaced"/>.</summary>
    private List<HyperlinkInfo> FileHyperlinks(HashSet<string> replaced)
    {
        List<HyperlinkInfo> links = [];
        Dictionary<string, string> targets = FileRelationshipTargets();

        foreach (XElement link in FileElements("hyperlinks").SelectMany(element => element.Elements()).Where(element => element.Name.LocalName == "hyperlink"))
        {
            string reference = (string?)link.Attribute("ref") ?? string.Empty;

            if (replaced.Contains(reference) == true || CellRange.TryParse(reference.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange range) == false)
            {
                continue;
            }

            string? url = null;
            string? id = (string?)link.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == "id");

            if (id is not null && targets.TryGetValue(id, out string? target) == true)
            {
                url = target;
            }

            links.Add(new HyperlinkInfo(range.First, url, (string?)link.Attribute("location"), (string?)link.Attribute("tooltip")));
        }

        return links;
    }

    /// <summary>
    /// Whether the sheet is protected: by <see cref="Protection"/> once it is set, otherwise by the opened file's own
    /// sheetProtection, which is kept as it is (its password cannot be read back, only its hash is stored).
    /// </summary>
    public bool IsProtected
    {
        get
        {
            if (ProtectionChanged == true || Source is null)
            {
                return Protection is not null;
            }

            return FileElements("sheetProtection").Any(element => (string?)element.Attribute("sheet") is "1" or "true") == true;
        }
    }

    /// <summary>The conditional formats: the file's (also the x14 ones), where they are now, then those added.</summary>
    public IReadOnlyList<ConditionalFormatInfo> ConditionalFormats
    {
        get
        {
            List<ConditionalFormatInfo> formats = [];

            foreach (XElement element in FileElements("conditionalFormatting", "extLst").SelectMany(element => element.DescendantsAndSelf()).Where(element => element.Name.LocalName == "conditionalFormatting"))
            {
                string? ranges = (string?)element.Attribute("sqref") ?? element.Elements().FirstOrDefault(child => child.Name.LocalName == "sqref")?.Value;

                if (ranges is null)
                {
                    continue;
                }

                foreach (XElement rule in element.Elements().Where(child => child.Name.LocalName == "cfRule"))
                {
                    formats.Add(new ConditionalFormatInfo(ranges, (string?)rule.Attribute("type") ?? string.Empty)
                    {
                        Priority = XmlParts.Number(rule.Attribute("priority"), 0),
                        Formulas = [.. rule.Elements().Where(child => child.Name.LocalName is "formula" or "f").Select(child => child.Value)],
                        LinkId = (string?)rule.Attribute("id") ?? RuleEdit.LinkOf(rule),
                    });
                }
            }

            formats.AddRange(extras.ConditionalFormats.Select(pair => new ConditionalFormatInfo(pair.Range.ToString(), ConditionalFormatXml.TypeName(pair.Format)) { Formulas = pair.Format.Arguments }));

            return formats;
        }
    }

    /// <summary>The data validations: the file's (also the x14 ones), where they are now, then those added.</summary>
    public IReadOnlyList<DataValidationInfo> DataValidations
    {
        get
        {
            List<DataValidationInfo> rules = [];

            foreach (XElement rule in FileElements("dataValidations", "extLst").SelectMany(element => element.Descendants()).Where(element => element.Name.LocalName == "dataValidation"))
            {
                string? ranges = (string?)rule.Attribute("sqref") ?? rule.Elements().FirstOrDefault(child => child.Name.LocalName == "sqref")?.Value;

                if (ranges is not null)
                {
                    rules.Add(new DataValidationInfo(ranges, (string?)rule.Attribute("type") ?? "none", FormulaOf(rule, "formula1"), FormulaOf(rule, "formula2")));
                }
            }

            rules.AddRange(extras.Validations.Select(pair => new DataValidationInfo(pair.Range.ToString(), DataValidationXml.TypeName(pair.Rule.Kind), pair.Rule.First, pair.Rule.Second)));

            return rules;
        }
    }

    /// <summary>Takes away the note on a cell, the file's or one added.</summary>
    /// <param name="cell">The cell.</param>
    /// <returns>Success, or NotFound when the cell has no note.</returns>
    public Result RemoveNote(CellAddress cell)
    {
        CellRange range = new(cell, cell);
        int removed = extras.RemoveNotesIn(range);

        if (LoadedNotes.RemoveAll(note => note.Cell == cell) > 0)
        {
            ClearFile(range, FormulaMover.ClearKind.Notes);
            removed++;
        }

        return Removed(removed, $"Cell {cell} (row {cell.Row}, column {cell.Column}) has no note.");
    }

    /// <summary>As <see cref="RemoveNote(CellAddress)"/>, with the cell in A1 notation.</summary>
    /// <param name="cell">The cell, such as <c>B2</c>.</param>
    /// <returns>As <see cref="RemoveNote(CellAddress)"/>.</returns>
    public Result RemoveNote(string cell)
    {
        return RemoveNote(ParseAddress(cell));
    }

    /// <summary>Takes away the comment thread on a cell, with its replies, the file's or one added.</summary>
    /// <param name="cell">The cell.</param>
    /// <returns>Success, or NotFound when the cell has no comment.</returns>
    public Result RemoveComment(CellAddress cell)
    {
        CellRange range = new(cell, cell);
        int removed = extras.RemoveCommentsIn(range);

        if (LoadedComments.RemoveAll(comment => comment.Cell == cell) > 0)
        {
            ClearFile(range, FormulaMover.ClearKind.Notes);
            removed++;
        }

        return Removed(removed, $"Cell {cell} (row {cell.Row}, column {cell.Column}) has no comment.");
    }

    /// <summary>As <see cref="RemoveComment(CellAddress)"/>, with the cell in A1 notation.</summary>
    /// <param name="cell">The cell, such as <c>B2</c>.</param>
    /// <returns>As <see cref="RemoveComment(CellAddress)"/>.</returns>
    public Result RemoveComment(string cell)
    {
        return RemoveComment(ParseAddress(cell));
    }

    /// <summary>Takes away the link on a cell, the file's or one added; the cell keeps its value.</summary>
    /// <param name="cell">The cell.</param>
    /// <returns>Success, or NotFound when the cell has no link.</returns>
    public Result RemoveHyperlink(CellAddress cell)
    {
        CellRange range = new(cell, cell);
        bool inFile = FileHyperlinks([]).Any(link => link.Cell == cell);
        int removed = extras.RemoveHyperlinksIn(range);

        if (inFile == true)
        {
            ClearFile(range, FormulaMover.ClearKind.Hyperlinks);
            removed++;
        }

        return Removed(removed, $"Cell {cell} (row {cell.Row}, column {cell.Column}) has no link.");
    }

    /// <summary>As <see cref="RemoveHyperlink(CellAddress)"/>, with the cell in A1 notation.</summary>
    /// <param name="cell">The cell, such as <c>B2</c>.</param>
    /// <returns>As <see cref="RemoveHyperlink(CellAddress)"/>.</returns>
    public Result RemoveHyperlink(string cell)
    {
        return RemoveHyperlink(ParseAddress(cell));
    }

    /// <summary>
    /// Takes the cells of a range out of every conditional format, the file's and those added, as
    /// Excel's Clear Rules from Selected Cells: a rule keeps its other cells, and goes when none are left.
    /// </summary>
    /// <param name="range">The cells.</param>
    public void ClearConditionalFormats(CellRange range)
    {
        extras.ClearConditionalFormats(range);
        ClearFile(range, FormulaMover.ClearKind.ConditionalFormats);
        Workbook.MarkChanged();
    }

    /// <summary>As <see cref="ClearConditionalFormats(CellRange)"/>, with the range in A1 notation.</summary>
    /// <param name="range">The cells, such as <c>B2:B10</c>.</param>
    public void ClearConditionalFormats(string range)
    {
        ClearConditionalFormats(SheetWriter.ParseRange(range));
    }

    /// <summary>Takes the cells of a range out of every data validation, the file's and those added; a rule goes when none of its cells are left.</summary>
    /// <param name="range">The cells.</param>
    public void ClearDataValidation(CellRange range)
    {
        extras.ClearValidations(range);
        ClearFile(range, FormulaMover.ClearKind.DataValidation);
        Workbook.MarkChanged();
    }

    /// <summary>As <see cref="ClearDataValidation(CellRange)"/>, with the range in A1 notation.</summary>
    /// <param name="range">The cells, such as <c>B2:B10</c>.</param>
    public void ClearDataValidation(string range)
    {
        ClearDataValidation(SheetWriter.ParseRange(range));
    }

    private Result Removed(int count, string missing)
    {
        if (count == 0)
        {
            return Result.NotFound(missing);
        }

        Workbook.MarkChanged();

        return Result.Success();
    }

    /// <summary>What of the file's goes in a range is noted with its rows and columns changes, so that the saver takes it away from the file's parts in its turn.</summary>
    private void ClearFile(CellRange range, FormulaMover.ClearKind kind)
    {
        if (Source is not null || CopiedSourcePath is not null)
        {
            Workbook.StructureChanges.Add((this, new FormulaMover.Change(Name, true, 0, 0) { Cleared = (range, kind) }));
        }
    }

    private static string? FormulaOf(XElement rule, string name)
    {
        // A list can sit in mc:AlternateContent, with formula1 in its fallback.
        XElement? formula = rule.Descendants().FirstOrDefault(child => child.Name.LocalName == name);

        // An x14 rule has its formula in xm:f.
        return formula?.Elements().FirstOrDefault(child => child.Name.LocalName == "f")?.Value ?? formula?.Value;
    }

    /// <summary>
    /// Elements of the opened file's sheet part (or of the sheet this one is a copy of) as they are
    /// now: with the sheets renamed and the rows and columns changed since, as the saver writes them.
    /// </summary>
    private List<XElement> FileElements(params string[] names)
    {
        List<XElement> elements = [];
        HashSet<string> read = new(StringComparer.Ordinal);
        string? path = Source?.Path ?? CopiedSourcePath;

        if (path is null || Workbook.Package is not byte[] package)
        {
            return elements;
        }

        using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);

        if (XmlParts.TryFindEntry(archive, path, out ZipArchiveEntry? entry) == false)
        {
            return elements;
        }

        List<FormulaMover.Change> moves = Workbook.CurrentStructureChanges();

        if (Source is null)
        {
            moves = [.. Workbook.StructureChanges.Skip(CopiedAt.Changes).Where(pair => Workbook.Sheets.Contains(pair.Sheet) == true).Select(pair => pair.Change with { Sheet = pair.Sheet.Name })];
        }

        using Stream stream = entry.Open();
        using XmlReader xml = XmlParts.CreateReader(stream);

        try
        {
            xml.MoveToContent();
            xml.Read();

            while (xml.EOF == false)
            {
                if (xml.NodeType != XmlNodeType.Element || xml.Depth != 1 || names.Contains(xml.LocalName) == false)
                {
                    xml.Read();

                    continue;
                }

                XElement element = (XElement)XNode.ReadFrom(xml);

                // Only this one is there more than once in a sheet. Of two others, in a damaged file, saving keeps the first.
                if (element.Name.LocalName != "conditionalFormatting" && read.Add(element.Name.LocalName) == false)
                {
                    continue;
                }

                foreach (XElement formula in element.DescendantsAndSelf().Where(item => item.Name.LocalName is "formula" or "formula1" or "formula2" or "f" && item.HasElements == false).ToList())
                {
                    formula.Value = Workbook.ApplySheetNameChanges(formula.Value);
                }

                if (StructureXml.MoveSheetElement(element, Name, moves) == true)
                {
                    elements.Add(element);
                }
            }
        }
        catch (XmlException)
        {
            // A sheet part that cannot be read lists nothing; the saver copies it as it is.
        }

        return elements;
    }

    /// <summary>The targets of the sheet part's relationships by id, the external ones (links to web pages) included.</summary>
    private Dictionary<string, string> FileRelationshipTargets()
    {
        Dictionary<string, string> targets = new(StringComparer.Ordinal);
        string? path = Source?.Path ?? CopiedSourcePath;

        if (path is null || Workbook.Package is not byte[] package)
        {
            return targets;
        }

        using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);

        if (XmlParts.TryFindEntry(archive, Ooxml.RelationshipsPath(path), out ZipArchiveEntry? entry) == false)
        {
            return targets;
        }

        try
        {
            using Stream stream = entry.Open();
            using XmlReader xml = XmlParts.CreateReader(stream);

            while (xml.Read() == true)
            {
                if (XmlParts.IsElement(xml, "Relationship") == true && xml.GetAttribute("Id") is string id && xml.GetAttribute("Target") is string target)
                {
                    targets[id] = target;
                }
            }
        }
        catch (XmlException)
        {
            // Broken relationships give no targets.
        }

        return targets;
    }
}
