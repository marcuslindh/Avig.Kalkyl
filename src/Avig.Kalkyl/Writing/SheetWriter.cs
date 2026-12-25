using System.Globalization;
using System.Xml;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>
/// Writes one sheet, a row at a time from the top. Rows already written cannot be changed, which
/// is what keeps memory use flat no matter how large the file gets. Column widths and frozen
/// panes go at the top of the sheet in the file, so they must be set before the first row.
/// </summary>
public sealed class SheetWriter
{
    private readonly XmlWriter xml;
    private readonly Stream entryStream;
    private readonly Writing.StyleRegistry styles;
    private readonly Func<string, bool> sheetExists;
    private readonly SheetExtras extras = new();
    private static readonly RowOptions DefaultRow = new();
    private readonly ColumnSet columns = new([]);
    private PageSetup? pageSetup;
    private SheetProtection? protection;
    private int frozenRows;
    private int frozenColumns;
    private SheetView view = SheetView.Default;
    private bool autoFilter;
    private readonly Internal.MergeSet merges = new();
    private bool started;
    private int lastColumn = -1;

    /// <summary>The workbook's shared strings, or null when the text goes into the cells.</summary>
    private readonly SharedStringTable? strings;

    /// <summary>The workbook's pictures placed in cells.</summary>
    private readonly CellPictureTable? pictures;
    internal SheetWriter(string name, int index, Stream entryStream, Writing.StyleRegistry styles, Func<string, bool> sheetExists, SharedStringTable? strings = null, CellPictureTable? pictures = null)
    {
        this.strings = strings;
        this.pictures = pictures;
        Name = name;
        Index = index;
        this.entryStream = entryStream;
        this.styles = styles;
        this.sheetExists = sheetExists;
        xml = XmlWriter.Create(entryStream, XlsxWriter.XmlSettings);
    }

    /// <summary>The sheet's name.</summary>
    public string Name { get; }

    /// <summary>The sheet's position in the workbook, 0-based.</summary>
    public int Index { get; }

    /// <summary>The number of rows written so far. The next row gets this index.</summary>
    public int RowCount { get; private set; }

    /// <summary>True once the sheet is finished, which happens when the next sheet is added or the workbook completes.</summary>
    public bool IsFinished { get; private set; }

    internal bool HasFormulas { get; private set; }

    /// <summary>Whether a formula works on arrays, and is written as a dynamic array formula.</summary>
    internal bool HasArrayFormulas { get; private set; }

    /// <summary>Tells which formulas work on arrays; shared by the sheets.</summary>
    internal Formulas.ArrayFormulaCheck? ArrayFormulas { get; init; }

    /// <summary>The bottom-right corner of the autofilter, which always starts at A1. Set when the sheet is finished.</summary>
    internal CellAddress? AutoFilterEnd { get; private set; }

    internal SheetExtras Extras => extras;

    /// <summary>The relationship from the sheet to its drawing part, when it has charts or pictures.</summary>
    internal const string DrawingRelationshipId = "rId1";

    /// <summary>Sets the width of a column, in characters of the default font. Must come before the first row.</summary>
    /// <param name="column">The column, 0-based.</param>
    /// <param name="width">The width, 0 to 255.</param>
    public void SetColumnWidth(int column, double width)
    {
        ThrowIfStarted(nameof(SetColumnWidth));
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, CellAddress.MaxColumns);
        ArgumentOutOfRangeException.ThrowIfNegative(width);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(width, 255);
        columns.SetWidth(column, column, width);
    }

    /// <summary>
    /// The column width that fits a text, measured as <see cref="Worksheet.AutoFitColumns()"/>
    /// measures it, for <see cref="SetColumnWidth"/>: the widths must be set before the first row,
    /// so measure the texts first. The default font of a new file is Calibri 11.
    /// </summary>
    /// <param name="text">The text as the cell will show it.</param>
    /// <param name="style">The cell's style, for its font, size and boldness; null for the default.</param>
    /// <returns>The width, at most 255.</returns>
    public static double FitWidth(string text, Style? style = null)
    {
        ArgumentNullException.ThrowIfNull(text);
        Style used = style ?? Style.Default;

        return Internal.FontMetrics.ColumnWidth(text, used.FontName, used.FontSize ?? 11, used.Bold, "Calibri", 11);
    }

    /// <summary>Adds a note to a cell (Review, New Note). Can be called at any time before the sheet is finished.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="note">The note.</param>
    /// <returns>Success, or Conflict when the cell has a note.</returns>
    public Result AddNote(CellAddress cell, Note note)
    {
        ThrowIfFinished();

        return extras.AddNote(cell, note, []);
    }

    /// <summary>Adds a note to a cell given in A1 notation, such as <c>B2</c>.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="note">The note.</param>
    /// <returns>As <see cref="AddNote(CellAddress, Note)"/>.</returns>
    public Result AddNote(string cell, Note note)
    {
        if (CellAddress.TryParse(cell, out CellAddress address) == false)
        {
            throw new ArgumentException($"'{cell}' is not a cell address such as B2.", nameof(cell));
        }

        return AddNote(address, note);
    }

    /// <summary>Merges a block of cells into one, as Merge &amp; Center does (without the centring). Excel shows the value of the top-left cell. Can be called at any time before the sheet is finished.</summary>
    /// <param name="range">The block, at least two cells.</param>
    /// <returns>Success, or Invalid when the block is one cell or overlaps cells already merged.</returns>
    public Result MergeCells(CellRange range)
    {
        ThrowIfFinished();

        return merges.Add(range);
    }

    /// <summary>As <see cref="MergeCells(CellRange)"/>, for a block in A1 notation such as <c>A1:C1</c>.</summary>
    /// <param name="range">The block.</param>
    /// <returns>As <see cref="MergeCells(CellRange)"/>.</returns>
    public Result MergeCells(string range)
    {
        if (CellRange.TryParse(range, out CellRange parsed) == false)
        {
            throw new ArgumentException($"'{range}' is not a range such as A1:C1.", nameof(range));
        }

        return MergeCells(parsed);
    }

    /// <summary>Adds a comment thread to a cell (Review, New Comment). Can be called at any time before the sheet is finished.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="comment">The thread.</param>
    /// <returns>Success, or Conflict when the cell has a note or a comment.</returns>
    public Result AddComment(CellAddress cell, Comment comment)
    {
        ThrowIfFinished();

        return extras.AddComment(cell, comment, []);
    }

    /// <summary>As <see cref="AddComment(CellAddress, Comment)"/>, for a cell in A1 notation such as <c>B2</c>.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="comment">The thread.</param>
    /// <returns>As <see cref="AddComment(CellAddress, Comment)"/>.</returns>
    public Result AddComment(string cell, Comment comment)
    {
        if (CellAddress.TryParse(cell, out CellAddress address) == false)
        {
            throw new ArgumentException($"'{cell}' is not a cell address such as B2.", nameof(cell));
        }

        return AddComment(address, comment);
    }

    /// <summary>Protects the sheet, as Review, Protect Sheet does. Can be called at any time before the sheet is finished.</summary>
    /// <param name="sheetProtection">What is protected, and the password.</param>
    public void Protect(SheetProtection sheetProtection)
    {
        ArgumentNullException.ThrowIfNull(sheetProtection);
        ThrowIfFinished();
        protection = sheetProtection;
    }

    /// <summary>How the sheet prints. Must come before the first row: fitting to pages is set at the top of the sheet.</summary>
    /// <param name="setup">The print settings.</param>
    public void SetPageSetup(PageSetup setup)
    {
        ArgumentNullException.ThrowIfNull(setup);
        ThrowIfStarted(nameof(SetPageSetup));
        pageSetup = setup;
    }

    /// <summary>The print settings, for the print area and titles in workbook.xml.</summary>
    internal PageSetup? PageSetup => pageSetup;

    /// <summary>Hides a column, or shows it again. Must come before the first row.</summary>
    /// <param name="column">The column, 0-based.</param>
    /// <param name="hidden">True to hide it.</param>
    public void SetColumnHidden(int column, bool hidden = true)
    {
        ThrowIfStarted(nameof(SetColumnHidden));
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, CellAddress.MaxColumns);
        string? value = null;

        if (hidden == true)
        {
            value = "1";
        }

        columns.SetAttribute(column, column, "hidden", value);
    }

    /// <summary>
    /// Groups columns, as Data, Group does: their outline level goes up by one, at most 7. Collapsed
    /// hides them and puts the + button on the column to their right. Must come before the first row.
    /// Rows are grouped with <see cref="RowOptions.OutlineLevel"/>.
    /// </summary>
    /// <param name="first">The first column, 0-based.</param>
    /// <param name="last">The last column.</param>
    /// <param name="collapsed">True to hide the columns behind the + button.</param>
    public void GroupColumns(int first, int last, bool collapsed = false)
    {
        ThrowIfStarted(nameof(GroupColumns));
        ArgumentOutOfRangeException.ThrowIfNegative(first);
        ArgumentOutOfRangeException.ThrowIfLessThan(last, first);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(last, CellAddress.MaxColumns);

        for (int column = first; column <= last; column++)
        {
            int level = columns.GetOutlineLevel(column);

            if (level >= 7)
            {
                throw new InvalidOperationException($"Column {CellAddress.ColumnName(column)} (column {column}) is in 7 groups already, the most Excel has.");
            }

            columns.SetAttribute(column, column, "outlineLevel", SheetXml.Text(level + 1));
        }

        if (collapsed == true)
        {
            columns.SetAttribute(first, last, "hidden", "1");

            if (last + 1 < CellAddress.MaxColumns)
            {
                columns.SetAttribute(last + 1, last + 1, "collapsed", "1");
            }
        }
    }

    /// <summary>Keeps the top rows and left columns in view while scrolling. Must come before the first row.</summary>    /// <param name="rows">The number of rows to freeze, for example 1 for a header row.</param>
    /// <param name="columns">The number of columns to freeze.</param>
    public void FreezePanes(int rows, int columns = 0)
    {
        ThrowIfStarted(nameof(FreezePanes));
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(rows, CellAddress.MaxRows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columns, CellAddress.MaxColumns);
        frozenRows = rows;
        frozenColumns = columns;
    }

    /// <summary>
    /// Adds filter buttons to the first row, covering every column and row the sheet ends up with.
    /// Can be called at any time before the sheet is finished.
    /// </summary>
    public void EnableAutoFilter()
    {
        ThrowIfFinished();
        autoFilter = true;
    }

    /// <summary>
    /// Adds a conditional format to a range. Can be called at any time before the sheet is
    /// finished; the rule covers the cells whether they are written before or after.
    /// </summary>
    /// <param name="range">The cells, for example <c>B2:B100</c>.</param>
    /// <param name="format">The rule.</param>
    public void AddConditionalFormat(CellRange range, ConditionalFormat format)
    {
        ThrowIfFinished();
        extras.AddConditionalFormat(range, format);
    }

    /// <summary>Adds a conditional format to a range given in A1 notation, such as <c>B2:B100</c>.</summary>
    /// <param name="range">The cells.</param>
    /// <param name="format">The rule.</param>
    public void AddConditionalFormat(string range, ConditionalFormat format)
    {
        AddConditionalFormat(ParseRange(range), format);
    }

    /// <summary>
    /// Adds a data validation to a range: what may be typed into the cells in Excel. Can be called
    /// at any time before the sheet is finished.
    /// </summary>
    /// <param name="range">The cells, for example <c>B2:B100</c>.</param>
    /// <param name="rule">The rule.</param>
    public void AddDataValidation(CellRange range, DataValidation rule)
    {
        ThrowIfFinished();
        extras.AddDataValidation(range, rule);
    }

    /// <summary>Adds a data validation to a range given in A1 notation, such as <c>B2:B100</c>.</summary>
    /// <param name="range">The cells.</param>
    /// <param name="rule">The rule.</param>
    public void AddDataValidation(string range, DataValidation rule)
    {
        AddDataValidation(ParseRange(range), rule);
    }

    /// <summary>
    /// Adds a group of sparklines, small charts in cells: one in each cell of <paramref name="location"/>,
    /// over a row of the data, or a column, as Insert, Sparklines pairs them. A column of cells takes
    /// the data's rows (B2:M5 into N2:N5), a row of cells its columns; a single cell takes data of
    /// one row or one column.
    /// </summary>
    /// <param name="sparklines">The group: its type, data and look.</param>
    /// <param name="location">The cells, one row or one column, for example <c>N2:N5</c>.</param>
    /// <returns>
    /// Success; NotFound when the data is on a sheet the workbook does not have yet; Invalid when the
    /// location is not one row or column, or the data does not pair with it; Conflict when a cell
    /// already has a sparkline added here.
    /// </returns>
    public Result AddSparklines(Sparklines sparklines, CellRange location)
    {
        ThrowIfFinished();

        return extras.AddSparklines(sparklines, location, Name, sheetExists);
    }

    /// <summary>Adds a group of sparklines in cells given in A1 notation, such as <c>N2:N5</c>.</summary>
    /// <param name="sparklines">The group.</param>
    /// <param name="location">The cells.</param>
    /// <returns>As <see cref="AddSparklines(Sparklines, CellRange)"/>.</returns>
    public Result AddSparklines(Sparklines sparklines, string location)
    {
        return AddSparklines(sparklines, ParseRange(location));
    }

    /// <summary>
    /// Adds a chart over a block of cells. Can be called at any time before the sheet is finished.
    /// The series may refer to this sheet and to the sheets added before it.
    /// </summary>
    /// <param name="chart">The chart.</param>
    /// <param name="area">The cells the chart covers, for example <c>E2:L20</c>.</param>
    /// <returns>Success, or NotFound when a series refers to a sheet the workbook does not have yet.</returns>
    public Result AddChart(Chart chart, CellRange area)
    {
        ThrowIfFinished();

        return extras.AddChart(chart, area, Name, sheetExists);
    }

    /// <summary>Adds a chart over a block of cells given in A1 notation, such as <c>E2:L20</c>.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="area">The cells the chart covers.</param>
    /// <returns>Success, or NotFound when a series refers to a sheet the workbook does not have yet.</returns>
    public Result AddChart(Chart chart, string area)
    {
        return AddChart(chart, ParseRange(area));
    }

    /// <summary>Puts a picture with its top-left corner at a cell, at its own size times <paramref name="scale"/>.</summary>
    /// <param name="picture">The picture.</param>
    /// <param name="topLeft">The cell.</param>
    /// <param name="scale">1 for the picture's own size (96 pixels to the inch), 0.5 for half.</param>
    public void AddPicture(Picture picture, CellAddress topLeft, double scale = 1)
    {
        ThrowIfFinished();
        extras.AddPicture(picture, topLeft, scale);
    }

    /// <summary>Puts a picture over a block of cells, stretched to fill it.</summary>
    /// <param name="picture">The picture.</param>
    /// <param name="area">The cells.</param>
    public void AddPicture(Picture picture, CellRange area)
    {
        ThrowIfFinished();
        extras.AddPicture(picture, area);
    }

    /// <summary>
    /// Puts a picture at a cell such as <c>B2</c>, at its own size, or over a range such as
    /// <c>B2:F12</c>, stretched to fill it.
    /// </summary>
    /// <param name="picture">The picture.</param>
    /// <param name="reference">The cell or the range.</param>
    public void AddPicture(Picture picture, string reference)
    {
        CellRange range = ParseRange(reference);

        if (reference.Contains(':', StringComparison.Ordinal) == true)
        {
            AddPicture(picture, range);
        }
        else
        {
            AddPicture(picture, range.First);
        }
    }

    /// <summary>
    /// Sets how the sheet looks in Excel: gridlines, headers, zoom, tab colour, selected cell and
    /// direction. Must come before the first row: the view goes at the top of the sheet in the file.
    /// </summary>
    /// <param name="view">The view, for example <c>new SheetView { ShowGridLines = false }</c>.</param>
    public void SetView(SheetView view)
    {
        ArgumentNullException.ThrowIfNull(view);
        ThrowIfStarted(nameof(SetView));
        this.view = view;
    }

    /// <summary>The view set with <see cref="SetView(SheetView)"/>, or <see cref="SheetView.Default"/>.</summary>
    public SheetView View => view;

    /// <summary>Adds a chart at a place on the sheet, which stays put when rows and columns change size.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="bounds">The place, for example <c>DrawingBounds.FromPoints(20, 20, 360, 220)</c>.</param>
    /// <returns>Success, or NotFound when a series refers to a sheet the workbook does not have yet.</returns>
    public Result AddChart(Chart chart, DrawingBounds bounds)
    {
        ThrowIfFinished();

        return extras.AddChart(chart, DrawingAnchor.At(bounds), Name, sheetExists);
    }

    /// <summary>Puts a picture at a place on the sheet, stretched to fill it.</summary>
    /// <param name="picture">The picture.</param>
    /// <param name="bounds">The place.</param>
    public void AddPicture(Picture picture, DrawingBounds bounds)
    {
        ThrowIfFinished();
        extras.AddPicture(picture, bounds);
    }

    /// <summary>Adds a shape over a block of cells; it stretches when they change size.</summary>
    /// <param name="shape">The shape.</param>
    /// <param name="area">The cells.</param>
    public void AddShape(Shape shape, CellRange area)
    {
        ThrowIfFinished();
        extras.AddShape(shape, DrawingAnchor.Over(area));
    }

    /// <summary>Adds a shape over a block of cells given in A1 notation, such as <c>B2:D6</c>.</summary>
    /// <param name="shape">The shape.</param>
    /// <param name="area">The cells.</param>
    public void AddShape(Shape shape, string area)
    {
        AddShape(shape, ParseRange(area));
    }

    /// <summary>Adds a shape at a place on the sheet, which stays put when rows and columns change size.</summary>
    /// <param name="shape">The shape.</param>
    /// <param name="bounds">The place, for example <c>DrawingBounds.FromPoints(20, 20, 160, 90)</c>.</param>
    public void AddShape(Shape shape, DrawingBounds bounds)
    {
        ThrowIfFinished();
        extras.AddShape(shape, DrawingAnchor.At(bounds));
    }

    /// <summary>Adds a group of shapes and pictures over a block of cells, scaled to fill it.</summary>
    /// <param name="group">The group.</param>
    /// <param name="area">The cells.</param>
    public void AddGroup(ShapeGroup group, CellRange area)
    {
        ThrowIfFinished();
        extras.AddGroup(group, DrawingAnchor.Over(area));
    }

    /// <summary>Adds a group of shapes and pictures over a block of cells given in A1 notation.</summary>
    /// <param name="group">The group.</param>
    /// <param name="area">The cells.</param>
    public void AddGroup(ShapeGroup group, string area)
    {
        AddGroup(group, ParseRange(area));
    }

    /// <summary>Adds a group of shapes and pictures at a place on the sheet, scaled to fill it.</summary>
    /// <param name="group">The group.</param>
    /// <param name="bounds">The place.</param>
    public void AddGroup(ShapeGroup group, DrawingBounds bounds)
    {
        ThrowIfFinished();
        extras.AddGroup(group, DrawingAnchor.At(bounds));
    }

    /// <summary>
    /// Makes a cell a link to another cell in the workbook or to a web address. The cell keeps
    /// whatever is written in it; give it a text and, if you like, a blue underlined style.
    /// A second link on the same cell replaces the first.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="link">Where a click goes.</param>
    public void AddHyperlink(CellAddress cell, Hyperlink link)
    {
        ThrowIfFinished();
        extras.AddHyperlink(cell, link);
    }

    /// <summary>Makes a cell given in A1 notation, such as <c>B2</c>, a link.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="link">Where a click goes.</param>
    public void AddHyperlink(string cell, Hyperlink link)
    {
        AddHyperlink(ParseRange(cell).First, link);
    }

    /// <summary>
    /// The relationships from the sheet: the drawing (rId1) when there is one, and a link per
    /// hyperlink to a web address (rId2 on).
    /// </summary>
    internal List<PartRelationship> Relationships(string drawingTarget, string vmlTarget = "", string commentsTarget = "", string threadedTarget = "")
    {
        List<PartRelationship> relationships = [];

        if (extras.Drawings.Count > 0)
        {
            relationships.Add(new PartRelationship(DrawingRelationshipId, DrawingXml.DrawingRelationship, drawingTarget));
        }

        int number = 2;

        foreach (Hyperlink link in extras.ExternalHyperlinks)
        {
            relationships.Add(new PartRelationship("rId" + SheetXml.Text(number), DrawingXml.HyperlinkRelationship, link.Url!, true));
            number++;
        }

        if (extras.LegacyNotes.Count > 0)
        {
            relationships.Add(new PartRelationship(VmlRelationshipId, NotesXml.VmlRelationship, vmlTarget));
            relationships.Add(new PartRelationship("rId" + SheetXml.Text(number + 1), NotesXml.CommentsRelationship, commentsTarget));
        }

        if (extras.Comments.Count > 0)
        {
            relationships.Add(new PartRelationship("rId" + SheetXml.Text(number + 2), ThreadedCommentsXml.ThreadedRelationship, threadedTarget));
        }

        return relationships;
    }

    /// <summary>The relationship to the VML drawing of the notes, after the drawing and the web links.</summary>
    private string VmlRelationshipId => "rId" + SheetXml.Text(2 + extras.ExternalHyperlinks.Count());

    private List<string> ExternalLinkIds()
    {
        return Relationships(string.Empty).Where(relationship => relationship.Type == DrawingXml.HyperlinkRelationship).Select(relationship => relationship.Id).ToList();
    }

    internal static CellRange ParseRange(string reference)
    {
        ArgumentNullException.ThrowIfNull(reference);

        if (CellRange.TryParse(reference, out CellRange range) == false)
        {
            throw new ArgumentException($"'{reference}' is not a cell range. Expected a range such as B2:D10.", nameof(reference));
        }

        return range;
    }

    /// <summary>Writes the next row. Cell <c>i</c> in the list goes in column <c>i</c>; empty cells are skipped.</summary>
    /// <param name="cells">The cells, for example <c>["Name", 42.5, Cell.Of("Total").Bold()]</c>.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    /// <returns>A task that completes when the row is written.</returns>
    public Task WriteRowAsync(IReadOnlyList<Cell> cells, CancellationToken cancellationToken = default)
    {
        return WriteRowAsync(cells, DefaultRow, cancellationToken);
    }

    /// <summary>
    /// Writes the next row with a height, hidden, or in groups. Rows of a group get the same
    /// <see cref="RowOptions.OutlineLevel"/>; the row under a collapsed group gets
    /// <see cref="RowOptions.Collapsed"/>, and the group's rows <see cref="RowOptions.Hidden"/>.
    /// </summary>
    /// <param name="cells">The cells.</param>
    /// <param name="options">The row's height, hidden and outline level.</param>
    /// <param name="cancellationToken">Cancels the write.</param>
    /// <returns>A task that completes when the row is written.</returns>
    public async Task WriteRowAsync(IReadOnlyList<Cell> cells, RowOptions options, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(cells);
        ArgumentNullException.ThrowIfNull(options);
        ThrowIfFinished();

        if (RowCount >= CellAddress.MaxRows)
        {
            throw new InvalidOperationException($"A sheet holds at most {CellAddress.MaxRows} rows.");
        }

        if (cells.Count > CellAddress.MaxColumns)
        {
            throw new ArgumentException($"A row holds at most {CellAddress.MaxColumns} cells.", nameof(cells));
        }

        cancellationToken.ThrowIfCancellationRequested();
        await StartAsync();
        string rowNumber = (RowCount + 1).ToString(CultureInfo.InvariantCulture);
        await xml.WriteStartElementAsync(null, "row", null);
        await xml.WriteAttributeStringAsync(null, "r", null, rowNumber);

        if (options.Height is double height)
        {
            await xml.WriteAttributeStringAsync(null, "ht", null, height.ToString("R", CultureInfo.InvariantCulture));
            await xml.WriteAttributeStringAsync(null, "customHeight", null, "1");
        }

        if (options.Hidden == true)
        {
            await xml.WriteAttributeStringAsync(null, "hidden", null, "1");
        }

        if (options.OutlineLevel > 0)
        {
            await xml.WriteAttributeStringAsync(null, "outlineLevel", null, SheetXml.Text(options.OutlineLevel));
        }

        if (options.Collapsed == true)
        {
            await xml.WriteAttributeStringAsync(null, "collapsed", null, "1");
        }

        for (int column = 0; column < cells.Count; column++)
        {
            Cell cell = cells[column];

            if (cell.IsEmpty == true)
            {
                continue;
            }

            FormulaOptions formulaOptions = default;

            if (cell.Formula is string formula)
            {
                HasFormulas = true;

                if (cell.Dynamic == true && ArrayFormulas?.WorksOnArrays(formula, RowCount, column) == true)
                {
                    HasArrayFormulas = true;
                    formulaOptions = new FormulaOptions(null, CellAddress.ColumnName(column) + rowNumber, DynamicArrayMetadata.WrittenIndex);
                }
            }

            int styleIndex = styles.GetIndex(cell.Style, CellXml.DefaultFormat(cell.Value));
            await CellXml.WriteCellAsync(xml, cell, CellAddress.ColumnName(column) + rowNumber, styleIndex, false, formulaOptions, styles.BaseFont, strings, pictures);

            if (column > lastColumn)
            {
                lastColumn = column;
            }
        }

        await xml.WriteEndElementAsync();
        RowCount++;
    }

    internal async Task FinishAsync(CancellationToken cancellationToken)
    {
        if (IsFinished == true)
        {
            return;
        }

        cancellationToken.ThrowIfCancellationRequested();
        await StartAsync();
        await xml.WriteEndElementAsync();

        if (protection is not null)
        {
            await ProtectionXml.WriteAsync(xml, protection);
        }

        if (autoFilter == true && RowCount > 0 && lastColumn >= 0)
        {
            CellAddress end = new(RowCount - 1, lastColumn);
            AutoFilterEnd = end;
            await SheetXml.WriteAutoFilterAsync(xml, end);
        }

        await merges.WriteAsync(xml);

        if (extras.ConditionalFormats.Count > 0)
        {
            await ConditionalFormatXml.WriteAsync(xml, extras.ConditionalFormats, styles, 1);
        }

        await DataValidationXml.WriteAsync(xml, extras.Validations, null);
        if (extras.Hyperlinks.Count > 0)
        {
            await SheetXml.WriteHyperlinksAsync(xml, extras.Hyperlinks, ExternalLinkIds());
        }

        if (pageSetup is not null)
        {
            await PageSetupXml.WriteAllAsync(xml, pageSetup);
        }

        if (extras.Drawings.Count > 0)
        {
            await DrawingXml.WriteSheetDrawingAsync(xml, DrawingRelationshipId);
        }

        if (extras.LegacyNotes.Count > 0)
        {
            await NotesXmlWriter.WriteLegacyDrawingAsync(xml, VmlRelationshipId);
        }

        if (extras.Sparklines.Count > 0)
        {
            await xml.WriteStartElementAsync(null, "extLst", null);
            await SparklineXml.Extension(extras.Sparklines).WriteToAsync(xml, cancellationToken);
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
        await xml.FlushAsync();
        await xml.DisposeAsync();
        await entryStream.DisposeAsync();
        IsFinished = true;
    }

    private async Task StartAsync()
    {
        if (started == true)
        {
            return;
        }

        started = true;
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "worksheet", Ooxml.SpreadsheetNamespace);
        await xml.WriteAttributeStringAsync("xmlns", "r", null, Ooxml.RelationshipsNamespace);
        await SheetXml.WriteSheetPropertiesAsync(xml, view.TabColor, null, pageSetup?.FitsToPage);
        await SheetXml.WriteSheetViewsAsync(xml, Index == 0, frozenRows, frozenColumns, view);
        await SheetXml.WriteColumnsAsync(xml, columns.Ranges);
        await xml.WriteStartElementAsync(null, "sheetData", null);
    }

    private void ThrowIfStarted(string operation)
    {
        ThrowIfFinished();

        if (started == true)
        {
            throw new InvalidOperationException($"{operation} must be called before the first row is written: it goes at the top of the sheet in the file.");
        }
    }

    private void ThrowIfFinished()
    {
        if (IsFinished == true)
        {
            throw new InvalidOperationException($"The sheet '{Name}' is finished. A sheet is finished when the next sheet is added or the workbook completes.");
        }
    }
}
