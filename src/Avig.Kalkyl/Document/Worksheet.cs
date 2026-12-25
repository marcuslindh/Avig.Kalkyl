using System.Globalization;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>
/// A sheet in a <see cref="Workbook"/>, held in memory: read and change any cell in any order.
/// Positions are 0-based; <c>sheet[1, 2]</c> and <c>sheet["C2"]</c> are the same cell.
/// </summary>
public sealed partial class Worksheet
{
    private RowTable rows = new();

    private readonly Dictionary<(int Row, int Column), (int LastRow, int LastColumn)> spills = [];

    private readonly HashSet<(int Row, int Column)> arrayFormulas = [];
    private readonly SheetExtras extras = new();
    private readonly MergeSet merges = new();
    private ColumnSet columns;
    private PageSetup? pageSetup;
    private SheetProtection? protection;
    private int frozenRows;
    private int frozenColumns;
    private bool autoFilter;
    private SheetVisibility visibility;
    private SheetView view = SheetView.Default;
    private bool summaryRowsBelow = true;

    internal Worksheet(Workbook workbook, string name, int index, SheetSource? source)
    {
        Workbook = workbook;
        Name = name;
        Index = index;
        Source = source;
        columns = new ColumnSet([]);

        if (source is not null)
        {
            columns = new ColumnSet(source.Columns);
            frozenRows = source.FrozenRows;
            frozenColumns = source.FrozenColumns;
            autoFilter = source.AutoFilter;
            FileFilterRange = source.FilterRange;
            visibility = source.Visibility;
            view = source.View;
            summaryRowsBelow = source.SummaryBelow;
        }
    }

    /// <summary>The workbook the sheet belongs to.</summary>
    public Workbook Workbook { get; }

    /// <summary>The name on the tab. Change it with <see cref="Rename"/>.</summary>
    public string Name { get; internal set; }

    /// <summary>The position among the worksheets, 0-based.</summary>
    public int Index { get; internal set; }

    /// <summary>
    /// Gives the sheet a new name, as renaming the tab in Excel does: the formulas and defined
    /// names that refer to the sheet, in every sheet, get the new name, and so do the charts and
    /// pivot caches of the opened file. A name in text, as in INDIRECT("Data!A1"), stays.
    /// </summary>
    /// <param name="name">The new name; the same rules as <see cref="Workbook.AddSheet"/>.</param>
    /// <returns>Success, Invalid for a name Excel would refuse, or Conflict when another sheet has it.</returns>
    public Result Rename(string name)
    {
        return Workbook.RenameSheet(this, name);
    }

    /// <summary>Puts a new formula text into a formula cell, keeping its value, style and kind (for a sheet that is renamed or removed).</summary>
    internal void ReplaceFormula(int row, int column, string formula)
    {
        if (rows.TryGetValue(row, out RowEntry? entry) == false || entry.Cells.TryGetValue(column, out CellEntry? cell) == false || cell.Cell.Formula is null)
        {
            return;
        }

        entry.Cells[column] = new CellEntry(Cell.Create(cell.Cell.Value, formula, cell.Cell.Style, cell.Cell.Dynamic), null, cell.StyleIndex, cell.StyleFromFile);
    }

    /// <summary>Whether the tab is shown.</summary>
    public SheetVisibility Visibility
    {
        get => visibility;
        set
        {
            visibility = value;
            Workbook.MarkChanged();
        }
    }

    /// <summary>One past the last row that has a cell or row settings. 0 for an empty sheet.</summary>
    public int RowCount
    {
        get
        {
            rowCount = rows.UsedEnd(rowCount);

            return rowCount;
        }
    }

    /// <summary>One past the last column that has a cell. 0 for an empty sheet.</summary>
    public int ColumnCount
    {
        get
        {
            if (columnCount < 0)
            {
                columnCount = CountColumns();
            }

            return columnCount;
        }
    }

    /// <summary>
    /// Kept up to date as rows are added instead of found on demand: the formula engine asks
    /// for the used area on every range it reads, and walking the rows for it made a
    /// SUM(G2:I2) cost as much as the whole sheet (minutes for 200 000 formulas on 30 000 rows).
    /// Rows are never removed, so the count only grows.
    /// </summary>
    private int rowCount;

    /// <summary>As <see cref="rowCount"/>, but -1 when a cell in the last column was cleared and the count must be found again.</summary>
    private int columnCount;

    private int CountColumns()
    {
        int count = 0;

        foreach (RowEntry row in rows.Values)
        {
            if (row.Cells.Count > 0)
            {
                count = Math.Max(count, row.Cells.LastColumn + 1);
            }
        }

        return count;
    }

    private void CellAdded(int column)
    {
        if (columnCount >= 0 && column >= columnCount)
        {
            columnCount = column + 1;
        }
    }

    /// <summary>The number of rows frozen at the top.</summary>
    public int FrozenRows => frozenRows;

    /// <summary>The number of columns frozen at the left.</summary>
    public int FrozenColumns => frozenColumns;

    /// <summary>Filter buttons on the first row, covering every row and column the sheet has when it is saved.</summary>
    /// <exception cref="InvalidOperationException">
    /// Turned on for a sheet with a table: a table has its own filter buttons, and Excel does not open a file where the two overlap.
    /// </exception>
    public bool AutoFilter
    {
        get => autoFilter;
        set
        {
            if (autoFilter != value)
            {
                if (value == true && CheckFilterCoversNoTable().IsFailure(out string? conflict, out _) == true)
                {
                    throw new InvalidOperationException(conflict);
                }

                ShowRowsOfFileFilter();
                autoFilter = value;
                FilterChanged = true;
                Workbook.MarkChanged();
            }
        }
    }

    /// <summary>The rows that have cells, from the top, as snapshots.</summary>
    public IEnumerable<Row> Rows
    {
        get
        {
            foreach ((int index, RowEntry row) in rows)
            {
                yield return Snapshot(index, row);
            }
        }
    }

    internal SheetSource? Source { get; }

    internal bool ViewChanged { get; private set; }

    internal bool ColumnsChanged { get; private set; }

    internal bool FilterChanged { get; private set; }

    internal IReadOnlyList<ColumnRange> Columns => columns.Ranges;

    /// <summary>True once rows or columns were grouped or ungrouped, so that sheetFormatPr gets the outline levels again.</summary>
    internal bool OutlineChanged { get; private set; }

    /// <summary>
    /// Whether the summary rows of grouped rows are below their details (the default), as Excel's
    /// Data > Outline setting "Summary rows below detail"; the button that folds a group sits on the
    /// summary row. <see cref="Subtotal(CellRange, int, SubtotalFunction, IReadOnlyList{int}, bool)"/> sets it.
    /// </summary>
    public bool SummaryRowsBelow
    {
        get => summaryRowsBelow;

        set
        {
            if (summaryRowsBelow != value)
            {
                summaryRowsBelow = value;
                SummaryRowsChanged = true;
            }
        }
    }

    internal bool SummaryRowsChanged { get; private set; }

    /// <summary>The notes the file had on the sheet when it was opened.</summary>
    internal List<NoteInfo> LoadedNotes { get; } = [];

    /// <summary>The file's comments part for the sheet, when it has one; new notes are added to it.</summary>
    internal string? CommentsPath { get; set; }

    /// <summary>The file's VML drawing for the sheet (notes or old form controls), when it has one; new notes are added to it.</summary>
    internal string? VmlPath { get; set; }

    /// <summary>The file's comment threads for the sheet, read from its threadedComments part.</summary>
    internal List<CommentInfo> LoadedComments { get; } = [];

    /// <summary>The file's threadedComments part for the sheet, when it has one; new threads are added to it.</summary>
    internal string? ThreadedCommentsPath { get; set; }

    /// <summary>The comment threads on the sheet: those the file had, then those added with <see cref="AddComment(CellAddress, Comment)"/>.</summary>
    public IReadOnlyList<CommentInfo> Comments => [.. LoadedComments, .. extras.Comments.Select(item => new CommentInfo(item.Cell, item.Comment))];

    /// <summary>
    /// Adds a comment thread to a cell (Review, New Comment), with its replies. An opened sheet keeps
    /// its own comments and notes, and the new ones are added to them. A cell has a note or a comment.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="comment">The thread.</param>
    /// <returns>Success; Conflict when the cell has a note or a comment; Invalid when the file is Strict OOXML.</returns>
    public Result AddComment(CellAddress cell, Comment comment)
    {
        ArgumentNullException.ThrowIfNull(comment);

        if (CheckDrawable().IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result.Failure(error, status);
        }

        Result added = extras.AddComment(cell, comment, [.. LoadedNotes.Select(loaded => loaded.Cell), .. LoadedComments.Select(loaded => loaded.Cell)]);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>As <see cref="AddComment(CellAddress, Comment)"/>, for a cell in A1 notation such as <c>B2</c>.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="comment">The thread.</param>
    /// <returns>As <see cref="AddComment(CellAddress, Comment)"/>.</returns>
    public Result AddComment(string cell, Comment comment)
    {
        return AddComment(ParseAddress(cell), comment);
    }

    /// <summary>The notes on the sheet: those the file had, then those added with <see cref="AddNote(CellAddress, Note)"/>.</summary>
    public IReadOnlyList<NoteInfo> Notes => [.. LoadedNotes, .. extras.Notes.Select(pair => new NoteInfo(pair.Cell, pair.Note.Text, pair.Note.Author ?? string.Empty))];

    /// <summary>
    /// Adds a note to a cell (Review, New Note). An opened sheet keeps its own notes, and the new
    /// ones are added to them.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="note">The note.</param>
    /// <returns>Success; Conflict when the cell has a note; Invalid when the file is Strict OOXML.</returns>
    public Result AddNote(CellAddress cell, Note note)
    {
        ArgumentNullException.ThrowIfNull(note);

        if (CheckDrawable().IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result.Failure(error, status);
        }

        Result added = extras.AddNote(cell, note, [.. LoadedNotes.Select(loaded => loaded.Cell), .. LoadedComments.Select(loaded => loaded.Cell)]);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>Adds a note to a cell given in A1 notation, such as <c>B2</c>.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="note">The note.</param>
    /// <returns>As <see cref="AddNote(CellAddress, Note)"/>.</returns>
    public Result AddNote(string cell, Note note)
    {
        return AddNote(ParseAddress(cell), note);
    }

    /// <summary>True once cells were merged or unmerged, or rows or columns moved the merged cells: the file's own mergeCells is written again.</summary>
    internal bool MergesChanged { get; set; }

    internal MergeSet Merges => merges;

    /// <summary>The blocks of merged cells, the file's own among them.</summary>
    public IReadOnlyList<CellRange> MergedCells => merges.Ranges;

    /// <summary>Merges a block of cells into one, as Merge &amp; Center does (without the centring). Excel shows the value of the top-left cell; the others are kept in the file but not shown.</summary>
    /// <param name="range">The block, at least two cells.</param>
    /// <returns>Success, or Invalid when the block is one cell or overlaps cells already merged.</returns>
    public Result MergeCells(CellRange range)
    {
        Result added = merges.Add(range);

        if (added.IsSuccess(out _, out _) == true)
        {
            MergesChanged = true;
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>As <see cref="MergeCells(CellRange)"/>, for a block in A1 notation such as <c>A1:C1</c>.</summary>
    /// <param name="range">The block.</param>
    /// <returns>As <see cref="MergeCells(CellRange)"/>.</returns>
    public Result MergeCells(string range)
    {
        return MergeCells(ParseRange(range));
    }

    /// <summary>Unmerges every block of merged cells that overlaps the range, as Unmerge Cells does on a selection.</summary>
    /// <param name="range">The range.</param>
    /// <returns>True when a block was unmerged.</returns>
    public bool UnmergeCells(CellRange range)
    {
        bool removed = merges.Remove(range);

        if (removed == true)
        {
            MergesChanged = true;
            Workbook.MarkChanged();
        }

        return removed;
    }

    /// <summary>As <see cref="UnmergeCells(CellRange)"/>, for a range in A1 notation.</summary>
    /// <param name="range">The range.</param>
    /// <returns>True when a block was unmerged.</returns>
    public bool UnmergeCells(string range)
    {
        return UnmergeCells(ParseRange(range));
    }

    /// <summary>True once <see cref="Protection"/> was set: the file's own sheetProtection is replaced.</summary>
    internal bool ProtectionChanged { get; private set; }

    /// <summary>
    /// Protects the sheet, as Review, Protect Sheet does, or takes the protection away with null.
    /// Null until set; an opened file keeps its own protection until this is set.
    /// </summary>
    public SheetProtection? Protection
    {
        get => protection;
        set
        {
            protection = value;
            ProtectionChanged = true;
            Workbook.MarkChanged();
        }
    }

    /// <summary>True once <see cref="PageSetup"/> was set: the file's own print settings and print names for the sheet are replaced.</summary>
    internal bool PageSetupChanged { get; private set; }

    /// <summary>
    /// How the sheet prints: orientation, paper, scaling, margins, header and footer, print area,
    /// rows repeated on every page and page breaks. Null until set; an opened file keeps its own
    /// print settings until this is set, and setting null takes them away.
    /// </summary>
    public PageSetup? PageSetup
    {
        get => pageSetup;
        set
        {
            pageSetup = value;
            PageSetupChanged = true;
            Workbook.MarkChanged();
        }
    }

    internal RowTable RowEntries => rows;

    /// <summary>The stored cell at a position, without the bounds check of the indexer: the formula engine's way in.</summary>
    internal bool TryGetEntry(int row, int column, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out CellEntry? entry)
    {
        if (rows.TryGetValue(row, out RowEntry? found) == true)
        {
            return found.Cells.TryGetValue(column, out entry);
        }

        entry = null;

        return false;
    }

    /// <summary>The cell at a position. Setting it replaces value, formula and style; use <see cref="SetValue"/> to keep the style.</summary>
    /// <param name="row">The row, 0-based.</param>
    /// <param name="column">The column, 0-based.</param>
    /// <returns>The cell, or an empty cell.</returns>
    public Cell this[int row, int column]
    {
        get
        {
            Check(row, column);

            if (TryGetEntry(row, column, out CellEntry? cell) == true)
            {
                return cell.Cell;
            }

            return Cell.Empty;
        }

        set
        {
            Check(row, column);
            Put(row, column, value);
        }
    }

    /// <summary>The cell at an address in A1 notation, such as <c>C2</c>.</summary>
    /// <param name="reference">The address.</param>
    /// <returns>The cell, or an empty cell.</returns>
    public Cell this[string reference]
    {
        get
        {
            CellAddress address = ParseAddress(reference);

            return this[address.Row, address.Column];
        }

        set
        {
            CellAddress address = ParseAddress(reference);
            this[address.Row, address.Column] = value;
        }
    }

    /// <summary>
    /// Changes a cell's value and keeps its style. A date in a cell without a date format gets
    /// <c>yyyy-mm-dd</c>, so it shows as a date. A formula in the cell is removed.
    /// </summary>
    /// <param name="row">The row, 0-based.</param>
    /// <param name="column">The column, 0-based.</param>
    /// <param name="value">The value.</param>
    public void SetValue(int row, int column, CellValue value)
    {
        Style style = this[row, column].Style;

        if (value.Kind == CellKind.Date && (style.NumberFormat is null || NumberFormats.IsDateFormat(style.NumberFormat) == false))
        {
            style = style with { NumberFormat = CellXml.DefaultFormat(value) };
        }

        Put(row, column, Cell.Of(value).WithStyle(style));
    }

    /// <summary>Puts a formula in a cell and keeps its style. The cached value is cleared until the workbook is recalculated.</summary>
    /// <remarks>Never pass text from a user; see <see cref="Cell.FromFormula(string)"/>.</remarks>
    /// <param name="row">The row, 0-based.</param>
    /// <param name="column">The column, 0-based.</param>
    /// <param name="formula">The formula, with or without a leading <c>=</c>.</param>
    public void SetFormula(int row, int column, string formula)
    {
        Style style = this[row, column].Style;
        Put(row, column, Cell.FromFormula(formula).WithStyle(style));
    }

    /// <summary>Removes a cell's value, formula and style.</summary>
    /// <param name="row">The row, 0-based.</param>
    /// <param name="column">The column, 0-based.</param>
    public void Clear(int row, int column)
    {
        Check(row, column);

        ForgetFormula(row, column);

        if (rows.TryGetValue(row, out RowEntry? entry) == true && entry.Cells.Remove(column) == true)
        {
            if (column + 1 >= columnCount)
            {
                columnCount = -1;
            }

            Workbook.MarkChanged(this, row, column);
        }
    }

    /// <summary>A cell that no longer holds its formula takes its spilled array with it.</summary>
    private void ForgetFormula(int row, int column)
    {
        if (spills.ContainsKey((row, column)) == true)
        {
            // The cells it spilled into become empty, which what reads them must see.
            Workbook.EverythingChanged = true;
            ClearSpill(row, column);
        }

        arrayFormulas.Remove((row, column));
    }

    /// <summary>Sets the width of a column, in characters of the default font.</summary>
    /// <param name="column">The column, 0-based.</param>
    /// <param name="width">The width, 0 to 255.</param>
    public void SetColumnWidth(int column, double width)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, CellAddress.MaxColumns);
        ArgumentOutOfRangeException.ThrowIfNegative(width);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(width, 255);
        columns.SetWidth(column, column, width);
        ColumnsChanged = true;
        Workbook.MarkChanged();
    }

    /// <summary>The width of a column, or null when it has the default width.</summary>
    /// <param name="column">The column, 0-based.</param>
    /// <returns>The width.</returns>
    public double? GetColumnWidth(int column)
    {
        return columns.GetWidth(column);
    }

    /// <summary>Sets the height of a row in points, or back to Excel's own (which fits the contents) with null.</summary>
    /// <param name="row">The row, 0-based.</param>
    /// <param name="height">The height, 0 to 409 points, or null.</param>
    public void SetRowHeight(int row, double? height)
    {
        CheckRow(row, nameof(row));

        if (height is double points && (double.IsFinite(points) == false || points < 0 || points > 409))
        {
            throw new ArgumentOutOfRangeException(nameof(height), height, "A row is 0 to 409 points high.");
        }

        string? value = null;
        string? custom = null;

        if (height is double set)
        {
            value = set.ToString("R", CultureInfo.InvariantCulture);
            custom = "1";
        }

        SetRowAttribute(row, "ht", value);
        SetRowAttribute(row, "customHeight", custom);
        Workbook.MarkChanged();
    }

    /// <summary>The height of a row in points, or null when it has Excel's own.</summary>
    /// <param name="row">The row, 0-based.</param>
    /// <returns>The height.</returns>
    public double? GetRowHeight(int row)
    {
        double? height = null;

        if (GetRowAttribute(row, "customHeight") is "1" or "true" && double.TryParse(GetRowAttribute(row, "ht"), NumberStyles.Float, CultureInfo.InvariantCulture, out double points) == true)
        {
            height = points;
        }

        return height;
    }

    /// <summary>Hides a row, or shows it again.</summary>
    /// <param name="row">The row, 0-based.</param>
    /// <param name="hidden">True to hide it.</param>
    public void SetRowHidden(int row, bool hidden)
    {
        CheckRow(row, nameof(row));
        SetRowAttribute(row, "hidden", Flag(hidden));
        Workbook.MarkChanged();
    }

    /// <summary>Whether a row is hidden.</summary>
    /// <param name="row">The row, 0-based.</param>
    /// <returns>True when it is hidden.</returns>
    public bool IsRowHidden(int row)
    {
        return GetRowAttribute(row, "hidden") is "1" or "true";
    }

    /// <summary>Hides a column, or shows it again.</summary>
    /// <param name="column">The column, 0-based.</param>
    /// <param name="hidden">True to hide it.</param>
    public void SetColumnHidden(int column, bool hidden)
    {
        CheckColumn(column, nameof(column));
        columns.SetAttribute(column, column, "hidden", Flag(hidden));
        ColumnsChanged = true;
        Workbook.MarkChanged();
    }

    /// <summary>Whether a column is hidden.</summary>
    /// <param name="column">The column, 0-based.</param>
    /// <returns>True when it is hidden.</returns>
    public bool IsColumnHidden(int column)
    {
        return columns.GetAttribute(column, "hidden") is "1" or "true";
    }

    /// <summary>
    /// Groups rows, as Data, Group does: their outline level goes up by one (at most 7), and Excel
    /// shows a bar with a − button beside them. Collapsed hides them and puts the + button on the
    /// row under the group, as Excel's summary rows sit below their details.
    /// </summary>
    /// <param name="first">The first row of the group, 0-based.</param>
    /// <param name="last">The last row.</param>
    /// <param name="collapsed">True to hide the rows behind the + button.</param>
    public void GroupRows(int first, int last, bool collapsed = false)
    {
        CheckSpan(first, last, CellAddress.MaxRows, nameof(last));

        for (int row = first; row <= last; row++)
        {
            if (GetRowOutlineLevel(row) >= 7)
            {
                throw new InvalidOperationException($"Row {row + 1} (row {row}) is in 7 groups already, the most Excel has.");
            }
        }

        for (int row = first; row <= last; row++)
        {
            SetRowAttribute(row, "outlineLevel", SheetXml.Text(GetRowOutlineLevel(row) + 1));

            if (collapsed == true)
            {
                SetRowAttribute(row, "hidden", "1");
            }
        }

        if (collapsed == true && last + 1 < CellAddress.MaxRows)
        {
            SetRowAttribute(last + 1, "collapsed", "1");
        }

        OutlineChanged = true;
        Workbook.MarkChanged();
    }

    /// <summary>Takes rows out of one level of grouping. Rows hidden by a collapsed group stay hidden; show them with <see cref="SetRowHidden"/>.</summary>
    /// <param name="first">The first row, 0-based.</param>
    /// <param name="last">The last row.</param>
    public void UngroupRows(int first, int last)
    {
        CheckSpan(first, last, CellAddress.MaxRows, nameof(last));

        for (int row = first; row <= last; row++)
        {
            int level = GetRowOutlineLevel(row);

            if (level > 0)
            {
                SetRowAttribute(row, "outlineLevel", Level(level - 1));
            }
        }

        if (last + 1 < CellAddress.MaxRows && GetRowOutlineLevel(last) == 0)
        {
            SetRowAttribute(last + 1, "collapsed", null);
        }

        OutlineChanged = true;
        Workbook.MarkChanged();
    }

    /// <summary>How many groups a row is in, 0 to 7.</summary>
    /// <param name="row">The row, 0-based.</param>
    /// <returns>The outline level.</returns>
    public int GetRowOutlineLevel(int row)
    {
        int.TryParse(GetRowAttribute(row, "outlineLevel"), NumberStyles.None, CultureInfo.InvariantCulture, out int level);

        return level;
    }

    /// <summary>Groups columns, as Data, Group does; collapsed hides them and puts the + button on the column to their right.</summary>
    /// <param name="first">The first column of the group, 0-based.</param>
    /// <param name="last">The last column.</param>
    /// <param name="collapsed">True to hide the columns behind the + button.</param>
    public void GroupColumns(int first, int last, bool collapsed = false)
    {
        CheckSpan(first, last, CellAddress.MaxColumns, nameof(last));

        for (int column = first; column <= last; column++)
        {
            if (columns.GetOutlineLevel(column) >= 7)
            {
                throw new InvalidOperationException($"Column {CellAddress.ColumnName(column)} (column {column}) is in 7 groups already, the most Excel has.");
            }
        }

        for (int column = first; column <= last; column++)
        {
            columns.SetAttribute(column, column, "outlineLevel", SheetXml.Text(columns.GetOutlineLevel(column) + 1));
        }

        if (collapsed == true)
        {
            columns.SetAttribute(first, last, "hidden", "1");

            if (last + 1 < CellAddress.MaxColumns)
            {
                columns.SetAttribute(last + 1, last + 1, "collapsed", "1");
            }
        }

        ColumnsChanged = true;
        OutlineChanged = true;
        Workbook.MarkChanged();
    }

    /// <summary>Takes columns out of one level of grouping. Columns hidden by a collapsed group stay hidden.</summary>
    /// <param name="first">The first column, 0-based.</param>
    /// <param name="last">The last column.</param>
    public void UngroupColumns(int first, int last)
    {
        CheckSpan(first, last, CellAddress.MaxColumns, nameof(last));

        for (int column = first; column <= last; column++)
        {
            int level = columns.GetOutlineLevel(column);

            if (level > 0)
            {
                columns.SetAttribute(column, column, "outlineLevel", Level(level - 1));
            }
        }

        if (last + 1 < CellAddress.MaxColumns && columns.GetOutlineLevel(last) == 0)
        {
            columns.SetAttribute(last + 1, last + 1, "collapsed", null);
        }

        ColumnsChanged = true;
        OutlineChanged = true;
        Workbook.MarkChanged();
    }

    /// <summary>How many groups a column is in, 0 to 7.</summary>
    /// <param name="column">The column, 0-based.</param>
    /// <returns>The outline level.</returns>
    public int GetColumnOutlineLevel(int column)
    {
        return columns.GetOutlineLevel(column);
    }

    /// <summary>The deepest outline level of the rows and of the columns, for sheetFormatPr.</summary>
    internal (int Rows, int Columns) OutlineLevels()
    {
        int deepest = 0;

        foreach ((int row, RowEntry entry) in rows)
        {
            if (entry.Attributes.Count > 0)
            {
                deepest = Math.Max(deepest, GetRowOutlineLevel(row));
            }
        }

        return (deepest, columns.MaxOutlineLevel());
    }

    private void SetRowAttribute(int row, string name, string? value)
    {
        // SUBTOTAL and AGGREGATE leave out hidden rows.
        if (name == "hidden")
        {
            Workbook.EverythingChanged = true;
        }

        RowEntry entry = GetRow(row);
        List<(string Prefix, string LocalName, string Namespace, string Value)> attributes = [.. entry.Attributes.Where(attribute => attribute.LocalName != name || attribute.Namespace.Length > 0)];

        if (value is not null)
        {
            attributes.Add((string.Empty, name, string.Empty, value));
        }

        entry.Attributes = attributes;
    }

    private string GetRowAttribute(int row, string name)
    {
        if (rows.TryGetValue(row, out RowEntry? entry) == false)
        {
            return string.Empty;
        }

        foreach ((_, string localName, string ns, string value) in entry.Attributes)
        {
            if (localName == name && ns.Length == 0)
            {
                return value;
            }
        }

        return string.Empty;
    }

    private static string? Flag(bool value)
    {
        string? flag = null;

        if (value == true)
        {
            flag = "1";
        }

        return flag;
    }

    private static string? Level(int level)
    {
        string? text = null;

        if (level > 0)
        {
            text = SheetXml.Text(level);
        }

        return text;
    }

    private static void CheckRow(int row, string name)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(row, name);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(row, CellAddress.MaxRows, name);
    }

    private static void CheckColumn(int column, string name)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(column, name);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, CellAddress.MaxColumns, name);
    }

    private static void CheckSpan(int first, int last, int count, string name)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(first);
        ArgumentOutOfRangeException.ThrowIfLessThan(last, first, name);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(last, count, name);
    }

    /// <summary>Keeps the top rows and left columns in view while scrolling. 0 and 0 unfreezes.</summary>
    /// <param name="rows">The number of rows to freeze.</param>
    /// <param name="columns">The number of columns to freeze.</param>
    public void FreezePanes(int rows, int columns = 0)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(rows);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(rows, CellAddress.MaxRows);
        ArgumentOutOfRangeException.ThrowIfNegative(columns);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(columns, CellAddress.MaxColumns);
        frozenRows = rows;
        frozenColumns = columns;
        ClearSplit();
        ViewChanged = true;
        Workbook.MarkChanged();
    }

    /// <summary>
    /// Adds a conditional format to a range. Rules the file already has are kept as they are, and
    /// win over the new ones where both apply.
    /// </summary>
    /// <param name="range">The cells, for example <c>B2:B100</c>.</param>
    /// <param name="format">The rule.</param>
    public void AddConditionalFormat(CellRange range, ConditionalFormat format)
    {
        extras.AddConditionalFormat(range, format);
        Workbook.MarkChanged();
    }

    /// <summary>Adds a conditional format to a range given in A1 notation, such as <c>B2:B100</c>.</summary>
    /// <param name="range">The cells.</param>
    /// <param name="format">The rule.</param>
    public void AddConditionalFormat(string range, ConditionalFormat format)
    {
        AddConditionalFormat(SheetWriter.ParseRange(range), format);
    }

    /// <summary>
    /// Adds a data validation to a range: what may be typed into the cells in Excel. The file's own
    /// rules are kept; where two cover the same cell, Excel uses the first, which is the file's.
    /// </summary>
    /// <param name="range">The cells, for example <c>B2:B100</c>.</param>
    /// <param name="rule">The rule.</param>
    public void AddDataValidation(CellRange range, DataValidation rule)
    {
        extras.AddDataValidation(range, rule);
        Workbook.MarkChanged();
    }

    /// <summary>Adds a data validation to a range given in A1 notation, such as <c>B2:B100</c>.</summary>
    /// <param name="range">The cells.</param>
    /// <param name="rule">The rule.</param>
    public void AddDataValidation(string range, DataValidation rule)
    {
        AddDataValidation(SheetWriter.ParseRange(range), rule);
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
    /// Success; NotFound when the data is on a sheet the workbook does not have; Invalid when the
    /// location is not one row or column, or the data does not pair with it; Conflict when a cell
    /// already has a sparkline added here.
    /// </returns>
    public Result AddSparklines(Sparklines sparklines, CellRange location)
    {
        ArgumentNullException.ThrowIfNull(sparklines);

        if (CheckDrawable().IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result.Failure(error, status);
        }

        Result added = extras.AddSparklines(sparklines, location, Name, name => Workbook.Sheet(name).IsSuccess(out _) == true);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>Adds a group of sparklines in cells given in A1 notation, such as <c>N2:N5</c>.</summary>
    /// <param name="sparklines">The group.</param>
    /// <param name="location">The cells.</param>
    /// <returns>As <see cref="AddSparklines(Sparklines, CellRange)"/>.</returns>
    public Result AddSparklines(Sparklines sparklines, string location)
    {
        return AddSparklines(sparklines, SheetWriter.ParseRange(location));
    }

    /// <summary>
    /// Adds a chart over a block of cells. Charts and pictures the file already has are kept.
    /// The series may refer to any sheet in the workbook.
    /// </summary>
    /// <param name="chart">The chart.</param>
    /// <param name="area">The cells the chart covers, for example <c>E2:L20</c>.</param>
    /// <returns>
    /// Success; NotFound when a series refers to a sheet the workbook does not have; Invalid
    /// when the file is Strict OOXML, which the package does not add drawings to.
    /// </returns>
    public Result AddChart(Chart chart, CellRange area)
    {
        ArgumentNullException.ThrowIfNull(chart);

        if (CheckDrawable().IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result.Failure(error, status);
        }

        Result added = extras.AddChart(chart, area, Name, name => Workbook.Sheet(name).IsSuccess(out _) == true);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>Adds a chart over a block of cells given in A1 notation, such as <c>E2:L20</c>.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="area">The cells the chart covers.</param>
    /// <returns>As <see cref="AddChart(Chart, CellRange)"/>.</returns>
    public Result AddChart(Chart chart, string area)
    {
        return AddChart(chart, SheetWriter.ParseRange(area));
    }

    /// <summary>Puts a picture with its top-left corner at a cell, at its own size times <paramref name="scale"/>.</summary>
    /// <param name="picture">The picture.</param>
    /// <param name="topLeft">The cell.</param>
    /// <param name="scale">1 for the picture's own size (96 pixels to the inch), 0.5 for half.</param>
    /// <returns>Success, or Invalid when the file is Strict OOXML, which the package does not add drawings to.</returns>
    public Result AddPicture(Picture picture, CellAddress topLeft, double scale = 1)
    {
        ArgumentNullException.ThrowIfNull(picture);
        Result drawable = CheckDrawable();

        if (drawable.IsSuccess(out _, out _) == true)
        {
            extras.AddPicture(picture, topLeft, scale);
            Workbook.MarkChanged();
        }

        return drawable;
    }

    /// <summary>Puts a picture over a block of cells, stretched to fill it.</summary>
    /// <param name="picture">The picture.</param>
    /// <param name="area">The cells.</param>
    /// <returns>Success, or Invalid when the file is Strict OOXML, which the package does not add drawings to.</returns>
    public Result AddPicture(Picture picture, CellRange area)
    {
        ArgumentNullException.ThrowIfNull(picture);
        Result drawable = CheckDrawable();

        if (drawable.IsSuccess(out _, out _) == true)
        {
            extras.AddPicture(picture, area);
            Workbook.MarkChanged();
        }

        return drawable;
    }

    /// <summary>
    /// Puts a picture at a cell such as <c>B2</c>, at its own size, or over a range such as
    /// <c>B2:F12</c>, stretched to fill it.
    /// </summary>
    /// <param name="picture">The picture.</param>
    /// <param name="reference">The cell or the range.</param>
    /// <returns>Success, or Invalid when the file is Strict OOXML, which the package does not add drawings to.</returns>
    public Result AddPicture(Picture picture, string reference)
    {
        CellRange range = SheetWriter.ParseRange(reference);

        if (reference.Contains(':', StringComparison.Ordinal) == true)
        {
            return AddPicture(picture, range);
        }

        return AddPicture(picture, range.First);
    }

    /// <summary>
    /// How the sheet looks in Excel: gridlines, headers, zoom, tab colour, selected cell and
    /// direction. An opened file's view is read into it; setting it rewrites only what changed.
    /// </summary>
    public SheetView View
    {
        get => view;
        set
        {
            ArgumentNullException.ThrowIfNull(value);

            if (string.Equals(view.TabColor, value.TabColor, StringComparison.Ordinal) == false)
            {
                TabColorChanged = true;
            }

            if ((view with { TabColor = null }).Equals(value with { TabColor = null }) == false)
            {
                ViewChanged = true;
            }

            view = value;
            Workbook.MarkChanged();
        }
    }

    /// <summary>Adds a chart at a place on the sheet, which stays put when rows and columns change size.</summary>
    /// <param name="chart">The chart.</param>
    /// <param name="bounds">The place, for example <c>DrawingBounds.FromPoints(20, 20, 360, 220)</c>.</param>
    /// <returns>As <see cref="AddChart(Chart, CellRange)"/>.</returns>
    public Result AddChart(Chart chart, DrawingBounds bounds)
    {
        ArgumentNullException.ThrowIfNull(chart);

        if (CheckDrawable().IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result.Failure(error, status);
        }

        Result added = extras.AddChart(chart, DrawingAnchor.At(bounds), Name, name => Workbook.Sheet(name).IsSuccess(out _) == true);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>Puts a picture at a place on the sheet, stretched to fill it.</summary>
    /// <param name="picture">The picture.</param>
    /// <param name="bounds">The place.</param>
    /// <returns>Success, or Invalid when the file is Strict OOXML, which the package does not add drawings to.</returns>
    public Result AddPicture(Picture picture, DrawingBounds bounds)
    {
        ArgumentNullException.ThrowIfNull(picture);

        return AddDrawing(() => extras.AddPicture(picture, bounds));
    }

    /// <summary>Adds a shape over a block of cells; it stretches when they change size.</summary>
    /// <param name="shape">The shape.</param>
    /// <param name="area">The cells.</param>
    /// <returns>Success, or Invalid when the file is Strict OOXML, which the package does not add drawings to.</returns>
    public Result AddShape(Shape shape, CellRange area)
    {
        ArgumentNullException.ThrowIfNull(shape);

        return AddDrawing(() => extras.AddShape(shape, DrawingAnchor.Over(area)));
    }

    /// <summary>Adds a shape over a block of cells given in A1 notation, such as <c>B2:D6</c>.</summary>
    /// <param name="shape">The shape.</param>
    /// <param name="area">The cells.</param>
    /// <returns>As <see cref="AddShape(Shape, CellRange)"/>.</returns>
    public Result AddShape(Shape shape, string area)
    {
        return AddShape(shape, SheetWriter.ParseRange(area));
    }

    /// <summary>Adds a shape at a place on the sheet, which stays put when rows and columns change size.</summary>
    /// <param name="shape">The shape.</param>
    /// <param name="bounds">The place, for example <c>DrawingBounds.FromPoints(20, 20, 160, 90)</c>.</param>
    /// <returns>As <see cref="AddShape(Shape, CellRange)"/>.</returns>
    public Result AddShape(Shape shape, DrawingBounds bounds)
    {
        ArgumentNullException.ThrowIfNull(shape);

        return AddDrawing(() => extras.AddShape(shape, DrawingAnchor.At(bounds)));
    }

    /// <summary>Adds a group of shapes and pictures over a block of cells, scaled to fill it.</summary>
    /// <param name="group">The group.</param>
    /// <param name="area">The cells.</param>
    /// <returns>Success, or Invalid when the file is Strict OOXML, which the package does not add drawings to.</returns>
    public Result AddGroup(ShapeGroup group, CellRange area)
    {
        ArgumentNullException.ThrowIfNull(group);

        return AddDrawing(() => extras.AddGroup(group, DrawingAnchor.Over(area)));
    }

    /// <summary>Adds a group of shapes and pictures over a block of cells given in A1 notation.</summary>
    /// <param name="group">The group.</param>
    /// <param name="area">The cells.</param>
    /// <returns>As <see cref="AddGroup(ShapeGroup, CellRange)"/>.</returns>
    public Result AddGroup(ShapeGroup group, string area)
    {
        return AddGroup(group, SheetWriter.ParseRange(area));
    }

    /// <summary>Adds a group of shapes and pictures at a place on the sheet, scaled to fill it.</summary>
    /// <param name="group">The group.</param>
    /// <param name="bounds">The place.</param>
    /// <returns>As <see cref="AddGroup(ShapeGroup, CellRange)"/>.</returns>
    public Result AddGroup(ShapeGroup group, DrawingBounds bounds)
    {
        ArgumentNullException.ThrowIfNull(group);

        return AddDrawing(() => extras.AddGroup(group, DrawingAnchor.At(bounds)));
    }

    /// <summary>
    /// Makes a cell a link to another cell in the workbook or to a web address. The cell keeps its
    /// value and style. The file's own links are kept, except one on the same cell, which this
    /// replaces.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="link">Where a click goes.</param>
    /// <returns>Success, or Invalid when the file is Strict OOXML, which the package does not add links to.</returns>
    public Result AddHyperlink(CellAddress cell, Hyperlink link)
    {
        ArgumentNullException.ThrowIfNull(link);

        return AddDrawing(() => extras.AddHyperlink(cell, link));
    }

    /// <summary>Makes a cell given in A1 notation, such as <c>B2</c>, a link.</summary>
    /// <param name="cell">The cell.</param>
    /// <param name="link">Where a click goes.</param>
    /// <returns>As <see cref="AddHyperlink(CellAddress, Hyperlink)"/>.</returns>
    public Result AddHyperlink(string cell, Hyperlink link)
    {
        return AddHyperlink(ParseAddress(cell), link);
    }

    internal bool TabColorChanged { get; private set; }

    private Result AddDrawing(Action add)
    {
        Result drawable = CheckDrawable();

        if (drawable.IsSuccess(out _, out _) == true)
        {
            add();
            Workbook.MarkChanged();
        }

        return drawable;
    }

    /// <summary>
    /// Adds a pivot table with the top-left corner of its report at a cell (its Filters area,
    /// when it has filter fields, then a blank row and the table). The package calculates it
    /// from the source cells and writes it into this sheet's cells, so formulas and GETPIVOTDATA
    /// can read it, and again when the workbook is recalculated or saved. The file gets the pivot
    /// cache with the source data and refreshOnLoad, so Excel shows the table as it is and
    /// refreshes it when it opens the file. Pivot tables on the same source share a cache. A
    /// source whose heading is emptied after the table was added makes saving throw
    /// InvalidOperationException, as a pivot cache cannot be written without field names.
    /// </summary>
    /// <param name="pivotTable">The pivot table.</param>
    /// <param name="topLeft">The top-left cell of the report.</param>
    /// <returns>
    /// Success; NotFound when the source sheet, table or a field does not exist; Conflict when
    /// the sheet has a pivot table of that name, or the report would overlap another pivot table
    /// or its own source; Invalid when a heading of the source is empty, the table would not fit
    /// on the sheet, or the file is Strict OOXML.
    /// </returns>
    public Result AddPivotTable(PivotTable pivotTable, CellAddress topLeft)
    {
        ArgumentNullException.ThrowIfNull(pivotTable);

        if (CheckDrawable().IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result.Failure(error, status);
        }

        Result added = Workbook.Pivots.Add(this, pivotTable, topLeft);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>Adds a pivot table with the top-left corner of its report at a cell given in A1 notation, such as <c>A3</c>.</summary>
    /// <param name="pivotTable">The pivot table.</param>
    /// <param name="topLeft">The top-left cell of the report.</param>
    /// <returns>As <see cref="AddPivotTable(PivotTable, CellAddress)"/>.</returns>
    public Result AddPivotTable(PivotTable pivotTable, string topLeft)
    {
        return AddPivotTable(pivotTable, ParseAddress(topLeft));
    }

    /// <summary>
    /// Makes a block of cells an Excel table, as Insert, Table does: the first row holds the
    /// headings (unless <see cref="Table.HeaderRow"/> is false), and the rows under it are the
    /// data. Headings are kept as text; an empty one becomes Column1, Column2 …, and a repeated
    /// one gets a number, as in Excel. A table with <see cref="Table.Totals"/> gets a totals row
    /// under the range, with SUBTOTAL formulas. Formulas can refer to the table at once
    /// (<c>Sales[Amount]</c>, or <see cref="Fx.Table(string)"/>), and so can a pivot table
    /// added after it. A heading changed later is read again when the workbook is recalculated
    /// or saved; formulas that named the old heading then give #REF!.
    /// </summary>
    /// <param name="table">The table.</param>
    /// <param name="range">The headings and the data, for example <c>A1:D20</c>.</param>
    /// <returns>
    /// Success; Conflict when the workbook has a table or defined name of that name, or the table
    /// would overlap another table, a pivot table, a non-empty cell where the totals row goes, or
    /// the sheet's own filter (<see cref="AutoFilter"/>); NotFound when a column of
    /// <see cref="Table.Totals"/> is not a heading; Invalid when the range has no row of data, a
    /// heading is a formula, the totals row would be under the last row, or the file is Strict OOXML.
    /// </returns>
    public Result AddTable(Table table, CellRange range)
    {
        ArgumentNullException.ThrowIfNull(table);

        if (CheckDrawable().IsFailure(out string? error, out ResultStatus status) == true)
        {
            return Result.Failure(error, status);
        }

        Result added = Workbook.TableList.Add(this, table, range);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.EverythingChanged = true;
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>Makes a block of cells given in A1 notation, such as <c>A1:D20</c>, an Excel table.</summary>
    /// <param name="table">The table.</param>
    /// <param name="range">The headings and the data.</param>
    /// <returns>As <see cref="AddTable(Table, CellRange)"/>.</returns>
    public Result AddTable(Table table, string range)
    {
        return AddTable(table, SheetWriter.ParseRange(range));
    }

    /// <summary>
    /// Adds a slicer over a block of cells. It filters the pivot tables it names, which must have
    /// been added with <see cref="AddPivotTable(PivotTable, CellAddress)"/> and share a source;
    /// they are rendered again with the items it selects. A second slicer on the same field of
    /// the same source shares the first one's selection, as in Excel.
    /// </summary>
    /// <param name="slicer">The slicer.</param>
    /// <param name="area">The cells it covers, for example <c>B2:H4</c>.</param>
    /// <returns>
    /// Success; NotFound when a pivot table, the field or a selected item does not exist;
    /// Conflict when the name is taken or another slicer on the field selects other items;
    /// Invalid when the pivot tables have different sources or the file is Strict OOXML.
    /// </returns>
    public Result AddSlicer(Slicer slicer, CellRange area)
    {
        ArgumentNullException.ThrowIfNull(slicer);
        Result added = Workbook.Pivots.AddSlicer(this, slicer, area);

        if (added.IsSuccess(out _, out _) == true)
        {
            Workbook.MarkChanged();
        }

        return added;
    }

    /// <summary>Adds a slicer over a block of cells given in A1 notation, such as <c>B2:H4</c>.</summary>
    /// <param name="slicer">The slicer.</param>
    /// <param name="area">The cells it covers.</param>
    /// <returns>As <see cref="AddSlicer(Slicer, CellRange)"/>.</returns>
    public Result AddSlicer(Slicer slicer, string area)
    {
        return AddSlicer(slicer, SheetWriter.ParseRange(area));
    }

    internal SheetExtras Extras => extras;

    /// <summary>
    /// A Strict OOXML file has its own namespaces for drawings and charts as well. Parts written
    /// with the transitional ones would make a package that is neither, so none are added.
    /// </summary>
    internal Result CheckDrawable()
    {
        if (Source is not null && string.Equals(Source.Namespace, Ooxml.SpreadsheetNamespace, StringComparison.Ordinal) == false)
        {
            return Result.Invalid($"The sheet '{Name}' is in a Strict OOXML file. Charts and pictures can be added to transitional files only; save it as an ordinary .xlsx in Excel first.");
        }

        return Result.Success();
    }

    /// <summary>Stores a cell read from the file, with its original XML so that it is written back unchanged.</summary>
    internal void Load(int row, int column, CellEntry entry)
    {
        GetRow(row).Cells[column] = entry;
        CellAdded(column);
    }

    internal RowEntry GetRow(int row)
    {
        if (rows.TryGetValue(row, out RowEntry? entry) == false)
        {
            entry = new RowEntry(new CellRow());
            rows.Add(row, entry);
        }

        rowCount = Math.Max(rowCount, row + 1);

        return entry;
    }

    /// <summary>Sets a calculated value on a formula cell, keeping its formula and style.</summary>
    internal void SetCalculated(int row, int column, CellValue value)
    {
        if (rows.TryGetValue(row, out RowEntry? entry) == false || entry.Cells.TryGetValue(column, out CellEntry? cell) == false || cell.Cell.Formula is null)
        {
            return;
        }

        if (cell.Cell.Value.Equals(value) == true)
        {
            return;
        }

        entry.Cells[column] = new CellEntry(Cell.Create(value, cell.Cell.Formula, cell.Cell.Style, cell.Cell.Dynamic, cell.Cell.Shared), null, cell.StyleIndex, cell.StyleFromFile);
    }

    /// <summary>The dynamic arrays that spill: the anchor (the formula's cell) and the last cell of the range.</summary>
    internal IReadOnlyDictionary<(int Row, int Column), (int LastRow, int LastColumn)> Spills => spills;

    /// <summary>
    /// Whether the formula in a cell is written as a dynamic array formula: it spills, or it
    /// works on arrays though its result is one value (SUM(A1:A5*B1:B5)), which Excel would
    /// otherwise read as an older formula and intersect.
    /// </summary>
    internal bool IsArrayFormula(int row, int column)
    {
        return spills.ContainsKey((row, column)) == true || arrayFormulas.Contains((row, column)) == true;
    }

    /// <summary>Whether any formula of the sheet is written as a dynamic array formula.</summary>
    internal bool HasArrayFormulas => spills.Count > 0 || arrayFormulas.Count > 0;

    internal void SetArrayFormula(int row, int column, bool isArray)
    {
        if (isArray == true)
        {
            arrayFormulas.Add((row, column));
        }
        else
        {
            arrayFormulas.Remove((row, column));
        }
    }

    /// <summary>
    /// Whether an array from the anchor to the last cell can spill: inside the sheet, and every
    /// cell but the anchor empty or already this anchor's. A cell with only formatting is empty.
    /// </summary>
    internal bool CanSpill(int row, int column, int lastRow, int lastColumn)
    {
        if (lastRow >= CellAddress.MaxRows || lastColumn >= CellAddress.MaxColumns)
        {
            return false;
        }

        foreach ((int rowIndex, RowEntry entry) in rows.Between(row, lastRow))
        {
            foreach ((int columnIndex, CellEntry cell) in entry.Cells.Between(column, lastColumn))
            {
                if ((rowIndex == row && columnIndex == column) || cell.SpillAnchor == (row, column))
                {
                    continue;
                }

                if (cell.Cell.Value.IsEmpty == false || cell.Cell.Formula is not null)
                {
                    return false;
                }
            }
        }

        return true;
    }

    /// <summary>
    /// Writes the values of a spilled array into the cells after the anchor, which keep their own
    /// formatting. A cell that already holds the same value of the same anchor is left as it is,
    /// so that an unchanged array is written back as it was read.
    /// </summary>
    internal void Spill(int row, int column, CellValue[,] values)
    {
        int lastRow = row + values.GetLength(0) - 1;
        int lastColumn = column + values.GetLength(1) - 1;

        if (spills.TryGetValue((row, column), out (int LastRow, int LastColumn) old) == true && old != (lastRow, lastColumn))
        {
            ClearSpill(row, column);
        }

        for (int rowIndex = row; rowIndex <= lastRow; rowIndex++)
        {
            for (int columnIndex = column; columnIndex <= lastColumn; columnIndex++)
            {
                if (rowIndex == row && columnIndex == column)
                {
                    continue;
                }

                CellValue value = values[rowIndex - row, columnIndex - column];
                CellEntry? existing = null;

                if (rows.TryGetValue(rowIndex, out RowEntry? rowEntry) == true)
                {
                    rowEntry.Cells.TryGetValue(columnIndex, out existing);
                }

                if (existing is not null && existing.SpillAnchor == (row, column) && existing.Cell.Value.Equals(value) == true)
                {
                    continue;
                }

                Style style = Style.Default;
                int styleIndex = 0;
                bool styleFromFile = false;

                if (existing is not null)
                {
                    style = existing.Cell.Style;
                    styleIndex = existing.StyleIndex;
                    styleFromFile = existing.StyleFromFile;
                }

                GetRow(rowIndex).Cells[columnIndex] = new CellEntry(Cell.Create(value, null, style), null, styleIndex, styleFromFile) { SpillAnchor = (row, column) };

                CellAdded(columnIndex);
            }
        }

        spills[(row, column)] = (lastRow, lastColumn);
    }

    /// <summary>Takes a spilled array out of its cells (they keep their formatting) when the formula no longer spills.</summary>
    internal void ClearSpill(int row, int column)
    {
        if (spills.Remove((row, column), out (int LastRow, int LastColumn) end) == false)
        {
            return;
        }

        foreach ((int rowIndex, RowEntry entry) in rows.Between(row, end.LastRow).ToList())
        {
            foreach ((int columnIndex, CellEntry cell) in entry.Cells.Between(column, end.LastColumn).ToList())
            {
                if (cell.SpillAnchor != (row, column))
                {
                    continue;
                }

                if (cell.Cell.Style.IsDefault == true)
                {
                    entry.Cells.Remove(columnIndex);
                }
                else
                {
                    entry.Cells[columnIndex] = new CellEntry(Cell.Create(CellValue.Empty, null, cell.Cell.Style), null, cell.StyleIndex, cell.StyleFromFile);
                }
            }
        }

        columnCount = -1;
    }

    /// <summary>Registers a spill read from a file: the cells of the range after the anchor are its values.</summary>
    internal void LoadSpill(int row, int column, int lastRow, int lastColumn)
    {
        foreach ((int rowIndex, RowEntry entry) in rows.Between(row, lastRow))
        {
            foreach ((int columnIndex, CellEntry cell) in entry.Cells.Between(column, lastColumn).ToList())
            {
                if ((rowIndex != row || columnIndex != column) && cell.Cell.Formula is null)
                {
                    entry.Cells[columnIndex] = cell with { SpillAnchor = (row, column) };
                }
            }
        }

        spills[(row, column)] = (lastRow, lastColumn);
    }

    /// <summary>
    /// Replaces every formula that refers to another workbook or a DDE link by the value it last
    /// had, keeping the cell's style, for <see cref="Workbook.RemoveActiveContent"/>.
    /// </summary>
    internal void ReplaceExternalFormulas()
    {
        ReplaceFormulas(ActiveContentRules.HasExternalReference);
    }

    /// <summary>Replaces every formula that matches by the value it last had, keeping the cell's style.</summary>
    internal void ReplaceFormulas(Func<string, bool> matches)
    {
        List<(RowEntry Row, int RowIndex, int Column, CellEntry Entry)> found = [];

        foreach ((int rowIndex, RowEntry row) in rows)
        {
            foreach ((int column, CellEntry cell) in row.Cells)
            {
                if (cell.Cell.Formula is string formula && matches(formula) == true)
                {
                    found.Add((row, rowIndex, column, cell));
                }
            }
        }

        foreach ((RowEntry row, int rowIndex, int column, CellEntry cell) in found)
        {
            row.Cells[column] = new CellEntry(Cell.Create(cell.Cell.Value, null, cell.Cell.Style), null, cell.StyleIndex, cell.StyleFromFile);
            Workbook.MarkChanged(this, rowIndex, column);
        }
    }

    private void Put(int row, int column, Cell value)
    {
        CellEntry? old = null;

        if (rows.TryGetValue(row, out RowEntry? existing) == true)
        {
            existing.Cells.TryGetValue(column, out old);
        }

        if (old is not null && old.Cell.Equals(value) == true && old.SpillAnchor is null)
        {
            return;
        }

        ForgetFormula(row, column);

        if (value.IsEmpty == true)
        {
            Clear(row, column);

            return;
        }

        // A cell that keeps the style it was read with keeps its index in the file, which also
        // keeps what Style does not describe, such as borders.
        bool keepStyle = old is not null && old.StyleFromFile == true && old.Cell.Style.Equals(value.Style) == true;
        int styleIndex = 0;

        if (keepStyle == true)
        {
            styleIndex = old!.StyleIndex;
        }

        GetRow(row).Cells[column] = new CellEntry(value, null, styleIndex, keepStyle);
        CellAdded(column);
        Workbook.MarkChanged(this, row, column);
    }

    private static Row Snapshot(int index, RowEntry row)
    {
        int width = 0;

        if (row.Cells.Count > 0)
        {
            width = row.Cells.LastColumn + 1;
        }

        Cell[] cells = new Cell[width];

        foreach ((int column, CellEntry cell) in row.Cells)
        {
            cells[column] = cell.Cell;
        }

        return new Row(index, cells);
    }

    private static CellRange ParseRange(string range)
    {
        ArgumentNullException.ThrowIfNull(range);

        if (CellRange.TryParse(range, out CellRange parsed) == false)
        {
            throw new ArgumentException($"'{range}' is not a range such as A1:C1.", nameof(range));
        }

        return parsed;
    }

    private static CellAddress ParseAddress(string reference)
    {
        if (CellAddress.TryParse(reference, out CellAddress address) == false)
        {
            throw new ArgumentException($"'{reference}' is not a cell address. Expected a reference such as A1.", nameof(reference));
        }

        return address;
    }

    private static void Check(int row, int column)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(row);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(row, CellAddress.MaxRows);
        ArgumentOutOfRangeException.ThrowIfNegative(column);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(column, CellAddress.MaxColumns);
    }
}

/// <summary>
/// A cell in the document model. <see cref="RawXml"/> is the cell's &lt;c&gt; element exactly as it
/// was in the file, kept while the cell is unchanged so that it is written back byte for byte.
/// </summary>
internal sealed record CellEntry(Cell Cell, string? RawXml, int StyleIndex, bool StyleFromFile)
{
    /// <summary>For a cell a dynamic array spilled into: the anchor, the cell with the formula.</summary>
    public (int Row, int Column)? SpillAnchor { get; init; }
}

/// <summary>A row: its cells, and the row's own attributes from the file (height, hidden, style ...).</summary>
internal sealed record RowEntry(CellRow Cells)
{
    public IReadOnlyList<(string Prefix, string LocalName, string Namespace, string Value)> Attributes { get; set; } = [];
}

/// <summary>Where an opened sheet came from, and the settings read from it.</summary>
internal sealed record SheetSource(
    string Path,
    string RelationshipId,
    int SheetId,
    string Namespace,
    IReadOnlyList<ColumnRange> Columns,
    int FrozenRows,
    int FrozenColumns,
    bool AutoFilter,
    SheetVisibility Visibility,
    bool TabSelected)
{
    /// <summary>The names of the elements directly in the sheet part.</summary>
    public IReadOnlySet<string> Elements { get; init; } = new HashSet<string>(StringComparer.Ordinal);

    /// <summary>The view read from the first sheetView and the tab colour from sheetPr.</summary>
    public SheetView View { get; init; } = SheetView.Default;

    /// <summary>Whether summary rows are below their details: outlinePr summaryBelow.</summary>
    public bool SummaryBelow { get; init; } = true;

    /// <summary>The range of the sheet's autoFilter, whose hidden rows are filtered out.</summary>
    public CellRange? FilterRange { get; init; }

    /// <summary>A split of the window that is not frozen: the pane's xSplit and ySplit in twips.</summary>
    public (double X, double Y) Split { get; init; }
}
