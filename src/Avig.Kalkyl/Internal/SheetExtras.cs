using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// A range, optionally on a named sheet, as a chart series refers to it: <c>B2:B13</c>,
/// <c>Data!B2:B13</c> or <c>'Sales 2026'!B2:B13</c>.
/// </summary>
internal readonly record struct SheetReference(string? Sheet, CellRange Range)
{
    /// <summary>Parses a reference, or throws ArgumentException: references are written by the programmer.</summary>
    public static SheetReference Parse(string text, string parameter)
    {
        string? sheet = null;
        string range = text.Trim();
        int bang = range.LastIndexOf('!');

        if (bang >= 0)
        {
            sheet = range[..bang];
            range = range[(bang + 1)..];

            if (sheet.Length >= 2 && sheet.StartsWith('\'') == true && sheet.EndsWith('\'') == true)
            {
                sheet = sheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
            }

            if (XlsxWriter.ValidateName(sheet).IsFailure(out string? error, out ResultStatus _) == true)
            {
                throw new ArgumentException($"'{text}' does not name a sheet Excel accepts: {error}", parameter);
            }
        }

        if (CellRange.TryParse(range, out CellRange parsed) == false)
        {
            throw new ArgumentException($"'{text}' is not a cell range. Expected a range such as B2:B13 or 'Sales 2026'!B2:B13.", parameter);
        }

        return new SheetReference(sheet, parsed);
    }

    /// <summary>Parses a reference a file holds (dollar signs allowed), or false.</summary>
    public static bool TryParse(string text, out SheetReference reference)
    {
        reference = default;
        string? sheet = null;
        string range = text.Trim();
        int bang = range.LastIndexOf('!');

        if (bang >= 0)
        {
            sheet = range[..bang];
            range = range[(bang + 1)..];

            if (sheet.Length >= 2 && sheet.StartsWith('\'') == true && sheet.EndsWith('\'') == true)
            {
                sheet = sheet[1..^1].Replace("''", "'", StringComparison.Ordinal);
            }

            if (XlsxWriter.ValidateName(sheet).IsFailure(out _, out ResultStatus _) == true)
            {
                return false;
            }
        }

        if (CellRange.TryParse(range.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange parsed) == false)
        {
            return false;
        }

        reference = new SheetReference(sheet, parsed);

        return true;
    }

    /// <summary>The reference as a chart stores it: <c>'Sheet'!$B$2:$B$13</c>.</summary>
    public string ToFormula(string ownSheet)
    {
        string name = Sheet ?? ownSheet;

        return "'" + name.Replace("'", "''", StringComparison.Ordinal) + "'!" + Range.ToAbsolute();
    }
}

/// <summary>
/// Where a drawing sits: across a block of cells, at a cell with a size in EMU, or, when
/// <see cref="Absolute"/> is set, at a place on the sheet regardless of the cells.
/// </summary>
internal readonly record struct DrawingAnchor(CellAddress From, CellRange? Area, long Width, long Height)
{
    public DrawingBounds? Absolute { get; init; }

    public static DrawingAnchor At(DrawingBounds bounds)
    {
        return new DrawingAnchor(default, null, bounds.Width.Emu, bounds.Height.Emu) { Absolute = bounds };
    }

    public static DrawingAnchor Over(CellRange area)
    {
        return new DrawingAnchor(area.First, area, 0, 0);
    }
}

/// <summary>A chart, a picture, a shape or a group on a sheet; a chart comes with its chart part, the series' references already resolved to formulas.</summary>
internal sealed record DrawingItem(Chart? Chart, ChartSpace? ChartSpace, Picture? Picture, DrawingAnchor Anchor)
{
    public Shape? Shape { get; init; }

    public ShapeGroup? Group { get; init; }

    /// <summary>The name of the slicer the anchor holds, when it holds one rather than a chart, a picture, a shape or a group.</summary>
    public string? Slicer { get; init; }
}

/// <summary>
/// The conditional formats, charts and pictures added to one sheet. Shared by
/// <see cref="SheetWriter"/> and <see cref="Worksheet"/>, which check the same things.
/// </summary>
internal sealed class SheetExtras
{
    /// <summary>EMU per pixel at 96 DPI, the size Excel gives a picture inserted at 100 %.</summary>
    public const long EmuPerPixel = 9525;

    private readonly List<(CellRange Range, ConditionalFormat Format)> conditionalFormats = [];
    private readonly List<DrawingItem> drawings = [];
    private readonly List<(CellAddress Cell, Hyperlink Link)> hyperlinks = [];
    private readonly List<SparklineGroupModel> sparklines = [];
    private readonly List<(CellAddress Cell, Note Note)> notes = [];
    private readonly List<(CellAddress Cell, Comment Comment, Guid Id)> comments = [];
    private readonly List<(CellRange Range, DataValidation Rule)> validations = [];

    public IReadOnlyList<(CellRange Range, ConditionalFormat Format)> ConditionalFormats => conditionalFormats;

    /// <summary>The data validations added to the sheet, in the order they were added.</summary>
    public IReadOnlyList<(CellRange Range, DataValidation Rule)> Validations => validations;

    /// <summary>Adds a data validation.</summary>
    public void AddDataValidation(CellRange range, DataValidation rule)
    {
        ArgumentNullException.ThrowIfNull(rule);
        rule.Validate();

        if (validations.Count >= DataValidationXml.MaxPerSheet)
        {
            throw new InvalidOperationException($"A sheet holds at most {DataValidationXml.MaxPerSheet} data validations in Excel.");
        }

        validations.Add((range, rule));
    }

    /// <summary>The pictures, charts and shapes added with this name taken away; how many went.</summary>
    public int RemoveDrawings(string name)
    {
        return drawings.RemoveAll(item => string.Equals(DrawingName(item), name, StringComparison.OrdinalIgnoreCase) == true);
    }

    /// <summary>The pictures, charts and shapes added with this name drawn over the area; how many moved.</summary>
    public int MoveDrawings(string name, CellRange area)
    {
        int moved = 0;

        for (int index = 0; index < drawings.Count; index++)
        {
            if (string.Equals(DrawingName(drawings[index]), name, StringComparison.OrdinalIgnoreCase) == true)
            {
                drawings[index] = drawings[index] with { Anchor = DrawingAnchor.Over(area) };

                moved++;
            }
        }

        return moved;
    }

    /// <summary>The name a drawing added here has: the shape's, the group's or the slicer's; empty for a chart or a picture.</summary>
    public static string DrawingName(DrawingItem item)
    {
        return item.Shape?.Name ?? item.Slicer ?? string.Empty;
    }

    /// <summary>The notes added on cells inside a range taken away; how many went.</summary>
    public int RemoveNotesIn(CellRange range)
    {
        return notes.RemoveAll(note => range.Contains(note.Cell) == true);
    }

    /// <summary>The comment threads added on cells inside a range taken away; how many went.</summary>
    public int RemoveCommentsIn(CellRange range)
    {
        return comments.RemoveAll(comment => range.Contains(comment.Cell) == true);
    }

    /// <summary>The links added on cells inside a range taken away; how many went.</summary>
    public int RemoveHyperlinksIn(CellRange range)
    {
        return hyperlinks.RemoveAll(link => range.Contains(link.Cell) == true);
    }

    /// <summary>The range taken out of the conditional formats added, as Excel's Clear Rules from Selected Cells; a rule left with no cells goes.</summary>
    public void ClearConditionalFormats(CellRange range)
    {
        List<(CellRange Range, ConditionalFormat Format)> kept = [.. conditionalFormats.SelectMany(rule => FormulaMover.Subtract(rule.Range, range).Select(piece => (piece, rule.Format)))];
        conditionalFormats.Clear();
        conditionalFormats.AddRange(kept);
    }

    /// <summary>Replaces a conditional format added, or takes it away when <paramref name="format"/> is null.</summary>
    public void ReplaceConditionalFormat(int index, CellRange range, ConditionalFormat? format)
    {
        if (format is null)
        {
            conditionalFormats.RemoveAt(index);
        }
        else
        {
            conditionalFormats[index] = (range, format);
        }
    }

    /// <summary>Replaces a data validation added, or takes it away when <paramref name="rule"/> is null.</summary>
    public void ReplaceValidation(int index, CellRange range, DataValidation? rule)
    {
        if (rule is null)
        {
            validations.RemoveAt(index);
        }
        else
        {
            validations[index] = (range, rule);
        }
    }

    /// <summary>The range taken out of the data validations added, as Excel's Clear All on those cells.</summary>
    public void ClearValidations(CellRange range)
    {
        List<(CellRange Range, DataValidation Rule)> kept = [.. validations.SelectMany(rule => FormulaMover.Subtract(rule.Range, range).Select(piece => (piece, rule.Rule)))];
        validations.Clear();
        validations.AddRange(kept);
    }

    /// <summary>The notes and links on cells inside a range, moved where the cells went (a sort).</summary>
    public void MoveCellsWithin(CellRange range, Func<CellAddress, CellAddress> move)
    {
        bool Inside(CellAddress cell) => cell.Row >= range.First.Row && cell.Row <= range.Last.Row && cell.Column >= range.First.Column && cell.Column <= range.Last.Column;

        for (int index = 0; index < notes.Count; index++)
        {
            if (Inside(notes[index].Cell) == true)
            {
                notes[index] = (move(notes[index].Cell), notes[index].Note);
            }
        }

        for (int index = 0; index < comments.Count; index++)
        {
            if (Inside(comments[index].Cell) == true)
            {
                comments[index] = comments[index] with { Cell = move(comments[index].Cell) };
            }
        }

        for (int index = 0; index < hyperlinks.Count; index++)
        {
            if (Inside(hyperlinks[index].Cell) == true)
            {
                hyperlinks[index] = (move(hyperlinks[index].Cell), hyperlinks[index].Link);
            }
        }
    }

    /// <summary>Takes everything another sheet's extras hold, for a copy of the sheet: the items are immutable, the sparkline groups are copied.</summary>
    public void CopyFrom(SheetExtras other, string from, string to)
    {
        conditionalFormats.AddRange(other.conditionalFormats);
        validations.AddRange(other.validations);
        drawings.AddRange(other.drawings);
        hyperlinks.AddRange(other.hyperlinks);
        notes.AddRange(other.notes);
        comments.AddRange(other.comments.Select(item => item with { Id = Guid.NewGuid() }));

        // The copy's sparklines show the copy's cells, as in Excel.
        sparklines.AddRange(other.sparklines.Select(group => group with { Items = [.. group.Items.Select(item => (SheetNames.Rename(item.Data, from, to), item.Cell))] }));
    }

    /// <summary>
    /// Follows rows or columns inserted or deleted. Formulas (rule arguments, sparkline data) that
    /// refer to the changed sheet move on any sheet; when <paramref name="cellsToo"/> is set this is
    /// the changed sheet, and the rules' ranges, the links, the sparklines' cells and the notes move
    /// too, and those whose cells are deleted go.
    /// </summary>
    public void Move(FormulaMover.Change change, string ownSheet, bool cellsToo)
    {
        for (int index = conditionalFormats.Count - 1; index >= 0; index--)
        {
            (CellRange range, ConditionalFormat format) = conditionalFormats[index];
            CellAddress first = range.First;
            CellAddress left = first;

            if (cellsToo == true)
            {
                left = FormulaMover.FirstLeft(range, change);
            }

            if (cellsToo == true && FormulaMover.TryMoveRange(range, change, out range) == false)
            {
                conditionalFormats.RemoveAt(index);

                continue;
            }

            if (format.Arguments.Count > 0)
            {
                format = format.WithArguments([.. format.Arguments.Select(argument => FormulaMover.Move(FormulaMover.Rewritten(argument, first, left), ownSheet, change))]);
            }

            conditionalFormats[index] = (range, format);
        }

        for (int index = validations.Count - 1; index >= 0; index--)
        {
            (CellRange range, DataValidation rule) = validations[index];
            CellAddress first = range.First;
            CellAddress left = first;

            if (cellsToo == true)
            {
                left = FormulaMover.FirstLeft(range, change);
            }

            if (cellsToo == true && FormulaMover.TryMoveRange(range, change, out range) == false)
            {
                validations.RemoveAt(index);

                continue;
            }

            validations[index] = (range, rule.WithFormulas(formula => FormulaMover.Move(FormulaMover.Rewritten(formula, first, left), ownSheet, change)));
        }

        foreach (SparklineGroupModel group in sparklines)
        {
            for (int index = group.Items.Count - 1; index >= 0; index--)
            {
                (string data, CellAddress cell) = group.Items[index];

                if (cellsToo == true && FormulaMover.TryMoveCell(cell, change, out cell) == false)
                {
                    group.Items.RemoveAt(index);

                    continue;
                }

                group.Items[index] = (FormulaMover.Move(data, ownSheet, change), cell);
            }
        }

        sparklines.RemoveAll(group => group.Items.Count == 0);

        if (cellsToo == false)
        {
            return;
        }

        for (int index = hyperlinks.Count - 1; index >= 0; index--)
        {
            if (FormulaMover.TryMoveCell(hyperlinks[index].Cell, change, out CellAddress cell) == false)
            {
                hyperlinks.RemoveAt(index);
            }
            else
            {
                hyperlinks[index] = (cell, hyperlinks[index].Link);
            }
        }

        // Pictures, charts and shapes move and stretch with their cells; one that would lose all its cells is refused before.
        for (int index = 0; index < drawings.Count; index++)
        {
            DrawingAnchor anchor = drawings[index].Anchor;

            if (anchor.Absolute is not null)
            {
                continue;
            }

            if (anchor.Area is CellRange area && FormulaMover.TryMoveRange(area, change, out CellRange moved) == true)
            {
                // A picture, chart or slicer moves with its first cell and keeps its size, as it is written (editAs="oneCell") and as Excel has it.
                if (drawings[index].Picture is not null || drawings[index].Chart is not null || drawings[index].Slicer is not null)
                {
                    int lastRow = Math.Min(moved.First.Row + area.RowCount, CellAddress.MaxRows) - 1;
                    int lastColumn = Math.Min(moved.First.Column + area.ColumnCount, CellAddress.MaxColumns) - 1;
                    moved = new CellRange(moved.First, new CellAddress(lastRow, lastColumn));
                }

                drawings[index] = drawings[index] with { Anchor = anchor with { From = moved.First, Area = moved } };
            }
            else if (anchor.Area is null && FormulaMover.TryMoveCell(anchor.From, change, out CellAddress from) == true)
            {
                drawings[index] = drawings[index] with { Anchor = anchor with { From = from } };
            }
        }

        for (int index = comments.Count - 1; index >= 0; index--)
        {
            if (FormulaMover.TryMoveCell(comments[index].Cell, change, out CellAddress commentCell) == false)
            {
                comments.RemoveAt(index);
            }
            else
            {
                comments[index] = comments[index] with { Cell = commentCell };
            }
        }

        for (int index = notes.Count - 1; index >= 0; index--)
        {
            if (FormulaMover.TryMoveCell(notes[index].Cell, change, out CellAddress cell) == false)
            {
                notes.RemoveAt(index);
            }
            else
            {
                notes[index] = (cell, notes[index].Note);
            }
        }
    }

    /// <summary>The notes added to the sheet, in the order they were added.</summary>
    public IReadOnlyList<(CellAddress Cell, Note Note)> Notes => notes;

    /// <summary>The comment threads added, with the id each got.</summary>
    public IReadOnlyList<(CellAddress Cell, Comment Comment, Guid Id)> Comments => comments;

    /// <summary>What the comments part holds: the notes, then a note for each thread for older Excel (author tc={id}).</summary>
    public IReadOnlyList<(CellAddress Cell, Note Note)> LegacyNotes => [.. notes, .. comments.Select(item => (item.Cell, Internal.ThreadedCommentsXml.Placeholder(item.Comment, item.Id)))];

    /// <summary>Adds a comment thread; a cell has a note or a thread, not both.</summary>
    public Result AddComment(CellAddress cell, Comment comment, IEnumerable<CellAddress> existing)
    {
        ArgumentNullException.ThrowIfNull(comment);

        if (notes.Exists(pair => pair.Cell == cell) == true || comments.Exists(item => item.Cell == cell) == true || existing.Contains(cell) == true)
        {
            return Result.Conflict($"Cell {cell} (row {cell.Row}, column {cell.Column}) already has a note or a comment. A cell has one.");
        }

        if (notes.Count + comments.Count >= 65_530)
        {
            throw new InvalidOperationException("A sheet holds at most 65 530 notes and comments here.");
        }

        comments.Add((cell, comment, Guid.NewGuid()));

        return Result.Success();
    }

    /// <summary>Adds a note; Conflict when the cell has a note or a comment, added here or in <paramref name="existing"/> (the file's).</summary>
    public Result AddNote(CellAddress cell, Note note, IEnumerable<CellAddress> existing)
    {
        ArgumentNullException.ThrowIfNull(note);

        if (notes.Exists(pair => pair.Cell == cell) == true || comments.Exists(item => item.Cell == cell) == true || existing.Contains(cell) == true)
        {
            return Result.Conflict($"Cell {cell} (row {cell.Row}, column {cell.Column}) already has a note or a comment. A cell has one.");
        }

        if (notes.Count + comments.Count >= 65_530)
        {
            throw new InvalidOperationException("A sheet holds at most 65 530 notes here.");
        }

        notes.Add((cell, note));

        return Result.Success();
    }

    /// <summary>The sparkline groups added to the sheet.</summary>
    public IReadOnlyList<SparklineGroupModel> Sparklines => sparklines;

    /// <summary>Changes the formulas of the rules and the data of the sparklines added to the sheet, for a sheet renamed or removed.</summary>
    public void ChangeRuleFormulas(Func<string, string> change)
    {
        for (int index = 0; index < conditionalFormats.Count; index++)
        {
            (CellRange range, ConditionalFormat format) = conditionalFormats[index];

            if (format.Arguments.Count > 0)
            {
                conditionalFormats[index] = (range, format.WithArguments([.. format.Arguments.Select(change)]));
            }
        }

        for (int index = 0; index < validations.Count; index++)
        {
            validations[index] = (validations[index].Range, validations[index].Rule.WithFormulas(change));
        }

        foreach (SparklineGroupModel group in sparklines)
        {
            for (int index = 0; index < group.Items.Count; index++)
            {
                group.Items[index] = (change(group.Items[index].Data), group.Items[index].Cell);
            }
        }
    }

    /// <summary>
    /// Adds a group of sparklines: one per cell of the location, each over a row of the data (or a
    /// column), paired as Excel pairs them. A column of cells takes the data's rows when there are
    /// as many, a row of cells its columns; a single cell takes data of one row or one column.
    /// </summary>
    public Result AddSparklines(Sparklines group, CellRange location, string ownSheet, Func<string, bool> sheetExists)
    {
        if (PairSparklines(group, location, ownSheet, sheetExists).IsFailure(out string? error, out ResultStatus status, out List<(string Data, CellAddress Cell)>? items) == true)
        {
            return Result.Failure(error, status);
        }

        foreach (SparklineGroupModel other in sparklines)
        {
            foreach ((_, CellAddress cell) in other.Items)
            {
                if (location.Contains(cell) == true)
                {
                    return Result.Conflict($"Cell {cell} (row {cell.Row}, column {cell.Column}) already has a sparkline.");
                }
            }
        }

        sparklines.Add(new SparklineGroupModel(group, items));

        return Result.Success();
    }

    /// <summary>Replaces a group of sparklines added, or takes it away when <paramref name="group"/> is null.</summary>
    public void ReplaceSparklines(int index, SparklineGroupModel? group)
    {
        if (group is null)
        {
            sparklines.RemoveAt(index);
        }
        else
        {
            sparklines[index] = group;
        }
    }

    /// <summary>The sparkline of each cell of a location, with its row or column of the data, paired as Excel pairs them.</summary>
    public static Result<List<(string Data, CellAddress Cell)>> PairSparklines(Sparklines group, CellRange location, string ownSheet, Func<string, bool> sheetExists)
    {
        ArgumentNullException.ThrowIfNull(group);
        SheetReference data = group.Reference;

        if (data.Sheet is not null && sheetExists(data.Sheet) == false)
        {
            return Result<List<(string Data, CellAddress Cell)>>.NotFound($"The data {group.Data} of the sparklines is on a sheet '{data.Sheet}' that the workbook does not have.");
        }

        int cells = location.RowCount * location.ColumnCount;

        if (location.RowCount > 1 && location.ColumnCount > 1)
        {
            return Result<List<(string Data, CellAddress Cell)>>.Invalid($"The sparklines go in one row or one column of cells, not in {location}.");
        }

        CellRange range = data.Range;
        bool byRow;

        if (location.ColumnCount == 1 && range.RowCount == cells && (location.RowCount > 1 || range.RowCount == 1))
        {
            byRow = true;
        }
        else if (range.ColumnCount == cells && (cells > 1 || range.ColumnCount == 1))
        {
            byRow = false;
        }
        else if (range.RowCount == cells)
        {
            byRow = true;
        }
        else
        {
            return Result<List<(string Data, CellAddress Cell)>>.Invalid($"The data {group.Data} has {range.RowCount} rows and {range.ColumnCount} columns, which do not match the {cells} cells of {location}. Each cell shows one row or one column of the data.");
        }

        string sheet = FormulaLexer.QuoteSheet(data.Sheet ?? ownSheet) + "!";
        List<(string Data, CellAddress Cell)> items = [];

        for (int index = 0; index < cells; index++)
        {
            CellAddress cell = new(location.First.Row + index * Math.Sign(location.RowCount - 1), location.First.Column + index * Math.Sign(location.ColumnCount - 1));
            CellRange part = new(new CellAddress(range.First.Row, range.First.Column + index), new CellAddress(range.Last.Row, range.First.Column + index));

            if (byRow == true)
            {
                part = new CellRange(new CellAddress(range.First.Row + index, range.First.Column), new CellAddress(range.First.Row + index, range.Last.Column));
            }

            items.Add((sheet + part.ToString(), cell));
        }

        return Result<List<(string Data, CellAddress Cell)>>.Success(items);
    }

    public IReadOnlyList<DrawingItem> Drawings => drawings;

    public bool HasCharts => drawings.Exists(item => item.Chart is not null);

    /// <summary>The links added to cells, at most one per cell: a later one replaces an earlier.</summary>
    public IReadOnlyList<(CellAddress Cell, Hyperlink Link)> Hyperlinks => hyperlinks;

    /// <summary>The links that go to a web address and so need a relationship from the sheet.</summary>
    public IEnumerable<Hyperlink> ExternalHyperlinks => hyperlinks.Where(pair => pair.Link.IsExternal == true).Select(pair => pair.Link);

    public void AddHyperlink(CellAddress cell, Hyperlink link)
    {
        ArgumentNullException.ThrowIfNull(link);
        hyperlinks.RemoveAll(pair => pair.Cell == cell);

        if (hyperlinks.Count >= 65_530)
        {
            throw new InvalidOperationException("A sheet holds at most 65 530 hyperlinks.");
        }

        hyperlinks.Add((cell, link));
    }

    public void AddShape(Shape shape, DrawingAnchor anchor)
    {
        ArgumentNullException.ThrowIfNull(shape);
        drawings.Add(new DrawingItem(null, null, null, anchor) { Shape = shape });
    }

    public void AddGroup(ShapeGroup group, DrawingAnchor anchor)
    {
        ArgumentNullException.ThrowIfNull(group);
        drawings.Add(new DrawingItem(null, null, null, anchor) { Group = group });
    }

    public void AddPicture(Picture picture, DrawingBounds bounds)
    {
        ArgumentNullException.ThrowIfNull(picture);
        drawings.Add(new DrawingItem(null, null, picture, DrawingAnchor.At(bounds)));
    }

    public void AddConditionalFormat(CellRange range, ConditionalFormat format)
    {
        ArgumentNullException.ThrowIfNull(format);
        conditionalFormats.Add((range, format));
    }

    /// <summary>Adds a chart. NotFound when a series refers to a sheet that is not in <paramref name="sheetExists"/>.</summary>
    public Result AddChart(Chart chart, CellRange area, string ownSheet, Func<string, bool> sheetExists)
    {
        return AddChart(chart, DrawingAnchor.Over(area), ownSheet, sheetExists);
    }

    /// <summary>As <see cref="AddChart(Chart, CellRange, string, Func{string, bool})"/>, at any anchor.</summary>
    public Result AddChart(Chart chart, DrawingAnchor anchor, string ownSheet, Func<string, bool> sheetExists)
    {
        ArgumentNullException.ThrowIfNull(chart);

        if (chart.Series.Count == 0)
        {
            throw new ArgumentException("The chart has no series. Set Chart.Series.", nameof(chart));
        }

        chart.Validate();

        foreach (ChartSeries series in chart.Series)
        {
            foreach (SheetReference reference in new[] { series.Values }.Concat(Optional(series.Categories)))
            {
                if (reference.Sheet is not null && string.Equals(reference.Sheet, ownSheet, StringComparison.OrdinalIgnoreCase) == false && sheetExists(reference.Sheet) == false)
                {
                    return Result.NotFound($"The chart refers to the sheet '{reference.Sheet}', which the workbook does not have.");
                }
            }
        }

        drawings.Add(new DrawingItem(chart, chart.ToChartSpace(ownSheet), null, anchor));

        return Result.Success();
    }

    /// <summary>Adds the anchor of a slicer; the slicer itself is written with the pivot tables.</summary>
    public void AddSlicer(string name, CellRange area)
    {
        drawings.Add(new DrawingItem(null, null, null, new DrawingAnchor(area.First, area, 0, 0)) { Slicer = name });
    }

    public void AddPicture(Picture picture, CellRange area)
    {
        ArgumentNullException.ThrowIfNull(picture);
        drawings.Add(new DrawingItem(null, null, picture, DrawingAnchor.Over(area)));
    }

    public void AddPicture(Picture picture, CellAddress topLeft, double scale)
    {
        ArgumentNullException.ThrowIfNull(picture);

        if (double.IsFinite(scale) == false || scale <= 0 || scale > 100)
        {
            throw new ArgumentOutOfRangeException(nameof(scale), scale, "The scale goes from just above 0 to 100; 1 is the picture's own size.");
        }

        // ST_PositiveCoordinate ends at 27 273 042 316 900 EMU.
        long width = Math.Clamp((long)Math.Round(picture.Width * EmuPerPixel * scale), 1, 27_273_042_316_900);
        long height = Math.Clamp((long)Math.Round(picture.Height * EmuPerPixel * scale), 1, 27_273_042_316_900);
        drawings.Add(new DrawingItem(null, null, picture, new DrawingAnchor(topLeft, null, width, height)));
    }

    private static IEnumerable<SheetReference> Optional(SheetReference? reference)
    {
        if (reference is SheetReference value)
        {
            yield return value;
        }
    }
}

/// <summary>A group of sparklines added to a sheet, and the data each cell shows, as a formula (Data!B2:M2).</summary>
internal sealed record SparklineGroupModel(Sparklines Definition, List<(string Data, CellAddress Cell)> Items);
