using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// What <c>xlsx-corrupt</c> and <c>xlsx-decay</c> do with a damaged workbook: read it with both readers, change it in one
/// of four ways, save it, open what was saved and save it again. That the package does not crash is only the first check.
/// </summary>
internal static class DamagedFile
{
    /// <summary>A comment gets an id of its own when it is added.</summary>
    private static readonly Regex Id = new("[{][0-9A-F-]{36}[}]");

    private static readonly Regex NotCompared = new("<row r=\"[0-9]+\" />| activeTab=\"[0-9]+\"| xmlns=\"[^\"]+\"");

    /// <summary>What a column without a width is written with when its other settings change.</summary>
    private const double DefaultWidth = 9.140625;

    internal static readonly KalkylLimits Limits = KalkylLimits.Default with
    {
        MaxUncompressedBytes = 64 * 1024 * 1024,
        MaxCells = 500_000,
        MaxSharedStrings = 500_000,
        MaxArrayCells = 200_000,
    };

    /// <summary>Reads, changes, saves and reads again.</summary>
    /// <param name="file">The damaged file.</param>
    /// <param name="how">Bits 0–1: what to do before saving. Bits 2–3: with both 0, the strict zip check is off. Bit 4: things are added to the first sheet too.</param>
    public static async Task CheckAsync(byte[] file, byte how)
    {
        await PackageTarget.DumpAsync("input.xlsx", file);
        KalkylLimits limits = Limits with { StrictZip = ((how >> 2) & 3) != 0 };

        await PackageTarget.ReadEverythingAsync(new MemoryStream(file), limits);
        Result<Workbook> opened;

        try
        {
            opened = await Workbook.OpenAsync(new MemoryStream(file), limits);
        }
        catch (InvalidDataException exception)
        {
            throw new InvariantViolationException($"Workbook.OpenAsync throws for a damaged file, where it promises a result: {exception}");
        }

        if (opened.IsSuccess(out Workbook? book) == false)
        {
            PackageTarget.CheckKind(opened.ErrorKind(), opened.Error);

            return;
        }

        // The machine's culture must not decide what a finding is.
        book.Culture = CultureInfo.GetCultureInfo("en-US");
        await CompareReadersAsync(file, limits, book);

        HashSet<(int Sheet, int Row, int Column)> cells = CellsOf(book);

        if (book.Sheets.Count == 0 || await ChangeAsync(book, how & 3) == false)
        {
            return;
        }

        // RemoveActiveContent leaves out every external relationship but links, and the names of sheets that are not
        // worksheets, so a link whose relationship or a name whose sheet is damaged is lost, as it should be.
        bool all = (how & 3) != 2;
        bool adds = (how & 16) != 0;

        if (adds == true)
        {
            AddThings(book.Sheets[0]);
        }

        // The cells of the file, when recalculating can have added others.
        HashSet<(int Sheet, int Row, int Column)>? recalculated = null;

        if ((how & 3) == 1)
        {
            recalculated = cells;
        }

        List<string> before = Describe(book, all, adds, recalculated);
        byte[] saved = await SaveAsync(book);
        await PackageTarget.DumpAsync("saved.xlsx", saved);

        try
        {
            Workbook again = await OpenSavedAsync(saved, limits);
            List<string> after = Describe(again, all, adds, recalculated);
            await PackageTarget.DumpAsync("before.txt", Encoding.UTF8.GetBytes(string.Join("\n", before)));
            await PackageTarget.DumpAsync("after.txt", Encoding.UTF8.GetBytes(string.Join("\n", after)));
            Compare("The saved file differs from what was saved", before, after);
            await PackageTarget.ReadEverythingAsync(new MemoryStream(saved), Limits);

            byte[] twice = await SaveAsync(again);
            await PackageTarget.DumpAsync("saved-again.xlsx", twice);
            CompareParts(saved, twice);
        }
        catch (InvalidDataException exception)
        {
            throw new InvariantViolationException("A workbook the package saved is called damaged by the package.", exception);
        }
    }

    /// <summary>Opens a file and gives the values of its cells by sheet and place.</summary>
    public static async Task<Result<Dictionary<(string Sheet, int Row, int Column), CellValue>>> ReadCellsAsync(byte[] file)
    {
        Result<Workbook> opened = await Workbook.OpenAsync(new MemoryStream(file), Limits);

        if (opened.IsSuccess(out Workbook? book) == false)
        {
            return Result<Dictionary<(string Sheet, int Row, int Column), CellValue>>.Invalid(opened.Error ?? string.Empty);
        }

        Dictionary<(string Sheet, int Row, int Column), CellValue> cells = [];

        foreach (Worksheet sheet in book.Sheets)
        {
            foreach (Row row in sheet.Rows)
            {
                for (int column = 0; column < row.ColumnCount; column++)
                {
                    if (row[column].Value.IsEmpty == false)
                    {
                        cells[(sheet.Name, row.Index, column)] = row[column].Value;
                    }
                }
            }
        }

        return cells;
    }

    /// <summary>Does one of the things a program does with a file before it saves it. False when that could not be finished.</summary>
    internal static async Task<bool> ChangeAsync(Workbook book, int change)
    {
        switch (change)
        {
            case 1:
                using (CancellationTokenSource stop = new(TimeSpan.FromSeconds(2)))
                {
                    try
                    {
                        await book.RecalculateAsync(RecalculationScope.All, stop.Token);
                    }
                    catch (OperationCanceledException) when (stop.IsCancellationRequested == true)
                    {
                        // Slow to calculate is not a finding; not stopping when told to is one, by the time it takes.
                        return false;
                    }
                }

                return true;
            case 2:
                // Refusing is an answer too, and leaves the workbook as it was.
                _ = book.RemoveActiveContent();

                return true;
            case 3:
                foreach (Worksheet sheet in book.Sheets)
                {
                    _ = sheet.InsertRows(1, 2);
                    _ = sheet.DeleteColumns(1);
                }

                return true;
            default:
                return true;
        }
    }

    /// <summary>Adds one of each thing that goes into a part the file may have already. One the sheet has no room for is refused.</summary>
    internal static void AddThings(Worksheet sheet)
    {
        _ = sheet.AddNote("C3", new Note("A note"));
        _ = sheet.AddComment("D4", new Comment("Fuzz", "A comment"));
        _ = sheet.AddHyperlink("E5", Hyperlink.ToUrl("https://example.com/"));
        sheet.AddConditionalFormat("F1:F9", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 5, Style.Default with { Bold = true }));
        sheet.AddDataValidation("G1:G9", DataValidation.List("Yes", "No"));
        sheet[9, 7] = Cell.Of("added").Bold().Checkbox();
        sheet.View = sheet.View with { Zoom = 120 };
    }

    internal static async Task<byte[]> SaveAsync(Workbook book)
    {
        using MemoryStream output = new();
        await book.SaveAsync(output);

        return output.ToArray();
    }

    internal static async Task<Workbook> OpenSavedAsync(byte[] saved, KalkylLimits limits)
    {
        // What the package writes always passes the strict check, whatever it read.
        Result<Workbook> opened = await Workbook.OpenAsync(new MemoryStream(saved), limits with { StrictZip = true });

        if (opened.IsSuccess(out Workbook? book) == false)
        {
            throw new InvariantViolationException($"A saved workbook cannot be opened again: {opened.Error}");
        }

        book.Culture = CultureInfo.GetCultureInfo("en-US");

        return book;
    }

    /// <summary>The streaming reader and the document model must read the same cells.</summary>
    internal static async Task CompareReadersAsync(byte[] file, KalkylLimits limits, Workbook book)
    {
        Result<XlsxReader> opened = await XlsxReader.OpenAsync(new MemoryStream(file), limits);

        if (opened.IsSuccess(out XlsxReader? reader) == false)
        {
            throw new InvariantViolationException($"Workbook opens the file and XlsxReader does not: {opened.Error}");
        }

        await using (reader)
        {
            for (int index = 0; index < book.Sheets.Count; index++)
            {
                // By place: a damaged file can have two sheets with one name.
                Worksheet sheet = book.Sheets[index];
                Result<SheetReader> found = reader.Sheet(index);

                if (found.IsSuccess(out SheetReader? rows) == false)
                {
                    throw new InvariantViolationException($"Workbook has the sheet '{sheet.Name}' and XlsxReader does not: {found.Error}");
                }

                // The streaming reader gives rows as the file has them; the model puts them in order, and has one
                // of a row that is there twice. So the cells are compared by place, in the rows that are there once.
                Dictionary<CellAddress, string> streamed = [];
                HashSet<int> twice = [];
                HashSet<int> seen = [];

                await foreach (Row row in rows.ReadRowsAsync())
                {
                    if (seen.Add(row.Index) == false)
                    {
                        twice.Add(row.Index);
                    }

                    AddValues(streamed, row);
                }

                Dictionary<CellAddress, string> modelled = [];

                foreach (Row row in sheet.Rows)
                {
                    AddValues(modelled, row);
                }

                Compare($"XlsxReader and Workbook read '{sheet.Name}' differently", Lines(streamed, twice), Lines(modelled, twice));
            }
        }
    }

    private static List<string> Lines(Dictionary<CellAddress, string> values, HashSet<int> except)
    {
        return [.. values.Where(pair => except.Contains(pair.Key.Row) == false).OrderBy(pair => pair.Key.Row).ThenBy(pair => pair.Key.Column).Select(pair => $"{pair.Key} {pair.Value}")];
    }

    private static void AddValues(Dictionary<CellAddress, string> values, Row row)
    {
        for (int column = 0; column < row.ColumnCount; column++)
        {
            if (row[column].Value.IsEmpty == false)
            {
                values[new CellAddress(row.Index, column)] = Text(row[column].Value);
            }
        }
    }

    /// <summary>Where the workbook has cells.</summary>
    internal static HashSet<(int Sheet, int Row, int Column)> CellsOf(Workbook book)
    {
        HashSet<(int Sheet, int Row, int Column)> cells = [];

        foreach (Worksheet sheet in book.Sheets)
        {
            foreach (Row row in sheet.Rows)
            {
                for (int column = 0; column < row.ColumnCount; column++)
                {
                    if (row[column].IsEmpty == false)
                    {
                        cells.Add((sheet.Index, row.Index, column));
                    }
                }
            }
        }

        return cells;
    }

    /// <summary>Everything of a workbook that saving must not change, as lines.</summary>
    internal static List<string> Describe(Workbook book, bool all, bool adds, HashSet<(int Sheet, int Row, int Column)>? recalculated)
    {
        List<string> lines = [$"1904 {book.Uses1904Dates}, active content {book.ActiveContent}, protection {book.Protection is not null}"];
        // 'Data'!A1 and Data!A1 are the same. The filter's own hidden name is left out: it is written from the sheet's filter.
        lines.AddRange(book.Names.Where(name => all == true && name.Name != "_xlnm._FilterDatabase").Select(name => $"name {name.Name} {name.Sheet} {name.Formula.Replace("'", string.Empty, StringComparison.Ordinal)}"));
        lines.AddRange(book.Tables.Select(table => $"table {table.Name} {table.Sheet} {table.Range} {string.Join('|', table.Columns)}"));
        lines.AddRange(book.PivotTables.Select(pivot => $"pivot table {pivot}"));
        lines.AddRange(book.PivotCaches.Select(cache => $"pivot cache {cache.CacheId} {cache.Source} {string.Join('|', cache.Fields)}"));
        Dictionary<Style, string> styles = [];

        foreach (Worksheet sheet in book.Sheets)
        {
            string name = sheet.Name;

            // A filter is over the used range, so a sheet without cells is saved without one.
            bool filter = sheet.AutoFilter == true && sheet.RowCount > 0 && sheet.ColumnCount > 0;
            lines.Add($"sheet {name} {sheet.Visibility} frozen {sheet.FrozenRows},{sheet.FrozenColumns} filter {filter} protected {sheet.IsProtected}");
            lines.AddRange(sheet.MergedCells.Select(range => $"{name} merged {range}"));
            lines.AddRange(sheet.Notes.OrderBy(note => note.Cell.Row).ThenBy(note => note.Cell.Column).Select(note => $"{name} note {note}"));
            lines.AddRange(sheet.Comments.Select(comment => $"{name} comment {comment.Cell} {comment.Comment.Text} {comment.Comment.Replies.Count}"));
            lines.AddRange(sheet.Hyperlinks.Where(_ => all == true).Select(link => $"{name} link {link}"));
            lines.AddRange(sheet.ConditionalFormats.Select(format => $"{name} format {format.Ranges} {format.Type} {string.Join('|', format.Formulas)}"));
            lines.AddRange(sheet.DataValidations.Select(rule => $"{name} validation {rule}"));
            lines.AddRange(sheet.Drawings.Select(drawing => $"{name} drawing {drawing}"));
            lines.AddRange(sheet.SparklineGroups.Select(group => $"{name} sparklines {string.Join('|', group.Cells)}"));

            foreach (Row row in sheet.Rows)
            {
                string described = $"{name} row {row.Index} height {sheet.GetRowHeight(row.Index)} hidden {sheet.IsRowHidden(row.Index)} level {sheet.GetRowOutlineLevel(row.Index)}";

                // An empty row with nothing set is not a row.
                if (row.IsEmpty == false || described != $"{name} row {row.Index} height  hidden False level 0")
                {
                    lines.Add(described);
                }

                for (int column = 0; column < row.ColumnCount; column++)
                {
                    Cell cell = row[column];

                    if (cell.IsEmpty == true)
                    {
                        continue;
                    }

                    Style shown = cell.Style;

                    // A file that lost the part its checkboxes point to gets one with the checkbox added, and shows its own again.
                    if (adds == true && Text(cell.Value) != "Text added")
                    {
                        shown = shown with { Checkbox = false };
                    }

                    if (styles.TryGetValue(shown, out string? style) == false)
                    {
                        style = shown.ToString();
                        styles.Add(shown, style);
                    }

                    // Saving gives newer functions and LAMBDA names the prefix Excel writes, when a damaged file has them without.
                    string formula = WithoutPrefixes(cell.Formula ?? string.Empty);
                    string value = Text(cell.Value);

                    // What a formula gives is a number, and in a cell with a date format it is read back as a date.
                    if (recalculated is not null && cell.Formula is not null && cell.Value.Kind is CellKind.Number or CellKind.Date)
                    {
                        value = "Number or date";
                    }

                    // What a formula spilled has the workbook's default format, which a damaged file can have changed.
                    if (recalculated is not null && recalculated.Contains((sheet.Index, row.Index, column)) == false && value != "Text added")
                    {
                        style = "default";
                    }

                    lines.Add($"{name} {new CellAddress(row.Index, column)} {value} ={formula} {style}");
                }
            }

            for (int column = 0; column < 100; column++)
            {
                double width = sheet.GetColumnWidth(column) ?? DefaultWidth;

                if (width != DefaultWidth || sheet.IsColumnHidden(column) == true || sheet.GetColumnOutlineLevel(column) > 0)
                {
                    lines.Add($"{name} column {column} width {width} hidden {sheet.IsColumnHidden(column)} level {sheet.GetColumnOutlineLevel(column)}");
                }
            }
        }

        return lines;
    }

    private static string WithoutPrefixes(string formula)
    {
        string[] prefixes = ["_xlfn.", "_xlws.", "_xlpm.", "_xleta."];

        foreach (string prefix in prefixes)
        {
            formula = formula.Replace(prefix, string.Empty, StringComparison.OrdinalIgnoreCase);
        }

        // A function that becomes a value (_xleta.) is also written in upper case.
        return formula.ToUpperInvariant();
    }

    internal static string Text(CellValue value)
    {
        // Saved as #VALUE!, as Excel does.
        if (value.TryGetError(out string? code) == true && code is "#SPILL!" or "#CALC!")
        {
            return "Error #VALUE!";
        }

        if (value.TryGetDate(out DateTime date) == true)
        {
            return $"Date {date:O}";
        }

        if (value.TryGetNumber(out double number) == true)
        {
            return "Number " + number.ToString("R", CultureInfo.InvariantCulture);
        }

        return $"{value.Kind} {value}";
    }

    internal static void Compare(string what, List<string> expected, List<string> actual)
    {
        for (int index = 0; index < Math.Max(expected.Count, actual.Count); index++)
        {
            string left = expected.ElementAtOrDefault(index) ?? "(nothing)";
            string right = actual.ElementAtOrDefault(index) ?? "(nothing)";

            if (left != right)
            {
                throw new InvariantViolationException($"{what}: '{Shorten(left, right)}' became '{Shorten(right, left)}'.");
            }
        }
    }

    /// <summary>The part of a line where it differs from another, so that a long style does not hide the difference.</summary>
    private static string Shorten(string line, string other)
    {
        int same = 0;

        while (same < line.Length && same < other.Length && line[same] == other[same])
        {
            same++;
        }

        string start = line[..Math.Min(line.Length, 60)];

        if (same < 60)
        {
            return line[..Math.Min(line.Length, 160)];
        }

        return start + " ... " + line[(same - 20)..Math.Min(line.Length, same + 80)];
    }

    /// <summary>Saving what was saved gives the same parts. Not the same bytes: a zip file has the time in it.</summary>
    internal static void CompareParts(byte[] first, byte[] second, bool sameIds = true)
    {
        if (FileDamage.TryUnpack(first, out List<(string Name, byte[] Data)> left) == false || FileDamage.TryUnpack(second, out List<(string Name, byte[] Data)> right) == false)
        {
            return;
        }

        string names = string.Join(", ", left.Select(entry => entry.Name).Order(StringComparer.Ordinal));
        string namesAgain = string.Join(", ", right.Select(entry => entry.Name).Order(StringComparer.Ordinal));

        if (names != namesAgain)
        {
            throw new InvariantViolationException($"A second save has other parts: {names} became {namesAgain}.");
        }

        foreach ((string name, byte[] data) in left)
        {
            byte[] again = right.Find(entry => entry.Name == name).Data;

            if (sameIds == false)
            {
                Compare($"A second save changes {name}", [Id.Replace(Encoding.UTF8.GetString(data), string.Empty)], [Id.Replace(Encoding.UTF8.GetString(again), string.Empty)]);

                continue;
            }

            if (data.AsSpan().SequenceEqual(again) == false)
            {
                // A row that lost its last cell is written empty, and not read back as a row. The active tab moves once more
                // when the file lists sheets that are not there, and a namespace may be repeated.
                Compare($"A second save changes {name}", [NotCompared.Replace(Encoding.UTF8.GetString(data), string.Empty)], [NotCompared.Replace(Encoding.UTF8.GetString(again), string.Empty)]);
            }
        }
    }
}
