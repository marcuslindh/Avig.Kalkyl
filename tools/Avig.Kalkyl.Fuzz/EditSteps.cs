using System.Globalization;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// The calls of <c>xlsx-edit</c>. A step is six bytes: which call, where (row and column), how much, and two bytes for
/// what else the call takes. Every call is one a program may make: what the workbook cannot do is answered with a result,
/// and an exception is a finding.
/// </summary>
internal static class EditSteps
{
    private const string Nothing = "nothing to do";

    private static readonly CellValue[] Values =
    [
        1, 2, 3.5, -4, 0, 100, "text", "North", "South", "Item 1", " a ", true, false, new DateTime(2026, 1, 31), new DateTime(2026, 2, 1, 12, 0, 0),
        CellValue.Error("#N/A"), "=1", "1", 45000,
    ];

    private static readonly string[] Formulas =
    [
        "A1+1", "SUM(A1:C9)", "$B$2*2", "SUM(A:A)", "SUM(2:3)", "IF(A2>1,\"x\",\"\")", "COUNTIF($A$1:$A$20,\">1\")", "B2&\"-\"&C3", "SEQUENCE(3)",
        "SORT(A1:A5)", "A1:A3", "SUBTOTAL(9,B2:B9)", "INDEX(A1:D9,2,3)", "SUM(A1:A3,C1:C3)", "LET(x,A1,x+1)", "ROW()", "Fuzz1", "SUM(Table_9[Alpha])",
    ];

    private static readonly byte[] OnePixel = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==");

    /// <summary>All but the stock chart, which takes three or four series.</summary>
    private static readonly ChartType[] ChartTypes = [.. Enum.GetValues<ChartType>().Where(type => type != ChartType.Stock)];

    private static readonly SubtotalFunction[] SubtotalFunctions = Enum.GetValues<SubtotalFunction>();

    /// <summary>One step: where it is, and what else it says.</summary>
    private sealed record Step(Workbook Book, Worksheet Sheet, int Row, int Column, int Count, int First, int Second)
    {
        /// <summary>A range from the step's cell, up to 8 rows and 5 columns.</summary>
        public CellRange Range => new(Row, Column, Row + (Count & 7), Column + (First % 5));

        public CellAddress Cell => new(Row, Column);

        /// <summary>A text that is the same for the same step.</summary>
        public string Text => string.Create(CultureInfo.InvariantCulture, $"Fuzz {First} {Second}");
    }

    private static readonly (string Name, Func<Step, string> Do)[] Calls =
    [
        ("InsertRows", step => Say(step.Sheet.InsertRows(step.Row, 1 + (step.Count % 4)))),
        ("DeleteRows", step => Say(step.Sheet.DeleteRows(step.Row, 1 + (step.Count % 4)))),
        ("InsertColumns", step => Say(step.Sheet.InsertColumns(step.Column, 1 + (step.Count % 3)))),
        ("DeleteColumns", step => Say(step.Sheet.DeleteColumns(step.Column, 1 + (step.Count % 3)))),
        ("Sort", step => Say(step.Sheet.Sort(step.Range, new SortKey(step.Column, (step.Second & 1) == 1)))),
        ("Filter", Filter),
        ("ClearFilters", step => Done(step.Sheet.ClearFilters)),
        ("CopyRange", step => Say(step.Sheet.CopyRange(step.Range, step.Book.Sheets[step.Second % step.Book.Sheets.Count], new CellAddress(step.Second % 13, step.Second % 7)))),
        ("CopySheet", step => Say(step.Book.CopySheet(step.Sheet, step.Text))),
        ("AddSheet", step => Say(step.Book.AddSheet(step.Text))),
        ("RemoveSheet", step => RemoveSheet(step)),
        ("Rename", step => Say(step.Sheet.Rename(step.Text))),
        ("MergeCells", step => Say(step.Sheet.MergeCells(step.Range))),
        ("UnmergeCells", step => Say(step.Sheet.UnmergeCells(step.Range))),
        ("AddNote", step => Say(step.Sheet.AddNote(step.Cell, new Note(step.Text)))),
        ("RemoveNote", step => RemoveAt(step, step.Sheet.Notes.Select(note => note.Cell), step.Sheet.RemoveNote)),
        ("AddComment", step => Say(step.Sheet.AddComment(step.Cell, new Comment("Fuzz", step.Text)))),
        ("RemoveComment", step => RemoveAt(step, step.Sheet.Comments.Select(comment => comment.Cell), step.Sheet.RemoveComment)),
        ("AddHyperlink", step => Say(step.Sheet.AddHyperlink(step.Cell, Link(step)))),
        ("RemoveHyperlink", step => RemoveAt(step, step.Sheet.Hyperlinks.Select(link => link.Cell), step.Sheet.RemoveHyperlink)),
        ("AddTable", step => Say(step.Sheet.AddTable(new Table($"Table_{step.Second % 12}"), step.Range))),
        ("ResizeTable", step => OnTable(step, name => step.Sheet.ResizeTable(name, step.Range))),
        ("AddTableRow", step => OnTable(step, name => step.Sheet.AddTableRow(name, Cell.Of(step.First)))),
        ("RemoveTable", step => OnTable(step, step.Sheet.RemoveTable)),
        ("AddConditionalFormat", step => Done(() => step.Sheet.AddConditionalFormat(step.Range, Format(step)))),
        ("RemoveConditionalFormat", step => At(step, step.Sheet.ConditionalFormats.Count, step.Sheet.RemoveConditionalFormat)),
        ("SetConditionalFormatRange", step => At(step, step.Sheet.ConditionalFormats.Count, index => step.Sheet.SetConditionalFormatRange(index, step.Range.ToString()))),
        ("AddDataValidation", step => Done(() => step.Sheet.AddDataValidation(step.Range, Rule(step)))),
        ("RemoveDataValidation", step => At(step, step.Sheet.DataValidations.Count, step.Sheet.RemoveDataValidation)),
        ("SetDataValidationRange", step => At(step, step.Sheet.DataValidations.Count, index => step.Sheet.SetDataValidationRange(index, step.Range.ToString()))),
        ("ClearDataValidation", step => Done(() => step.Sheet.ClearDataValidation(step.Range))),
        ("AddPicture", step => Say(step.Sheet.AddPicture(Pixel(), step.Range))),
        ("AddChart", step => Say(step.Sheet.AddChart(new Chart(ChartTypes[step.Second % ChartTypes.Length]) { Title = step.Text, Series = [new ChartSeries("One", "B2:B6", "A2:A6")] }, step.Range))),
        ("AddShape", step => Say(step.Sheet.AddShape(new Shape(ShapeKind.Rectangle) { Text = new ShapeText(step.Text) }, step.Range))),
        ("MoveDrawing", step => OnDrawing(step, name => step.Sheet.MoveDrawing(name, step.Range))),
        ("RemoveDrawing", step => OnDrawing(step, step.Sheet.RemoveDrawing)),
        ("SetChartTitle", step => OnDrawing(step, name => step.Sheet.SetChartTitle(name, step.Text))),
        ("SetChartType", step => OnDrawing(step, name => step.Sheet.SetChartType(name, ChartTypes[step.First % ChartTypes.Length]))),
        ("SetChartSeries", step => OnDrawing(step, name => step.Sheet.SetChartSeries(name, 0, new ChartSeries(step.Text, "C1:C4", "A1:A4")))),
        ("AddSparklines", step => Say(step.Sheet.AddSparklines(new Sparklines((SparklineType)(step.Second % 3), $"A{step.Row + 1}:D{step.Row + 1}"), new CellRange(step.Row, step.Column + 5, step.Row, step.Column + 5)))),
        ("RemoveSparklines", step => At(step, step.Sheet.SparklineGroups.Count, step.Sheet.RemoveSparklines)),
        ("DefineName", step => Say(step.Book.DefineName($"Fuzz{step.Second % 3}", $"'{step.Sheet.Name.Replace("'", "''", StringComparison.Ordinal)}'!{step.Range}"))),
        ("RemoveName", step => Say(step.Book.RemoveName($"Fuzz{step.Second % 3}"))),
        ("AutoFill", step => Say(step.Sheet.AutoFill(new CellRange(step.Row, step.Column, step.Row + 1, step.Column), new CellRange(step.Row, step.Column, step.Row + 2 + (step.Count % 6), step.Column)))),
        ("Subtotal", step => Say(step.Sheet.Subtotal(step.Range, step.Column, SubtotalFunctions[step.Second % SubtotalFunctions.Length], [step.Range.Last.Column]))),
        ("RemoveSubtotals", step => Say(step.Sheet.RemoveSubtotals(step.Range))),
        ("Replace", step => Say(step.Book.Replace(((char)('a' + (step.First % 26))).ToString(), "e"))),
        ("ConvertToValues", step => Say(step.Sheet.ConvertToValues(step.Range))),
        ("SetColumnWidth", step => Done(() => step.Sheet.SetColumnWidth(step.Column, 1 + (step.First / 4.0)))),
        ("SetRowHeight", step => Done(() => step.Sheet.SetRowHeight(step.Row, 1 + step.First))),
        ("SetRowHidden", step => Done(() => step.Sheet.SetRowHidden(step.Row, (step.Second & 1) == 0))),
        ("SetColumnHidden", step => Done(() => step.Sheet.SetColumnHidden(step.Column, (step.Second & 1) == 0))),
        ("GroupRows", step => Group(step.Row, step.Count % 5, step.Sheet.GetRowOutlineLevel, last => step.Sheet.GroupRows(step.Row, last, (step.Second & 1) == 0))),
        ("GroupColumns", step => Group(step.Column, step.Count % 3, step.Sheet.GetColumnOutlineLevel, last => step.Sheet.GroupColumns(step.Column, last, (step.Second & 1) == 0))),
        ("FreezePanes", step => Done(() => step.Sheet.FreezePanes(step.First % 4, step.Second % 3))),
        ("AutoFitColumns", step => Done(step.Sheet.AutoFitColumns)),
        ("Clear", step => Done(() => step.Sheet.Clear(step.Row, step.Column))),
        ("SetValue", step => Done(() => step.Sheet.SetValue(step.Row, step.Column, Values[step.First % Values.Length]))),
        ("SetFormula", step => Done(() => step.Sheet.SetFormula(step.Row, step.Column, Formulas[step.First % Formulas.Length]))),
        ("Style", SetStyle),
    ];

    /// <summary>Makes one call and says in a line what it was and what it answered.</summary>
    /// <param name="book">The workbook.</param>
    /// <param name="bytes">The step.</param>
    /// <param name="check">Whether rows and columns put in are also taken out again, and put in once more, which must change nothing.</param>
    public static async Task<string> RunAsync(Workbook book, byte[] bytes, bool check)
    {
        // One step in eleven calculates: it is the only call that takes a token and time.
        int call = bytes[0] % (Calls.Length + 6);

        if (call >= Calls.Length)
        {
            if (FixedClock.HasChance(book) == true)
            {
                return "Recalculate: not with random numbers";
            }

            using CancellationTokenSource stop = new(TimeSpan.FromSeconds(4));
            // Every formula: which cells were set since the last time is not something a file remembers, so after a
            // save in between "the changed ones" are others. That the two scopes agree is what "recalculate" checks.
            await book.RecalculateAsync(RecalculationScope.All, stop.Token);

            return "Recalculate";
        }

        Worksheet sheet = book.Sheets[(bytes[5] >> 4) % book.Sheets.Count];
        Step step = new(book, sheet, bytes[1] % 24, bytes[2] % 9, bytes[3], bytes[4], bytes[5]);
        (string name, Func<Step, string> run) = Calls[call];
        string where = $"{name} '{sheet.Name}' {step.Range} count {step.Count} a {step.First} b {step.Second}";

        if (check == true && name is "InsertRows" or "InsertColumns")
        {
            CheckThereAndBack(step, name == "InsertRows", where);
        }

        return $"{where}: {run(step)}";
    }

    /// <summary>Rows put in and taken out again leave the workbook as it was.</summary>
    private static void CheckThereAndBack(Step step, bool rows, string where)
    {
        List<string> before = DamagedFile.Describe(step.Book, true, false, null);
        int count = 1 + (step.Count % 3);
        Result put;
        Result taken;

        if (rows == true)
        {
            put = step.Sheet.InsertRows(step.Row, count);
        }
        else
        {
            put = step.Sheet.InsertColumns(step.Column, count);
        }

        if (put.IsSuccess(out _, out _) == false)
        {
            DamagedFile.Compare($"{where} was refused and changed the workbook", before, DamagedFile.Describe(step.Book, true, false, null));

            return;
        }

        if (rows == true)
        {
            taken = step.Sheet.DeleteRows(step.Row, count);
        }
        else
        {
            taken = step.Sheet.DeleteColumns(step.Column, count);
        }

        if (taken.IsSuccess(out _, out _) == false)
        {
            throw new InvariantViolationException($"{where}: what was put in cannot be taken out again: {taken.Error}");
        }

        DamagedFile.Compare($"{where}: put in and taken out again leaves another workbook", before, DamagedFile.Describe(step.Book, true, false, null));
    }

    /// <summary>More than seven groups is a mistake of the caller's, as the documentation says, and throws.</summary>
    private static string Group(int first, int more, Func<int, int> level, Action<int> group)
    {
        if (Enumerable.Range(first, more + 1).Any(index => level(index) >= 7) == true)
        {
            return "seven groups already";
        }

        return Done(() => group(first + more));
    }

    /// <summary>
    /// One column at a time: the first filter after a file is opened replaces the one it has, as the documentation says, so
    /// with several a save in between would rightly change the result. A sheet with a cell far down is left out: a
    /// million hidden rows are right, but take half a minute to save and compare.
    /// </summary>
    private static string Filter(Step step)
    {
        if (step.Sheet.RowCount > 100_000)
        {
            return "too many rows";
        }

        step.Sheet.ClearFilters();

        return Say(step.Sheet.Filter(step.Column, FilterCriteria.Where((FilterOperator)(step.Second % 6), Values[step.First % 9])));
    }

    private static string Say(Result result)
    {
        if (result.IsSuccess(out string? error, out _) == true)
        {
            return "done";
        }

        return $"{result.Status}: {error}";
    }

    private static string Say<T>(Result<T> result)
    {
        if (result.IsSuccess(out _) == true)
        {
            return "done";
        }

        return $"{result.Status}: {result.Error}";
    }

    private static string Say(bool done)
    {
        return done.ToString();
    }

    private static string Say(int count)
    {
        return count.ToString(CultureInfo.InvariantCulture);
    }

    private static string Done(Action action)
    {
        action();

        return "done";
    }

    private static string SetStyle(Step step)
    {
        Cell cell = step.Sheet[step.Row, step.Column];

        // A number with the format of a date is a date to whoever opens the file; which one depends on the workbook's first day.
        if (step.Book.Uses1904Dates == true)
        {
            return Nothing;
        }

        step.Sheet[step.Row, step.Column] = cell.WithStyle(Look(step));

        return "done";
    }

    private static string RemoveSheet(Step step)
    {
        // A workbook with no sheet left is one the caller made, and is refused when it is saved.
        if (step.Book.Sheets.Count(sheet => sheet.Visibility == SheetVisibility.Visible) < 2)
        {
            return Nothing;
        }

        return Say(step.Book.RemoveSheet(step.Sheet));
    }

    private static string RemoveAt(Step step, IEnumerable<CellAddress> cells, Func<CellAddress, Result> remove)
    {
        List<CellAddress> list = [.. cells.OrderBy(cell => cell.Row).ThenBy(cell => cell.Column)];

        if (list.Count == 0)
        {
            return Nothing;
        }

        CellAddress cell = list[step.First % list.Count];

        return $"{cell} of {list.Count}: {Say(remove(cell))}";
    }

    private static string At(Step step, int count, Func<int, Result> change)
    {
        if (count == 0)
        {
            return Nothing;
        }

        return $"{step.Second % count} of {count}: {Say(change(step.Second % count))}";
    }

    private static string OnTable(Step step, Func<string, Result> change)
    {
        List<TableInfo> tables = [.. step.Book.Tables.Where(table => table.Sheet == step.Sheet.Name)];

        if (tables.Count == 0)
        {
            return Nothing;
        }

        string name = tables[step.First % tables.Count].Name;

        return $"{name}: {Say(change(name))}";
    }

    private static string OnDrawing(Step step, Func<string, Result> change)
    {
        // One added here has no name until it is saved.
        List<string> names = [.. step.Sheet.Drawings.Select(drawing => drawing.Name).Where(name => name.Length > 0).Distinct().Order(StringComparer.Ordinal)];

        if (names.Count == 0)
        {
            return Nothing;
        }

        string name = names[step.First % names.Count];

        return $"{name}: {Say(change(name))}";
    }

    private static Hyperlink Link(Step step)
    {
        if ((step.Second & 1) == 0)
        {
            return Hyperlink.ToUrl($"https://example.com/{step.First}");
        }

        return Hyperlink.ToCell(step.Sheet.Name, new CellAddress(step.First % 20, 1));
    }

    private static Picture Pixel()
    {
        Picture.FromBytes(OnePixel).IsSuccess(out Picture? picture);

        return picture!;
    }

    private static Style Look(Step step)
    {
        string[] formats = ["0.00", "yyyy-mm-dd", "#,##0", "@", "0%"];

        return Style.Default with { Bold = (step.First & 1) == 1, Italic = (step.First & 2) == 2, WrapText = (step.First & 4) == 4, NumberFormat = formats[step.Second % formats.Length] };
    }

    private static ConditionalFormat Format(Step step)
    {
        Style style = Style.Default with { Bold = true };

        return (step.Second % 6) switch
        {
            0 => ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, step.First, style),
            1 => ConditionalFormat.WhenFormula("$A$1>B2", style),
            2 => ConditionalFormat.DataBar("#336699"),
            3 => ConditionalFormat.ColorScale("#FF0000", "#00FF00"),
            4 => ConditionalFormat.Top(3, style),
            _ => ConditionalFormat.WhenTextContains("a", style),
        };
    }

    private static DataValidation Rule(Step step)
    {
        return (step.Second % 4) switch
        {
            0 => DataValidation.List("Yes", "No"),
            1 => DataValidation.ListFrom("$A$1:$A$5"),
            2 => DataValidation.Between(ValidationType.WholeNumber, 1, 2 + step.First),
            _ => DataValidation.Custom("A1>1"),
        };
    }
}
