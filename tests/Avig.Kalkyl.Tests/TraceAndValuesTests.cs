namespace Avig.Kalkyl.Tests;

/// <summary>
/// Trace Precedents and Dependents, and formulas replaced by their values. The answer key for the
/// tracing is Excel 365 via COM (Range.DirectPrecedents, Precedents, DirectDependents, Dependents) on
/// the same workbook; Excel lists only cells of the formula's own sheet, which the tests compare, and
/// Kalkyl also gives those on other sheets.
/// </summary>
public class TraceAndValuesTests
{
    private static Workbook Traced()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        Assert.True(book.AddSheet("T").IsSuccess(out Worksheet? other));
        other["B1"] = 0.5;
        Assert.True(book.DefineName("Rate", "T!$B$1").IsSuccess(out _, out _));
        sheet["A1"] = 1;
        sheet["A2"] = 2;
        sheet["A3"] = Cell.FromFormula("A1+A2");
        sheet["B1"] = Cell.FromFormula("SUM(A1:A3)*Rate");
        sheet["B2"] = Cell.FromFormula("B1*2+D5");
        sheet["C1"] = Cell.FromFormula("T!A1");
        other["A1"] = Cell.FromFormula("S!A3");
        sheet["D1"] = Cell.FromFormula("SUM(A:A)");

        return book;
    }

    /// <summary>The cells of the ranges on one sheet, as Excel's address list.</summary>
    private static string[] CellsOn(IEnumerable<SheetRange> ranges, string sheet)
    {
        SortedSet<string> cells = new(StringComparer.Ordinal);

        foreach (SheetRange range in ranges.Where(range => range.Sheet.Name == sheet && range.Range.RowCount < 1000))
        {
            for (int row = range.Range.First.Row; row <= range.Range.Last.Row; row++)
            {
                for (int column = range.Range.First.Column; column <= range.Range.Last.Column; column++)
                {
                    cells.Add(new CellAddress(row, column).ToString());
                }
            }
        }

        return [.. cells];
    }

    private static string[] Sorted(params string[] cells)
    {
        return [.. cells.Order(StringComparer.Ordinal)];
    }

    [Fact]
    public void Precedents_are_what_Excel_traces_and_those_on_other_sheets()
    {
        Worksheet sheet = Traced().Sheets[0];

        Assert.Equal(Sorted("B1", "D5"), CellsOn(sheet.Precedents("B2"), "S"));
        Assert.Equal(Sorted("B1", "D5", "A1", "A2", "A3"), CellsOn(sheet.Precedents("B2", direct: false), "S"));
        Assert.Equal(Sorted("A1", "A2", "A3"), CellsOn(sheet.Precedents("B1"), "S"));
        Assert.Equal(["S!A1:A3", "T!B1"], sheet.Precedents("B1").Select(range => range.ToString()).Order(StringComparer.Ordinal));
        Assert.Equal(["T!A1"], sheet.Precedents("C1").Select(range => range.ToString()));
        Assert.Empty(sheet.Precedents("A1"));
    }

    [Fact]
    public void Dependents_are_what_Excel_traces_and_those_on_other_sheets()
    {
        Worksheet sheet = Traced().Sheets[0];

        Assert.Equal(Sorted("A3", "B1", "D1"), Sorted([.. sheet.Dependents("A1").Select(cell => cell.Cell.ToString())]));

        // Excel's Dependents of A1 stop at the sheet: D1, A3, B1, B2. Kalkyl follows A3 to T!A1 and on to S!C1.
        IReadOnlyList<FoundCell> all = sheet.Dependents("A1", direct: false);
        Assert.Equal(Sorted("A3", "B1", "B2", "C1", "D1"), Sorted([.. all.Where(cell => cell.Sheet.Name == "S").Select(cell => cell.Cell.ToString())]));
        Assert.Equal("T!A1", all.Single(cell => cell.Sheet.Name == "T").Sheet.Name + "!" + all.Single(cell => cell.Sheet.Name == "T").Cell);
        Assert.Equal(["D1"], sheet.Dependents("A5").Select(cell => cell.Cell.ToString()));
        Assert.Empty(sheet.Dependents("Z99"));
    }

    [Fact]
    public async Task Formulas_become_their_values_and_keep_their_styles()
    {
        Workbook book = Traced();
        Worksheet sheet = book.Sheets[0];
        sheet["A3"] = Cell.FromFormula("A1+A2").Bold();
        sheet["E1"] = Cell.FromFormula("SEQUENCE(3)");
        await book.RecalculateAsync(RecalculationScope.All);

        int count = sheet.ConvertToValues("A1:A3");

        Assert.Equal(1, count);
        Assert.Null(sheet["A3"].Formula);
        Assert.Equal((CellValue)3, sheet["A3"].Value);
        Assert.True(sheet["A3"].Style.Bold);
        Assert.NotNull(sheet["B1"].Formula);

        Assert.Equal(6, book.ConvertToValues());
        Assert.Equal((CellValue)3, sheet["E3"].Value);
        Assert.Null(sheet["E1"].Formula);
        Assert.Equal((CellValue)3, book.Sheets[1]["A1"].Value);
        using MemoryStream stream = new();
        await book.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? again));
        Assert.Equal((CellValue)3, again.Sheets[0]["E3"].Value);
        Assert.Null(again.Sheets[0]["E1"].Formula);
        Assert.Equal((CellValue)6, again.Sheets[0]["B2"].Value);
    }
}
