using System.Globalization;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Sorting and filtering. The answer key is Excel 365 via COM with Swedish settings, 2026-12-04:
/// Range.Sort on the same mixed values (numbers, text in both cases, logical values, an error,
/// blanks, ä and z), and AutoFilter.ApplyFilter on the file written here, which hid the same rows.
/// </summary>
public class SortFilterTests
{
    private static readonly object?[] Values = ["banana", 10, "Apple", true, null, -5, "apple", false, "#N/A", 2.5, "Cherry", null, "ä", "z", 100];
    private static readonly string[] Regions = ["North", "South", "North", "East", "West", "North", "South", "East", "North", "South", "West", "North", "East", "South", "North"];

    private static Worksheet Data(out Workbook book)
    {
        book = Workbook.Create();
        book.Culture = CultureInfo.GetCultureInfo("sv-SE");
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Value";
        sheet["B1"] = "Index";
        sheet["C1"] = "Region";

        for (int index = 0; index < Values.Length; index++)
        {
            sheet[index + 1, 0] = Values[index] switch
            {
                "#N/A" => Cell.FromFormula("=NA()", CellValue.Error("#N/A")),
                string text => Cell.Of(text),
                int number => Cell.Of(number),
                double number => Cell.Of(number),
                bool logical => Cell.Of(logical),
                _ => Cell.Empty,
            };

            sheet[index + 1, 1] = index + 1;
            sheet[index + 1, 2] = Regions[index];
        }

        return sheet;
    }

    private static string Order(Worksheet sheet)
    {
        return string.Join(",", Enumerable.Range(1, Values.Length).Select(row => sheet[row, 1].Value.ToString()));
    }

    [Fact]
    public void Rows_are_sorted_in_Excels_order()
    {
        Worksheet sheet = Data(out _);

        sheet.Sort("A2:C16", new SortKey(0));
        string ascending = Order(sheet);
        sheet.Sort("A2:C16", new SortKey(0, true));
        string descending = Order(sheet);
        sheet.Sort("A2:C16", new SortKey(2), new SortKey(1, true));
        string byTwoKeys = Order(sheet);

        Assert.Equal("6,10,2,15,3,7,1,11,14,13,8,4,9,5,12", ascending);
        Assert.Equal("9,4,8,13,14,11,1,3,7,15,2,10,6,5,12", descending);
        Assert.Equal("13,8,4,15,12,9,6,3,1,14,10,7,2,11,5", byTwoKeys);
    }

    [Fact]
    public async Task Formulas_move_with_their_rows_and_styles_and_notes_go_along()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 30;
        sheet["A2"] = 10;
        sheet["A3"] = Cell.Of(20).Bold();
        sheet["B1"] = Cell.FromFormula("=A1*2", 60);
        sheet["B2"] = Cell.FromFormula("=A2*2", 20);
        sheet["B3"] = Cell.FromFormula("=A3*$A$1", 600);
        Assert.True(sheet.AddNote("A3", new Note("twenty")).IsSuccess(out _, out _));

        Result sorted = sheet.Sort("A1:B3");
        await book.RecalculateAsync();

        Assert.True(sorted.IsSuccess(out _, out _));
        Assert.Equal("A1*2|A2*$A$1|A3*2", string.Join("|", sheet["B1"].Formula, sheet["B2"].Formula, sheet["B3"].Formula));
        Assert.True(sheet["A2"].Style.Bold);
        Assert.Equal(new CellAddress(1, 0), Assert.Single(sheet.Notes).Cell);
        Assert.Equal((CellValue)20, sheet["B1"].Value);
    }

    /// <summary>
    /// The answer key is Excel's own sort of the same range (Range.Sort via COM): the note and the link
    /// went with their rows, the data validation and the conditional format stayed on their cells, and
    /// the fill went with its cell. The file's own notes, threads and links follow here too.
    /// </summary>
    [Fact]
    public async Task The_files_notes_threads_and_links_go_with_their_rows()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Name";
        sheet["B1"] = "Value";
        sheet["A2"] = "c";
        sheet["B2"] = 3;
        sheet["A3"] = "a";
        sheet["B3"] = 1;
        sheet["A4"] = "b";
        sheet["B4"] = 2;
        Assert.True(sheet.AddNote("B2", new Note("note on c")).IsSuccess(out _, out _));
        Assert.True(sheet.AddComment("A4", new Comment("Reviewer", "thread on b")).IsSuccess(out _, out _));
        sheet.AddHyperlink("A3", Hyperlink.ToUrl("https://example.com/a"));
        sheet.AddDataValidation("B4", DataValidation.Between(ValidationType.WholeNumber, 0, 9));
        sheet.AddConditionalFormat("A2", ConditionalFormat.WhenCell(ComparisonOperator.Equal, "\"c\"", new Style { Background = "#FF0000" }));
        using MemoryStream first = new();
        await book.SaveAsync(first);
        first.Position = 0;

        Assert.True((await Workbook.OpenAsync(first)).IsSuccess(out Workbook? opened));
        Worksheet loaded = opened.Sheets[0];
        Assert.True(loaded.Sort("A2:B4").IsSuccess(out _, out _));

        Assert.Equal("B4", Assert.Single(loaded.Notes).Cell.ToString());
        Assert.Equal("A3", Assert.Single(loaded.Comments).Cell.ToString());
        using MemoryStream saved = new();
        await opened.SaveAsync(saved);
        saved.Position = 0;

        Assert.Empty(TestFiles.Validate(saved));
        string xml = TestFiles.ReadPart(saved, "xl/worksheets/sheet1.xml");
        Assert.Matches("<hyperlink ref=\"A2\" r:id=\"rId\\d+\" />", xml);
        Assert.Contains("sqref=\"B4\"", xml);
        Assert.Contains("<conditionalFormatting sqref=\"A2\">", xml);
        string comments = TestFiles.ReadPart(saved, "xl/comments1.xml");
        Assert.Contains("<comment ref=\"B4\"", comments);
        Assert.Contains("<comment ref=\"A3\"", comments);
        Assert.Contains("ref=\"A3\"", TestFiles.ReadPart(saved, "xl/threadedComments/threadedComment1.xml"));
        Assert.Contains("<x:Row>3</x:Row><x:Column>1</x:Column>", TestFiles.ReadPart(saved, "xl/drawings/vmlDrawing1.vml"));

        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? again));
        Assert.Equal("B4", again.Sheets[0].Notes.Single().Cell.ToString());
        Assert.Equal((CellValue)"a", again.Sheets[0]["A2"].Value);
    }

    [Fact]
    public void Merged_cells_and_array_formulas_are_refused()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = 2;
        sheet["A2"] = 1;
        Assert.True(sheet.MergeCells("B1:B2").IsSuccess(out _, out _));
        sheet["D1"] = Cell.FromFormula("=SEQUENCE(2)");

        Assert.Equal(ResultStatus.Invalid, sheet.Sort("A1:B2").Status);
        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.Sort("A1:A2", new SortKey(5)));
        Assert.True(sheet.Sort("A1:A2").IsSuccess(out _, out _));
        Assert.Equal((CellValue)1, sheet["A1"].Value);
    }

    [Fact]
    public async Task A_filter_hides_the_rows_Excel_hides_and_is_written_as_Excel_writes_it()
    {
        Worksheet sheet = Data(out Workbook book);
        sheet.Sort("A2:C16", new SortKey(2), new SortKey(1, true));

        Assert.True(sheet.Filter(2, FilterCriteria.Values("North", "East")).IsSuccess(out _, out _));
        Assert.True(sheet.Filter(1, FilterCriteria.Where(FilterOperator.GreaterThan, 3, true, FilterOperator.LessThanOrEqual, 13)).IsSuccess(out _, out _));
        using MemoryStream file = new();
        await book.SaveAsync(file);

        Assert.Equal("5,9,10,11,12,13,14,15,16", string.Join(",", Enumerable.Range(1, Values.Length).Where(sheet.IsRowHidden).Select(row => row + 1)));
        string xml = TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml");
        Assert.Contains("<autoFilter ref=\"A1:C16\"><filterColumn colId=\"1\"><customFilters and=\"1\"><customFilter operator=\"greaterThan\" val=\"3\" /><customFilter operator=\"lessThanOrEqual\" val=\"13\" /></customFilters></filterColumn><filterColumn colId=\"2\"><filters><filter val=\"North\" /><filter val=\"East\" /></filters></filterColumn></autoFilter>", xml);
        Assert.Empty(TestFiles.Validate(file));

        sheet.ClearFilters();
        Assert.DoesNotContain(Enumerable.Range(1, Values.Length), sheet.IsRowHidden);
        Assert.True(sheet.AutoFilter);
    }

    [Fact]
    public void Wildcards_blanks_and_numbers_in_their_format_are_matched()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Name";
        sheet["B1"] = "Share";
        sheet["A2"] = "Northwind";
        sheet["A3"] = "Contoso";
        sheet["A4"] = "north star";
        sheet["B2"] = Cell.Of(0.25).NumberFormat("0%");
        sheet["B3"] = Cell.Of(0.5).NumberFormat("0%");

        Assert.True(sheet.Filter(0, FilterCriteria.Where(FilterOperator.Equal, "north*")).IsSuccess(out _, out _));
        bool[] byName = [sheet.IsRowHidden(1), sheet.IsRowHidden(2), sheet.IsRowHidden(3)];
        sheet.ClearFilters();
        Assert.True(sheet.Filter(1, FilterCriteria.Values("25%", string.Empty)).IsSuccess(out _, out _));
        bool[] byShare = [sheet.IsRowHidden(1), sheet.IsRowHidden(2), sheet.IsRowHidden(3)];

        Assert.Equal([false, true, false], byName);
        Assert.Equal([false, true, false], byShare);
        Assert.Equal(ResultStatus.Invalid, sheet.Filter(7, FilterCriteria.Values("x")).Status);
        Assert.Throws<ArgumentException>(() => FilterCriteria.Where(FilterOperator.Equal, true));
    }
}
