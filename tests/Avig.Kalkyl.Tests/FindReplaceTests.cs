namespace Avig.Kalkyl.Tests;

/// <summary>
/// Find and Replace. The answer key is Excel 365 via COM (Range.Find, FindNext and Replace) on
/// the same cells: which cells each search finds, and what each replacement leaves. Excel searches
/// formulas in the language it runs in, Kalkyl in the file's English form; the cells here do not
/// depend on it.
/// </summary>
public class FindReplaceTests
{
    private const string Word = "total";

    private static Worksheet Sheet()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "Apple pie";
        sheet["A2"] = "apple";
        sheet["A3"] = Cell.FromFormula("A2&\"s\"", "apples");
        sheet["B1"] = Cell.Of(7).NumberFormat("\"Nr \"0");
        sheet["B2"] = 123;
        // Excel gives the sum the format of B1 when it is entered.
        sheet["B3"] = Cell.FromFormula("SUM(B1:B2)", 130).NumberFormat("\"Nr \"0");
        sheet["C1"] = "a*b";
        sheet["C2"] = "pp";

        return sheet;
    }

    private static FindOptions In(string range)
    {
        Assert.True(CellRange.TryParse(range, out CellRange parsed));

        return new FindOptions { Range = parsed };
    }

    private static string Found(Worksheet sheet, string what, FindOptions? options = null)
    {
        return string.Join(",", sheet.FindAll(what, options));
    }

    [Fact]
    public void Cells_are_found_as_Excel_finds_them()
    {
        Worksheet sheet = Sheet();

        Assert.Equal("A1,A2", Found(sheet, "apple"));
        Assert.Equal("A2", Found(sheet, "apple", new FindOptions { MatchEntireCell = true }));
        Assert.Equal("A1", Found(sheet, "Apple", new FindOptions { MatchCase = true }));
        Assert.Equal("A1,A2", Found(sheet, "a*e", new FindOptions { MatchEntireCell = true }));
        Assert.Equal("A1,A2", Found(sheet, "p?e"));
        Assert.Equal("C1", Found(sheet, "~*"));
        Assert.Equal(string.Empty, Found(sheet, "Nr"));
        Assert.Equal("B1,B3", Found(sheet, "Nr", new FindOptions { LookIn = FindIn.Values }));
        Assert.Equal("A3", Found(sheet, "apples", new FindOptions { LookIn = FindIn.Values, MatchEntireCell = true }));
        Assert.Equal(string.Empty, Found(sheet, "apples", new FindOptions { MatchEntireCell = true }));
        Assert.Equal("B3", Found(sheet, "B2"));
        Assert.Equal("B2", Found(sheet, "12"));
        Assert.Equal("B3", Found(sheet, "130", new FindOptions { LookIn = FindIn.Values }));
        Assert.Equal("A1,C1,A2,A3", Found(sheet, "a"));
        Assert.Equal("A1,A2,A3,C1", Found(sheet, "a", new FindOptions { Order = SearchOrder.ByColumns }));
        Assert.Equal("A2", Found(sheet, "apple", new FindOptions { Range = new CellRange(1, 0, 5, 5) }));

        Assert.True(sheet.Find("pie").IsSuccess(out CellAddress first));
        Assert.Equal("A1", first.ToString());
        Assert.Equal(ResultStatus.NotFound, sheet.Find("pear").Status);
    }

    [Fact]
    public void Replace_does_what_Excels_Replace_All_does()
    {
        Worksheet sheet = Sheet();

        Assert.True(sheet.Replace("p*e", "X", In("A1:C3")).IsSuccess(out int changed));
        Assert.Equal("AX X", sheet["A1"].Value.ToString());
        Assert.Equal("aX", sheet["A2"].Value.ToString());
        Assert.Equal("pp", sheet["C2"].Value.ToString());
        Assert.Equal(2, changed);

        Assert.True(sheet.Replace("2", "5", In("B2")).IsSuccess(out _));
        Assert.Equal((CellValue)153, sheet["B2"].Value);
        Assert.True(sheet.Replace("B2", "B1").IsSuccess(out _));
        Assert.Equal("SUM(B1:B1)", sheet["B3"].Formula);

        sheet["E2"] = "aaa";
        sheet["E3"] = "AbAB";
        sheet["E4"] = "abc";
        Assert.True(sheet.Replace("a", "b", In("E2")).IsSuccess(out _));
        Assert.True(sheet.Replace("ab", "x", In("E3")).IsSuccess(out _));
        Assert.True(sheet.Replace("*", "z", In("E4")).IsSuccess(out _));
        Assert.Equal("bbb", sheet["E2"].Value.ToString());
        Assert.Equal("xx", sheet["E3"].Value.ToString());
        Assert.Equal("z", sheet["E4"].Value.ToString());
    }

    [Fact]
    public void A_replacement_that_breaks_a_formula_changes_nothing()
    {
        Worksheet sheet = Sheet();
        sheet["E5"] = Cell.FromFormula("1+1");
        sheet["E6"] = "1+1";

        Result<int> result = sheet.Replace("+", "+(");

        Assert.Equal(ResultStatus.Invalid, result.Status);
        Assert.Equal("1+1", sheet["E5"].Formula);
        Assert.Equal("1+1", sheet["E6"].Value.ToString());
        Assert.Throws<ArgumentException>(() => sheet.Replace("a", "b", new FindOptions { LookIn = FindIn.Values }));
    }

    [Fact]
    public void Constants_are_entered_again_but_never_become_formulas()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "x";
        sheet["A2"] = Cell.Of("0012").NumberFormat("@");
        sheet["A3"] = Cell.Of(0.5).NumberFormat("0%");
        sheet["A4"] = new DateTime(2026, 1, 2);
        sheet["A5"] = Cell.Of("12").Bold();

        Assert.True(sheet.Replace("x", "=1+1").IsSuccess(out _));
        Assert.True(sheet.Replace("1", "3", In("A2")).IsSuccess(out _));
        Assert.True(sheet.Replace("50%", "75%", new FindOptions { MatchEntireCell = true }).IsSuccess(out _));
        Assert.True(sheet.Replace("2026-01", "2027-03").IsSuccess(out _));
        Assert.True(sheet.Replace("12", "13").IsSuccess(out _));

        Assert.Null(sheet["A1"].Formula);
        Assert.Equal("=1+1", sheet["A1"].Value.ToString());
        Assert.Equal("0032", sheet["A2"].Value.ToString());
        Assert.Equal((CellValue)0.75, sheet["A3"].Value);
        Assert.Equal("0%", sheet["A3"].Style.NumberFormat);
        Assert.Equal((CellValue)new DateTime(2027, 3, 2), sheet["A4"].Value);
        Assert.Equal((CellValue)13, sheet["A5"].Value);
        Assert.True(sheet["A5"].Style.Bold);
    }

    [Fact]
    public void Notes_comments_and_the_whole_workbook_are_searched()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("One").IsSuccess(out Worksheet? one));
        Assert.True(book.AddSheet("Two").IsSuccess(out Worksheet? two));
        one["A1"] = "total";
        two["B2"] = Cell.FromFormula("One!A1&\" total\"");
        Assert.True(one.AddNote("C3", new Note("Check the total")).IsSuccess(out _, out _));
        Assert.True(two.AddComment("D4", new Comment("Reviewer", "Looks fine") { Replies = [new CommentReply("Author", "Total agreed")] }).IsSuccess(out _, out _));

        Assert.Equal("C3", Found(one, "total", new FindOptions { LookIn = FindIn.Notes }));
        Assert.Equal("D4", Found(two, "agreed", new FindOptions { LookIn = FindIn.Comments }));
        Assert.Equal(["One!A1", "Two!B2"], book.FindAll(Word).Select(found => found.Sheet.Name + "!" + found.Cell));

        Assert.True(book.Replace("total", "sum").IsSuccess(out int changed));
        Assert.Equal(2, changed);
        Assert.Equal("sum", one["A1"].Value.ToString());
        Assert.Equal("One!A1&\" sum\"", two["B2"].Formula);
    }
}
