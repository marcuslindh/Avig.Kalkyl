namespace Avig.Kalkyl.Tests;

/// <summary>
/// 3D references (Jan:Mar!A1): the same cells on every sheet from the first to the last. The
/// functions Excel takes them in get the values of all those cells; in the others they are #REF!
/// or #VALUE!. Every expected value is what Excel 365 (via COM) gave for the same formula on the
/// same sheets, 2026-12-03.
/// </summary>
public class ThreeDReferenceTests
{
    private static Workbook Book(out Worksheet data)
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? first));
        Assert.True(book.AddSheet("Jan").IsSuccess(out Worksheet? jan));
        Assert.True(book.AddSheet("Feb").IsSuccess(out Worksheet? feb));
        Assert.True(book.AddSheet("Mar").IsSuccess(out Worksheet? mar));
        Assert.True(book.AddSheet("Other").IsSuccess(out Worksheet? other));
        jan["A1"] = 1;
        jan["A2"] = "x";
        jan["B1"] = 2;
        jan["B2"] = 3;
        feb["A1"] = 10;
        feb["A2"] = 20;
        feb["B2"] = true;
        mar["A1"] = 100;
        mar["A2"] = 5;
        mar["B2"] = -4;
        other["A1"] = 1000;
        data = first;

        return book;
    }

    private static CellValue Evaluate(string formula)
    {
        Workbook book = Book(out Worksheet data);
        Assert.True(book.Evaluate(formula, data).IsSuccess(out CellValue value));

        return value;
    }

    [Theory]
   [InlineData("=SUM(Jan:Mar!A1)", 111)]
   [InlineData("=SUM(Jan:Mar!A1:B2)", 137)]
   [InlineData("=SUM(Mar:Jan!A1)", 111)]
   [InlineData("=SUM(Jan:Jan!A1:B2)", 6)]
   [InlineData("=SUM(Feb:Other!A1)", 1110)]
   [InlineData("=SUM(Jan:Mar!A1,5,Other!A1)", 1116)]
   [InlineData("=AVERAGE(Jan:Mar!A1:B2)", 17.125)]
   [InlineData("=AVERAGEA(Jan:Mar!A1:B2)", 13.8)]
   [InlineData("=COUNT(Jan:Mar!A1:B2)", 8)]
   [InlineData("=COUNTA(Jan:Mar!A1:B2)", 10)]
   [InlineData("=MAX(Jan:Mar!A1:B2)", 100)]
   [InlineData("=MIN(Jan:Mar!A1:B2)", -4)]
   [InlineData("=MAXA(Jan:Mar!A1:B2)", 100)]
   [InlineData("=MINA(Jan:Mar!A1:B2)", -4)]
   [InlineData("=PRODUCT(Jan:Mar!A1)", 1000)]
   [InlineData("=STDEV(Jan:Mar!A1)", 54.74486277268398)]
   [InlineData("=STDEV.S(Jan:Mar!A1)", 54.74486277268398)]
   [InlineData("=STDEV.P(Jan:Mar!A1)", 44.698993277254019)]
   [InlineData("=VAR(Jan:Mar!A1)", 2997)]
   [InlineData("=VAR.P(Jan:Mar!A1)", 1998)]
   [InlineData("=VARA(Jan:Mar!A1:B2)", 961.28888888888889)]
   [InlineData("=STDEVA(Jan:Mar!A1:B2)", 31.004659148084322)]
   [InlineData("=SUM(Jan:Mar!A1)+1", 112)]
   [InlineData("=SUM(Jan:Mar!A:A)", 136)]
   [InlineData("=SUM(Jan:Mar!1:1)", 113)]
   [InlineData("=COUNT(Jan:Mar!A1:B2,1)", 9)]
   [InlineData("=SUM(Jan:Mar!$A$1)", 111)]
   [InlineData("=SUMSQ(Jan:Mar!A1)", 10101)]
   [InlineData("=MEDIAN(Jan:Mar!A1)", 10)]
   [InlineData("=LARGE(Jan:Mar!A1,1)", 100)]
   [InlineData("=SUM('Jan:Mar'!A1)", 111)]
   [InlineData("=SMALL(Jan:Mar!A1:B2,2)", 1)]
   [InlineData("=DEVSQ(Jan:Mar!A1)", 5994)]
   [InlineData("=AVEDEV(Jan:Mar!A1)", 42)]
   [InlineData("=GEOMEAN(Jan:Mar!A1)", 10)]
   [InlineData("=HARMEAN(Jan:Mar!A1)", 2.7027027027027022)]
   [InlineData("=PERCENTILE(Jan:Mar!A1,0.5)", 10)]
   [InlineData("=QUARTILE(Jan:Mar!A1,1)", 5.5)]
   [InlineData("=RANK(10,Jan:Mar!A1)", 2)]
   [InlineData("=STDEVP(Jan:Mar!A1)", 44.698993277254019)]
   [InlineData("=STDEVPA(Jan:Mar!A1:B2)", 29.41360229553667)]
   [InlineData("=VARP(Jan:Mar!A1)", 1998)]
   [InlineData("=VARPA(Jan:Mar!A1:B2)", 865.16)]
   [InlineData("=VAR.S(Jan:Mar!A1)", 2997)]
   [InlineData("=KURT(Jan:Mar!A1:B2)", 6.9563072054337312)]
   [InlineData("=SKEW(Jan:Mar!A1:B2)", 2.59537058554537)]
   [InlineData("=SUM(Feb:Mar!B2)", -4)]
   [InlineData("=PERCENTILE.INC(Jan:Mar!A1,0.5)", 10)]
   [InlineData("=LARGE(Jan:Mar!A1:B2,{1,2})", 100)]
   [InlineData("=COUNT(Jan:Mar!C5)", 0)]
   [InlineData("=SUM(Jan:Mar!C5)", 0)]
   [InlineData("=MAX(Jan:Mar!C5)", 0)]
    public void Numbers_match_Excel(string formula, double expected)
    {
        CellValue value = Evaluate(formula);

        Assert.True(value.TryGetNumber(out double actual), $"{formula} gave {value}.");
        Assert.True(Math.Abs(expected - actual) <= 1e-9 * Math.Max(1, Math.Abs(expected)), $"{formula} gave {actual:R}, Excel {expected:R}.");
    }

    [Theory]
   [InlineData("=CONCAT(Jan:Mar!A1)", "110100")]
   [InlineData("=TEXTJOIN(\",\",TRUE,Jan:Mar!A1)", "1,10,100")]
    public void Text_matches_Excel(string formula, string expected)
    {
        Assert.Equal((CellValue)expected, Evaluate(formula));
    }

    [Theory]
    [InlineData("=ISREF(Jan:Mar!A1)", false)]
    [InlineData("=AND(Jan:Mar!A1)", true)]
    [InlineData("=OR(Jan:Mar!A1)", true)]
    public void Booleans_match_Excel(string formula, bool expected)
    {
        Assert.Equal((CellValue)expected, Evaluate(formula));
    }

    [Theory]
   [InlineData("=COUNTBLANK(Jan:Mar!A1:B2)", "#VALUE!")]
   [InlineData("=Jan:Mar!A1", "#REF!")]
   [InlineData("=ABS(Jan:Mar!A1)", "#REF!")]
   [InlineData("=SUMIF(Jan:Mar!A1,\">0\")", "#VALUE!")]
   [InlineData("=COUNTIF(Jan:Mar!A1,\">0\")", "#VALUE!")]
   [InlineData("=ROWS(Jan:Mar!A1:A3)", "#VALUE!")]
   [InlineData("=SUMPRODUCT(Jan:Mar!A1)", "#REF!")]
   [InlineData("=AGGREGATE(9,0,Jan:Mar!A1)", "#VALUE!")]
   [InlineData("=INDEX(Jan:Mar!A1:B2,1,1)", "#VALUE!")]
   [InlineData("=MODE(Jan:Mar!A1,Jan:Mar!A1)", "#REF!")]
   [InlineData("=COUNTIFS(Jan:Mar!A1,\">0\")", "#VALUE!")]
   [InlineData("=MODE.SNGL(Jan:Mar!A1:B2)", "#REF!")]
   [InlineData("=AVERAGE(Feb:Feb!B2)", "#DIV/0!")]
   [InlineData("=SUBTOTAL(9,Jan:Mar!A1)", "#VALUE!")]
   [InlineData("=AVERAGE(Jan:Mar!C5)", "#DIV/0!")]
    public void Errors_match_Excel(string formula, string expected)
    {
        CellValue value = Evaluate(formula);

        Assert.True(value.TryGetError(out string? code), $"{formula}: expected {expected}, got {value}.");
        Assert.Equal(expected, code);
    }

    [Fact]
    public async Task A_formula_with_a_3D_reference_is_calculated_again_when_a_cell_on_one_of_the_sheets_changes()
    {
        Workbook book = Book(out Worksheet data);
        data["A1"] = Cell.FromFormula("SUM(Jan:Mar!A1)");
        await book.RecalculateAsync();
        Assert.Equal((CellValue)111, data["A1"].Value);

        Assert.True(book.Sheet("Feb").IsSuccess(out Worksheet? feb));
        feb["A1"] = 30;
        await book.RecalculateAsync();

        Assert.Equal((CellValue)131, data["A1"].Value);
    }

    [Fact]
    public async Task A_sheet_moved_out_of_the_range_by_removing_its_end_is_no_longer_counted()
    {
        Workbook book = Book(out Worksheet data);
        data["A1"] = Cell.FromFormula("SUM(Jan:Mar!A1)");

        Assert.True(book.RemoveSheet("Mar").IsSuccess(out _, out _));
        await book.RecalculateAsync();

        Assert.Equal("SUM(Jan:Feb!A1)", data["A1"].Formula);
        Assert.Equal((CellValue)11, data["A1"].Value);
    }
}
