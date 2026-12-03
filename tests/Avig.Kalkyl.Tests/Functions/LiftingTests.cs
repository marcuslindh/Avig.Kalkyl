namespace Avig.Kalkyl.Tests;

/// <summary>
/// Lifting: in a dynamic array formula a function that takes a single value and gets an array or
/// a range is called once for each item and gives an array (SUMIFS(B:B, A:A, {4;5;9})). The
/// arrays are seen through ARRAYTOTEXT. Every expected value is what Excel 365 (via COM) gave for
/// the same formula on the same cells, 2026-12-03.
/// Excel there is Swedish, so its separators and error names were turned into the English ones.
/// </summary>
public class LiftingTests
{
    private static readonly (string, CellValue)[] Cells =
    [
        ("A1", 3), ("A2", 4), ("A3", 5), ("A4", 8), ("A5", 9), ("A6", 1), ("A7", 2), ("A8", 4), ("A9", 5), ("A10", 6),
        ("B1", 6), ("B2", 19), ("B3", 3), ("B4", 2), ("B5", 14), ("B6", 4), ("B7", 5), ("B8", 17), ("B9", 1), ("B10", 7),
        ("C1", 58), ("D1", 35), ("C2", 11), ("D2", 25), ("C3", 10), ("D3", 23),
        ("E1", 45.35), ("F1", 47.65), ("E2", 17.56), ("F2", 18.44), ("E3", 16.09), ("F3", 16.91),
        ("G1", "pear"), ("G2", "Apple"), ("G3", "fig"), ("G4", "apple"), ("G6", "Pear"),
        ("H1", 3), ("H2", "x"), ("H3", true), ("H5", 1.5), ("H6", "b"),
    ];

    [Theory]
    [InlineData("=MAX(A1:A3,4)", 5)]
    [InlineData("=SUM(ABS(-A1:A3))", 12)]
    [InlineData("=N(H1:H3)", 3)]
    [InlineData("=SUMPRODUCT(A1:A3,B1:B3)", 109)]
    [InlineData("=ROWS(A1:A3)", 3)]
    [InlineData("=MIN(1/A1:A3)", 0.2)]
    public void Numbers_match_Excel(string formula, double expected)
    {
        double actual = Formula.Number(formula, Cells);

        Assert.True(Math.Abs(expected - actual) <= 1e-9 * Math.Max(1, Math.Abs(expected)), $"{formula} gave {actual:R}, Excel {expected:R}.");
    }

    [Theory]
    [InlineData("=ARRAYTOTEXT(ABS(-A1:A3))", "3, 4, 5")]
    [InlineData("=ARRAYTOTEXT(SUMIFS(B1:B10,A1:A10,{4;5;9}))", "36, 4, 14")]
    [InlineData("=ARRAYTOTEXT(COUNTIF(A1:A10,A1:A3))", "1, 2, 2")]
    [InlineData("=ARRAYTOTEXT(SUMIF(A1:A10,\">\"&{3,5}))", "41, 23")]
    [InlineData("=ARRAYTOTEXT(VLOOKUP({4;9},A1:B10,2,FALSE))", "19, 14")]
    [InlineData("=ARRAYTOTEXT(XLOOKUP({8;1},A1:A10,B1:B10))", "2, 4")]
    [InlineData("=ARRAYTOTEXT(MATCH({5,2},A1:A10,0))", "3, 7")]
    [InlineData("=ARRAYTOTEXT(INDEX(B1:B10,{1;3;5}))", "6, 3, 14")]
    [InlineData("=ARRAYTOTEXT(INDEX(A1:B10,{1;2},{2,1}))", "6, 3, 19, 4")]
    [InlineData("=ARRAYTOTEXT(IF(A1:A4>4,B1:B4,-B1:B4))", "-6, -19, 3, 2")]
    [InlineData("=ARRAYTOTEXT(IF(A1:A4>4,\"big\",\"small\"))", "small, small, big, big")]
    [InlineData("=ARRAYTOTEXT(IF({TRUE;FALSE},A1:A2,B1:B2))", "3, 19")]
    [InlineData("=ARRAYTOTEXT(IFERROR(1/(A1:A3-4),\"x\"))", "-1, x, 1")]
    [InlineData("=ARRAYTOTEXT(LEFT(G1:G3,2))", "pe, Ap, fi")]
    [InlineData("=ARRAYTOTEXT(LEN(G1:G6))", "4, 5, 3, 5, 0, 4")]
    [InlineData("=ARRAYTOTEXT(UPPER(G1:G3)&\"!\")", "PEAR!, APPLE!, FIG!")]
    [InlineData("=ARRAYTOTEXT(TEXT(A1:A3,\"00\"))", "03, 04, 05")]
    [InlineData("=ARRAYTOTEXT(ROUND(E1:E3,{0,1}))", "45, 45.4, 18, 17.6, 16, 16.1")]
    [InlineData("=ARRAYTOTEXT(CHOOSE({1;2;1},\"a\",\"b\"))", "a, b, a")]
    [InlineData("=ARRAYTOTEXT(CHOOSE({1;2},A1:A2,B1:B2))", "3, 19")]
    [InlineData("=ARRAYTOTEXT(DATE(2026,{1;2;3},1))", "46023, 46054, 46082")]
    [InlineData("=ARRAYTOTEXT(ISNUMBER(H1:H6))", "TRUE, FALSE, FALSE, FALSE, TRUE, FALSE")]
    [InlineData("=ARRAYTOTEXT(ISBLANK(H3:H5))", "FALSE, TRUE, FALSE")]
    [InlineData("=ARRAYTOTEXT(MOD(A1:A5,3))", "0, 1, 2, 2, 0")]
    [InlineData("=ARRAYTOTEXT(POWER(2,{1,2,3}))", "2, 4, 8")]
    [InlineData("=ARRAYTOTEXT(SQRT(A1:A2))", "1.73205080756888, 2")]
    [InlineData("=ARRAYTOTEXT(IFS(A1:A3>4,\"x\",TRUE,\"y\"))", "y, y, x")]
    [InlineData("=ARRAYTOTEXT(SWITCH(A1:A3,3,\"three\",4,\"four\",\"other\"))", "three, four, other")]
    [InlineData("=ARRAYTOTEXT(SUBSTITUTE(G1:G2,\"p\",\"P\"))", "Pear, APPle")]
    [InlineData("=ARRAYTOTEXT(MID(\"abcdef\",{1,3},2))", "ab, cd")]
    [InlineData("=ARRAYTOTEXT(SEARCH(\"p\",G1:G4))", "1, 2, #VALUE!, 2")]
    [InlineData("=ARRAYTOTEXT(TEXTJOIN(\"-\",TRUE,G1:G3))", "pear-Apple-fig")]
    [InlineData("=ARRAYTOTEXT(CONCAT(G1:G3))", "pearApplefig")]
    [InlineData("=ARRAYTOTEXT(ROW(A1:A3))", "1, 2, 3")]
    [InlineData("=ARRAYTOTEXT(COLUMN(A1:C1))", "1, 2, 3")]
    [InlineData("=ARRAYTOTEXT(LARGE(A1:A10,{1,2,3}))", "9, 8, 6")]
    [InlineData("=ARRAYTOTEXT(SMALL(A1:A10,{1;2}))", "1, 2")]
    [InlineData("=ARRAYTOTEXT(PERCENTILE(A1:A10,{0.25,0.75}))", "3.25, 5.75")]
    [InlineData("=ARRAYTOTEXT(RANK(A1:A3,A1:A10))", "8, 6, 4")]
    [InlineData("=ARRAYTOTEXT(SEQUENCE({2;3}))", "1, 1")]
    [InlineData("=ARRAYTOTEXT(INDEX(A1:A10,SEQUENCE(3)))", "3, 4, 5")]
    [InlineData("=ARRAYTOTEXT(VLOOKUP(A1:A3,A1:B10,2,0)+1)", "7, 20, 4")]
    [InlineData("=ARRAYTOTEXT(MAP(A1:A3,LAMBDA(x,ABS(x)*2)))", "6, 8, 10")]
    [InlineData("=ARRAYTOTEXT(IF(A1:A3>4,A1:A3))", "FALSE, FALSE, 5")]
    [InlineData("=ARRAYTOTEXT(NOT(A1:A3>4))", "TRUE, TRUE, FALSE")]
    [InlineData("=ARRAYTOTEXT(EXACT(G1:G2,\"pear\"))", "TRUE, FALSE")]
    [InlineData("=ARRAYTOTEXT(REPT(\"*\",A1:A3))", "***, ****, *****")]
    [InlineData("=ARRAYTOTEXT(VALUE({\"1\";\"2\"}))", "1, 2")]
    [InlineData("=ARRAYTOTEXT(IFNA(MATCH({3;99},A1:A10,0),0))", "1, 0")]
    [InlineData("=ARRAYTOTEXT(COUNTIFS(A1:A10,\">=\"&{2;5},B1:B10,\">3\"))", "6, 2")]
    [InlineData("=ARRAYTOTEXT(AVERAGEIF(A1:A10,{4;5},B1:B10))", "18, 2")]
    [InlineData("=ARRAYTOTEXT(MAXIFS(B1:B10,A1:A10,{4;5}))", "19, 3")]
    [InlineData("=ARRAYTOTEXT(HLOOKUP(2,{1,2;3,4},{1;2},0))", "2, 4")]
    [InlineData("=ARRAYTOTEXT(INT(E1:F2))", "45, 47, 17, 18")]
    [InlineData("=ARRAYTOTEXT(SIGN({-2,0,3}))", "-1, 0, 1")]
    [InlineData("=ARRAYTOTEXT(ABS(-A1:A3)+ABS(-B1:B2))", "9, 23, #N/A")]
    [InlineData("=ARRAYTOTEXT(TRIM(\" \"&G1:G2&\" \"))", "pear, Apple")]
    [InlineData("=ARRAYTOTEXT(FIND({\"a\",\"e\"},\"pear\"))", "3, 2")]
    [InlineData("=ARRAYTOTEXT(XLOOKUP(A1:A2,A1:A10,B1:B10)*{1,10})", "6, 60, 19, 190")]
    [InlineData("=ARRAYTOTEXT(DATE({\"x\";2026},{1;2},1))", "#VALUE!, 46054")]
    [InlineData("=ARRAYTOTEXT(MID({\"x\";\"abc\"},{\"q\";2},1))", "#VALUE!, b")]
    [InlineData("=ARRAYTOTEXT(COMBIN({\"a\";5;6},{2;\"b\";3}))", "#VALUE!, #VALUE!, 20")]
    [InlineData("=ARRAYTOTEXT(DAYS360(A1:A3,B1:B3))", "3, 15, -2")]
    public void Text_matches_Excel(string formula, string expected)
    {
        Assert.Equal((CellValue)expected, Formula.Evaluate(formula, Cells));
    }

    [Theory]
    [InlineData("=AND(A1:A3>2)", true)]
    public void Booleans_match_Excel(string formula, bool expected)
    {
        Assert.Equal((CellValue)expected, Formula.Evaluate(formula, Cells));
    }

    [Theory]
    [InlineData("=ARRAYTOTEXT(OFFSET(A1,{0;1},0))", "#CALC!")]
    public void Errors_match_Excel(string formula, string expected)
    {
        CellValue value = Formula.Evaluate(formula, Cells);

        Assert.True(value.TryGetError(out string? code), $"{formula}: expected {expected}, got {value}.");
        Assert.Equal(expected, code);
    }
}
