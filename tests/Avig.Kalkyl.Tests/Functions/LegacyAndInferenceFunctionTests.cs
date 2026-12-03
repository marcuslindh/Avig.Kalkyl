namespace Avig.Kalkyl.Tests;

/// <summary>
/// TEXTSPLIT, the inverses and tests added with it (BETA.INV, GAMMA.INV, F.INV.RT, BINOM.INV,
/// HYPGEOM.DIST, NEGBINOM.DIST, T.TEST, F.TEST, CHISQ.TEST, Z.TEST) and the names Excel 2007 and
/// earlier gave the distributions. Every expected value is what Excel 365 (via COM) gave for the
/// same formula on the same cells, 2026-12-02.
/// </summary>
public class LegacyAndInferenceFunctionTests
{
    private static readonly (string, CellValue)[] Cells =
    [
        ("A1", 3), ("A2", 4), ("A3", 5), ("A4", 8), ("A5", 9), ("A6", 1), ("A7", 2), ("A8", 4), ("A9", 5), ("A10", 6),
        ("B1", 6), ("B2", 19), ("B3", 3), ("B4", 2), ("B5", 14), ("B6", 4), ("B7", 5), ("B8", 17), ("B9", 1), ("B10", 7),
        ("C1", 58), ("D1", 35), ("C2", 11), ("D2", 25), ("C3", 10), ("D3", 23),
        ("E1", 45.35), ("F1", 47.65), ("E2", 17.56), ("F2", 18.44), ("E3", 16.09), ("F3", 16.91),
    ];

    [Theory]
    [InlineData("=BETADIST(0.4,2,3)", 0.5248)]
    [InlineData("=BETADIST(2,8,10,1,3)", 0.6854705810546873)]
    [InlineData("=BETADIST(0,2,3)", 0)]
    [InlineData("=BETAINV(0.685470581,8,10,1,3)", 1.9999999999631426)]
    [InlineData("=BETAINV(0.5,2,3)", 0.3857275681323895)]
    [InlineData("=BETA.INV(0.2,0.5,0.5)", 0.09549150281252627)]
    [InlineData("=BETA.INV(0.999,30,2)", 0.9985123138630576)]
    [InlineData("=CHIDIST(18.307,10)", 0.05000058909139811)]
    [InlineData("=CHIDIST(0,3)", 1)]
    [InlineData("=CHIINV(0.050001,10)", 18.306973456961057)]
    [InlineData("=CHIINV(1,3)", 0)]
    [InlineData("=CHITEST(C1:D3,E1:F3)", 0.00030819201700830936)]
    [InlineData("=CHISQ.TEST(C1:C3,E1:E3)", 0.01588856044708738)]
    [InlineData("=CRITBINOM(6,0.5,0.75)", 4)]
    [InlineData("=BINOM.INV(100,0.3,0.5)", 30)]
    [InlineData("=BINOM.INV(1000000000,0.4,0.9)", 400019854)]
    [InlineData("=FDIST(15.2068649,6,4)", 0.009999999952464606)]
    [InlineData("=FINV(0.01,6,4)", 15.20686486115753)]
    [InlineData("=F.INV.RT(0.5,3,7)", 0.8709442531872849)]
    [InlineData("=F.INV.RT(1,3,7)", 0)]
    [InlineData("=FTEST(A1:A10,B1:B10)", 0.009034718516384066)]
    [InlineData("=F.TEST(A1:A5,B1:B8)", 0.08093295144365117)]
    [InlineData("=GAMMADIST(10.00001131,9,2,FALSE)", 0.03263913041829401)]
    [InlineData("=GAMMADIST(10.00001131,9,2,TRUE)", 0.06809400386978734)]
    [InlineData("=GAMMAINV(0.068094,9,2)", 10.00001119143718)]
    [InlineData("=GAMMA.INV(0.5,0.5,1)", 0.22746821155978644)]
    [InlineData("=GAMMA.INV(0,2,3)", 0)]
    [InlineData("=GAMMA.INV(0.9999,2,3)", 35.2691136674841)]
    [InlineData("=HYPGEOMDIST(1,4,8,20)", 0.3632610939112486)]
    [InlineData("=HYPGEOM.DIST(1,4,8,20,TRUE)", 0.46542827657378727)]
    [InlineData("=HYPGEOM.DIST(3,4,8,20,TRUE)", 0.9855521155830753)]
    [InlineData("=HYPGEOM.DIST(4,4,8,20,FALSE)", 0.014447884416924652)]
    [InlineData("=HYPGEOM.DIST(5,4,8,20,FALSE)", 0)]
    [InlineData("=HYPGEOM.DIST(500,1000,5000,10000,TRUE)", 0.5132947149806553)]
    [InlineData("=HYPGEOM.DIST(520,1000,5000,10000,TRUE)", 0.9141476494202263)]
    [InlineData("=HYPGEOM.DIST(480,1000,5000,10000,TRUE)", 0.09679011140011874)]
    [InlineData("=LOGINV(0.039084,3.5,1.2)", 4.000025218680638)]
    [InlineData("=LOGNORMDIST(4,3.5,1.2)", 0.03908355570680048)]
    [InlineData("=NEGBINOMDIST(10,5,0.25)", 0.05504866037517785)]
    [InlineData("=NEGBINOM.DIST(10,5,0.25,TRUE)", 0.31351405847817665)]
    [InlineData("=TDIST(1.959999998,60,2)", 0.05464492997592096)]
    [InlineData("=TDIST(1.959999998,60,1)", 0.02732246498796048)]
    [InlineData("=TINV(0.05464,60)", 1.9600411871272456)]
    [InlineData("=TINV(1,60)", 0)]
    [InlineData("=TINV(1.5,60)", -0.6786007206481388)]
    [InlineData("=TTEST(A1:A10,B1:B10,2,1)", 0.17885094465573936)]
    [InlineData("=TTEST(A1:A10,B1:B10,1,2)", 0.08747706829933817)]
    [InlineData("=T.TEST(A1:A10,B1:B10,2,3)", 0.18412287037857644)]
    [InlineData("=T.TEST(A1:A5,B1:B8,2,3)", 0.2954542099534615)]
    [InlineData("=WEIBULL(105,20,100,TRUE)", 0.929581390069277)]
    [InlineData("=WEIBULL(105,20,100,FALSE)", 0.035588864024503564)]
    [InlineData("=ZTEST(A1:A10,4)", 0.18764157405921242)]
    [InlineData("=ZTEST(A1:A10,6,2)", 0.9800836903776293)]
    [InlineData("=COLUMNS(TEXTSPLIT(\"a,b,c\",\",\"))", 3)]
    [InlineData("=ROWS(TEXTSPLIT(\"a,b;c,d,e\",\",\",\";\"))", 2)]
    [InlineData("=COLUMNS(TEXTSPLIT(\"a,b;c,d,e\",\",\",\";\"))", 3)]
    [InlineData("=COLUMNS(TEXTSPLIT(\"a,,b\",\",\",,TRUE))", 2)]
    [InlineData("=COLUMNS(TEXTSPLIT(\"aXbxc\",\"x\",,,1))", 3)]
    [InlineData("=COLUMNS(TEXTSPLIT(\"aXbxc\",\"x\"))", 2)]
    [InlineData("=ROWS(TEXTSPLIT(\"a;b;c\",,\";\"))", 3)]
    [InlineData("=COLUMNS(TEXTSPLIT(\"a-b_c\",{\"-\",\"_\"}))", 3)]
    [InlineData("=COLUMNS(TEXTSPLIT(\"a--b-c\",{\"-\",\"--\"}))", 3)]
    [InlineData("=HYPGEOM.DIST(9,10,8,20,FALSE)", 0)]
    [InlineData("=HYPGEOM.DIST(0,15,8,20,FALSE)", 0)]
    [InlineData("=HYPGEOM.DIST(5,4,8,20,TRUE)", 1)]
    [InlineData("=HYPGEOM.DIST(0,15,8,20,TRUE)", 0)]
    [InlineData("=HYPGEOM.DIST(1,0,8,20,FALSE)", 0)]
    [InlineData("=HYPGEOM.DIST(1,4,0,20,FALSE)", 0)]
    [InlineData("=HYPGEOMDIST(5,4,8,20)", 0)]
    [InlineData("=HYPGEOMDIST(0,15,8,20)", 0)]
    [InlineData("=BINOM.INV(0,0.5,0.5)", 0)]
    [InlineData("=NEGBINOM.DIST(0,1,0.5,FALSE)", 0.5)]
    [InlineData("=CHISQ.TEST(C1:D3,C1:D3)", 1)]
    [InlineData("=T.TEST(A1:A2,B1:B2,2,2)", 0.3014645268643005)]
    [InlineData("=TDIST(0,1,1)", 0.5)]
    public void Values_match_Excel(string formula, double expected)
    {
        double actual = Formula.Number(formula, Cells);

        // HYPGEOM.DIST over a population of 10 000 differs from Excel in the 12th digit.
        Assert.True(Math.Abs(expected - actual) <= 1e-9 * Math.Max(1, Math.Abs(expected)), $"{formula} gave {actual:R}, Excel {expected:R}.");
    }

    [Theory]
    [InlineData("=BETADIST(1.5,2,3)", "#NUM!")]
    [InlineData("=BETAINV(1,2,3)", "#NUM!")]
    [InlineData("=BETAINV(0,2,3)", "#NUM!")]
    [InlineData("=CHIINV(0,3)", "#NUM!")]
    [InlineData("=CHISQ.TEST(C1:D3,E1:E3)", "#N/A")]
    [InlineData("=CHISQ.TEST(C1,E1)", "#N/A")]
    [InlineData("=BINOM.INV(10,0.5,0)", "#NUM!")]
    [InlineData("=BINOM.INV(10,0.5,1)", "#NUM!")]
    [InlineData("=F.INV.RT(0,3,7)", "#NUM!")]
    [InlineData("=GAMMA.INV(1,2,3)", "#NUM!")]
    [InlineData("=NEGBINOM.DIST(0,1,1,FALSE)", "#NUM!")]
    [InlineData("=NEGBINOM.DIST(3,2,0,TRUE)", "#NUM!")]
    [InlineData("=NEGBINOM.DIST(3,2,0,FALSE)", "#NUM!")]
    [InlineData("=NEGBINOM.DIST(3,2,1,TRUE)", "#NUM!")]
    [InlineData("=TDIST(-1,60,1)", "#NUM!")]
    [InlineData("=TDIST(1,60,3)", "#NUM!")]
    [InlineData("=T.TEST(A1:A5,B1:B8,2,1)", "#N/A")]
    [InlineData("=T.TEST(A1:A10,B1:B10,3,1)", "#NUM!")]
    [InlineData("=Z.TEST(A1:A10,4,0)", "#NUM!")]
    [InlineData("=Z.TEST(A1,4)", "#DIV/0!")]
    [InlineData("=INDEX(TEXTSPLIT(\"a,b;c,d,e\",\",\",\";\"),1,3)", "#N/A")]
    [InlineData("=TEXTSPLIT(\"\",\",\")", "#VALUE!")]
    [InlineData("=TEXTSPLIT(\",\",\",\",,TRUE)", "#CALC!")]
    [InlineData("=TEXTSPLIT(\"abc\",\"\")", "#VALUE!")]
    [InlineData("=HYPGEOM.DIST(-1,4,8,20,FALSE)", "#NUM!")]
    [InlineData("=HYPGEOM.DIST(1,25,8,20,FALSE)", "#NUM!")]
    [InlineData("=HYPGEOM.DIST(1,4,25,20,FALSE)", "#NUM!")]
    [InlineData("=BINOM.INV(10,0,0.5)", "#NUM!")]
    [InlineData("=BINOM.INV(10,1,0.5)", "#NUM!")]
    [InlineData("=BETA.INV(1,2,3)", "#NUM!")]
    [InlineData("=BETA.INV(0.5,2,3,2,2)", "#NUM!")]
    [InlineData("=ROWS(TEXTSPLIT(\",\",\",\",,TRUE))", "#CALC!")]
    [InlineData("=TEXTSPLIT(\";\",\",\",\";\",TRUE)", "#CALC!")]
    [InlineData("=NEGBINOM.DIST(3,0,0.5,FALSE)", "#NUM!")]
    [InlineData("=GAMMA.INV(0.5,2,0)", "#NUM!")]
    [InlineData("=F.INV.RT(0.5,0.5,7)", "#NUM!")]
    [InlineData("=T.TEST(A1,B1:B5,2,2)", "#DIV/0!")]
    [InlineData("=Z.TEST(A1:A10,4,-1)", "#NUM!")]
    public void Errors_match_Excel(string formula, string expected)
    {
        CellValue value = Formula.Evaluate(formula, Cells);

        Assert.True(value.TryGetError(out string? code), $"{formula}: expected {expected}, got {value}.");
        Assert.Equal(expected, code);
    }

    [Theory]
    [InlineData("=TEXTSPLIT(\"a,b,c\",\",\")", "a")]
    [InlineData("=INDEX(TEXTSPLIT(\"a,b,c\",\",\"),1,3)", "c")]
    [InlineData("=INDEX(TEXTSPLIT(\"a,b;c,d,e\",\",\",\";\",,,\"-\"),1,3)", "-")]
    [InlineData("=INDEX(TEXTSPLIT(\"a,,b\",\",\"),1,2)", "")]
    [InlineData("=INDEX(TEXTSPLIT(\"a--b-c\",{\"-\",\"--\"}),1,2)", "b")]
    [InlineData("=TEXTSPLIT(\"a\",\",\")", "a")]
    [InlineData("=TEXTSPLIT(\" \",\",\")", " ")]
    public void Text_matches_Excel(string formula, string expected)
    {
        Assert.Equal((CellValue)expected, Formula.Evaluate(formula, Cells));
    }

    [Fact]
    public void A_hypergeometric_sum_over_a_large_population_stops_early()
    {
        // The series stops once its terms no longer count, so a billion successes take no time.
        System.Diagnostics.Stopwatch watch = System.Diagnostics.Stopwatch.StartNew();

        double below = Formula.Number("=HYPGEOM.DIST(500000000,1000000000,1500000000,3000000000,TRUE)");
        double above = Formula.Number("=HYPGEOM.DIST(500010000,1000000000,1500000000,3000000000,TRUE)");

        Assert.InRange(below, 0.49, 0.51);
        Assert.True(above > below);
        Assert.True(watch.Elapsed < TimeSpan.FromSeconds(2), $"Took {watch.Elapsed.TotalSeconds:N1} s.");
    }
}
