using System.Collections.Immutable;
using Avig.Kalkyl.Generators;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Diagnostics;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// The formula analyzer that ships with the package: formulas written as constant text are
/// checked when the code compiles, against the same table of functions as Fx.
/// </summary>
public class FormulaAnalyzerTests
{
    private static async Task<ImmutableArray<Diagnostic>> AnalyzeAsync(string statements)
    {
        string source = "using Avig.Kalkyl; public static class Probe { public static void Run(Worksheet sheet, Workbook book, string input) { " + statements + " } }";
        string[] platform = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator);
        List<MetadataReference> references = [.. platform.Select(path => (MetadataReference)MetadataReference.CreateFromFile(path))];
        references.Add(MetadataReference.CreateFromFile(typeof(Fx).Assembly.Location));
        references.Add(MetadataReference.CreateFromFile(typeof(Result).Assembly.Location));
        CSharpCompilation compilation = CSharpCompilation.Create("Probe", [CSharpSyntaxTree.ParseText(source)], references, new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable));
        Assert.Empty(compilation.GetDiagnostics().Where(diagnostic => diagnostic.Severity == DiagnosticSeverity.Error));
        CompilationWithAnalyzers analyzed = compilation.WithAnalyzers([new FormulaAnalyzer()]);

        return await analyzed.GetAnalyzerDiagnosticsAsync(TestContextToken());
    }

    private static CancellationToken TestContextToken()
    {
        return CancellationToken.None;
    }

    [Theory]
    [InlineData("=SUMM(A1:A3)", "KALK010", "'SUMM' is not a function Avig.Kalkyl calculates, so the formula gives #NAME?; did you mean SUM?")]
    [InlineData("=VLOKUP(1,A:B,2)", "KALK010", "'VLOKUP' is not a function Avig.Kalkyl calculates, so the formula gives #NAME?; did you mean VLOOKUP?")]
    [InlineData("=Frobnicate(1)", "KALK010", "'Frobnicate' is not a function Avig.Kalkyl calculates, so the formula gives #NAME?")]
    [InlineData("=ROUND(A1)", "KALK011", "ROUND takes 2 arguments, not 1")]
    [InlineData("=NOW(1)", "KALK011", "NOW takes 0 arguments, not 1")]
    [InlineData("=IF()", "KALK011", "IF takes 1 to 3 arguments, not 0")]
    [InlineData("=SUM()", "KALK011", "SUM takes at least 1 argument, not 0")]
    [InlineData("=T.TEST(A1:A3,B1:B3,2)", "KALK011", "T.TEST takes 4 arguments, not 3")]
    [InlineData("=SUM(A1:A3", "KALK012", "A ( in the formula is not closed.")]
    [InlineData("=SUM(A1))", "KALK012", "The formula has a ) without a (.")]
    [InlineData("=\"abc", "KALK012", "A text in the formula has no closing quote.")]
    [InlineData("='Q1!A1", "KALK012", "A sheet name in the formula has no closing apostrophe.")]
    [InlineData("=Sales[Amount", "KALK012", "A [ in the formula is not closed.")]
    [InlineData("={1,2", "KALK012", "A { in the formula is not closed.")]
    [InlineData("=", "KALK012", "The formula is empty.")]
    public async Task A_wrong_formula_is_reported(string formula, string id, string message)
    {
        ImmutableArray<Diagnostic> diagnostics = await AnalyzeAsync("Cell cell = Cell.FromFormula(" + SymbolDisplay.FormatLiteral(formula, true) + ");");

        Diagnostic diagnostic = Assert.Single(diagnostics);
        Assert.Equal(id, diagnostic.Id);
        Assert.Equal(message, diagnostic.GetMessage(System.Globalization.CultureInfo.InvariantCulture));
    }

    [Theory]
    [InlineData("=SUM(A1:A3)")]
    [InlineData("SUM(A1:A3)")]
    [InlineData("=NOW()")]
    [InlineData("=VLOOKUP(1,A:B,2,)")]
    [InlineData("=_xlfn.XLOOKUP(1,A:A,B:B)")]
    [InlineData("=LET(f,LAMBDA(x,x*2),f(3))")]
    [InlineData("=LET(_xlpm.total,SUM(A:A),_xlpm.total/2)")]
    [InlineData("=LAMBDA(x,x+1)(2)")]
    [InlineData("=MAP(A1:A3,LAMBDA(v,v*2))")]
    [InlineData("=Sales[[#This Row],[Amount]]*2+COUNTA(Sales['#Items])")]
    [InlineData("='Q1 (2026)'!A1+SUM('It''s'!B:B)")]
    [InlineData("=IF(A1>0,\"(\",\")\")&\"\"\"\"")]
    [InlineData("=SUM({1,2;3,4},5)")]
    [InlineData("=T.TEST(A1:A3,B1:B3,2,1)+LOG10(100)+ATAN2(1,1)")]
    [InlineData("=SWITCH(A1,1,\"one\",2,\"two\",\"other\")")]
    [InlineData("=GROUPBY(A2:A9,B2:B9,SUM)")]
    public async Task A_correct_formula_is_not_reported(string formula)
    {
        Assert.Empty(await AnalyzeAsync("Cell cell = Cell.FromFormula(" + SymbolDisplay.FormatLiteral(formula, true) + ");"));
    }

    [Fact]
    public async Task Every_method_that_takes_a_formula_is_checked()
    {
        ImmutableArray<Diagnostic> diagnostics = await AnalyzeAsync("""
            sheet.SetFormula(0, 0, "=ROUND(1)");
            book.Evaluate("=SUMM(1)");
            ConditionalFormat format = ConditionalFormat.WhenFormula("=AND(A1>0", new Style());
            Cell cached = Cell.FromFormula("=ABS()", 5);
            const string Constant = "=ROUND(2)";
            Cell fromConstant = Cell.FromFormula(Constant);
            """);

        Assert.Equal(["KALK011", "KALK010", "KALK012", "KALK011", "KALK011"], diagnostics.OrderBy(diagnostic => diagnostic.Location.SourceSpan.Start).Select(diagnostic => diagnostic.Id));
    }

    [Fact]
    public async Task Text_that_is_not_constant_and_other_methods_are_left_alone()
    {
        Assert.Empty(await AnalyzeAsync("""
            Cell fromInput = Cell.FromFormula(input);
            Cell text = Cell.Of("=SUMM(");
            sheet["A1"] = "=SUMM(";
            """));
    }
}