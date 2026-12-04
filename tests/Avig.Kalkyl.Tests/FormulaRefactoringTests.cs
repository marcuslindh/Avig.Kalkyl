using System.Collections.Immutable;
using System.Reflection;
using System.Runtime.Loader;
using Avig.Kalkyl.CodeFixes;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CodeActions;
using Microsoft.CodeAnalysis.CodeRefactorings;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.Text;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// The refactoring "Build the formula with Fx": the C# it writes, that the C# compiles, and that
/// running it gives the formula it replaced.
/// </summary>
public class FormulaRefactoringTests
{
    private const string Marker = "/*here*/";

    private static List<MetadataReference> References()
    {
        string[] platform = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator);
        List<MetadataReference> references = [.. platform.Select(path => (MetadataReference)MetadataReference.CreateFromFile(path))];
        references.Add(MetadataReference.CreateFromFile(typeof(Fx).Assembly.Location));
        references.Add(MetadataReference.CreateFromFile(typeof(Result).Assembly.Location));

        return references;
    }

    /// <summary>The source after the refactoring at the marker, or empty when it is not offered.</summary>
    private static async Task<string> RefactorAsync(string source)
    {
        int at = source.IndexOf(Marker, StringComparison.Ordinal) + Marker.Length;
        using AdhocWorkspace workspace = new();
        Project project = workspace.AddProject("Probe", LanguageNames.CSharp)
            .WithMetadataReferences(References())
            .WithCompilationOptions(new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable));
        Microsoft.CodeAnalysis.Document document = project.AddDocument("Probe.cs", SourceText.From(source));
        List<CodeAction> actions = [];
        CodeRefactoringContext context = new(document, new TextSpan(at, 0), actions.Add, CancellationToken.None);

        await new FormulaRefactoring().ComputeRefactoringsAsync(context);

        if (actions.Count == 0)
        {
            return string.Empty;
        }

        CodeAction action = Assert.Single(actions);
        Assert.Equal(FormulaRefactoring.Title, action.Title);
        ImmutableArray<CodeActionOperation> operations = await action.GetOperationsAsync(CancellationToken.None);
        Solution changed = Assert.Single(operations.OfType<ApplyChangesOperation>()).ChangedSolution;

        return (await changed.GetDocument(document.Id)!.GetTextAsync()).ToString();
    }

    private static string Probe(string formula)
    {
        return "using Avig.Kalkyl; public static class Probe { public static string Make() { Cell cell = Cell.FromFormula(" + Marker + SymbolDisplay.FormatLiteral(formula, true) + "); return cell.Formula!; } }";
    }

    /// <summary>Compiles the source and runs Probe.Make.</summary>
    private static string Run(string source)
    {
        CSharpCompilation compilation = CSharpCompilation.Create("Probe" + Guid.NewGuid().ToString("N"), [CSharpSyntaxTree.ParseText(source)], References(), new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable));
        using MemoryStream assembly = new();
        Microsoft.CodeAnalysis.Emit.EmitResult emitted = compilation.Emit(assembly);
        Assert.True(emitted.Success, string.Join("\n", emitted.Diagnostics));
        assembly.Position = 0;
        AssemblyLoadContext context = new("Probe", true);

        try
        {
            Assembly loaded = context.LoadFromStream(assembly);

            return (string)loaded.GetType("Probe")!.GetMethod("Make")!.Invoke(null, null)!;
        }
        finally
        {
            context.Unload();
        }
    }

    [Theory]
    [InlineData("=SUM(A1:A3)", "Fx.Sum(Fx.Ref(\"A1:A3\"))", null)]
    [InlineData("=ROUND(SUM(A1:A3)*1.25,0)", "Fx.Round(Fx.Sum(Fx.Ref(\"A1:A3\")) * 1.25, 0)", null)]
    [InlineData("=IF(A1>0,\"yes\",\"no\")", "Fx.If(Fx.Ref(\"A1\") > 0, \"yes\", \"no\")", null)]
    [InlineData("=A1&\" kr\"", "Fx.Ref(\"A1\") & \" kr\"", null)]
    [InlineData("=(A1+B1)*2", "(Fx.Ref(\"A1\") + Fx.Ref(\"B1\")) * 2", null)]
    [InlineData("=A1-(B1-C1)", "Fx.Ref(\"A1\") - (Fx.Ref(\"B1\") - Fx.Ref(\"C1\"))", null)]
    [InlineData("=2^3+A1", "((FxValue)2).Power(3) + Fx.Ref(\"A1\")", null)]
    [InlineData("=-A1*2", "-Fx.Ref(\"A1\") * 2", null)]
    [InlineData("=A1=B1", "Fx.Ref(\"A1\") == Fx.Ref(\"B1\")", null)]
    [InlineData("=A1&B1=\"x\"", "(Fx.Ref(\"A1\") & Fx.Ref(\"B1\")) == \"x\"", null)]
    [InlineData("=\"x\"&(A1=B1)", "\"x\" & Fx.Ref(\"A1\") == Fx.Ref(\"B1\")", "\"x\"&(A1=B1)")]
    [InlineData("=\"a\"&\"b\"", "((FxValue)\"a\") & \"b\"", null)]
    [InlineData("=SUMIFS('Sales 2026'!B:B,'Sales 2026'!A:A,\"East\")", "Fx.SumIfs(Fx.Ref(\"'Sales 2026'!B:B\"), Fx.Ref(\"'Sales 2026'!A:A\"), \"East\")", null)]
    [InlineData("=VLOOKUP(A1,Data!$A:$C,3,FALSE)", "Fx.VLookup(Fx.Ref(\"A1\"), Fx.Ref(\"Data!$A:$C\"), 3, false)", null)]
    [InlineData("=XLOOKUP(A1,B:B,C:C,,-1)", "Fx.XLookup(Fx.Ref(\"A1\"), Fx.Ref(\"B:B\"), Fx.Ref(\"C:C\"), matchMode: -1)", null)]
    [InlineData("=Sales[Amount]*2", "Fx.Table(\"Sales\")[\"Amount\"] * 2", null)]
    [InlineData("=SUM(Sales[[#This Row],[Unit Price]])", "Fx.Sum(Fx.Table(\"Sales\").ThisRow(\"Unit Price\"))", null)]
    [InlineData("=COUNTA(Sales['#Items])+ROWS(Sales[#All])", "Fx.CountA(Fx.Table(\"Sales\")[\"#Items\"]) + Fx.Rows(Fx.Table(\"Sales\").All)", null)]
    [InlineData("=TaxRate*A1", "Fx.Name(\"TaxRate\") * Fx.Ref(\"A1\")", null)]
    [InlineData("=IFERROR(A1/B1,#N/A)", "Fx.IfError(Fx.Ref(\"A1\") / Fx.Ref(\"B1\"), Fx.Na())", "IFERROR(A1/B1,NA())")]
    [InlineData("=50%*A1", "((FxValue)50).Percent() * Fx.Ref(\"A1\")", null)]
    [InlineData("=SUM(D1#)", "Fx.Sum(Fx.Ref(\"D1#\"))", null)]
    [InlineData("=LOG10(100)+NOW()", "Fx.Log10(100) + Fx.Now()", null)]
    [InlineData("=_xlfn.XLOOKUP(1,A:A,B:B)", "Fx.XLookup(1, Fx.Ref(\"A:A\"), Fx.Ref(\"B:B\"))", "XLOOKUP(1,A:A,B:B)")]
    public async Task A_formula_becomes_Fx_that_builds_it(string formula, string expected, string? built)
    {
        string source = await RefactorAsync(Probe(formula));

        Assert.NotEmpty(source);
        Assert.True(source.Contains("Cell.FromFormula(" + Marker + expected + ")", StringComparison.Ordinal), source);
        Assert.Equal(built ?? formula.TrimStart('='), Run(source));
    }

    [Theory]
    [InlineData("={1,2}")]
    [InlineData("=LET(x,1,x+1)")]
    [InlineData("=MAP(A1:A3,LAMBDA(v,v*2))")]
    [InlineData("=GROUPBY(A2:A9,B2:B9,SUM)")]
    [InlineData("=VLOOKUP(A1,B:C,2,)")]
    [InlineData("=A1:A3 B2:B4")]
    [InlineData("=SUMM(A1)")]
    [InlineData("=SUM(A1")]
    [InlineData("=[@Amount]*2")]
    [InlineData("=#REF!")]
    public async Task A_formula_without_an_Fx_form_is_left_alone(string formula)
    {
        Assert.Empty(await RefactorAsync(Probe(formula)));
    }

    [Fact]
    public async Task Only_a_place_that_takes_Fx_gets_it()
    {
        string condition = await RefactorAsync("using Avig.Kalkyl; public static class Probe { public static ConditionalFormat Make() => ConditionalFormat.WhenFormula(" + Marker + "\"=A1>0\", new Style()); }");
        Assert.Contains("ConditionalFormat.WhenFormula(" + Marker + "Fx.Ref(\"A1\") > 0, new Style())", condition);

        Assert.Empty(await RefactorAsync("using Avig.Kalkyl; public static class Probe { public static ConditionalFormat Make() => ConditionalFormat.WhenFormula(" + Marker + "\"=A1+1\", new Style()); }"));
        Assert.Empty(await RefactorAsync("using Avig.Kalkyl; public static class Probe { public static void Make(Worksheet sheet) => sheet.SetFormula(0, 0, " + Marker + "\"=SUM(A1:A3)\"); }"));
        Assert.Empty(await RefactorAsync("using Avig.Kalkyl; public static class Probe { public static Cell Make(string text) => Cell.FromFormula(" + Marker + "text); }"));

        string evaluated = await RefactorAsync("using Avig.Kalkyl; public static class Probe { public static object Make(Workbook book) => book.Evaluate(" + Marker + "\"=SUM(A1:A3)\"); }");
        Assert.Contains("book.Evaluate(" + Marker + "Fx.Sum(Fx.Ref(\"A1:A3\")))", evaluated);
    }

    [Fact]
    public async Task Without_a_using_the_names_stay_qualified()
    {
        string source = await RefactorAsync("public static class Probe { public static string Make() { Avig.Kalkyl.Cell cell = Avig.Kalkyl.Cell.FromFormula(" + Marker + "\"=ABS(A1)\"); return cell.Formula!; } }");

        Assert.Contains("global::Avig.Kalkyl.Fx.Abs(global::Avig.Kalkyl.Fx.Ref(\"A1\"))", source);
        Assert.Equal("ABS(A1)", Run(source));
    }
}