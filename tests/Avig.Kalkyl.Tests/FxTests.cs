using System.Collections.Immutable;
using System.Reflection;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.FxGen;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CSharp;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// Formulas built with <see cref="Fx"/>: the generated methods match the table and the formula
/// engine, every method gives a formula the engine reads, the text is what one would write by
/// hand (parentheses, quotes, sheet names), a built formula calculates as the same formula written
/// as text, and the mistakes the API is there to catch do not compile.
/// </summary>
public class FxTests
{
    private static string Root()
    {
        Assert.True(FxGenerator.TryFindRoot(AppContext.BaseDirectory, out string root), "The tests run inside the repository.");

        return root;
    }

    private static IReadOnlyList<FxFunction> Table()
    {
        return FxGenerator.Parse(File.ReadAllText(Path.Combine(Root(), FxGenerator.TablePath)));
    }

    [Fact]
    public void The_generated_methods_are_what_the_table_gives()
    {
        string table = File.ReadAllText(Path.Combine(Root(), FxGenerator.TablePath));
        string generated = File.ReadAllText(Path.Combine(Root(), FxGenerator.OutputPath));

        // Run tools/Avig.Kalkyl.FxGen after changing Fx/functions.txt.
        Assert.Equal(FxGenerator.Generate(table), generated);
        Assert.Equal(FxGenerator.GenerateFormulaTable(table), File.ReadAllText(Path.Combine(Root(), FxGenerator.FormulaTablePath)));
    }

    [Fact]
    public void Every_function_of_the_engine_is_in_the_table_with_the_engines_number_of_arguments()
    {
        IReadOnlyList<FxFunction> table = Table();
        List<string> problems = [];

        Assert.Equal(FunctionLibrary.Names.Order(StringComparer.Ordinal), table.Select(function => function.Name).Order(StringComparer.Ordinal));

        foreach (FxFunction function in table)
        {
            Assert.True(FunctionLibrary.TryGet(function.Name, out FunctionDefinition? definition));

            if (function.Manual == true)
            {
                if (typeof(Fx).GetMethods(BindingFlags.Public | BindingFlags.Static).Any(method => method.Name == function.Method) == false)
                {
                    problems.Add(function.Name + ": no hand-written method " + function.Method);
                }
            }

            if (function.MinArguments != definition.MinArguments || function.MaxArguments != definition.MaxArguments)
            {
                problems.Add($"{function.Name}: table {function.MinArguments}-{function.MaxArguments}, engine {definition.MinArguments}-{definition.MaxArguments}");
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void Every_generated_method_gives_a_formula_the_engine_reads_and_knows()
    {
        Dictionary<string, FxFunction> table = Table().Where(function => function.Manual == false).ToDictionary(function => function.Method, StringComparer.Ordinal);
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));
        List<string> problems = [];
        int checkedMethods = 0;

        foreach (MethodInfo method in typeof(Fx).GetMethods(BindingFlags.Public | BindingFlags.Static).Where(method => table.ContainsKey(method.Name) == true && method.GetParameters().All(parameter => parameter.ParameterType.Name.StartsWith("Func", StringComparison.Ordinal) == false) == true))
        {
            FxFunction function = table[method.Name];

            foreach (bool all in new[] { false, true })
            {
                object?[] arguments = [.. method.GetParameters().Select(parameter => Sample(parameter, all))];
                string formula = ((FxValue)method.Invoke(null, arguments)!).ToString();

                if (formula.StartsWith(function.Name + "(", StringComparison.Ordinal) == false || FormulaParser.Parse(formula).IsSuccess(out _) == false)
                {
                    problems.Add(method.Name + ": " + formula);

                    continue;
                }

                Assert.True(book.Evaluate(formula, sheet).IsSuccess(out CellValue value));

                if (value.TryGetError(out string? code) == true && code == "#NAME?")
                {
                    problems.Add(method.Name + " is #NAME?: " + formula);
                }
            }

            checkedMethods++;
        }

        Assert.Empty(problems);
        Assert.Equal(table.Count, checkedMethods);
    }

    /// <summary>A value for a parameter: the required ones and, with <paramref name="all"/>, the optional ones too; repeated ones are left empty.</summary>
    private static object? Sample(ParameterInfo parameter, bool all)
    {
        Type type = parameter.ParameterType;

        if (type.IsArray == true)
        {
            return Array.CreateInstance(type.GetElementType()!, 0);
        }

        if (parameter.HasDefaultValue == true && all == false)
        {
            return parameter.DefaultValue;
        }

        return type.Name switch
        {
            nameof(FxNumber) => (FxNumber)1,
            nameof(FxText) => (FxText)"a",
            nameof(FxLogical) => (FxLogical)true,
            nameof(FxReference) => Fx.Ref("A1"),
            nameof(FxLambda) => FxLambda.Sum,
            _ => (FxValue)1,
        };
    }

    public static TheoryData<string, string> Texts()
    {
        FxReference a1 = Fx.Ref("A1");
        FxReference b1 = Fx.Ref("B1");

        return new TheoryData<string, string>
        {
            { Fx.Sum(Fx.Ref("B2:B9")).ToString(), "SUM(B2:B9)" },
            { Fx.Sum(Fx.Ref("B2:B9"), 5, a1).ToString(), "SUM(B2:B9,5,A1)" },
            { (a1 + (2 * b1)).ToString(), "A1+2*B1" },
            { ((a1 + 2) * b1).ToString(), "(A1+2)*B1" },
            { (a1 - (b1 - 1)).ToString(), "A1-(B1-1)" },
            { (a1 / b1 / 2).ToString(), "A1/B1/2" },
            { (-a1.Power(2)).ToString(), "-(A1^2)" },
            { a1.Power(-1).ToString(), "A1^-1" },
            { (a1 & " kr").ToString(), "A1&\" kr\"" },
            { Fx.Len("say \"hi\"").ToString(), "LEN(\"say \"\"hi\"\"\")" },
            { Fx.If(a1 > 100, "high", "low").ToString(), "IF(A1>100,\"high\",\"low\")" },
            { Fx.If(a1 == "x").ToString(), "IF(A1=\"x\")" },
            { (!(a1 >= b1)).ToString(), "NOT(A1>=B1)" },
            { Fx.VLookup(a1, Fx.Ref("D:E"), 2, false).ToString(), "VLOOKUP(A1,D:E,2,FALSE)" },
            { Fx.XLookup(a1, Fx.Ref("D:D"), Fx.Ref("E:E"), matchMode: -1).ToString(), "XLOOKUP(A1,D:D,E:E,,-1)" },
            { Fx.Ref("B2").On("Sales 2026").ToString(), "'Sales 2026'!B2" },
            { Fx.Ref("B2").On("Sales").ToString(), "Sales!B2" },
            { Fx.Ref("B2:B9").Absolute().ToString(), "$B$2:$B$9" },
            { Fx.Ref("B2").AbsoluteRows().ToString(), "B$2" },
            { Fx.Ref("D1").Spill().ToString(), "D1#" },
            { Fx.Ref("D1#").ToString(), "D1#" },
            { FxReference.To(new CellRange(1, 1, 8, 2)).ToString(), "B2:C9" },
            { FxReference.Columns(0, 2).ToString(), "A:C" },
            { FxReference.Rows(2, 4).On("Q1").ToString(), "'Q1'!3:5" },
            { Fx.SumIfs(Fx.Ref("C:C"), Fx.Ref("A:A"), "Nord", (Fx.Ref("B:B"), ">5")).ToString(), "SUMIFS(C:C,A:A,\"Nord\",B:B,\">5\")" },
            { Fx.Ifs(a1 > 2, "big", (a1 > 1, "medium"), (true, "small")).ToString(), "IFS(A1>2,\"big\",A1>1,\"medium\",TRUE,\"small\")" },
            { (Fx.Round(a1, 2) * 1.5).ToString(), "ROUND(A1,2)*1.5" },
            { Fx.Abs(-5).ToString(), "ABS(-5)" },
            { a1.Percent().ToString(), "A1%" },
            { Fx.Upper(Fx.VLookup(a1, Fx.Ref("D:E"), 2)).ToString(), "UPPER(VLOOKUP(A1,D:E,2))" },
            { Fx.Let(Fx.Sum(Fx.Ref("A1:A3")), sum => sum / 3).ToString(), "LET(x_1,SUM(A1:A3),x_1/3)" },
            { Fx.Let(a1, first => first * 2, (first, second) => first + second).ToString(), "LET(x_1,A1,y_1,x_1*2,x_1+y_1)" },
            { Fx.Map(Fx.Ref("A1:A3"), item => item * 2).ToString(), "MAP(A1:A3,LAMBDA(x_1,x_1*2))" },
            { Fx.Reduce(0, Fx.Ref("A1:A3"), (total, item) => total + item).ToString(), "REDUCE(0,A1:A3,LAMBDA(x_1,y_1,x_1+y_1))" },
            { Fx.Reduce(null, Fx.Ref("A1:A3"), (total, item) => total + item).ToString(), "REDUCE(,A1:A3,LAMBDA(x_1,y_1,x_1+y_1))" },
            { Fx.Lambda(outer => Fx.Map(outer, inner => inner + outer)).ToString(), "LAMBDA(x_1,MAP(x_1,LAMBDA(x_2,x_2+x_1)))" },
            { Fx.ByRow(Fx.Ref("A1:C3"), row => Fx.Sum(row)).ToString(), "BYROW(A1:C3,LAMBDA(x_1,SUM(x_1)))" },
            { Fx.ByRow(Fx.Ref("A1:C3"), FxLambda.Sum).ToString(), "BYROW(A1:C3,SUM)" },
            { Fx.GroupBy(Fx.Ref("A2:A9"), Fx.Ref("B2:B9"), FxLambda.Sum).ToString(), "GROUPBY(A2:A9,B2:B9,SUM)" },
            { Fx.Switch(a1, [(1, "one"), (2, "two")], "many").ToString(), "SWITCH(A1,1,\"one\",2,\"two\",\"many\")" },
            { Fx.SortBy(Fx.Ref("A1:A3"), (b1, -1), (Fx.Ref("C1"), 1)).ToString(), "SORTBY(A1:A3,B1,-1,C1,1)" },
            { Fx.Sequence(3).ToString(), "SEQUENCE(3)" },
            { Fx.Pi().ToString(), "PI()" },
        };
    }

    [Theory]
    [MemberData(nameof(Texts))]
    public void A_built_formula_is_the_text_one_would_write(string built, string expected)
    {
        Assert.Equal(expected, built);
        Assert.True(FormulaParser.Parse(built).IsSuccess(out _), built);
    }

    [Fact]
    public async Task A_built_formula_calculates_as_the_same_formula_written_as_text()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? data));
        Assert.True(book.AddSheet("Sales 2026").IsSuccess(out Worksheet? sales));
        string[] regions = ["Nord", "Syd", "Nord", "Väst"];

        for (int row = 0; row < 4; row++)
        {
            sales[row, 0] = regions[row];
            sales[row, 1] = (row + 1) * 10;
            data[row, 0] = row + 1;
        }

        FxReference amounts = Fx.Ref(sales, "B1:B4");
        FxReference names = Fx.Ref(sales, "A1:A4");
        data["C1"] = Fx.Sum(amounts) * 1.25;
        data["C2"] = Fx.SumIfs(amounts, names, "Nord");
        data["C3"] = Fx.If(Fx.Ref("A4") > 3, "many", "few");
        data["C4"] = Fx.Let(Fx.Sum(Fx.Ref("A1:A4")), total => total / Fx.Count(Fx.Ref("A1:A4")));
        data["D1"] = Fx.Unique(names);
        data["E1"] = Fx.SumIfs(amounts, names, Fx.Ref("D1").Spill());
        data["F1"] = Fx.Reduce(0, Fx.Ref("A1:A4"), (total, item) => total + (item * item));

        await book.RecalculateAsync();

        Assert.Equal("SUM('Sales 2026'!B1:B4)*1.25", data["C1"].Formula);
        Assert.Equal((CellValue)125, data["C1"].Value);
        Assert.Equal((CellValue)40, data["C2"].Value);
        Assert.Equal((CellValue)"many", data["C3"].Value);
        Assert.Equal((CellValue)2.5, data["C4"].Value);
        Assert.Equal((CellValue)"Väst", data["D3"].Value);
        Assert.Equal((CellValue)40, data["E3"].Value);
        Assert.Equal((CellValue)30, data["F1"].Value);

        foreach (string cell in new[] { "C1", "C2", "C3", "C4", "F1" })
        {
            Assert.True(book.Evaluate(data[cell].Formula!, data).IsSuccess(out CellValue text));
            Assert.Equal(text, data[cell].Value);
        }

        Assert.True(book.Evaluate(Fx.Max(amounts) - Fx.Min(amounts), data).IsSuccess(out CellValue range));
        Assert.Equal((CellValue)30, range);
    }

    [Fact]
    public void Wrong_input_fails_at_once_with_a_message_that_says_why()
    {
        Assert.Throws<ArgumentException>(() => Fx.Ref("not a reference"));
        Assert.Throws<ArgumentException>(() => Fx.Ref("SUM(A1)"));
        Assert.Throws<ArgumentException>(() => Fx.Ref("A1").On("bad[name]"));
        Assert.Throws<ArgumentException>(() => Fx.Len(new string('x', 256)));
        Assert.Throws<ArgumentOutOfRangeException>(() => Fx.Abs(double.NaN));
        Assert.Throws<InvalidOperationException>(() => Fx.Ref("A1:B2").Spill());
        Assert.Throws<InvalidOperationException>(() => Fx.Offset(Fx.Ref("A1"), 1, 1).Absolute());
        Assert.Throws<ArgumentNullException>(() => Fx.Abs(null!));
    }

    [Theory]
    [InlineData("Fx.Sum(\"abc\")", "CS1503")]
    [InlineData("Fx.Round(Fx.Ref(\"A1\"))", "CS7036")]
    [InlineData("Fx.Sumx(1)", "CS0117")]
    [InlineData("Fx.If(1, \"a\", \"b\")", "CS1503")]
    [InlineData("Fx.Left(5)", "CS1503")]
    [InlineData("Fx.Offset(Fx.Sum(Fx.Ref(\"A1\")), 1, 1)", "CS1503")]
    [InlineData("Fx.VLookup(Fx.Ref(\"A1\"), Fx.Ref(\"B:C\"), \"2\")", "CS1503")]
    [InlineData("Fx.Not(Fx.Ref(\"A1\") + 1)", "CS1503")]
    public void A_mistake_the_api_is_there_to_catch_does_not_compile(string expression, string error)
    {
        ImmutableArray<Diagnostic> errors = Compile(expression);

        Assert.Contains(errors, diagnostic => diagnostic.Id == error);
    }

    [Theory]
    [InlineData("Fx.Sum(Fx.Ref(\"A1:A3\"), 5, new CellRange(0, 1, 2, 1))")]
    [InlineData("Fx.Upper(Fx.VLookup(Fx.Ref(\"A1\"), Fx.Ref(\"B:C\"), 2))")]
    [InlineData("Fx.If(Fx.IsBlank(Fx.Ref(\"A1\")), 0, Fx.Ref(\"A1\") * 2)")]
    [InlineData("Fx.Map(Fx.Ref(\"A1:A3\"), x => Fx.Upper(x))")]
    [InlineData("Fx.Concat(\"a\", 1, true, Fx.Ref(\"A1\"))")]
    public void What_Excel_takes_compiles(string expression)
    {
        Assert.Empty(Compile(expression));
    }

    /// <summary>The errors from compiling <c>Cell cell = expression;</c> against the package.</summary>
    private static ImmutableArray<Diagnostic> Compile(string expression)
    {
        string source = "using Avig.Kalkyl; public static class Probe { public static Cell Make() { Cell cell = " + expression + "; return cell; } }";
        string[] platform = ((string)AppContext.GetData("TRUSTED_PLATFORM_ASSEMBLIES")!).Split(Path.PathSeparator);
        List<MetadataReference> references = [.. platform.Select(path => (MetadataReference)MetadataReference.CreateFromFile(path))];
        references.Add(MetadataReference.CreateFromFile(typeof(Fx).Assembly.Location));
        references.Add(MetadataReference.CreateFromFile(typeof(Result).Assembly.Location));
        CSharpCompilation compilation = CSharpCompilation.Create("Probe", [CSharpSyntaxTree.ParseText(source)], references, new CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, nullableContextOptions: NullableContextOptions.Enable));

        return [.. compilation.GetDiagnostics().Where(diagnostic => diagnostic.Severity == DiagnosticSeverity.Error)];
    }
}
