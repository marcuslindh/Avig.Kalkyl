using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.Diagnostics;
using Microsoft.CodeAnalysis.Operations;

namespace Avig.Kalkyl.Generators;

/// <summary>
/// Checks formulas written as text, when the text is a constant: <c>Cell.FromFormula("=SUMM(A1:A3)")</c>
/// warns that SUMM is not a function Avig.Kalkyl calculates, a known function with too few or too
/// many arguments is an error, and so is a formula that cannot be read (a parenthesis or a quote
/// not closed). The functions and their numbers of arguments come from the same table as Fx.
/// </summary>
[DiagnosticAnalyzer(LanguageNames.CSharp)]
public sealed class FormulaAnalyzer : DiagnosticAnalyzer
{
    internal static readonly DiagnosticDescriptor UnknownFunction = new(
        "KALK010",
        "Unknown function in a formula",
        "'{0}' is not a function Avig.Kalkyl calculates, so the formula gives #NAME?{1}",
        "Avig.Kalkyl",
        DiagnosticSeverity.Warning,
        true,
        "A function the formula engine does not know gives #NAME?, as in Excel. A LAMBDA saved under a name in the workbook is called the same way; then the warning can be ignored.");

    internal static readonly DiagnosticDescriptor WrongArguments = new(
        "KALK011",
        "Wrong number of arguments in a formula",
        "{0} takes {1}, not {2}",
        "Avig.Kalkyl",
        DiagnosticSeverity.Error,
        true);

    internal static readonly DiagnosticDescriptor Unreadable = new(
        "KALK012",
        "Formula cannot be read",
        "{0}",
        "Avig.Kalkyl",
        DiagnosticSeverity.Error,
        true);

    /// <summary>The methods that take a formula as text: type, method, and the parameter that holds it.</summary>
    private static readonly (string Type, string Method, string Parameter)[] Targets =
    [
        ("Avig.Kalkyl.Cell", "FromFormula", "formula"),
        ("Avig.Kalkyl.Worksheet", "SetFormula", "formula"),
        ("Avig.Kalkyl.Workbook", "Evaluate", "formula"),
        ("Avig.Kalkyl.ConditionalFormat", "WhenFormula", "formula"),
    ];

    /// <inheritdoc/>
    public override ImmutableArray<DiagnosticDescriptor> SupportedDiagnostics => [UnknownFunction, WrongArguments, Unreadable];

    /// <inheritdoc/>
    public override void Initialize(AnalysisContext context)
    {
        context.ConfigureGeneratedCodeAnalysis(GeneratedCodeAnalysisFlags.None);
        context.EnableConcurrentExecution();
        context.RegisterOperationAction(AnalyzeInvocation, OperationKind.Invocation);
    }

    /// <summary>The formula a call passes as constant text, and where it is, when the call is one of <see cref="Targets"/>.</summary>
    internal static bool TryGetFormula(IInvocationOperation invocation, out string formula, out IArgumentOperation argument)
    {
        formula = string.Empty;
        argument = null!;
        IMethodSymbol method = invocation.TargetMethod;
        string type = method.ContainingType.ToDisplayString();

        foreach ((string targetType, string targetMethod, string parameter) in Targets)
        {
            if (method.Name != targetMethod || type != targetType)
            {
                continue;
            }

            foreach (IArgumentOperation candidate in invocation.Arguments)
            {
                if (candidate.Parameter is { Name: var name, Type.SpecialType: SpecialType.System_String } && name == parameter
                    && candidate.Value.ConstantValue is { HasValue: true, Value: string text })
                {
                    formula = text;
                    argument = candidate;

                    return true;
                }
            }
        }

        return false;
    }

    private static void AnalyzeInvocation(OperationAnalysisContext context)
    {
        IInvocationOperation invocation = (IInvocationOperation)context.Operation;

        if (TryGetFormula(invocation, out string formula, out IArgumentOperation argument) == false)
        {
            return;
        }

        Location location = argument.Value.Syntax.GetLocation();
        FormulaScanner scanner = FormulaScanner.Scan(formula);

        if (scanner.Error is not null)
        {
            context.ReportDiagnostic(Diagnostic.Create(Unreadable, location, scanner.Error));

            return;
        }

        foreach (FormulaCall call in scanner.Calls)
        {
            string name = FormulaScanner.Unprefixed(call.Name);

            if (FormulaFunctions.All.TryGetValue(name, out (string Method, int Min, int Max) function) == false)
            {
                if (scanner.LocalNames.Contains(name) == false)
                {
                    context.ReportDiagnostic(Diagnostic.Create(UnknownFunction, location, call.Name, Suggestion(name)));
                }

                continue;
            }

            if (call.Arguments < function.Min || call.Arguments > function.Max)
            {
                context.ReportDiagnostic(Diagnostic.Create(WrongArguments, location, name.ToUpperInvariant(), Expected(function.Min, function.Max), call.Arguments.ToString(System.Globalization.CultureInfo.InvariantCulture)));
            }
        }
    }

    /// <summary>"1 argument", "2 to 3 arguments", "at least 1 argument".</summary>
    private static string Expected(int min, int max)
    {
        if (min == max)
        {
            return Count(min);
        }

        if (max >= 255)
        {
            return "at least " + Count(min);
        }

        return min.ToString(System.Globalization.CultureInfo.InvariantCulture) + " to " + Count(max);
    }

    private static string Count(int count)
    {
        if (count == 1)
        {
            return "1 argument";
        }

        return count.ToString(System.Globalization.CultureInfo.InvariantCulture) + " arguments";
    }

    /// <summary>"; did you mean SUM?" for the known function closest in spelling, when one is close.</summary>
    private static string Suggestion(string name)
    {
        string upper = name.ToUpperInvariant();
        string? best = null;
        int bestDistance = int.MaxValue;

        foreach (string candidate in FormulaFunctions.All.Keys)
        {
            int distance = Distance(upper, candidate);

            if (distance < bestDistance)
            {
                best = candidate;
                bestDistance = distance;
            }
        }

        if (best is not null && bestDistance <= Math.Max(1, upper.Length / 3))
        {
            return "; did you mean " + best + "?";
        }

        return string.Empty;
    }

    /// <summary>The number of single-character edits between two names.</summary>
    private static int Distance(string left, string right)
    {
        int[] previous = Enumerable.Range(0, right.Length + 1).ToArray();
        int[] current = new int[right.Length + 1];

        for (int row = 1; row <= left.Length; row++)
        {
            current[0] = row;

            for (int column = 1; column <= right.Length; column++)
            {
                int cost = 1;

                if (left[row - 1] == right[column - 1])
                {
                    cost = 0;
                }

                current[column] = Math.Min(Math.Min(current[column - 1] + 1, previous[column] + 1), previous[column - 1] + cost);
            }

            (previous, current) = (current, previous);
        }

        return previous[right.Length];
    }
}
