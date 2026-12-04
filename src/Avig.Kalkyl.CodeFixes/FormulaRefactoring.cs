using System.Collections.Generic;
using System.Composition;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Microsoft.CodeAnalysis;
using Microsoft.CodeAnalysis.CodeActions;
using Microsoft.CodeAnalysis.CodeRefactorings;
using Microsoft.CodeAnalysis.CSharp;
using Microsoft.CodeAnalysis.CSharp.Syntax;
using Microsoft.CodeAnalysis.Operations;

namespace Avig.Kalkyl.CodeFixes;

/// <summary>
/// "Build the formula with Fx": on a formula written as constant text in
/// <c>Cell.FromFormula</c>, <c>Workbook.Evaluate</c> or <c>ConditionalFormat.WhenFormula</c>,
/// replaces the text with the Fx calls that build the same formula. Offered only when the
/// result compiles where it goes.
/// </summary>
[ExportCodeRefactoringProvider(LanguageNames.CSharp, Name = "AvigKalkylFormulaToFx")]
[Shared]
public sealed class FormulaRefactoring : CodeRefactoringProvider
{
    /// <summary>The title of the refactoring in the IDE.</summary>
    public const string Title = "Build the formula with Fx";

    private static readonly (string Type, string Method)[] Targets =
    [
        ("Avig.Kalkyl.Cell", "FromFormula"),
        ("Avig.Kalkyl.Workbook", "Evaluate"),
        ("Avig.Kalkyl.ConditionalFormat", "WhenFormula"),
    ];

    /// <inheritdoc/>
    public override async Task ComputeRefactoringsAsync(CodeRefactoringContext context)
    {
        Document document = context.Document;
        CancellationToken cancellationToken = context.CancellationToken;
        SyntaxNode? root = await document.GetSyntaxRootAsync(cancellationToken).ConfigureAwait(false);
        SemanticModel? model = await document.GetSemanticModelAsync(cancellationToken).ConfigureAwait(false);

        if (root is null || model is null)
        {
            return;
        }

        ArgumentSyntax? argument = root.FindNode(context.Span).FirstAncestorOrSelf<ArgumentSyntax>();

        if (argument is null || model.GetOperation(argument, cancellationToken) is not IArgumentOperation operation
            || operation.Parent is not IInvocationOperation invocation || IsTarget(invocation.TargetMethod) == false
            || operation.Parameter is not { Name: "formula", Type.SpecialType: SpecialType.System_String }
            || operation.Value.ConstantValue is not { HasValue: true, Value: string formula })
        {
            return;
        }

        (bool built, Document changed) = await TryChangeAsync(document, root, model, argument, invocation.Syntax, formula, cancellationToken).ConfigureAwait(false);

        if (built == true)
        {
            context.RegisterRefactoring(CodeAction.Create(Title, _ => Task.FromResult(changed), nameof(FormulaRefactoring)));
        }
    }

    /// <summary>The document with the formula as Fx; false when the formula has no Fx form or the result would not compile there.</summary>
    internal static async Task<(bool Built, Document Document)> TryChangeAsync(Document document, SyntaxNode root, SemanticModel model, ArgumentSyntax argument, SyntaxNode call, string formula, CancellationToken cancellationToken)
    {
        string fx = Name(model, argument.SpanStart, "Fx");
        string value = Name(model, argument.SpanStart, "FxValue");

        if (FormulaToFx.TryTranslate(formula, (method, count) => ParameterNames(model.Compilation, method, count), fx, value, out string csharp) == false)
        {
            return (false, document);
        }

        SyntaxAnnotation marker = new();
        ExpressionSyntax expression = SyntaxFactory.ParseExpression(csharp).WithTriviaFrom(argument.Expression);
        SyntaxNode changedRoot = root.ReplaceNode(call, call.ReplaceNode(argument.Expression, expression).WithAdditionalAnnotations(marker));
        Document changed = document.WithSyntaxRoot(changedRoot);
        SemanticModel? changedModel = await changed.GetSemanticModelAsync(cancellationToken).ConfigureAwait(false);
        SyntaxNode? newRoot = await changed.GetSyntaxRootAsync(cancellationToken).ConfigureAwait(false);
        SyntaxNode? newCall = newRoot?.GetAnnotatedNodes(marker).FirstOrDefault();

        if (changedModel is null || newCall is null || changedModel.GetDiagnostics(newCall.Span, cancellationToken).Any(diagnostic => diagnostic.Severity == DiagnosticSeverity.Error) == true)
        {
            return (false, document);
        }

        return (true, changed);
    }

    /// <summary>A type of Avig.Kalkyl by its short name where that name means it at the position, else fully qualified.</summary>
    private static string Name(SemanticModel model, int position, string name)
    {
        INamedTypeSymbol? type = model.Compilation.GetTypeByMetadataName("Avig.Kalkyl." + name);
        bool visible = model.LookupNamespacesAndTypes(position, name: name).Any(symbol => SymbolEqualityComparer.Default.Equals(symbol, type));

        if (type is not null && visible == true)
        {
            return name;
        }

        return "global::Avig.Kalkyl." + name;
    }

    private static bool IsTarget(IMethodSymbol method)
    {
        string type = method.ContainingType.ToDisplayString();

        return Targets.Any(target => target.Method == method.Name && target.Type == type);
    }

    /// <summary>The parameter names of the Fx method that takes that many arguments without a params array, for named arguments; none when there is no such method.</summary>
    private static List<string> ParameterNames(Compilation compilation, string method, int count)
    {
        INamedTypeSymbol? fx = compilation.GetTypeByMetadataName("Avig.Kalkyl.Fx");
        IMethodSymbol? found = fx?.GetMembers(method).OfType<IMethodSymbol>()
            .Where(candidate => candidate.Parameters.Length >= count && candidate.Parameters.Any(parameter => parameter.IsParams) == false)
            .OrderBy(candidate => candidate.Parameters.Length)
            .FirstOrDefault();

        if (found is null)
        {
            return [];
        }

        return found.Parameters.Select(parameter => parameter.Name).ToList();
    }
}
