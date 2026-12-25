using System.Text;

namespace Avig.Kalkyl.Formulas;

/// <summary>
/// Tells which formulas that were never calculated work on arrays, so that they are written as dynamic array
/// formulas. Without the mark Excel takes the formula for an older one: <c>SORT(A1:A5)</c> becomes
/// <c>=@SORT(A1:A5)</c>, which shows one value. A recalculation finds it out as it calculates; here the formula is
/// calculated once for each way it is written, the row numbers aside, and the result is thrown away.
/// </summary>
/// <param name="book">The workbook the formulas are in; an empty one for a file that is streamed.</param>
/// <param name="sheet">The sheet of a streamed file, whose references are read without their sheet names; null in a workbook.</param>
/// <param name="cancellationToken">Cancels the operation.</param>
internal sealed class ArrayFormulaCheck(Workbook book, Worksheet? sheet, CancellationToken cancellationToken)
{
    private readonly Dictionary<(Worksheet Sheet, string Formula), bool> answers = [];

    private readonly Evaluator evaluator = new(book, new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Unspecified)) { CancellationToken = cancellationToken, Lifting = true };

    /// <summary>Whether a formula of a streamed file works on arrays.</summary>
    public static ArrayFormulaCheck ForStream(CancellationToken cancellationToken)
    {
        Workbook empty = Workbook.Create();

        if (empty.AddSheet("Sheet").IsSuccess(out Worksheet? blank) == false)
        {
            throw new InvalidOperationException("A new workbook takes a sheet.");
        }

        return new ArrayFormulaCheck(empty, blank, cancellationToken);
    }

    /// <summary>Whether a formula of a streamed file works on arrays.</summary>
    public bool WorksOnArrays(string formula, int row, int column)
    {
        return WorksOnArrays(formula, sheet!, row, column);
    }

    /// <summary>Whether a formula in a cell gives an array, or works on arrays on its way to one value.</summary>
    public bool WorksOnArrays(string formula, Worksheet owner, int row, int column)
    {
        // Every array comes from a range, a list of values, a name or a function.
        if (formula.AsSpan().IndexOfAny(":[{#(") < 0 && book.DefinedNames.Count == 0)
        {
            return false;
        }

        if (FormulaLexer.Tokenize(formula).IsSuccess(out List<Token>? tokens) == false)
        {
            return false;
        }

        (string key, string text) = Shape(formula, tokens);

        if (answers.TryGetValue((owner, key), out bool known) == true)
        {
            return known;
        }

        bool answer = false;

        if (FormulaParser.Parse(text).IsSuccess(out Node? tree) == true)
        {
            using (ValueArray.LimitTo(book.Limits.MaxArrayCells))
            using (ValueArray.BeginFormula())
            {
                answer = Works(tree, new EvaluationContext(owner, row, column));
            }
        }

        answers[(owner, key)] = answer;

        return answer;
    }

    /// <summary>The formula without the row numbers of its references, and the formula to calculate: a streamed file's without sheet names.</summary>
    private (string Key, string Text) Shape(string formula, List<Token> tokens)
    {
        StringBuilder key = new();
        StringBuilder text = new();
        int copied = 0;

        foreach (Token token in tokens)
        {
            if (token.Kind != TokenKind.Reference || token.Reference is null)
            {
                continue;
            }

            string between = formula[copied..token.Start];
            string reference = token.Text;

            if (sheet is not null && token.Reference.Sheet is string name && name.Contains(':', StringComparison.Ordinal) == false)
            {
                reference = (token.Reference with { Sheet = null }).Format(token.Start > 0 && formula[token.Start - 1] == ':');
            }

            int cells = reference.LastIndexOf('!') + 1;
            key.Append(between).Append(reference, 0, cells);

            foreach (char character in reference.AsSpan(cells))
            {
                if (char.IsAsciiDigit(character) == false)
                {
                    key.Append(character);
                }
            }

            text.Append(between).Append(reference);
            copied = token.Start + token.Text.Length;
        }

        key.Append(formula, copied, formula.Length - copied);
        text.Append(formula, copied, formula.Length - copied);

        return (key.ToString(), text.ToString());
    }

    private bool Works(Node tree, EvaluationContext context)
    {
        evaluator.ArrayUsed = false;
        Value value = evaluator.Evaluate(tree, context);

        if (evaluator.ArrayUsed == true || value.Kind == ValueKind.Array || (value.Kind == ValueKind.Reference && value.Reference!.IsSingleCell == false))
        {
            return true;
        }

        // The branch of an IF that was not taken this time may be the one with the array.
        return Branches(tree).Any(branch => Works(branch, context) == true);
    }

    private static IEnumerable<Node> Branches(Node tree)
    {
        Stack<Node> pending = new([tree]);

        while (pending.TryPop(out Node? node) == true)
        {
            IReadOnlyList<Node> children = [];

            switch (node)
            {
                case FunctionNode function when Evaluator.IsPassThrough(function.Name) == true:
                    foreach (Node argument in function.Arguments)
                    {
                        yield return argument;
                    }

                    break;

                case FunctionNode function:
                    children = function.Arguments;

                    break;

                case BinaryNode binary:
                    children = [binary.Left, binary.Right];

                    break;

                case UnaryNode unary:
                    children = [unary.Operand];

                    break;

                case PercentNode percent:
                    children = [percent.Operand];

                    break;
            }

            foreach (Node child in children)
            {
                pending.Push(child);
            }
        }
    }
}
