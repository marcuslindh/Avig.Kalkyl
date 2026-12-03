namespace Avig.Kalkyl.Formulas;

/// <summary>
/// The names LET and LAMBDA give inside a formula, innermost first. A scope is never changed:
/// a new name makes a new scope in front of the old one, so a LAMBDA keeps the names it was
/// made with however the formula goes on.
/// </summary>
internal sealed class LocalScope(string name, Value value, LocalScope? outer)
{
    /// <summary>The name, upper case and without the _xlpm. prefix Excel writes in files.</summary>
    public string Name { get; } = name;

    public Value Value { get; } = value;

    public LocalScope? Outer { get; } = outer;

    public static bool TryFind(LocalScope? scope, string name, out Value value)
    {
        string wanted = Normalize(name);

        for (LocalScope? current = scope; current is not null; current = current.Outer)
        {
            if (string.Equals(current.Name, wanted, StringComparison.Ordinal) == true)
            {
                value = current.Value;

                return true;
            }
        }

        value = Value.Blank;

        return false;
    }

    /// <summary>A parameter or LET name as it is compared: upper case, without _xlpm.</summary>
    public static string Normalize(string name)
    {
        string upper = name.ToUpperInvariant();

        if (upper.StartsWith("_XLPM.", StringComparison.Ordinal) == true)
        {
            return upper[6..];
        }

        return upper;
    }
}

/// <summary>
/// A function as a value: a LAMBDA with its parameters, its body and the local names it was made
/// with, or a built-in function passed by name, as GROUPBY(A2:A9, B2:B9, SUM) does.
/// </summary>
internal sealed class LambdaValue
{
    private LambdaValue(IReadOnlyList<string> parameters, Node? body, LocalScope? captured, FunctionDefinition? builtIn)
    {
        Parameters = parameters;
        Body = body;
        Captured = captured;
        BuiltIn = builtIn;
    }

    public IReadOnlyList<string> Parameters { get; }

    public Node? Body { get; }

    public LocalScope? Captured { get; }

    public FunctionDefinition? BuiltIn { get; }

    /// <summary>How far the body's relative references move: a LAMBDA in a cell of a shared formula is evaluated where it was made.</summary>
    public int RowShift { get; private init; }

    /// <inheritdoc cref="RowShift"/>
    public int ColumnShift { get; private init; }

    public static LambdaValue Of(IReadOnlyList<string> parameters, Node body, LocalScope? captured, int rowShift = 0, int columnShift = 0)
    {
        return new LambdaValue(parameters, body, captured, null) { RowShift = rowShift, ColumnShift = columnShift };
    }

    public static LambdaValue Of(FunctionDefinition builtIn)
    {
        return new LambdaValue([], null, null, builtIn);
    }

    /// <summary>Whether the function takes this many arguments.</summary>
    public bool Takes(int count)
    {
        if (BuiltIn is not null)
        {
            return count >= BuiltIn.MinArguments && count <= BuiltIn.MaxArguments;
        }

        return count == Parameters.Count;
    }
}
