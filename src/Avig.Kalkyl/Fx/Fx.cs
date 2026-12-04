using System.Diagnostics.CodeAnalysis;
using System.Text;

namespace Avig.Kalkyl;

/// <summary>
/// Excel's worksheet functions as C# methods, to build a formula that the compiler checks:
/// <code>
/// sheet["B10"] = Fx.Sum(Fx.Ref("B2:B9"));
/// sheet["C2"] = Fx.If(Fx.Ref("B2") > 100, "high", "low");
/// sheet["D2"] = Fx.SumIfs(Fx.Ref("C:C").On("Sales"), Fx.Ref("A:A").On("Sales"), Fx.Ref("A2"));
/// </code>
/// A misspelled function, too few or too many arguments, or text where Excel wants a number is a
/// compile error. The result is the formula's text (<see cref="FxValue.ToString"/>), the same text
/// <see cref="Cell.FromFormula(string)"/> takes, which is still there for formulas written by hand.
/// </summary>
/// <remarks>
/// Every function the formula engine calculates has a method here; the methods are generated from
/// a table of the functions' arguments (Fx/functions.txt). An optional argument left out is not
/// written; one left out before a later one is written empty, as in <c>VLOOKUP(A1,B:C,2,)</c>.
/// </remarks>
[SuppressMessage("Naming", "CA1716:Identifiers should not match keywords", Justification = "The names are Excel's functions.")]
[SuppressMessage("Naming", "CA1720:Identifier contains type name", Justification = "The names are Excel's functions.")]
public static partial class Fx
{
    /// <summary>The names a LAMBDA's parameters get, by position; the nesting depth follows (x_1, y_1, x_2 …).</summary>
    private const string ParameterLetters = "xyzuvw";

    [ThreadStatic]
    private static int lambdaDepth;

    /// <summary>A reference written as in Excel: <c>B2</c>, <c>B2:B9</c>, <c>$A$1</c>, <c>A:C</c>, <c>3:5</c>, <c>'Sales 2026'!B2</c> or <c>D1#</c>.</summary>
    /// <param name="reference">The reference.</param>
    /// <returns>The reference.</returns>
    /// <exception cref="ArgumentException">The text is not a reference to cells.</exception>
    public static FxReference Ref(string reference)
    {
        return FxReference.Parse(reference);
    }

    /// <summary>A reference to cells on a sheet: <c>Fx.Ref(sales, "B2:B9")</c> is <c>Sales!B2:B9</c>, quoted when the name needs it.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <param name="reference">The cells, as in <see cref="Ref(string)"/>.</param>
    /// <returns>The reference.</returns>
    public static FxReference Ref(Worksheet sheet, string reference)
    {
        return FxReference.Parse(reference).On(sheet);
    }

    /// <summary>An Excel table, for structured references: <c>Fx.Table("Sales")["Amount"]</c> is <c>Sales[Amount]</c>.</summary>
    /// <param name="name">The table's name.</param>
    /// <returns>The table.</returns>
    /// <exception cref="ArgumentException">The text cannot be a table name.</exception>
    public static FxTable Table(string name)
    {
        if (Avig.Kalkyl.Table.TryValidateName(name, out string? error) == false)
        {
            throw new ArgumentException(error, nameof(name));
        }

        return new FxTable(name);
    }

    /// <summary>A defined name, such as <c>Rate</c> or <c>SalesData</c>, made in Excel with Formulas, Define Name.</summary>
    /// <param name="name">The name.</param>
    /// <returns>The name, as a reference; it gives what the name refers to.</returns>
    /// <exception cref="ArgumentException">The text cannot be a name.</exception>
    public static FxReference Name(string name)
    {
        if (Avig.Kalkyl.Table.TryValidateName(name, out string? error) == false)
        {
            throw new ArgumentException(error?.Replace("table name", "name", StringComparison.Ordinal), nameof(name));
        }

        return new FxReference(name);
    }

    /// <summary>A LAMBDA of one parameter: <c>Fx.Lambda(x => x * 2)</c> is <c>LAMBDA(x_1,x_1*2)</c>.</summary>
    /// <param name="body">Builds the body from the parameter.</param>
    /// <returns>The function.</returns>
    public static FxLambda Lambda(Func<FxAny, FxValue> body)
    {
        ArgumentNullException.ThrowIfNull(body);

        return Bind(1, names => body(names[0]), (names, result) => new FxLambda("LAMBDA(" + string.Join(",", names) + "," + result + ")"));
    }

    /// <summary>A LAMBDA of two parameters.</summary>
    /// <param name="body">Builds the body from the parameters.</param>
    /// <returns>The function.</returns>
    public static FxLambda Lambda(Func<FxAny, FxAny, FxValue> body)
    {
        ArgumentNullException.ThrowIfNull(body);

        return Bind(2, names => body(names[0], names[1]), (names, result) => new FxLambda("LAMBDA(" + string.Join(",", names) + "," + result + ")"));
    }

    /// <summary>A LAMBDA of three parameters.</summary>
    /// <param name="body">Builds the body from the parameters.</param>
    /// <returns>The function.</returns>
    public static FxLambda Lambda(Func<FxAny, FxAny, FxAny, FxValue> body)
    {
        ArgumentNullException.ThrowIfNull(body);

        return Bind(3, names => body(names[0], names[1], names[2]), (names, result) => new FxLambda("LAMBDA(" + string.Join(",", names) + "," + result + ")"));
    }

    /// <summary>LET with one name: <c>Fx.Let(Fx.Sum(r), total => total / Fx.Count(r))</c>.</summary>
    /// <param name="value">The value the name stands for.</param>
    /// <param name="body">Builds the result from the name.</param>
    /// <returns>The formula.</returns>
    public static FxAny Let(FxValue value, Func<FxAny, FxValue> body)
    {
        ArgumentNullException.ThrowIfNull(value);
        ArgumentNullException.ThrowIfNull(body);

        return Bind(1, names => body(names[0]), (names, result) => new FxAny("LET(" + names[0] + "," + value.Text + "," + result + ")"));
    }

    /// <summary>LET with two names; the second value can use the first name.</summary>
    /// <param name="first">The first value.</param>
    /// <param name="second">Builds the second value from the first name.</param>
    /// <param name="body">Builds the result from the names.</param>
    /// <returns>The formula.</returns>
    public static FxAny Let(FxValue first, Func<FxAny, FxValue> second, Func<FxAny, FxAny, FxValue> body)
    {
        ArgumentNullException.ThrowIfNull(first);
        ArgumentNullException.ThrowIfNull(second);
        ArgumentNullException.ThrowIfNull(body);
        string secondText = string.Empty;

        return Bind(
            2,
            names =>
            {
                secondText = second(names[0]).Text;

                return body(names[0], names[1]);
            },
            (names, result) => new FxAny("LET(" + names[0] + "," + first.Text + "," + names[1] + "," + secondText + "," + result + ")"));
    }

    /// <summary>MAP over one array: <c>Fx.Map(r, x => x * 2)</c>.</summary>
    /// <param name="array">The array.</param>
    /// <param name="function">Builds each item's result.</param>
    /// <returns>The array of results.</returns>
    public static FxAny Map(FxValue array, Func<FxAny, FxValue> function)
    {
        return Map(array, Lambda(function));
    }

    /// <summary>MAP over two arrays of the same size, item by item.</summary>
    /// <param name="first">The first array.</param>
    /// <param name="second">The second array.</param>
    /// <param name="function">Builds each pair's result.</param>
    /// <returns>The array of results.</returns>
    public static FxAny Map(FxValue first, FxValue second, Func<FxAny, FxAny, FxValue> function)
    {
        return Call<FxAny>("MAP", [first, second, Lambda(function)]);
    }

    /// <summary>MAP over three arrays of the same size, item by item.</summary>
    /// <param name="first">The first array.</param>
    /// <param name="second">The second array.</param>
    /// <param name="third">The third array.</param>
    /// <param name="function">Builds each item's result.</param>
    /// <returns>The array of results.</returns>
    public static FxAny Map(FxValue first, FxValue second, FxValue third, Func<FxAny, FxAny, FxAny, FxValue> function)
    {
        return Call<FxAny>("MAP", [first, second, third, Lambda(function)]);
    }

    /// <summary>MAP with a function value (a LAMBDA, or <see cref="FxLambda"/>'s named functions).</summary>
    /// <param name="array">The array.</param>
    /// <param name="function">The function.</param>
    /// <returns>The array of results.</returns>
    public static FxAny Map(FxValue array, FxLambda function)
    {
        return Call<FxAny>("MAP", [array, function]);
    }

    /// <summary>REDUCE: <c>Fx.Reduce(0, r, (total, x) => total + x)</c>.</summary>
    /// <param name="initial">The starting value; null leaves it out, as Excel allows.</param>
    /// <param name="array">The array.</param>
    /// <param name="function">Builds the next value from the running value and an item.</param>
    /// <returns>The last value.</returns>
    public static FxAny Reduce(FxValue? initial, FxValue array, Func<FxAny, FxAny, FxValue> function)
    {
        return Call<FxAny>("REDUCE", [initial, array, Lambda(function)]);
    }

    /// <summary>SCAN: as <see cref="Reduce"/>, but every running value, as an array.</summary>
    /// <param name="initial">The starting value; null leaves it out.</param>
    /// <param name="array">The array.</param>
    /// <param name="function">Builds the next value from the running value and an item.</param>
    /// <returns>The running values.</returns>
    public static FxAny Scan(FxValue? initial, FxValue array, Func<FxAny, FxAny, FxValue> function)
    {
        return Call<FxAny>("SCAN", [initial, array, Lambda(function)]);
    }

    /// <summary>BYROW: one value for each row, <c>Fx.ByRow(r, row => Fx.Sum(row))</c>.</summary>
    /// <param name="array">The array.</param>
    /// <param name="function">Builds a row's value.</param>
    /// <returns>A column of values.</returns>
    public static FxAny ByRow(FxValue array, Func<FxAny, FxValue> function)
    {
        return ByRow(array, Lambda(function));
    }

    /// <summary>BYCOL: one value for each column.</summary>
    /// <param name="array">The array.</param>
    /// <param name="function">Builds a column's value.</param>
    /// <returns>A row of values.</returns>
    public static FxAny ByCol(FxValue array, Func<FxAny, FxValue> function)
    {
        return ByCol(array, Lambda(function));
    }

    /// <summary>MAKEARRAY: an array of the given size, each item from its row and column (1-based).</summary>
    /// <param name="rows">The number of rows.</param>
    /// <param name="columns">The number of columns.</param>
    /// <param name="function">Builds an item from its row and column.</param>
    /// <returns>The array.</returns>
    public static FxAny MakeArray(FxNumber rows, FxNumber columns, Func<FxAny, FxAny, FxValue> function)
    {
        return MakeArray(rows, columns, Lambda(function));
    }

    /// <summary>SORTBY with one key: the array sorted by another array of the same size.</summary>
    /// <param name="array">The array to sort.</param>
    /// <param name="byArray">The values to sort by.</param>
    /// <param name="order">1 ascending (the default), -1 descending.</param>
    /// <returns>The sorted array.</returns>
    public static FxAny SortBy(FxValue array, FxValue byArray, FxNumber? order = null)
    {
        return Call<FxAny>("SORTBY", [array, byArray, order]);
    }

    /// <summary>SORTBY with several keys, each an array to sort by and its order (1 or -1).</summary>
    /// <param name="array">The array to sort.</param>
    /// <param name="keys">The keys, the first one first.</param>
    /// <returns>The sorted array.</returns>
    public static FxAny SortBy(FxValue array, params (FxValue By, FxNumber Order)[] keys)
    {
        ArgumentNullException.ThrowIfNull(keys);

        if (keys.Length == 0)
        {
            throw new ArgumentException("SORTBY needs at least one array to sort by.", nameof(keys));
        }

        List<FxValue?> arguments = [array];

        foreach ((FxValue by, FxNumber order) in keys)
        {
            arguments.Add(by);
            arguments.Add(order);
        }

        return Call<FxAny>("SORTBY", arguments);
    }

    /// <summary>SWITCH: the result of the first case whose value equals the expression, else <paramref name="otherwise"/> (#N/A when left out).</summary>
    /// <param name="expression">The value to compare.</param>
    /// <param name="cases">The cases, as (value, result): <c>[(1, "one"), (2, "two")]</c>.</param>
    /// <param name="otherwise">The result when no case matches.</param>
    /// <returns>The result.</returns>
    public static FxAny Switch(FxValue expression, IReadOnlyList<(FxValue Value, FxValue Result)> cases, FxValue? otherwise = null)
    {
        ArgumentNullException.ThrowIfNull(cases);

        if (cases.Count == 0)
        {
            throw new ArgumentException("SWITCH needs at least one case.", nameof(cases));
        }

        List<FxValue?> arguments = [expression];

        foreach ((FxValue value, FxValue result) in cases)
        {
            arguments.Add(value);
            arguments.Add(result);
        }

        if (otherwise is not null)
        {
            arguments.Add(otherwise);
        }

        return Call<FxAny>("SWITCH", arguments);
    }

    /// <summary>
    /// The text of a call: the name and the arguments, separated by commas. Trailing arguments
    /// left out (null) are not written; one left out before a later one is written empty.
    /// </summary>
    internal static T Call<T>(string name, IReadOnlyList<FxValue?> arguments)
        where T : FxValue
    {
        int count = arguments.Count;

        while (count > 0 && arguments[count - 1] is null)
        {
            count--;
        }

        StringBuilder builder = new(name);
        builder.Append('(');

        for (int index = 0; index < count; index++)
        {
            if (index > 0)
            {
                builder.Append(',');
            }

            if (arguments[index] is FxValue argument)
            {
                builder.Append(argument.Text);
            }
        }

        builder.Append(')');

        return Create<T>(builder.ToString());
    }

    /// <summary>Adds a variable number of arguments, none of which may be null.</summary>
    internal static void AddAll(List<FxValue?> arguments, FxValue[] more, string name)
    {
        ArgumentNullException.ThrowIfNull(more, name);

        foreach (FxValue value in more)
        {
            ArgumentNullException.ThrowIfNull(value, name);
            arguments.Add(value);
        }
    }

    private static T Create<T>(string text)
        where T : FxValue
    {
        FxValue created = typeof(T).Name switch
        {
            nameof(FxNumber) => new FxNumber(text),
            nameof(FxText) => new FxText(text),
            nameof(FxLogical) => new FxLogical(text),
            nameof(FxReference) => new FxReference(text),
            _ => new FxAny(text),
        };

        return (T)created;
    }

    /// <summary>
    /// Calls a builder with parameter names for this nesting depth, so that a LAMBDA inside a
    /// LAMBDA gets names of its own (x_1 outside, x_2 inside), and makes the result from the names
    /// and the body's text.
    /// </summary>
    private static T Bind<T>(int count, Func<FxAny[], FxValue> body, Func<string[], string, T> make)
    {
        lambdaDepth++;

        try
        {
            string[] names = new string[count];
            FxAny[] values = new FxAny[count];

            for (int index = 0; index < count; index++)
            {
                names[index] = ParameterLetters[index] + "_" + lambdaDepth.ToString(System.Globalization.CultureInfo.InvariantCulture);
                values[index] = new FxAny(names[index]);
            }

            FxValue result = body(values);
            ArgumentNullException.ThrowIfNull(result, nameof(body));

            return make(names, result.Text);
        }
        finally
        {
            lambdaDepth--;
        }
    }
}
