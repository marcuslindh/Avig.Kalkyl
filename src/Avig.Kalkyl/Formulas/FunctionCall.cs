namespace Avig.Kalkyl.Formulas;

/// <summary>
/// One call of a worksheet function, handed to its body. Arguments are evaluated when they are
/// first asked for, so IF, IFERROR, CHOOSE and the like only evaluate what they use.
/// <para>
/// The usual pattern: <c>if (call.TryNumber(0, out double x, out Value error) == false) { return error; }</c>.
/// Every <c>Try…</c> method gives the error to return when it fails, following Excel's rules
/// for that conversion.
/// </para>
/// </summary>
internal sealed class FunctionCall
{
    /// <summary>
    /// The functions that came with Excel's old Analysis ToolPak. Where they want one value they take an array and are
    /// lifted over it, but give #VALUE! for a range of more than one cell (EDATE(A1:A3,1), but EDATE(+A1:A3,1) works).
    /// Excel was asked for every function and argument.
    /// </summary>
    private static readonly HashSet<string> RangeRefusers = new(StringComparer.Ordinal)
    {
        "BIN2DEC", "BIN2HEX", "BIN2OCT", "CUMIPMT", "CUMPRINC", "DEC2BIN", "DEC2HEX", "DEC2OCT", "DELTA", "DOLLARDE", "DOLLARFR",
        "EDATE", "EFFECT", "EOMONTH", "ERF", "ERF.PRECISE", "ERFC", "ERFC.PRECISE", "FACTDOUBLE", "FVSCHEDULE", "GESTEP",
        "HEX2BIN", "HEX2DEC", "HEX2OCT", "ISEVEN", "ISODD", "MROUND", "NETWORKDAYS", "NETWORKDAYS.INTL", "NOMINAL", "OCT2BIN",
        "OCT2DEC", "OCT2HEX", "QUOTIENT", "RANDBETWEEN", "SERIESSUM", "SQRTPI", "WEEKNUM", "WORKDAY", "WORKDAY.INTL", "XIRR",
        "XNPV", "YEARFRAC",
    };

    private readonly IReadOnlyList<Node> arguments;
    private readonly Value?[] evaluated;

    /// <summary>The values a lifted call takes in place of some arguments: one item of each array.</summary>
    private readonly Dictionary<int, Value>? items;

    private List<int>? lifted;

    public FunctionCall(Evaluator evaluator, EvaluationContext context, IReadOnlyList<Node> arguments, string function = "")
    {
        Evaluator = evaluator;
        Context = context;
        this.arguments = arguments;
        evaluated = new Value?[arguments.Count];
        Function = function;
    }

    /// <summary>The name of the function called, which decides what a 3D reference argument gives.</summary>
    public string Function { get; } = string.Empty;

    /// <summary>
    /// One item of a lifted call: the arguments in <paramref name="items"/> are single items of
    /// the arrays the call was lifted over; the others are shared with the whole call, so an
    /// argument is still evaluated once.
    /// </summary>
    private FunctionCall(FunctionCall whole, Dictionary<int, Value> items)
    {
        Evaluator = whole.Evaluator;
        Context = whole.Context;
        arguments = whole.arguments;
        evaluated = whole.evaluated;
        this.items = items;
        Function = whole.Function;
    }

    /// <summary>
    /// The arguments the function asked for as a single value but got an array or a range of more
    /// than one cell, in a formula that lifts (see <see cref="Evaluator.Lifting"/>). Empty when the
    /// call needs no lifting.
    /// </summary>
    public IReadOnlyList<int> Lifted => (IReadOnlyList<int>?)lifted ?? [];

    /// <summary>The call for one item of the arrays it is lifted over.</summary>
    public FunctionCall ForItems(Dictionary<int, Value> values)
    {
        // A call that is itself one item keeps its items: lifting a second argument inside it
        // must not give the first one back whole, which lifted it again without end.
        if (items is not null)
        {
            foreach ((int index, Value item) in items)
            {
                values.TryAdd(index, item);
            }
        }

        return new FunctionCall(this, values);
    }

    public Evaluator Evaluator { get; }

    /// <summary>The cell the formula belongs to.</summary>
    public EvaluationContext Context { get; }

    /// <summary>The number of arguments written, including left-out ones such as the middle one in IF(A1,,2).</summary>
    public int Count => arguments.Count;

    public bool Uses1904 => Evaluator.Uses1904;

    public TextConversion Conversion => Evaluator.Conversion;

    /// <summary>True when the argument was not written at all, or left empty.</summary>
    public bool IsMissing(int index)
    {
        return index >= arguments.Count || arguments[index] is MissingNode;
    }

    /// <summary>The argument as evaluated: a reference stays a reference, an array stays an array. A missing argument is blank.</summary>
    public Value Raw(int index)
    {
        if (IsMissing(index) == true)
        {
            return Value.Blank;
        }

        if (items is not null && items.TryGetValue(index, out Value item) == true)
        {
            return item;
        }

        Value? cached = evaluated[index];

        if (cached is null && Evaluator.IsThreeD(arguments[index]) == true)
        {
            cached = Evaluator.ThreeD(arguments[index], Function, Context);
            evaluated[index] = cached;
        }

        if (cached is null)
        {
            cached = Evaluator.Evaluate(arguments[index], Context);
            evaluated[index] = cached;
        }

        return cached.Value;
    }

    /// <summary>The argument as written, for the functions that bind names (LET, LAMBDA).</summary>
    public Node Argument(int index)
    {
        return arguments[index];
    }

    /// <summary>The argument evaluated in another context, with more local names; not cached.</summary>
    public Value EvaluateIn(int index, EvaluationContext context)
    {
        return Evaluator.Evaluate(arguments[index], context);
    }

    /// <summary>Calls a function value with the given arguments (see <see cref="Evaluator.Invoke"/>).</summary>
    public Value Invoke(LambdaValue function, params Value[] values)
    {
        return Evaluator.Invoke(function, values, Context);
    }

    /// <summary>The argument as a function: a LAMBDA or a function name. #VALUE! when it is something else, an error too (Excel 365).</summary>
    public bool TryFunction(int index, out LambdaValue function, out Value error)
    {
        Value raw = Raw(index);
        function = null!;
        error = Value.Blank;

        if (raw.Kind != ValueKind.Lambda)
        {
            error = Value.ValueError;

            return false;
        }

        function = raw.Lambda!;

        return true;
    }

    /// <summary>The argument as a single value (see <see cref="Evaluator.Dereference"/>).</summary>
    public Value Scalar(int index)
    {
        Value raw = Raw(index);

        // Excel 365 calls the function once for each item instead of intersecting.
        if (Evaluator.Lifting == true && Evaluator.IsWide(raw) == true)
        {
            if (raw.Kind == ValueKind.Reference && RangeRefusers.Contains(Function) == true)
            {
                return Value.ValueError;
            }

            lifted ??= [];

            if (lifted.Contains(index) == false)
            {
                lifted.Add(index);
            }
        }

        return Evaluator.Dereference(raw, Context);
    }

    /// <summary>
    /// The argument as a single value without lifting: a range gives its first cell, and in an older formula the cell in
    /// the formula's row or column. For N and T, which Excel lifts over an array but not over a range.
    /// </summary>
    public Value First(int index)
    {
        Value raw = Raw(index);

        if (raw.Kind == ValueKind.Array)
        {
            return Scalar(index);
        }

        if (raw.Kind == ValueKind.Reference && Evaluator.Lifting == true)
        {
            RangeReference range = raw.Reference!;
            raw = Value.FromReference(range with { LastRow = range.FirstRow, LastColumn = range.FirstColumn });
        }

        return Evaluator.Dereference(raw, Context);
    }

    /// <summary>A question about a cell itself: for a range the answer for every cell in a formula that lifts, otherwise for the first.</summary>
    public Value ForCells(RangeReference range, Func<int, int, Value> answer)
    {
        if (Evaluator.Lifting == false || range.IsSingleCell == true)
        {
            return answer(range.FirstRow, range.FirstColumn);
        }

        // Whole columns stop at the last used row, as everywhere.
        ValueArray cells = Evaluator.ToValueArray(Value.FromReference(range));

        for (int row = 0; row < cells.Rows; row++)
        {
            for (int column = 0; column < cells.Columns; column++)
            {
                cells[row, column] = answer(range.FirstRow + row, range.FirstColumn + column);
            }
        }

        return Value.FromArray(cells);
    }

    /// <summary>The argument as a number. Text that looks like a number, a date or a time is converted; other text gives #VALUE!.</summary>
    public bool TryNumber(int index, out double number, out Value error)
    {
        Value converted = Coerce.ToNumber(Scalar(index), Conversion);

        return Unpack(converted, out number, out error);
    }

    /// <summary>An optional number: <paramref name="fallback"/> when the argument is missing.</summary>
    public bool TryNumber(int index, double fallback, out double number, out Value error)
    {
        if (IsMissing(index) == true)
        {
            number = fallback;
            error = Value.Blank;

            return true;
        }

        return TryNumber(index, out number, out error);
    }

    /// <summary>The argument as a whole number, truncated toward zero as Excel does.</summary>
    public bool TryInteger(int index, out long integer, out Value error)
    {
        integer = 0;

        if (TryNumber(index, out double number, out error) == false)
        {
            return false;
        }

        if (Math.Abs(number) > 1e15)
        {
            error = Value.Num;

            return false;
        }

        integer = (long)Math.Truncate(number);

        return true;
    }

    /// <summary>An optional whole number.</summary>
    public bool TryInteger(int index, long fallback, out long integer, out Value error)
    {
        if (IsMissing(index) == true)
        {
            integer = fallback;
            error = Value.Blank;

            return true;
        }

        return TryInteger(index, out integer, out error);
    }

    /// <summary>The argument as text: numbers as General format shows them, TRUE/FALSE, blank as "".</summary>
    public bool TryText(int index, out string text, out Value error)
    {
        Value converted = Coerce.ToText(Scalar(index), Conversion);
        text = string.Empty;
        error = Value.Blank;

        if (converted.IsError == true)
        {
            error = converted;

            return false;
        }

        text = converted.Text!;

        return true;
    }

    /// <summary>An optional text argument.</summary>
    public bool TryText(int index, string fallback, out string text, out Value error)
    {
        if (IsMissing(index) == true)
        {
            text = fallback;
            error = Value.Blank;

            return true;
        }

        return TryText(index, out text, out error);
    }

    /// <summary>The argument as TRUE or FALSE. Numbers are TRUE unless 0; text must be "TRUE" or "FALSE".</summary>
    public bool TryBool(int index, out bool flag, out Value error)
    {
        Value converted = Coerce.ToBool(Scalar(index));
        flag = false;
        error = Value.Blank;

        if (converted.IsError == true)
        {
            error = converted;

            return false;
        }

        flag = converted.Bool;

        return true;
    }

    /// <summary>An optional boolean argument.</summary>
    public bool TryBool(int index, bool fallback, out bool flag, out Value error)
    {
        if (IsMissing(index) == true)
        {
            flag = fallback;
            error = Value.Blank;

            return true;
        }

        return TryBool(index, out flag, out error);
    }

    /// <summary>The argument as a reference to cells. False (with #VALUE!) when it is not a reference.</summary>
    public bool TryReference(int index, out RangeReference reference, out Value error)
    {
        Value raw = Raw(index);
        reference = null!;
        error = Value.Blank;

        if (raw.IsError == true)
        {
            error = raw;

            return false;
        }

        if (raw.Kind != ValueKind.Reference)
        {
            error = Value.ValueError;

            return false;
        }

        reference = raw.Reference!;

        return true;
    }

    /// <summary>The argument as an array: a reference's cells, an array constant, or a scalar as 1×1.</summary>
    public bool TryArray(int index, out ValueArray array, out Value error)
    {
        Value raw = Raw(index);
        array = null!;
        error = Value.Blank;

        if (raw.IsError == true)
        {
            error = raw;

            return false;
        }

        array = Evaluator.ToValueArray(raw);

        return true;
    }

    /// <summary>
    /// Every value in the argument, row by row: a reference's cells (blank ones included), an
    /// array's items, or the scalar itself. Whole columns stop at the sheet's last used row.
    /// </summary>
    public IEnumerable<Value> Values(int index)
    {
        Value raw = Raw(index);

        if (raw.Kind is ValueKind.Reference or ValueKind.Array)
        {
            return Evaluator.ToValueArray(raw).All();
        }

        return [raw];
    }

    /// <summary>True when the argument is a reference or an array rather than a value written in the formula.</summary>
    public bool IsRangeOrArray(int index)
    {
        Value raw = Raw(index);

        return raw.Kind is ValueKind.Reference or ValueKind.Array;
    }

    /// <summary>
    /// The argument's values without the blanks, in the order <see cref="Values"/> gives them.
    /// A large, mostly empty range is read from the cells the sheet holds rather than position
    /// by position, so SUM(A:XFD) does not visit 17 billion cells for one value in XFD1048576.
    /// </summary>
    public IEnumerable<Value> NonBlankValues(int index)
    {
        Value raw = Raw(index);

        if (raw.Kind == ValueKind.Reference)
        {
            RangeReference range = raw.Reference!;
            int lastRow = Math.Min(range.LastRow, range.UsedLastRow);
            int lastColumn = Math.Min(range.LastColumn, range.UsedLastColumn);
            long area = (long)Math.Max(0, lastRow - range.FirstRow + 1) * Math.Max(0, lastColumn - range.FirstColumn + 1);

            if (Evaluator.PreferStored(range.Sheet, area) == true)
            {
                return SparseValues(range, lastRow, lastColumn);
            }
        }

        return Values(index).Where(value => value.IsBlank == false);
    }

    private IEnumerable<Value> SparseValues(RangeReference range, int lastRow, int lastColumn)
    {
        foreach ((_, _, Value value) in Evaluator.StoredValues(range.Sheet, range.FirstRow, lastRow, range.FirstColumn, lastColumn))
        {
            if (value.IsBlank == false)
            {
                yield return value;
            }
        }
    }

    /// <summary>
    /// The numbers in the arguments from <paramref name="first"/> on, with Excel's rule for SUM,
    /// AVERAGE, MAX and the like: in references and arrays only numbers count (text, booleans and
    /// blanks are skipped); a value written directly is converted, so =SUM("2",TRUE) is 3 but
    /// =SUM("x") is #VALUE!. An error anywhere stops the collection.
    /// <para>
    /// With <paramref name="includeTextAndBooleans"/> (the …A functions such as AVERAGEA), text
    /// and booleans in references count as 0 and 1/0 instead of being skipped.
    /// </para>
    /// <para>
    /// With <paramref name="skipText"/> (MODE), text written directly is skipped as well instead of converted.
    /// </para>
    /// </summary>
    public bool TryCollectNumbers(int first, bool includeTextAndBooleans, out List<double> numbers, out Value error, bool skipText = false)
    {
        numbers = [];
        error = Value.Blank;

        for (int index = first; index < Count; index++)
        {
            if (IsMissing(index) == true)
            {
                continue;
            }

            if (IsRangeOrArray(index) == true)
            {
                // MAXA, STDEVA and the others count what a range holds, but in an array only the numbers: AVERAGEA alone
                // counts its texts, as 0. So Excel does it.
                bool array = Raw(index).Kind == ValueKind.Array && Evaluator.IsThreeD(arguments[index]) == false;
                bool includeBooleans = includeTextAndBooleans == true && array == false;
                bool includeText = includeTextAndBooleans == true && (array == false || Function == "AVERAGEA");

                foreach (Value item in NonBlankValues(index))
                {
                    switch (item.Kind)
                    {
                        case ValueKind.Number:
                            numbers.Add(item.Number);

                            break;

                        case ValueKind.Error:
                            error = item;

                            return false;

                        case ValueKind.Bool when includeBooleans == true:
                            numbers.Add(item.Number);

                            break;

                        case ValueKind.Text when includeText == true:
                            numbers.Add(0);

                            break;
                    }
                }

                continue;
            }

            Value scalar = Scalar(index);

            if (scalar.IsBlank == true || (skipText == true && scalar.Kind == ValueKind.Text))
            {
                continue;
            }

            Value converted = Coerce.ToNumber(scalar, Conversion);

            if (converted.IsError == true)
            {
                error = converted;

                return false;
            }

            numbers.Add(converted.Number);
        }

        return true;
    }

    private static bool Unpack(Value converted, out double number, out Value error)
    {
        number = 0;
        error = Value.Blank;

        if (converted.IsError == true)
        {
            error = converted;

            return false;
        }

        number = converted.Number;

        return true;
    }
}
