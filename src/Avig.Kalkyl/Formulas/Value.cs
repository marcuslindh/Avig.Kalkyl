using System.Globalization;

namespace Avig.Kalkyl.Formulas;

/// <summary>The kind of a formula value.</summary>
internal enum ValueKind
{
    Blank,
    Number,
    Text,
    Bool,
    Error,
    Reference,
    Array,

    /// <summary>A function value: a LAMBDA, or a built-in function passed by name (GROUPBY(…, SUM)).</summary>
    Lambda,
}

/// <summary>
/// A value while a formula is evaluated: a scalar, an error, a reference to cells, or an array.
/// Dates are numbers here, as they are in Excel; they become dates again when a result is stored
/// in a cell with a date format.
/// </summary>
internal readonly struct Value
{
    public static Value Blank => default;
    public static readonly Value True = FromBool(true);
    public static readonly Value False = FromBool(false);
    public static readonly Value Div0 = Error("#DIV/0!");
    public static readonly Value ValueError = Error("#VALUE!");
    public static readonly Value Ref = Error("#REF!");
    public static readonly Value Name = Error("#NAME?");
    public static readonly Value Num = Error("#NUM!");
    public static readonly Value NA = Error("#N/A");
    public static readonly Value Null = Error("#NULL!");
    public static readonly Value Calc = Error("#CALC!");

    /// <summary>
    /// The reference, the array or the function: one field for the three, so that a value is 32
    /// bytes. Arrays of millions of values are made of them (KalkylLimits.MaxArrayCells).
    /// </summary>
    private readonly object? payload;

    private Value(ValueKind kind, double number, string? text, object? payload)
    {
        Kind = kind;
        Number = number;
        Text = text;
        this.payload = payload;
    }

    public ValueKind Kind { get; }

    /// <summary>The number, or 1/0 for a boolean.</summary>
    public double Number { get; }

    /// <summary>The text, or the error code for an error.</summary>
    public string? Text { get; }

    public RangeReference? Reference => payload as RangeReference;

    public ValueArray? Array => payload as ValueArray;

    public LambdaValue? Lambda => payload as LambdaValue;

    public bool IsError => Kind == ValueKind.Error;

    public bool IsBlank => Kind == ValueKind.Blank;

    public bool Bool => Number != 0;

    public static Value FromNumber(double number)
    {
        if (double.IsFinite(number) == false)
        {
            return Num;
        }

        // Excel has no negative zero.
        if (number == 0)
        {
            number = 0;
        }

        return new Value(ValueKind.Number, number, null, null);
    }

    public static Value FromText(string text)
    {
        return new Value(ValueKind.Text, 0, text, null);
    }

    public static Value FromBool(bool value)
    {
        double number = 0;

        if (value == true)
        {
            number = 1;
        }

        return new Value(ValueKind.Bool, number, null, null);
    }

    public static Value Error(string code)
    {
        return new Value(ValueKind.Error, 0, code, null);
    }

    public static Value FromReference(RangeReference reference)
    {
        return new Value(ValueKind.Reference, 0, null, reference);
    }

    public static Value FromArray(ValueArray array)
    {
        return new Value(ValueKind.Array, 0, null, array);
    }

    public static Value FromLambda(LambdaValue lambda)
    {
        return new Value(ValueKind.Lambda, 0, null, lambda);
    }

    /// <summary>The number as Excel's General format shows it in text: up to 15 significant digits.</summary>
    public static string NumberText(double number)
    {
        return number.ToString("G15", CultureInfo.InvariantCulture);
    }

    public override string ToString()
    {
        return Kind switch
        {
            ValueKind.Number => NumberText(Number),
            ValueKind.Text => Text!,
            ValueKind.Bool when Bool == true => "TRUE",
            ValueKind.Bool => "FALSE",
            ValueKind.Error => Text!,
            ValueKind.Reference => Reference!.ToString(),
            ValueKind.Lambda => "{function}",
            ValueKind.Array => "{array " + Array!.Rows.ToString(CultureInfo.InvariantCulture) + "x" + Array.Columns.ToString(CultureInfo.InvariantCulture) + "}",
            _ => string.Empty,
        };
    }
}

/// <summary>A rectangle of cells on a sheet. Whole columns and rows are rectangles too.</summary>
internal sealed record RangeReference(Worksheet Sheet, int FirstRow, int FirstColumn, int LastRow, int LastColumn)
{
    public int Rows => LastRow - FirstRow + 1;

    public int Columns => LastColumn - FirstColumn + 1;

    public bool IsSingleCell => FirstRow == LastRow && FirstColumn == LastColumn;

    public bool Contains(Worksheet sheet, int row, int column)
    {
        return ReferenceEquals(sheet, Sheet) == true && row >= FirstRow && row <= LastRow && column >= FirstColumn && column <= LastColumn;
    }

    /// <summary>The last row worth visiting: the range's last row or the sheet's last used row, whichever is smaller.</summary>
    public int UsedLastRow => Math.Min(LastRow, Sheet.RowCount - 1);

    /// <summary>The last column worth visiting.</summary>
    public int UsedLastColumn => Math.Min(LastColumn, Math.Max(Sheet.ColumnCount - 1, FirstColumn - 1));

    public override string ToString()
    {
        string start = new CellAddress(FirstRow, FirstColumn).ToString();

        if (IsSingleCell == true)
        {
            return Sheet.Name + "!" + start;
        }

        return Sheet.Name + "!" + start + ":" + new CellAddress(LastRow, LastColumn).ToString();
    }
}

/// <summary>An array in a formula would hold more values than KalkylLimits.MaxArrayCells allows. The evaluator turns it into #NUM!.</summary>
internal sealed class ArrayTooLargeException(long size, long limit)
    : Exception($"Arrays of {size:N0} values are larger than the {limit:N0} KalkylLimits.MaxArrayCells allows.");

/// <summary>A rectangular array of values, from an array constant, a range or a function.</summary>
internal sealed class ValueArray
{
    /// <summary>
    /// The most values an array may hold on this thread, set for the length of one evaluation
    /// or recalculation (see <see cref="LimitTo"/>). Thread-static because arrays are made in
    /// many functions that do not know the workbook, and one evaluation runs on one thread.
    /// </summary>
    [ThreadStatic]
    private static long currentLimit;

    /// <summary>The values the arrays of the formula being evaluated hold together (see <see cref="BeginFormula"/>).</summary>
    [ThreadStatic]
    private static long formulaCells;

    /// <summary>How deep <see cref="BeginFormula"/> scopes are nested: a formula cell calculated on demand runs inside another.</summary>
    [ThreadStatic]
    private static int formulaDepth;

    private readonly Value[] items;

    public ValueArray(int rows, int columns)
    {
        // In long: 100 000 x 100 000 overflowed int, and new Value[negative] threw OverflowException.
        long size = (long)rows * columns;
        long limit = currentLimit;

        if (limit == 0)
        {
            limit = KalkylLimits.Default.MaxArrayCells;
        }

        if (size > limit || size > Array.MaxLength)
        {
            throw new ArrayTooLargeException(size, limit);
        }

        // Each array keeps to the limit, but a formula holds several at once: A*B holds both and
        // the result. Three arrays of 10 million values are 1.2 GB, so a formula from a file
        // could take the memory with no array over the limit. One formula's arrays together
        // may hold twice the limit.
        long budget = long.MaxValue;

        if (limit <= long.MaxValue / FormulaBudgetFactor)
        {
            budget = limit * FormulaBudgetFactor;
        }

        if (formulaDepth > 0)
        {
            if (size > budget - formulaCells)
            {
                throw new ArrayTooLargeException(formulaCells + size, budget);
            }

            formulaCells += size;
        }

        Rows = rows;
        Columns = columns;
        items = new Value[size];
    }

    /// <summary>How many times <see cref="KalkylLimits.MaxArrayCells"/> the arrays of one formula may hold together.</summary>
    public const long FormulaBudgetFactor = 2;

    /// <summary>
    /// Counts the arrays made until the returned scope is disposed against one formula's budget.
    /// A scope inside another (a formula cell calculated on demand) shares the outer one's count,
    /// since the outer formula's arrays are still held.
    /// </summary>
    public static IDisposable BeginFormula()
    {
        if (formulaDepth == 0)
        {
            formulaCells = 0;
        }

        formulaDepth++;

        return new FormulaScope();
    }

    private sealed class FormulaScope : IDisposable
    {
        public void Dispose()
        {
            formulaDepth--;
        }
    }

    /// <summary>Sets the array limit until the returned scope is disposed; the previous one comes back then.</summary>
    public static IDisposable LimitTo(long limit)
    {
        long previous = currentLimit;
        currentLimit = limit;

        return new LimitScope(previous);
    }

    private sealed class LimitScope(long previous) : IDisposable
    {
        public void Dispose()
        {
            currentLimit = previous;
        }
    }

    public int Rows { get; }

    public int Columns { get; }

    public Value this[int row, int column]
    {
        get => items[(row * Columns) + column];
        set => items[(row * Columns) + column] = value;
    }

    public IEnumerable<Value> All()
    {
        return items;
    }
}
