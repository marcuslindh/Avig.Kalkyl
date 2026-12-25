namespace Avig.Kalkyl.Formulas.Functions;

/// <summary>
/// LET and LAMBDA, which give names inside a formula, and the functions that call a LAMBDA for
/// each item of an array: MAP, REDUCE, SCAN, BYROW, BYCOL and MAKEARRAY.
/// </summary>
internal static class LambdaFunctions
{
    public static void Register(FunctionTable table)
    {
        table.Add("LET", 3, FunctionTable.Many, Let);
        table.Add("LAMBDA", 1, FunctionTable.Many, Lambda);
        table.Add("MAP", 2, FunctionTable.Many, Map);
        table.Add("REDUCE", 2, 3, call => Reduce(call, false));
        table.Add("SCAN", 2, 3, call => Reduce(call, true));
        table.Add("BYROW", 2, 2, call => ByLine(call, true));
        table.Add("BYCOL", 2, 2, call => ByLine(call, false));
        table.Add("MAKEARRAY", 3, 3, MakeArray);
    }

    /// <summary>LET(name1, value1, [name2, value2, …], calculation): each value may use the names before it.</summary>
    private static Value Let(FunctionCall call)
    {
        if (call.Count % 2 == 0)
        {
            return Value.ValueError;
        }

        EvaluationContext context = call.Context;

        for (int index = 0; index < call.Count - 1; index += 2)
        {
            if (call.Argument(index) is not NameNode name)
            {
                return Value.ValueError;
            }

            Value value = call.EvaluateIn(index + 1, context);
            context = context with { Locals = new LocalScope(LocalScope.Normalize(name.Name), value, context.Locals) };
        }

        return call.EvaluateIn(call.Count - 1, context);
    }

    /// <summary>LAMBDA([parameter1, …], calculation): a function, called later with as many arguments as it has parameters.</summary>
    private static Value Lambda(FunctionCall call)
    {
        List<string> parameters = [];

        for (int index = 0; index < call.Count - 1; index++)
        {
            if (call.Argument(index) is not NameNode name)
            {
                return Value.ValueError;
            }

            string normalized = LocalScope.Normalize(name.Name);

            if (parameters.Contains(normalized) == true)
            {
                return Value.ValueError;
            }

            parameters.Add(normalized);
        }

        if (call.IsMissing(call.Count - 1) == true)
        {
            return Value.ValueError;
        }

        return Value.FromLambda(LambdaValue.Of(parameters, call.Argument(call.Count - 1), call.Context.Locals, call.Context.RowShift, call.Context.ColumnShift));
    }

    /// <summary>MAP(array1, [array2, …], lambda): the LAMBDA of the items at each position, as an array of the same size.</summary>
    private static Value Map(FunctionCall call)
    {
        int last = call.Count - 1;

        if (call.TryFunction(last, out LambdaValue function, out Value error) == false)
        {
            return error;
        }

        List<ValueArray> arrays = [];

        for (int index = 0; index < last; index++)
        {
            if (call.TryArray(index, out ValueArray array, out error) == false)
            {
                return error;
            }

            // Among several arguments every one must be an array or a reference; a single value is not stretched.
            if (last > 1 && call.Raw(index).Kind is not (ValueKind.Array or ValueKind.Reference))
            {
                return Value.ValueError;
            }

            arrays.Add(array);
        }

        int rows = arrays.Max(array => array.Rows);
        int columns = arrays.Max(array => array.Columns);
        ValueArray result = new(rows, columns);

        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                Value[] values = new Value[arrays.Count];
                bool outside = false;

                for (int index = 0; index < arrays.Count; index++)
                {
                    values[index] = Item(arrays[index], row, column, out bool missing);
                    outside |= missing;
                }

                // Where the arrays differ in size, the positions that only some of them have are #N/A.
                if (outside == true)
                {
                    result[row, column] = Value.NA;

                    continue;
                }

                result[row, column] = Single(call, call.Invoke(function, values));
            }
        }

        return Value.FromArray(result);
    }

    /// <summary>
    /// REDUCE([initial], array, lambda(accumulator, value)): the accumulator after every item, row
    /// by row. SCAN gives the accumulator after each item, as an array of the array's size.
    /// </summary>
    private static Value Reduce(FunctionCall call, bool scan)
    {
        int arrayIndex = call.Count - 2;
        int functionIndex = call.Count - 1;
        Value accumulator = Value.Blank;

        if (call.Count == 3 && call.IsMissing(0) == false)
        {
            accumulator = call.Scalar(0);
        }

        if (call.TryFunction(functionIndex, out LambdaValue function, out Value error) == false || call.TryArray(arrayIndex, out ValueArray array, out error) == false)
        {
            return error;
        }

        ValueArray? steps = null;

        if (scan == true)
        {
            steps = new ValueArray(array.Rows, array.Columns);
        }

        for (int row = 0; row < array.Rows; row++)
        {
            for (int column = 0; column < array.Columns; column++)
            {
                accumulator = call.Invoke(function, accumulator, array[row, column]);

                if (steps is not null)
                {
                    steps[row, column] = Single(call, accumulator);
                }
            }
        }

        if (steps is not null)
        {
            return Value.FromArray(steps);
        }

        return accumulator;
    }

    /// <summary>BYROW(array, lambda(row)) and BYCOL(array, lambda(column)): one value per row (a column) or per column (a row).</summary>
    private static Value ByLine(FunctionCall call, bool byRow)
    {
        if (call.TryFunction(1, out LambdaValue function, out Value error) == false)
        {
            return error;
        }

        Value raw = call.Raw(0);

        if (raw.IsError == true)
        {
            return raw;
        }

        ValueArray array = call.Evaluator.ToValueArray(raw);
        int count = array.Columns;

        if (byRow == true)
        {
            count = array.Rows;
        }

        ValueArray result = new(1, count);

        if (byRow == true)
        {
            result = new ValueArray(count, 1);
        }

        for (int line = 0; line < count; line++)
        {
            Value argument = Line(raw, array, line, byRow);
            Value value = Single(call, call.Invoke(function, argument));

            if (byRow == true)
            {
                result[line, 0] = value;
            }
            else
            {
                result[0, line] = value;
            }
        }

        return Value.FromArray(result);
    }

    /// <summary>One row or column: of a reference a reference, so that ROW() and the like still see cells; of an array an array.</summary>
    private static Value Line(Value raw, ValueArray array, int line, bool byRow)
    {
        if (raw.Kind == ValueKind.Reference)
        {
            RangeReference range = raw.Reference!;

            if (byRow == true)
            {
                return Value.FromReference(range with { FirstRow = range.FirstRow + line, LastRow = range.FirstRow + line });
            }

            return Value.FromReference(range with { FirstColumn = range.FirstColumn + line, LastColumn = range.FirstColumn + line });
        }

        if (byRow == true)
        {
            ValueArray row = new(1, array.Columns);

            for (int column = 0; column < array.Columns; column++)
            {
                row[0, column] = array[line, column];
            }

            return Value.FromArray(row);
        }

        ValueArray columnArray = new(array.Rows, 1);

        for (int row = 0; row < array.Rows; row++)
        {
            columnArray[row, 0] = array[row, line];
        }

        return Value.FromArray(columnArray);
    }

    /// <summary>MAKEARRAY(rows, columns, lambda(row, column)): an array whose items are the LAMBDA of their 1-based position.</summary>
    private static Value MakeArray(FunctionCall call)
    {
        if (call.TryInteger(0, out long rows, out Value error) == false
            || call.TryInteger(1, out long columns, out error) == false
            || call.TryFunction(2, out LambdaValue function, out error) == false)
        {
            return error;
        }

        if (rows < 1 || columns < 1)
        {
            return Value.ValueError;
        }

        if (rows > CellAddress.MaxRows || columns > CellAddress.MaxColumns)
        {
            return Value.ValueError;
        }

        ValueArray result = new((int)rows, (int)columns);

        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                result[row, column] = Single(call, call.Invoke(function, Value.FromNumber(row + 1), Value.FromNumber(column + 1)));
            }
        }

        return Value.FromArray(result);
    }

    private static Value Item(ValueArray array, int row, int column, out bool missing)
    {
        missing = row >= array.Rows || column >= array.Columns;

        if (missing == true)
        {
            return Value.NA;
        }

        return array[row, column];
    }

    /// <summary>What the LAMBDA gave as one item of the result: one value; an array or a range of more than one cell is #CALC!.</summary>
    private static Value Single(FunctionCall call, Value value)
    {
        if (value.Kind == ValueKind.Array)
        {
            if (value.Array!.Rows == 1 && value.Array.Columns == 1)
            {
                return value.Array[0, 0];
            }

            return Value.Calc;
        }

        if (value.Kind == ValueKind.Reference)
        {
            if (value.Reference!.IsSingleCell == false)
            {
                return Value.Calc;
            }

            return call.Evaluator.Dereference(value, call.Context);
        }

        if (value.Kind == ValueKind.Lambda)
        {
            return Value.Calc;
        }

        return value;
    }
}
