namespace Avig.Kalkyl.Formulas.Functions;

/// <summary>
/// The dynamic array functions of Excel 365: FILTER, SORT, SORTBY, UNIQUE, SEQUENCE, RANDARRAY,
/// VSTACK, HSTACK, TAKE, DROP, CHOOSECOLS, CHOOSEROWS, TOCOL, TOROW, WRAPROWS, WRAPCOLS and
/// EXPAND. Excel has no empty array, so a result that would have no items is #CALC!.
/// </summary>
internal static class ArrayFunctions
{
    public static void Register(FunctionTable table)
    {
        table.Add("FILTER", 2, 3, Filter);
        table.Add("SORT", 1, 4, Sort);
        table.Add("SORTBY", 2, FunctionTable.Many, SortBy);
        table.Add("UNIQUE", 1, 3, Unique);
        table.Add("SEQUENCE", 1, 4, Sequence);
        table.Add("RANDARRAY", 0, 5, RandomArray, isVolatile: true);
        table.Add("VSTACK", 1, FunctionTable.Many, call => Stack(call, true));
        table.Add("HSTACK", 1, FunctionTable.Many, call => Stack(call, false));
        table.Add("TAKE", 2, 3, call => TakeOrDrop(call, true));
        table.Add("DROP", 2, 3, call => TakeOrDrop(call, false));
        table.Add("CHOOSECOLS", 2, FunctionTable.Many, call => Choose(call, false));
        table.Add("CHOOSEROWS", 2, FunctionTable.Many, call => Choose(call, true));
        table.Add("TOCOL", 1, 3, call => ToLine(call, true));
        table.Add("TOROW", 1, 3, call => ToLine(call, false));
        table.Add("WRAPROWS", 2, 3, call => Wrap(call, true));
        table.Add("WRAPCOLS", 2, 3, call => Wrap(call, false));
        table.Add("EXPAND", 2, 4, Expand);
        table.Add("ANCHORARRAY", 1, 1, AnchorArray);
    }

    /// <summary>
    /// ANCHORARRAY(cell), written A1#: the range the dynamic array in the cell spilled into. A cell
    /// whose formula gives one value is itself; a cell without a dynamic formula is #REF!.
    /// </summary>
    private static Value AnchorArray(FunctionCall call)
    {
        if (call.TryReference(0, out RangeReference reference, out Value error) == false)
        {
            return error;
        }

        if (reference.IsSingleCell == false)
        {
            return Value.Ref;
        }

        Worksheet sheet = reference.Sheet;
        int row = reference.FirstRow;
        int column = reference.FirstColumn;

        // Reading the cell calculates its formula first when the recalculation has not reached it,
        // so that the range is the one it spills into now.
        call.Evaluator.CellValue(sheet, row, column);

        if (sheet.Spills.TryGetValue((row, column), out (int LastRow, int LastColumn) end) == true)
        {
            return Value.FromReference(new RangeReference(sheet, row, column, end.LastRow, end.LastColumn));
        }

        if (sheet.TryGetEntry(row, column, out CellEntry? entry) == true && entry.Cell.Formula is not null && entry.Cell.Dynamic == true)
        {
            return Value.FromReference(reference);
        }

        return Value.Ref;
    }

    /// <summary>FILTER(array, include, [if_empty]): the rows (or columns) where include is TRUE.</summary>
    private static Value Filter(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false || call.TryArray(1, out ValueArray include, out error) == false)
        {
            return error;
        }

        bool byRows;

        if (include.Columns == 1 && include.Rows == array.Rows)
        {
            byRows = true;
        }
        else if (include.Rows == 1 && include.Columns == array.Columns)
        {
            byRows = false;
        }
        else
        {
            return Value.ValueError;
        }

        List<int> kept = [];
        int index = 0;

        foreach (Value flag in include.All())
        {
            Value converted = Coerce.ToBool(flag);

            if (flag.Kind == ValueKind.Text)
            {
                return Value.ValueError;
            }

            if (converted.IsError == true)
            {
                return converted;
            }

            if (converted.Bool == true)
            {
                kept.Add(index);
            }

            index++;
        }

        if (kept.Count == 0)
        {
            if (call.IsMissing(2) == false)
            {
                return call.Raw(2);
            }

            return Value.Calc;
        }

        if (byRows == true)
        {
            return Value.FromArray(Rows(array, kept));
        }

        return Value.FromArray(Columns(array, kept));
    }

    /// <summary>SORT(array, [sort_index], [sort_order], [by_col]): sorted by one or more rows or columns, ascending (1) or descending (-1).</summary>
    private static Value Sort(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false || call.TryBool(3, false, out bool byColumn, out error) == false)
        {
            return error;
        }

        List<long> indexes = [1];
        List<long> orders = [1];

        if (call.IsMissing(1) == false && TryIntegers(call, 1, out indexes, out error) == false)
        {
            return error;
        }

        if (call.IsMissing(2) == false && TryIntegers(call, 2, out orders, out error) == false)
        {
            return error;
        }

        if (orders.Count != 1 && orders.Count != indexes.Count)
        {
            return Value.ValueError;
        }

        int lines = array.Rows;
        int width = array.Columns;

        if (byColumn == true)
        {
            lines = array.Columns;
            width = array.Rows;
        }

        List<(Func<int, Value> Key, int Order)> keys = [];

        for (int position = 0; position < indexes.Count; position++)
        {
            long index = indexes[position];
            long order = orders[Math.Min(position, orders.Count - 1)];

            if (index < 1 || index > width || order is not (1 or -1))
            {
                return Value.ValueError;
            }

            int offset = (int)index - 1;

            if (byColumn == true)
            {
                keys.Add((line => array[offset, line], (int)order));
            }
            else
            {
                keys.Add((line => array[line, offset], (int)order));
            }
        }

        List<int> sorted = SortLines(lines, keys);

        if (byColumn == true)
        {
            return Value.FromArray(Columns(array, sorted));
        }

        return Value.FromArray(Rows(array, sorted));
    }

    /// <summary>SORTBY(array, by_array1, [order1], …): sorted by other rows or columns of the same length.</summary>
    private static Value SortBy(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false)
        {
            return error;
        }

        List<(Func<int, Value> Key, int Order)> keys = [];
        bool? byRows = null;

        for (int index = 1; index < call.Count; index += 2)
        {
            if (call.TryArray(index, out ValueArray by, out error) == false)
            {
                return error;
            }

            long order = 1;

            if (index + 1 < call.Count && call.IsMissing(index + 1) == false && call.TryInteger(index + 1, out order, out error) == false)
            {
                return error;
            }

            if (order is not (1 or -1))
            {
                return Value.ValueError;
            }

            bool rows;

            if (by.Columns == 1 && by.Rows == array.Rows)
            {
                rows = true;
            }
            else if (by.Rows == 1 && by.Columns == array.Columns)
            {
                rows = false;
            }
            else
            {
                return Value.ValueError;
            }

            if (byRows is not null && byRows != rows)
            {
                return Value.ValueError;
            }

            byRows = rows;

            if (rows == true)
            {
                keys.Add((line => by[line, 0], (int)order));
            }
            else
            {
                keys.Add((line => by[0, line], (int)order));
            }
        }

        if (byRows == true)
        {
            return Value.FromArray(Rows(array, SortLines(array.Rows, keys)));
        }

        return Value.FromArray(Columns(array, SortLines(array.Columns, keys)));
    }

    /// <summary>A stable sort of the lines by the keys in turn; blanks always last, as Excel sorts them.</summary>
    private static List<int> SortLines(int count, List<(Func<int, Value> Key, int Order)> keys)
    {
        List<int> lines = [.. Enumerable.Range(0, count)];

        return [.. lines.Order(Comparer<int>.Create((left, right) =>
        {
            foreach ((Func<int, Value> key, int order) in keys)
            {
                int compared = CompareForSort(key(left), key(right), order);

                if (compared != 0)
                {
                    return compared;
                }
            }

            return left.CompareTo(right);
        }))];
    }

    /// <summary>Excel's sort order: numbers, text, logical values, errors; blanks last in either direction.</summary>
    internal static int CompareForSort(Value left, Value right, int order)
    {
        if (left.IsBlank == true || right.IsBlank == true)
        {
            return left.IsBlank.CompareTo(right.IsBlank);
        }

        int leftRank = Rank(left);
        int rightRank = Rank(right);

        if (leftRank != rightRank)
        {
            return order * leftRank.CompareTo(rightRank);
        }

        if (left.IsError == true)
        {
            return 0;
        }

        return order * Coerce.Compare(left, right);
    }

    private static int Rank(Value value)
    {
        return value.Kind switch
        {
            ValueKind.Number => 0,
            ValueKind.Text => 1,
            ValueKind.Bool => 2,
            _ => 3,
        };
    }

    /// <summary>UNIQUE(array, [by_col], [exactly_once]): each distinct row (or column) once, in the order first seen; text ignores case.</summary>
    private static Value Unique(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false
            || call.TryBool(1, false, out bool byColumn, out error) == false
            || call.TryBool(2, false, out bool exactlyOnce, out error) == false)
        {
            return error;
        }

        int lines = array.Rows;

        if (byColumn == true)
        {
            lines = array.Columns;
        }

        List<(string Key, int First, int Count)> seen = [];
        Dictionary<string, int> positions = new(StringComparer.Ordinal);

        for (int line = 0; line < lines; line++)
        {
            string key = LineKey(array, line, byColumn);

            if (positions.TryGetValue(key, out int position) == true)
            {
                seen[position] = (key, seen[position].First, seen[position].Count + 1);
            }
            else
            {
                positions[key] = seen.Count;
                seen.Add((key, line, 1));
            }
        }

        List<int> kept = [.. seen.Where(entry => exactlyOnce == false || entry.Count == 1).Select(entry => entry.First)];

        if (kept.Count == 0)
        {
            return Value.Calc;
        }

        if (byColumn == true)
        {
            return Value.FromArray(Columns(array, kept));
        }

        return Value.FromArray(Rows(array, kept));
    }

    /// <summary>A key that is equal for two lines that UNIQUE takes as the same: kinds kept apart, text in upper case.</summary>
    private static string LineKey(ValueArray array, int line, bool byColumn)
    {
        System.Text.StringBuilder key = new();
        int width = array.Columns;

        if (byColumn == true)
        {
            width = array.Rows;
        }

        for (int index = 0; index < width; index++)
        {
            Value value;

            if (byColumn == true)
            {
                value = array[index, line];
            }
            else
            {
                value = array[line, index];
            }

            key.Append((int)value.Kind).Append(':');

            if (value.Kind == ValueKind.Text)
            {
                key.Append(value.Text!.ToUpperInvariant());
            }
            else if (value.Kind == ValueKind.Error)
            {
                key.Append(value.Text);
            }
            else
            {
                key.Append(value.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
            }

            key.Append('\u0001');
        }

        return key.ToString();
    }

    /// <summary>SEQUENCE(rows, [columns], [start], [step]): numbers counting along each row, then down.</summary>
    private static Value Sequence(FunctionCall call)
    {
        if (call.TryInteger(0, out long rows, out Value error) == false
            || call.TryInteger(1, 1, out long columns, out error) == false
            || call.TryNumber(2, 1, out double start, out error) == false
            || call.TryNumber(3, 1, out double step, out error) == false)
        {
            return error;
        }

        // A negative size is #VALUE!, a size of 0 an empty array, which Excel does not have.
        if (rows < 0 || columns < 0 || rows > CellAddress.MaxRows || columns > CellAddress.MaxColumns)
        {
            return Value.ValueError;
        }

        if (rows == 0 || columns == 0)
        {
            return Value.Calc;
        }

        ValueArray result = new((int)rows, (int)columns);
        long count = 0;

        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                result[row, column] = Value.FromNumber(start + (count * step));
                count++;
            }
        }

        return Value.FromArray(result);
    }

    /// <summary>RANDARRAY([rows], [columns], [min], [max], [integer]): random numbers from min up to max.</summary>
    private static Value RandomArray(FunctionCall call)
    {
        if (call.TryInteger(0, 1, out long rows, out Value error) == false
            || call.TryInteger(1, 1, out long columns, out error) == false
            || call.TryNumber(2, 0, out double minimum, out error) == false
            || call.TryNumber(3, 1, out double maximum, out error) == false
            || call.TryBool(4, false, out bool integer, out error) == false)
        {
            return error;
        }

        if (rows < 0 || columns < 0 || minimum > maximum || rows > CellAddress.MaxRows || columns > CellAddress.MaxColumns)
        {
            return Value.ValueError;
        }

        if (rows == 0 || columns == 0)
        {
            return Value.Calc;
        }

        if (integer == true && (minimum != Math.Truncate(minimum) || maximum != Math.Truncate(maximum)))
        {
            return Value.ValueError;
        }

        ValueArray result = new((int)rows, (int)columns);

        for (int row = 0; row < rows; row++)
        {
            for (int column = 0; column < columns; column++)
            {
                double number = minimum + (Random.Shared.NextDouble() * (maximum - minimum));

                if (integer == true)
                {
                    number = Math.Floor(minimum + (Random.Shared.NextDouble() * (maximum - minimum + 1)));
                }

                result[row, column] = Value.FromNumber(number);
            }
        }

        return Value.FromArray(result);
    }

    /// <summary>VSTACK and HSTACK: the arrays one under (or beside) the other; the gaps where they differ in size are #N/A.</summary>
    private static Value Stack(FunctionCall call, bool vertical)
    {
        List<ValueArray> arrays = [];

        for (int index = 0; index < call.Count; index++)
        {
            if (call.TryArray(index, out ValueArray array, out Value error) == false)
            {
                return error;
            }

            arrays.Add(array);
        }

        int rows;
        int columns;

        if (vertical == true)
        {
            rows = arrays.Sum(array => array.Rows);
            columns = arrays.Max(array => array.Columns);
        }
        else
        {
            rows = arrays.Max(array => array.Rows);
            columns = arrays.Sum(array => array.Columns);
        }

        ValueArray result = new(rows, columns);
        Fill(result, Value.NA);
        int offset = 0;

        foreach (ValueArray array in arrays)
        {
            for (int row = 0; row < array.Rows; row++)
            {
                for (int column = 0; column < array.Columns; column++)
                {
                    if (vertical == true)
                    {
                        result[offset + row, column] = array[row, column];
                    }
                    else
                    {
                        result[row, offset + column] = array[row, column];
                    }
                }
            }

            if (vertical == true)
            {
                offset += array.Rows;
            }
            else
            {
                offset += array.Columns;
            }
        }

        return Value.FromArray(result);
    }

    /// <summary>
    /// TAKE(array, rows, [columns]) keeps the first rows and columns (the last when negative);
    /// DROP(array, rows, [columns]) leaves them out.
    /// </summary>
    private static Value TakeOrDrop(FunctionCall call, bool take)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false)
        {
            return error;
        }

        Value raw = call.Raw(0);
        int height = array.Rows;
        int width = array.Columns;

        // Of a reference, TAKE and DROP give a reference (ISREF is TRUE, COUNTA skips its blank
        // cells, ROW still works), measured on the whole reference rather than its used part.
        if (raw.Kind == ValueKind.Reference)
        {
            height = raw.Reference!.Rows;
            width = raw.Reference.Columns;
        }

        long rows = height;
        long columns = width;

        if (take == false)
        {
            rows = 0;
            columns = 0;
        }

        if (call.IsMissing(1) == false && call.TryInteger(1, out rows, out error) == false)
        {
            return error;
        }

        if (call.IsMissing(2) == false && call.TryInteger(2, out columns, out error) == false)
        {
            return error;
        }

        (int firstRow, int rowCount) = Span(height, rows, take);
        (int firstColumn, int columnCount) = Span(width, columns, take);

        if (rowCount <= 0 || columnCount <= 0)
        {
            return Value.Calc;
        }

        if (raw.Kind == ValueKind.Reference)
        {
            RangeReference range = raw.Reference!;

            return Value.FromReference(new RangeReference(range.Sheet, range.FirstRow + firstRow, range.FirstColumn + firstColumn, range.FirstRow + firstRow + rowCount - 1, range.FirstColumn + firstColumn + columnCount - 1));
        }

        return Value.FromArray(Part(array, firstRow, rowCount, firstColumn, columnCount));
    }

    /// <summary>Where the part TAKE keeps (or DROP leaves) starts along one side, and how long it is.</summary>
    private static (int First, int Count) Span(int length, long count, bool take)
    {
        long size = Math.Min(Math.Abs(count), length);

        if (take == true)
        {
            if (count >= 0)
            {
                return (0, (int)size);
            }

            return (length - (int)size, (int)size);
        }

        if (count >= 0)
        {
            return ((int)size, length - (int)size);
        }

        return (0, length - (int)size);
    }

    /// <summary>CHOOSECOLS and CHOOSEROWS(array, n1, …): the columns (rows) by 1-based number, negative from the end.</summary>
    private static Value Choose(FunctionCall call, bool rows)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false)
        {
            return error;
        }

        int length = array.Columns;

        if (rows == true)
        {
            length = array.Rows;
        }

        List<int> chosen = [];

        for (int index = 1; index < call.Count; index++)
        {
            if (TryIntegers(call, index, out List<long> numbers, out error) == false)
            {
                return error;
            }

            foreach (long number in numbers)
            {
                if (number == 0 || Math.Abs(number) > length)
                {
                    return Value.ValueError;
                }

                if (number > 0)
                {
                    chosen.Add((int)number - 1);
                }
                else
                {
                    chosen.Add(length + (int)number);
                }
            }
        }

        if (rows == true)
        {
            return Value.FromArray(Rows(array, chosen));
        }

        return Value.FromArray(Columns(array, chosen));
    }

    /// <summary>TOCOL and TOROW(array, [ignore], [scan_by_column]): every item in one column (row); ignore 1 skips blanks, 2 errors, 3 both.</summary>
    private static Value ToLine(FunctionCall call, bool column)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false
            || call.TryInteger(1, 0, out long ignore, out error) == false
            || call.TryBool(2, false, out bool byColumn, out error) == false)
        {
            return error;
        }

        if (ignore is < 0 or > 3)
        {
            return Value.ValueError;
        }

        List<Value> items = [];

        foreach (Value item in Scan(array, byColumn))
        {
            if ((ignore is 1 or 3) && item.IsBlank == true)
            {
                continue;
            }

            if ((ignore is 2 or 3) && item.IsError == true)
            {
                continue;
            }

            items.Add(item);
        }

        if (items.Count == 0)
        {
            return Value.Calc;
        }

        return Value.FromArray(Line(items, column));
    }

    /// <summary>WRAPROWS and WRAPCOLS(vector, count, [pad_with]): a row or column cut into rows (columns) of count items.</summary>
    private static Value Wrap(FunctionCall call, bool rows)
    {
        if (call.TryArray(0, out ValueArray vector, out Value error) == false || call.TryInteger(1, out long count, out error) == false)
        {
            return error;
        }

        if (vector.Rows != 1 && vector.Columns != 1)
        {
            return Value.ValueError;
        }

        if (count < 1)
        {
            return Value.Num;
        }

        Value padding = Value.NA;

        if (call.IsMissing(2) == false)
        {
            padding = call.Scalar(2);
        }

        List<Value> items = [.. vector.All()];
        int lines = (int)((items.Count + count - 1) / count);
        int width = (int)Math.Min(count, Math.Max(1, items.Count));
        ValueArray result = new(lines, width);

        if (rows == false)
        {
            result = new ValueArray(width, lines);
        }

        for (int index = 0; index < (long)lines * width; index++)
        {
            Value item = padding;

            if (index < items.Count)
            {
                item = items[index];
            }

            if (rows == true)
            {
                result[index / width, index % width] = item;
            }
            else
            {
                result[index % width, index / width] = item;
            }
        }

        return Value.FromArray(result);
    }

    /// <summary>EXPAND(array, rows, [columns], [pad_with]): the array made larger, the new places filled with pad_with (#N/A).</summary>
    private static Value Expand(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray array, out Value error) == false)
        {
            return error;
        }

        long rows = array.Rows;
        long columns = array.Columns;

        if (call.IsMissing(1) == false && call.TryInteger(1, out rows, out error) == false)
        {
            return error;
        }

        if (call.IsMissing(2) == false && call.TryInteger(2, out columns, out error) == false)
        {
            return error;
        }

        if (rows < array.Rows || columns < array.Columns)
        {
            return Value.ValueError;
        }

        if (rows > CellAddress.MaxRows || columns > CellAddress.MaxColumns)
        {
            return Value.ValueError;
        }

        Value padding = Value.NA;

        if (call.IsMissing(3) == false)
        {
            padding = call.Scalar(3);
        }

        ValueArray result = new((int)rows, (int)columns);
        Fill(result, padding);

        for (int row = 0; row < array.Rows; row++)
        {
            for (int column = 0; column < array.Columns; column++)
            {
                result[row, column] = array[row, column];
            }
        }

        return Value.FromArray(result);
    }

    /// <summary>Whole numbers from one argument, which may be an array of them (SORT's sort_index, CHOOSECOLS).</summary>
    private static bool TryIntegers(FunctionCall call, int index, out List<long> numbers, out Value error)
    {
        numbers = [];
        error = Value.Blank;

        if (call.IsRangeOrArray(index) == false)
        {
            if (call.TryInteger(index, out long single, out error) == false)
            {
                return false;
            }

            numbers.Add(single);

            return true;
        }

        foreach (Value item in call.Values(index))
        {
            Value converted = Coerce.ToNumber(item, call.Conversion);

            if (converted.IsError == true)
            {
                error = converted;

                return false;
            }

            numbers.Add((long)Math.Truncate(converted.Number));
        }

        return true;
    }

    private static IEnumerable<Value> Scan(ValueArray array, bool byColumn)
    {
        if (byColumn == false)
        {
            foreach (Value item in array.All())
            {
                yield return item;
            }

            yield break;
        }

        for (int column = 0; column < array.Columns; column++)
        {
            for (int row = 0; row < array.Rows; row++)
            {
                yield return array[row, column];
            }
        }
    }

    private static ValueArray Line(List<Value> items, bool column)
    {
        ValueArray result = new(1, items.Count);

        if (column == true)
        {
            result = new ValueArray(items.Count, 1);
        }

        for (int index = 0; index < items.Count; index++)
        {
            if (column == true)
            {
                result[index, 0] = items[index];
            }
            else
            {
                result[0, index] = items[index];
            }
        }

        return result;
    }

    private static ValueArray Rows(ValueArray array, List<int> rows)
    {
        ValueArray result = new(rows.Count, array.Columns);

        for (int row = 0; row < rows.Count; row++)
        {
            for (int column = 0; column < array.Columns; column++)
            {
                result[row, column] = array[rows[row], column];
            }
        }

        return result;
    }

    private static ValueArray Columns(ValueArray array, List<int> columns)
    {
        ValueArray result = new(array.Rows, columns.Count);

        for (int row = 0; row < array.Rows; row++)
        {
            for (int column = 0; column < columns.Count; column++)
            {
                result[row, column] = array[row, columns[column]];
            }
        }

        return result;
    }

    private static ValueArray Part(ValueArray array, int firstRow, int rowCount, int firstColumn, int columnCount)
    {
        ValueArray result = new(rowCount, columnCount);

        for (int row = 0; row < rowCount; row++)
        {
            for (int column = 0; column < columnCount; column++)
            {
                result[row, column] = array[firstRow + row, firstColumn + column];
            }
        }

        return result;
    }

    private static void Fill(ValueArray array, Value value)
    {
        for (int row = 0; row < array.Rows; row++)
        {
            for (int column = 0; column < array.Columns; column++)
            {
                array[row, column] = value;
            }
        }
    }
}
