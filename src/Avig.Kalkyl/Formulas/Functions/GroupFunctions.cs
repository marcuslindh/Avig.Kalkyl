namespace Avig.Kalkyl.Formulas.Functions;

/// <summary>
/// GROUPBY and PIVOTBY: values grouped by the keys in one or more columns (and, for PIVOTBY, by
/// the keys of other columns across), each group passed to a function such as SUM or a LAMBDA.
/// The layout follows Excel 365: groups sorted by their keys, totals at the bottom (or the top
/// with a negative depth), subtotals after each group when the depth is 2 or more. Excel writes
/// the labels in its own language; these are the English ones.
/// </summary>
internal static class GroupFunctions
{
    private const string TotalLabel = "Total";

    private const string GrandTotalLabel = "Grand Total";

    public static void Register(FunctionTable table)
    {
        table.Add("GROUPBY", 3, 8, GroupBy);
        table.Add("PIVOTBY", 4, 11, PivotBy);
    }

    /// <summary>
    /// GROUPBY(row_fields, values, function, [field_headers], [total_depth], [sort_order],
    /// [filter_array], [field_relationship]).
    /// </summary>
    private static Value GroupBy(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray fields, out Value error) == false
            || call.TryArray(1, out ValueArray values, out error) == false
            || call.TryFunction(2, out LambdaValue function, out error) == false
            || call.TryInteger(4, 1, out long totalDepth, out error) == false
            || call.TryInteger(7, 0, out long relationship, out error) == false)
        {
            return error;
        }

        if (TryHeaders(call, 3, values, out bool hasHeaders, out long headerMode, out error) == false
            || TryRows(call, 6, fields, values, hasHeaders, out List<int> rows, out error) == false)
        {
            return error;
        }

        int depth = (int)Math.Abs(totalDepth);

        if (fields.Rows != values.Rows || relationship is not (0 or 1) || depth > Math.Max(1, fields.Columns) || (depth >= 2 && relationship == 1))
        {
            return Value.ValueError;
        }

        List<long> sortOrder = [];

        if (call.IsMissing(5) == false && TryIntegers(call, 5, out sortOrder, out error) == false)
        {
            return error;
        }

        if (sortOrder.Any(order => order == 0 || Math.Abs(order) > fields.Columns + values.Columns) == true)
        {
            return Value.ValueError;
        }

        List<Value[]> output = [];

        if (headerMode is 2 or 3)
        {
            Value[] header = new Value[fields.Columns + values.Columns];

            for (int column = 0; column < fields.Columns; column++)
            {
                header[column] = HeaderOf(fields, column, headerMode, "Row Field ");
            }

            for (int column = 0; column < values.Columns; column++)
            {
                header[fields.Columns + column] = HeaderOf(values, column, headerMode, "Value ");
            }

            output.Add(header);
        }

        Grouping grouping = new(call, function, fields, values, rows) { Table = relationship == 1 };

        List<Value[]> body = grouping.Rows(depth, totalDepth < 0, sortOrder);

        output.AddRange(body);

        return Value.FromArray(ToArray(output, fields.Columns + values.Columns));
    }

    /// <summary>
    /// PIVOTBY(row_fields, col_fields, values, function, [field_headers], [row_total_depth],
    /// [row_sort_order], [col_total_depth], [col_sort_order], [filter_array], [relative_to]).
    /// </summary>
    private static Value PivotBy(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray rowFields, out Value error) == false
            || call.TryArray(1, out ValueArray columnFields, out error) == false
            || call.TryArray(2, out ValueArray values, out error) == false
            || call.TryFunction(3, out LambdaValue function, out error) == false
            || call.TryInteger(5, 1, out long rowDepth, out error) == false
            || call.TryInteger(7, 1, out long columnDepth, out error) == false)
        {
            return error;
        }

        if (rowFields.Rows != values.Rows || columnFields.Rows != values.Rows)
        {
            return Value.ValueError;
        }

        if (TryHeaders(call, 4, values, out bool hasHeaders, out long headerMode, out error) == false
            || TryRows(call, 9, rowFields, values, hasHeaders, out List<int> rows, out error) == false)
        {
            return error;
        }

        if (Math.Abs(rowDepth) > Math.Max(1, rowFields.Columns) || Math.Abs(columnDepth) > Math.Max(1, columnFields.Columns))
        {
            return Value.ValueError;
        }

        List<long> rowSort = [];
        List<long> columnSort = [];

        if ((call.IsMissing(6) == false && TryIntegers(call, 6, out rowSort, out error) == false)
            || (call.IsMissing(8) == false && TryIntegers(call, 8, out columnSort, out error) == false))
        {
            return error;
        }

        // The keys across, in order: each distinct combination of the column fields.
        List<GroupKey> columnKeys = [];
        Dictionary<string, int> columnIndex = new(StringComparer.Ordinal);

        foreach (int row in rows)
        {
            GroupKey key = GroupKey.Of(columnFields, row, columnFields.Columns);

            if (columnIndex.ContainsKey(key.Text) == false)
            {
                columnIndex[key.Text] = columnKeys.Count;
                columnKeys.Add(key);
            }
        }

        int columnDirection = 1;

        if (columnSort.Count > 0 && columnSort[0] < 0)
        {
            columnDirection = -1;
        }

        columnKeys.Sort((left, right) => columnDirection * left.CompareTo(right));

        int valueCount = values.Columns;
        int width = rowFields.Columns + ((columnKeys.Count + Math.Sign(Math.Abs(columnDepth))) * valueCount);
        List<Value[]> output = [];
        int columnOffset = rowFields.Columns;

        if (columnDepth < 0)
        {
            columnOffset += valueCount;
        }

        // The header rows: the field names over the keys (only when headers are shown), the keys,
        // and the names of the row fields and the values (only when headers are shown).
        if (headerMode is 2 or 3)
        {
            for (int level = 0; level < columnFields.Columns; level++)
            {
                Value[] names = Blanks(width);
                names[columnOffset] = HeaderOf(columnFields, level, headerMode, "Col Field ");
                output.Add(names);
            }
        }

        for (int level = 0; level < columnFields.Columns; level++)
        {
            Value[] keyRow = Blanks(width);

            for (int index = 0; index < columnKeys.Count; index++)
            {
                for (int value = 0; value < valueCount; value++)
                {
                    keyRow[columnOffset + (index * valueCount) + value] = columnKeys[index].Values[level];
                }
            }

            if (columnDepth != 0 && level == 0)
            {
                int totalOffset = rowFields.Columns + (columnKeys.Count * valueCount);

                if (columnDepth < 0)
                {
                    totalOffset = rowFields.Columns;
                }

                for (int value = 0; value < valueCount; value++)
                {
                    keyRow[totalOffset + value] = Value.FromText(TotalLabel);
                }
            }

            output.Add(keyRow);
        }

        if (headerMode is 2 or 3)
        {
            Value[] names = Blanks(width);

            for (int column = 0; column < rowFields.Columns; column++)
            {
                names[column] = HeaderOf(rowFields, column, headerMode, "Row Field ");
            }

            for (int column = rowFields.Columns; column < width; column++)
            {
                names[column] = HeaderOf(values, (column - rowFields.Columns) % valueCount, headerMode, "Value ");
            }

            output.Add(names);
        }

        Grouping grouping = new(call, function, rowFields, values, rows);

        foreach (GroupRow groupRow in grouping.Groups((int)Math.Abs(rowDepth), rowDepth < 0, rowSort))
        {
            Value[] line = Blanks(width);

            for (int column = 0; column < rowFields.Columns; column++)
            {
                line[column] = groupRow.Labels[column];
            }

            for (int index = 0; index < columnKeys.Count; index++)
            {
                List<int> cell = [.. groupRow.Rows.Where(row => string.Equals(GroupKey.Of(columnFields, row, columnFields.Columns).Text, columnKeys[index].Text, StringComparison.Ordinal) == true)];

                for (int value = 0; value < valueCount; value++)
                {
                    if (cell.Count > 0)
                    {
                        line[columnOffset + (index * valueCount) + value] = grouping.Aggregate(cell, value);
                    }
                }
            }

            // Excel leaves the total column empty when there is more than one value column.
            if (columnDepth != 0 && valueCount == 1)
            {
                int totalOffset = rowFields.Columns + (columnKeys.Count * valueCount);

                if (columnDepth < 0)
                {
                    totalOffset = rowFields.Columns;
                }

                line[totalOffset] = grouping.Aggregate(groupRow.Rows, 0);
            }

            output.Add(line);
        }

        return Value.FromArray(ToArray(output, width));
    }

    /// <summary>
    /// Whether the first row is headers: field_headers 1 and 3 say yes, 0 and 2 no; left out,
    /// Excel takes a first row of text above numbers as headers.
    /// </summary>
    private static bool TryHeaders(FunctionCall call, int index, ValueArray values, out bool hasHeaders, out long mode, out Value error)
    {
        hasHeaders = false;
        mode = -1;
        error = Value.Blank;

        if (call.IsMissing(index) == false)
        {
            if (call.TryInteger(index, out mode, out error) == false)
            {
                return false;
            }

            if (mode is < 0 or > 3)
            {
                error = Value.ValueError;

                return false;
            }

            hasHeaders = mode is 1 or 3;

            return true;
        }

        hasHeaders = values.Rows >= 2 && values[0, 0].Kind == ValueKind.Text && values[1, 0].Kind != ValueKind.Text;

        return true;
    }

    /// <summary>The rows that take part: below the headers, and where filter_array is TRUE.</summary>
    private static bool TryRows(FunctionCall call, int filterIndex, ValueArray fields, ValueArray values, bool hasHeaders, out List<int> rows, out Value error)
    {
        rows = [];
        error = Value.Blank;
        int first = 0;

        if (hasHeaders == true)
        {
            first = 1;
        }

        ValueArray? filter = null;

        if (call.IsMissing(filterIndex) == false)
        {
            if (call.TryArray(filterIndex, out ValueArray given, out error) == false)
            {
                return false;
            }

            if (given.Rows != values.Rows || given.Columns != 1)
            {
                error = Value.ValueError;

                return false;
            }

            filter = given;
        }

        for (int row = first; row < Math.Min(fields.Rows, values.Rows); row++)
        {
            if (filter is not null)
            {
                Value flag = Coerce.ToBool(filter[row, 0]);

                if (flag.IsError == true)
                {
                    error = flag;

                    return false;
                }

                if (flag.Bool == false)
                {
                    continue;
                }
            }

            rows.Add(row);
        }

        if (rows.Count == 0)
        {
            error = Value.ValueError;

            return false;
        }

        return true;
    }

    private static Value HeaderOf(ValueArray array, int column, long mode, string generated)
    {
        if (mode == 3)
        {
            return array[0, column];
        }

        return Value.FromText(generated + (column + 1).ToString(System.Globalization.CultureInfo.InvariantCulture));
    }

    private static bool TryIntegers(FunctionCall call, int index, out List<long> numbers, out Value error)
    {
        numbers = [];
        error = Value.Blank;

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

    /// <summary>A row of empty text: Excel fills the gaps of GROUPBY and PIVOTBY with "", not with blanks.</summary>
    private static Value[] Blanks(int width)
    {
        Value[] row = new Value[width];
        Array.Fill(row, Value.FromText(string.Empty));

        return row;
    }

    private static ValueArray ToArray(List<Value[]> rows, int width)
    {
        ValueArray result = new(rows.Count, width);

        for (int row = 0; row < rows.Count; row++)
        {
            for (int column = 0; column < width; column++)
            {
                result[row, column] = rows[row][column];
            }
        }

        return result;
    }

    /// <summary>The key of a row: the values of its first <c>levels</c> fields, compared without case.</summary>
    private sealed class GroupKey : IComparable<GroupKey>
    {
        private GroupKey(Value[] values, string text)
        {
            Values = values;
            Text = text;
        }

        public Value[] Values { get; }

        public string Text { get; }

        public static GroupKey Of(ValueArray fields, int row, int levels)
        {
            Value[] values = new Value[levels];
            System.Text.StringBuilder text = new();

            for (int level = 0; level < levels; level++)
            {
                Value value = fields[row, level];
                values[level] = value;
                text.Append((int)value.Kind).Append(':');

                if (value.Kind == ValueKind.Text)
                {
                    text.Append(value.Text!.ToUpperInvariant());
                }
                else if (value.Kind == ValueKind.Error)
                {
                    text.Append(value.Text);
                }
                else
                {
                    text.Append(value.Number.ToString("R", System.Globalization.CultureInfo.InvariantCulture));
                }

                text.Append('\u0001');
            }

            return new GroupKey(values, text.ToString());
        }

        public int CompareTo(GroupKey? other)
        {
            for (int level = 0; level < Values.Length; level++)
            {
                int compared = ArrayFunctions.CompareForSort(Values[level], other!.Values[level], 1);

                if (compared != 0)
                {
                    return compared;
                }
            }

            return 0;
        }
    }

    /// <summary>One line of the grouped rows: the labels in the key columns and the data rows it covers.</summary>
    private sealed record GroupRow(Value[] Labels, List<int> Rows, bool IsTotal);

    /// <summary>The groups of the rows by their keys, with subtotals and a total, sorted as asked.</summary>
    private sealed class Grouping(FunctionCall call, LambdaValue function, ValueArray fields, ValueArray values, List<int> rows)
    {
        /// <summary>The value of the function for some rows of one value column.</summary>
        public Value Aggregate(List<int> selected, int valueColumn)
        {
            ValueArray column = new(selected.Count, 1);

            for (int index = 0; index < selected.Count; index++)
            {
                column[index, 0] = values[selected[index], valueColumn];
            }

            Value result = call.Invoke(function, Value.FromArray(column));

            if (result.Kind == ValueKind.Array)
            {
                if (result.Array!.Rows == 1 && result.Array.Columns == 1)
                {
                    return result.Array[0, 0];
                }

                return Value.Calc;
            }

            if (result.Kind == ValueKind.Reference)
            {
                return call.Evaluator.Dereference(result, call.Context);
            }

            return result;
        }

        /// <summary>The GROUPBY rows: keys, then the function of each value column.</summary>
        public List<Value[]> Rows(int depth, bool totalsFirst, List<long> sortOrder)
        {
            List<Value[]> output = [];

            foreach (GroupRow group in Groups(depth, totalsFirst, sortOrder))
            {
                Value[] line = new Value[fields.Columns + values.Columns];

                for (int column = 0; column < fields.Columns; column++)
                {
                    line[column] = group.Labels[column];
                }

                for (int column = 0; column < values.Columns; column++)
                {
                    line[fields.Columns + column] = Aggregate(group.Rows, column);
                }

                output.Add(line);
            }

            return output;
        }

        /// <summary>
        /// The groups in order: the leaves sorted by their keys (or by sort_order), a subtotal for
        /// each group of the first levels up to <paramref name="depth"/> - 1, and the total.
        /// </summary>
        public List<GroupRow> Groups(int depth, bool totalsFirst, List<long> sortOrder)
        {
            int levels = fields.Columns;
            List<(GroupKey Key, List<int> Rows)> leaves = [];
            Dictionary<string, int> index = new(StringComparer.Ordinal);

            foreach (int row in rows)
            {
                GroupKey key = GroupKey.Of(fields, row, levels);

                if (index.TryGetValue(key.Text, out int position) == false)
                {
                    position = leaves.Count;
                    index[key.Text] = position;
                    leaves.Add((key, []));
                }

                leaves[position].Rows.Add(row);
            }

            Dictionary<string, Value> sortValues = [];
            Dictionary<string, List<int>> groupRows = new(StringComparer.Ordinal);

            foreach ((GroupKey key, List<int> leafRows) in leaves)
            {
                for (int level = 1; level <= levels; level++)
                {
                    string prefix = Prefix(key, level);

                    if (groupRows.TryGetValue(prefix, out List<int>? members) == false)
                    {
                        members = [];
                        groupRows[prefix] = members;
                    }

                    members.AddRange(leafRows);
                }
            }

            leaves.Sort((left, right) => CompareLeaves(left.Key, right.Key, sortOrder, levels, groupRows, sortValues));

            List<GroupRow> output = [];

            if (depth >= 1 && totalsFirst == true)
            {
                output.Add(Total(depth));
            }

            Emit(leaves, 0, depth, totalsFirst, output);

            if (depth >= 1 && totalsFirst == false)
            {
                output.Add(Total(depth));
            }

            return output;
        }

        /// <summary>
        /// The order of two leaves. Without a sort order the keys sort ascending, level by level.
        /// In a hierarchy (field_relationship 0) the leaves are compared at the first level where
        /// they differ, as groups: a value column in the sort order compares the function of the
        /// two whole groups there, so the groups sort by their totals and the leaves inside them.
        /// As a table (1) every leaf is compared on its own.
        /// </summary>
        private int CompareLeaves(GroupKey left, GroupKey right, List<long> sortOrder, int levels, Dictionary<string, List<int>> groupRows, Dictionary<string, Value> cache)
        {
            if (sortOrder.Count == 0)
            {
                return left.CompareTo(right);
            }

            int firstLevel = 0;
            int lastLevel = levels - 1;

            if (Table == true)
            {
                firstLevel = levels - 1;
            }

            for (int level = firstLevel; level <= lastLevel; level++)
            {
                string leftGroup = Prefix(left, level + 1);
                string rightGroup = Prefix(right, level + 1);

                if (string.Equals(leftGroup, rightGroup, StringComparison.Ordinal) == true)
                {
                    continue;
                }

                foreach (long order in sortOrder)
                {
                    int column = (int)Math.Abs(order) - 1;
                    int direction = Math.Sign(order);
                    int compared = 0;

                    if (column < levels && (column == level || Table == true))
                    {
                        compared = ArrayFunctions.CompareForSort(left.Values[column], right.Values[column], direction);
                    }
                    else if (column >= levels)
                    {
                        compared = ArrayFunctions.CompareForSort(GroupValue(leftGroup, column - levels, groupRows, cache), GroupValue(rightGroup, column - levels, groupRows, cache), direction);
                    }

                    if (compared != 0)
                    {
                        return compared;
                    }
                }

                return ArrayFunctions.CompareForSort(left.Values[level], right.Values[level], 1);
            }

            return 0;
        }

        private Value GroupValue(string group, int valueColumn, Dictionary<string, List<int>> groupRows, Dictionary<string, Value> cache)
        {
            string key = group + "#" + valueColumn.ToString(System.Globalization.CultureInfo.InvariantCulture);

            if (cache.TryGetValue(key, out Value value) == false)
            {
                value = Aggregate(groupRows[group], valueColumn);
                cache[key] = value;
            }

            return value;
        }

        /// <summary>Whether the fields are a table (field_relationship 1) rather than a hierarchy.</summary>
        public bool Table { get; init; }

        /// <summary>The leaves under one level, with a subtotal for each group at the levels that have them.</summary>
        private void Emit(List<(GroupKey Key, List<int> Rows)> leaves, int level, int depth, bool totalsFirst, List<GroupRow> output)
        {
            // Subtotals are for the levels above the last one, as deep as total_depth - 1 reaches.
            if (level >= fields.Columns - 1 || level >= depth - 1)
            {
                foreach ((GroupKey key, List<int> leafRows) in leaves)
                {
                    output.Add(new GroupRow(key.Values, leafRows, false));
                }

                return;
            }

            // The groups at this level, in the order their first leaf has.
            List<(string Text, List<(GroupKey Key, List<int> Rows)> Members)> groups = [];
            Dictionary<string, int> positions = new(StringComparer.Ordinal);

            foreach ((GroupKey Key, List<int> Rows) leaf in leaves)
            {
                string prefix = Prefix(leaf.Key, level + 1);

                if (positions.TryGetValue(prefix, out int position) == false)
                {
                    position = groups.Count;
                    positions[prefix] = position;
                    groups.Add((prefix, []));
                }

                groups[position].Members.Add(leaf);
            }

            foreach ((_, List<(GroupKey Key, List<int> Rows)> members) in groups)
            {
                GroupRow subtotal = Subtotal(members, level);

                if (totalsFirst == true)
                {
                    output.Add(subtotal);
                }

                Emit(members, level + 1, depth, totalsFirst, output);

                if (totalsFirst == false)
                {
                    output.Add(subtotal);
                }
            }
        }

        private static string Prefix(GroupKey key, int levels)
        {
            string[] parts = key.Text.Split('\u0001');

            return string.Join('\u0001', parts.Take(levels));
        }

        private GroupRow Subtotal(List<(GroupKey Key, List<int> Rows)> members, int level)
        {
            Value[] labels = new Value[fields.Columns];

            Array.Fill(labels, Value.FromText(string.Empty));

            for (int column = 0; column <= level; column++)
            {
                labels[column] = members[0].Key.Values[column];
            }

            return new GroupRow(labels, [.. members.SelectMany(member => member.Rows)], true);
        }

        private GroupRow Total(int depth)
        {
            Value[] labels = new Value[fields.Columns];
            Array.Fill(labels, Value.FromText(string.Empty));
            string label = TotalLabel;

            if (depth >= 2)
            {
                label = GrandTotalLabel;
            }

            labels[0] = Value.FromText(label);

            return new GroupRow(labels, rows, true);
        }
    }
}
