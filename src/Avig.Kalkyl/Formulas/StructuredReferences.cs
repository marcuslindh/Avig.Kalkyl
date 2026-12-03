namespace Avig.Kalkyl.Formulas;

/// <summary>An Excel table (a ListObject) as structured references see it: its range, header and totals rows, and column names.</summary>
internal sealed record TableDefinition(string Name, Worksheet Sheet, CellRange Range, int HeaderRows, int TotalsRows, IReadOnlyList<string> Columns)
{
    public int FirstDataRow => Range.First.Row + HeaderRows;

    public int LastDataRow => Range.Last.Row - TotalsRows;
}

/// <summary>
/// Structured references to Excel tables: <c>Sales[Amount]</c>, <c>Sales[[#Headers],[Amount]]</c>,
/// <c>Sales[[#This Row],[Amount]]</c> (shown as <c>[@Amount]</c>), <c>Sales[[Jan]:[Mar]]</c>,
/// <c>Sales[#All]</c> and <c>Sales</c> alone. A file always has the table name in front; without
/// it (<c>[@Amount]</c>, as typed into a table) the table is the one the formula's cell is in.
/// Each becomes an ordinary reference to the cells.
/// </summary>
internal static class StructuredReferences
{
    [Flags]
    private enum Areas
    {
        None = 0,
        Headers = 1,
        Data = 2,
        Totals = 4,
        ThisRow = 8,
    }

    /// <summary>The cells a structured reference stands for, or #REF! when the table or a column does not exist.</summary>
    public static Value Resolve(string text, EvaluationContext context, IReadOnlyDictionary<string, TableDefinition> tables)
    {
        int bracket = text.IndexOf('[', StringComparison.Ordinal);

        if (bracket < 0)
        {
            return Value.Ref;
        }

        string tableName = text[..bracket];
        TableDefinition? table;

        if (tableName.Length == 0)
        {
            table = tables.Values.FirstOrDefault(candidate => ReferenceEquals(candidate.Sheet, context.Sheet) && candidate.Range.Contains(new CellAddress(context.Row, context.Column)) == true);
        }
        else
        {
            tables.TryGetValue(tableName, out table);
        }

        if (table is null || text.EndsWith(']') == false)
        {
            return Value.Ref;
        }

        if (TryParse(text[(bracket + 1)..^1], out Areas areas, out string? firstColumn, out string? lastColumn) == false)
        {
            return Value.Ref;
        }

        return Range(table, areas, firstColumn, lastColumn, context);
    }

    /// <summary>A table name written alone: its data, every column.</summary>
    public static Value Whole(TableDefinition table)
    {
        if (table.LastDataRow < table.FirstDataRow)
        {
            return Value.Ref;
        }

        return Value.FromReference(new RangeReference(table.Sheet, table.FirstDataRow, table.Range.First.Column, table.LastDataRow, table.Range.Last.Column));
    }

    /// <summary>
    /// The inside of the outer brackets: a column (<c>Amount</c>, <c>@Amount</c>), a special item
    /// (<c>#Data</c>), nothing (the data), or a list of bracketed items such as
    /// <c>[#Headers],[#Data],[Jan]:[Mar]</c>.
    /// </summary>
    private static bool TryParse(string inside, out Areas areas, out string? firstColumn, out string? lastColumn)
    {
        areas = Areas.None;
        firstColumn = null;
        lastColumn = null;
        string trimmed = inside.Trim();

        if (trimmed.StartsWith('[') == false)
        {
            if (trimmed.StartsWith('@') == true)
            {
                areas = Areas.ThisRow;
                trimmed = trimmed[1..].Trim();

                if (trimmed.StartsWith('[') == true && trimmed.EndsWith(']') == true)
                {
                    trimmed = trimmed[1..^1];
                }
            }

            if (trimmed.Length == 0)
            {
                return true;
            }

            if (trimmed.StartsWith('#') == true && areas == Areas.None)
            {
                return TrySpecial(trimmed, ref areas);
            }

            firstColumn = Unescape(trimmed);
            lastColumn = firstColumn;

            return true;
        }

        foreach (string item in Items(trimmed))
        {
            List<string> parts = [.. ColumnSpan(item)];

            if (parts.Count == 1 && parts[0].StartsWith('#') == true)
            {
                if (TrySpecial(parts[0], ref areas) == false)
                {
                    return false;
                }

                continue;
            }

            if (parts.Count == 0 || parts.Count > 2 || firstColumn is not null)
            {
                return false;
            }

            firstColumn = Unescape(parts[0]);
            lastColumn = Unescape(parts[^1]);
        }

        return true;
    }

    private static bool TrySpecial(string item, ref Areas areas)
    {
        switch (item.Trim().ToUpperInvariant())
        {
            case "#ALL":
                areas |= Areas.Headers | Areas.Data | Areas.Totals;

                return true;

            case "#DATA":
                areas |= Areas.Data;

                return true;

            case "#HEADERS":
                areas |= Areas.Headers;

                return true;

            case "#TOTALS":
                areas |= Areas.Totals;

                return true;

            case "#THIS ROW":
                areas |= Areas.ThisRow;

                return true;

            default:
                return false;
        }
    }

    /// <summary>The bracketed items of a list, [a],[b]:[c], split at the commas between them; ' escapes a bracket.</summary>
    private static IEnumerable<string> Items(string list)
    {
        int depth = 0;
        int start = 0;

        for (int index = 0; index < list.Length; index++)
        {
            char current = list[index];

            if (current == '\'' && index + 1 < list.Length)
            {
                index++;

                continue;
            }

            if (current == '[')
            {
                depth++;
            }
            else if (current == ']')
            {
                depth--;
            }
            else if (current == ',' && depth == 0)
            {
                yield return list[start..index].Trim();

                start = index + 1;
            }
        }

        yield return list[start..].Trim();
    }

    /// <summary>The names in one item: [Jan] gives Jan, [Jan]:[Mar] gives Jan and Mar.</summary>
    private static IEnumerable<string> ColumnSpan(string item)
    {
        int index = 0;

        while (index < item.Length)
        {
            if (item[index] != '[')
            {
                index++;

                continue;
            }

            int end = index + 1;

            while (end < item.Length && item[end] != ']')
            {
                if (item[end] == '\'')
                {
                    end++;
                }

                end++;
            }

            yield return item[(index + 1)..Math.Min(end, item.Length)];

            index = end + 1;
        }
    }

    /// <summary>A column name as written in a structured reference: ' in front of [ ] # and ' itself.</summary>
    private static string Unescape(string name)
    {
        System.Text.StringBuilder plain = new();

        for (int index = 0; index < name.Length; index++)
        {
            if (name[index] == '\'' && index + 1 < name.Length)
            {
                index++;
            }

            plain.Append(name[index]);
        }

        return plain.ToString().Trim();
    }

    private static Value Range(TableDefinition table, Areas areas, string? firstColumn, string? lastColumn, EvaluationContext context)
    {
        if (areas == Areas.None)
        {
            areas = Areas.Data;
        }

        int first = table.Range.First.Column;
        int last = table.Range.Last.Column;

        if (firstColumn is not null)
        {
            int start = IndexOf(table, firstColumn);
            int end = IndexOf(table, lastColumn!);

            if (start < 0 || end < 0)
            {
                return Value.Ref;
            }

            first = table.Range.First.Column + Math.Min(start, end);
            last = table.Range.First.Column + Math.Max(start, end);
        }

        int top;
        int bottom;

        if (areas.HasFlag(Areas.ThisRow) == true)
        {
            // The row of the formula, inside the table's data; elsewhere there is no such row.
            if (ReferenceEquals(context.Sheet, table.Sheet) == false || context.Row < table.FirstDataRow || context.Row > table.LastDataRow)
            {
                return Value.ValueError;
            }

            top = context.Row;
            bottom = context.Row;
        }
        else
        {
            top = int.MaxValue;
            bottom = int.MinValue;

            if (areas.HasFlag(Areas.Headers) == true && table.HeaderRows > 0)
            {
                top = Math.Min(top, table.Range.First.Row);
                bottom = Math.Max(bottom, table.Range.First.Row);
            }

            if (areas.HasFlag(Areas.Data) == true && table.LastDataRow >= table.FirstDataRow)
            {
                top = Math.Min(top, table.FirstDataRow);
                bottom = Math.Max(bottom, table.LastDataRow);
            }

            if (areas.HasFlag(Areas.Totals) == true && table.TotalsRows > 0)
            {
                top = Math.Min(top, table.Range.Last.Row);
                bottom = Math.Max(bottom, table.Range.Last.Row);
            }

            // A table without a totals row has no #Totals, and one without headers no #Headers.
            if (top > bottom)
            {
                return Value.Ref;
            }
        }

        return Value.FromReference(new RangeReference(table.Sheet, top, first, bottom, last));
    }

    private static int IndexOf(TableDefinition table, string column)
    {
        for (int index = 0; index < table.Columns.Count; index++)
        {
            if (string.Equals(table.Columns[index], column, StringComparison.OrdinalIgnoreCase) == true)
            {
                return index;
            }
        }

        return -1;
    }
}
