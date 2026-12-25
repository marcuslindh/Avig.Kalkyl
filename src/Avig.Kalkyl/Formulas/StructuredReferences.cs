namespace Avig.Kalkyl.Formulas;

/// <summary>An Excel table (a ListObject) as structured references see it: its range, header and totals rows, and column names.</summary>
internal sealed record TableDefinition(string Name, Worksheet Sheet, CellRange Range, int HeaderRows, int TotalsRows, IReadOnlyList<string> Columns)
{
    /// <summary>What the heading cells of a table of the file said when its columns were last named after them; null for a table without headings and for one added here.</summary>
    public IReadOnlyList<string>? HeadingCells { get; init; }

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

    /// <summary>
    /// The formula with every reference to the table written as the cells it stands for, as Excel
    /// writes them when the table is converted to a range: <c>Data!$B$2:$B$6</c>, with the sheet's
    /// name and absolute, and a row of the table's own (<c>[@Amount]</c>) as <c>Data!$B2</c>, its row
    /// relative. A reference to a column or a part the table does not have becomes #REF!. The
    /// formula is in <paramref name="row"/> and <paramref name="column"/> of <paramref name="sheet"/>.
    /// </summary>
    public static string ToRanges(string formula, TableDefinition table, Worksheet sheet, int row, int column)
    {
        if (formula.Contains(table.Name, StringComparison.OrdinalIgnoreCase) == false && formula.Contains('[', StringComparison.Ordinal) == false)
        {
            return formula;
        }

        if (FormulaLexer.Tokenize(formula).IsSuccess(out List<Token>? tokens) == false)
        {
            return formula;
        }

        System.Text.StringBuilder result = new(formula);
        bool changed = false;

        for (int index = tokens.Count - 1; index >= 0; index--)
        {
            Token token = tokens[index];
            string replacement;

            if (token.Kind == TokenKind.Name && string.Equals(token.Text, table.Name, StringComparison.OrdinalIgnoreCase) == true)
            {
                replacement = Format(table, Areas.Data, null, null, row);
            }
            else if (token.Kind == TokenKind.StructuredReference && TryOwnReference(token.Text, table, sheet, row, column, out string inside) == true)
            {
                replacement = "#REF!";

                if (TryParse(inside, out Areas areas, out string? firstColumn, out string? lastColumn) == true)
                {
                    replacement = Format(table, areas, firstColumn, lastColumn, row);
                }
            }
            else
            {
                continue;
            }

            result.Remove(token.Start, token.Text.Length).Insert(token.Start, replacement);
            changed = true;
        }

        if (changed == false)
        {
            return formula;
        }

        return result.ToString();
    }

    /// <summary>The formula with the references to a table by name (<c>Old[Amount]</c>, <c>Old</c> alone) to another table; the same string when it has none.</summary>
    public static string RenameTable(string formula, string oldName, string newName)
    {
        if (formula.Contains(oldName, StringComparison.OrdinalIgnoreCase) == false || FormulaLexer.Tokenize(formula).IsSuccess(out List<Token>? tokens) == false)
        {
            return formula;
        }

        System.Text.StringBuilder result = new(formula);
        bool changed = false;

        for (int index = tokens.Count - 1; index >= 0; index--)
        {
            Token token = tokens[index];
            bool named = token.Kind == TokenKind.Name && string.Equals(token.Text, oldName, StringComparison.OrdinalIgnoreCase) == true;
            bool structured = token.Kind == TokenKind.StructuredReference && token.Text.StartsWith(oldName + "[", StringComparison.OrdinalIgnoreCase) == true;

            if (named == true || structured == true)
            {
                result.Remove(token.Start, oldName.Length).Insert(token.Start, newName);
                changed = true;
            }
        }

        if (changed == false)
        {
            return formula;
        }

        return result.ToString();
    }

    /// <summary>
    /// The formula with columns of a table renamed (<c>Sales[Amount]</c> to <c>Sales[Net]</c>), as Excel renames them in every
    /// formula when a heading changes; the same string when it refers to none of them. Row and column are the formula's
    /// cell, for references without the table's name, or -1.
    /// </summary>
    public static string RenameColumns(string formula, TableDefinition table, IReadOnlyDictionary<string, string> names, Worksheet sheet, int row, int column)
    {
        if (formula.Contains('[', StringComparison.Ordinal) == false || FormulaLexer.Tokenize(formula).IsSuccess(out List<Token>? tokens) == false)
        {
            return formula;
        }

        System.Text.StringBuilder result = new(formula);
        bool changed = false;

        for (int index = tokens.Count - 1; index >= 0; index--)
        {
            Token token = tokens[index];

            if (token.Kind != TokenKind.StructuredReference || TryOwnReference(token.Text, table, sheet, row, column, out string inside) == false)
            {
                continue;
            }

            string renamed = RenameInside(inside, names);

            if (string.Equals(renamed, inside, StringComparison.Ordinal) == false)
            {
                int start = token.Start + token.Text.IndexOf('[', StringComparison.Ordinal) + 1;
                result.Remove(start, inside.Length).Insert(start, renamed);
                changed = true;
            }
        }

        if (changed == false)
        {
            return formula;
        }

        return result.ToString();
    }

    /// <summary>The inside of the outer brackets with the columns renamed: a name alone, or each name in brackets of its own.</summary>
    private static string RenameInside(string inside, IReadOnlyDictionary<string, string> names)
    {
        if (inside.Contains('[', StringComparison.Ordinal) == false || inside.Replace("'[", string.Empty, StringComparison.Ordinal).Contains('[', StringComparison.Ordinal) == false)
        {
            string at = string.Empty;

            if (inside.StartsWith('@') == true)
            {
                at = "@";
            }

            if (names.TryGetValue(Unescape(inside[at.Length..]), out string? name) == true)
            {
                return at + Internal.TableRegistry.EscapeColumn(name);
            }

            return inside;
        }

        System.Text.StringBuilder result = new();
        int index = 0;

        while (index < inside.Length)
        {
            if (inside[index] != '[')
            {
                result.Append(inside[index]);
                index++;

                continue;
            }

            int end = index + 1;

            while (end < inside.Length && inside[end] != ']')
            {
                if (inside[end] == '\'')
                {
                    end++;
                }

                end++;
            }

            string item = inside[(index + 1)..Math.Min(end, inside.Length)];

            if (names.TryGetValue(Unescape(item), out string? name) == true)
            {
                item = Internal.TableRegistry.EscapeColumn(name);
            }

            result.Append('[').Append(item);

            if (end < inside.Length)
            {
                result.Append(']');
            }

            index = end + 1;
        }

        return result.ToString();
    }

    /// <summary>Whether a structured reference is to the table, by its name or, without one, by being inside it; the inside of its outer brackets.</summary>
    private static bool TryOwnReference(string text, TableDefinition table, Worksheet sheet, int row, int column, out string inside)
    {
        inside = string.Empty;
        int bracket = text.IndexOf('[', StringComparison.Ordinal);

        if (bracket < 0 || text.EndsWith(']') == false)
        {
            return false;
        }

        string name = text[..bracket];
        bool own = string.Equals(name, table.Name, StringComparison.OrdinalIgnoreCase) == true || (name.Length == 0 && ReferenceEquals(sheet, table.Sheet) == true && table.Range.Contains(new CellAddress(row, column)) == true);

        if (own == true)
        {
            inside = text[(bracket + 1)..^1];
        }

        return own;
    }

    /// <summary>The cells of the parts and columns of the table in A1 notation, or #REF!.</summary>
    private static string Format(TableDefinition table, Areas areas, string? firstColumn, string? lastColumn, int row)
    {
        if (TryBounds(table, areas, firstColumn, lastColumn, row, out int top, out int left, out int bottom, out int right) == false)
        {
            return "#REF!";
        }

        bool thisRow = areas.HasFlag(Areas.ThisRow);
        string Cell(int cellRow, int cellColumn)
        {
            string rowText = (cellRow + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);

            if (thisRow == false)
            {
                rowText = "$" + rowText;
            }

            return "$" + CellAddress.ColumnName(cellColumn) + rowText;
        }

        string cells = Cell(top, left);

        if (top != bottom || left != right)
        {
            cells += ":" + Cell(bottom, right);
        }

        return FormulaLexer.QuoteSheet(table.Sheet.Name) + "!" + cells;
    }

    /// <summary>The rows and columns of the parts and columns of a table; false when it has no such part or column.</summary>
    private static bool TryBounds(TableDefinition table, Areas areas, string? firstColumn, string? lastColumn, int row, out int top, out int first, out int bottom, out int last)
    {
        if (areas == Areas.None)
        {
            areas = Areas.Data;
        }

        first = table.Range.First.Column;
        last = table.Range.Last.Column;
        top = int.MaxValue;
        bottom = int.MinValue;

        if (firstColumn is not null)
        {
            int start = IndexOf(table, firstColumn);
            int end = IndexOf(table, lastColumn!);

            if (start < 0 || end < 0)
            {
                return false;
            }

            first = table.Range.First.Column + Math.Min(start, end);
            last = table.Range.First.Column + Math.Max(start, end);
        }

        if (areas.HasFlag(Areas.ThisRow) == true)
        {
            top = row;
            bottom = row;

            return row >= table.FirstDataRow && row <= table.LastDataRow;
        }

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

        return top <= bottom;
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
