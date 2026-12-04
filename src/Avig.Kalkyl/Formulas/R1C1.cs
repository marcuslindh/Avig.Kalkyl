using System.Globalization;

namespace Avig.Kalkyl.Formulas;

/// <summary>
/// References in R1C1 style, for INDIRECT(text, FALSE): <c>R2C3</c>, <c>R[-1]C</c>,
/// <c>R1C1:R4C2</c>, <c>R2</c>, <c>C[1]:C[3]</c>, with a sheet in front as in A1 style
/// (<c>'Q1 2026'!R1C1</c>). Each becomes the same reference in A1 style, absolute, so that the
/// ordinary parser reads it. A relative part (in brackets) counts from the formula's own cell.
/// </summary>
internal static class R1C1
{
    private enum Kind
    {
        Cell,
        Row,
        Column,
    }

    /// <summary>The reference in A1 style, or false when the text is not an R1C1 reference or leaves the sheet.</summary>
    public static bool TryConvert(string text, int baseRow, int baseColumn, out string a1)
    {
        a1 = string.Empty;
        string prefix = string.Empty;
        int bang = text.LastIndexOf('!');

        if (bang >= 0)
        {
            prefix = text[..(bang + 1)];
            text = text[(bang + 1)..];
        }

        string[] parts = text.Split(':');

        if (parts.Length is < 1 or > 2)
        {
            return false;
        }

        List<(Kind Kind, int Row, int Column)> ends = [];

        foreach (string part in parts)
        {
            if (TryPart(part, baseRow, baseColumn, out Kind kind, out int row, out int column) == false)
            {
                return false;
            }

            ends.Add((kind, row, column));
        }

        // R1C1:C2 is R1C1:R1C2 in Excel: a column after a cell takes the cell's row.
        if (ends.Count == 2 && ends[0].Kind == Kind.Cell && ends[1].Kind == Kind.Column)
        {
            ends[1] = (Kind.Cell, ends[0].Row, ends[1].Column);
        }

        if (ends.Count == 2 && ends[0].Kind != ends[1].Kind)
        {
            return false;
        }

        List<string> written = [];

        foreach ((Kind kind, int row, int column) in ends)
        {
            written.Add(kind switch
            {
                Kind.Row => "$" + (row + 1).ToString(CultureInfo.InvariantCulture),
                Kind.Column => "$" + CellAddress.ColumnName(column),
                _ => "$" + CellAddress.ColumnName(column) + "$" + (row + 1).ToString(CultureInfo.InvariantCulture),
            });
        }

        // A whole row or column needs both ends in A1 style: R2 is 2:2.
        if (ends.Count == 1 && ends[0].Kind != Kind.Cell)
        {
            written.Add(written[0]);
        }

        a1 = prefix + string.Join(":", written);

        return true;
    }

    /// <summary>One end: R and C parts, each a number (absolute), a number in brackets (relative) or nothing (the formula's own row or column).</summary>
    private static bool TryPart(string part, int baseRow, int baseColumn, out Kind kind, out int row, out int column)
    {
        kind = Kind.Cell;
        row = baseRow;
        column = baseColumn;
        int position = 0;
        bool hasRow = false;
        bool hasColumn = false;

        if (position < part.Length && (part[position] is 'R' or 'r'))
        {
            position++;

            if (TryNumber(part, ref position, baseRow, CellAddress.MaxRows, out row) == false)
            {
                return false;
            }

            hasRow = true;
        }

        if (position < part.Length && (part[position] is 'C' or 'c'))
        {
            position++;

            if (TryNumber(part, ref position, baseColumn, CellAddress.MaxColumns, out column) == false)
            {
                return false;
            }

            hasColumn = true;
        }

        if (position != part.Length || (hasRow == false && hasColumn == false))
        {
            return false;
        }

        if (hasRow == false)
        {
            kind = Kind.Column;
        }
        else if (hasColumn == false)
        {
            kind = Kind.Row;
        }

        return true;
    }

    /// <summary>What follows R or C: 5 (the fifth), [−2] (two before the base), or nothing (the base).</summary>
    private static bool TryNumber(string part, ref int position, int baseIndex, int count, out int index)
    {
        index = baseIndex;

        if (position < part.Length && part[position] == '[')
        {
            int close = part.IndexOf(']', position);

            if (close < 0 || int.TryParse(part.AsSpan(position + 1, close - position - 1), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int offset) == false)
            {
                return false;
            }

            // A relative part that leaves the sheet comes in from the other side, as in Excel:
            // R[-20]C from row 10 is row 1048566.
            position = close + 1;
            long moved = ((long)baseIndex + offset) % count;

            if (moved < 0)
            {
                moved += count;
            }

            index = (int)moved;

            return true;
        }

        int start = position;

        while (position < part.Length && char.IsAsciiDigit(part[position]) == true)
        {
            position++;
        }

        if (position == start)
        {
            return true;
        }

        if (int.TryParse(part.AsSpan(start, position - start), NumberStyles.None, CultureInfo.InvariantCulture, out int number) == false || number < 1 || number > count)
        {
            return false;
        }

        index = number - 1;

        return true;
    }
}
