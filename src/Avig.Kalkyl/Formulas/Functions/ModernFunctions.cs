namespace Avig.Kalkyl.Formulas.Functions;

/// <summary>
/// Functions of Excel 365 from 2024 and later: TRIMRANGE (and the trim references A1:.A100 the
/// parser turns into it), PERCENTOF and IMAGE.
/// </summary>
internal static class ModernFunctions
{
    public static void Register(FunctionTable table)
    {
        table.Add("TRIMRANGE", 1, 3, TrimRange);
        table.Add("PERCENTOF", 2, 2, PercentOf);
        table.Add("IMAGE", 1, 5, Image);
    }

    /// <summary>
    /// TRIMRANGE(range, [trim_rows], [trim_cols]): the range without its empty rows and columns at the
    /// start (1), the end (2) or both (3, the default); 0 keeps them. A cell with a formula is not
    /// empty, whatever it gives. A range with nothing in it is #REF!, as in Excel.
    /// </summary>
    private static Value TrimRange(FunctionCall call)
    {
        if (call.TryReference(0, out RangeReference range, out Value error) == false)
        {
            return error;
        }

        if (call.TryInteger(1, 3, out long rows, out error) == false || call.TryInteger(2, 3, out long columns, out error) == false)
        {
            return error;
        }

        if (rows is < 0 or > 3 || columns is < 0 or > 3)
        {
            return Value.ValueError;
        }

        int firstRow = int.MaxValue;
        int lastRow = -1;
        int firstColumn = int.MaxValue;
        int lastColumn = -1;
        int last = Math.Min(range.LastRow, range.Sheet.RowCount - 1);

        foreach ((int row, RowEntry entry) in range.Sheet.RowEntries.Between(range.FirstRow, last))
        {
            foreach ((int column, CellEntry cell) in entry.Cells.Between(range.FirstColumn, range.LastColumn))
            {
                if (cell.Cell.Formula is null && cell.Cell.Value.IsEmpty == true)
                {
                    continue;
                }

                firstRow = Math.Min(firstRow, row);
                lastRow = Math.Max(lastRow, row);
                firstColumn = Math.Min(firstColumn, column);
                lastColumn = Math.Max(lastColumn, column);
            }
        }

        if (lastRow < 0)
        {
            return Value.Ref;
        }

        int top = range.FirstRow;
        int bottom = range.LastRow;
        int left = range.FirstColumn;
        int right = range.LastColumn;

        if (rows is 1 or 3)
        {
            top = firstRow;
        }

        if (rows is 2 or 3)
        {
            bottom = lastRow;
        }

        if (columns is 1 or 3)
        {
            left = firstColumn;
        }

        if (columns is 2 or 3)
        {
            right = lastColumn;
        }

        return Value.FromReference(new RangeReference(range.Sheet, top, left, bottom, right));
    }

    /// <summary>PERCENTOF(data_subset, data_all): the sum of the first as a share of the sum of the second.</summary>
    private static Value PercentOf(FunctionCall call)
    {
        if (TrySum(call, 0, out double part, out Value error) == false || TrySum(call, 1, out double whole, out error) == false)
        {
            return error;
        }

        if (whole == 0)
        {
            return Value.Div0;
        }

        return Value.FromNumber(part / whole);
    }

    /// <summary>The sum of an argument as SUM takes it: the numbers of a range or array, or a value that is a number.</summary>
    private static bool TrySum(FunctionCall call, int index, out double sum, out Value error)
    {
        sum = 0;
        error = Value.Blank;

        if (call.IsRangeOrArray(index) == false)
        {
            return call.TryNumber(index, out sum, out error);
        }

        foreach (Value item in call.NonBlankValues(index))
        {
            if (item.IsError == true)
            {
                error = item;

                return false;
            }

            if (item.Kind == ValueKind.Number)
            {
                sum += item.Number;
            }
        }

        return true;
    }

    /// <summary>
    /// IMAGE(source, [alt_text], [sizing], [height], [width]): a picture from the web in the cell. The
    /// arguments are checked as Excel checks them (the source text, sizing 0 to 3, a height or width
    /// for sizing 3); the picture is not fetched, and the cell shows #VALUE!, which is also what an
    /// IMAGE cell holds in Excel's file. Excel shows the picture once it calculates the formula.
    /// </summary>
    private static Value Image(FunctionCall call)
    {
        Value source = call.Scalar(0);

        if (source.IsError == true)
        {
            return source;
        }

        if (source.Kind != ValueKind.Text || source.Text!.Length == 0)
        {
            return Value.ValueError;
        }

        if (call.IsMissing(1) == false && call.TryText(1, out _, out Value error) == false)
        {
            return error;
        }

        if (call.TryInteger(2, 0, out long sizing, out error) == false)
        {
            return error;
        }

        if (sizing is < 0 or > 3)
        {
            return Value.ValueError;
        }

        bool sized = call.IsMissing(3) == false || call.IsMissing(4) == false;

        for (int index = 3; index <= 4; index++)
        {
            if (call.IsMissing(index) == false && call.TryNumber(index, out _, out error) == false)
            {
                return error;
            }
        }

        if ((sizing == 3) != sized)
        {
            return Value.ValueError;
        }

        return Value.ValueError;
    }
}
