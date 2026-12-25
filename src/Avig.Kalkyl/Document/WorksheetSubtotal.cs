using System.Globalization;
using System.Text.RegularExpressions;

namespace Avig.Kalkyl;

/// <summary>The function of a subtotal, with the number SUBTOTAL takes for it.</summary>
public enum SubtotalFunction
{
    /// <summary>The sum (SUBTOTAL 9).</summary>
    Sum = 9,

    /// <summary>The number of cells that are not empty (SUBTOTAL 3), Excel's Count.</summary>
    Count = 3,

    /// <summary>The average (SUBTOTAL 1).</summary>
    Average = 1,

    /// <summary>The largest value (SUBTOTAL 4).</summary>
    Max = 4,

    /// <summary>The smallest value (SUBTOTAL 5).</summary>
    Min = 5,

    /// <summary>The product (SUBTOTAL 6).</summary>
    Product = 6,

    /// <summary>The number of numbers (SUBTOTAL 2), Excel's Count Numbers.</summary>
    CountNumbers = 2,

    /// <summary>The standard deviation of a sample (SUBTOTAL 7).</summary>
    StandardDeviation = 7,

    /// <summary>The standard deviation of a population (SUBTOTAL 8).</summary>
    StandardDeviationPopulation = 8,

    /// <summary>The variance of a sample (SUBTOTAL 10).</summary>
    Variance = 10,

    /// <summary>The variance of a population (SUBTOTAL 11).</summary>
    VariancePopulation = 11,
}

/// <summary>Excel's Data, Subtotal: a total row under each group of a sorted list, and the outline to fold them.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// Adds subtotals to a list, as Excel's Data, Subtotal: at each change in the group column a row
    /// is inserted with the group's value and the function's name in that column (in bold), and
    /// <c>=SUBTOTAL(9,C2:C4)</c> under each total column; a grand total row closes the list. The rows
    /// are inserted as <see cref="InsertRows"/> does, so what is below the list moves down, and the
    /// details and totals are grouped in two levels. The list should be sorted by the group column.
    /// The labels are in the language of <see cref="Workbook.Culture"/>, Swedish or else English
    /// ("North Total", "Grand Total"), as Excel writes them in its own language. Recalculate afterwards.
    /// </summary>
    /// <param name="list">The list: a header row and the rows of data under it.</param>
    /// <param name="groupBy">The column to group by, 0-based column of the sheet, inside the list.</param>
    /// <param name="function">The function of the totals.</param>
    /// <param name="totalColumns">The columns to total, 0-based columns of the sheet, inside the list.</param>
    /// <param name="summaryBelow">Totals below their groups (Excel's default), or above them, which also sets <see cref="SummaryRowsBelow"/>.</param>
    /// <returns>The number of rows inserted, or Invalid when the list or columns are wrong or rows cannot be inserted here.</returns>
    public Result<int> Subtotal(CellRange list, int groupBy, SubtotalFunction function, IReadOnlyList<int> totalColumns, bool summaryBelow = true)
    {
        ArgumentNullException.ThrowIfNull(totalColumns);

        if (list.RowCount < 2)
        {
            return Result<int>.Invalid($"The list {list} needs a header row and at least one row of data.");
        }

        if (groupBy < list.First.Column || groupBy > list.Last.Column)
        {
            return Result<int>.Invalid($"The group column {groupBy} is outside the list {list}.");
        }

        if (totalColumns.Count == 0 || totalColumns.Any(column => column < list.First.Column || column > list.Last.Column) == true)
        {
            return Result<int>.Invalid($"Give at least one column to total, inside the list {list}.");
        }

        int firstData = list.First.Row + 1;
        int lastData = list.Last.Row;

        // Each row gets into two groups, its own and the grand total's.
        for (int row = firstData; row <= lastData; row++)
        {
            if (GetRowOutlineLevel(row) > 5)
            {
                return Result<int>.Invalid($"Row {row + 1} (row {row}) is in {GetRowOutlineLevel(row)} groups already, and subtotals add two; Excel has at most 7.");
            }
        }

        List<(int Start, int End, string Label)> groups = [];
        Dictionary<(string Format, double Number), string> formatted = [];

        for (int row = firstData; row <= lastData; row++)
        {
            Cell cell = this[row, groupBy];
            string text = DisplayText(cell.Value, cell.Style, formatted);

            if (groups.Count > 0 && string.Equals(groups[^1].Label, text, StringComparison.OrdinalIgnoreCase) == true)
            {
                groups[^1] = (groups[^1].Start, row, groups[^1].Label);
            }
            else
            {
                groups.Add((row, row, text));
            }
        }

        (string name, string grand) = SubtotalLabels(function, Workbook.Culture);
        int count = groups.Count;
        Result inserted = InsertSubtotalRows(groups, firstData, lastData, summaryBelow);

        if (inserted.IsFailure(out string? insertError, out _) == true)
        {
            return Result<int>.Invalid(insertError);
        }

        int code = (int)function;
        int grandRow;
        int grandFirst;
        int grandLast;

        if (summaryBelow == true)
        {
            grandRow = lastData + count + 1;
            grandFirst = firstData;
            grandLast = lastData + count - 1;
        }
        else
        {
            grandRow = firstData;
            grandFirst = groups[0].Start + 2;
            grandLast = lastData + count + 1;
        }

        for (int index = 0; index < count; index++)
        {
            (int start, int end, string label) = groups[index];
            int first;
            int last;
            int totalRow;

            if (summaryBelow == true)
            {
                first = start + index;
                last = end + index;
                totalRow = last + 1;
            }
            else
            {
                totalRow = start + index + 1;
                first = totalRow + 1;
                last = end + index + 2;
            }

            WriteSubtotalRow(totalRow, groupBy, label + " " + name, totalColumns, code, first, last);
            GroupRows(first, last);
        }

        WriteSubtotalRow(grandRow, groupBy, grand, totalColumns, code, grandFirst, grandLast);

        if (summaryBelow == true)
        {
            GroupRows(firstData, grandRow - 1);
        }
        else
        {
            GroupRows(firstData + 1, grandLast);
        }

        SummaryRowsBelow = summaryBelow;

        return Result<int>.Success(count + 1);
    }

    /// <summary>As <see cref="Subtotal(CellRange, int, SubtotalFunction, IReadOnlyList{int}, bool)"/>, with the list in A1 notation, such as <c>A1:D50</c>.</summary>
    /// <param name="list">The list with its header row.</param>
    /// <param name="groupBy">The column to group by, 0-based.</param>
    /// <param name="function">The function of the totals.</param>
    /// <param name="totalColumns">The columns to total, 0-based.</param>
    /// <param name="summaryBelow">Totals below their groups, or above them.</param>
    /// <returns>As the other overload.</returns>
    public Result<int> Subtotal(string list, int groupBy, SubtotalFunction function, IReadOnlyList<int> totalColumns, bool summaryBelow = true)
    {
        return Subtotal(ParseRange(list), groupBy, function, totalColumns, summaryBelow);
    }

    /// <summary>
    /// Takes the subtotals out of a list, as the Remove All button of Excel's Subtotal dialog: every row
    /// in the list with a <c>SUBTOTAL</c> formula of functions 1 to 11 is deleted, as <see cref="DeleteRows"/>
    /// does, and the list's rows are no longer grouped.
    /// </summary>
    /// <param name="list">The list with its subtotals.</param>
    /// <returns>The number of rows deleted, or Invalid when they cannot be deleted here.</returns>
    public Result<int> RemoveSubtotals(CellRange list)
    {
        List<int> totals = [];

        for (int row = list.Last.Row; row > list.First.Row; row--)
        {
            for (int column = list.First.Column; column <= list.Last.Column; column++)
            {
                if (this[row, column].Formula is string formula && SubtotalFormula().IsMatch(formula) == true)
                {
                    totals.Add(row);

                    break;
                }
            }
        }

        foreach (int row in totals)
        {
            Result deleted = DeleteRows(row);

            if (deleted.IsFailure(out string? deleteError, out _) == true)
            {
                return Result<int>.Invalid(deleteError);
            }
        }

        int last = list.Last.Row - totals.Count;

        for (int row = list.First.Row; row <= last; row++)
        {
            while (GetRowOutlineLevel(row) > 0)
            {
                UngroupRows(row, row);
            }
        }

        return Result<int>.Success(totals.Count);
    }

    /// <summary>As <see cref="RemoveSubtotals(CellRange)"/>, with the list in A1 notation.</summary>
    /// <param name="list">The list with its subtotals.</param>
    /// <returns>As the other overload.</returns>
    public Result<int> RemoveSubtotals(string list)
    {
        return RemoveSubtotals(ParseRange(list));
    }

    [GeneratedRegex(@"^\s*SUBTOTAL\(\s*(?:[1-9]|1[01])\s*,", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex SubtotalFormula();

    /// <summary>Inserts the total rows, from the bottom up so that the rows of the groups above stay where they are.</summary>
    private Result InsertSubtotalRows(List<(int Start, int End, string Label)> groups, int firstData, int lastData, bool summaryBelow)
    {
        if (summaryBelow == true)
        {
            Result grand = InsertRows(lastData + 1);

            if (grand.IsSuccess(out _, out _) == false)
            {
                return grand;
            }
        }

        for (int index = groups.Count - 1; index >= 0; index--)
        {
            int at = groups[index].Start;

            if (summaryBelow == true)
            {
                at = groups[index].End + 1;
            }

            Result inserted = InsertRows(at);

            if (inserted.IsSuccess(out _, out _) == false)
            {
                return inserted;
            }
        }

        if (summaryBelow == false)
        {
            return InsertRows(firstData);
        }

        return Result.Success();
    }

    private void WriteSubtotalRow(int row, int labelColumn, string label, IReadOnlyList<int> columns, int code, int first, int last)
    {
        this[row, labelColumn] = Cell.Of(label).Bold();

        foreach (int column in columns)
        {
            // A group of one row is still a range, C9:C9, as Excel writes it.
            string range = new CellAddress(first, column) + ":" + new CellAddress(last, column);
            this[row, column] = Cell.FromFormula("SUBTOTAL(" + code.ToString(CultureInfo.InvariantCulture) + "," + range + ")");
        }
    }

    /// <summary>The words Excel puts after a group's value and in the grand total row, in Swedish or English.</summary>
    private static (string Name, string Grand) SubtotalLabels(SubtotalFunction function, CultureInfo culture)
    {
        if (culture.TwoLetterISOLanguageName == "sv")
        {
            return function switch
            {
                SubtotalFunction.Sum => ("Summa", "Totalsumma"),
                SubtotalFunction.Count or SubtotalFunction.CountNumbers => ("Antal", "Totalt antal"),
                SubtotalFunction.Average => ("Medel", "Totalt medelvärde"),
                SubtotalFunction.Max => ("Maximum", "Totalt max"),
                SubtotalFunction.Min => ("Minimum", "Totalt min"),
                SubtotalFunction.Product => ("Produkt", "Total produkt"),
                SubtotalFunction.StandardDeviation => ("Stdav", "Total stdav"),
                SubtotalFunction.StandardDeviationPopulation => ("Stdavp", "Total stdavp"),
                SubtotalFunction.Variance => ("Var", "Total varians"),
                _ => ("Variansp", "Total variansp"),
            };
        }

        return function switch
        {
            SubtotalFunction.Sum => ("Total", "Grand Total"),
            SubtotalFunction.Count or SubtotalFunction.CountNumbers => ("Count", "Grand Count"),
            SubtotalFunction.Average => ("Average", "Grand Average"),
            SubtotalFunction.Max => ("Max", "Grand Max"),
            SubtotalFunction.Min => ("Min", "Grand Min"),
            SubtotalFunction.Product => ("Product", "Grand Product"),
            SubtotalFunction.StandardDeviation => ("StdDev", "Grand StdDev"),
            SubtotalFunction.StandardDeviationPopulation => ("StdDevp", "Grand StdDevp"),
            SubtotalFunction.Variance => ("Var", "Grand Var"),
            _ => ("Varp", "Grand Varp"),
        };
    }
}
