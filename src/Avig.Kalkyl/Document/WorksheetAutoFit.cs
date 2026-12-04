using System.Globalization;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <content>Fitting the columns to their contents.</content>
public sealed partial class Worksheet
{
    /// <summary>
    /// Makes every column that has something in it as wide as its widest cell, as double-clicking
    /// the column edge in Excel does. Cells are measured as they show: numbers and dates in their
    /// number format, formulas by their last calculated value (recalculate first), each in its own
    /// font and size. Cells that wrap their text are left out, as Excel leaves them out. The widths
    /// come from the fonts' metrics, not from Excel itself, and may be a few pixels wider than
    /// Excel's own; fonts other than Calibri, Arial, Times New Roman and Verdana are measured as Calibri.
    /// </summary>
    public void AutoFitColumns()
    {
        AutoFitColumns(0, CellAddress.MaxColumns - 1);
    }

    /// <summary>As <see cref="AutoFitColumns()"/>, for the columns from <paramref name="firstColumn"/> to <paramref name="lastColumn"/>.</summary>
    /// <param name="firstColumn">The first column, 0-based.</param>
    /// <param name="lastColumn">The last column, 0-based.</param>
    public void AutoFitColumns(int firstColumn, int lastColumn)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(firstColumn);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(lastColumn, CellAddress.MaxColumns);
        ArgumentOutOfRangeException.ThrowIfLessThan(lastColumn, firstColumn);
        Dictionary<int, double> widths = [];
        Dictionary<(string Format, double Number), string> formatted = [];
        string baseFont = Workbook.Styles.BaseFontName;
        double baseSize = Workbook.Styles.BaseFontSize;

        foreach (KeyValuePair<int, RowEntry> row in rows)
        {
            foreach (KeyValuePair<int, CellEntry> entry in row.Value.Cells)
            {
                if (entry.Key < firstColumn || entry.Key > lastColumn)
                {
                    continue;
                }

                Cell cell = entry.Value.Cell;
                Style style = cell.Style;

                if (style.WrapText == true || cell.Value.IsEmpty == true)
                {
                    continue;
                }

                string text = DisplayText(cell.Value, style, formatted);

                if (text.Length == 0)
                {
                    continue;
                }

                double width = FontMetrics.ColumnWidth(text, style.FontName, style.FontSize ?? baseSize, style.Bold, baseFont, baseSize);

                if (widths.TryGetValue(entry.Key, out double widest) == false || width > widest)
                {
                    widths[entry.Key] = width;
                }
            }
        }

        foreach ((int column, double width) in widths)
        {
            columns.SetWidth(column, column, width);
        }

        if (widths.Count > 0)
        {
            ColumnsChanged = true;
            Workbook.MarkChanged();
        }
    }

    /// <summary>A value as its cell shows it: a number or date in its number format, a logical value as TRUE or FALSE.</summary>
    private string DisplayText(CellValue value, Style style, Dictionary<(string Format, double Number), string> formatted)
    {
        double number;

        if (value.TryGetDate(out DateTime date) == true)
        {
            number = ExcelDate.ToSerial(date, Workbook.Uses1904Dates);
        }
        else if (value.TryGetNumber(out double found) == true)
        {
            number = found;
        }
        else if (value.TryGetBool(out bool logical) == true)
        {
            if (logical == true)
            {
                return "TRUE";
            }

            return "FALSE";
        }
        else
        {
            return value.ToString();
        }

        string format = style.NumberFormat ?? CellXml.DefaultFormat(value);

        if (format.Length == 0 || string.Equals(format, "General", StringComparison.OrdinalIgnoreCase) == true)
        {
            return GeneralText(number);
        }

        if (formatted.TryGetValue((format, number), out string? text) == false)
        {
            text = GeneralText(number);
            string formula = "TEXT(" + number.ToString("R", CultureInfo.InvariantCulture) + ",\"" + format.Replace("\"", "\"\"", StringComparison.Ordinal) + "\")";

            if (Workbook.Evaluate(formula, this).IsSuccess(out CellValue result) == true && result.TryGetText(out string? shown) == true)
            {
                text = shown;
            }

            formatted[(format, number)] = text;
        }

        return text;
    }

    /// <summary>A number as the General format shows it in a column wide enough: at most 11 characters, in scientific notation when the digits do not fit.</summary>
    private static string GeneralText(double number)
    {
        for (int decimals = 10; decimals >= 0; decimals--)
        {
            string text = Math.Round(number, decimals).ToString("0.##########", CultureInfo.InvariantCulture);

            if (text.Length <= 11)
            {
                return text;
            }
        }

        return number.ToString("0.#####E+00", CultureInfo.InvariantCulture);
    }
}
