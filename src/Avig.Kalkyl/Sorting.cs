using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml;

namespace Avig.Kalkyl;

/// <summary>A column to sort by, for <see cref="Worksheet.Sort(CellRange, SortKey[])"/>.</summary>
/// <param name="Column">The column, 0-based on the sheet (not within the range).</param>
/// <param name="Descending">Largest first (Z to A); smallest first unless set.</param>
public readonly record struct SortKey(int Column, bool Descending = false);

/// <summary>How a filter criterion compares, as in Excel's Custom AutoFilter.</summary>
public enum FilterOperator
{
    /// <summary>Equals; text may use the wildcards * and ?.</summary>
    Equal,

    /// <summary>Does not equal; text may use the wildcards * and ?.</summary>
    NotEqual,

    /// <summary>Greater than.</summary>
    GreaterThan,

    /// <summary>Greater than or equal to.</summary>
    GreaterThanOrEqual,

    /// <summary>Less than.</summary>
    LessThan,

    /// <summary>Less than or equal to.</summary>
    LessThanOrEqual,
}

/// <summary>
/// What a filtered column shows, for <see cref="Worksheet.Filter(int, FilterCriteria)"/>: a list of
/// values (the ticked boxes in Excel's filter list), or one or two comparisons (Custom AutoFilter).
/// </summary>
public sealed class FilterCriteria
{
    private readonly IReadOnlyList<string> values = [];
    private readonly bool blanks;
    private readonly (FilterOperator Operator, CellValue Value)[] conditions = [];
    private readonly bool and;

    private FilterCriteria(IReadOnlyList<string> values, bool blanks)
    {
        this.values = values;
        this.blanks = blanks;
    }

    private FilterCriteria((FilterOperator Operator, CellValue Value)[] conditions, bool and)
    {
        this.conditions = conditions;
        this.and = and;
    }

    /// <summary>Shows the rows whose cell shows one of the texts, as the cell shows it (a number in its format). An empty text stands for blank cells.</summary>
    /// <param name="shown">The texts.</param>
    /// <returns>The criteria.</returns>
    public static FilterCriteria Values(params string[] shown)
    {
        ArgumentNullException.ThrowIfNull(shown);

        if (shown.Length == 0)
        {
            throw new ArgumentException("A filter shows at least one value.", nameof(shown));
        }

        return new FilterCriteria([.. shown.Where(text => text.Length > 0).Distinct(StringComparer.OrdinalIgnoreCase)], shown.Any(text => text.Length == 0));
    }

    /// <summary>Shows the rows whose cell compares so with the value: a number compares as a number, text as text without regard to case.</summary>
    /// <param name="comparison">How to compare.</param>
    /// <param name="value">The number or text.</param>
    /// <returns>The criteria.</returns>
    public static FilterCriteria Where(FilterOperator comparison, CellValue value)
    {
        return new FilterCriteria([(comparison, Checked(value))], true);
    }

    /// <summary>Shows the rows whose cell meets both comparisons (<paramref name="both"/>) or either one, as Custom AutoFilter's And and Or.</summary>
    /// <param name="first">The first comparison.</param>
    /// <param name="firstValue">Its value.</param>
    /// <param name="both">True for And, false for Or.</param>
    /// <param name="second">The second comparison.</param>
    /// <param name="secondValue">Its value.</param>
    /// <returns>The criteria.</returns>
    public static FilterCriteria Where(FilterOperator first, CellValue firstValue, bool both, FilterOperator second, CellValue secondValue)
    {
        return new FilterCriteria([(first, Checked(firstValue)), (second, Checked(secondValue))], both);
    }

    /// <summary>Whether a cell with this value, shown as this text, passes.</summary>
    internal bool Matches(CellValue value, string shown, CultureInfo culture)
    {
        if (conditions.Length == 0)
        {
            if (value.IsEmpty == true || shown.Length == 0)
            {
                return blanks;
            }

            return values.Any(text => string.Equals(text, shown, StringComparison.OrdinalIgnoreCase) == true);
        }

        bool first = Compare(conditions[0].Operator, conditions[0].Value, value, shown, culture);

        if (conditions.Length == 1)
        {
            return first;
        }

        bool second = Compare(conditions[1].Operator, conditions[1].Value, value, shown, culture);

        if (and == true)
        {
            return first == true && second == true;
        }

        return first == true || second == true;
    }

    internal async Task WriteAsync(XmlWriter xml, int columnId)
    {
        await xml.WriteStartElementAsync(null, "filterColumn", null);
        await xml.WriteAttributeStringAsync(null, "colId", null, columnId.ToString(CultureInfo.InvariantCulture));

        if (conditions.Length == 0)
        {
            await xml.WriteStartElementAsync(null, "filters", null);

            if (blanks == true)
            {
                await xml.WriteAttributeStringAsync(null, "blank", null, "1");
            }

            foreach (string text in values)
            {
                await xml.WriteStartElementAsync(null, "filter", null);
                await xml.WriteAttributeStringAsync(null, "val", null, text);
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
        }
        else
        {
            await xml.WriteStartElementAsync(null, "customFilters", null);

            if (and == true && conditions.Length == 2)
            {
                await xml.WriteAttributeStringAsync(null, "and", null, "1");
            }

            foreach ((FilterOperator comparison, CellValue value) in conditions)
            {
                await xml.WriteStartElementAsync(null, "customFilter", null);

                if (comparison != FilterOperator.Equal)
                {
                    await xml.WriteAttributeStringAsync(null, "operator", null, OperatorName(comparison));
                }

                string text = value.ToString();

                if (value.TryGetNumber(out double number) == true)
                {
                    text = number.ToString("R", CultureInfo.InvariantCulture);
                }

                await xml.WriteAttributeStringAsync(null, "val", null, text);
                await xml.WriteEndElementAsync();
            }

            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    private static CellValue Checked(CellValue value)
    {
        if (value.TryGetNumber(out _) == false && value.TryGetText(out _) == false)
        {
            throw new ArgumentException("A filter compares with a number or a text.", nameof(value));
        }

        return value;
    }

    private static string OperatorName(FilterOperator comparison)
    {
        return comparison switch
        {
            FilterOperator.NotEqual => "notEqual",
            FilterOperator.GreaterThan => "greaterThan",
            FilterOperator.GreaterThanOrEqual => "greaterThanOrEqual",
            FilterOperator.LessThan => "lessThan",
            FilterOperator.LessThanOrEqual => "lessThanOrEqual",
            _ => "equal",
        };
    }

    private static bool Compare(FilterOperator comparison, CellValue wanted, CellValue value, string shown, CultureInfo culture)
    {
        int order;

        if (wanted.TryGetNumber(out double number) == true)
        {
            double actual;

            if (value.TryGetDate(out DateTime date) == true)
            {
                actual = Internal.ExcelDate.ToSerial(date);
            }
            else if (value.TryGetNumber(out double found) == true)
            {
                actual = found;
            }
            else
            {
                // Text never equals a number; it passes only "does not equal".
                return comparison == FilterOperator.NotEqual;
            }

            order = actual.CompareTo(number);
        }
        else
        {
            string text = wanted.ToString();

            if (comparison is FilterOperator.Equal or FilterOperator.NotEqual && (text.Contains('*', StringComparison.Ordinal) == true || text.Contains('?', StringComparison.Ordinal) == true))
            {
                string pattern = "^" + Regex.Escape(text).Replace("\\*", ".*", StringComparison.Ordinal).Replace("\\?", ".", StringComparison.Ordinal) + "$";
                bool like = Regex.IsMatch(shown, pattern, RegexOptions.IgnoreCase | RegexOptions.Singleline | RegexOptions.CultureInvariant, TimeSpan.FromSeconds(1));

                return like == (comparison == FilterOperator.Equal);
            }

            order = culture.CompareInfo.Compare(shown, text, CompareOptions.IgnoreCase);
        }

        return comparison switch
        {
            FilterOperator.Equal => order == 0,
            FilterOperator.NotEqual => order != 0,
            FilterOperator.GreaterThan => order > 0,
            FilterOperator.GreaterThanOrEqual => order >= 0,
            FilterOperator.LessThan => order < 0,
            _ => order <= 0,
        };
    }
}
