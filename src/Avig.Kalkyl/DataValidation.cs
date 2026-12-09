using System.Globalization;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>What a value is checked as in <see cref="DataValidation.Compare(ValidationType, ComparisonOperator, double)"/> and its siblings.</summary>
public enum ValidationType
{
    /// <summary>A whole number.</summary>
    WholeNumber,

    /// <summary>Any number, whole or not (Excel's Decimal).</summary>
    Number,

    /// <summary>A date, compared as Excel's serial number.</summary>
    Date,

    /// <summary>A time of day, compared as a fraction of a day.</summary>
    Time,

    /// <summary>The number of characters in the value.</summary>
    TextLength,
}

/// <summary>What Excel does when a value breaks the rule.</summary>
public enum ValidationAlert
{
    /// <summary>Refuses the value; Excel's default.</summary>
    Stop,

    /// <summary>Warns and asks whether to keep the value.</summary>
    Warning,

    /// <summary>Tells, and keeps the value.</summary>
    Information,
}

/// <summary>
/// A rule for what may be typed into cells, as on Excel's Data Validation dialog. Create one with
/// the static methods, set the messages with <c>with</c>, and add it to a range with
/// <see cref="SheetWriter.AddDataValidation(CellRange, DataValidation)"/> or
/// <see cref="Worksheet.AddDataValidation(CellRange, DataValidation)"/>. The rule only checks what
/// a person types in Excel; values written here are never checked.
/// </summary>
/// <example>
/// <code>
/// sheet.AddDataValidation("B2:B100", DataValidation.List("Yes", "No"));
/// sheet.AddDataValidation("C2:C100", DataValidation.Between(ValidationType.WholeNumber, 1, 10) with { ErrorMessage = "Between 1 and 10" });
/// </code>
/// </example>
public sealed record DataValidation
{
    private const int MaxTitle = 32;
    private const int MaxInput = 255;
    private const int MaxError = 225;
    private const int MaxList = 255;

    private DataValidation(DataValidationKind kind, string first)
    {
        Kind = kind;
        First = first;
    }

    internal DataValidationKind Kind { get; }

    /// <summary>The comparison, or null for Between and NotBetween.</summary>
    internal ComparisonOperator? Operator { get; private init; }

    internal bool Negated { get; private init; }

    internal string First { get; private init; }

    internal string? Second { get; private init; }

    /// <summary>Whether an empty cell passes. Default true, as in Excel.</summary>
    public bool AllowBlank { get; init; } = true;

    /// <summary>Whether a list shows its drop-down arrow in the cell. Default true.</summary>
    public bool ShowDropDown { get; init; } = true;

    /// <summary>Whether the input message shows when the cell is selected. Default true.</summary>
    public bool ShowInputMessage { get; init; } = true;

    /// <summary>Whether a value that breaks the rule gives the alert; false lets any value in. Default true.</summary>
    public bool ShowErrorMessage { get; init; } = true;

    /// <summary>The title of the input message, at most 32 characters.</summary>
    public string? InputTitle { get; init; }

    /// <summary>The input message shown when the cell is selected, at most 255 characters.</summary>
    public string? InputMessage { get; init; }

    /// <summary>The title of the alert, at most 32 characters.</summary>
    public string? ErrorTitle { get; init; }

    /// <summary>The alert's message, at most 225 characters; Excel's own text when null.</summary>
    public string? ErrorMessage { get; init; }

    /// <summary>What Excel does with a value that breaks the rule. Default <see cref="ValidationAlert.Stop"/>.</summary>
    public ValidationAlert Alert { get; init; }

    /// <summary>A drop-down list of the given values. A value cannot hold a comma, and all of them together at most 255 characters.</summary>
    /// <param name="values">The values, in the order the list shows them.</param>
    /// <returns>The rule.</returns>
    public static DataValidation List(params IEnumerable<string> values)
    {
        ArgumentNullException.ThrowIfNull(values);
        List<string> items = [.. values];

        if (items.Count == 0)
        {
            throw new ArgumentException("A list needs at least one value.", nameof(values));
        }

        foreach (string item in items)
        {
            ArgumentNullException.ThrowIfNull(item, nameof(values));

            if (item.Contains(',', StringComparison.Ordinal) == true)
            {
                throw new ArgumentException($"'{item}' holds a comma, which separates the values of a list in Excel. Put the values in cells and use ListFrom.", nameof(values));
            }
        }

        string joined = string.Join(",", items);

        if (joined.Length > MaxList)
        {
            throw new ArgumentException($"The values of a list are {joined.Length} characters together, and Excel takes at most {MaxList}. Put them in cells and use ListFrom.", nameof(values));
        }

        return new DataValidation(DataValidationKind.List, "\"" + joined.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"");
    }

    /// <summary>A drop-down list of the values in a range or a formula's result, for example <c>$A$1:$A$10</c>, <c>Lists!$A$1:$A$10</c> or a defined name.</summary>
    /// <param name="formula">The formula, without a leading <c>=</c>.</param>
    /// <returns>The rule.</returns>
    public static DataValidation ListFrom(string formula)
    {
        return new DataValidation(DataValidationKind.List, CheckFormula(formula, nameof(formula)));
    }

    /// <summary>A value that compares with a number as given.</summary>
    /// <param name="type">What the value is checked as.</param>
    /// <param name="comparison">The comparison.</param>
    /// <param name="value">The number; for a date, its serial number, for a time, a fraction of a day.</param>
    /// <returns>The rule.</returns>
    public static DataValidation Compare(ValidationType type, ComparisonOperator comparison, double value)
    {
        return Compare(type, comparison, Number(value));
    }

    /// <summary>A date that compares with another as given.</summary>
    /// <param name="comparison">The comparison.</param>
    /// <param name="date">The date.</param>
    /// <returns>The rule.</returns>
    public static DataValidation Compare(ComparisonOperator comparison, DateOnly date)
    {
        return Compare(ValidationType.Date, comparison, Serial(date));
    }

    /// <summary>A value that compares with a formula's result as given, for example <c>$F$1</c> or <c>TODAY()</c>.</summary>
    /// <param name="type">What the value is checked as.</param>
    /// <param name="comparison">The comparison.</param>
    /// <param name="formula">The formula, without a leading <c>=</c>.</param>
    /// <returns>The rule.</returns>
    public static DataValidation Compare(ValidationType type, ComparisonOperator comparison, string formula)
    {
        if (Enum.IsDefined(comparison) == false)
        {
            throw new ArgumentOutOfRangeException(nameof(comparison), comparison, "Not a comparison.");
        }

        return new DataValidation(KindOf(type), CheckFormula(formula, nameof(formula))) { Operator = comparison };
    }

    /// <summary>A value between two numbers, both included.</summary>
    /// <param name="type">What the value is checked as.</param>
    /// <param name="low">The lower number.</param>
    /// <param name="high">The higher number.</param>
    /// <returns>The rule.</returns>
    public static DataValidation Between(ValidationType type, double low, double high)
    {
        return Between(type, Number(low), Number(high));
    }

    /// <summary>A date between two dates, both included.</summary>
    /// <param name="low">The first date.</param>
    /// <param name="high">The last date.</param>
    /// <returns>The rule.</returns>
    public static DataValidation Between(DateOnly low, DateOnly high)
    {
        return Between(ValidationType.Date, Serial(low), Serial(high));
    }

    /// <summary>A value between the results of two formulas, both included.</summary>
    /// <param name="type">What the value is checked as.</param>
    /// <param name="low">The formula for the lower bound.</param>
    /// <param name="high">The formula for the upper bound.</param>
    /// <returns>The rule.</returns>
    public static DataValidation Between(ValidationType type, string low, string high)
    {
        return new DataValidation(KindOf(type), CheckFormula(low, nameof(low))) { Second = CheckFormula(high, nameof(high)) };
    }

    /// <summary>A value outside two numbers.</summary>
    /// <param name="type">What the value is checked as.</param>
    /// <param name="low">The lower number.</param>
    /// <param name="high">The higher number.</param>
    /// <returns>The rule.</returns>
    public static DataValidation NotBetween(ValidationType type, double low, double high)
    {
        return NotBetween(type, Number(low), Number(high));
    }

    /// <summary>A value outside the results of two formulas.</summary>
    /// <param name="type">What the value is checked as.</param>
    /// <param name="low">The formula for the lower bound.</param>
    /// <param name="high">The formula for the upper bound.</param>
    /// <returns>The rule.</returns>
    public static DataValidation NotBetween(ValidationType type, string low, string high)
    {
        return Between(type, low, high) with { Negated = true };
    }

    /// <summary>A value for which a formula is TRUE, written for the range's top-left cell, for example <c>ISNUMBER(B2)</c> or <c>COUNTIF($B:$B,B2)=1</c>.</summary>
    /// <param name="formula">The formula, without a leading <c>=</c>.</param>
    /// <returns>The rule.</returns>
    public static DataValidation Custom(string formula)
    {
        return new DataValidation(DataValidationKind.Custom, CheckFormula(formula, nameof(formula)));
    }

    /// <summary>The rule with its formulas changed (a sheet renamed or removed, rows moved); the rule is otherwise the same.</summary>
    /// <summary>The rule with other formulas.</summary>
    internal DataValidation WithFormulas(string first, string? second)
    {
        return this with { First = first, Second = second };
    }

    internal DataValidation WithFormulas(Func<string, string> change)
    {
        if (Kind == DataValidationKind.List && First.StartsWith('"') == true)
        {
            return this;
        }

        string? second = null;

        if (Second is not null)
        {
            second = change(Second);
        }

        return this with { First = change(First), Second = second };
    }

    /// <summary>Throws ArgumentException when a message is longer than Excel takes.</summary>
    internal void Validate()
    {
        CheckLength(InputTitle, MaxTitle, nameof(InputTitle));
        CheckLength(InputMessage, MaxInput, nameof(InputMessage));
        CheckLength(ErrorTitle, MaxTitle, nameof(ErrorTitle));
        CheckLength(ErrorMessage, MaxError, nameof(ErrorMessage));

        if (Enum.IsDefined(Alert) == false)
        {
            throw new ArgumentOutOfRangeException(nameof(Alert), Alert, "Not an alert.");
        }
    }

    private static void CheckLength(string? text, int max, string name)
    {
        if (text is not null && text.Length > max)
        {
            throw new ArgumentException($"{name} is {text.Length} characters, and Excel takes at most {max}.", name);
        }
    }

    private static DataValidationKind KindOf(ValidationType type)
    {
        return type switch
        {
            ValidationType.WholeNumber => DataValidationKind.WholeNumber,
            ValidationType.Number => DataValidationKind.Decimal,
            ValidationType.Date => DataValidationKind.Date,
            ValidationType.Time => DataValidationKind.Time,
            ValidationType.TextLength => DataValidationKind.TextLength,
            _ => throw new ArgumentOutOfRangeException(nameof(type), type, "Not a validation type."),
        };
    }

    private static string CheckFormula(string formula, string parameter)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(formula, parameter);

        if (formula.StartsWith('=') == true)
        {
            formula = formula[1..];
        }

        if (formula.Length > MaxList)
        {
            throw new ArgumentException($"The formula is {formula.Length} characters, and Excel takes at most {MaxList} in a data validation.", parameter);
        }

        return formula;
    }

    private static string Number(double value)
    {
        if (double.IsFinite(value) == false)
        {
            throw new ArgumentOutOfRangeException(nameof(value), value, "Excel stores only finite numbers.");
        }

        return value.ToString("R", CultureInfo.InvariantCulture);
    }

    private static double Serial(DateOnly date)
    {
        return ExcelDate.ToSerial(date.ToDateTime(TimeOnly.MinValue), false);
    }
}

/// <summary>The type attribute of a data validation.</summary>
internal enum DataValidationKind
{
    List,
    WholeNumber,
    Decimal,
    Date,
    Time,
    TextLength,
    Custom,
}
