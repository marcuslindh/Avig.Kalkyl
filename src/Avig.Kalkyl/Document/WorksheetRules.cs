using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>Changing the conditional formats and data validations a sheet has, the file's own included.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// Changes the cells of a conditional format, by its place in <see cref="ConditionalFormats"/>. A rule
    /// of the file keeps everything else it has (its format, its colour scale or data bars), and the rules
    /// that share its cells in the file (one conditionalFormatting with several rules, as Excel writes rules
    /// made for the same cells) change with it. Relative references in the formulas follow from the old first
    /// cell to the new one, as in Excel.
    /// </summary>
    /// <param name="index">The rule's place in <see cref="ConditionalFormats"/>.</param>
    /// <param name="ranges">The cells, one range or several separated by spaces, such as <c>B2:B20 D2:D20</c>.</param>
    /// <returns>Success, NotFound for no such rule, or Invalid for cells that are not ranges (a rule added here takes one range).</returns>
    public Result SetConditionalFormatRange(int index, string ranges)
    {
        if (TryParseRanges(ranges, out List<CellRange> parsed) == false)
        {
            return Result.Invalid($"'{ranges}' is not a list of ranges such as B2:B20 D2:D20.");
        }

        return EditConditionalFormat(index, info => new RuleEdit(false, info.Priority, info.Ranges) { NewRanges = string.Join(' ', parsed) }, (range, format) =>
        {
            if (parsed.Count > 1)
            {
                return Result<(CellRange, ConditionalFormat?)>.Invalid("A conditional format added here covers one range.");
            }

            return Result<(CellRange, ConditionalFormat?)>.Success((parsed[0], MoveFormat(format, parsed[0].First.Row - range.First.Row, parsed[0].First.Column - range.First.Column)));
        });
    }

    /// <summary>
    /// Changes the formulas of a conditional format, by its place in <see cref="ConditionalFormats"/>: the
    /// limits of a "cell value" rule (one, or two for between), or the formula of a "formula" rule, written
    /// as for the rule's first cell. The rest of the rule stays.
    /// </summary>
    /// <param name="index">The rule's place in <see cref="ConditionalFormats"/>.</param>
    /// <param name="formulas">The formulas, with or without a leading <c>=</c>.</param>
    /// <returns>Success, NotFound for no such rule, or Invalid for a formula that cannot be read or the wrong number of them.</returns>
    public Result SetConditionalFormatFormulas(int index, params string[] formulas)
    {
        ArgumentNullException.ThrowIfNull(formulas);

        if (TryCleanFormulas(formulas, out List<string> cleaned, out string error) == false)
        {
            return Result.Invalid(error);
        }

        if (cleaned.Count is 0 or > 3)
        {
            return Result.Invalid("A conditional format has one to three formulas.");
        }

        return EditConditionalFormat(index, info => new RuleEdit(false, info.Priority, info.Ranges) { NewFormulas = [.. cleaned.Select(formula => FormulaFile.ToFile(formula))] }, (range, format) =>
        {
            if (format.Arguments.Count != cleaned.Count)
            {
                return Result<(CellRange, ConditionalFormat?)>.Invalid($"The rule has {format.Arguments.Count} formulas, not {cleaned.Count}.");
            }

            return Result<(CellRange, ConditionalFormat?)>.Success((range, format.WithArguments(cleaned)));
        });
    }

    /// <summary>Takes a conditional format away, by its place in <see cref="ConditionalFormats"/>, as Excel's Delete Rule; the others stay as they are.</summary>
    /// <param name="index">The rule's place in <see cref="ConditionalFormats"/>.</param>
    /// <returns>Success, or NotFound for no such rule.</returns>
    public Result RemoveConditionalFormat(int index)
    {
        return EditConditionalFormat(index, info => new RuleEdit(false, info.Priority, info.Ranges) { Remove = true }, (range, format) => Result<(CellRange, ConditionalFormat?)>.Success((range, null)));
    }

    /// <summary>Changes the cells of a data validation, by its place in <see cref="DataValidations"/>; the rule keeps everything else.</summary>
    /// <param name="index">The rule's place in <see cref="DataValidations"/>.</param>
    /// <param name="ranges">The cells, one range or several separated by spaces.</param>
    /// <returns>Success, NotFound for no such rule, or Invalid for cells that are not ranges, or that another validation has.</returns>
    public Result SetDataValidationRange(int index, string ranges)
    {
        if (TryParseRanges(ranges, out List<CellRange> parsed) == false)
        {
            return Result.Invalid($"'{ranges}' is not a list of ranges such as B2:B20 D2:D20.");
        }

        IReadOnlyList<DataValidationInfo> rules = DataValidations;

        for (int other = 0; other < rules.Count; other++)
        {
            if (other != index && TryParseRanges(rules[other].Ranges, out List<CellRange> taken) == true && taken.Any(range => parsed.Any(wanted => MergeSet.Overlaps(range, wanted) == true)) == true)
            {
                return Result.Invalid($"The cells {ranges} overlap those of the validation on {rules[other].Ranges}; a cell has one validation.");
            }
        }

        return EditDataValidation(index, info => new RuleEdit(true, 0, info.Ranges) { NewRanges = string.Join(' ', parsed) }, (range, rule) =>
        {
            if (parsed.Count > 1)
            {
                return Result<(CellRange, DataValidation?)>.Invalid("A data validation added here covers one range.");
            }

            return Result<(CellRange, DataValidation?)>.Success((parsed[0], rule));
        });
    }

    /// <summary>
    /// Changes the formulas of a data validation, by its place in <see cref="DataValidations"/>: the source of
    /// a list (<c>"Yes,No"</c> in quotes, or a range such as <c>$F$1:$F$5</c>), the limits of a number, date or
    /// length rule, or the formula of a custom one. The rest of the rule stays.
    /// </summary>
    /// <param name="index">The rule's place in <see cref="DataValidations"/>.</param>
    /// <param name="formula1">The first formula.</param>
    /// <param name="formula2">The second formula, for between and not between, or null.</param>
    /// <returns>Success, NotFound for no such rule, or Invalid for a formula that cannot be read.</returns>
    public Result SetDataValidationFormulas(int index, string formula1, string? formula2 = null)
    {
        ArgumentNullException.ThrowIfNull(formula1);
        List<string> given = [formula1];

        if (formula2 is not null)
        {
            given.Add(formula2);
        }

        if (TryCleanFormulas(given, out List<string> cleaned, out string error) == false)
        {
            return Result.Invalid(error);
        }

        string? second = null;

        if (cleaned.Count > 1)
        {
            second = cleaned[1];
        }

        return EditDataValidation(index, info => new RuleEdit(true, 0, info.Ranges) { NewFormulas = [.. cleaned.Select(formula => FormulaFile.ToFile(formula))] }, (range, rule) => Result<(CellRange, DataValidation?)>.Success((range, rule.WithFormulas(cleaned[0], second))));
    }

    /// <summary>Takes a data validation away, by its place in <see cref="DataValidations"/>.</summary>
    /// <param name="index">The rule's place in <see cref="DataValidations"/>.</param>
    /// <returns>Success, or NotFound for no such rule.</returns>
    public Result RemoveDataValidation(int index)
    {
        return EditDataValidation(index, info => new RuleEdit(true, 0, info.Ranges) { Remove = true }, (range, rule) => Result<(CellRange, DataValidation?)>.Success((range, null)));
    }

    private Result EditConditionalFormat(int index, Func<ConditionalFormatInfo, RuleEdit> fileEdit, Func<CellRange, ConditionalFormat, Result<(CellRange, ConditionalFormat?)>> modelEdit)
    {
        IReadOnlyList<ConditionalFormatInfo> formats = ConditionalFormats;
        int fromFile = formats.Count - extras.ConditionalFormats.Count;

        if (index < 0 || index >= formats.Count)
        {
            return Result.NotFound($"The sheet has no conditional format {index}; it has {formats.Count}.");
        }

        if (index < fromFile)
        {
            Workbook.StructureChanges.Add((this, new FormulaMover.Change(Name, true, 0, 0) { RuleEdit = fileEdit(formats[index]) with { LinkId = formats[index].LinkId } }));
            Workbook.MarkChanged();

            return Result.Success();
        }

        (CellRange range, ConditionalFormat format) = extras.ConditionalFormats[index - fromFile];

        if (modelEdit(range, format).IsFailure(out string? error, out _, out (CellRange Range, ConditionalFormat? Format) changed) == true)
        {
            return Result.Invalid(error);
        }

        extras.ReplaceConditionalFormat(index - fromFile, changed.Range, changed.Format);
        Workbook.MarkChanged();

        return Result.Success();
    }

    private Result EditDataValidation(int index, Func<DataValidationInfo, RuleEdit> fileEdit, Func<CellRange, DataValidation, Result<(CellRange, DataValidation?)>> modelEdit)
    {
        IReadOnlyList<DataValidationInfo> rules = DataValidations;
        int fromFile = rules.Count - extras.Validations.Count;

        if (index < 0 || index >= rules.Count)
        {
            return Result.NotFound($"The sheet has no data validation {index}; it has {rules.Count}.");
        }

        if (index < fromFile)
        {
            Workbook.StructureChanges.Add((this, new FormulaMover.Change(Name, true, 0, 0) { RuleEdit = fileEdit(rules[index]) }));
            Workbook.MarkChanged();

            return Result.Success();
        }

        (CellRange range, DataValidation rule) = extras.Validations[index - fromFile];

        if (modelEdit(range, rule).IsFailure(out string? error, out _, out (CellRange Range, DataValidation? Rule) changed) == true)
        {
            return Result.Invalid(error);
        }

        extras.ReplaceValidation(index - fromFile, changed.Range, changed.Rule);
        Workbook.MarkChanged();

        return Result.Success();
    }

    private static bool TryParseRanges(string ranges, out List<CellRange> parsed)
    {
        ArgumentNullException.ThrowIfNull(ranges);
        parsed = [];

        foreach (string part in ranges.Split(' ', StringSplitOptions.RemoveEmptyEntries))
        {
            if (CellRange.TryParse(part.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange range) == false)
            {
                return false;
            }

            parsed.Add(range);
        }

        return parsed.Count > 0;
    }

    private static bool TryCleanFormulas(IEnumerable<string> formulas, out List<string> cleaned, out string error)
    {
        cleaned = [];
        error = string.Empty;

        foreach (string formula in formulas)
        {
            ArgumentNullException.ThrowIfNull(formula);
            string text = formula.TrimStart();

            if (text.StartsWith('=') == true)
            {
                text = text[1..];
            }

            if (FormulaParser.Parse(text).IsFailure(out string? problem, out _, out _) == true)
            {
                error = problem;

                return false;
            }

            cleaned.Add(text);
        }

        return true;
    }
}
