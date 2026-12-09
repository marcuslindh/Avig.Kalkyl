namespace Avig.Kalkyl.Tests;

/// <summary>
/// Changing the conditional formats and data validations of a sheet, the file's own included. The
/// answer key is Excel 365 via COM: on a file of its own (cellIs, colour scale, expression and data bar
/// rules, a list and a whole-number validation) the same changes, with a row inserted after them, opened
/// without repair, and Excel read FormatConditions B3:B21 =7, A3:A11 =$B3&gt;8 and a data bar on E3:E6
/// (its x14 twin moved with it), the list A,B,C on D3:D21 and the limits 2 and 20 on F3:F11.
/// </summary>
public class RuleEditTests
{
    private static readonly Style Red = new() { Background = "#FF0000" };

    /// <summary>A workbook with rules, saved and opened again, so that the rules are the file's.</summary>
    private static async Task<Worksheet> OpenedAsync()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        for (int row = 1; row < 10; row++)
        {
            sheet[row, 1] = row;
        }

        sheet.AddConditionalFormat("B2:B10", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 5, Red));
        sheet.AddConditionalFormat("C2:C10", ConditionalFormat.ColorScale("#F8696B", "#63BE7B"));
        sheet.AddConditionalFormat("A2:A10", ConditionalFormat.WhenFormula("$B2>5", Red));
        sheet.AddConditionalFormat("E2:E10", ConditionalFormat.DataBar("#638EC6"));
        sheet.AddDataValidation("D2:D10", DataValidation.List("Yes", "No"));
        sheet.AddDataValidation("F2:F10", DataValidation.Between(ValidationType.WholeNumber, 1, 10));

        return (await ReopenAsync(book)).Sheets[0];
    }

    private static async Task<Workbook> ReopenAsync(Workbook book)
    {
        using MemoryStream stream = new();
        await book.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? opened));

        return opened;
    }

    private static string Formats(Worksheet sheet)
    {
        return string.Join(" | ", sheet.ConditionalFormats.Select(info => $"{info.Ranges} {info.Type} [{string.Join(";", info.Formulas)}]"));
    }

    private static string Validations(Worksheet sheet)
    {
        return string.Join(" | ", sheet.DataValidations.Select(info => $"{info.Ranges} {info.Type} {info.Formula1} {info.Formula2}".TrimEnd()));
    }

    [Fact]
    public async Task The_files_rules_change_in_turn_with_rows_inserted_after()
    {
        Worksheet sheet = await OpenedAsync();
        int bars = sheet.ConditionalFormats.Count(info => info.Type == "dataBar");

        Assert.True(sheet.SetConditionalFormatFormulas(0, "7").IsSuccess(out _, out _));
        Assert.True(sheet.SetConditionalFormatRange(0, "B2:B20").IsSuccess(out _, out _));
        Assert.True(sheet.RemoveConditionalFormat(1).IsSuccess(out _, out _));
        Assert.True(sheet.SetConditionalFormatFormulas(1, "=$B2>8").IsSuccess(out _, out _));
        Assert.True(sheet.SetConditionalFormatRange(2, "E2:E5").IsSuccess(out _, out _));
        Assert.True(sheet.SetDataValidationFormulas(0, "\"A,B,C\"").IsSuccess(out _, out _));
        Assert.True(sheet.SetDataValidationRange(0, "D2:D20").IsSuccess(out _, out _));
        Assert.True(sheet.SetDataValidationFormulas(1, "2", "20").IsSuccess(out _, out _));
        Assert.True(sheet.InsertRows(0).IsSuccess(out _, out _));

        string expected = "B3:B21 cellIs [7] | A3:A11 expression [$B3>8]" + string.Concat(Enumerable.Repeat(" | E3:E6 dataBar []", bars));
        Assert.Equal(expected, Formats(sheet));
        Assert.Equal("D3:D21 list \"A,B,C\" | F3:F11 whole 2 20", Validations(sheet));

        Worksheet again = (await ReopenAsync(sheet.Workbook)).Sheets[0];
        Assert.Equal(expected, Formats(again));
        Assert.Equal(Validations(sheet), Validations(again));
    }

    [Fact]
    public async Task Rules_added_in_the_model_change_too_and_a_validation_is_taken_away()
    {
        Worksheet sheet = await OpenedAsync();
        sheet.AddConditionalFormat("H2:H5", ConditionalFormat.WhenBetween(1, 3, Red));
        sheet.AddDataValidation("H2:H5", DataValidation.Custom("H2>0"));
        int added = sheet.ConditionalFormats.Count - 1;

        Assert.True(sheet.SetConditionalFormatFormulas(added, "2", "4").IsSuccess(out _, out _));
        Assert.True(sheet.SetConditionalFormatRange(added, "H2:H9").IsSuccess(out _, out _));
        Assert.True(sheet.SetDataValidationFormulas(2, "H2>1").IsSuccess(out _, out _));
        Assert.True(sheet.RemoveDataValidation(1).IsSuccess(out _, out _));

        Assert.EndsWith("H2:H9 cellIs [2;4]", Formats(sheet));
        Assert.Equal("D2:D10 list \"Yes,No\" | H2:H5 custom H2>1", Validations(sheet));
        Worksheet again = (await ReopenAsync(sheet.Workbook)).Sheets[0];
        Assert.Equal(Validations(sheet), Validations(again));
    }

    [Fact]
    public async Task What_cannot_be_changed_is_refused()
    {
        Worksheet sheet = await OpenedAsync();

        Assert.Equal(ResultStatus.NotFound, sheet.RemoveConditionalFormat(99).Status);
        Assert.Equal(ResultStatus.NotFound, sheet.SetDataValidationRange(-1, "A1").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.SetConditionalFormatRange(0, "not a range").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.SetConditionalFormatFormulas(0, "1+").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.SetDataValidationRange(0, "F5:F6").Status);
    }
}
