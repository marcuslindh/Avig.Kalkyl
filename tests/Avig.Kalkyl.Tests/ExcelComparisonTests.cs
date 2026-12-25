using System.Globalization;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// What random formulas compared with Excel 365 showed (tools/Avig.Kalkyl.Fuzz/compare-with-excel.ps1). Every expected
/// value is Excel's.
/// </summary>
public class ExcelComparisonTests
{
    [Theory]
    [InlineData("EDATE(A1:A3,1)", "#VALUE!")]
    [InlineData("SUM(EDATE(+A1:A3,1))", "99")]
    [InlineData("DEC2HEX(A1:A3)", "#VALUE!")]
    [InlineData("ISREF(+A1)&\"\"", "FALSE")]
    [InlineData("REPLACE(\"abc\",1,32767,\"b\")", "b")]
    [InlineData("REPLACE(\"abc\",1,32768,\"b\")", "#VALUE!")]
    [InlineData("MAP(1,2,LAMBDA(x,y,x+y))", "#VALUE!")]
    [InlineData("MAP(1,LAMBDA(x,x+1))", "2")]
    [InlineData("INDEX(MAP({1,2},{3},LAMBDA(x,y,x+y)),2)", "#N/A")]
    [InlineData("ISEVEN(A1:A3)", "#VALUE!")]
    [InlineData("ERF(A1:A3)", "#VALUE!")]
    [InlineData("DEC2HEX(-2.5,1000000)", "#NUM!")]
    [InlineData("DEC2HEX(-2,1)", "FFFFFFFFFE")]
    [InlineData("STDEVA({\"a\",\"b\"})", "#DIV/0!")]
    [InlineData("VARA({TRUE,1,5})", "8")]
    [InlineData("AVERAGEA({\"a\",1,2})", "1")]
    [InlineData("AVERAGEA({TRUE,3})", "3")]
    [InlineData("MAXA({\"a\",-1})", "-1")]
    [InlineData("GCD(C1:C2,4)", "#VALUE!")]
    [InlineData("LCM({\"a\",4})", "#VALUE!")]
    [InlineData("COMBINA(0.5,3)", "#NUM!")]
    [InlineData("COMBINA(0,0)", "1")]
    [InlineData("ROUND(1E+300,10)", "1E+300")]
    [InlineData("ROUNDUP(1E+300,10)", "1E+300")]
    [InlineData("ROUNDDOWN(1E+300,10)", "1E+300")]
    [InlineData("FIXED(1E+300,1)", "#VALUE!")]
    [InlineData("LEN(FIXED(1E+254,0,TRUE))", "255")]
    [InlineData("SKEW.P(1,5)", "#DIV/0!")]
    [InlineData("Z.TEST(5,4,3)", "#DIV/0!")]
    [InlineData("PMT(2,1000,8)", "-16")]
    [InlineData("PMT(2,1000,8,3,1)", "-5.33333333333333")]
    [InlineData("ROWS(WRAPCOLS({1;2;3},365))", "3")]
    [InlineData("ROWS(ISFORMULA(A1:A3))", "3")]
    [InlineData("N(A2:B4)", "2")]
    [InlineData("COLUMNS(N({5,6}))", "2")]
    [InlineData("INDEX(CHOOSE({1,9,2},5,6,7),3)", "6")]
    public async Task A_formula_gives_what_Excel_gives(string formula, string expected)
    {
        Assert.Equal(expected, await CalculateAsync(formula, "en-US"));
    }

    /// <summary>Excel writes a number in a text with the separators of the computer's settings, here Swedish.</summary>
    [Theory]
    [InlineData("1.5&\"\"", "1,5")]
    [InlineData("CONCATENATE(1.5,100)", "1,5100")]
    [InlineData("TEXTJOIN(\"-\",TRUE,-2.5,0.25)", "-2,5-0,25")]
    [InlineData("LEN(0.05)&LOWER(0.95)", "40,95")]
    [InlineData("FIXED(1234567.5)", "1 234 567,50")]
    [InlineData("FIXED(0.05,20)", "0,05000000000000000000")]
    [InlineData("DOLLAR(-1234.5)", "-1 234,50 kr")]
    [InlineData("NUMBERVALUE(0.95)", "0,95")]
    [InlineData("NUMBERVALUE(\"1 234,5\")", "1234,5")]
    [InlineData("VALUETOTEXT(0.05)", "0,05")]
    [InlineData("ARRAYTOTEXT({1,4.5})", "1; 4,5")]
    [InlineData("ARRAYTOTEXT({1,4.5;2,\"a\"},1)", "{1\\4,5;2\\\"a\"}")]
    public async Task A_number_in_a_text_has_the_separators_of_the_culture(string formula, string expected)
    {
        Assert.Equal(expected, await CalculateAsync(formula, "sv-SE"));
    }

    private static async Task<string> CalculateAsync(string formula, string culture)
    {
        Workbook book = Workbook.Create();
        book.Culture = CultureInfo.GetCultureInfo(culture);
        Assert.True(book.AddSheet("Data").IsSuccess(out Worksheet? sheet));

        for (int row = 0; row < 3; row++)
        {
            sheet[row, 0] = row + 1;
        }

        sheet["C1"] = "apple";
        sheet["J1"] = Cell.FromFormula(formula);
        await book.RecalculateAsync(RecalculationScope.All);
        CellValue value = sheet["J1"].Value;

        if (value.TryGetError(out string? code) == true)
        {
            return code;
        }

        if (value.TryGetNumber(out double number) == true)
        {
            return number.ToString("G15", book.Culture);
        }

        Assert.True(value.TryGetText(out string? text));

        return text;
    }
}
