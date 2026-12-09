using System.Globalization;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// AutoFill as Excel's fill handle. The answer key is Excel 365 (Swedish) via COM: Range.AutoFill with
/// the default type from each source to nine cells, and the values read back (Value2, dates as
/// yyyy-MM-dd). The day and month lists are the workbook culture's, so those cases run in sv-SE.
/// </summary>
public class AutoFillTests
{
    private static Worksheet NewSheet(string culture = "en-US")
    {
        Workbook book = Workbook.Create();
        book.Culture = CultureInfo.GetCultureInfo(culture);
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        return sheet;
    }

    private static string Show(Cell cell)
    {
        if (cell.Formula is not null)
        {
            return "=" + cell.Formula;
        }

        if (cell.Value.TryGetDate(out DateTime date) == true)
        {
            return date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
        }

        if (cell.Value.TryGetNumber(out double number) == true)
        {
            return number.ToString("G15", CultureInfo.InvariantCulture);
        }

        if (cell.Value.TryGetBool(out bool flag) == true)
        {
            return flag.ToString();
        }

        return cell.Value.ToString();
    }

    /// <summary>Puts the examples in A1 down, fills to A9 and gives the nine cells as Excel's output line.</summary>
    private static string Fill(Worksheet sheet, params CellValue[] examples)
    {
        for (int row = 0; row < examples.Length; row++)
        {
            sheet.SetValue(row, 0, examples[row]);
        }

        Assert.True(sheet.AutoFill(new CellRange(0, 0, examples.Length - 1, 0), new CellRange(0, 0, 8, 0)).IsSuccess(out _, out _));

        return string.Join(" | ", Enumerable.Range(0, 9).Select(row => Show(sheet[row, 0])));
    }

    private static CellValue Day(int year, int month, int day)
    {
        return CellValue.Date(new DateTime(year, month, day));
    }

    [Fact]
    public void Numbers_are_copied_alone_and_follow_their_line_together()
    {
        Assert.Equal("1 | 1 | 1 | 1 | 1 | 1 | 1 | 1 | 1", Fill(NewSheet(), 1));
        Assert.Equal("1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9", Fill(NewSheet(), 1, 2));
        Assert.Equal("1 | 2 | 4 | 5.33333333333333 | 6.83333333333333 | 8.33333333333333 | 9.83333333333333 | 11.3333333333333 | 12.8333333333333", Fill(NewSheet(), 1, 2, 4));
        Assert.Equal("1.5 | 1.5 | 1.5 | 1.5 | 1.5 | 1.5 | 1.5 | 1.5 | 1.5", Fill(NewSheet(), 1.5));
        Assert.Equal("True | True | True | True | True | True | True | True | True", Fill(NewSheet(), true));
        Assert.Equal("x | x | x | x | x | x | x | x | x", Fill(NewSheet(), "x"));
    }

    [Fact]
    public void Dates_count_days_weeks_months_and_years()
    {
        Assert.Equal("2026-01-31 | 2026-02-01 | 2026-02-02 | 2026-02-03 | 2026-02-04 | 2026-02-05 | 2026-02-06 | 2026-02-07 | 2026-02-08", Fill(NewSheet(), Day(2026, 1, 31)));
        Assert.Equal("2026-01-31 | 2026-02-28 | 2026-03-31 | 2026-04-30 | 2026-05-31 | 2026-06-30 | 2026-07-31 | 2026-08-31 | 2026-09-30", Fill(NewSheet(), Day(2026, 1, 31), Day(2026, 2, 28)));
        Assert.Equal("2026-01-15 | 2026-01-22 | 2026-01-29 | 2026-02-05 | 2026-02-12 | 2026-02-19 | 2026-02-26 | 2026-03-05 | 2026-03-12", Fill(NewSheet(), Day(2026, 1, 15), Day(2026, 1, 22)));
        Assert.Equal("2024-01-01 | 2025-01-01 | 2026-01-01 | 2027-01-01 | 2028-01-01 | 2029-01-01 | 2030-01-01 | 2031-01-01 | 2032-01-01", Fill(NewSheet(), Day(2024, 1, 1), Day(2025, 1, 1)));
        Assert.Equal("2026-01-31 | 2026-03-31 | 2026-05-31 | 2026-07-31 | 2026-09-30 | 2026-11-30 | 2027-01-31 | 2027-03-31 | 2027-05-31", Fill(NewSheet(), Day(2026, 1, 31), Day(2026, 3, 31)));
        Assert.Equal("2026-01-01 | 2026-01-02 | 2026-01-04 | 2026-01-01 | 2026-01-02 | 2026-01-04 | 2026-01-01 | 2026-01-02 | 2026-01-04", Fill(NewSheet(), Day(2026, 1, 1), Day(2026, 1, 2), Day(2026, 1, 4)));
    }

    [Fact]
    public void Text_with_a_number_at_the_end_counts_on()
    {
        Assert.Equal("Item 1 | Item 2 | Item 3 | Item 4 | Item 5 | Item 6 | Item 7 | Item 8 | Item 9", Fill(NewSheet(), "Item 1"));
        Assert.Equal("Item 1 | Item 3 | Item 5 | Item 7 | Item 9 | Item 11 | Item 13 | Item 15 | Item 17", Fill(NewSheet(), "Item 1", "Item 3"));
        Assert.Equal("Item1 | Item2 | Item3 | Item4 | Item5 | Item6 | Item7 | Item8 | Item9", Fill(NewSheet(), "Item1"));
        Assert.Equal("Week 52 | Week 53 | Week 54 | Week 55 | Week 56 | Week 57 | Week 58 | Week 59 | Week 60", Fill(NewSheet(), "Week 52"));
        Assert.Equal("Item 01 | Item 02 | Item 03 | Item 04 | Item 05 | Item 06 | Item 07 | Item 08 | Item 09", Fill(NewSheet(), "Item 01"));
        Assert.Equal("Q1 | Q2 | Q3 | Q4 | Q5 | Q6 | Q7 | Q8 | Q9", Fill(NewSheet(), "Q1"));
        Assert.Equal("Item 9 | Item 7 | Item 5 | Item 3 | Item 1 | Item 1 | Item 3 | Item 5 | Item 7", Fill(NewSheet(), "Item 9", "Item 7"));
        Assert.Equal("Item 1 | Item 4 | Item 5 | Item 1 | Item 4 | Item 5 | Item 1 | Item 4 | Item 5", Fill(NewSheet(), "Item 1", "Item 4", "Item 5"));
        Assert.Equal("1st | 1st | 1st | 1st | 1st | 1st | 1st | 1st | 1st", Fill(NewSheet(), "1st"));
        Assert.Equal("A1B | A1B | A1B | A1B | A1B | A1B | A1B | A1B | A1B", Fill(NewSheet(), "A1B"));
        Assert.Equal("12 | 13 | 14 | 15 | 16 | 17 | 18 | 19 | 20", Fill(NewSheet(), "12"));
    }

    [Fact]
    public void Day_and_month_names_go_round_their_list_in_the_workbooks_language()
    {
        Assert.Equal("Jan | Feb | Mar | Apr | Maj | Jun | Jul | Aug | Sep", Fill(NewSheet("sv-SE"), "Jan"));
        Assert.Equal("maj | juni | juli | augusti | september | oktober | november | december | januari", Fill(NewSheet("sv-SE"), "maj"));
        Assert.Equal("MAJ | JUNI | JULI", string.Join(" | ", Fill(NewSheet("sv-SE"), "MAJ").Split(" | ").Take(3)));
        Assert.Equal("Jan | Mar | Maj | Jul | Sep | Nov | Jan | Mar | Maj", Fill(NewSheet("sv-SE"), "Jan", "Mar"));
        Assert.Equal("dec | jan | feb", string.Join(" | ", Fill(NewSheet("sv-SE"), "dec").Split(" | ").Take(3)));
        Assert.Equal("January | January | January | January | January | January | January | January | January", Fill(NewSheet("sv-SE"), "January"));
        Assert.Equal("MONDAY | TUESDAY | WEDNESDAY | THURSDAY | FRIDAY | SATURDAY | SUNDAY | MONDAY | TUESDAY", Fill(NewSheet(), "MONDAY"));
    }

    [Fact]
    public void A_pattern_of_runs_repeats_and_each_run_counts_on()
    {
        Assert.Equal("a | 5 | a | 6 | a | 7 | a | 8 | a", Fill(NewSheet(), "a", 5));
        Assert.Equal("a | Item 1 | a | Item 2 | a | Item 3 | a | Item 4 | a", Fill(NewSheet(), "a", "Item 1"));
        Assert.Equal("1 | a | 3 | 2 | a | 4 | 3 | a | 5", Fill(NewSheet(), 1, "a", 3));
        Assert.Equal("5 | 2026-01-01 | 6 | 2026-01-02 | 7 | 2026-01-03 | 8 | 2026-01-04 | 9", Fill(NewSheet(), 5, Day(2026, 1, 1)));
        Assert.Equal("Item 1 | Item 2 | x | Item 3 | Item 4 | x | Item 5 | Item 6 | x", Fill(NewSheet(), "Item 1", "Item 2", "x"));
        Assert.Equal("1 | 2 | a | 3 | 4 | a | 5 | 6 | a", Fill(NewSheet(), 1, 2, "a"));
        Assert.Equal("Item 1 | Week 3 | Item 2 | Week 4 | Item 3 | Week 5 | Item 4 | Week 6 | Item 5", Fill(NewSheet(), "Item 1", "Week 3"));
        Assert.Equal("Jan | x | Feb | x | Mar | x | Apr | x | Maj", Fill(NewSheet("sv-SE"), "Jan", "x"));
    }

    [Fact]
    public void Formulas_move_and_a_fill_goes_up_and_sideways()
    {
        Worksheet sheet = NewSheet();
        sheet["Z1"] = Cell.FromFormula("A1*2");
        Assert.True(sheet.AutoFill("Z1", "Z1:Z4").IsSuccess(out _, out _));
        Assert.Equal("A4*2", sheet["Z4"].Formula);

        sheet["O1"] = 2;
        sheet["O2"] = Cell.FromFormula("O1+1");
        Assert.True(sheet.AutoFill("O1:O2", "O1:O6").IsSuccess(out _, out _));
        Assert.Equal(["2", "=O1+1", "3", "=O3+1", "4", "=O5+1"], Enumerable.Range(0, 6).Select(row => Show(sheet[row, 14])));

        sheet["BA6"] = 5;
        sheet["BA7"] = 7;
        Assert.True(sheet.AutoFill("BA6:BA7", "BA1:BA7").IsSuccess(out _, out _));
        Assert.Equal(["-5", "-3", "-1", "1", "3", "5", "7"], Enumerable.Range(0, 7).Select(row => Show(sheet[row, 52])));

        Worksheet months = NewSheet("sv-SE");
        months["F6"] = Day(2026, 1, 31);
        months["F7"] = Day(2026, 2, 28);
        Assert.True(months.AutoFill("F6:F7", "F1:F7").IsSuccess(out _, out _));
        Assert.Equal(["2025-08-31", "2025-09-30", "2025-10-31", "2025-11-30", "2025-12-31"], Enumerable.Range(0, 5).Select(row => Show(months[row, 5])));
        months["A8"] = "Item 2";
        Assert.True(months.AutoFill("A8", "A1:A8").IsSuccess(out _, out _));
        Assert.Equal("Item 5 | Item 4 | Item 3 | Item 2 | Item 1 | Item 0 | Item 1 | Item 2", string.Join(" | ", Enumerable.Range(0, 8).Select(row => Show(months[row, 0]))));

        months["A20"] = "Jan";
        months["B20"] = Cell.FromFormula("A20");
        Assert.True(months.AutoFill("A20:B20", "A20:F20").IsSuccess(out _, out _));
        Assert.Equal(["Jan", "=A20", "Feb", "=C20", "Mar", "=E20"], Enumerable.Range(0, 6).Select(column => Show(months[19, column])));

        months["A30"] = 1;
        months["B30"] = "Item 1";
        months["A31"] = 3;
        months["B31"] = "Item 2";
        Assert.True(months.AutoFill("A30:B31", "A30:B34").IsSuccess(out _, out _));
        Assert.Equal(["1/Item 1", "3/Item 2", "5/Item 3", "7/Item 4", "9/Item 5"], Enumerable.Range(29, 5).Select(row => Show(months[row, 0]) + "/" + Show(months[row, 1])));
    }

    [Fact]
    public void Styles_repeat_and_a_wrong_destination_is_refused()
    {
        Worksheet sheet = NewSheet();
        sheet["A1"] = Cell.Of(1).Bold();
        sheet["A2"] = 2;

        Assert.True(sheet.AutoFill("A1:A2", "A1:A5").IsSuccess(out _, out _));

        Assert.True(sheet["A3"].Style.Bold);
        Assert.False(sheet["A4"].Style.Bold);
        Assert.True(sheet["A5"].Style.Bold);
        Assert.Equal(ResultStatus.Invalid, sheet.AutoFill("A1:A2", "B1:B5").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.AutoFill("A1:A2", "A1:B5").Status);
    }
}
