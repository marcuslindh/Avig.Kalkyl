namespace Avig.Kalkyl.Tests;

/// <summary>
/// Iterative calculation and Goal Seek. The answer key is Excel 365 via COM: with Iteration on,
/// MaxIterations 100 and MaxChange 0.001, =A1+1 was 100 after it was entered and 200 after one more
/// calculation; =B1+B3 with =B2*0.1 gave 1111.11111111111 and 111.111111111111 when calculated along
/// with a circle that never settles (all circles take part in each round), =D2*0.5+10 alone stopped at
/// 19.9993896484375 (19.6875 with MaxChange 0.5), and =F1+1 with MaxIterations 5 gave 5; H1 =H1*0.5+10+H2
/// with the counter H2 gave 216, which fixes the order of the round. Goal Seek found B1 = 0.0600698997596713
/// for =PMT(B1/12,360,-200000) to give 1200, C1 = 1.41421126252652 for =C1^2 to give 2 and D1 = 5 for
/// =D1*3+5 to give 20, and found nothing for =E1^2 to give -1.
/// </summary>
public class IterationAndGoalSeekTests
{
    private static Worksheet NewSheet(IterativeCalculation? iteration = null)
    {
        Workbook book = Workbook.Create();
        book.Iteration = iteration;
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        return sheet;
    }

    private static double Number(Worksheet sheet, string cell)
    {
        Assert.True(sheet[cell].Value.TryGetNumber(out double number));

        return number;
    }

    [Fact]
    public async Task Without_iteration_a_circle_is_zero_and_reported()
    {
        Worksheet sheet = NewSheet();
        sheet["A1"] = Cell.FromFormula("A1+1");

        RecalculationReport report = await sheet.Workbook.RecalculateAsync();

        Assert.Equal(["S!A1"], report.CircularReferences);
        Assert.Equal(0, Number(sheet, "A1"));
    }

    [Fact]
    public async Task A_circle_that_never_settles_counts_the_rounds_of_each_recalculation()
    {
        Worksheet sheet = NewSheet(new IterativeCalculation());
        sheet["A1"] = Cell.FromFormula("A1+1");
        sheet["B1"] = 1000;
        sheet["B2"] = Cell.FromFormula("B1+B3");
        sheet["B3"] = Cell.FromFormula("B2*0.1");
        sheet["C1"] = Cell.FromFormula("C2/2+1");
        sheet["C2"] = Cell.FromFormula("C1");
        sheet["E1"] = Cell.FromFormula("B2*2");

        RecalculationReport report = await sheet.Workbook.RecalculateAsync();

        Assert.Empty(report.CircularReferences);
        Assert.Equal(100, Number(sheet, "A1"));
        Assert.Equal(1111.11111111111, Number(sheet, "B2"), 1e-9);
        Assert.Equal(111.111111111111, Number(sheet, "B3"), 1e-9);
        Assert.Equal(2, Number(sheet, "C1"), 1e-12);
        Assert.Equal(2222.22222222222, Number(sheet, "E1"), 1e-9);

        await sheet.Workbook.RecalculateAsync();
        Assert.Equal(200, Number(sheet, "A1"));
    }

    [Fact]
    public async Task A_circle_alone_stops_when_it_settles()
    {
        Worksheet sheet = NewSheet(new IterativeCalculation());
        sheet["D2"] = Cell.FromFormula("D2*0.5+10");
        await sheet.Workbook.RecalculateAsync();
        Assert.Equal(19.9993896484375, Number(sheet, "D2"));

        Worksheet coarse = NewSheet(new IterativeCalculation(100, 0.5));
        coarse["D1"] = Cell.FromFormula("D1*0.5+10");
        await coarse.Workbook.RecalculateAsync();
        Assert.Equal(19.6875, Number(coarse, "D1"));

        Worksheet few = NewSheet(new IterativeCalculation(5));
        few["F1"] = Cell.FromFormula("F1+1");
        await few.Workbook.RecalculateAsync();
        Assert.Equal(5, Number(few, "F1"));

        Worksheet ordered = NewSheet(new IterativeCalculation());
        ordered["H1"] = Cell.FromFormula("H1*0.5+10+H2");
        ordered["H2"] = Cell.FromFormula("H2+1");
        await ordered.Workbook.RecalculateAsync();
        Assert.Equal(100, Number(ordered, "H2"));
        Assert.Equal(216, Number(ordered, "H1"), 1e-9);
    }

    [Fact]
    public async Task The_settings_are_saved_and_read()
    {
        Worksheet sheet = NewSheet(new IterativeCalculation(5, 0.25));
        sheet["A1"] = Cell.FromFormula("A1+1");
        using MemoryStream stream = new();
        await sheet.Workbook.SaveAsync(stream);
        Assert.Empty(TestFiles.Validate(stream));
        Assert.Contains("iterate=\"1\" iterateCount=\"5\" iterateDelta=\"0.25\"", TestFiles.ReadPart(stream, "xl/workbook.xml"));
        stream.Position = 0;
        Assert.True((await Workbook.OpenAsync(stream)).IsSuccess(out Workbook? again));
        Assert.Equal(new IterativeCalculation(5, 0.25), again.Iteration);

        again.Iteration = null;
        using MemoryStream off = new();
        await again.SaveAsync(off);
        Assert.DoesNotContain("iterate", TestFiles.ReadPart(off, "xl/workbook.xml"));
        Assert.Throws<ArgumentOutOfRangeException>(() => new IterativeCalculation(0));
        Assert.Throws<ArgumentOutOfRangeException>(() => new IterativeCalculation(100, -1));
    }

    [Fact]
    public async Task Goal_seek_finds_what_Excel_finds()
    {
        Worksheet sheet = NewSheet();
        sheet["B1"] = 0.05;
        sheet["B2"] = Cell.FromFormula("PMT(B1/12,360,-200000)");
        sheet["C1"] = 1;
        sheet["C2"] = Cell.FromFormula("C1^2");
        sheet["D2"] = Cell.FromFormula("D1*3+5");
        await sheet.Workbook.RecalculateAsync();

        Assert.True((await sheet.GoalSeekAsync("B2", 1200, "B1")).IsSuccess(out double rate));
        Assert.True((await sheet.GoalSeekAsync("C2", 2, "C1")).IsSuccess(out double root));
        Assert.True((await sheet.GoalSeekAsync("D2", 20, "D1")).IsSuccess(out double linear));

        Assert.Equal(0.0600698997596713, rate, 1e-5);
        Assert.Equal(rate, Number(sheet, "B1"));
        Assert.Equal(1200, Number(sheet, "B2"), 0.001);
        Assert.Equal(1.41421126252652, root, 1e-3);
        Assert.Equal(2, Number(sheet, "C2"), 0.001);
        Assert.Equal(5, linear, 1e-6);
    }

    [Fact]
    public async Task Goal_seek_without_an_answer_puts_the_value_back()
    {
        Worksheet sheet = NewSheet();
        sheet["E1"] = Cell.Of(1).Bold();
        sheet["E2"] = Cell.FromFormula("E1^2");
        sheet["F1"] = "text";

        Assert.Equal(ResultStatus.Invalid, (await sheet.GoalSeekAsync("E2", -1, "E1")).Status);

        Assert.Equal((CellValue)1, sheet["E1"].Value);
        Assert.True(sheet["E1"].Style.Bold);
        Assert.Equal(ResultStatus.Invalid, (await sheet.GoalSeekAsync("E1", 1, "E2")).Status);
        Assert.Equal(ResultStatus.Invalid, (await sheet.GoalSeekAsync("E2", 1, "E2")).Status);
        Assert.Equal(ResultStatus.Invalid, (await sheet.GoalSeekAsync("E2", 1, "F1")).Status);
    }
}
