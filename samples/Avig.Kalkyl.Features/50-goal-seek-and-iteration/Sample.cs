namespace Avig.Kalkyl.Features;

/// <summary>Goal Seek and iterative calculation.</summary>
public sealed class GoalSeekSample : FeatureSample
{
    public override string Folder => "50-goal-seek-and-iteration";

    public override string Title => "Goal Seek and iterative calculation";

    public override string Description => """
        `GoalSeekAsync` is What-If Analysis, Goal Seek: it changes one cell until a formula gives the value you want.
        `Workbook.Iteration` turns on iterative calculation, so a circular reference settles in rounds as Excel's
        File, Options, Formulas, Enable iterative calculation does; it is saved in the file.
        """;

    public override string ResultFile => "loan.xlsx";

    public override string ResultSheet => "Loan";

    public override string ResultRange => "A1:E3";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Loan").IsFailure(out _, out _, out Worksheet? loan) == true)
        {
            return;
        }

        loan["A1"] = "Rate";
        loan["B1"] = Cell.Of(0.05).NumberFormat("0.00%");    // the yearly rate
        loan["A2"] = "Payment";
        loan["B2"] = Cell.FromFormula("PMT(B1/12,360,-200000)").NumberFormat("#,##0.00");

        // What rate gives a payment of 1 200 a month? The rate stays in B1.
        if ((await loan.GoalSeekAsync("B2", 1200, "B1")).IsSuccess(out double rate) == true)
        {
            Console.WriteLine($"Rate {rate:P2}");
        }

        // A circle (fee = 2 % of the total, which includes the fee) settles with iterative calculation.
        book.Iteration = new IterativeCalculation(MaxIterations: 100, MaxChange: 0.001);
        loan["D1"] = "Amount";
        loan["E1"] = 1000;
        loan["D2"] = "Fee";
        loan["E2"] = Cell.FromFormula("E3*0.02").NumberFormat("0.00");
        loan["D3"] = "Total";
        loan["E3"] = Cell.FromFormula("E1+E2").NumberFormat("0.00");
        await book.RecalculateAsync();
        if (loan["E3"].TryGetNumber(out double total) == true)
        {
            Console.WriteLine($"Total with the fee: {total:0.00}");
        }

        await book.SaveAsync("loan.xlsx");
        #endregion
    }
}
