namespace Avig.Kalkyl.Features;

/// <summary>Formulas built in C# with Fx.</summary>
public sealed class FxSample : FeatureSample
{
    public override string Folder => "17-typed-formulas-fx";

    public override string Title => "Formulas in C# with Fx";

    public override string Description => """
        `Fx` has a method for every function, with Excel's arguments and types, so a formula is checked by the
        compiler: `Fx.Round("x", 0)` does not compile. References are quoted for you, operators work on the
        typed values, and LET and LAMBDA take C# lambdas. A formula written as text is checked by the analyzer
        that comes with the package (KALK010–KALK012), and a refactoring turns it into `Fx`.
        """;

    public override string ResultFile => "fx.xlsx";

    public override string ResultSheet => "Summary";

    public override string ResultRange => "A1:F4";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Sales 2026").IsFailure(out string? error, out _, out Worksheet? sales) == true
            || book.AddSheet("Summary").IsFailure(out error, out _, out Worksheet? summary) == true)
        {
            Console.WriteLine(error);

            return;
        }

        string[] regions = ["East", "West", "East", "North"];

        for (int row = 0; row < regions.Length; row++)
        {
            sales[row, 0] = regions[row];
            sales[row, 1] = (row + 1) * 10;
        }

        FxReference region = Fx.Ref(sales, "A1:A4");                        // 'Sales 2026'!A1:A4, quoted for you
        FxReference amount = Fx.Ref(sales, "B1:B4");

        summary["A1"] = Fx.Sort(Fx.Unique(region));                          // SORT(UNIQUE('Sales 2026'!A1:A4))
        summary["B1"] = Fx.SumIfs(amount, region, Fx.Ref("A1").Spill());     // SUMIFS(…,A1#): one sum per region
        summary["C1"] = Fx.If(Fx.Ref("B1") > 30, "high", "low");
        summary["D1"] = Fx.Round(Fx.Sum(amount) * 1.25, 0);
        summary["E1"] = Fx.Let(Fx.Sum(amount), total => total / Fx.Count(amount));
        summary["F1"] = Fx.Map(amount, value => value * 2);                  // MAP(…,LAMBDA(x_1,x_1*2))

        await book.RecalculateAsync();
        Console.WriteLine(summary["B1"].Formula);
        Console.WriteLine(summary["F1"].Formula);
        Console.WriteLine($"{summary["A2"].Value} {summary["B2"].Value} {summary["D1"].Value} {summary["E1"].Value}");
        await book.SaveAsync("fx.xlsx");
        #endregion
    }
}
