namespace Avig.Kalkyl.Features;

/// <summary>The formula engine.</summary>
public sealed class FormulasSample : FeatureSample
{
    public override string Folder => "15-calculate-formulas";

    public override string Title => "Calculate formulas";

    public override string Description => """
        `RecalculateAsync` calculates the formulas as Excel 365 does, with its functions,
        and reports what it could not: circular references, unknown functions and formulas it cannot read. By
        default it calculates what changed and what depends on it; `RecalculationScope.All` calculates every
        formula. `Evaluate` calculates a formula that is not in a cell.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`: Month, Amount and Target for twelve months and a total in row 14.";

    public override string ResultFile => "budget.xlsx";

    public override string ResultSheet => "Budget";

    public override string ResultRange => "A1:G14";

    public override Task PrepareAsync()
    {
        return SampleData.BudgetAsync("budget.xlsx");
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == false)
        {
            return;
        }

        sheet["F1"] = Cell.Of("Average").Bold();
        sheet["G1"] = Cell.FromFormula("ROUND(AVERAGE(B2:B13),0)");
        sheet["F2"] = Cell.Of("Best month").Bold();
        sheet["G2"] = Cell.FromFormula("INDEX(A2:A13,MATCH(MAX(B2:B13),B2:B13,0))");
        sheet["F3"] = Cell.Of("Months over target").Bold();
        sheet["G3"] = Cell.FromFormula("SUMPRODUCT(--(B2:B13>C2:C13))");
        sheet["F4"] = Cell.Of("Late").Bold();
        sheet["G4"] = Cell.FromFormula("TEXTJOIN(\", \",TRUE,FILTER(A2:A13,D2:D13=\"late\"))");
        sheet["F5"] = Cell.Of("Circle").Bold();
        sheet["G5"] = Cell.FromFormula("G5+1");                    // a circular reference
        sheet["F6"] = Cell.Of("Unknown").Bold();
        sheet["G6"] = Cell.FromFormula("NOSUCHFUNCTION(1)");
        sheet.SetColumnWidth(5, 20);
        sheet.SetColumnWidth(6, 14);

        RecalculationReport report = await book.RecalculateAsync(RecalculationScope.All);
        Console.WriteLine($"{report.Calculated} calculated; average {sheet["G1"].Value}, best {sheet["G2"].Value}, over target {sheet["G3"].Value}, late {sheet["G4"].Value}");
        Console.WriteLine("Circular: " + string.Join(", ", report.CircularReferences));
        Console.WriteLine("Unknown: " + string.Join(", ", report.UnknownFunctions));

        // A formula that is not in a cell. References without a sheet name are on `sheet`.
        if (book.Evaluate("SUM(B2:B13)*1.25", sheet).IsSuccess(out CellValue total) == true)
        {
            Console.WriteLine($"With 25 %: {total}");
        }

        await book.SaveAsync("budget.xlsx");
        #endregion
    }
}
