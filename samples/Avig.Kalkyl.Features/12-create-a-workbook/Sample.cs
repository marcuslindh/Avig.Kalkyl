namespace Avig.Kalkyl.Features;

/// <summary>A workbook made in memory.</summary>
public sealed class CreateWorkbookSample : FeatureSample
{
    public override string Folder => "12-create-a-workbook";

    public override string Title => "Create a workbook in memory";

    public override string Description => """
        `Workbook.Create` starts an empty workbook; `AddSheet` adds sheets. A sheet is indexed by Excel's address
        (`sheet["A1"]`) or by row and column from 0 (`sheet[1, 0]` is A2). Values become cells by themselves, and
        `Cell` adds formulas and styles. `RecalculateAsync` calculates the formulas, so the saved file has their
        values for programs that do not calculate.
        """;

    public override string ResultFile => "budget.xlsx";

    public override string ResultSheet => "Budget";

    public override string ResultRange => "A1:C15";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Budget").IsFailure(out string? error, out _, out Worksheet? budget) == true)
        {
            Console.WriteLine(error);

            return;
        }

        budget["A1"] = Cell.Of("Month").Bold();
        budget["B1"] = Cell.Of("Amount").Bold();

        for (int month = 1; month <= 12; month++)
        {
            budget[month, 0] = Cell.Of(new DateOnly(2026, month, 1)).NumberFormat("yyyy-mm");   // row month, column A
            budget[month, 1] = Cell.Of(month * 1000).NumberFormat("#,##0");
        }

        budget["A14"] = Cell.Of("Total").Bold();
        budget["B14"] = Cell.FromFormula("SUM(B2:B13)").Bold().NumberFormat("#,##0");
        budget["C14"] = Cell.FromFormula("B14/12").NumberFormat("#,##0 \"a month\"");
        budget.SetColumnWidth(0, 14);
        budget.SetColumnWidth(1, 12);
        budget.SetColumnWidth(2, 14);
        budget.FreezePanes(1);
        budget.AutoFilter = true;

        if (book.AddSheet("Settings").IsSuccess(out Worksheet? settings) == true)
        {
            settings["A1"] = 0.25;
            settings.Visibility = SheetVisibility.Hidden;
        }

        RecalculationReport report = await book.RecalculateAsync();
        Console.WriteLine($"{report.Calculated} formulas, total {budget["B14"].Value}");

        Result saved = await book.SaveAsync("budget.xlsx");
        Console.WriteLine($"Saved: {saved.IsSuccess(out _, out _)}");
        #endregion
    }
}
