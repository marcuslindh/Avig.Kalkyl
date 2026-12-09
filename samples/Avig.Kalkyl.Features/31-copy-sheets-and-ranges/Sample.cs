namespace Avig.Kalkyl.Features;

/// <summary>Copying sheets and ranges.</summary>
public sealed class CopySample : FeatureSample
{
    public override string Folder => "31-copy-sheets-and-ranges";

    public override string Title => "Copy sheets and ranges";

    public override string Description => """
        `CopySheet` copies a sheet with everything it has, as Move or Copy, Create a copy does: cells, styles,
        rules, charts, pictures, tables (with new names) and the sheet's own names. `CopyRange` is Copy and Paste:
        relative references move with the cells, absolute ones stay.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`: Month, Amount and Target for twelve months and a total in row 14.";

    public override string ResultFile => "budget.xlsx";

    public override string ResultSheet => "Budget 2028";

    public override string ResultRange => "A1:H15";

    public override Task PrepareAsync()
    {
        return SampleData.BudgetAsync("budget.xlsx");
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Budget").IsSuccess(out Worksheet? budget) == false)
        {
            return;
        }

        // A copy with everything the sheet has, last in the workbook.
        if (book.CopySheet(budget, "Budget 2028").IsFailure(out error, out _, out Worksheet? next) == true)
        {
            Console.WriteLine(error);                       // the name is taken, or the sheet holds a pivot table

            return;
        }

        // Copy and Paste: relative references move with the cells, absolute ones stay.
        Result pasted = next.CopyRange("A1:C14", next, "F1");
        next["G2"] = 2600;
        await book.RecalculateAsync();
        Console.WriteLine($"{string.Join(", ", book.Sheets.Select(sheet => sheet.Name))}; G14 = {next["G14"].Formula} = {next["G14"].Value}");
        await book.SaveAsync("budget.xlsx");
        #endregion
    }
}
