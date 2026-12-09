namespace Avig.Kalkyl.Features;

/// <summary>Renaming, hiding and removing sheets.</summary>
public sealed class SheetsSample : FeatureSample
{
    public override string Folder => "14-rename-and-remove-sheets";

    public override string Title => "Rename, hide and remove sheets";

    public override string Description => """
        `Rename` gives a sheet a new name as renaming the tab in Excel does: formulas, defined names and charts that
        refer to it follow. `RemoveSheet` takes one away, and formulas that pointed to it become `#REF!`, as in
        Excel. `Visibility` hides a sheet, or makes it "very hidden" so that only a program can show it again.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`, with the sheet Budget.";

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

        Worksheet notes = SampleData.Check(book.AddSheet("Notes"));
        notes["A1"] = Cell.FromFormula("Budget!B2*2");
        Worksheet scratch = SampleData.Check(book.AddSheet("Scratch"));
        scratch["A1"] = 1;

        Result renamed = sheet.Rename("Budget 2027");        // Conflict when another sheet has the name
        Console.WriteLine($"Renamed: {renamed.IsSuccess(out _, out _)}, the formula is now {notes["A1"].Formula}");

        notes.Visibility = SheetVisibility.Hidden;
        Result removed = book.RemoveSheet("Scratch");         // Invalid for the last sheet, or one with a pivot table
        Console.WriteLine($"Removed: {removed.IsSuccess(out _, out _)}");

        foreach (Worksheet each in book.Sheets)
        {
            Console.WriteLine($"{each.Index}: {each.Name} ({each.Visibility})");
        }

        await book.SaveAsync("budget.xlsx");
        #endregion
    }
}
