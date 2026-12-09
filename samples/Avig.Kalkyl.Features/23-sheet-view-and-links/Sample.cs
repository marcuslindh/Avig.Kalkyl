namespace Avig.Kalkyl.Features;

/// <summary>The sheet's view, frozen panes and links in cells.</summary>
public sealed class SheetViewSample : FeatureSample
{
    public override string Folder => "23-sheet-view-and-links";

    public override string Title => "Sheet view, frozen panes and links";

    public override string Description => """
        `SheetView` is how a sheet looks in Excel: gridlines, headings, zoom, tab colour, the selected cell and
        right-to-left. `FreezePanes` keeps the top rows and left columns in view. `AddHyperlink` makes a cell a
        link to another sheet or to the web; the cell keeps its value.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`: Month, Amount and Target for twelve months.";

    public override string ResultFile => "budget-view.xlsx";

    public override string ResultSheet => "Budget";

    public override string ResultRange => "A1:G8";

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

        Console.WriteLine($"Zoom {sheet.View.Zoom}, gridlines {sheet.View.ShowGridLines}");
        sheet.View = sheet.View with { ShowGridLines = false, Zoom = 120, TabColor = "#00B050", ActiveCell = new CellAddress(1, 1) };

        sheet.FreezePanes(1, 1);                            // the headings and the months stay in view

        // A cell that links to another sheet, and one that links to the web.
        Worksheet summary = SampleData.Check(book.AddSheet("Summary"));
        summary["A1"] = "Summary";
        sheet["F1"] = Cell.Of("Go to the summary").Underline().FontColor("#0563C1");
        sheet.AddHyperlink("F1", Hyperlink.ToCell("Summary", "A1"));
        sheet["F2"] = Cell.Of("The budget online").Underline().FontColor("#0563C1");
        sheet.AddHyperlink(new CellAddress(1, 5), Hyperlink.ToUrl("https://example.com/budget") with { Tooltip = "Opens the web page" });

        Console.WriteLine($"{sheet.FrozenRows} row and {sheet.FrozenColumns} column frozen, {sheet.Hyperlinks.Count} links");
        await book.SaveAsync("budget-view.xlsx");
        #endregion
    }
}
