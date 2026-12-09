namespace Avig.Kalkyl.Features;

/// <summary>Changing cells of an existing file.</summary>
public sealed class EditWorkbookSample : FeatureSample
{
    public override string Folder => "13-edit-a-workbook";

    public override string Title => "Edit an existing workbook";

    public override string Description => """
        `Workbook.OpenAsync` reads a file into the document model. Change cells, styles and sheets, and
        `SaveAsync` writes it back; everything the model does not know about (charts, pivot tables, macros,
        extensions of other programs) is kept as the file had it. `SetValue` changes a value and keeps the cell's
        style; assigning a `Cell` replaces value, formula and style.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`: Month, Amount and Target for twelve months and a total in row 14.";

    public override string ResultFile => "budget.xlsx";

    public override string ResultSheet => "Budget";

    public override string ResultRange => "A1:E15";

    public override Task PrepareAsync()
    {
        return SampleData.BudgetAsync("budget.xlsx");
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
        {
            Console.WriteLine(error);

            return;
        }

        if (book.Sheet("Budget").IsFailure(out string? missing, out _, out Worksheet? sheet) == true)
        {
            Console.WriteLine(missing);   // NotFound

            return;
        }

        sheet.SetValue(4, 1, 12_500);                                          // B5: the value changes, the cell keeps its style
        sheet["E1"] = Cell.Of("Over target").Bold();
        sheet["E5"] = Cell.FromFormula("B5-C5").Bold().FontColor("#C00000");   // replaces value, formula and style
        sheet.Clear(5, 3);                                                     // D6: value, formula and style gone
        sheet.SetColumnWidth(4, 12);

        Console.WriteLine($"{sheet.RowCount} rows, {sheet.ColumnCount} columns, A is {sheet.GetColumnWidth(0)} wide");

        foreach (Row row in sheet.Rows.Take(3))
        {
            Console.WriteLine($"{row.Index}: {string.Join(" | ", row.Cells.Select(cell => cell.Value.ToString()))}");
        }

        await book.RecalculateAsync();
        Console.WriteLine($"Total now {sheet["B14"].Value}");
        await book.SaveAsync("budget.xlsx");    // saving over the opened file is fine
        #endregion
    }
}
