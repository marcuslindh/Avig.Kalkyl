namespace Avig.Kalkyl.Features;

/// <summary>Row heights, grouping, hiding, inserting rows and notes.</summary>
public sealed class LayoutSample : FeatureSample
{
    public override string Folder => "28-rows-columns-and-notes";

    public override string Title => "Rows, columns and notes";

    public override string Description => """
        Rows and columns get heights, widths, hidden and outline levels (Data, Group). `InsertRows`, `DeleteRows`,
        `InsertColumns` and `DeleteColumns` move the cells and everything that points to them, as Excel does:
        formulas on every sheet, names, tables, merged cells, rules, charts and notes. `AddNote` adds a note, the
        yellow box of Review, New Note.
        """;

    public override string ResultFile => "budget-layout.xlsx";

    public override string ResultSheet => "Budget";

    public override string ResultRange => "A1:D9";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Budget").IsFailure(out string? error, out _, out Worksheet? budget) == true)
        {
            Console.WriteLine(error);

            return;
        }

        budget["A1"] = Cell.Of("Item").Bold();
        budget["B1"] = Cell.Of("Amount").Bold();
        string[] items = ["Rent", "Power", "Phone", "Travel"];

        for (int row = 0; row < items.Length; row++)
        {
            budget[row + 1, 0] = items[row];
            budget[row + 1, 1] = (row + 1) * 1000;
            budget[row + 1, 2] = "internal";
        }

        budget["A6"] = Cell.Of("Total").Bold();
        budget["B6"] = Fx.Sum(Fx.Ref("B2:B5"));
        budget.SetRowHeight(0, 28);                         // points
        budget.SetColumnWidth(0, 18);
        budget.GroupRows(1, 4);                             // the items get an outline bar, as Data, Group does
        budget.SetColumnHidden(2, true);

        if (budget.AddNote("B6", new Note("Checked against the ledger") { Author = "Finance" }).IsFailure(out error, out _) == true)
        {
            Console.WriteLine(error);                       // a cell has one note

            return;
        }

        // Insert a row among the items: the cells below move down, and SUM(B2:B5) grows to SUM(B2:B6).
        if (budget.InsertRows(4).IsFailure(out error, out _) == true)
        {
            Console.WriteLine(error);

            return;
        }

        budget["A5"] = "Insurance";
        budget["B5"] = 500;
        await book.RecalculateAsync();
        Console.WriteLine($"{budget["B7"].Formula} = {budget["B7"].Value}; the note is on {budget.Notes[0].Cell}");
        await book.SaveAsync("budget-layout.xlsx");
        #endregion
    }
}
