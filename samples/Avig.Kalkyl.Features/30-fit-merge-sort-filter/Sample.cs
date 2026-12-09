namespace Avig.Kalkyl.Features;

/// <summary>AutoFit, merging, sorting and filtering.</summary>
public sealed class SortFilterSample : FeatureSample
{
    public override string Folder => "30-fit-merge-sort-filter";

    public override string Title => "Fitting, merging, sorting and filtering";

    public override string Description => """
        `Sort` orders rows as Excel's Sort dialog does, by several keys, with blanks last. `Filter` hides the rows
        that do not match, as a filter button does. `MergeCells` merges a block, and `AutoFitColumns` sets the
        widths as double-clicking the column edges does, measured with the fonts' widths.
        """;

    public override string ResultFile => "sales.xlsx";

    public override string ResultSheet => "Sales";

    public override string ResultRange => "A1:C7";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Sales").IsFailure(out string? error, out _, out Worksheet? sales) == true)
        {
            Console.WriteLine(error);

            return;
        }

        sales["A1"] = Cell.Of("Region").Bold();
        sales["B1"] = Cell.Of("Representative").Bold();
        sales["C1"] = Cell.Of("Amount").Bold();
        (string Region, string Representative, double Amount)[] rows = [("North", "Ada Lindqvist", 1200), ("South", "Bo Ek", 950), ("North", "Cecilia Öberg-Hansson", 400), ("East", "Dan Berg", 1800)];

        for (int row = 0; row < rows.Length; row++)
        {
            sales[row + 1, 0] = rows[row].Region;
            sales[row + 1, 1] = rows[row].Representative;
            sales[row + 1, 2] = Cell.Of(rows[row].Amount).NumberFormat("#,##0");
        }

        // By region A to Z, the largest amount first within a region; blank cells always go last, as in Excel.
        Result sorted = sales.Sort("A2:C5", new SortKey(0), new SortKey(2, Descending: true));

        sales["A6"] = Cell.Of("Total").Bold();
        sales["C6"] = Cell.FromFormula("SUM(C2:C5)").Bold().NumberFormat("#,##0");
        Result merged = sales.MergeCells("A6:B6");          // Invalid when it overlaps cells already merged
        await book.RecalculateAsync();

        // Show only the rows of 1 000 or more, as a filter button does; the others are hidden.
        Result filtered = sales.Filter(2, FilterCriteria.Where(FilterOperator.GreaterThanOrEqual, 1000));
        sales.AutoFitColumns();

        for (int row = 1; row <= 4; row++)
        {
            Console.WriteLine($"{sales[row, 0].Value}, {sales[row, 1].Value}, {sales[row, 2].Value}, hidden: {sales.IsRowHidden(row)}");
        }

        await book.SaveAsync("sales.xlsx");
        #endregion
    }
}
