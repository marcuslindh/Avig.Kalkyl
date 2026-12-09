namespace Avig.Kalkyl.Features;

/// <summary>Find and replace.</summary>
public sealed class FindReplaceSample : FeatureSample
{
    public override string Folder => "44-find-and-replace";

    public override string Title => "Find and replace";

    public override string Description => """
        `Find`, `FindAll` and `Replace` work as Excel's Find and Replace dialog: in formulas or in the values shown,
        in notes, with Excel's wildcards (`*`, `?`, `~`), whole cells or parts, with or without case. A replacement
        that would break a formula changes nothing and is Invalid.
        """;

    public override string ResultFile => "prices.xlsx";

    public override string ResultSheet => "Prices";

    public override string ResultRange => "A1:C5";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Prices"));
        Worksheet rates = SampleData.Check(book.AddSheet("Rates"));
        rates["A1"] = 1.1;
        sheet["A1"] = Cell.Of("Product").Bold();
        sheet["B1"] = Cell.Of("Price").Bold();
        sheet["C1"] = Cell.Of("With rate").Bold();
        string[] products = ["Chair", "Desk (old)", "Lamp (old)", "Total"];

        for (int row = 1; row <= products.Length; row++)
        {
            sheet[row, 0] = products[row - 1];
            sheet[row, 1] = row * 100;
            sheet[row, 2] = Cell.FromFormula($"B{row + 1}*Rates!A1");
        }

        // Excel's wildcards: * any characters, ? one, ~ before either to find it as itself.
        const string Outdated = "*(old)";

        foreach (CellAddress cell in sheet.FindAll(Outdated, new FindOptions { MatchEntireCell = true }))
        {
            Console.WriteLine($"Found {cell}");
        }

        if (sheet.Replace(" (old)", "").IsSuccess(out int replaced) == true)   // text in the cells, and in formulas
        {
            Console.WriteLine($"Replaced in {replaced} cells");
        }


        Worksheet prices = SampleData.Check(book.AddSheet("Prices2027"));
        prices["A1"] = 1.2;
        book.Replace("Rates!", "Prices2027!");                         // every sheet; Invalid if a formula would break
        Console.WriteLine(sheet["C2"].Formula);

        if (sheet.Find("Total", new FindOptions { LookIn = FindIn.Values, MatchCase = true }).IsSuccess(out CellAddress total) == true)
        {
            Console.WriteLine($"Total is in {total}");
        }

        await book.RecalculateAsync();
        await book.SaveAsync("prices.xlsx");
        #endregion
    }
}
