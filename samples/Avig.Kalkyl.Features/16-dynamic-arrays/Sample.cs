namespace Avig.Kalkyl.Features;

/// <summary>Formulas that spill.</summary>
public sealed class DynamicArraysSample : FeatureSample
{
    public override string Folder => "16-dynamic-arrays";

    public override string Title => "Dynamic arrays, LET and LAMBDA";

    public override string Description => """
        A formula that gives an array spills into the cells beside and under it, as in Excel 365; `D1#` refers to
        the whole spill. `#SPILL!` shows when something is in the way. LET, LAMBDA, MAP, GROUPBY and the other
        functions of Excel 365 work, and the file is saved as Excel 365 saves dynamic arrays.
        """;

    public override string ResultFile => "sales.xlsx";

    public override string ResultSheet => "Sales";

    public override string ResultRange => "A1:L5";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Sales").IsFailure(out string? error, out _, out Worksheet? sheet) == true)
        {
            Console.WriteLine(error);

            return;
        }

        string[] regions = ["East", "West", "East", "North"];

        for (int row = 0; row < regions.Length; row++)
        {
            sheet[row, 0] = regions[row];
            sheet[row, 1] = (row + 1) * 10;
        }

        sheet["D1"] = Cell.FromFormula("SORT(UNIQUE(A1:A4))");             // spills into D1:D3
        sheet["E1"] = Cell.FromFormula("SUMIFS(B1:B4,A1:A4,D1#)");          // one sum for each region in D1#
        sheet["G1"] = Cell.FromFormula("GROUPBY(A1:A4,B1:B4,SUM)");         // a grouped table with a total row
        sheet["J1"] = Cell.FromFormula("LET(rate,1.25,total,SUM(B1:B4),total*rate)");
        sheet["J2"] = Cell.FromFormula("MAP(B1:B2,LAMBDA(v,v*2))");         // J2:J3
        sheet["L1"] = Cell.FromFormula("SEQUENCE(3)");
        sheet["L2"] = "in the way";                                         // L1 is #SPILL! while this is here

        await book.RecalculateAsync();
        Console.WriteLine($"D2 {sheet["D2"].Value}, E2 {sheet["E2"].Value}, H4 {sheet["H4"].Value}, J1 {sheet["J1"].Value}, L1 {sheet["L1"].Value}");
        await book.SaveAsync("sales.xlsx");
        #endregion
    }
}
