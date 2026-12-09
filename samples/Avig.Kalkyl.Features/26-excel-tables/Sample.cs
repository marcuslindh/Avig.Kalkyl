namespace Avig.Kalkyl.Features;

/// <summary>Excel tables with a totals row and structured references.</summary>
public sealed class TablesSample : FeatureSample
{
    public override string Folder => "26-excel-tables";

    public override string Title => "Excel tables";

    public override string Description => """
        `AddTable` makes a block of cells an Excel table (Insert, Table): a style, filter buttons and a totals row.
        Formulas refer to it by name: `Orders[Amount]`, or with `Fx.Table`. `Workbook.Tables` lists the tables of
        the workbook, the file's own and those added.
        """;

    public override string ResultFile => "orders.xlsx";

    public override string ResultSheet => "Orders";

    public override string ResultRange => "A1:G7";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();

        if (book.AddSheet("Orders").IsFailure(out string? error, out _, out Worksheet? orders) == true)
        {
            Console.WriteLine(error);

            return;
        }

        orders["A1"] = "Region";
        orders["B1"] = "Amount";
        orders["C1"] = "Unit Price";
        orders["D1"] = "Value";
        string[] regions = ["East", "West", "East", "North"];

        for (int row = 1; row <= regions.Length; row++)
        {
            orders[row, 0] = regions[row - 1];
            orders[row, 1] = row * 10;
            orders[row, 2] = 2.5;
        }

        Table table = new("Orders") { Style = TableStyle.Medium9 };

        table.Totals["Amount"] = TotalsFunction.Sum;            // a totals row under the data: SUBTOTAL(109,Orders[Amount])
        table.Totals["Value"] = TotalsFunction.Sum;

        if (orders.AddTable(table, "A1:D5").IsFailure(out error, out _) == true)
        {
            Console.WriteLine(error);                           // a name taken, an overlap, a heading that is a formula …

            return;
        }

        FxTable sales = Fx.Table("Orders");

        for (int row = 1; row <= regions.Length; row++)
        {
            orders[row, 3] = sales.ThisRow("Amount") * sales.ThisRow("Unit Price");   // Orders[[#This Row],[Amount]], Excel's [@Amount]
        }

        orders["F1"] = "East";
        orders["G1"] = Fx.SumIfs(sales["Amount"], sales["Region"], "East");          // SUMIFS(Orders[Amount],Orders[Region],"East")
        orders["F2"] = "Rows";
        orders["G2"] = Cell.FromFormula("=COUNTA(Orders[Region])");                   // as text, the same reference
        orders.SetColumnWidth(1, 10);
        orders.SetColumnWidth(2, 12);

        await book.RecalculateAsync();
        Console.WriteLine($"Total {orders["B6"].Value}, East {orders["G1"].Value}, rows {orders["G2"].Value}");

        foreach (TableInfo info in book.Tables)
        {
            Console.WriteLine($"{info.Name} on {info.Sheet} at {info.Range}: {string.Join(", ", info.Columns)}");
        }

        await book.SaveAsync("orders.xlsx");
        #endregion
    }
}
