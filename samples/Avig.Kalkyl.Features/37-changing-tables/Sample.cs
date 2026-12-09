namespace Avig.Kalkyl.Features;

/// <summary>Adding rows to a table, resizing and removing tables.</summary>
public sealed class TableChangesSample : FeatureSample
{
    public override string Folder => "37-changing-tables";

    public override string Title => "Changing tables";

    public override string Description => """
        `AddTableRow` adds a row under a table's data: the totals row moves down and calculated columns get their
        formula. `ResizeTable` gives a table more or fewer rows and columns, and `RemoveTable` turns one back into
        cells, as Convert to Range does: formulas that referred to it get the cells instead.
        """;

    public override string Prepared => "The sample starts from `orders-template.xlsx`: a table Orders (Customer, Amount) with a totals row on the sheet Orders.";

    public override string ResultFile => "orders.xlsx";

    public override string ResultSheet => "Orders";

    public override string ResultRange => "A1:D6";

    public override async Task PrepareAsync()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Orders"));
        sheet["A1"] = "Customer";
        sheet["B1"] = "Amount";
        sheet["A2"] = "Berg AB";
        sheet["B2"] = 900;
        Table table = new("Orders") { Style = TableStyle.Medium2 };

        table.Totals["Amount"] = TotalsFunction.Sum;
        SampleData.Check(sheet.AddTable(table, "A1:B2"));
        sheet.SetColumnWidth(0, 14);
        sheet.SetColumnWidth(1, 10);
        await book.RecalculateAsync();
        SampleData.Check(await book.SaveAsync("orders-template.xlsx"));
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("orders-template.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Orders").IsSuccess(out Worksheet? sheet) == false)
        {
            return;
        }

        foreach ((string customer, double amount) in new[] { ("Ek AB", 1200.0), ("Lind HB", 640.0) })
        {
            // A row under the table's data: the totals row moves down.
            if (sheet.AddTableRow("Orders", [customer, amount]).IsFailure(out error, out _) == true)
            {
                Console.WriteLine(error);                   // Conflict: the row under the table is not empty

                return;
            }
        }

        // One column more: C1 is its heading. The range takes in the totals row.
        sheet["C1"] = "Paid";
        if (sheet.ResizeTable("Orders", "A1:C5").IsFailure(out error, out _) == true)
        {
            Console.WriteLine(error);
        }

        await book.RecalculateAsync();

        foreach (TableInfo info in book.Tables)
        {
            Console.WriteLine($"{info.Name} at {info.Range}: {string.Join(", ", info.Columns)}; total {sheet["B5"].Value}");
        }

        await book.SaveAsync("orders.xlsx");
        #endregion
    }
}
