namespace Avig.Kalkyl.Features;

/// <summary>The pivot tables and caches a file has.</summary>
public sealed class PivotTemplateSample : FeatureSample
{
    public override string Folder => "25-pivot-tables-of-a-file";

    public override string Title => "Pivot tables of a file";

    public override string Description => """
        `PivotTables` and `PivotCaches` list what a file has: each table's sheet and cells, each cache's source,
        rows and fields. Put new figures in the source and set `RefreshPivotTablesOnOpen`, and Excel refreshes
        every pivot table when it opens the file: a template with pivot tables, filled from a program.
        """;

    public override string Prepared => "The sample starts from `template.xlsx`: the sales figures and a pivot table SalesByRegion on the sheet Pivots.";

    public override async Task PrepareAsync()
    {
        Workbook book = SampleData.Sales();
        Worksheet pivots = SampleData.Check(book.AddSheet("Pivots"));
        SampleData.Check(pivots.AddPivotTable(new PivotTable("SalesByRegion", "Data!A1:F49") { Rows = ["Region"], Values = [new PivotValue("Sales")] }, "A3"));
        SampleData.Check(await book.SaveAsync("template.xlsx"));
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("template.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true || book.Sheet("Data").IsSuccess(out Worksheet? data) == false)
        {
            return;
        }

        foreach (PivotTableInfo table in book.PivotTables)
        {
            Console.WriteLine($"{table.Name} on {table.Sheet}, {table.Location}");
        }

        foreach (PivotCacheInfo cache in book.PivotCaches)
        {
            Console.WriteLine($"{cache.Source}: {cache.RecordCount} rows, {string.Join(", ", cache.Fields)}");
        }

        data.SetValue(1, 4, 125_000);                   // new figures in the source
        book.RefreshPivotTablesOnOpen = true;           // Excel refreshes every pivot cache when it opens the file
        await book.SaveAsync("sales-2027.xlsx");
        #endregion
    }
}
