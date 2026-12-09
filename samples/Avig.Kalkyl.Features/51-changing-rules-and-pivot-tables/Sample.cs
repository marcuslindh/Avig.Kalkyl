namespace Avig.Kalkyl.Features;

/// <summary>Changing a file's rules and pivot tables.</summary>
public sealed class RulesPivotsSample : FeatureSample
{
    public override string Folder => "51-changing-rules-and-pivot-tables";

    public override string Title => "Changing the rules and pivot tables of a file";

    public override string Description => """
        The conditional formats and data validations of a file are changed by their place in the lists: their cells
        and formulas, or taken away; everything else they have stays. `ReadPivotTable` reads a pivot table as a
        `PivotTable`; change it with `with` and `ReplacePivotTable` draws it again in its place.
        """;

    public override string Prepared => "The sample starts from `sales.xlsx`: the sales figures, a rule that makes sales over 2 000 bold, and a pivot table ByRegion.";

    public override string ResultFile => "sales.xlsx";

    public override string ResultSheet => "Pivot";

    public override string ResultRange => "A1:D6";

    public override async Task PrepareAsync()
    {
        Workbook book = SampleData.Sales();
        Worksheet data = book.Sheets[0];
        data.AddConditionalFormat("E2:E49", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 2000, new Style { Bold = true }));
        Worksheet pivot = SampleData.Check(book.AddSheet("Pivot"));
        SampleData.Check(pivot.AddPivotTable(new PivotTable("ByRegion", "Data!A1:F49") { Rows = ["Region"], Values = [new PivotValue("Sales") { Name = "Total" }] }, "A1"));
        SampleData.Check(await book.SaveAsync("sales.xlsx"));
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("sales.xlsx");

        if (opened.IsFailure(out _, out _, out Workbook? book) == true)
        {
            return;
        }

        Worksheet data = book.Sheets[0];

        // The file's own rule, by its place in the list, keeps what it does not change.
        data.SetConditionalFormatFormulas(0, "2500");
        data.SetConditionalFormatRange(0, "E2:F49");
        Console.WriteLine($"Rule on {data.ConditionalFormats[0].Ranges}: {string.Join(", ", data.ConditionalFormats[0].Formulas)}");

        // A pivot table as a PivotTable: add a field, and draw it again in its place.
        if (book.ReadPivotTable("ByRegion").IsSuccess(out PivotTable? pivot) == true)
        {
            Console.WriteLine($"Rows {string.Join(", ", pivot.Rows)}, values {string.Join(", ", pivot.Values.Select(value => value.Name))}");
            book.ReplacePivotTable("ByRegion", pivot with { Columns = ["Year"] });
        }

        await book.SaveAsync("sales.xlsx");
        #endregion
    }
}
