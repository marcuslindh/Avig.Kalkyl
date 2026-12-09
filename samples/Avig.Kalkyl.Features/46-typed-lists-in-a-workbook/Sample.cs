namespace Avig.Kalkyl.Features;

/// <summary>Typed lists in the document model.</summary>
public sealed class TypedDocumentSample : FeatureSample
{
    public override string Folder => "46-typed-lists-in-a-workbook";

    public override string Title => "Typed lists in a workbook";

    public override string Description => """
        The `[KalkylRow]` types also work in the document model: `Write` puts a header and one row per item anywhere
        on a sheet, `WriteTable` makes them an Excel table, `Append` adds rows under the header a sheet has, and
        `Read` and `ReadTable` read them back, matched by the headers' names.
        """;

    public override string ResultFile => "customers.xlsx";

    public override string ResultSheet => "Report";

    public override string ResultRange => "A1:E8";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Customers"));
        Worksheet report = SampleData.Check(book.AddSheet("Report"));
        report["B2"] = Cell.Of("Our customers").Bold().FontSize(14);

        // A header and one row per item, anywhere on a sheet, or as an Excel table.
        sheet.Write(SampleData.LoadCustomers());
        report.WriteTable(SampleData.LoadCustomers(), new Table("Customers") { Style = TableStyle.Medium2 }, new CellAddress(3, 1));

        // More rows under the header the sheet has, matched by name.
        sheet.Append([new Customer { Name = "Katherine Johnson", Balance = 3m }]);

        foreach (Result<Customer> row in sheet.Read<Customer>())
        {
            if (row.IsSuccess(out Customer? customer) == true)
            {
                Console.WriteLine($"{customer.Name}: {customer.Balance}");
            }
        }

        IReadOnlyList<Result<Customer>> fromTable = book.ReadTable<Customer>("Customers");
        Console.WriteLine($"{fromTable.Count} rows in the table Customers");
        await book.SaveAsync("customers.xlsx");
        #endregion
    }
}
