namespace Avig.Kalkyl.Features;

/// <summary>Typed lists on sheets of a file written with the streaming writer.</summary>
public sealed class TypedListsSample : FeatureSample
{
    public override string Folder => "03-typed-lists-in-your-own-file";

    public override string Title => "Typed lists in a file you build yourself";

    public override string Description => """
        `WriteAsync` and `ReadAsync` are also extension methods on a `SheetWriter` and a `SheetReader`, so a typed
        list can share a file with other sheets and get frozen panes or a filter first. `WriteAsync` takes an
        `IEnumerable<T>` or an `IAsyncEnumerable<T>`, which is written as it arrives, for example straight from a
        database.
        """;

    public override string ResultFile => "export.xlsx";

    public override string ResultSheet => "Customers";

    public override string ResultRange => "A1:D5";

    public override async Task RunAsync()
    {
        #region sample
        if ((await XlsxWriter.CreateAsync("export.xlsx")).IsSuccess(out XlsxWriter? writer) == true)
        {
            await using (writer)
            {
                // A sheet with settings of its own, then the typed rows: a header row and one row per item.
                if ((await writer.AddSheetAsync("Customers")).IsSuccess(out SheetWriter? sheet) == true)
                {
                    sheet.FreezePanes(1);
                    sheet.EnableAutoFilter();
                    await sheet.WriteAsync(SampleData.LoadCustomers());
                }

                // An IAsyncEnumerable is written as it arrives.
                if ((await writer.AddSheetAsync("Stream")).IsSuccess(out SheetWriter? streamed) == true)
                {
                    await streamed.WriteAsync(SampleData.LoadCustomersAsync());
                }
            }
        }

        if ((await XlsxReader.OpenAsync("export.xlsx")).IsSuccess(out XlsxReader? reader) == true)
        {
            await using (reader)
            {
                if (reader.Sheet("Stream").IsSuccess(out SheetReader? sheet) == true)
                {
                    await foreach (Result<Customer> row in sheet.ReadAsync<Customer>())
                    {
                        if (row.IsSuccess(out Customer? customer) == true)
                        {
                            Console.WriteLine(customer.Name);
                        }
                    }
                }
            }
        }
        #endregion
    }
}
