namespace Avig.Kalkyl.Features;

/// <summary>A typed list written to a file and read back.</summary>
public sealed class ExportImportSample : FeatureSample
{
    public override string Folder => "02-export-and-import-objects";

    public override string Title => "Export and import a list of objects";

    public override string Description => """
        Mark a `partial` class with `[KalkylRow]` and the source generator writes the code that turns an object
        into a row and a row back into an object, at compile time (no reflection). `[KalkylColumn]` sets the
        header, order, number format and width; `[KalkylIgnore]` leaves a property out. `Xlsx.WriteAsync` writes
        a whole list as a file, and `Xlsx.ReadAsync` reads it back row by row: a bad cell gives a failed result
        for that row, and reading goes on. The `Customer` class is in [SampleData.cs](../SampleData.cs).
        """;

    public override string ResultFile => "customers.xlsx";

    public override string ResultSheet => "Customers";

    public override string ResultRange => "A1:D4";

    public override async Task RunAsync()
    {
        #region sample
        IReadOnlyList<Customer> customers = SampleData.LoadCustomers();

        Result written = await Xlsx.WriteAsync("customers.xlsx", customers, "Customers");
        Console.WriteLine($"Written: {written.IsSuccess(out _, out _)}");

        await foreach (Result<Customer> row in Xlsx.ReadAsync<Customer>("customers.xlsx", "Customers"))
        {
            if (row.IsFailure(out string? error, out _, out Customer? customer) == true)
            {
                // Cell B3 (row 2, column 1) in 'Customers', column 'Balance', holds 'abc', which is not a number.
                Console.WriteLine(error);

                continue;
            }

            Console.WriteLine($"{customer.Name}: {customer.Balance} ({customer.Level}, since {customer.Since?.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) ?? "unknown"})");
        }
        #endregion
    }
}
