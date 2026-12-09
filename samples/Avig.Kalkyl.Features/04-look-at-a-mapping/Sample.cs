namespace Avig.Kalkyl.Features;

/// <summary>The generated mapping of a type.</summary>
public sealed class MappingSample : FeatureSample
{
    public override string Folder => "04-look-at-a-mapping";

    public override string Title => "Look at a mapping";

    public override string Description => """
        The mapping the generator writes is `Customer.KalkylMap`: its columns with their headers, formats and
        widths, and the conversion of an object to cells. Generic code can ask for `where T : IKalkylRow<T>`.
        The generator reports what it cannot map at compile time (KALK001–KALK004).
        """;

    public override Task RunAsync()
    {
        #region sample
        KalkylMap<Customer> map = Customer.KalkylMap;

        foreach (KalkylColumnInfo column in map.Columns)
        {
            Console.WriteLine($"{column.Header}: required {column.Required}, format '{column.NumberFormat}', width {column.Width}");
        }

        IReadOnlyList<Cell> cells = map.ToCells(new Customer { Name = "Ada", Balance = 10m });
        Console.WriteLine(string.Join(" | ", cells.Select(cell => cell.Value.ToString())));
        #endregion

        return Task.CompletedTask;
    }
}
