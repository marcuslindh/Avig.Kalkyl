namespace Avig.Kalkyl.Features;

/// <summary>CellAddress and CellRange.</summary>
public sealed class AddressesSample : FeatureSample
{
    public override string Folder => "11-addresses-and-ranges";

    public override string Title => "Addresses and ranges";

    public override string Description => """
        Rows and columns count from 0 everywhere in the API. `CellAddress` and `CellRange` turn them into Excel's
        notation (C2, B2:D10) and back; parsing returns a `Result`, or use `TryParse`.
        """;

    public override Task RunAsync()
    {
        #region sample
        CellAddress c2 = new(1, 2);                            // row 1, column 2: the cell Excel calls C2
        Console.WriteLine(c2);

        if (CellAddress.Parse("$AA$10").IsSuccess(out CellAddress parsed) == true)
        {
            Console.WriteLine($"row {parsed.Row}, column {parsed.Column}");
        }

        bool valid = CellAddress.TryParse("XFE1", out _);      // false: past the last column
        string name = CellAddress.ColumnName(27);

        if (CellAddress.TryParseColumn("AB", out int column) == true)
        {
            Console.WriteLine($"{valid} {name} {column} {CellAddress.MaxRows} x {CellAddress.MaxColumns}");
        }

        CellRange range = new(1, 1, 9, 3);                     // B2:D10

        if (CellRange.TryParse("D10:B2", out CellRange same) == true)   // corners in any order
        {
            Console.WriteLine($"{range} {range == same} {range.RowCount}x{range.ColumnCount} contains C2: {range.Contains(c2)}");
        }
        #endregion

        return Task.CompletedTask;
    }
}
