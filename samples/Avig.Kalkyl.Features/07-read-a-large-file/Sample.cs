namespace Avig.Kalkyl.Features;

/// <summary>The streaming reader.</summary>
public sealed class ReadLargeFileSample : FeatureSample
{
    public override string Folder => "07-read-a-large-file";

    public override string Title => "Read a large file row by row";

    public override string Description => """
        `XlsxReader` keeps one row in memory at a time. A row is a snapshot: `row[column]` is a `Cell` (an empty
        one past the last cell), and the `TryGet…` methods convert as Excel would show the value. Empty rows in
        the file are skipped; `Row.Index` is the row's real position.
        """;

    public override string Prepared => "The sample starts from `big.xlsx`, a sheet Sales with a product, units, a date and whether it is paid on each row.";

    public override async Task PrepareAsync()
    {
        Workbook book = Workbook.Create();
        Worksheet sales = SampleData.Check(book.AddSheet("Sales"));
        sales["A1"] = "Product";
        sales["B1"] = "Units";
        sales["C1"] = "Sold on";
        sales["D1"] = "Paid";

        for (int row = 1; row <= 3; row++)
        {
            sales[row, 0] = "Product " + row;
            sales[row, 1] = row * 4;
            sales[row, 2] = Cell.Of(new DateTime(2026, 3, row)).NumberFormat("yyyy-mm-dd");
            sales[row, 3] = row != 2;
        }

        SampleData.Check(await book.SaveAsync("big.xlsx"));
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<XlsxReader> opened = await XlsxReader.OpenAsync("big.xlsx");

        if (opened.IsFailure(out string? error, out _, out XlsxReader? reader) == true)
        {
            Console.WriteLine(error);

            return;
        }

        await using (reader)
        {
            foreach (SheetInfo info in reader.Sheets)
            {
                Console.WriteLine($"{info.Index}: {info.Name} ({info.Visibility})");
            }

            if (reader.Sheet("Sales").IsSuccess(out SheetReader? sheet) == true)   // or reader.Sheet(0)
            {
                await foreach (Row row in sheet.ReadRowsAsync())
                {
                    if (row.Index == 0 || row.IsEmpty == true)
                    {
                        continue;   // the header, and rows that are there but hold nothing
                    }

                    if (row.TryGetText(0, out string? product) == true
                        && row.TryGetNumber(1, out double units) == true
                        && row.TryGetDate(2, out DateTime soldOn) == true
                        && row.TryGetBool(3, out bool paid) == true)
                    {
                        Console.WriteLine($"{product}: {units} on {soldOn:yyyy-MM-dd}, paid {paid}; E is empty: {row[4].IsEmpty}");
                    }
                }
            }
        }
        #endregion
    }
}
