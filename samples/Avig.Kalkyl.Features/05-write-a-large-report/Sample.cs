namespace Avig.Kalkyl.Features;

/// <summary>The streaming writer.</summary>
public sealed class LargeReportSample : FeatureSample
{
    public override string Folder => "05-write-a-large-report";

    public override string Title => "Write a large report row by row";

    public override string Description => """
        `XlsxWriter` writes from the top down: add a sheet, write its rows, add the next sheet. Memory use stays
        flat however many rows are written. Column widths and frozen panes go at the top of the sheet in the
        file, so they are set before the first row; the filter, charts, pictures and rules can be added at any
        time before the sheet is finished. Adding the next sheet finishes the one before.
        """;

    public override string ResultFile => "report.xlsx";

    public override string ResultSheet => "Sales";

    public override string ResultRange => "A1:D12";

    public override async Task RunAsync()
    {
        #region sample
        Result<XlsxWriter> created = await XlsxWriter.CreateAsync("report.xlsx");

        if (created.IsFailure(out string? error, out _, out XlsxWriter? writer) == true)
        {
            Console.WriteLine(error);   // the folder is missing, the file is open in Excel ...

            return;
        }

        await using (writer)
        {
            if ((await writer.AddSheetAsync("Sales")).IsFailure(out string? refused, out _, out SheetWriter? sheet) == true)
            {
                Console.WriteLine(refused);

                return;
            }

            // Widths and frozen panes go at the top of the sheet in the file: set them before the first row.
            sheet.SetColumnWidth(0, 18);
            sheet.SetColumnWidth(2, 14);
            sheet.FreezePanes(1);
            sheet.EnableAutoFilter();

            Style heading = new() { Bold = true, Background = "#DDEBF7" };

            await sheet.WriteRowAsync([Cell.Of("Product").WithStyle(heading), Cell.Of("Units").WithStyle(heading), Cell.Of("Sold on").WithStyle(heading), Cell.Of("Paid").WithStyle(heading)]);

            for (int index = 0; index < 10_000; index++)
            {
                await sheet.WriteRowAsync(["Product " + index, index % 17, Cell.Of(new DateTime(2026, 1, 1).AddDays(index % 365)).NumberFormat("yyyy-mm-dd"), index % 3 != 0]);
            }

            int last = sheet.RowCount;
            await sheet.WriteRowAsync([Cell.Of("Total").Bold(), Cell.FromFormula($"SUM(B2:B{last})").Bold()]);

            if ((await writer.AddSheetAsync("Notes")).IsSuccess(out SheetWriter? notes) == true)
            {
                await notes.WriteRowAsync(["Written by Avig.Kalkyl"]);
            }

            Console.WriteLine($"{writer.Sheets.Count} sheets, '{sheet.Name}' has {sheet.RowCount} rows, finished: {sheet.IsFinished}");
        }
        #endregion
    }
}
