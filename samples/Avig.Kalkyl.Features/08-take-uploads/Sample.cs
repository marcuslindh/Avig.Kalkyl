namespace Avig.Kalkyl.Features;

/// <summary>Limits and error kinds for files from outside.</summary>
public sealed class UploadsSample : FeatureSample
{
    public override string Folder => "08-take-uploads";

    public override string Title => "Take files that users upload";

    public override string Description => """
        An .xlsx is a zip file: a few kilobytes can unpack to gigabytes, and a small file can describe billions of
        cells. `KalkylLimits` are on by default and fit any workbook people make by hand; lower them for uploads,
        and give the work a time limit with the `CancellationToken` every call takes. The error message is for
        your log; `ErrorKind()` picks the message for the user.
        """;

    public override string Prepared => "The sample starts from `upload.xlsx`, a sheet of 100 numbers, and `upload.txt`, which is not a workbook.";

    public override async Task PrepareAsync()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Numbers"));

        for (int row = 0; row < 100; row++)
        {
            sheet[row, 0] = row;
        }

        SampleData.Check(await book.SaveAsync("upload.xlsx"));
        await File.WriteAllTextAsync("upload.txt", "Name;Amount\nAda;12\n");
    }

    public override async Task RunAsync()
    {
        #region sample
        // The default limits fit files people make by hand; lower them for uploads, and limit the time too.
        KalkylLimits limits = KalkylLimits.Default with { MaxCells = 50, MaxUncompressedBytes = 100_000_000 };

        using CancellationTokenSource timeout = new(TimeSpan.FromSeconds(10));

        foreach (string upload in new[] { "upload.txt", "upload.xlsx" })
        {
            await using FileStream stream = File.OpenRead(upload);
            Result<Workbook> opened = await Workbook.OpenAsync(stream, limits, timeout.Token);

            if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
            {
                // The error names paths and cell contents: log it, and show the user a message of your own.
                string message = opened.ErrorKind() switch
                {
                    KalkylErrorKind.TooLarge => "The file is too large.",
                    KalkylErrorKind.NotXlsx => "Upload an .xlsx file.",
                    KalkylErrorKind.Damaged => "The file is damaged.",
                    _ => "The file could not be read.",
                };

                Console.WriteLine($"{upload}: {message} (log: {error})");

                continue;
            }

            Console.WriteLine($"{upload}: {book.Sheets.Count} sheet");
        }

        // A file you made yourself can be opened without limits.
        if ((await Workbook.OpenAsync("upload.xlsx", KalkylLimits.Unlimited)).IsSuccess(out Workbook? own) == true)
        {
            Console.WriteLine($"Without limits: {own.Sheets[0].RowCount} rows");
        }
        #endregion
    }
}
