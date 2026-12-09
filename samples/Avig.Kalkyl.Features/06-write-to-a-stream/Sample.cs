namespace Avig.Kalkyl.Features;

/// <summary>Writing to and opening from a stream.</summary>
public sealed class StreamSample : FeatureSample
{
    public override string Folder => "06-write-to-a-stream";

    public override string Title => "Write to a stream, open from a stream";

    public override string Description => """
        The streaming writer writes to any writable stream, also one that cannot seek, such as an HTTP response
        body; `leaveOpen: true` keeps the stream open after the writer. The document model opens from a stream (an
        upload, a blob) and saves to one, and leaves it open.
        """;

    public override async Task RunAsync()
    {
        #region sample
        using MemoryStream response = new();

        await using (XlsxWriter writer = await XlsxWriter.CreateAsync(response, leaveOpen: true))
        {
            if ((await writer.AddSheetAsync("Export")).IsSuccess(out SheetWriter? sheet) == true)
            {
                await sheet.WriteRowAsync(["Exported", 42]);
            }

            await writer.CompleteAsync();   // or let `await using` complete it
        }

        Console.WriteLine($"{response.Length} bytes written");

        // A workbook from a stream, and back to another one.
        response.Position = 0;
        using MemoryStream output = new();

        if ((await Workbook.OpenAsync(response, KalkylLimits.Default)).IsSuccess(out Workbook? book) == true)
        {
            Console.WriteLine($"{book.Sheets[0]["A1"].Value} {book.Sheets[0]["B1"].Value}");
            book.Sheets[0]["C1"] = "Checked";
            await book.SaveAsync(output);   // the stream is left open
        }

        Console.WriteLine($"Saved again: {output.Length > 0}");
        #endregion
    }
}
