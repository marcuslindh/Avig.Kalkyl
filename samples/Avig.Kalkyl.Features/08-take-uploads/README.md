# Take files that users upload

An .xlsx is a zip file: a few kilobytes can unpack to gigabytes, and a small file can describe billions of
cells. `KalkylLimits` are on by default and fit any workbook people make by hand; lower them for uploads,
and give the work a time limit with the `CancellationToken` every call takes. The error message is for
your log; `ErrorKind()` picks the message for the user.

The sample starts from `upload.xlsx`, a sheet of 100 numbers, and `upload.txt`, which is not a workbook.

## Code

```csharp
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
```

## Result

The console:

```text
upload.txt: Upload an .xlsx file. (log: The file is not an .xlsx workbook.)
upload.xlsx: The file is too large. (log: The workbook has more than 50 cells, the limit set in KalkylLimits.MaxCells. If it is a file you trust, open it with larger limits, or read it with XlsxReader, which holds one row at a time.)
Without limits: 100 rows
```

## Run it

```
dotnet run --project samples/Avig.Kalkyl.Features -- --only 08-take-uploads
```

The files are written to `artifacts/features/08-take-uploads`. [All samples](../README.md)
