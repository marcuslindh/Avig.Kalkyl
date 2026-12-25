using System.Buffers.Binary;
using System.Globalization;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>xlsx-broken</c> — nothing is wrong with the file, but with the stream: it gives a few bytes at a time, cannot seek,
/// breaks in the middle, or the caller cancels. A slow stream gives the same workbook. A broken one gives the stream's
/// own <see cref="IOException"/> or a failure, a cancelled call <see cref="OperationCanceledException"/>, and never
/// anything else; and a save that did not finish leaves the workbook as it was, so that it can be saved again.
/// </summary>
internal static class BrokenTarget
{
    private const int Length = 10;

    public static FuzzTarget Create()
    {
        return new FuzzTarget("xlsx-broken", "streams that are slow, break or are cancelled; a failed save leaves the workbook as it was", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        byte[] recipe = new byte[Length];
        random.NextBytes(recipe);

        return recipe;
    }

    private static async Task RunAsync(byte[] input)
    {
        if (input.Length < Length)
        {
            return;
        }

        (_, string name, byte[] file) = RealFiles.PickSmall(BinaryPrimitives.ReadUInt32LittleEndian(input));
        StreamFault fault = (StreamFault)(input[4] % 3);
        bool seekable = (input[5] & 1) == 1;
        double place = BinaryPrimitives.ReadUInt16LittleEndian(input.AsSpan(6)) / 65536.0;
        int operation = input[8] % 4;

        if (PackageTarget.DumpDirectory.Length > 0)
        {
            Console.WriteLine($"File: {name}, operation {operation}, {fault}, can seek {seekable}, at {place:0.000} of the calls");
        }

        if (operation == 0)
        {
            await OpenAsync(file, fault, seekable, place);
        }
        else if (operation == 1)
        {
            await ReadAsync(file, fault, seekable, place);
        }
        else if (operation == 2)
        {
            await SaveAsync(file, fault, seekable, place, input[9]);
        }
        else
        {
            await WriteAsync(file, fault, seekable, place);
        }
    }

    private static async Task OpenAsync(byte[] file, StreamFault fault, bool seekable, double place)
    {
        FaultyStream whole = new(new MemoryStream(file), StreamFault.Trickles, seekable, 0, null);
        List<string> expected = await DescribeAsync(await Workbook.OpenAsync(new MemoryStream(file), DamagedFile.Limits));
        List<string> actual = await DescribeAsync(await Workbook.OpenAsync(whole, DamagedFile.Limits));
        DamagedFile.Compare("A slow stream gives another workbook", expected, actual);

        if (fault == StreamFault.Trickles)
        {
            return;
        }

        await FailAsync(fault, async (at, stop) =>
        {
            using FaultyStream stream = new(new MemoryStream(file), fault, seekable, at, stop);
            Result<Workbook> opened = await Workbook.OpenAsync(stream, DamagedFile.Limits, stop.Token);

            // Finished before the fault came, or a failure: the same file cannot be another workbook.
            if (opened.IsSuccess(out _) == true)
            {
                DamagedFile.Compare("A stream that broke gives another workbook", expected, await DescribeAsync(opened));
            }

            return stream.Calls;
        }, place);
    }

    private static async Task ReadAsync(byte[] file, StreamFault fault, bool seekable, double place)
    {
        await FailAsync(fault, async (at, stop) =>
        {
            using FaultyStream stream = new(new MemoryStream(file), fault, seekable, at, stop);
            Result<XlsxReader> opened = await XlsxReader.OpenAsync(stream, DamagedFile.Limits, true, stop.Token);

            if (opened.IsSuccess(out XlsxReader? reader) == true)
            {
                await using (reader)
                {
                    for (int index = 0; index < reader.Sheets.Count; index++)
                    {
                        if (reader.Sheet(index).IsSuccess(out SheetReader? sheet) == false)
                        {
                            continue;
                        }

                        await foreach (Row row in sheet.ReadRowsAsync(stop.Token))
                        {
                            _ = row.ColumnCount;
                        }
                    }
                }
            }

            return stream.Calls;
        }, place);
    }

    private static async Task SaveAsync(byte[] file, StreamFault fault, bool seekable, double place, byte change)
    {
        if ((await Workbook.OpenAsync(new MemoryStream(file), DamagedFile.Limits)).IsSuccess(out Workbook? book) == false || (await Workbook.OpenAsync(new MemoryStream(file), DamagedFile.Limits)).IsSuccess(out Workbook? twin) == false)
        {
            return;
        }

        foreach (Workbook each in new[] { book, twin })
        {
            each.Clock = FixedClock.Instance;
            each.Culture = CultureInfo.GetCultureInfo("en-US");

            if ((change & 1) == 1)
            {
                foreach (Worksheet sheet in each.Sheets)
                {
                    DamagedFile.AddThings(sheet);
                }
            }

            if ((change & 2) == 2 && await DamagedFile.ChangeAsync(each, 3) == false)
            {
                return;
            }
        }

        await FailAsync(fault, async (at, stop) =>
        {
            using FaultyStream stream = new(new MemoryStream(), fault, seekable, at, stop);
            await book.SaveAsync(stream, stop.Token);

            return stream.Calls;
        }, place);

        // The model and what it saves are those of a workbook that never failed to save.
        DamagedFile.Compare("A save that failed changes the workbook", DamagedFile.Describe(twin, true, false, null), DamagedFile.Describe(book, true, false, null));
        DamagedFile.CompareParts(await DamagedFile.SaveAsync(twin), await DamagedFile.SaveAsync(book), false);
    }

    private static async Task WriteAsync(byte[] file, StreamFault fault, bool seekable, double place)
    {
        await FailAsync(fault, async (at, stop) =>
        {
            using FaultyStream stream = new(new MemoryStream(), fault, seekable, at, stop);

            await using (XlsxWriter writer = await XlsxWriter.CreateAsync(stream, true, stop.Token))
            {
                for (int index = 0; index < 1 + (file.Length % 3); index++)
                {
                    if ((await writer.AddSheetAsync("Sheet" + index.ToString(CultureInfo.InvariantCulture), stop.Token)).IsSuccess(out SheetWriter? sheet) == false)
                    {
                        throw new InvariantViolationException("The writer refuses a sheet.");
                    }

                    for (int row = 0; row < 300; row++)
                    {
                        await sheet.WriteRowAsync([row, "text " + file[row % file.Length].ToString(CultureInfo.InvariantCulture), Cell.Of(row * 1.5).Bold()], stop.Token);
                    }

                    _ = sheet.AddNote("B2", new Note("A note"));
                }

                await writer.CompleteAsync(stop.Token);
            }

            return stream.Calls;
        }, place);
    }

    /// <summary>
    /// Runs a call once to the end to count its reads and writes, and then with the fault at a place among them. The first
    /// must finish; the second may, and otherwise gives the exception of the fault and no other.
    /// </summary>
    private static async Task FailAsync(StreamFault fault, Func<long, CancellationTokenSource, Task<long>> call, double place)
    {
        using CancellationTokenSource never = new();
        long calls = await call(long.MaxValue, never);

        if (fault == StreamFault.Trickles)
        {
            return;
        }

        using CancellationTokenSource stop = new();

        try
        {
            _ = await call((long)(calls * place), stop);
        }
        catch (IOException) when (fault == StreamFault.Breaks)
        {
            return;
        }
        catch (OperationCanceledException) when (fault == StreamFault.Cancels)
        {
            return;
        }
        catch (InvalidDataException exception)
        {
            throw new InvariantViolationException("A file is called damaged when it is the stream that broke.", exception);
        }
    }

    private static Task<List<string>> DescribeAsync(Result<Workbook> opened)
    {
        if (opened.IsSuccess(out Workbook? book) == false)
        {
            return Task.FromResult<List<string>>([opened.Error ?? string.Empty]);
        }

        return Task.FromResult(DamagedFile.Describe(book, true, false, null));
    }
}
