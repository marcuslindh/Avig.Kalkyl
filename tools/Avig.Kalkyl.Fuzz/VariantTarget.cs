using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Xml;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>xlsx-variant</c> — a real workbook and the same workbook written in another way (<see cref="FileVariant"/>). Nothing
/// is damaged, so nothing may be refused, and there is a right answer to compare with: the two must be the same workbook
/// when they are opened, after the same change, and after they are saved.
/// </summary>
internal static class VariantTarget
{
    /// <summary>The file (4 bytes), the rewrites (4 bytes, the top bit is the strict form), the seed (1 byte) and what to do (1 byte).</summary>
    private const int Length = 10;

    private const uint Strict = 1u << 31;

    public static FuzzTarget Create()
    {
        return new FuzzTarget("xlsx-variant", "a real workbook written in another way that means the same; the same workbook opened, changed and saved", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        byte[] recipe = new byte[Length];
        random.NextBytes(recipe);
        uint rewrites = 0;

        // Mostly a few at a time, so that a difference has few possible reasons.
        int count = random.Next(1, 5);

        for (int index = 0; index < count; index++)
        {
            rewrites |= 1u << random.Next(FileVariant.Rewrites.Count);
        }

        if (random.Next(10) == 0)
        {
            rewrites = (uint)random.NextInt64(1L << 32);
        }

        BinaryPrimitives.WriteUInt32LittleEndian(recipe.AsSpan(4), rewrites);

        return recipe;
    }

    private static async Task RunAsync(byte[] input)
    {
        if (input.Length < Length)
        {
            return;
        }

        (_, string name, byte[] file) = RealFiles.Pick(BinaryPrimitives.ReadUInt32LittleEndian(input));
        uint rewrites = BinaryPrimitives.ReadUInt32LittleEndian(input.AsSpan(4));

        if (PackageTarget.DumpDirectory.Length > 0)
        {
            Console.WriteLine($"File: {name}, what to do {input[9] & 31}, strict {(rewrites & Strict) != 0}, rewrites: {string.Join(", ", FileVariant.Rewrites.Where((_, index) => (rewrites & (1u << index)) != 0).Select(rewrite => rewrite.Name))}");
        }

        await CheckAsync(file, rewrites, input[8], input[9]);
    }

    private static async Task CheckAsync(byte[] file, uint rewrites, int seed, byte how)
    {
        Result<Workbook> opened = await OpenAsync(file);

        if (opened.IsSuccess(out Workbook? book) == false)
        {
            // Some of the real files are ones to refuse: too much in them, or not workbooks.
            return;
        }

        byte[] written = FileVariant.Write(file, rewrites & ~Strict, seed);

        if ((rewrites & Strict) != 0)
        {
            written = FileVariant.WriteStrict(written);
        }

        await PackageTarget.DumpAsync("input.xlsx", file);
        await PackageTarget.DumpAsync("variant.xlsx", written);
        Result<Workbook> also = await OpenAsync(written);

        if (also.IsSuccess(out Workbook? variant) == false)
        {
            throw new InvariantViolationException($"The same workbook written in another way is refused: {also.Error}");
        }

        try
        {
            await DamagedFile.CompareReadersAsync(written, DamagedFile.Limits, variant);
            await CompareAsync("Written in another way the workbook is read as another", book, variant, "opened");

            // A strict file takes no drawings, notes or tables, so there it is only read and saved.
            bool strict = (rewrites & Strict) != 0;
            int change = how & 3;

            if (strict == true || (change == 1 && FixedClock.HasChance(book) == true))
            {
                change = 0;
            }

            if (book.Sheets.Count == 0 || await DamagedFile.ChangeAsync(book, change) == false)
            {
                return;
            }

            if (await DamagedFile.ChangeAsync(variant, change) == false)
            {
                throw new InvariantViolationException("The change can be made to the workbook and not to the same one written in another way.");
            }

            if ((how & 16) != 0 && strict == false)
            {
                DamagedFile.AddThings(book.Sheets[0]);
                DamagedFile.AddThings(variant.Sheets[0]);
            }

            await CompareAsync("The same change gives two workbooks", book, variant, "changed");
            byte[] saved = await DamagedFile.SaveAsync(book);
            byte[] savedVariant = await DamagedFile.SaveAsync(variant);
            await PackageTarget.DumpAsync("saved.xlsx", saved);
            await PackageTarget.DumpAsync("saved-variant.xlsx", savedVariant);
            CheckNamespaces(savedVariant);
            await CompareAsync("Saved, the two are different workbooks", await DamagedFile.OpenSavedAsync(saved, DamagedFile.Limits), await DamagedFile.OpenSavedAsync(savedVariant, DamagedFile.Limits), "saved");

            // The validator is slow, so it judges one file in four.
            if ((how >> 6) == 0 && strict == false)
            {
                SchemaJudge.Check(written, savedVariant);
            }
        }
        catch (InvalidDataException exception)
        {
            throw new InvariantViolationException("A workbook that is not damaged is called damaged.", exception);
        }
    }

    /// <summary>
    /// The package reads elements by their local name and so does not see one it wrote into no namespace, but Excel
    /// refuses the file. It is what comes of writing without a prefix into a part that has one.
    /// </summary>
    private static void CheckNamespaces(byte[] file)
    {
        if (FileDamage.TryUnpack(file, out List<(string Name, byte[] Data)> entries) == false)
        {
            return;
        }

        foreach ((string name, byte[] data) in entries)
        {
            if (name.StartsWith("xl/", StringComparison.OrdinalIgnoreCase) == false || name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase) == false)
            {
                continue;
            }

            using XmlReader reader = XmlReader.Create(new MemoryStream(data));

            while (reader.Read() == true)
            {
                if (reader.NodeType == XmlNodeType.Element && reader.NamespaceURI.Length == 0)
                {
                    throw new InvariantViolationException($"The element '{reader.LocalName}' in {name} is saved without a namespace.");
                }
            }
        }
    }

    private static async Task CompareAsync(string what, Workbook book, Workbook variant, string step)
    {
        List<string> expected = DamagedFile.Describe(book, true, false, null);
        List<string> actual = DamagedFile.Describe(variant, true, false, null);
        await PackageTarget.DumpAsync(step + ".txt", Encoding.UTF8.GetBytes(string.Join("\n", expected)));
        await PackageTarget.DumpAsync(step + "-variant.txt", Encoding.UTF8.GetBytes(string.Join("\n", actual)));
        DamagedFile.Compare(what, expected, actual);
    }

    private static async Task<Result<Workbook>> OpenAsync(byte[] file)
    {
        Result<Workbook> opened = await Workbook.OpenAsync(new MemoryStream(file), DamagedFile.Limits);

        if (opened.IsSuccess(out Workbook? book) == true)
        {
            book.Culture = CultureInfo.GetCultureInfo("en-US");
            book.Clock = FixedClock.Instance;
        }

        return opened;
    }

    /// <summary>Every real workbook with each rewrite alone, with none and in the strict form: run this first.</summary>
    public static async Task<int> CheckEachAsync()
    {
        int failures = 0;
        object gate = new();

        await Parallel.ForEachAsync(RealFiles.All, new ParallelOptions { MaxDegreeOfParallelism = 14 }, async (file, _) =>
        {
            long started = System.Diagnostics.Stopwatch.GetTimestamp();

            for (int index = -1; index <= FileVariant.Rewrites.Count; index++)
            {
                (uint rewrites, string name) = index switch
                {
                    -1 => (0u, "none"),
                    _ when index == FileVariant.Rewrites.Count => (Strict, "strict"),
                    _ => (1u << index, FileVariant.Rewrites[index].Name),
                };

                foreach (byte how in new byte[] { 0, 17 })
                {
                    try
                    {
                        await CheckAsync(file.Data, rewrites, 1, how);
                    }
                    catch (Exception exception)
                    {
                        lock (gate)
                        {
                            failures++;
                            Console.WriteLine($"  FAIL [{name}] {how} {file.Name}: {exception.GetType().Name}: {exception.Message.ReplaceLineEndings(" ")}");
                        }

                        break;
                    }
                }
            }

            Console.WriteLine($"  {System.Diagnostics.Stopwatch.GetElapsedTime(started).TotalSeconds,6:0.0} s {file.Name}");
        });

        Console.WriteLine($"Each of {FileVariant.Rewrites.Count} rewrites on every file, {failures} failures.");

        return Math.Min(failures, 1);
    }
}
