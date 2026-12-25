using System.Buffers.Binary;
using System.Diagnostics;
using System.Globalization;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>xlsx-decay</c> — a real workbook with 0.1 % to 50 % of its bytes damaged, in ten steps, put through
/// <see cref="DamagedFile"/>. The damage of a step is that of the step before and more, so the steps of one seed are one
/// file that gets worse. An input is one step. <see cref="ReportAsync"/> counts what is left to read at each step.
/// </summary>
internal static class DecayTarget
{
    /// <summary>The file (4 bytes), what to do with it (1), where and how it is damaged (1), the step (1) and the seed (4).</summary>
    private const int Length = 11;

    /// <summary>How much is damaged at each step, in thousandths of the bytes.</summary>
    private static readonly int[] Levels = [1, 5, 10, 20, 50, 100, 200, 300, 400, 500];

    private enum Place
    {
        Container,
        OnePart,
        EveryPart,
    }

    private enum Way
    {
        Bytes,
        Pieces,
        Blocks,
        Mixed,

        /// <summary>Letters and digits in values and text become others: the XML stays well-formed and says something else.</summary>
        Values,
    }

    /// <summary>Damaged bytes in the zip file only ever test the container, so the parts get two inputs of three.</summary>
    private static readonly (Place Place, Way Way)[] Kinds =
    [
        (Place.Container, Way.Bytes),
        (Place.Container, Way.Pieces),
        (Place.Container, Way.Blocks),
        (Place.Container, Way.Mixed),
        (Place.OnePart, Way.Bytes),
        (Place.OnePart, Way.Mixed),
        (Place.OnePart, Way.Values),
        (Place.OnePart, Way.Values),
        (Place.EveryPart, Way.Bytes),
        (Place.EveryPart, Way.Values),
        (Place.EveryPart, Way.Values),
        (Place.EveryPart, Way.Values),
    ];

    public static FuzzTarget Create()
    {
        return new FuzzTarget("xlsx-decay", "a real workbook with 0.1-50 % of its bytes damaged; then as xlsx-corrupt", RunAsync, Generate);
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

        (_, string name, byte[] file) = RealFiles.Pick(BinaryPrimitives.ReadUInt32LittleEndian(input));
        (Place place, Way way) = Kinds[input[5] % Kinds.Length];
        int step = input[6] % Levels.Length;

        if (PackageTarget.DumpDirectory.Length > 0)
        {
            Console.WriteLine($"File: {name}, change {input[4] & 3}, {place}, {way}, {Levels[step] / 10.0} %");
        }

        await DamagedFile.CheckAsync(Damage(file, step, place, way, BinaryPrimitives.ReadInt32LittleEndian(input.AsSpan(7))), input[4]);
    }

    private static byte[] Damage(byte[] file, int step, Place place, Way way, int seed)
    {
        if (place == Place.Container || FileDamage.TryUnpack(file, out List<(string Name, byte[] Data)> entries) == false)
        {
            return DamageBytes(file, step, way, seed);
        }

        Random random = new(seed);
        int only = random.Next(entries.Count);

        for (int index = 0; index < entries.Count; index++)
        {
            int partSeed = random.Next();

            if (FileDamage.IsXml(entries[index].Name) == true && (place == Place.EveryPart || index == only))
            {
                entries[index] = (entries[index].Name, DamageBytes(entries[index].Data, step, way, partSeed));
            }
        }

        return FileDamage.Pack(entries);
    }

    /// <summary>Damages step by step up to and with a step, so that a higher step has the same damage and more.</summary>
    private static byte[] DamageBytes(byte[] original, int step, Way way, int seed)
    {
        byte[] file = [.. original];
        Random random = new(seed);

        if (way == Way.Values)
        {
            DamageValues(file, Levels[step], random);

            return file;
        }

        bool[] damaged = new bool[file.Length];
        int count = 0;

        for (int index = 0; index <= step; index++)
        {
            int goal = (int)((long)file.Length * Levels[index] / 1000);

            while (count < goal)
            {
                Way kind = way;

                if (way == Way.Mixed)
                {
                    kind = (Way)random.Next(3);
                }

                int at = random.Next(file.Length);
                int length = 1;

                if (kind == Way.Pieces)
                {
                    length = random.Next(2, 257);
                }
                else if (kind == Way.Blocks)
                {
                    at = at / 512 * 512;
                    length = 512;
                }

                for (int position = at; position < Math.Min(at + length, file.Length) && count < goal; position++)
                {
                    if (damaged[position] == true)
                    {
                        continue;
                    }

                    damaged[position] = true;
                    count++;

                    if (kind == Way.Blocks)
                    {
                        file[position] = 0;
                    }
                    else
                    {
                        // Never the byte that was there.
                        file[position] ^= (byte)random.Next(1, 256);
                    }
                }
            }
        }

        return file;
    }

    /// <summary>Changes a share of the letters and digits in attribute values and text. Namespaces and entities are left, or the part would only be refused.</summary>
    private static void DamageValues(byte[] file, int level, Random random)
    {
        bool tag = false;
        bool quoted = false;
        bool keep = false;

        for (int index = 0; index < file.Length; index++)
        {
            char current = (char)file[index];

            if (quoted == true)
            {
                quoted = current != '"';
            }
            else if (tag == true)
            {
                if (current == '"')
                {
                    quoted = true;
                    int space = file.AsSpan(0, index).LastIndexOf((byte)' ');
                    keep = space < 0 || file.AsSpan(space + 1).StartsWith("xmlns"u8) == true || file.AsSpan(space + 1).StartsWith("version"u8) == true || file.AsSpan(space + 1).StartsWith("encoding"u8) == true || file.AsSpan(space + 1).StartsWith("standalone"u8) == true;
                }

                tag = current != '>';
            }
            else if (current == '<')
            {
                tag = true;
            }

            if (current == '&')
            {
                // Past the entity: the draw below still happens once per letter outside it, whatever the level.
                int end = file.AsSpan(index).IndexOf((byte)';');
                index += Math.Max(end, 0);

                continue;
            }

            if (char.IsAsciiLetterOrDigit(current) == false || (tag == true && (quoted == false || keep == true)))
            {
                continue;
            }

            // One draw decides at which level the byte is damaged, so that a higher level has every damage of a lower one.
            int draw = random.Next(1000);
            int other = random.Next(1, 10);

            if (draw >= level)
            {
                continue;
            }

            if (char.IsAsciiDigit(current) == true)
            {
                file[index] = (byte)('0' + ((current - '0' + other) % 10));
            }
            else if (char.IsAsciiLetterLower(current) == true)
            {
                file[index] = (byte)('a' + ((current - 'a' + other) % 26));
            }
            else
            {
                file[index] = (byte)('A' + ((current - 'A' + other) % 26));
            }
        }
    }

    /// <summary>
    /// Damages a sample of the files step by step and prints how many open and how many of their cells are still read with
    /// the right value. A measurement and not a test: run it before and after a change to how damaged files are read.
    /// </summary>
    /// <param name="files">How many files to damage in each way.</param>
    /// <param name="seed">The seed of the choice and the damage.</param>
    public static async Task ReportAsync(int files, int seed)
    {
        foreach ((Place place, Way way) in Kinds.Distinct())
        {
            Random random = new(seed);
            int[] opened = new int[Levels.Length];
            long[] right = new long[Levels.Length];
            double[] slowest = new double[Levels.Length];
            long cells = 0;
            object gate = new();
            (byte[] File, int Seed)[] sample = [.. Enumerable.Range(0, files).Select(_ => (RealFiles.Pick((uint)random.NextInt64(1L << 32)).Data, random.Next()))];

            await Parallel.ForEachAsync(sample, new ParallelOptions { MaxDegreeOfParallelism = 8 }, async (item, cancellationToken) =>
            {
                bool readable = (await DamagedFile.ReadCellsAsync(item.File)).IsSuccess(out Dictionary<(string Sheet, int Row, int Column), CellValue>? original);
                original ??= [];

                lock (gate)
                {
                    cells += original.Count;
                }

                for (int step = 0; step < Levels.Length; step++)
                {
                    byte[] damaged = Damage(item.File, step, place, way, item.Seed);
                    long started = Stopwatch.GetTimestamp();
                    Result<Dictionary<(string Sheet, int Row, int Column), CellValue>> read = await DamagedFile.ReadCellsAsync(damaged);
                    double milliseconds = Stopwatch.GetElapsedTime(started).TotalMilliseconds;

                    lock (gate)
                    {
                        slowest[step] = Math.Max(slowest[step], milliseconds);

                        if (read.IsSuccess(out Dictionary<(string Sheet, int Row, int Column), CellValue>? left) == true)
                        {
                            opened[step]++;
                            right[step] += original.Count(cell => left.TryGetValue(cell.Key, out CellValue value) == true && value == cell.Value);
                        }
                    }
                }
            });

            Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"{place}, {way}: {files} files, {cells} cells"));
            Console.WriteLine("  damaged   opened    cells   slowest");

            for (int step = 0; step < Levels.Length; step++)
            {
                Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"  {Levels[step] / 10.0,5:0.0} % {100.0 * opened[step] / Math.Max(files, 1),6:0} % {100.0 * right[step] / Math.Max(cells, 1),6:0} % {slowest[step],6:0} ms"));
            }

            Console.WriteLine();
        }
    }
}
