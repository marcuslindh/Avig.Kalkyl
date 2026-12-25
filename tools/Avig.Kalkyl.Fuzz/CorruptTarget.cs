using System.Buffers.Binary;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>xlsx-corrupt</c> — a real workbook damaged in 1 to 20 places (see <see cref="FileDamage"/>), then put through
/// <see cref="DamagedFile"/>. The input is not the file but a recipe for the damage, so a finding is a few bytes long and
/// holds nothing of someone else's file; <c>--repro FILE --dump DIR</c> writes the damaged file and what was saved.
/// </summary>
internal static class CorruptTarget
{
    /// <summary>The file (4 bytes) and what to do with it (1 byte).</summary>
    private const int Header = 5;

    public static FuzzTarget Create()
    {
        return new FuzzTarget("xlsx-corrupt", "a real workbook damaged in 1-20 places; read, changed, saved, reopened, saved again", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        // Mostly a few damages: with many, little of the file is left to go wrong in.
        int steps = random.Next(1, 5);

        if (random.Next(4) == 0)
        {
            steps = random.Next(1, FileDamage.MaxSteps + 1);
        }

        byte[] recipe = new byte[Header + (steps * FileDamage.StepLength)];
        random.NextBytes(recipe);

        // Half the recipes damage only the parts, which is where a file still opens afterwards.
        if (random.Next(2) == 0)
        {
            for (int step = 0; step < steps; step++)
            {
                recipe[Header + (step * FileDamage.StepLength)] |= 8;
            }
        }

        return recipe;
    }

    private static async Task RunAsync(byte[] input)
    {
        if (input.Length < Header)
        {
            return;
        }

        (_, string name, byte[] file) = RealFiles.Pick(BinaryPrimitives.ReadUInt32LittleEndian(input));

        if (PackageTarget.DumpDirectory.Length > 0)
        {
            Console.WriteLine($"File: {name}, change {input[4] & 3}, {(input.Length - Header) / FileDamage.StepLength} damages");
        }

        await DamagedFile.CheckAsync(FileDamage.Corrupt(file, input.AsSpan(Header), key => RealFiles.Pick(key).Data), input[4]);
    }

    /// <summary>
    /// Runs every real workbook undamaged, in each of the four ways, with and without things added. What fails here is wrong in the package or in the
    /// checks and not in the damage, so this comes before any other run.
    /// </summary>
    public static async Task<int> CheckUndamagedAsync()
    {
        int failures = 0;
        int files = 0;
        object gate = new();

        await Parallel.ForEachAsync(RealFiles.All, new ParallelOptions { MaxDegreeOfParallelism = 8 }, async (file, _) =>
        {
            for (byte how = 0; how < 8; how++)
            {
                try
                {
                    await DamagedFile.CheckAsync(file.Data, (byte)((how & 3) | 4 | ((how & 4) << 2)));
                }
                catch (Exception exception)
                {
                    lock (gate)
                    {
                        failures++;
                        Console.WriteLine($"  FAIL {file.Name}, change {how}: {exception.GetType().Name}: {exception.Message}");
                    }
                }
            }

            Interlocked.Increment(ref files);
        });

        Console.WriteLine($"{files} undamaged files, {failures} failures.");

        return Math.Min(failures, 1);
    }
}
