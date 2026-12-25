using System.Diagnostics;
using System.Globalization;
using System.Text;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>xlsx-cost</c> — a small file must not take much memory or time. The other targets only notice what takes ten
/// seconds; this one goes looking: it keeps the inputs that took the most and makes the next ones out of them. The
/// harness is the one of <c>xlsx-part</c>, so an input is a part of the template workbook.
/// </summary>
internal static class CostTarget
{
    /// <summary>What reading, calculating, changing and saving a file of a few thousand characters may allocate.</summary>
    private const long MaxAllocated = 400L * 1024 * 1024;

    private static readonly TimeSpan MaxTime = TimeSpan.FromSeconds(2.5);

    private const int Kept = 24;

    /// <summary>The costliest inputs so far; what a run costs is only used to choose what to try next.</summary>
    private static readonly List<(double Cost, byte[] Input)> Costliest = [];

    public static FuzzTarget Create()
    {
        return new FuzzTarget("xlsx-cost", "looks for small files that take much memory or time", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        if (Costliest.Count < Kept || random.Next(4) == 0)
        {
            return PackageTarget.Generate(random);
        }

        byte[] parent = Costliest[random.Next(Costliest.Count)].Input;
        string text = Encoding.UTF8.GetString(parent.AsSpan(1));

        // Numbers are what makes a small file large: a row, a count, the end of a range.
        if (random.Next(2) == 0)
        {
            text = Grow(random, text);
        }
        else
        {
            text = Inputs.Mutate(random, text, PackageTarget.Tokens);
        }

        return [parent[0], .. Encoding.UTF8.GetBytes(text)];
    }

    /// <summary>Puts an edge value in place of one of the numbers.</summary>
    private static string Grow(Random random, string text)
    {
        List<int> starts = [];

        for (int index = 1; index < text.Length; index++)
        {
            if (char.IsAsciiDigit(text[index]) == true && char.IsAsciiDigit(text[index - 1]) == false)
            {
                starts.Add(index);
            }
        }

        if (starts.Count == 0)
        {
            return text;
        }

        int start = starts[random.Next(starts.Count)];
        int end = start;

        while (end < text.Length && char.IsAsciiDigit(text[end]) == true)
        {
            end++;
        }

        string[] values = ["1048576", "16384", "1000000", "99999", "409", "255", "2147483647", "8191", "65000"];

        return text[..start] + Inputs.Pick(random, values) + text[end..];
    }

    private static async Task RunAsync(byte[] input)
    {
        (long allocated, TimeSpan time) = await MeasureAsync(input);

        // The runtime's counter is now and then off by gigabytes, and another process can take the computer for a second:
        // what is really in the input is there every time.
        for (int again = 0; again < 3 && (allocated is < 0 or > MaxAllocated || time > MaxTime); again++)
        {
            (long nextAllocated, TimeSpan nextTime) = await MeasureAsync(input);

            if (nextAllocated >= 0 && (allocated < 0 || nextAllocated < allocated))
            {
                allocated = nextAllocated;
            }

            time = TimeSpan.FromTicks(Math.Min(time.Ticks, nextTime.Ticks));
        }

        Keep(input, (allocated / 1e6) + (time.TotalMilliseconds / 2));

        if (PackageTarget.DumpDirectory.Length > 0)
        {
            Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"Allocated {allocated / 1e6:0.0} MB in {time.TotalMilliseconds:0} ms"));
        }

        Check(input, allocated, time);
    }

    private static async Task<(long Allocated, TimeSpan Time)> MeasureAsync(byte[] input)
    {
        long before = GC.GetTotalAllocatedBytes(true);
        long started = Stopwatch.GetTimestamp();

        try
        {
            await PackageTarget.RunAsync(input);
        }
        catch (InvalidDataException)
        {
            // Damaged, and what it took to find out counts too.
        }

        return (GC.GetTotalAllocatedBytes(true) - before, Stopwatch.GetElapsedTime(started));
    }

    private static void Keep(byte[] input, double cost)
    {
        if (Costliest.Exists(kept => kept.Input.AsSpan().SequenceEqual(input)) == true)
        {
            return;
        }

        Costliest.Add((cost, input));
        Costliest.Sort((left, right) => right.Cost.CompareTo(left.Cost));

        if (Costliest.Count > Kept)
        {
            Costliest.RemoveAt(Kept);
        }
    }

    private static void Check(byte[] input, long allocated, TimeSpan time)
    {
        if (allocated > MaxAllocated)
        {
            throw new InvariantViolationException(string.Create(CultureInfo.InvariantCulture, $"An input of {input.Length} bytes allocates {allocated / 1048576} MB in {time.TotalSeconds:0.0} s."));
        }

        if (time > MaxTime)
        {
            throw new InvariantViolationException(string.Create(CultureInfo.InvariantCulture, $"An input of {input.Length} bytes takes {time.TotalSeconds:0.0} s."));
        }
    }

    /// <summary>Prints what the costliest inputs took, for setting the limits.</summary>
    public static void Report()
    {
        foreach ((double cost, byte[] input) in Costliest.Take(5))
        {
            Console.WriteLine(string.Create(CultureInfo.InvariantCulture, $"  cost {cost:0} from {input.Length} bytes, part {input[0] % PackageTarget.Parts.Length}"));
        }
    }
}
