using System.Diagnostics;
using System.Globalization;
using SharpFuzz;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// Fuzz harness for Avig.Kalkyl. Runs a target under libFuzzer (through <c>fuzz.ps1</c>), as
/// a seeded smoke run without coverage feedback, or on one saved input to show the exception.
/// </summary>
internal static class Program
{
    /// <summary>An input that takes longer than this is saved, because a hang is a finding too.</summary>
    // Above the two seconds the formula targets give each of their two steps before the token stops
    // it: a step stopped by its token is not a finding, one that runs on past it is.
    private static readonly TimeSpan SlowInput = TimeSpan.FromSeconds(5);

    private static readonly FuzzTarget[] Targets =
    [
        PackageTarget.Create(),
        CorruptTarget.Create(),
        DecayTarget.Create(),
        VariantTarget.Create(),
        RecalculateTarget.Create(),
        WritersTarget.Create(),
        BrokenTarget.Create(),
        CostTarget.Create(),
        EditTarget.Create(),
        ZipTarget.Create(),
        EncryptedTarget.Create(),
        AttributeSweepTarget.Create(),
        FormulaTargets.Evaluate(),
        FormulaTargets.Sweep(),
        FormulaTargets.Shift(),
        RoundTripTarget.Create(),
        ValueTargets.CellText(),
        ValueTargets.ExcelDate(),
        ValueTargets.Address(),
    ];

    private static async Task<int> Main(string[] args)
    {
        if (args.Length == 0)
        {
            PrintUsage();

            return 1;
        }

        string name = args[0].ToLowerInvariant();
        FuzzTarget[] selected;

        if (name == "all")
        {
            selected = Targets;
        }
        else
        {
            selected = Targets.Where(target => target.Name == name).ToArray();
        }

        if (selected.Length == 0)
        {
            Console.Error.WriteLine($"Unknown target '{args[0]}'.");
            PrintUsage();

            return 1;
        }

        if (TryGetOption(args, "--repro", out string? reproFile) == true)
        {
            if (TryGetOption(args, "--dump", out string? dumpDirectory) == true)
            {
                PackageTarget.DumpDirectory = Path.GetFullPath(dumpDirectory);
            }

            return await ReproAsync(selected[0], reproFile);
        }

        int seed = Random.Shared.Next();

        if (TryGetOption(args, "--seed", out string? seedText) == true)
        {
            seed = int.Parse(seedText, CultureInfo.InvariantCulture);
        }

        if (TryGetOption(args, "--write-corpus", out string? countText) == true)
        {
            return WriteCorpus(selected, int.Parse(countText, CultureInfo.InvariantCulture), seed);
        }

        if (TryGetOption(args, "--excel-formulas", out string? written) == true)
        {
            int formulas = 2_000;

            if (TryGetOption(args, "--iter", out string? formulaText) == true)
            {
                formulas = int.Parse(formulaText, CultureInfo.InvariantCulture);
            }

            return await ExcelFormulas.WriteAsync(written, formulas, seed);
        }

        if (TryGetOption(args, "--excel-files", out string? excelFiles) == true)
        {
            int files = 300;

            if (TryGetOption(args, "--iter", out string? filesText) == true)
            {
                files = int.Parse(filesText, CultureInfo.InvariantCulture);
            }

            return await ExcelFiles.WriteAsync(Path.GetFullPath(excelFiles), files, seed);
        }

        if (TryGetOption(args, "--excel-compare", out string? compared) == true)
        {
            return await ExcelFormulas.CompareAsync(compared);
        }

        if (TryGetOption(args, "--judge", out string? judged) == true)
        {
            return SchemaJudge.Print(judged);
        }

        if (TryGetOption(args, "--shrink", out string? shrink) == true)
        {
            byte[] recipe = await File.ReadAllBytesAsync(shrink);
            byte[] shrunk = selected[0].Name switch
            {
                "recalc" => await StepShrinker.ShrinkAsync(selected[0].RunAsync, recipe, 0, RecalculateTarget.StepLength),
                _ => await EditTarget.ShrinkAsync(recipe),
            };

            await File.WriteAllBytesAsync(shrink + ".min", shrunk);

            return 0;
        }

        if (HasFlag(args, "--undamaged") == true)
        {
            if (selected[0].Name == "xlsx-variant")
            {
                return await VariantTarget.CheckEachAsync();
            }

            return await CorruptTarget.CheckUndamagedAsync();
        }

        if (TryGetOption(args, "--report", out string? fileCount) == true)
        {
            await DecayTarget.ReportAsync(int.Parse(fileCount, CultureInfo.InvariantCulture), seed);

            return 0;
        }

        if (HasFlag(args, "--smoke") == true)
        {
            int iterations = 20_000;

            if (TryGetOption(args, "--iter", out string? iterationText) == true)
            {
                iterations = int.Parse(iterationText, CultureInfo.InvariantCulture);
            }

            return await SmokeAsync(selected, iterations, seed, HasFlag(args, "--trace"));
        }

        if (selected.Length != 1)
        {
            Console.Error.WriteLine("libFuzzer mode takes exactly one target.");

            return 1;
        }

        FuzzTarget only = selected[0];

        // libFuzzer calls a synchronous callback once per input and there is no caller to hand
        // a task to, so this is the one place the harness blocks.
#pragma warning disable AVIG0014
        Fuzzer.LibFuzzer.Run(span => RunExpectingRejectionsAsync(only, span.ToArray()).GetAwaiter().GetResult());
#pragma warning restore AVIG0014

        return 0;
    }

    /// <summary>
    /// Runs one input and swallows <see cref="InvalidDataException"/>, which is how the package
    /// says a file is damaged. Everything else is a finding: the package's other exceptions
    /// (<see cref="ArgumentException"/>, <see cref="InvalidOperationException"/>) mean the caller
    /// did something wrong, and the harness never does.
    /// </summary>
    private static async Task RunExpectingRejectionsAsync(FuzzTarget target, byte[] input)
    {
        try
        {
            await target.RunAsync(input);
        }
        catch (InvalidDataException)
        {
            // Expected: a damaged file, reported the way the README says it is.
        }
    }

    private static async Task<int> SmokeAsync(FuzzTarget[] targets, int iterations, int seed, bool trace)
    {
        Console.WriteLine($"Smoke fuzz: {iterations} inputs per target, seed {seed}");
        Console.WriteLine();
        int totalFindings = 0;

        for (int targetIndex = 0; targetIndex < targets.Length; targetIndex++)
        {
            FuzzTarget target = targets[targetIndex];
            Random random = new(seed + targetIndex);
            string findings = Path.Combine(ProjectDirectory(), "findings", target.Name);
            int passed = 0;
            int rejected = 0;
            int found = 0;
            long started = Stopwatch.GetTimestamp();

            for (int iteration = 0; iteration < iterations && found < 5; iteration++)
            {
                byte[] input = target.Generate(random);
                string inputName = string.Create(CultureInfo.InvariantCulture, $"{seed:x8}-{iteration:x6}.bin");

                if (trace == true)
                {
                    // A stack overflow ends the process without running any catch, so the only
                    // way to keep the input is to write it before it runs.
                    Directory.CreateDirectory(findings);
                    await File.WriteAllBytesAsync(Path.Combine(findings, "last-input.bin"), input);
                }

                long inputStarted = Stopwatch.GetTimestamp();

                try
                {
                    await target.RunAsync(input);
                    passed++;
                }
                catch (InvalidDataException)
                {
                    rejected++;
                }
                catch (Exception exception)
                {
                    found++;
                    string path = await SaveAsync(findings, "crash-" + inputName, input);
                    Console.Error.WriteLine($"  [{target.Name}] {exception.GetType().Name}: {Shorten(exception.Message, 160)}");
                    Console.Error.WriteLine($"      input of {input.Length} bytes -> {path}");
                }

                TimeSpan inputTime = Stopwatch.GetElapsedTime(inputStarted);

                if (inputTime > SlowInput)
                {
                    found++;
                    string path = await SaveAsync(findings, "slow-" + inputName, input);
                    Console.Error.WriteLine($"  [{target.Name}] slow input, {inputTime.TotalSeconds:0.0} s -> {path}");
                }
            }

            if (target.Name == "xlsx-cost")
            {
                CostTarget.Report();
            }

            TimeSpan elapsed = Stopwatch.GetElapsedTime(started);
            string status = "OK  ";

            if (found > 0)
            {
                status = "FAIL";
            }

            Console.WriteLine(string.Create(
                CultureInfo.InvariantCulture,
                $"  {status} {target.Name,-14} passed={passed,-7} rejected={rejected,-7} findings={found,-3} {elapsed.TotalSeconds,6:0.0}s"));
            totalFindings += found;
        }

        Console.WriteLine();

        if (totalFindings > 0)
        {
            Console.WriteLine($"FAIL: {totalFindings} findings, saved under findings/.");

            return 1;
        }

        Console.WriteLine("OK: no findings.");

        return 0;
    }

    /// <summary>Runs one saved input without swallowing anything, and prints the whole exception.</summary>
    private static async Task<int> ReproAsync(FuzzTarget target, string file)
    {
        byte[] input = await File.ReadAllBytesAsync(file);
        Console.WriteLine($"Repro: {target.Name}, {file}, {input.Length} bytes");

        try
        {
            await target.RunAsync(input);
            Console.WriteLine("(no exception)");

            return 0;
        }
        catch (Exception exception)
        {
            Console.WriteLine();
            Console.WriteLine(exception.ToString());

            return 1;
        }
    }

    /// <summary>Writes generated inputs to corpus/&lt;target&gt;/ as starting points for libFuzzer.</summary>
    private static int WriteCorpus(FuzzTarget[] targets, int count, int seed)
    {
        foreach (FuzzTarget target in targets)
        {
            Random random = new(seed);
            string directory = Path.Combine(ProjectDirectory(), "corpus", target.Name);
            Directory.CreateDirectory(directory);

            for (int index = 0; index < count; index++)
            {
                string name = string.Create(CultureInfo.InvariantCulture, $"seed-{index + 1:000}.bin");
                File.WriteAllBytes(Path.Combine(directory, name), target.Generate(random));
            }

            Console.WriteLine($"{target.Name}: {count} inputs in {directory}");
        }

        return 0;
    }

    private static async Task<string> SaveAsync(string directory, string name, byte[] input)
    {
        Directory.CreateDirectory(directory);
        string path = Path.Combine(directory, name);
        await File.WriteAllBytesAsync(path, input);

        return path;
    }

    /// <summary>The folder with the project file, so that findings and corpus land next to the code however the harness was started.</summary>
    internal static string ProjectDirectory()
    {
        DirectoryInfo? directory = new(AppContext.BaseDirectory);

        while (directory is not null)
        {
            if (File.Exists(Path.Combine(directory.FullName, "Avig.Kalkyl.Fuzz.csproj")) == true)
            {
                return directory.FullName;
            }

            directory = directory.Parent;
        }

        return Environment.CurrentDirectory;
    }

    private static bool HasFlag(string[] args, string flag)
    {
        return args.Any(argument => argument.Equals(flag, StringComparison.OrdinalIgnoreCase));
    }

    private static bool TryGetOption(string[] args, string option, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out string? value)
    {
        int index = Array.FindIndex(args, argument => argument.Equals(option, StringComparison.OrdinalIgnoreCase));
        value = null;

        if (index < 0 || index + 1 >= args.Length)
        {
            return false;
        }

        value = args[index + 1];

        return true;
    }

    private static string Shorten(string text, int length)
    {
        string line = text.ReplaceLineEndings(" ");

        if (line.Length <= length)
        {
            return line;
        }

        return line[..length] + "...";
    }

    private static void PrintUsage()
    {
        Console.WriteLine("Usage: Avig.Kalkyl.Fuzz <target|all> [--smoke [--iter N] [--seed S] [--trace]] [--repro FILE [--dump DIR]] [--write-corpus N]");
        Console.WriteLine("       Avig.Kalkyl.Fuzz xlsx-corrupt --undamaged        every real workbook without damage: run this first");
        Console.WriteLine("       Avig.Kalkyl.Fuzz xlsx-variant --undamaged        every real workbook with each rewrite alone");
        Console.WriteLine("       Avig.Kalkyl.Fuzz xlsx-decay --report FILES [--seed S]");
        Console.WriteLine("       Avig.Kalkyl.Fuzz xlsx-edit|recalc --shrink FILE  writes FILE.min with only the steps the finding needs");
        Console.WriteLine("       Avig.Kalkyl.Fuzz all --excel-formulas DIR [--iter N] [--seed S]   used by compare-with-excel.ps1");
        Console.WriteLine("       Avig.Kalkyl.Fuzz all --excel-compare DIR");
        Console.WriteLine("       Avig.Kalkyl.Fuzz all --excel-files DIR [--iter N] [--seed S]      used by check-in-excel.ps1");
        Console.WriteLine();
        Console.WriteLine("Without --smoke the target runs under libFuzzer; start it with fuzz.ps1.");
        Console.WriteLine();

        foreach (FuzzTarget target in Targets)
        {
            Console.WriteLine($"  {target.Name,-14} {target.Description}");
        }
    }
}
