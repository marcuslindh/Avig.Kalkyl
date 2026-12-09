using Avig.Kalkyl.Samples;

namespace Avig.Kalkyl.Features;

/// <summary>
/// Runs the samples, writes each one's README from its code and output and, with Excel on the machine,
/// takes the pictures of the results.
/// </summary>
/// <example>
/// dotnet run --project samples/Avig.Kalkyl.Features                              (every sample, with pictures)
/// dotnet run --project samples/Avig.Kalkyl.Features -- --only 12-create-a-workbook
/// dotnet run --project samples/Avig.Kalkyl.Features -- --no-render               (no Excel needed)
/// </example>
internal static class Program
{
    public static async Task<int> Main(string[] args)
    {
        string root = RepositoryRoot();
        string samples = SampleRunner.SamplesFolder(root);
        string only = Option(args, "--only", string.Empty);
        bool render = args.Contains("--no-render") == false;
        List<RenderJob> jobs = [];

        foreach (FeatureSample sample in Catalog.All)
        {
            if (only.Length > 0 && sample.Folder != only)
            {
                continue;
            }

            string output = Path.Combine(root, "artifacts", "features", sample.Folder);
            string folder = Path.Combine(samples, sample.Folder);
            string text = await SampleRunner.RunAsync(sample, output);
            string source = await File.ReadAllTextAsync(Path.Combine(folder, "Sample.cs"));
            await File.WriteAllTextAsync(Path.Combine(folder, "README.md"), SampleRunner.Readme(sample, source, text));
            Console.WriteLine($"ran       {sample.Folder}");

            if (sample.HasPicture == true)
            {
                jobs.Add(new RenderJob(Path.Combine(output, sample.ResultFile), sample.ResultSheet, sample.ResultRange, Path.Combine(folder, "result.png")));
            }
        }

        if (only.Length == 0)
        {
            await File.WriteAllTextAsync(Path.Combine(samples, "README.md"), SampleRunner.Index(Catalog.All));
        }

        if (render == false || jobs.Count == 0)
        {
            return 0;
        }

        IReadOnlyList<string> problems = ["The pictures need Excel on Windows; run with --no-render elsewhere."];

        if (OperatingSystem.IsWindows() == true)
        {
            // Guarded by the check above; the platform analyzer does not follow "== true".
#pragma warning disable CA1416
            problems = ExcelRenderer.Render(jobs, TimeSpan.FromMinutes(15));
#pragma warning restore CA1416
        }

        foreach (string problem in problems)
        {
            Console.Error.WriteLine(problem);
        }

        return problems.Count;
    }

    private static string Option(string[] args, string name, string fallback)
    {
        int index = Array.IndexOf(args, name);

        if (index >= 0 && index + 1 < args.Length)
        {
            return args[index + 1];
        }

        return fallback;
    }

    /// <summary>The folder with Avig.Kalkyl.slnx, found from the program's own folder.</summary>
    private static string RepositoryRoot()
    {
        DirectoryInfo? folder = new(AppContext.BaseDirectory);

        while (folder is not null)
        {
            if (File.Exists(Path.Combine(folder.FullName, "Avig.Kalkyl.slnx")) == true)
            {
                return folder.FullName;
            }

            folder = folder.Parent;
        }

        throw new InvalidOperationException("Run the samples from the repository: Avig.Kalkyl.slnx was not found above " + AppContext.BaseDirectory);
    }
}
