using System.Text;

namespace Avig.Kalkyl.Features;

/// <summary>Runs a sample in a folder of its own and writes its README.</summary>
public static class SampleRunner
{
    /// <summary>The folder of the samples' sources and READMEs, in the repository.</summary>
    public static string SamplesFolder(string root)
    {
        return Path.Combine(root, "samples", "Avig.Kalkyl.Features");
    }

    /// <summary>
    /// Runs a sample with <paramref name="folder"/> as the current folder (emptied first) and the culture
    /// en-US, and gives what it wrote to the console. The current folder and the console are the
    /// process's, so samples run one at a time.
    /// </summary>
    public static async Task<string> RunAsync(FeatureSample sample, string folder)
    {
        ArgumentNullException.ThrowIfNull(sample);

        // The files of an earlier run go; the folder stays, since a synchronised folder may refuse its removal.
        Directory.CreateDirectory(folder);

        foreach (string file in Directory.EnumerateFiles(folder, "*", SearchOption.AllDirectories))
        {
            File.Delete(file);
        }

        string directory = Environment.CurrentDirectory;
        TextWriter console = Console.Out;
        CultureInfo culture = CultureInfo.CurrentCulture;
        StringWriter output = new();

        try
        {
            Environment.CurrentDirectory = folder;
            CultureInfo.CurrentCulture = CultureInfo.GetCultureInfo("en-US");
            await sample.PrepareAsync();
            Console.SetOut(output);
            await sample.RunAsync();
        }
        finally
        {
            Console.SetOut(console);
            Environment.CurrentDirectory = directory;
            CultureInfo.CurrentCulture = culture;
        }

        return output.ToString().ReplaceLineEndings("\n").TrimEnd();
    }

    /// <summary>The code between <c>#region sample</c> and <c>#endregion</c> in the sample's source, without its indent.</summary>
    public static string Code(string source)
    {
        List<string> lines = [];
        bool inside = false;

        foreach (string line in source.ReplaceLineEndings("\n").Split('\n'))
        {
            if (line.Trim() == "#region sample")
            {
                inside = true;

                continue;
            }

            if (inside == true && line.Trim() == "#endregion")
            {
                break;
            }

            if (inside == true)
            {
                lines.Add(line);
            }
        }

        int indent = lines.Where(line => line.Trim().Length > 0).Select(line => line.Length - line.TrimStart().Length).DefaultIfEmpty(0).Min();

        return string.Join("\n", lines.Select(line => line[Math.Min(indent, line.Length)..])).Trim('\n');
    }

    /// <summary>The sample's README: the text, the code, the picture or the output, and how to run it.</summary>
    public static string Readme(FeatureSample sample, string source, string output)
    {
        ArgumentNullException.ThrowIfNull(sample);
        StringBuilder text = new();
        text.Append("# ").Append(sample.Title).Append("\n\n");
        text.Append(sample.Description.ReplaceLineEndings("\n").Trim()).Append("\n\n");

        if (sample.Prepared.Length > 0)
        {
            text.Append(sample.Prepared.Trim()).Append("\n\n");
        }

        text.Append("## Code\n\n```csharp\n").Append(Code(source)).Append("\n```\n\n");
        text.Append("## Result\n\n");

        if (sample.HasPicture == true)
        {
            text.Append('`').Append(sample.ResultFile).Append("` in Excel:\n\n");
            text.Append("![").Append(sample.Title).Append(" in Excel](result.png)\n\n");
        }

        if (output.Length > 0)
        {
            text.Append("The console:\n\n```text\n").Append(output).Append("\n```\n\n");
        }

        text.Append("## Run it\n\n```\ndotnet run --project samples/Avig.Kalkyl.Features -- --only ").Append(sample.Folder).Append("\n```\n\n");
        text.Append("The files are written to `artifacts/features/").Append(sample.Folder).Append("`. [All samples](../README.md)\n");

        return text.ToString().Replace("\n", "\r\n", StringComparison.Ordinal);
    }

    /// <summary>The list of every sample, for the samples' own README.</summary>
    public static string Index(IReadOnlyList<FeatureSample> samples)
    {
        StringBuilder text = new();
        text.Append("# Samples\n\n");
        text.Append("One small program per feature of Avig.Kalkyl. Each folder has the code (`Sample.cs`, the part between\n");
        text.Append("`#region sample` and `#endregion`), a README with the code and what it gives, and a picture of the\n");
        text.Append("result as Excel 365 shows it when there is something to see. The READMEs are written by the program,\n");
        text.Append("and a test checks that they are what the samples give.\n\n");
        text.Append("```\ndotnet run --project samples/Avig.Kalkyl.Features                      (every sample, with pictures)\n");
        text.Append("dotnet run --project samples/Avig.Kalkyl.Features -- --only 12-create-a-workbook\n");
        text.Append("dotnet run --project samples/Avig.Kalkyl.Features -- --no-render       (no Excel needed)\n```\n\n");
        text.Append("| Sample | What it shows |\n| --- | --- |\n");

        foreach (FeatureSample sample in samples)
        {
            string first = sample.Description.ReplaceLineEndings(" ").Trim();
            int end = first.IndexOf(". ", StringComparison.Ordinal);

            if (end > 0)
            {
                first = first[..(end + 1)];
            }

            text.Append("| [").Append(sample.Title).Append("](").Append(sample.Folder).Append("/README.md) | ").Append(first.Replace("|", "\\|", StringComparison.Ordinal)).Append(" |\n");
        }

        return text.ToString().Replace("\n", "\r\n", StringComparison.Ordinal);
    }
}
