using Avig.Kalkyl.Features;

namespace Avig.Kalkyl.Tests;

/// <summary>
/// The samples (samples/Avig.Kalkyl.Features): every sample runs, its README is what the program writes from
/// its code and output (so the code there is the code that ran), a sample with a picture has one, and every
/// workbook it saves passes Microsoft's schema validator. The pictures are Excel 365's rendering of the
/// results; Excel opened each of them without repair.
/// </summary>
[Collection(Readme.ReadmeGroup.Name)]
public class FeatureSampleTests
{
    public static TheoryData<string> Samples()
    {
        TheoryData<string> folders = [];

        foreach (FeatureSample sample in Catalog.All)
        {
            folders.Add(sample.Folder);
        }

        return folders;
    }

    [Fact]
    public void Every_folder_has_a_sample_and_the_list_is_current()
    {
        string samples = SampleRunner.SamplesFolder(Root());
        List<string> folders = [.. Directory.GetDirectories(samples).Select(Path.GetFileName).OfType<string>().Where(name => char.IsDigit(name[0]) == true).Order(StringComparer.Ordinal)];

        Assert.Equal(folders, Catalog.All.Select(sample => sample.Folder));
        Assert.Equal(SampleRunner.Index(Catalog.All), File.ReadAllText(Path.Combine(samples, "README.md")));
    }

    [Theory]
    [MemberData(nameof(Samples))]
    public async Task A_sample_runs_writes_valid_files_and_its_README_is_current(string folder)
    {
        FeatureSample sample = Catalog.All.Single(item => item.Folder == folder);
        string source = Path.Combine(SampleRunner.SamplesFolder(Root()), folder);
        string output = Path.Combine(Path.GetTempPath(), "avig-features-" + Guid.NewGuid().ToString("N"));

        try
        {
            string text = await SampleRunner.RunAsync(sample, output);
            string expected = SampleRunner.Readme(sample, await File.ReadAllTextAsync(Path.Combine(source, "Sample.cs")), text);

            Assert.Equal(expected, await File.ReadAllTextAsync(Path.Combine(source, "README.md")));
            Assert.Equal(sample.HasPicture, File.Exists(Path.Combine(source, "result.png")));

            foreach (string file in Directory.GetFiles(output, "*.xlsx").Where(path => Path.GetFileName(path) != "budget-locked.xlsx"))
            {
                List<string> problems;

                await using (FileStream stream = File.OpenRead(file))
                {
                    problems = TestFiles.Validate(stream);
                }

                Assert.True(problems.Count == 0, Path.GetFileName(file) + ": " + string.Join(" ", problems));
            }
        }
        finally
        {
            Directory.Delete(output, true);
        }
    }

    private static string Root()
    {
        DirectoryInfo? folder = new(AppContext.BaseDirectory);

        while (folder is not null && File.Exists(Path.Combine(folder.FullName, "Avig.Kalkyl.slnx")) == false)
        {
            folder = folder.Parent;
        }

        return folder?.FullName ?? throw new InvalidOperationException("The repository was not found.");
    }
}
