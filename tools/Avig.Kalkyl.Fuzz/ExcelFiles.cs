namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// Files for Excel to judge: what <c>xlsx-edit</c> and <c>xlsx-variant</c> saved. The schema validator knows how an element
/// may look, but only Excel knows whether the parts fit together. check-in-excel.ps1 writes them and opens each one.
/// </summary>
internal static class ExcelFiles
{
    /// <summary>A larger file takes Excel long to open and has nothing the small ones lack.</summary>
    private const int MaxSize = 3_000_000;

    /// <summary>Writes the recipes' files to the folder: NNNN-edit.xlsx or NNNN-variant.xlsx, the recipe, and under input what each was made from.</summary>
    public static async Task<int> WriteAsync(string directory, int count, int seed)
    {
        // Only what an earlier run wrote is taken away: the folder is the caller's.
        string inputs = Path.Combine(directory, "input");
        Directory.CreateDirectory(inputs);

        foreach (string old in Directory.GetFiles(directory).Concat(Directory.GetFiles(inputs)).Where(IsOurs))
        {
            File.Delete(old);
        }

        string work = Path.Combine(directory, "work");
        TextWriter console = Console.Out;
        FuzzTarget[] targets = [EditTarget.Create(), VariantTarget.Create()];
        int written = 0;
        int findings = 0;

        for (int index = 0; index < count; index++)
        {
            FuzzTarget target = targets[index % targets.Length];
            byte[] recipe = target.Generate(new Random(HashCode.Combine(seed, index)));
            string kind = target.Name["xlsx-".Length..];
            string name = $"{index:0000}-{kind}";
            Directory.CreateDirectory(work);
            PackageTarget.DumpDirectory = work;
            Console.SetOut(TextWriter.Null);

            try
            {
                await target.RunAsync(recipe);
            }
            catch (Exception exception)
            {
                findings++;
                Console.SetOut(console);
                Console.WriteLine($"{name}: {exception.GetType().Name}: {exception.Message}");
            }
            finally
            {
                Console.SetOut(console);
                PackageTarget.DumpDirectory = string.Empty;
            }

            string saved = Path.Combine(work, "saved.xlsx");

            if (kind == "variant")
            {
                saved = Path.Combine(work, "saved-variant.xlsx");
            }

            if (File.Exists(saved) == true && new FileInfo(saved).Length <= MaxSize)
            {
                File.Copy(saved, Path.Combine(directory, name + ".xlsx"), true);
                File.Copy(Path.Combine(work, "input.xlsx"), Path.Combine(inputs, name + ".xlsx"), true);
                await File.WriteAllBytesAsync(Path.Combine(directory, name + ".bin"), recipe);
                written++;
            }

            Directory.Delete(work, true);
        }

        Console.WriteLine($"{written} files of {count} recipes in {directory}, seed {seed}, {findings} findings on the way.");

        return Math.Min(findings, 1);
    }

    private static bool IsOurs(string path)
    {
        string name = Path.GetFileNameWithoutExtension(path);

        return name.Length > 5 && name[..4].All(char.IsAsciiDigit) == true && (name.EndsWith("-edit", StringComparison.Ordinal) == true || name.EndsWith("-variant", StringComparison.Ordinal) == true);
    }
}
