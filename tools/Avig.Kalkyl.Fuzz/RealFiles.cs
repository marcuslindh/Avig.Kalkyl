using System.Text;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// The real workbooks that <c>xlsx-corrupt</c> and <c>xlsx-decay</c> damage: those that
/// <c>tests/Avig.Kalkyl.Compatibility/download.ps1</c> fetches (Excel, LibreOffice, Google Sheets, WPS) and those the
/// samples write to <c>artifacts/</c>, which have every feature of the package. Without any, the template of <c>xlsx-part</c>.
/// </summary>
internal static class RealFiles
{
    private const int MaxFile = 256 * 1024;

    private const int SmallFile = 40 * 1024;

    private static readonly Lazy<(uint Key, string Name, byte[] Data)[]> Files = new(Find);

    /// <summary>The name and bytes of every file.</summary>
    public static IEnumerable<(uint Key, string Name, byte[] Data)> All => Files.Value;

    /// <summary>
    /// The file whose key is nearest to a number. The key is a hash of the name and not the place in the list, so that a
    /// recipe mostly still picks the same file when others are added.
    /// </summary>
    public static (uint Key, string Name, byte[] Data) Pick(uint key)
    {
        return Files.Value.MinBy(file => Math.Min(file.Key - key, key - file.Key));
    }

    /// <summary>As <see cref="Pick"/>, among the files of at most 40 KB: for a target that goes through the whole workbook many times.</summary>
    public static (uint Key, string Name, byte[] Data) PickSmall(uint key)
    {
        return Files.Value.Where(file => file.Data.Length <= SmallFile).DefaultIfEmpty(Files.Value[0]).MinBy(file => Math.Min(file.Key - key, key - file.Key));
    }

    private static (uint Key, string Name, byte[] Data)[] Find()
    {
        List<(uint Key, string Name, byte[] Data)> files = [];
        string root = Path.GetFullPath(Path.Combine(Program.ProjectDirectory(), "..", ".."));

        foreach (string folder in new[] { "tests/Avig.Kalkyl.Compatibility/files", "artifacts/features", "artifacts/gallery" })
        {
            string directory = Path.Combine(root, folder);

            if (Directory.Exists(directory) == false)
            {
                continue;
            }

            foreach (string path in Directory.GetFiles(directory, "*.xlsx", SearchOption.AllDirectories).Order(StringComparer.Ordinal))
            {
                if (new FileInfo(path).Length <= MaxFile)
                {
                    string name = Path.GetRelativePath(root, path).Replace('\\', '/');
                    files.Add((KeyOf(name), name, File.ReadAllBytes(path)));
                }
            }
        }

        if (files.Count == 0)
        {
            files.Add((0, "(template)", PackageTarget.Template()));
        }

        return [.. files];
    }

    /// <summary>FNV-1a, then mixed: FNV alone gives names that differ only at the end nearly the same key.</summary>
    private static uint KeyOf(string name)
    {
        uint hash = 2166136261;

        foreach (byte current in Encoding.UTF8.GetBytes(name))
        {
            hash = (hash ^ current) * 16777619;
        }

        hash = (hash ^ (hash >> 16)) * 0x85EBCA6B;
        hash = (hash ^ (hash >> 13)) * 0xC2B2AE35;

        return hash ^ (hash >> 16);
    }
}
