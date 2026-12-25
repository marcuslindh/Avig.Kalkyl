using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// The independent judge: Microsoft's schema validator on what the package saved. The other checks read the file with
/// the package itself, so they cannot see that both the writer and the reader have the same thing wrong.
/// </summary>
internal static class SchemaJudge
{
    /// <summary>
    /// Fails when the saved file breaks a rule of the schema that the file it came from does not break: a real workbook
    /// has faults of its own, and what the package copies keeps them.
    /// </summary>
    /// <param name="original">The file the workbook was opened from, or null when it was made here.</param>
    /// <param name="saved">What was saved.</param>
    public static void Check(byte[]? original, byte[] saved)
    {
        HashSet<string> before = [];

        if (original is not null && TryValidate(original, out List<(string Rule, string Where)> own) == true)
        {
            before = [.. own.Select(problem => problem.Rule)];
        }
        else if (original is not null)
        {
            // The validator cannot open the file this came from, so it has nothing to say about the copy.
            return;
        }

        if (TryValidate(saved, out List<(string Rule, string Where)> problems) == false)
        {
            throw new InvariantViolationException($"Microsoft's library cannot open the saved file: {problems[0].Where}");
        }

        foreach ((string rule, string where) in problems)
        {
            if (before.Contains(rule) == false)
            {
                throw new InvariantViolationException($"The saved file breaks the schema: {where}: {rule}");
            }
        }
    }

    /// <summary>Prints what the validator says about a file.</summary>
    public static int Print(string file)
    {
        _ = TryValidate(File.ReadAllBytes(file), out List<(string Rule, string Where)> problems);

        foreach ((string rule, string where) in problems)
        {
            Console.WriteLine($"{where}: {rule}");
        }

        return Math.Min(problems.Count, 1);
    }

    private static bool TryValidate(byte[] file, out List<(string Rule, string Where)> problems)
    {
        problems = [];

        try
        {
            using SpreadsheetDocument document = SpreadsheetDocument.Open(new MemoryStream(file), false);
            OpenXmlValidator validator = new(FileFormatVersions.Microsoft365) { MaxNumberOfErrors = 0 };

            foreach (ValidationErrorInfo error in validator.Validate(document))
            {
                problems.Add((error.Description, $"{error.Part?.Uri} {error.Path?.XPath}"));
            }

            return true;
        }
        catch (Exception exception) when (exception is OpenXmlPackageException or InvalidDataException or IOException or FormatException or System.Xml.XmlException or InvalidOperationException or ArgumentException or UriFormatException or KeyNotFoundException)
        {
            problems.Add((string.Empty, $"{exception.GetType().Name}: {exception.Message}"));

            return false;
        }
    }
}
