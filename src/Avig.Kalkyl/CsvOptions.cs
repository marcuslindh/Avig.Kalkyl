using System.Globalization;
using System.Text;

namespace Avig.Kalkyl;

/// <summary>
/// How <see cref="Worksheet.ImportCsvAsync(Stream, CsvOptions?, CancellationToken)"/> reads a CSV
/// file and <see cref="Worksheet.ExportCsvAsync(Stream, CsvOptions?, CancellationToken)"/> writes one.
/// The defaults follow Excel: the culture's list separator (a comma in English, a semicolon where
/// the decimal separator is a comma), double quotes around fields that need them, and UTF-8.
/// </summary>
public sealed record CsvOptions
{
    private readonly char? delimiter;

    /// <summary>The field separator; null to find it from the first line when reading (comma, semicolon, tab or bar) and to use the culture's list separator when writing.</summary>
    public char? Delimiter
    {
        get => delimiter;
        init
        {
            if (value is '"' or '\r' or '\n')
            {
                throw new ArgumentException("A quote or a line break cannot separate fields.", nameof(Delimiter));
            }

            delimiter = value;
        }
    }

    /// <summary>The culture numbers and dates are read and written in; null for <see cref="Workbook.Culture"/>.</summary>
    public CultureInfo? Culture { get; init; }

    /// <summary>
    /// Reading: turn fields that look like numbers, percentages, dates (ISO, or the culture's short
    /// date) and TRUE/FALSE into those values. True unless set. Text that only looks like a number
    /// stays text when it would lose something: a leading zero (00123) or more than 15 digits.
    /// A field that starts with = is always text: a CSV file never brings formulas in.
    /// </summary>
    public bool DetectTypes { get; init; } = true;

    /// <summary>The encoding; null for UTF-8. Reading follows a byte order mark when the file has one; writing UTF-8 writes one, so that Excel reads the file as UTF-8.</summary>
    public Encoding? Encoding { get; init; }

    /// <summary>Reading: the cell the first field goes to. A1 unless set.</summary>
    public CellAddress Start { get; init; }

    /// <summary>
    /// Writing: put an apostrophe before text that starts with =, +, -, @, a tab or a carriage
    /// return, so that a spreadsheet that opens the file does not run it as a formula (CSV
    /// injection). Off unless set, since it changes the text.
    /// </summary>
    public bool EscapeFormulas { get; init; }
}
