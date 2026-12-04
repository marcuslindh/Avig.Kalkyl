using System.Globalization;
using System.Text;

namespace Avig.Kalkyl;

/// <content>Reading and writing CSV files.</content>
public sealed partial class Worksheet
{
    private static readonly string[] IsoDateFormats = ["yyyy-MM-dd", "yyyy-MM-dd HH:mm", "yyyy-MM-dd HH:mm:ss", "yyyy-MM-ddTHH:mm", "yyyy-MM-ddTHH:mm:ss", "yyyy-MM-dd HH:mm:ss.FFF", "yyyy-MM-ddTHH:mm:ss.FFF"];

    /// <summary>Reads a CSV file into the sheet. See <see cref="ImportCsvAsync(Stream, CsvOptions?, CancellationToken)"/>.</summary>
    /// <param name="path">The file.</param>
    /// <param name="options">How to read it; null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>As the stream overload, and NotFound, Forbidden or Conflict when the file cannot be read.</returns>
    public async Task<Result> ImportCsvAsync(string path, CsvOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        FileStream stream;

        try
        {
            stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 65536, true);
        }
        catch (FileNotFoundException)
        {
            return Result.NotFound($"'{path}' does not exist.");
        }
        catch (DirectoryNotFoundException)
        {
            return Result.NotFound($"The folder for '{path}' does not exist.");
        }
        catch (UnauthorizedAccessException)
        {
            return Result.Forbidden($"'{path}' may not be read.");
        }
        catch (IOException exception)
        {
            return Result.Conflict($"'{path}' could not be opened: {exception.Message}");
        }

        await using (stream)
        {
            return await ImportCsvAsync(stream, options, cancellationToken);
        }
    }

    /// <summary>
    /// Reads a CSV file into the sheet, from <see cref="CsvOptions.Start"/> (A1) on, as Excel's
    /// From Text/CSV does: fields in double quotes may hold separators, quotes (doubled) and line
    /// breaks, and with <see cref="CsvOptions.DetectTypes"/> numbers, dates and logical values become
    /// those values. Cells the file has no field for are left as they are.
    /// </summary>
    /// <param name="input">The stream. It is not closed.</param>
    /// <param name="options">How to read it; null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>
    /// Success; Invalid when a field is longer than a cell holds, the rows or columns go past the
    /// edge of the sheet, or the cells go past <see cref="KalkylLimits.MaxCells"/>. The rows before
    /// the one with the problem are in the sheet.
    /// </returns>
    public async Task<Result> ImportCsvAsync(Stream input, CsvOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(input);
        CsvOptions used = options ?? new CsvOptions();
        CultureInfo culture = used.Culture ?? Workbook.Culture;
        using StreamReader reader = new(input, used.Encoding ?? Encoding.UTF8, true, 65536, true);
        char[] buffer = new char[65536];
        int length = await reader.ReadBlockAsync(buffer, cancellationToken);
        int position = 0;
        char delimiter = used.Delimiter ?? FindDelimiter(buffer.AsSpan(0, length), culture);
        List<string> fields = [];
        StringBuilder field = new();
        int row = used.Start.Row;
        long cells = 0;
        bool quoted = false;
        bool wasQuoted = false;
        bool afterQuote = false;
        bool anything = false;

        while (true)
        {
            if (position == length)
            {
                length = await reader.ReadBlockAsync(buffer, cancellationToken);
                position = 0;

                if (length == 0)
                {
                    break;
                }
            }

            // A field or a row that cannot fit is refused at once, not after the rest of the stream is read.
            if (field.Length > CellValue.MaxTextLength || used.Start.Column + fields.Count >= CellAddress.MaxColumns)
            {
                fields.Add(field.ToString());

                return WriteCsvRow(fields, row, used, culture, ref cells);
            }

            char character = buffer[position];
            position++;
            anything = true;

            if (quoted == true)
            {
                if (character == '"')
                {
                    quoted = false;
                    afterQuote = true;
                }
                else
                {
                    field.Append(character);
                }
            }
            else if (character == '"' && afterQuote == true)
            {
                // A doubled quote inside quotes is one quote.
                field.Append('"');
                quoted = true;
                afterQuote = false;
            }
            else if (character == '"' && field.Length == 0 && wasQuoted == false)
            {
                quoted = true;
                wasQuoted = true;
            }
            else if (character == delimiter || character == '\n' || character == '\r')
            {
                afterQuote = false;

                fields.Add(field.ToString());
                field.Clear();
                wasQuoted = false;

                if (character == delimiter)
                {
                    continue;
                }

                // CR LF is one line break.
                if (character == '\r')
                {
                    if (position == length)
                    {
                        length = await reader.ReadBlockAsync(buffer, cancellationToken);
                        position = 0;
                    }

                    if (position < length && buffer[position] == '\n')
                    {
                        position++;
                    }
                }

                Result written = WriteCsvRow(fields, row, used, culture, ref cells);

                if (written.IsSuccess(out _, out _) == false)
                {
                    return written;
                }

                fields.Clear();
                row++;
                anything = false;
            }
            else
            {
                afterQuote = false;
                field.Append(character);
            }
        }

        if (anything == true)
        {
            fields.Add(field.ToString());

            return WriteCsvRow(fields, row, used, culture, ref cells);
        }

        return Result.Success();
    }

    /// <summary>Writes the sheet as a CSV file. See <see cref="ExportCsvAsync(Stream, CsvOptions?, CancellationToken)"/>.</summary>
    /// <param name="path">The file, replaced if it exists.</param>
    /// <param name="options">How to write it; null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>Success, or NotFound, Forbidden or Conflict when the file cannot be written.</returns>
    public async Task<Result> ExportCsvAsync(string path, CsvOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using MemoryStream buffer = new();
        await ExportCsvAsync(buffer, options, cancellationToken);

        try
        {
            await File.WriteAllBytesAsync(path, buffer.ToArray(), cancellationToken);
        }
        catch (DirectoryNotFoundException)
        {
            return Result.NotFound($"The folder for '{path}' does not exist.");
        }
        catch (UnauthorizedAccessException)
        {
            return Result.Forbidden($"'{path}' may not be written.");
        }
        catch (IOException exception)
        {
            return Result.Conflict($"'{path}' could not be written: {exception.Message}");
        }

        return Result.Success();
    }

    /// <summary>
    /// Writes the sheet from A1 to its last row and column as a CSV file: one line per row, ended
    /// with CR LF, fields quoted when they hold the separator, a quote, a line break or spaces at
    /// either end. Numbers are written in the culture (up to 15 significant digits, as Excel shows
    /// them), dates as yyyy-mm-dd with the time when there is one, logical values as TRUE and FALSE,
    /// formulas as their last calculated values (recalculate first). Number formats are not applied.
    /// </summary>
    /// <param name="output">The stream. It is not closed.</param>
    /// <param name="options">How to write it; null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    /// <returns>A task that completes when the file is written.</returns>
    public async Task ExportCsvAsync(Stream output, CsvOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(output);
        CsvOptions used = options ?? new CsvOptions();
        CultureInfo culture = used.Culture ?? Workbook.Culture;
        string delimiter = (used.Delimiter ?? ListSeparator(culture)).ToString();
        Encoding encoding = used.Encoding ?? new UTF8Encoding(true);
        await using StreamWriter writer = new(output, encoding, 65536, true);
        int columnCount = ColumnCount;
        StringBuilder line = new();

        for (int row = 0; row < RowCount; row++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            line.Clear();

            for (int column = 0; column < columnCount; column++)
            {
                if (column > 0)
                {
                    line.Append(delimiter);
                }

                line.Append(CsvField(this[row, column].Value, culture, delimiter, used.EscapeFormulas));
            }

            line.Append("\r\n");
            await writer.WriteAsync(line, cancellationToken);
        }

        await writer.FlushAsync(cancellationToken);
    }

    /// <summary>Excel's separator for the culture: a semicolon where the decimal separator is a comma.</summary>
    private static char ListSeparator(CultureInfo culture)
    {
        string separator = culture.TextInfo.ListSeparator;

        if (separator.Length == 1 && separator[0] != culture.NumberFormat.NumberDecimalSeparator[0])
        {
            return separator[0];
        }

        if (culture.NumberFormat.NumberDecimalSeparator == ",")
        {
            return ';';
        }

        return ',';
    }

    /// <summary>The separator the first line uses most, outside quotes: comma, semicolon, tab or bar; the culture's when it has none.</summary>
    private static char FindDelimiter(ReadOnlySpan<char> start, CultureInfo culture)
    {
        ReadOnlySpan<char> candidates = [',', ';', '\t', '|'];
        Span<int> counts = stackalloc int[candidates.Length];
        bool quoted = false;

        foreach (char character in start)
        {
            if (character == '"')
            {
                quoted = !quoted;
            }
            else if (quoted == false && (character == '\n' || character == '\r'))
            {
                break;
            }
            else if (quoted == false && candidates.IndexOf(character) is int index and >= 0)
            {
                counts[index]++;
            }
        }

        int best = -1;

        for (int index = 0; index < candidates.Length; index++)
        {
            if (counts[index] > 0 && (best < 0 || counts[index] > counts[best]))
            {
                best = index;
            }
        }

        if (best < 0)
        {
            return ListSeparator(culture);
        }

        return candidates[best];
    }

    private Result WriteCsvRow(List<string> fields, int row, CsvOptions options, CultureInfo culture, ref long cells)
    {
        if (fields.Count == 1 && fields[0].Length == 0)
        {
            return Result.Success();
        }

        if (row >= CellAddress.MaxRows)
        {
            return Result.Invalid($"The file has more rows than fit below {options.Start} on a sheet ({CellAddress.MaxRows:N0}).");
        }

        if (options.Start.Column + fields.Count > CellAddress.MaxColumns)
        {
            return Result.Invalid($"Row {row + 1} has {fields.Count:N0} fields, more than fit to the right of {options.Start} on a sheet ({CellAddress.MaxColumns:N0} columns).");
        }

        foreach (string field in fields)
        {
            if (field.Length > CellValue.MaxTextLength)
            {
                return Result.Invalid($"A field in row {row + 1} holds {field.Length:N0} characters; a cell holds at most {CellValue.MaxTextLength:N0}.");
            }
        }

        cells += fields.Count;

        if (cells > Workbook.Limits.MaxCells)
        {
            return Result.Invalid($"The file has more than {Workbook.Limits.MaxCells:N0} fields, the limit set in KalkylLimits.MaxCells.");
        }

        for (int index = 0; index < fields.Count; index++)
        {
            string text = fields[index];

            if (text.Length == 0)
            {
                continue;
            }

            if (options.DetectTypes == true)
            {
                this[row, options.Start.Column + index] = CsvCell(text, culture);
            }
            else
            {
                this[row, options.Start.Column + index] = text;
            }
        }

        return Result.Success();
    }

    /// <summary>A field as a value: a number, percentage, date or logical value when it is one without losing anything, otherwise the text.</summary>
    private static Cell CsvCell(string text, CultureInfo culture)
    {
        string trimmed = text.Trim();

        if (trimmed.Length == 0 || trimmed[0] == '=')
        {
            return Cell.Of(text);
        }

        if (string.Equals(trimmed, "TRUE", StringComparison.OrdinalIgnoreCase) == true)
        {
            return Cell.Of(true);
        }

        if (string.Equals(trimmed, "FALSE", StringComparison.OrdinalIgnoreCase) == true)
        {
            return Cell.Of(false);
        }

        bool percent = trimmed.EndsWith('%');
        string number = trimmed;

        if (percent == true)
        {
            number = trimmed[..^1].TrimEnd();
        }

        if (KeepsItsDigits(number) == true && double.TryParse(number, NumberStyles.Float, culture, out double value) == true && double.IsFinite(value) == true)
        {
            if (percent == false)
            {
                return Cell.Of(value);
            }

            string format = "0%";

            if (number.Contains(culture.NumberFormat.NumberDecimalSeparator, StringComparison.Ordinal) == true)
            {
                format = "0.00%";
            }

            return Cell.Of(value / 100).NumberFormat(format);
        }

        if (percent == false && (DateTime.TryParseExact(trimmed, IsoDateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTime date) == true || DateTime.TryParseExact(trimmed, culture.DateTimeFormat.ShortDatePattern, culture, DateTimeStyles.None, out date) == true))
        {
            return Cell.Of(date);
        }

        return Cell.Of(text);
    }

    /// <summary>False for text a number would lose something of: a leading zero before a digit, or more than 15 digits.</summary>
    private static bool KeepsItsDigits(string number)
    {
        string digits = number.TrimStart('-', '+');

        if (digits.Length > 1 && digits[0] == '0' && char.IsAsciiDigit(digits[1]) == true)
        {
            return false;
        }

        int count = 0;

        foreach (char character in digits)
        {
            if (char.IsAsciiDigit(character) == true)
            {
                count++;
            }
            else if (character is 'e' or 'E')
            {
                break;
            }
        }

        return count <= 15;
    }

    /// <summary>A value as a CSV field, quoted when it has to be.</summary>
    private static string CsvField(CellValue value, CultureInfo culture, string delimiter, bool escapeFormulas)
    {
        string text;

        if (value.TryGetDate(out DateTime date) == true)
        {
            text = date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

            if (date.TimeOfDay != TimeSpan.Zero)
            {
                text = date.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture);
            }
        }
        else if (value.TryGetNumber(out double number) == true)
        {
            text = number.ToString("G15", culture);
        }
        else if (value.TryGetBool(out bool logical) == true)
        {
            text = "FALSE";

            if (logical == true)
            {
                text = "TRUE";
            }
        }
        else
        {
            text = value.ToString();

            if (escapeFormulas == true && text.Length > 0 && text[0] is '=' or '+' or '-' or '@' or '\t' or '\r')
            {
                text = "'" + text;
            }
        }

        bool quote = text.Contains(delimiter, StringComparison.Ordinal) || text.Contains('"') || text.Contains('\n') || text.Contains('\r') || (text.Length > 0 && (char.IsWhiteSpace(text[0]) == true || char.IsWhiteSpace(text[^1]) == true));

        if (quote == false)
        {
            return text;
        }

        return "\"" + text.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"";
    }
}
