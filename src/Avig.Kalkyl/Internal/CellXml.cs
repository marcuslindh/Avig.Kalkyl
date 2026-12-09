using System.Globalization;
using System.Text;
using System.Xml;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>What is needed to interpret the cells of a sheet.</summary>
internal sealed class CellContext
{
    public CellContext(IReadOnlyList<string> sharedStrings, StyleTable styles, bool uses1904, string sheetName)
    {
        SharedStrings = sharedStrings;
        Styles = styles;
        Uses1904 = uses1904;
        SheetName = sheetName;
    }

    public IReadOnlyList<string> SharedStrings { get; }

    /// <summary>The shared strings with formatting, by index; empty when the file has none.</summary>
    public IReadOnlyDictionary<int, RichText> RichStrings { get; init; } = new Dictionary<int, RichText>();

    public StyleTable Styles { get; }

    public bool Uses1904 { get; }

    public string SheetName { get; }

    /// <summary>Shared formulas seen so far in the sheet: shared index to (formula, row, column) of the first cell.</summary>
    public Dictionary<string, (string Formula, int Row, int Column)> SharedFormulas { get; } = new(StringComparer.Ordinal);

    /// <summary>The tokens of each shared formula, made when the first cell that shares it is read.</summary>
    public Dictionary<string, Result<List<Token>>> SharedTokens { get; } = new(StringComparer.Ordinal);

    /// <summary>The cm values (1-based indexes into metadata.xml's cellMetadata) that mark a dynamic array.</summary>
    public IReadOnlySet<int> DynamicArrayMetadata { get; init; } = new HashSet<int>();

    /// <summary>The pictures the file placed in cells, by vm value.</summary>
    public IReadOnlyDictionary<int, Picture> Pictures { get; init; } = new Dictionary<int, Picture>();

    /// <summary>The dynamic array formulas seen in the sheet: the cell and the range of its ref.</summary>
    public List<(int Row, int Column, string Range)> DynamicArrays { get; } = [];
}

/// <summary>
/// A parsed cell, and whether it was part of a shared formula. <see cref="ArrayRange"/> is the
/// ref of an array formula (&lt;f t="array" ref="A1:A5"&gt;), <see cref="CellMetadata"/> its cm
/// attribute, which points into metadata.xml and marks a dynamic array.
/// </summary>
internal readonly record struct ParsedCell(int Column, Cell Cell, int StyleIndex, bool SharedFormula)
{
    public string? ArrayRange { get; init; }

    public int CellMetadata { get; init; }
}

/// <summary>
/// How a formula cell is written: <see cref="IsDefinedName"/> tells defined names from function
/// names (for the prefixes, see <see cref="FormulaFile"/>); with <see cref="ArrayRange"/> and a
/// <see cref="CellMetadata"/> index the formula is a dynamic array spilling into that range.
/// </summary>
internal readonly record struct FormulaOptions(Func<string, bool>? IsDefinedName, string? ArrayRange, int CellMetadata);

/// <summary>Writes and parses &lt;c&gt; elements. Shared by the streaming mode and the document model.</summary>
internal static class CellXml
{
    /// <summary>The number format a date without a format of its own gets; empty for anything but a date.</summary>
    public static string DefaultFormat(CellValue value)
    {
        if (value.TryGetDate(out DateTime date) == false)
        {
            return string.Empty;
        }

        // A time without a date is stored on day zero. With a date in the format Excel shows it
        // as 1900-01-00, and some readers (Sylvan) refuse a date before day 1.
        if (date.Date == new DateTime(1899, 12, 31, 0, 0, 0, DateTimeKind.Unspecified))
        {
            return NumberFormats.TimeFormat;
        }

        if (date.TimeOfDay != TimeSpan.Zero)
        {
            return NumberFormats.DateTimeFormat;
        }

        return NumberFormats.DateFormat;
    }

    /// <summary>
    /// The error codes newer than Excel 2007 (#SPILL!, #CALC! …). Excel stores them as #VALUE!
    /// with a rich value that says which; written as themselves they are not read back.
    /// </summary>
    private static readonly HashSet<string> NewerErrors = new(StringComparer.Ordinal) { "#SPILL!", "#CALC!", "#FIELD!", "#BLOCKED!", "#CONNECT!", "#BUSY!", "#UNKNOWN!" };

    public static async Task WriteCellAsync(XmlWriter xml, Cell cell, string reference, int styleIndex, bool uses1904, FormulaOptions options = default, (string Name, double Size) baseFont = default, SharedStringTable? strings = null, CellPictureTable? pictures = null)
    {
        CellValue value = cell.Value;
        await xml.WriteStartElementAsync(null, "c", null);
        await xml.WriteAttributeStringAsync(null, "r", null, reference);

        if (styleIndex != 0)
        {
            await xml.WriteAttributeStringAsync(null, "s", null, styleIndex.ToString(CultureInfo.InvariantCulture));
        }

        // A picture in the cell: an error value (#VALUE!, as Excel stores it) pointing to its rich value.
        if (cell.Picture is Picture picture && cell.Formula is null)
        {
            if (pictures is null)
            {
                throw new InvalidOperationException($"Cell {reference} has a picture placed in it, which cannot be added to this file: its metadata part has more than dynamic arrays and pictures in cells (data types or other rich values from Excel). Add the picture with AddPicture instead.");
            }

            await xml.WriteAttributeStringAsync(null, "t", null, "e");
            await xml.WriteAttributeStringAsync(null, "vm", null, pictures.Add(picture).ToString(CultureInfo.InvariantCulture));
            await xml.WriteElementStringAsync(null, "v", null, "#VALUE!");
            await xml.WriteEndElementAsync();

            return;
        }

        if (cell.Formula is not null)
        {
            if (value.Kind == CellKind.Text)
            {
                await xml.WriteAttributeStringAsync(null, "t", null, "str");
            }
            else
            {
                await WriteTypeAttributeAsync(xml, value.Kind);
            }

            string text = CellText.Encode(FormulaFile.ToFile(cell.Formula, options.IsDefinedName));

            if (options.ArrayRange is not null && options.CellMetadata > 0)
            {
                await xml.WriteAttributeStringAsync(null, "cm", null, options.CellMetadata.ToString(CultureInfo.InvariantCulture));
                await xml.WriteStartElementAsync(null, "f", null);
                await xml.WriteAttributeStringAsync(null, "t", null, "array");
                await xml.WriteAttributeStringAsync(null, "ref", null, options.ArrayRange);
                await xml.WriteStringAsync(text);
                await xml.WriteEndElementAsync();
            }
            else
            {
                await xml.WriteElementStringAsync(null, "f", null, text);
            }

            if (value.Kind == CellKind.Text)
            {
                // As for inline text: without xml:space other readers, and Excel, trim the
                // cached result, so "Age " from PROPER(L7) came back as "Age".
                await xml.WriteStartElementAsync(null, "v", null);
                await xml.WriteAttributeStringAsync("xml", "space", null, "preserve");
                await xml.WriteStringAsync(StoredValue(value, uses1904));
                await xml.WriteEndElementAsync();
            }
            else if (value.IsEmpty == false)
            {
                await xml.WriteElementStringAsync(null, "v", null, StoredValue(value, uses1904));
            }

            await xml.WriteEndElementAsync();

            return;
        }

        switch (value.Kind)
        {
            case CellKind.Text when cell.RichText is not null:
                await xml.WriteAttributeStringAsync(null, "t", null, "inlineStr");
                await xml.WriteStartElementAsync(null, "is", null);
                await RichTextXml.WriteRunsAsync(xml, cell.RichText, cell.Style, baseFont);
                await xml.WriteEndElementAsync();

                break;

            case CellKind.Text when strings is not null && value.TryGetText(out string? shared) == true && strings.TryAdd(shared, out int sharedIndex) == true:
                await xml.WriteAttributeStringAsync(null, "t", null, "s");
                await xml.WriteElementStringAsync(null, "v", null, sharedIndex.ToString(CultureInfo.InvariantCulture));

                break;

            case CellKind.Text:
                value.TryGetText(out string? text);
                await xml.WriteAttributeStringAsync(null, "t", null, "inlineStr");
                await xml.WriteStartElementAsync(null, "is", null);
                await xml.WriteStartElementAsync(null, "t", null);
                await xml.WriteAttributeStringAsync("xml", "space", null, "preserve");
                await xml.WriteStringAsync(CellText.Encode(text!));
                await xml.WriteEndElementAsync();
                await xml.WriteEndElementAsync();

                break;

            case CellKind.Empty:
                break;

            default:
                await WriteTypeAttributeAsync(xml, value.Kind);
                await xml.WriteElementStringAsync(null, "v", null, StoredValue(value, uses1904));

                break;
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>
    /// The 0-based index of the &lt;row&gt; the reader is on: its r attribute, or the row after
    /// the previous one when it has none. A row after the last one a sheet can have is damage.
    /// </summary>
    public static int RowIndex(XmlReader reader, int previousRow, CellContext context)
    {
        int rowIndex = previousRow + 1;

        if (int.TryParse(reader.GetAttribute("r"), NumberStyles.None, CultureInfo.InvariantCulture, out int rowNumber) == true && rowNumber > 0)
        {
            rowIndex = rowNumber - 1;
        }

        if (rowIndex >= CellAddress.MaxRows)
        {
            throw new InvalidDataException($"The file is damaged: the sheet '{context.SheetName}' has a row after row {CellAddress.MaxRows}, the last one a sheet can have.");
        }

        return rowIndex;
    }

    /// <summary>
    /// Parses the &lt;c&gt; the reader is on. Afterwards the reader is on the node after the
    /// element. Broken XML inside the cell is reported as <see cref="InvalidDataException"/>,
    /// like broken XML between cells: reading an element's content parses as much as moving on does.
    /// </summary>
    public static async Task<ParsedCell> ReadCellAsync(XmlReader reader, int rowIndex, int previousColumn, CellContext context)
    {
        try
        {
            return await ReadCellContentAsync(reader, rowIndex, previousColumn, context);
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException($"The file is damaged: the sheet '{context.SheetName}' has broken XML at line {exception.LineNumber}: {exception.Message}", exception);
        }
    }

    /// <summary>The 0-based column of a cell: its r attribute, or the column after the previous cell's.</summary>
    private static int ColumnOf(string? reference, int previousColumn, int rowIndex, CellContext context)
    {
        int column = previousColumn + 1;

        if (reference is not null)
        {
            int letters = 0;

            while (letters < reference.Length && char.IsAsciiLetter(reference[letters]) == true)
            {
                letters++;
            }

            if (CellAddress.TryParseColumn(reference.AsSpan(0, letters), out int parsed) == true)
            {
                column = parsed;
            }
        }

        if (column >= CellAddress.MaxColumns)
        {
            throw Damaged(context, rowIndex, CellAddress.MaxColumns - 1, "the row has more cells than a sheet has columns");
        }

        return column;
    }

    private static async Task<ParsedCell> ReadCellContentAsync(XmlReader reader, int rowIndex, int previousColumn, CellContext context)
    {
        int column = ColumnOf(reader.GetAttribute("r"), previousColumn, rowIndex, context);
        string? type = reader.GetAttribute("t");
        int.TryParse(reader.GetAttribute("s"), NumberStyles.None, CultureInfo.InvariantCulture, out int styleIndex);
        int.TryParse(reader.GetAttribute("cm"), NumberStyles.None, CultureInfo.InvariantCulture, out int cellMetadata);
        string? arrayRange = null;
        string? stored = null;
        string? formula = null;
        string? inline = null;
        RichText? inlineRich = null;
        bool shared = false;
        SharedOrigin? origin = null;

        if (reader.IsEmptyElement == false)
        {
            int depth = reader.Depth;
            await ReadAsync(reader, context);

            while (XmlParts.IsEnd(reader, depth) == false)
            {
                if (XmlParts.IsElement(reader, "v") == true)
                {
                    stored = await reader.ReadElementContentAsStringAsync();

                    continue;
                }

                if (XmlParts.IsElement(reader, "f") == true)
                {
                    string? formulaType = reader.GetAttribute("t");
                    string? sharedIndex = reader.GetAttribute("si");

                    if (string.Equals(formulaType, "array", StringComparison.Ordinal) == true)
                    {
                        arrayRange = reader.GetAttribute("ref");
                    }

                    string text = CellText.Decode(await reader.ReadElementContentAsStringAsync());
                    shared = string.Equals(formulaType, "shared", StringComparison.Ordinal);
                    TryResolveFormula(text, shared, sharedIndex, rowIndex, column, context, out formula, out origin);

                    continue;
                }

                if (XmlParts.IsElement(reader, "is") == true)
                {
                    (inline, inlineRich) = await RichTextXml.ReadAsync(reader);
                }

                if (await ReadAsync(reader, context) == false)
                {
                    break;
                }
            }
        }

        await ReadAsync(reader, context);

        return Build(type, styleIndex, cellMetadata, stored, inline, formula, arrayRange, shared, origin, rowIndex, column, context, inlineRich);
    }

    /// <summary>
    /// Parses a cell's XML as the sheet's copier wrote it, without an XmlReader, when it has the
    /// shape nearly every cell has: &lt;c&gt; with attributes, and at most an &lt;f&gt; and a
    /// &lt;v&gt; holding text. Anything else (inline text, other elements, a prefix, a character
    /// reference, a carriage return) gives false, and the cell is read with an XmlReader, which
    /// gives the same result. Creating a reader for each cell took half the time of opening a
    /// sheet of 478 000 formulas.
    /// </summary>
    public static bool TryParseSimple(string raw, int rowIndex, int previousColumn, CellContext context, out ParsedCell parsed)
    {
        parsed = default;
        int position = 0;
        string? reference = null;
        string? type = null;
        string? styleText = null;
        string? metadataText = null;

        if (raw.StartsWith("<c", StringComparison.Ordinal) == false || raw.Length < 3 || (raw[2] != ' ' && raw[2] != '>' && raw[2] != '/'))
        {
            return false;
        }

        position = 2;

        if (TryReadAttributes(raw, ref position, out List<(string Name, string Value)>? attributes, out bool empty) == false)
        {
            return false;
        }

        foreach ((string name, string value) in attributes)
        {
            switch (name)
            {
                case "r":
                    reference = value;

                    break;

                case "t":
                    type = value;

                    break;

                case "s":
                    styleText = value;

                    break;

                case "cm":
                    metadataText = value;

                    break;
            }
        }

        string? stored = null;
        string? formulaText = null;
        string? formulaType = null;
        string? sharedIndex = null;
        string? arrayRange = null;

        while (empty == false)
        {
            if (string.CompareOrdinal(raw, position, "</c>", 0, 4) == 0)
            {
                position += 4;

                break;
            }

            if (position >= raw.Length || raw[position] != '<')
            {
                return false;
            }

            int nameStart = position + 1;
            int nameEnd = nameStart;

            while (nameEnd < raw.Length && char.IsAsciiLetter(raw[nameEnd]) == true)
            {
                nameEnd++;
            }

            string child = raw[nameStart..nameEnd];

            if ((child != "f" && child != "v") || (child == "f" && formulaText is not null) || (child == "v" && stored is not null))
            {
                return false;
            }

            position = nameEnd;

            if (TryReadAttributes(raw, ref position, out List<(string Name, string Value)>? childAttributes, out bool childEmpty) == false)
            {
                return false;
            }

            string content = string.Empty;

            if (childEmpty == false)
            {
                int end = raw.IndexOf('<', position);

                if (end < 0 || TryDecode(raw.AsSpan(position, end - position), out content) == false)
                {
                    return false;
                }

                string close = "</" + child + ">";

                if (string.CompareOrdinal(raw, end, close, 0, close.Length) != 0)
                {
                    return false;
                }

                position = end + close.Length;
            }

            if (child == "v")
            {
                if (childAttributes.Count > 0)
                {
                    return false;
                }

                stored = content;

                continue;
            }

            formulaText = content;

            foreach ((string name, string value) in childAttributes)
            {
                switch (name)
                {
                    case "t":
                        formulaType = value;

                        break;

                    case "si":
                        sharedIndex = value;

                        break;

                    case "ref":
                        arrayRange = value;

                        break;
                }
            }
        }

        if (position != raw.Length)
        {
            return false;
        }

        int column = ColumnOf(reference, previousColumn, rowIndex, context);
        int.TryParse(styleText, NumberStyles.None, CultureInfo.InvariantCulture, out int styleIndex);
        int.TryParse(metadataText, NumberStyles.None, CultureInfo.InvariantCulture, out int cellMetadata);
        string? formula = null;
        bool shared = false;
        SharedOrigin? origin = null;

        if (string.Equals(formulaType, "array", StringComparison.Ordinal) == false)
        {
            arrayRange = null;
        }

        if (formulaText is not null)
        {
            shared = string.Equals(formulaType, "shared", StringComparison.Ordinal);
            TryResolveFormula(CellText.Decode(formulaText), shared, sharedIndex, rowIndex, column, context, out formula, out origin);
        }

        parsed = Build(type, styleIndex, cellMetadata, stored, null, formula, arrayRange, shared, origin, rowIndex, column, context);

        return true;
    }

    /// <summary>
    /// The attributes of an element whose name has been read, up to and past its &gt; or /&gt;;
    /// xmlns declarations are left out. False for anything the copier would not write.
    /// </summary>
    private static bool TryReadAttributes(string raw, ref int position, out List<(string Name, string Value)> attributes, out bool empty)
    {
        attributes = [];
        empty = false;

        while (position < raw.Length)
        {
            char next = raw[position];

            if (next == ' ')
            {
                position++;

                continue;
            }

            if (next == '>')
            {
                position++;

                return true;
            }

            if (next == '/')
            {
                if (position + 1 >= raw.Length || raw[position + 1] != '>')
                {
                    return false;
                }

                position += 2;
                empty = true;

                return true;
            }

            int equals = raw.IndexOf("=\"", position, StringComparison.Ordinal);

            if (equals < 0)
            {
                return false;
            }

            string name = raw[position..equals];
            int valueEnd = raw.IndexOf('"', equals + 2);

            if (valueEnd < 0 || name.Length == 0 || name.AsSpan().ContainsAny(' ', '<', '>') == true)
            {
                return false;
            }

            if (TryDecode(raw.AsSpan(equals + 2, valueEnd - equals - 2), out string value) == false)
            {
                return false;
            }

            if (name != "xmlns" && name.StartsWith("xmlns:", StringComparison.Ordinal) == false)
            {
                if (name.Contains(':') == true)
                {
                    return false;
                }

                attributes.Add((name, value));
            }

            position = valueEnd + 1;
        }

        return false;
    }

    /// <summary>Text with the five entities the copier writes decoded. False for a character reference or a carriage return, which an XmlReader would treat its own way.</summary>
    private static bool TryDecode(ReadOnlySpan<char> text, out string decoded)
    {
        decoded = string.Empty;

        if (text.Contains('\r') == true || text.Contains('<') == true)
        {
            return false;
        }

        if (text.Contains('&') == false)
        {
            decoded = text.ToString();

            return true;
        }

        StringBuilder builder = new(text.Length);
        int index = 0;

        while (index < text.Length)
        {
            if (text[index] != '&')
            {
                builder.Append(text[index]);
                index++;

                continue;
            }

            ReadOnlySpan<char> rest = text[index..];

            if (rest.StartsWith("&amp;") == true)
            {
                builder.Append('&');
                index += 5;
            }
            else if (rest.StartsWith("&lt;") == true)
            {
                builder.Append('<');
                index += 4;
            }
            else if (rest.StartsWith("&gt;") == true)
            {
                builder.Append('>');
                index += 4;
            }
            else if (rest.StartsWith("&quot;") == true)
            {
                builder.Append('"');
                index += 6;
            }
            else if (rest.StartsWith("&apos;") == true)
            {
                builder.Append('\'');
                index += 6;
            }
            else
            {
                return false;
            }
        }

        decoded = builder.ToString();

        return true;
    }

    /// <summary>The parsed cell from what its XML held.</summary>
    private static ParsedCell Build(string? type, int styleIndex, int cellMetadata, string? stored, string? inline, string? formula, string? arrayRange, bool shared, SharedOrigin? origin, int rowIndex, int column, CellContext context, RichText? inlineRich = null)
    {
        CellValue value = ToValue(type, stored, inline, styleIndex, rowIndex, column, context);

        // Text with formatting: the runs of an inline string, or of the shared string it points to.
        RichText? rich = inlineRich;

        if (type == "s" && context.RichStrings.Count > 0 && int.TryParse(stored, NumberStyles.None, CultureInfo.InvariantCulture, out int index) == true)
        {
            context.RichStrings.TryGetValue(index, out rich);
        }

        if (formula is null && rich is not null)
        {
            return new ParsedCell(column, Cell.CreateRich(rich, context.Styles.StyleAt(styleIndex)), styleIndex, shared) { CellMetadata = cellMetadata };
        }

        bool dynamic = formula is not null && arrayRange is not null && context.DynamicArrayMetadata.Contains(cellMetadata) == true;

        if (dynamic == true)
        {
            context.DynamicArrays.Add((rowIndex, column, arrayRange!));
        }

        return new ParsedCell(column, Cell.Create(value, formula, context.Styles.StyleAt(styleIndex), dynamic, origin), styleIndex, shared) { ArrayRange = arrayRange, CellMetadata = cellMetadata };
    }

    public static async Task<bool> ReadAsync(XmlReader reader, CellContext context)
    {
        try
        {
            return await reader.ReadAsync();
        }
        catch (XmlException exception)
        {
            throw new InvalidDataException($"The file is damaged: the sheet '{context.SheetName}' has broken XML at line {exception.LineNumber}: {exception.Message}", exception);
        }
    }

    /// <summary>
    /// The formula text for a cell. A shared formula is stored once, in its first cell; the other
    /// cells only carry the shared index, and their text is the first cell's formula moved by the
    /// distance between the two cells.
    /// </summary>
    private static bool TryResolveFormula(string text, bool shared, string? sharedIndex, int rowIndex, int column, CellContext context, out string? formula, out SharedOrigin? origin)
    {
        formula = null;
        origin = null;

        if (shared == false || sharedIndex is null)
        {
            if (text.Length > 0)
            {
                formula = text;
            }

            return formula is not null;
        }

        if (text.Length > 0)
        {
            context.SharedFormulas[sharedIndex] = (text, rowIndex, column);
            context.SharedTokens.Remove(sharedIndex);
            formula = text;

            return true;
        }

        if (context.SharedFormulas.TryGetValue(sharedIndex, out (string Formula, int Row, int Column) master) == false)
        {
            return false;
        }

        if (context.SharedTokens.TryGetValue(sharedIndex, out Result<List<Token>>? tokenized) == false)
        {
            tokenized = FormulaLexer.Tokenize(master.Formula);
            context.SharedTokens[sharedIndex] = tokenized;
        }

        if (tokenized.IsSuccess(out List<Token>? tokens) == false)
        {
            return false;
        }

        formula = FormulaShifter.Shift(master.Formula, tokens, rowIndex - master.Row, column - master.Column);
        origin = new SharedOrigin(master.Formula, rowIndex - master.Row, column - master.Column);

        return true;
    }

    private static CellValue ToValue(string? type, string? stored, string? inline, int styleIndex, int rowIndex, int column, CellContext context)
    {
        switch (type)
        {
            case "s":
                if (int.TryParse(stored, NumberStyles.None, CultureInfo.InvariantCulture, out int index) == false || index >= context.SharedStrings.Count)
                {
                    throw Damaged(context, rowIndex, column, $"it points to shared text {stored}, which does not exist");
                }

                return Text(context.SharedStrings[index], rowIndex, column, context);

            case "inlineStr":
                return Text(inline ?? string.Empty, rowIndex, column, context);

            case "str":
                return Text(CellText.Decode(stored ?? string.Empty), rowIndex, column, context);

            case "b":
                return CellValue.Bool(stored is "1" or "true");

            case "e":
                return ToError(stored);

            case "d":
                if (DateTime.TryParse(stored, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime isoDate) == true)
                {
                    return CellValue.Date(isoDate);
                }

                throw Damaged(context, rowIndex, column, $"'{stored}' is not a date");

            default:
                if (string.IsNullOrEmpty(stored) == true)
                {
                    return CellValue.Empty;
                }

                // TryParse accepts NaN and Infinity, and gives infinity for 1e309; Excel has neither.
                if (double.TryParse(stored, NumberStyles.Float, CultureInfo.InvariantCulture, out double number) == false || double.IsFinite(number) == false)
                {
                    throw Damaged(context, rowIndex, column, $"'{stored}' is not a number");
                }

                if (context.Styles.IsDate(styleIndex) == true && ExcelDate.TryFromSerial(number, context.Uses1904, out DateTime date) == true)
                {
                    return CellValue.Date(date);
                }

                return CellValue.Number(number);
        }
    }

    /// <summary>
    /// Text from the file, which a cell can only hold up to 32 767 characters of. Longer text is
    /// damage, reported as such; CellValue.Text would throw ArgumentOutOfRangeException, which is
    /// not what a damaged file may give.
    /// </summary>
    private static CellValue Text(string text, int rowIndex, int column, CellContext context)
    {
        if (text.Length > CellValue.MaxTextLength)
        {
            throw Damaged(context, rowIndex, column, $"its text is {text.Length:N0} characters long, and a cell holds at most {CellValue.MaxTextLength:N0}");
        }

        return CellValue.Text(text);
    }

    private static CellValue ToError(string? stored)
    {
        try
        {
            return CellValue.Error(stored ?? "#N/A");
        }
        catch (ArgumentException)
        {
            // An error value from a newer Excel version that the package does not know.
            return CellValue.Error("#N/A");
        }
    }

    private static InvalidDataException Damaged(CellContext context, int rowIndex, int column, string problem)
    {
        CellAddress address = new(Math.Min(rowIndex, CellAddress.MaxRows - 1), column);

        return new InvalidDataException($"The file is damaged: cell {address} (row {rowIndex}, column {column}) in sheet '{context.SheetName}' cannot be read, because {problem}.");
    }

    private static async Task WriteTypeAttributeAsync(XmlWriter xml, CellKind kind)
    {
        if (kind == CellKind.Bool)
        {
            await xml.WriteAttributeStringAsync(null, "t", null, "b");
        }
        else if (kind == CellKind.Error)
        {
            await xml.WriteAttributeStringAsync(null, "t", null, "e");
        }
    }

    private static string StoredValue(CellValue value, bool uses1904)
    {
        switch (value.Kind)
        {
            case CellKind.Number:
                value.TryGetNumber(out double number);

                return number.ToString("R", CultureInfo.InvariantCulture);

            case CellKind.Date:
                value.TryGetDate(out DateTime date);

                return ExcelDate.ToSerial(date, uses1904).ToString("R", CultureInfo.InvariantCulture);

            case CellKind.Bool:
                value.TryGetBool(out bool flag);

                if (flag == true)
                {
                    return "1";
                }

                return "0";

            case CellKind.Text:
                value.TryGetText(out string? text);

                return CellText.Encode(text!);

            case CellKind.Error:
                value.TryGetError(out string? code);

                if (NewerErrors.Contains(code!) == true)
                {
                    return "#VALUE!";
                }

                return code!;

            default:
                return string.Empty;
        }
    }
}
