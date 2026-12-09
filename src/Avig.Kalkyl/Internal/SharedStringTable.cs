using System.Globalization;
using System.Xml;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The shared strings (xl/sharedStrings.xml) a new file gets, as Excel writes text: each text once,
/// and the cells point to it. The table lives in memory until the file is finished, so it stops
/// taking text past <see cref="MaxStrings"/> texts or <see cref="MaxCharacters"/> characters; the
/// cells after that hold their text themselves, which Excel reads the same.
/// </summary>
internal sealed class SharedStringTable
{
    /// <summary>The most texts the table takes.</summary>
    public const int MaxStrings = 1_000_000;

    /// <summary>The most characters the table takes, about 100 MB of memory.</summary>
    public const long MaxCharacters = 50_000_000;

    private readonly int maxStrings;
    private readonly long maxCharacters;
    private readonly Dictionary<string, int> indexes = new(StringComparer.Ordinal);
    private readonly List<string> strings = [];
    private long characters;

    /// <summary>A table with the limits; smaller ones are for tests.</summary>
    public SharedStringTable(int maxStrings = MaxStrings, long maxCharacters = MaxCharacters)
    {
        this.maxStrings = maxStrings;
        this.maxCharacters = maxCharacters;
    }

    /// <summary>How many cells point into the table.</summary>
    public int References { get; private set; }

    /// <summary>Whether the table holds any text, and so is written.</summary>
    public bool HasStrings => strings.Count > 0;

    /// <summary>The index of a text, added when it is new; false when the table is full and the cell holds the text itself.</summary>
    public bool TryAdd(string text, out int index)
    {
        if (indexes.TryGetValue(text, out index) == true)
        {
            References++;

            return true;
        }

        if (strings.Count >= maxStrings || characters + text.Length > maxCharacters)
        {
            return false;
        }

        index = strings.Count;
        strings.Add(text);
        indexes[text] = index;
        characters += text.Length;
        References++;

        return true;
    }

    /// <summary>Writes the part: an &lt;si&gt; with one &lt;t&gt; for each text, in the order of the indexes.</summary>
    public async Task WriteAsync(XmlWriter xml)
    {
        await xml.WriteStartDocumentAsync(true);
        await xml.WriteStartElementAsync(null, "sst", Ooxml.SpreadsheetNamespace);
        await xml.WriteAttributeStringAsync(null, "count", null, References.ToString(CultureInfo.InvariantCulture));
        await xml.WriteAttributeStringAsync(null, "uniqueCount", null, strings.Count.ToString(CultureInfo.InvariantCulture));

        foreach (string text in strings)
        {
            await xml.WriteStartElementAsync(null, "si", null);
            await xml.WriteStartElementAsync(null, "t", null);

            // As for inline text: without xml:space readers, and Excel, trim the text.
            await xml.WriteAttributeStringAsync("xml", "space", null, "preserve");
            await xml.WriteStringAsync(CellText.Encode(text));
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
        await xml.WriteEndDocumentAsync();
    }
}
