using System.Globalization;
using System.Text;
using System.Xml;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// The runs of formatted text (&lt;r&gt; with &lt;rPr&gt; and &lt;t&gt;) in an &lt;is&gt; or an &lt;si&gt;.
/// A run with formatting is written as Excel writes it: the whole font, the cell's own merged with
/// the run's, since Excel takes what &lt;rPr&gt; leaves out from the default font and not from the cell.
/// A run without formatting has no &lt;rPr&gt; and shows in the cell's font.
/// </summary>
internal static class RichTextXml
{
    /// <summary>Writes the runs inside an &lt;is&gt; or &lt;si&gt; the caller has started.</summary>
    public static async Task WriteRunsAsync(XmlWriter xml, RichText text, Style cell, (string Name, double Size) baseFont)
    {
        foreach (RichTextRun run in text.Runs)
        {
            await xml.WriteStartElementAsync(null, "r", null);

            if (run.KeepsSource == true)
            {
                await xml.WriteRawAsync(run.Source!.Value.Xml);
            }
            else if (run.HasFormat == true)
            {
                await WritePropertiesAsync(xml, run, cell, baseFont);
            }

            await xml.WriteStartElementAsync(null, "t", null);
            await xml.WriteAttributeStringAsync("xml", "space", null, "preserve");
            await xml.WriteStringAsync(CellText.Encode(run.Text));
            await xml.WriteEndElementAsync();
            await xml.WriteEndElementAsync();
        }
    }

    private static async Task WritePropertiesAsync(XmlWriter xml, RichTextRun run, Style cell, (string Name, double Size) baseFont)
    {
        await xml.WriteStartElementAsync(null, "rPr", null);

        if (run.Bold == true || cell.Bold == true)
        {
            await xml.WriteElementStringAsync(null, "b", null, string.Empty);
        }

        if (run.Italic == true || cell.Italic == true)
        {
            await xml.WriteElementStringAsync(null, "i", null, string.Empty);
        }

        if (run.Strikethrough == true)
        {
            await xml.WriteElementStringAsync(null, "strike", null, string.Empty);
        }

        if (run.Underline == true || cell.Underline == true)
        {
            await xml.WriteElementStringAsync(null, "u", null, string.Empty);
        }

        if (run.Superscript == true || run.Subscript == true)
        {
            string position = "subscript";

            if (run.Superscript == true)
            {
                position = "superscript";
            }

            await ValueAsync(xml, "vertAlign", position);
        }

        double size = run.FontSize ?? cell.FontSize ?? baseFont.Size;
        await ValueAsync(xml, "sz", size.ToString("R", CultureInfo.InvariantCulture));
        string? color = run.FontColor ?? cell.FontColor;

        if (color is not null)
        {
            await ThemeColors.WriteElementAsync(xml, "color", color);
        }

        await ValueAsync(xml, "rFont", run.FontName ?? cell.FontName ?? baseFont.Name);
        await ValueAsync(xml, "family", "2");
        await xml.WriteEndElementAsync();
    }

    private static async Task ValueAsync(XmlWriter xml, string name, string value)
    {
        await xml.WriteStartElementAsync(null, name, null);
        await xml.WriteAttributeStringAsync(null, "val", null, value);
        await xml.WriteEndElementAsync();
    }

    /// <summary>
    /// Reads an &lt;si&gt; or &lt;is&gt;: the whole text, and the runs when at least one has
    /// formatting (null otherwise). Phonetic text (&lt;rPh&gt;, for Japanese) is left out. Afterwards
    /// the reader is on the element's end.
    /// </summary>
    public static async Task<(string Text, RichText? Rich)> ReadAsync(XmlReader reader)
    {
        if (reader.IsEmptyElement == true)
        {
            return (string.Empty, null);
        }

        int depth = reader.Depth;
        StringBuilder whole = new();
        List<RichTextRun> runs = [];
        bool formatted = false;
        await reader.ReadAsync();

        while (XmlParts.IsEnd(reader, depth) == false)
        {
            if (XmlParts.IsElement(reader, "r") == true && reader.Depth == depth + 1)
            {
                RichTextRun run = await ReadRunAsync(reader);
                formatted |= run.Source is not null;
                runs.Add(run);
                whole.Append(run.Text);

                continue;
            }

            if (XmlParts.IsElement(reader, "t") == true)
            {
                string piece = CellText.Decode(await reader.ReadElementContentAsStringAsync());
                whole.Append(piece);
                runs.Add(new RichTextRun(piece));

                continue;
            }

            if (XmlParts.IsElement(reader, "rPh") == true || XmlParts.IsElement(reader, "phoneticPr") == true)
            {
                await reader.SkipAsync();

                continue;
            }

            if (await reader.ReadAsync() == false)
            {
                break;
            }
        }

        string text = whole.ToString();

        // Damage (a size or a colour Excel would not write) leaves the text without its formatting
        // rather than refusing the file.
        if (formatted == false || text.Length > 32_767 || TryCreate(runs, out RichText? rich) == false)
        {
            return (text, null);
        }

        return (text, rich);
    }

    private static bool TryCreate(List<RichTextRun> runs, out RichText? rich)
    {
        try
        {
            rich = new RichText(runs);

            return true;
        }
        catch (ArgumentException)
        {
            rich = null;

            return false;
        }
    }

    /// <summary>Reads an &lt;r&gt;: its text, and its formatting, kept as XML too. Afterwards the reader is past the element.</summary>
    private static async Task<RichTextRun> ReadRunAsync(XmlReader reader)
    {
        int depth = reader.Depth;
        StringBuilder text = new();
        string? properties = null;
        RichTextRun format = new(string.Empty);

        if (reader.IsEmptyElement == true)
        {
            await reader.ReadAsync();

            return format;
        }

        await reader.ReadAsync();

        while (XmlParts.IsEnd(reader, depth) == false)
        {
            if (XmlParts.IsElement(reader, "t") == true)
            {
                text.Append(CellText.Decode(await reader.ReadElementContentAsStringAsync()));

                continue;
            }

            if (XmlParts.IsElement(reader, "rPr") == true)
            {
                properties = await reader.ReadOuterXmlAsync();
                format = Parse(properties);

                continue;
            }

            if (await reader.ReadAsync() == false)
            {
                break;
            }
        }

        await reader.ReadAsync();
        RichTextRun run = format with { Text = text.ToString() };

        if (properties is not null)
        {
            run = run with { Source = (properties, format with { Text = string.Empty, Source = null }) };
        }

        return run;
    }

    /// <summary>The formatting the model knows in an &lt;rPr&gt;; an attribute it cannot read is left out.</summary>
    private static RichTextRun Parse(string properties)
    {
        RichTextRun run = new(string.Empty);
        using XmlReader reader = XmlParts.CreateReader(new MemoryStream(Encoding.UTF8.GetBytes(properties)));

        while (reader.Read() == true)
        {
            if (reader.NodeType != XmlNodeType.Element || reader.Depth != 1)
            {
                continue;
            }

            string? value = reader.GetAttribute("val");
            bool on = value is null or "1" or "true";

            switch (reader.LocalName)
            {
                case "b":
                    run = run with { Bold = on };

                    break;

                case "i":
                    run = run with { Italic = on };

                    break;

                case "strike":
                    run = run with { Strikethrough = on };

                    break;

                case "u":
                    run = run with { Underline = value is not "none" };

                    break;

                case "vertAlign":
                    run = run with { Superscript = value == "superscript", Subscript = value == "subscript" };

                    break;

                case "sz":
                    if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double size) == true && size >= 1 && size <= 409)
                    {
                        run = run with { FontSize = size };
                    }

                    break;

                case "color":
                    if (StyleTable.TryReadColor(reader, out string color) == true)
                    {
                        run = run with { FontColor = color };
                    }

                    break;

                case "rFont":
                    if (string.IsNullOrEmpty(value) == false)
                    {
                        run = run with { FontName = value };
                    }

                    break;
            }
        }

        return run;
    }
}
