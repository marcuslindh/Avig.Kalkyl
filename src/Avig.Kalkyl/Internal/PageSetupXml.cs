using System.Globalization;
using System.Xml;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// Writes a sheet's print settings in the schema's order (printOptions, pageMargins, pageSetup,
/// headerFooter, rowBreaks, colBreaks) as Excel 365 writes them, and the defined names Excel keeps
/// for the print area and the print titles.
/// </summary>
internal static class PageSetupXml
{
    public const string PrintArea = "_xlnm.Print_Area";
    public const string PrintTitles = "_xlnm.Print_Titles";

    /// <summary>The elements of the print settings, by name, for a sheet written from a file (each one replaces the file's).</summary>
    public static readonly string[] Elements = ["printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks"];

    public static async Task WriteElementAsync(XmlWriter xml, PageSetup setup, string element)
    {
        switch (element)
        {
            case "printOptions":
                await WritePrintOptionsAsync(xml, setup);
                break;
            case "pageMargins":
                await WriteMarginsAsync(xml, setup.Margins);
                break;
            case "pageSetup":
                await WritePageSetupAsync(xml, setup);
                break;
            case "headerFooter":
                await WriteHeaderFooterAsync(xml, setup);
                break;
            case "rowBreaks":
                await WriteBreaksAsync(xml, "rowBreaks", setup.RowBreaks, CellAddress.MaxColumns - 1);
                break;
            case "colBreaks":
                await WriteBreaksAsync(xml, "colBreaks", setup.ColumnBreaks, CellAddress.MaxRows - 1);
                break;
        }
    }

    public static async Task WriteAllAsync(XmlWriter xml, PageSetup setup)
    {
        foreach (string element in Elements)
        {
            await WriteElementAsync(xml, setup, element);
        }
    }

    /// <summary>The print area and print titles as defined names: name and formula, such as Report!$A$1:$F$50.</summary>
    public static List<(string Name, string Formula)> Names(PageSetup setup, string sheet)
    {
        List<(string Name, string Formula)> names = [];
        string prefix = FormulaLexer.QuoteSheet(sheet) + "!";

        if (setup.PrintArea is string area && CellRange.TryParse(area.Replace("$", string.Empty, StringComparison.Ordinal), out CellRange range) == true)
        {
            names.Add((PrintArea, prefix + range.ToAbsolute()));
        }

        List<string> titles = [];

        if (setup.RepeatColumns is string columns)
        {
            titles.Add(prefix + Absolute(columns));
        }

        if (setup.RepeatRows is string rows)
        {
            titles.Add(prefix + Absolute(rows));
        }

        if (titles.Count > 0)
        {
            names.Add((PrintTitles, string.Join(",", titles)));
        }

        return names;
    }

    /// <summary>1:2 as $1:$2, a:b as $A:$B.</summary>
    private static string Absolute(string span)
    {
        return string.Join(":", span.Replace("$", string.Empty, StringComparison.Ordinal).Split(':').Select(part => "$" + part.ToUpperInvariant()));
    }

    private static async Task WritePrintOptionsAsync(XmlWriter xml, PageSetup setup)
    {
        if (setup.CenterHorizontally == false && setup.CenterVertically == false && setup.PrintHeadings == false && setup.PrintGridlines == false)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, "printOptions", null);
        await FlagAsync(xml, "horizontalCentered", setup.CenterHorizontally);
        await FlagAsync(xml, "verticalCentered", setup.CenterVertically);
        await FlagAsync(xml, "headings", setup.PrintHeadings);
        await FlagAsync(xml, "gridLines", setup.PrintGridlines);
        await xml.WriteEndElementAsync();
    }

    private static async Task WriteMarginsAsync(XmlWriter xml, PageMargins margins)
    {
        await xml.WriteStartElementAsync(null, "pageMargins", null);
        await xml.WriteAttributeStringAsync(null, "left", null, Number(margins.Left));
        await xml.WriteAttributeStringAsync(null, "right", null, Number(margins.Right));
        await xml.WriteAttributeStringAsync(null, "top", null, Number(margins.Top));
        await xml.WriteAttributeStringAsync(null, "bottom", null, Number(margins.Bottom));
        await xml.WriteAttributeStringAsync(null, "header", null, Number(margins.Header));
        await xml.WriteAttributeStringAsync(null, "footer", null, Number(margins.Footer));
        await xml.WriteEndElementAsync();
    }

    private static async Task WritePageSetupAsync(XmlWriter xml, PageSetup setup)
    {
        if (setup.Paper == PaperSize.Default && setup.Scale is null && setup.FitsToPage == false && setup.Orientation == PageOrientation.Portrait)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, "pageSetup", null);

        if (setup.Paper != PaperSize.Default)
        {
            await xml.WriteAttributeStringAsync(null, "paperSize", null, SheetXml.Text((int)setup.Paper));
        }

        if (setup.Scale is int scale)
        {
            await xml.WriteAttributeStringAsync(null, "scale", null, SheetXml.Text(scale));
        }

        if (setup.FitsToPage == true)
        {
            await xml.WriteAttributeStringAsync(null, "fitToWidth", null, SheetXml.Text(setup.FitToWidth ?? 1));
            await xml.WriteAttributeStringAsync(null, "fitToHeight", null, SheetXml.Text(setup.FitToHeight ?? 1));
        }

        if (setup.Orientation == PageOrientation.Landscape)
        {
            await xml.WriteAttributeStringAsync(null, "orientation", null, "landscape");
        }
        else
        {
            await xml.WriteAttributeStringAsync(null, "orientation", null, "portrait");
        }

        await xml.WriteEndElementAsync();
    }

    private static async Task WriteHeaderFooterAsync(XmlWriter xml, PageSetup setup)
    {
        string header = setup.Header?.Codes() ?? string.Empty;
        string footer = setup.Footer?.Codes() ?? string.Empty;

        if (header.Length == 0 && footer.Length == 0)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, "headerFooter", null);

        if (header.Length > 0)
        {
            await xml.WriteElementStringAsync(null, "oddHeader", null, header);
        }

        if (footer.Length > 0)
        {
            await xml.WriteElementStringAsync(null, "oddFooter", null, footer);
        }

        await xml.WriteEndElementAsync();
    }

    /// <summary>rowBreaks or colBreaks: a brk per manual break, its id the row (or column) the page ends after, 1-based.</summary>
    private static async Task WriteBreaksAsync(XmlWriter xml, string element, IReadOnlyList<int> breaks, int maximum)
    {
        if (breaks.Count == 0)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, element, null);
        await xml.WriteAttributeStringAsync(null, "count", null, SheetXml.Text(breaks.Count));
        await xml.WriteAttributeStringAsync(null, "manualBreakCount", null, SheetXml.Text(breaks.Count));

        foreach (int position in breaks)
        {
            await xml.WriteStartElementAsync(null, "brk", null);
            await xml.WriteAttributeStringAsync(null, "id", null, SheetXml.Text(position));
            await xml.WriteAttributeStringAsync(null, "max", null, SheetXml.Text(maximum));
            await xml.WriteAttributeStringAsync(null, "man", null, "1");
            await xml.WriteEndElementAsync();
        }

        await xml.WriteEndElementAsync();
    }

    private static async Task FlagAsync(XmlWriter xml, string name, bool value)
    {
        if (value == true)
        {
            await xml.WriteAttributeStringAsync(null, name, null, "1");
        }
    }

    private static string Number(double value)
    {
        return value.ToString("R", CultureInfo.InvariantCulture);
    }
}