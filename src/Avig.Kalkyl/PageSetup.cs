using System.Text.RegularExpressions;

namespace Avig.Kalkyl;

/// <summary>Which way the page is turned.</summary>
public enum PageOrientation
{
    /// <summary>Taller than wide; Excel's default.</summary>
    Portrait,

    /// <summary>Wider than tall.</summary>
    Landscape,
}

/// <summary>The paper, as on Excel's Page Layout tab. The numbers are Excel's paperSize codes.</summary>
public enum PaperSize
{
    /// <summary>Not set: the printer's own (Letter when the file says nothing).</summary>
    Default = 0,

    /// <summary>Letter, 8.5 × 11 in.</summary>
    Letter = 1,

    /// <summary>Tabloid, 11 × 17 in.</summary>
    Tabloid = 3,

    /// <summary>Legal, 8.5 × 14 in.</summary>
    Legal = 5,

    /// <summary>Executive, 7.25 × 10.5 in.</summary>
    Executive = 7,

    /// <summary>A3, 297 × 420 mm.</summary>
    A3 = 8,

    /// <summary>A4, 210 × 297 mm.</summary>
    A4 = 9,

    /// <summary>A5, 148 × 210 mm.</summary>
    A5 = 11,

    /// <summary>B4 (JIS), 257 × 364 mm.</summary>
    B4 = 12,

    /// <summary>B5 (JIS), 182 × 257 mm.</summary>
    B5 = 13,
}

/// <summary>The margins of a printed page in inches, as Excel stores them. <see cref="Normal"/> is Excel's default.</summary>
/// <param name="Left">Left margin.</param>
/// <param name="Right">Right margin.</param>
/// <param name="Top">Top margin.</param>
/// <param name="Bottom">Bottom margin.</param>
/// <param name="Header">From the top edge to the header.</param>
/// <param name="Footer">From the bottom edge to the footer.</param>
public sealed record PageMargins(double Left, double Right, double Top, double Bottom, double Header, double Footer)
{
    /// <summary>Excel's Normal: 0.7 in left and right, 0.75 in top and bottom, 0.3 in for header and footer.</summary>
    public static PageMargins Normal { get; } = new(0.7, 0.7, 0.75, 0.75, 0.3, 0.3);

    /// <summary>Excel's Wide: 1 in all round, 0.5 in for header and footer.</summary>
    public static PageMargins Wide { get; } = new(1, 1, 1, 1, 0.5, 0.5);

    /// <summary>Excel's Narrow: 0.25 in left and right, 0.75 in top and bottom, 0.3 in for header and footer.</summary>
    public static PageMargins Narrow { get; } = new(0.25, 0.25, 0.75, 0.75, 0.3, 0.3);

    /// <summary>Margins given in centimetres.</summary>
    /// <param name="left">Left margin.</param>
    /// <param name="right">Right margin.</param>
    /// <param name="top">Top margin.</param>
    /// <param name="bottom">Bottom margin.</param>
    /// <param name="header">From the top edge to the header.</param>
    /// <param name="footer">From the bottom edge to the footer.</param>
    /// <returns>The margins.</returns>
    public static PageMargins FromCentimeters(double left, double right, double top, double bottom, double header, double footer)
    {
        return new PageMargins(left / 2.54, right / 2.54, top / 2.54, bottom / 2.54, header / 2.54, footer / 2.54);
    }

    internal void Validate()
    {
        foreach (double margin in new[] { Left, Right, Top, Bottom, Header, Footer })
        {
            if (double.IsFinite(margin) == false || margin < 0 || margin > 49)
            {
                throw new ArgumentOutOfRangeException(nameof(PageSetup.Margins), margin, "A margin is 0 to 49 inches.");
            }
        }
    }
}

/// <summary>
/// The three parts of a printed header or footer, in Excel's codes: <see cref="PageNumber"/> (&amp;P),
/// <see cref="PageCount"/> (&amp;N), <see cref="SheetName"/> (&amp;A), <see cref="FileName"/> (&amp;F),
/// <see cref="Date"/> (&amp;D), <see cref="Time"/> (&amp;T), and &amp;B, &amp;I, &amp;U, &amp;"Font,Style"
/// and &amp;12 for bold, italic, underline, font and size. A literal ampersand is &amp;&amp;; use
/// <see cref="Text(string)"/> for text that may hold one: <c>new HeaderFooter(Right: "Page " + HeaderFooter.PageNumber + " of " + HeaderFooter.PageCount)</c>.
/// </summary>
/// <param name="Left">The left part.</param>
/// <param name="Center">The middle part.</param>
/// <param name="Right">The right part.</param>
public sealed record HeaderFooter(string Left = "", string Center = "", string Right = "")
{
    /// <summary>The page number.</summary>
    public const string PageNumber = "&P";

    /// <summary>The number of pages.</summary>
    public const string PageCount = "&N";

    /// <summary>The sheet's name.</summary>
    public const string SheetName = "&A";

    /// <summary>The workbook's file name.</summary>
    public const string FileName = "&F";

    /// <summary>The date of printing.</summary>
    public const string Date = "&D";

    /// <summary>The time of printing.</summary>
    public const string Time = "&T";

    /// <summary>Text as it should print: each &amp; doubled, so that Excel does not read it as a code.</summary>
    /// <param name="text">The text.</param>
    /// <returns>The text with ampersands escaped.</returns>
    public static string Text(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        return text.Replace("&", "&&", StringComparison.Ordinal);
    }

    /// <summary>The header or footer as the file stores it: &amp;L…&amp;C…&amp;R…, at most 255 characters.</summary>
    internal string Codes()
    {
        string codes = string.Empty;

        if (Left.Length > 0)
        {
            codes += "&L" + Left;
        }

        if (Center.Length > 0)
        {
            codes += "&C" + Center;
        }

        if (Right.Length > 0)
        {
            codes += "&R" + Right;
        }

        if (codes.Length > 255)
        {
            throw new ArgumentException($"A header or footer holds at most 255 characters with its codes; this one has {codes.Length}.");
        }

        return codes;
    }
}

/// <summary>
/// How a sheet prints, as on Excel's Page Layout tab: orientation, paper, scaling, margins, header
/// and footer, the print area, rows and columns repeated on every page, and page breaks. Set it with
/// <see cref="Worksheet.PageSetup"/> or <see cref="SheetWriter.SetPageSetup(PageSetup)"/>.
/// </summary>
public sealed partial record PageSetup
{
    private readonly int? scale;
    private readonly int? fitToWidth;
    private readonly int? fitToHeight;
    private readonly PageMargins margins = PageMargins.Normal;
    private readonly string? printArea;
    private readonly string? repeatRows;
    private readonly string? repeatColumns;
    private readonly IReadOnlyList<int> rowBreaks = [];
    private readonly IReadOnlyList<int> columnBreaks = [];

    /// <summary>Portrait or landscape.</summary>
    public PageOrientation Orientation { get; init; }

    /// <summary>The paper; the printer's own unless set.</summary>
    public PaperSize Paper { get; init; }

    /// <summary>Print at a percentage of the normal size, 10 to 400. Not with <see cref="FitToWidth"/> or <see cref="FitToHeight"/>, which win.</summary>
    public int? Scale
    {
        get => scale;
        init => scale = Range(value, 10, 400, nameof(Scale));
    }

    /// <summary>Shrink to this many pages wide; 0 for as many as it takes (with <see cref="FitToHeight"/> set). Excel's Fit to.</summary>
    public int? FitToWidth
    {
        get => fitToWidth;
        init => fitToWidth = Range(value, 0, 32767, nameof(FitToWidth));
    }

    /// <summary>Shrink to this many pages tall; 0 for as many as it takes: <c>FitToWidth = 1, FitToHeight = 0</c> is all columns on one page.</summary>
    public int? FitToHeight
    {
        get => fitToHeight;
        init => fitToHeight = Range(value, 0, 32767, nameof(FitToHeight));
    }

    /// <summary>The margins. <see cref="PageMargins.Normal"/> unless set.</summary>
    public PageMargins Margins
    {
        get => margins;
        init
        {
            ArgumentNullException.ThrowIfNull(value);
            value.Validate();
            margins = value;
        }
    }

    /// <summary>Centre the printout between the left and right margins.</summary>
    public bool CenterHorizontally { get; init; }

    /// <summary>Centre the printout between the top and bottom margins.</summary>
    public bool CenterVertically { get; init; }

    /// <summary>Print the gridlines.</summary>
    public bool PrintGridlines { get; init; }

    /// <summary>Print the row numbers and column letters.</summary>
    public bool PrintHeadings { get; init; }

    /// <summary>The header on every page, or null for none.</summary>
    public HeaderFooter? Header { get; init; }

    /// <summary>The footer on every page, or null for none.</summary>
    public HeaderFooter? Footer { get; init; }

    /// <summary>The cells to print, such as <c>A1:F50</c>; null for everything that has content.</summary>
    public string? PrintArea
    {
        get => printArea;
        init
        {
            if (value is not null && CellRange.TryParse(value.Replace("$", string.Empty, StringComparison.Ordinal), out _) == false)
            {
                throw new ArgumentException($"'{value}' is not a range such as A1:F50.", nameof(PrintArea));
            }

            printArea = value;
        }
    }

    /// <summary>Rows printed at the top of every page, such as <c>1:2</c>.</summary>
    public string? RepeatRows
    {
        get => repeatRows;
        init
        {
            if (value is not null && RowsPattern().IsMatch(value) == false)
            {
                throw new ArgumentException($"'{value}' is not a span of rows such as 1:2.", nameof(RepeatRows));
            }

            repeatRows = value;
        }
    }

    /// <summary>Columns printed at the left of every page, such as <c>A:B</c>.</summary>
    public string? RepeatColumns
    {
        get => repeatColumns;
        init
        {
            if (value is not null && ColumnsPattern().IsMatch(value) == false)
            {
                throw new ArgumentException($"'{value}' is not a span of columns such as A:B.", nameof(RepeatColumns));
            }

            repeatColumns = value;
        }
    }

    /// <summary>Manual page breaks: the 0-based rows a new page starts at.</summary>
    public IReadOnlyList<int> RowBreaks
    {
        get => rowBreaks;
        init => rowBreaks = Breaks(value, CellAddress.MaxRows, nameof(RowBreaks));
    }

    /// <summary>Manual page breaks: the 0-based columns a new page starts at.</summary>
    public IReadOnlyList<int> ColumnBreaks
    {
        get => columnBreaks;
        init => columnBreaks = Breaks(value, CellAddress.MaxColumns, nameof(ColumnBreaks));
    }

    /// <summary>Whether the sheet fits to pages: sheetPr gets pageSetUpPr fitToPage.</summary>
    internal bool FitsToPage => FitToWidth is not null || FitToHeight is not null;

    private static int? Range(int? value, int minimum, int maximum, string name)
    {
        if (value is int number && (number < minimum || number > maximum))
        {
            throw new ArgumentOutOfRangeException(name, value, $"{name} is {minimum} to {maximum}.");
        }

        return value;
    }

    private static List<int> Breaks(IReadOnlyList<int> value, int count, string name)
    {
        ArgumentNullException.ThrowIfNull(value, name);

        foreach (int position in value)
        {
            if (position < 1 || position >= count)
            {
                throw new ArgumentOutOfRangeException(name, position, $"A page break goes before row or column 1 to {count - 1} (0-based); a page cannot start before the first.");
            }

            if (position > 1022 && value.Count > 1023)
            {
                throw new ArgumentException("A sheet has at most 1023 manual page breaks each way.", name);
            }
        }

        return [.. value.Distinct().Order()];
    }

    [GeneratedRegex(@"^\$?[0-9]{1,7}:\$?[0-9]{1,7}$")]
    private static partial Regex RowsPattern();

    [GeneratedRegex(@"^\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}$")]
    private static partial Regex ColumnsPattern();
}
