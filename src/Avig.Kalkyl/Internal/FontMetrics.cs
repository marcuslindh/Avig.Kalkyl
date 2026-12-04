namespace Avig.Kalkyl.Internal;

/// <summary>
/// How wide text is in a cell, and the column width that fits it, measured as Excel's AutoFit
/// measures it closely enough: the advance widths of the font (Calibri, Arial, Times New Roman or
/// Verdana, regular or bold; Calibri for any other) at 96 dpi, and a padding. Excel itself measures
/// hinted glyphs with GDI, which no table here can repeat for every size; the model was fitted to
/// what Excel 365 gave via COM for 66 texts in six fonts and sizes, and errs to the wide side:
/// up to about 11 pixels wider than Excel's AutoFit, at most about 5 narrower (AutoFitTests).
/// </summary>
internal static partial class FontMetrics
{
    private const double UnitsPerEm = 2048;

    private static readonly Dictionary<char, int> Positions = BuildPositions();

    /// <summary>The column width, in characters of the default font as the file stores it, that fits the text.</summary>
    public static double ColumnWidth(string text, string? fontName, double size, bool bold, string baseFontName, double baseFontSize)
    {
        double widest = 0;

        foreach (string line in text.Split('\n'))
        {
            widest = Math.Max(widest, Pixels(line.TrimEnd('\r'), fontName ?? baseFontName, size, bold));
        }

        double pixelsPerEm = size * 96 / 72;
        double pixels = Math.Ceiling((widest * 1.05) + (0.04 * pixelsPerEm) + 7);
        int digit = MaxDigitWidth(baseFontName, baseFontSize);

        return Math.Min(255, Math.Ceiling(pixels / digit * 256) / 256);
    }

    /// <summary>The width of the widest digit of the default font in whole pixels, Excel's unit for column widths: 7 for Calibri 11.</summary>
    public static int MaxDigitWidth(string fontName, double size)
    {
        ushort[] widths = WidthsOf(fontName, false);
        int widest = 0;

        for (char digit = '0'; digit <= '9'; digit++)
        {
            widest = Math.Max(widest, widths[Positions[digit]]);
        }

        return Math.Max(1, (int)Math.Round(widest * size * 96 / 72 / UnitsPerEm, MidpointRounding.AwayFromZero));
    }

    /// <summary>The width of a line of text in pixels at 96 dpi, before any padding.</summary>
    public static double Pixels(string text, string fontName, double size, bool bold)
    {
        ushort[] widths = WidthsOf(fontName, bold);
        double units = 0;

        for (int index = 0; index < text.Length; index++)
        {
            char character = text[index];

            if (Positions.TryGetValue(character, out int position) == true)
            {
                units += widths[position];
            }
            else if (char.IsLowSurrogate(character) == true || (character >= '̀' && character <= 'ͯ'))
            {
                // The second half of a pair was counted with the first; combining marks take no room.
            }
            else if (char.IsHighSurrogate(character) == true || IsWide(character) == true)
            {
                units += UnitsPerEm;
            }
            else
            {
                units += widths[Positions['n']];
            }
        }

        return units * size * 96 / 72 / UnitsPerEm;
    }

    /// <summary>East Asian characters, which take a whole em.</summary>
    private static bool IsWide(char character)
    {
        return character is (>= 'ᄀ' and <= 'ᅟ') or (>= '⺀' and <= '꓏') or (>= '가' and <= '힣') or (>= '豈' and <= '﫿') or (>= '︰' and <= '﹏') or (>= '＀' and <= '｠') or (>= '￠' and <= '￦');
    }

    private static ushort[] WidthsOf(string fontName, bool bold)
    {
        foreach ((string name, bool isBold, ushort[] widths) in Fonts)
        {
            if (isBold == bold && string.Equals(name, fontName, StringComparison.OrdinalIgnoreCase) == true)
            {
                return widths;
            }
        }

        // Calibri for any font the table does not have: Aptos Narrow, Excel 365's default, is about as wide.
        foreach ((string name, bool isBold, ushort[] widths) in Fonts)
        {
            if (isBold == bold && name == "Calibri")
            {
                return widths;
            }
        }

        return Fonts[0].Widths;
    }

    private static Dictionary<char, int> BuildPositions()
    {
        Dictionary<char, int> positions = [];

        for (int index = 0; index < Characters.Length; index++)
        {
            positions[Characters[index]] = index;
        }

        return positions;
    }
}
