using System.Globalization;
using System.Text;

namespace Avig.Kalkyl;

/// <summary>A sheet as an HTML table, for a web page or an e-mail.</summary>
public sealed partial class Worksheet
{
    /// <summary>The width of the digit 0 in Calibri 11 in pixels, which Excel's column widths count in.</summary>
    private const double DigitWidth = 7;

    /// <summary>
    /// The sheet's cells as an HTML <c>&lt;table&gt;</c> with inline styles, so that it keeps its look in
    /// an e-mail as well as on a page: each cell shows its value as Excel does (numbers and dates in
    /// their formats, the last calculated value of a formula), with its font, colours, alignment,
    /// borders and wrapping; merged cells span, columns and rows have their widths and heights, and
    /// hidden ones are left out. Links to web pages and e-mail addresses become links. Text is encoded,
    /// so nothing in a cell can become markup. Pictures, charts and conditional formatting are not drawn.
    /// </summary>
    /// <returns>The table; an empty table for an empty sheet.</returns>
    public string ToHtml()
    {
        if (RowCount == 0 || ColumnCount == 0)
        {
            return "<table></table>";
        }

        return ToHtml(new CellRange(0, 0, RowCount - 1, ColumnCount - 1));
    }

    /// <summary>As <see cref="ToHtml()"/>, for a range of the sheet.</summary>
    /// <param name="range">The cells.</param>
    /// <returns>The table.</returns>
    public string ToHtml(CellRange range)
    {
        StringBuilder html = new();
        Dictionary<(string Format, double Number), string> formatted = [];
        List<int> columns = [.. Enumerable.Range(range.First.Column, range.ColumnCount).Where(column => IsColumnHidden(column) == false)];
        List<int> rowsShown = [.. Enumerable.Range(range.First.Row, range.RowCount).Where(row => IsRowHidden(row) == false)];
        Dictionary<(int Row, int Column), string> links = [];

        foreach (HyperlinkInfo link in Hyperlinks)
        {
            if (link.Url is string url && IsSafeLink(url) == true)
            {
                links[(link.Cell.Row, link.Cell.Column)] = url;
            }
        }

        html.Append("<table style=\"border-collapse:collapse;font-family:")
            .Append(FontFamily(null))
            .Append(";font-size:11pt\">");
        html.Append("<colgroup>");

        foreach (int column in columns)
        {
            html.Append("<col style=\"width:").Append(Text(ColumnPixels(GetColumnWidth(column) ?? 9.140625))).Append("px\">");
        }

        html.Append("</colgroup>");

        foreach (int row in rowsShown)
        {
            html.Append("<tr");

            if (GetRowHeight(row) is double height)
            {
                html.Append(" style=\"height:").Append(Text(height)).Append("pt\"");
            }

            html.Append('>');

            foreach (int column in columns)
            {
                (int rowSpan, int columnSpan, bool covered) = Span(row, column, rowsShown, columns);

                if (covered == true)
                {
                    continue;
                }

                Cell cell = this[row, column];
                html.Append("<td");

                if (rowSpan > 1)
                {
                    html.Append(" rowspan=\"").Append(Text(rowSpan)).Append('"');
                }

                if (columnSpan > 1)
                {
                    html.Append(" colspan=\"").Append(Text(columnSpan)).Append('"');
                }

                string css = CellCss(cell);

                if (css.Length > 0)
                {
                    html.Append(" style=\"").Append(css).Append('"');
                }

                html.Append('>');
                string text = ShownText(cell, formatted);

                if (links.TryGetValue((row, column), out string? target) == true)
                {
                    html.Append("<a href=\"").Append(HtmlEncode(target)).Append("\">").Append(Encoded(text)).Append("</a>");
                }
                else
                {
                    html.Append(Encoded(text));
                }

                html.Append("</td>");
            }

            html.Append("</tr>");
        }

        html.Append("</table>");

        return html.ToString();
    }

    /// <summary>As <see cref="ToHtml(CellRange)"/>, for a range in A1 notation, such as <c>A1:F20</c>.</summary>
    /// <param name="range">The cells.</param>
    /// <returns>The table.</returns>
    public string ToHtml(string range)
    {
        return ToHtml(ParseRange(range));
    }

    /// <summary>Writes the sheet as a whole HTML page in UTF-8, with the sheet's name as its title and the table of <see cref="ToHtml()"/>.</summary>
    /// <param name="stream">Where the page goes.</param>
    /// <param name="cancellationToken">Stops the writing.</param>
    /// <returns>A task.</returns>
    public async Task SaveAsHtmlAsync(Stream stream, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        string page = "<!DOCTYPE html>\n<html><head><meta charset=\"utf-8\"><title>" + HtmlEncode(Name) + "</title></head><body>\n" + ToHtml() + "\n</body></html>\n";
        byte[] bytes = Encoding.UTF8.GetBytes(page);
        await stream.WriteAsync(bytes, cancellationToken);
    }

    /// <summary>Whether a link may become an href: only web pages and e-mail addresses, never script.</summary>
    private static bool IsSafeLink(string url)
    {
        return url.StartsWith("https://", StringComparison.OrdinalIgnoreCase) == true
            || url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) == true
            || url.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) == true;
    }

    /// <summary>A column width as the file has it (characters with padding) as Excel's pixels: the default 9.140625 is 64.</summary>
    private static double ColumnPixels(double width)
    {
        return Math.Truncate(((256 * width) + Math.Truncate(128 / DigitWidth)) / 256 * DigitWidth);
    }

    /// <summary>How many shown rows and columns a merged block starting here spans, or that the cell is covered by one.</summary>
    private (int Rows, int Columns, bool Covered) Span(int row, int column, List<int> rowsShown, List<int> columns)
    {
        foreach (CellRange block in merges.Ranges)
        {
            if (block.Contains(new CellAddress(row, column)) == false)
            {
                continue;
            }

            int firstRow = rowsShown.FirstOrDefault(shown => shown >= block.First.Row && shown <= block.Last.Row, -1);
            int firstColumn = columns.FirstOrDefault(shown => shown >= block.First.Column && shown <= block.Last.Column, -1);

            if (row != firstRow || column != firstColumn)
            {
                return (1, 1, true);
            }

            int spanRows = rowsShown.Count(shown => shown >= block.First.Row && shown <= block.Last.Row);
            int spanColumns = columns.Count(shown => shown >= block.First.Column && shown <= block.Last.Column);

            return (spanRows, spanColumns, false);
        }

        return (1, 1, false);
    }

    /// <summary>The text a cell shows: its value in its number format, a ticked or empty box for a checkbox.</summary>
    private string ShownText(Cell cell, Dictionary<(string Format, double Number), string> formatted)
    {
        if (cell.Style.Checkbox == true && cell.Value.TryGetBool(out bool ticked) == true)
        {
            if (ticked == true)
            {
                return "☑";
            }

            return "☐";
        }

        if (cell.Value.IsEmpty == true)
        {
            return string.Empty;
        }

        return DisplayText(cell.Value, cell.Style, formatted);
    }

    /// <summary>Text made safe for HTML, in content and in a quoted attribute.</summary>
    private static string HtmlEncode(string text)
    {
        StringBuilder encoded = new(text.Length);

        foreach (char character in text)
        {
            string? entity = character switch
            {
                '&' => "&amp;",
                '<' => "&lt;",
                '>' => "&gt;",
                '"' => "&quot;",
                '\x27' => "&#39;",
                _ => null,
            };

            if (entity is null)
            {
                encoded.Append(character);
            }
            else
            {
                encoded.Append(entity);
            }
        }

        return encoded.ToString();
    }

    private static string Encoded(string text)
    {
        return HtmlEncode(text).Replace("\r\n", "<br>", StringComparison.Ordinal).Replace("\n", "<br>", StringComparison.Ordinal);
    }

    /// <summary>The cell's style as CSS.</summary>
    private string CellCss(Cell cell)
    {
        Style style = cell.Style;
        StringBuilder css = new();

        if (style.Bold == true)
        {
            css.Append("font-weight:bold;");
        }

        if (style.Italic == true)
        {
            css.Append("font-style:italic;");
        }

        List<string> lines = [];

        if (style.Underline == true || style.DoubleUnderline == true)
        {
            lines.Add("underline");
        }

        if (style.Strikethrough == true)
        {
            lines.Add("line-through");
        }

        if (lines.Count > 0)
        {
            css.Append("text-decoration:").Append(string.Join(' ', lines));

            if (style.DoubleUnderline == true)
            {
                css.Append(" double");
            }

            css.Append(';');
        }

        if (style.FontName is not null)
        {
            css.Append("font-family:").Append(FontFamily(style.FontName)).Append(';');
        }

        if (style.FontSize is double size)
        {
            css.Append("font-size:").Append(Text(size)).Append("pt;");
        }

        if (TryColor(style.FontColor, out string color) == true)
        {
            css.Append("color:").Append(color).Append(';');
        }

        if (TryColor(style.Background, out string background) == true)
        {
            css.Append("background-color:").Append(background).Append(';');
        }

        string? align = style.Horizontal switch
        {
            HorizontalAlignment.Left => "left",
            HorizontalAlignment.Center => "center",
            HorizontalAlignment.Right => "right",
            HorizontalAlignment.Justify => "justify",
            _ => null,
        };

        // General: numbers and dates to the right, logical values in the middle, text to the left, as in Excel.
        if (align is null && cell.Value.IsEmpty == false && style.Checkbox == false)
        {
            align = cell.Value.Kind switch
            {
                CellKind.Number or CellKind.Date => "right",
                CellKind.Bool or CellKind.Error => "center",
                _ => null,
            };
        }

        if (style.Checkbox == true)
        {
            align = "center";
        }

        if (align is not null)
        {
            css.Append("text-align:").Append(align).Append(';');
        }

        string vertical = style.Vertical switch
        {
            VerticalAlignment.Top => "top",
            VerticalAlignment.Center => "middle",
            _ => "bottom",
        };

        css.Append("vertical-align:").Append(vertical).Append(';');

        if (style.WrapText == true)
        {
            css.Append("white-space:normal;");
        }
        else
        {
            css.Append("white-space:nowrap;");
        }

        if (style.Indent > 0)
        {
            css.Append("padding-left:").Append(Text(style.Indent * 9)).Append("px;");
        }

        if (style.Border is CellBorder border)
        {
            AppendBorder(css, "border-left", border.Left);
            AppendBorder(css, "border-right", border.Right);
            AppendBorder(css, "border-top", border.Top);
            AppendBorder(css, "border-bottom", border.Bottom);
        }

        return css.ToString();
    }

    private void AppendBorder(StringBuilder css, string side, BorderLine? line)
    {
        if (line is null || line.Style == BorderStyle.None)
        {
            return;
        }

        string look = line.Style switch
        {
            BorderStyle.Medium => "2px solid",
            BorderStyle.Thick => "3px solid",
            BorderStyle.DoubleLine => "3px double",
            BorderStyle.Dotted or BorderStyle.Hair => "1px dotted",
            BorderStyle.Dashed or BorderStyle.DashDot or BorderStyle.DashDotDot => "1px dashed",
            BorderStyle.MediumDashed or BorderStyle.MediumDashDot or BorderStyle.MediumDashDotDot or BorderStyle.SlantDashDot => "2px dashed",
            _ => "1px solid",
        };

        if (TryColor(line.Color, out string color) == false)
        {
            color = "#000000";
        }

        css.Append(side).Append(':').Append(look).Append(' ').Append(color).Append(';');
    }

    /// <summary>A colour for CSS: #RRGGBB as it is, a theme colour as the workbook's theme has it.</summary>
    private bool TryColor(string? color, out string css)
    {
        css = string.Empty;

        if (color is null)
        {
            return false;
        }

        if (color.StartsWith('#') == true)
        {
            css = color;
        }
        else
        {
            css = (Workbook.Theme ?? Theme.Office).ColorOf(color);
        }

        return true;
    }

    /// <summary>A font name for CSS, quoted, with nothing that could end the declaration.</summary>
    private static string FontFamily(string? name)
    {
        string font = name ?? "Calibri";
        string safe = new([.. font.Where(character => char.IsLetterOrDigit(character) == true || character is ' ' or '-' or '_')]);

        if (safe.Length == 0)
        {
            safe = "Calibri";
        }

        return "'" + safe + "',sans-serif";
    }

    private static string Text(double number)
    {
        return number.ToString("0.##", CultureInfo.InvariantCulture);
    }
}
