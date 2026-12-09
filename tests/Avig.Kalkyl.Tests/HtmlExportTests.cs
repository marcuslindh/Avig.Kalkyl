using System.Text;

namespace Avig.Kalkyl.Tests;

/// <summary>A sheet as an HTML table: values as Excel shows them, styles inline, spans, hidden rows left out, safe text.</summary>
public class HtmlExportTests
{
    private static Worksheet Sheet()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("Sales <2026>").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = Cell.Of("Report").Bold().FontSize(14);
        Assert.True(sheet.MergeCells("A1:C1").IsSuccess(out _, out _));
        sheet["A2"] = "Item";
        sheet["B2"] = Cell.Of(1234.5).WithStyle(new Style { NumberFormat = "#,##0.00", Background = "#FFEEDD" });
        sheet["C2"] = Cell.Of(new DateTime(2026, 12, 8));
        sheet["A3"] = "<script>alert(1)</script>";
        sheet["A4"] = "hidden";
        sheet.SetRowHidden(3, true);
        sheet["A5"] = Cell.Of(true).Checkbox();
        sheet["B5"] = Cell.Of("Link").WithStyle(new Style { FontColor = ThemeColors.Hyperlink, Horizontal = HorizontalAlignment.Center, Border = CellBorder.All(BorderStyle.Thin, "#FF0000") });
        Assert.True(sheet.AddHyperlink("B5", Hyperlink.ToUrl("https://example.com/?a=1&b=2")).IsSuccess(out _, out _));
        sheet["C5"] = Cell.Of("Bad link");
        sheet.SetColumnWidth(0, 20);

        return sheet;
    }

    [Fact]
    public void Cells_become_a_table_with_their_look()
    {
        string html = Sheet().ToHtml();

        Assert.StartsWith("<table style=\"border-collapse:collapse;", html);
        Assert.Contains("<col style=\"width:140px\"><col style=\"width:64px\">", html);
        Assert.Contains("<td colspan=\"3\" style=\"font-weight:bold;font-size:14pt;vertical-align:bottom;white-space:nowrap;\">Report</td>", html);
        Assert.Contains(">1,234.50</td>", html);
        Assert.Contains("background-color:#FFEEDD;text-align:right;", html);
        Assert.Contains(">2026-12-08</td>", html);
        Assert.Contains("&lt;script&gt;alert(1)&lt;/script&gt;", html);
        Assert.DoesNotContain("<script>", html);
        Assert.DoesNotContain("hidden", html);
        Assert.Contains("☑", html);
        Assert.Contains("<a href=\"https://example.com/?a=1&amp;b=2\">Link</a>", html);
        Assert.Contains("color:#0563C1;", html);
        Assert.Contains("border-left:1px solid #FF0000;", html);
        Assert.DoesNotContain("javascript", html);
        Assert.Contains(">Bad link</td>", html);
        Assert.Equal(4, html.Split("<tr").Length - 1);
    }

    [Fact]
    public async Task A_page_has_the_sheet_name_as_its_title()
    {
        Worksheet sheet = Sheet();
        using MemoryStream stream = new();

        await sheet.SaveAsHtmlAsync(stream);

        string page = Encoding.UTF8.GetString(stream.ToArray());
        Assert.StartsWith("<!DOCTYPE html>", page);
        Assert.Contains("<title>Sales &lt;2026&gt;</title>", page);
        Assert.Contains("<meta charset=\"utf-8\">", page);
        Assert.Contains(sheet.ToHtml(), page);
        Assert.Equal("<table style=\"border-collapse:collapse;font-family:'Calibri',sans-serif;font-size:11pt\"><colgroup><col style=\"width:140px\"></colgroup><tr><td style=\"font-weight:bold;font-size:14pt;vertical-align:bottom;white-space:nowrap;\">Report</td></tr></table>", sheet.ToHtml("A1:A1"));
    }
}
