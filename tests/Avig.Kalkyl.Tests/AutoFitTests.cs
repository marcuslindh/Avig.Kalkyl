namespace Avig.Kalkyl.Tests;

/// <summary>
/// Fitting columns to their contents. The answer key is Excel 365's own AutoFit via COM: the same
/// cells in a file, each column's width read before and after Excel fitted it. The widths here come
/// from font metrics, so they are allowed to be a little wider than Excel's and a little narrower.
/// </summary>
public class AutoFitTests
{
    /// <summary>The column's width on screen in pixels, as Excel turns a stored width into pixels with Calibri 11 (7 pixels a digit).</summary>
    private static int Pixels(double width)
    {
        return (int)Math.Truncate(((256 * width) + Math.Truncate(128.0 / 7)) / 256 * 7);
    }

    private static Worksheet Sheet(out Workbook book)
    {
        book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));

        return sheet;
    }

    [Theory]
    [InlineData("Christina Lundqvist-Öberg", 171)]
    [InlineData("The quick brown fox jumps over the lazy dog", 288)]
    [InlineData("someone.long.name@example-company.com", 301)]
    [InlineData("iiiiiiiiii", 47)]
    [InlineData("1234567890", 77)]
    [InlineData("mmmmm", 67)]
    [InlineData("Total sales 2026", 104)]
    public void A_text_in_Calibri_11_gets_about_the_width_Excel_gives_it(string text, int excelPixels)
    {
        Worksheet sheet = Sheet(out _);
        sheet["B2"] = text;

        sheet.AutoFitColumns();

        int pixels = Pixels(sheet.GetColumnWidth(1)!.Value);
        Assert.InRange(pixels - excelPixels, -6, 12);
    }

    [Fact]
    public void Each_cell_is_measured_in_its_own_font_and_number_format()
    {
        Worksheet sheet = Sheet(out _);
        sheet["A1"] = Cell.Of("WWWWWWWWWWWWWWW").Bold().FontSize(16);
        sheet["A2"] = Cell.Of("mmmmm").FontSize(16);
        sheet["B1"] = Cell.Of("Ålands ömtåliga äggröra").Bold().Font("Arial").FontSize(10);
        sheet["C1"] = Cell.Of("Procent").Bold();
        sheet["C2"] = Cell.Of(0.125).NumberFormat("0.0%");
        sheet["D1"] = Cell.Of("Datum").Bold();
        sheet["D2"] = new DateTime(2026, 12, 4);
        sheet["E1"] = Cell.Of("Stort tal").Bold();
        sheet["E2"] = 123456789012345.0;
        sheet["F1"] = Cell.Of("Kod").Bold().Font("Verdana");
        sheet["F2"] = Cell.Of("X").Font("Verdana");

        sheet.AutoFitColumns();

        // Excel 365: 302, 167, 55, 73, 84 and 41 pixels.
        Assert.InRange(Pixels(sheet.GetColumnWidth(0)!.Value) - 302, -6, 12);
        Assert.InRange(Pixels(sheet.GetColumnWidth(1)!.Value) - 167, -6, 12);
        Assert.InRange(Pixels(sheet.GetColumnWidth(2)!.Value) - 55, -6, 12);
        Assert.InRange(Pixels(sheet.GetColumnWidth(3)!.Value) - 73, -6, 12);
        Assert.InRange(Pixels(sheet.GetColumnWidth(4)!.Value) - 84, -6, 12);
        Assert.InRange(Pixels(sheet.GetColumnWidth(5)!.Value) - 41, -6, 12);
    }

    [Fact]
    public void Wrapped_text_and_empty_columns_are_left_alone()
    {
        Worksheet sheet = Sheet(out _);
        sheet["A1"] = Cell.Of("A long text that wraps in its cell").Wrap();
        sheet.SetColumnWidth(2, 30);
        sheet["D1"] = "Short";
        sheet["D2"] = "A good deal longer";

        sheet.AutoFitColumns(0, 3);

        Assert.Null(sheet.GetColumnWidth(0));
        Assert.Equal(30, sheet.GetColumnWidth(2));
        Assert.Equal(SheetWriter.FitWidth("A good deal longer"), sheet.GetColumnWidth(3));
        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.AutoFitColumns(3, 2));
    }

    [Fact]
    public void A_formula_is_measured_by_its_value_and_the_widest_line_counts()
    {
        Worksheet sheet = Sheet(out _);
        sheet["A1"] = Cell.FromFormula("=REPT(\"W\",20)", "WWWWWWWWWWWWWWWWWWWW");
        sheet["B1"] = "Short\nA much longer second line";
        sheet["C1"] = true;
        sheet["D1"] = new string('W', 400);

        sheet.AutoFitColumns();

        Assert.Equal(SheetWriter.FitWidth(new string('W', 20)), sheet.GetColumnWidth(0));
        Assert.Equal(SheetWriter.FitWidth("A much longer second line"), sheet.GetColumnWidth(1));
        Assert.Equal(SheetWriter.FitWidth("TRUE"), sheet.GetColumnWidth(2));
        Assert.Equal(255, sheet.GetColumnWidth(3));
    }

    [Fact]
    public async Task Bold_text_is_wider_and_the_width_is_saved()
    {
        Worksheet sheet = Sheet(out Workbook book);
        sheet["A1"] = Cell.Of("WWWWWWWWWW").Bold();
        sheet["B1"] = "WWWWWWWWWW";

        sheet.AutoFitColumns();
        using MemoryStream file = new();
        await book.SaveAsync(file);

        Assert.True(sheet.GetColumnWidth(0) > sheet.GetColumnWidth(1));
        Assert.Contains("customWidth=\"1\"", TestFiles.ReadPart(file, "xl/worksheets/sheet1.xml"));
        Assert.Empty(TestFiles.Validate(file));
    }
}
