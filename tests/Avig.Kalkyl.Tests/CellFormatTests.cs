namespace Avig.Kalkyl.Tests;

/// <summary>
/// Borders, strikethrough, double underline, indent, text rotation, shrink to fit and patterned
/// fills. The answer key is the styles.xml Excel 365 wrote via COM for the same formats; Excel read
/// back the same line styles, weights, colours and formats from the file written here as from its own.
/// </summary>
public class CellFormatTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private static readonly CellBorder Mixed = new()
    {
        Left = new BorderLine(BorderStyle.Dashed),
        Right = new BorderLine(BorderStyle.DashDot),
        Top = new BorderLine(BorderStyle.Medium),
        Bottom = new BorderLine(BorderStyle.DoubleLine, "#FF0000"),
    };

    [Fact]
    public async Task Formats_are_written_as_Excel_writes_them_and_read_back()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["B2"] = Cell.Of("thin").Border(CellBorder.All(BorderStyle.Thin));
        sheet["B4"] = Cell.Of("mixed").Border(Mixed);
        sheet["B6"] = Cell.Of("diagonal").Border(new CellBorder { Top = new BorderLine(BorderStyle.Dotted), Bottom = new BorderLine(BorderStyle.Thick), Diagonal = new BorderLine(BorderStyle.Thin), DiagonalUp = true, DiagonalDown = true });
        sheet["D2"] = Cell.Of("strike").Strikethrough();
        sheet["D3"] = Cell.Of("indent").WithStyle(new Style { Indent = 2 });
        sheet["D4"] = Cell.Of("rotated").WithStyle(new Style { TextRotation = 45 });
        sheet["D5"] = Cell.Of("shrink").WithStyle(new Style { ShrinkToFit = true });
        sheet["D6"] = Cell.Of("pattern").WithStyle(new Style { Pattern = CellPattern.DarkGrid, PatternColor = "#FF0000", Background = "#FFFF00" });
        sheet["D7"] = Cell.Of("double").WithStyle(new Style { DoubleUnderline = true });
        sheet["D8"] = Cell.Of("vertical").WithStyle(new Style { VerticalText = true });
        sheet["D9"] = Cell.Of("down").WithStyle(new Style { TextRotation = -30 });

        using MemoryStream file = await SaveAsync(book);

        Assert.Empty(TestFiles.Validate(file));
        string styles = TestFiles.ReadPart(file, "xl/styles.xml");

        // Excel's own XML for the same formats.
        Assert.Contains("<border><left style=\"thin\"><color indexed=\"64\"/></left><right style=\"thin\"><color indexed=\"64\"/></right><top style=\"thin\"><color indexed=\"64\"/></top><bottom style=\"thin\"><color indexed=\"64\"/></bottom><diagonal/></border>", styles);
        Assert.Contains("<border><left style=\"dashed\"><color indexed=\"64\"/></left><right style=\"dashDot\"><color indexed=\"64\"/></right><top style=\"medium\"><color indexed=\"64\"/></top><bottom style=\"double\"><color rgb=\"FFFF0000\"/></bottom><diagonal/></border>", styles);
        Assert.Contains("<border diagonalUp=\"1\" diagonalDown=\"1\"><left/><right/><top style=\"dotted\"><color indexed=\"64\"/></top><bottom style=\"thick\"><color indexed=\"64\"/></bottom><diagonal style=\"thin\"><color indexed=\"64\"/></diagonal></border>", styles);
        Assert.Contains("<fill><patternFill patternType=\"darkGrid\"><fgColor rgb=\"FFFF0000\"/><bgColor rgb=\"FFFFFF00\"/></patternFill></fill>", styles);
        Assert.Contains("<font><strike /><sz val=\"11\" />", styles);
        Assert.Contains("<font><u val=\"double\" /><sz val=\"11\" />", styles);
        Assert.Contains("<alignment horizontal=\"left\" indent=\"2\" />", styles);
        Assert.Contains("<alignment textRotation=\"45\" />", styles);
        Assert.Contains("<alignment shrinkToFit=\"1\" />", styles);
        Assert.Contains("<alignment textRotation=\"255\" />", styles);
        Assert.Contains("<alignment textRotation=\"120\" />", styles);
        Assert.Contains("applyBorder=\"1\"", styles);

        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        Worksheet read = opened.Sheets[0];
        Assert.Equal(CellBorder.All(BorderStyle.Thin), read["B2"].Style.Border);
        Assert.Equal(Mixed, read["B4"].Style.Border);
        Assert.True(read["B6"].Style.Border!.DiagonalUp);
        Assert.True(read["D2"].Style.Strikethrough);
        Assert.Equal(2, read["D3"].Style.Indent);
        Assert.Equal(45, read["D4"].Style.TextRotation);
        Assert.True(read["D5"].Style.ShrinkToFit);
        Assert.Equal(CellPattern.DarkGrid, read["D6"].Style.Pattern);
        Assert.Equal("#FF0000", read["D6"].Style.PatternColor);
        Assert.Equal("#FFFF00", read["D6"].Style.Background);
        Assert.True(read["D7"].Style.DoubleUnderline);
        Assert.False(read["D7"].Style.Underline);
        Assert.True(read["D8"].Style.VerticalText);
        Assert.Equal(-30, read["D9"].Style.TextRotation);
        Assert.Null(read["A1"].Style.Border);
    }

    [Fact]
    public async Task The_writer_and_named_styles_take_borders_too()
    {
        NamedStyle boxed = new("Boxed", new Style { Border = CellBorder.All(BorderStyle.Medium, ThemeColors.Accent1), Strikethrough = true });

        await using MemoryStream file = await TestFiles.WriteAsync(async writer =>
        {
            SheetWriter sheet = await TestFiles.AddSheetAsync(writer, "S");
            await sheet.WriteRowAsync([Cell.Of("under").Border(CellBorder.Under(BorderStyle.DoubleLine)), Cell.Of("boxed").Named(boxed), Cell.Of("heading over").Named(NamedStyle.Heading1).Border(CellBorder.Under(BorderStyle.Thin))]);
        });

        Assert.Empty(TestFiles.Validate(file));
        string styles = TestFiles.ReadPart(file, "xl/styles.xml");
        Assert.Contains("<bottom style=\"double\"><color indexed=\"64\"/></bottom>", styles);
        Assert.Contains("<left style=\"medium\"><color theme=\"4\"/></left>", styles);
        Assert.Contains("<cellStyle name=\"Boxed\"", styles);
    }

    [Fact]
    public void Formats_Excel_cannot_store_are_programming_errors()
    {
        Assert.Throws<ArgumentOutOfRangeException>(() => new Style { Indent = 251 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new Style { TextRotation = 91 });
        Assert.Throws<ArgumentOutOfRangeException>(() => new BorderLine((BorderStyle)99));
        Assert.Throws<ArgumentException>(() => new BorderLine(BorderStyle.Thin, "red"));
        Assert.Equal("#00FF00", new BorderLine(BorderStyle.Thin, "00ff00").Color);
    }
}
