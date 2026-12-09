namespace Avig.Kalkyl.Tests;

/// <summary>
/// The pictures, charts and shapes of an opened file: listed, moved and taken away. The answer key
/// is Excel 365 via COM: on a file of its own with a chart, a picture and a rectangle, the chart moved
/// and the rectangle taken away here, with two rows inserted after, showed in Excel where expected,
/// the file opening without repair.
/// </summary>
public class DrawingEditTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    private static async Task<Workbook> OpenedAsync()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        sheet["A1"] = "x";
        sheet["B1"] = 1;
        sheet["A2"] = "y";
        sheet["B2"] = 2;
        Assert.True(sheet.AddChart(new Chart(ChartType.Column) { Series = [new ChartSeries("B", "S!B1:B2", "S!A1:A2")] }, "D2:H9").IsSuccess(out _, out _));
        Assert.True(Picture.FromBytes(DrawingTests.Png).IsSuccess(out Picture? picture));
        sheet.AddPicture(picture, "D12:D14");
        Assert.True(sheet.AddShape(new Shape(ShapeKind.Rectangle) { Name = "Box" }, "H2:I3").IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));

        return opened;
    }

    [Fact]
    public async Task The_files_drawings_are_listed_moved_and_taken_away()
    {
        Workbook book = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        List<DrawingInfo> drawings = [.. sheet.Drawings];
        Assert.Equal([DrawingKind.Chart, DrawingKind.Picture, DrawingKind.Shape], drawings.Select(drawing => drawing.Kind));
        Assert.Equal("D2:H9", drawings[0].Area.ToString());
        Assert.Equal("D12:D14", drawings[1].Area.ToString());
        Assert.Equal("Box", drawings[2].Name);
        string chart = drawings[0].Name;

        Assert.True(sheet.MoveDrawing(chart, "J10:N20").IsSuccess(out _, out _));
        Assert.True(sheet.RemoveDrawing("Box").IsSuccess(out _, out _));
        Assert.Equal(ResultStatus.NotFound, sheet.RemoveDrawing("Box").Status);
        Assert.True(sheet.InsertRows(0, 2).IsSuccess(out _, out _));

        drawings = [.. sheet.Drawings];
        Assert.Equal(2, drawings.Count);
        Assert.Equal("J12:N22", drawings[0].Area.ToString());
        Assert.Equal("D14:D16", drawings[1].Area.ToString());

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string part = TestFiles.ReadPart(saved, "xl/drawings/drawing1.xml");
        Assert.DoesNotContain("name=\"Box\"", part);
        Assert.Contains("<xdr:from><xdr:col>9</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>11</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>14</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>22</xdr:row>", part);
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? again));
        Assert.Equal(2, again.Sheets[0].Drawings.Count);
    }

    [Fact]
    public async Task A_drawing_added_here_and_the_files_are_changed_together()
    {
        Workbook book = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];
        Assert.True(sheet.AddShape(new Shape(ShapeKind.Ellipse) { Name = "Ring" }, "K2:L3").IsSuccess(out _, out _));

        Assert.True(sheet.MoveDrawing("Ring", "K5:L6").IsSuccess(out _, out _));
        Assert.True(sheet.RemoveDrawing("Box").IsSuccess(out _, out _));

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string part = TestFiles.ReadPart(saved, "xl/drawings/drawing1.xml");
        Assert.DoesNotContain("name=\"Box\"", part);
        Assert.Contains("name=\"Ring\"", part);
        Assert.Equal("K5:L6", Assert.Single(sheet.Drawings, drawing => drawing.Name == "Ring").Area.ToString());
    }
}
