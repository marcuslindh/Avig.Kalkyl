namespace Avig.Kalkyl.Tests;

/// <summary>
/// The charts of an opened file, read and changed where they are. The answer key is Excel 365 via
/// COM: on a file of its own with a column chart and a pie chart, the title, a series and a removed
/// series changed here, with two rows inserted after, gave the same SERIES formulas, values and
/// title (its font kept) as Excel making the same changes itself; the column chart became a line,
/// bar and area chart (ChartType 4, 57 and 1) and the pie a doughnut (-4120), every file opening
/// without repair. Across families, on a file of Excel's with a column, a pie, a 3D column and a combination
/// chart: column to pie gave 5 without axes, pie to column and line 51 and 4 with both axes, the 3D column
/// became 3D line, bar and area (-4101, 60, -4098), the combination became 51 and 57 in every series, and a
/// series made a line or area gave the combination -4111 with series types 51,4 and 1,4.
/// </summary>
public class ChartEditTests
{
    private static async Task<MemoryStream> SaveAsync(Workbook book)
    {
        MemoryStream stream = new();
        await book.SaveAsync(stream);
        stream.Position = 0;

        return stream;
    }

    /// <summary>A file with a column chart of two series and a pie chart on S, opened again; the names of the two charts.</summary>
    private static async Task<(Workbook Book, string Columns, string Pie)> OpenedAsync()
    {
        Workbook book = Workbook.Create();
        Assert.True(book.AddSheet("S").IsSuccess(out Worksheet? sheet));
        string[] months = ["Jan", "Feb", "Mar", "Apr"];

        for (int row = 0; row < 4; row++)
        {
            sheet[row + 1, 0] = months[row];
            sheet[row + 1, 1] = row + 1;
            sheet[row + 1, 2] = 10 * (row + 1);
            sheet[row + 1, 3] = 100 * (row + 1);
        }

        Chart columns = new(ChartType.Column) { Title = "Old title", Series = [new ChartSeries("One", "B2:B5", "A2:A5"), new ChartSeries("Two", "C2:C5", "A2:A5")] };

        Assert.True(sheet.AddChart(columns, "F2:L15").IsSuccess(out _, out _));
        Assert.True(sheet.AddChart(new Chart(ChartType.Pie) { Series = [new ChartSeries("One", "B2:B5", "A2:A5")] }, "F17:L30").IsSuccess(out _, out _));
        using MemoryStream file = await SaveAsync(book);
        Assert.True((await Workbook.OpenAsync(file)).IsSuccess(out Workbook? opened));
        List<DrawingInfo> charts = [.. opened.Sheets[0].Drawings];

        return (opened, charts[0].Name, charts[1].Name);
    }

    private static ChartDetails Read(Worksheet sheet, string name)
    {
        Assert.True(sheet.ReadChart(name).IsSuccess(out ChartDetails? details));

        return details;
    }

    [Fact]
    public async Task The_title_and_the_series_change_and_follow_the_rows_inserted_after()
    {
        (Workbook book, string columns, _) = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];
        ChartDetails before = Read(sheet, columns);
        Assert.Equal("Old title", before.Title);
        Assert.Equal([ChartType.Column], before.Types);
        Assert.Equal(2, before.Series.Count);
        Assert.EndsWith("$B$2:$B$5", before.Series[0].Values, StringComparison.Ordinal);

        Assert.True(sheet.SetChartTitle(columns, "New title").IsSuccess(out _, out _));
        Assert.True(sheet.SetChartSeries(columns, 0, new ChartSeries("New name", "D2:D5", "A2:A5")).IsSuccess(out _, out _));
        Assert.True(sheet.RemoveChartSeries(columns, 1).IsSuccess(out _, out _));
        Assert.True(sheet.InsertRows(0, 2).IsSuccess(out _, out _));

        ChartDetails after = Read(sheet, columns);
        Assert.Equal("New title", after.Title);
        ChartSeriesInfo series = Assert.Single(after.Series);
        Assert.Equal("New name", series.Name);
        Assert.Equal("S!$D$4:$D$7", series.Values.Replace("'", string.Empty, StringComparison.Ordinal));
        Assert.Equal("S!$A$4:$A$7", series.Categories?.Replace("'", string.Empty, StringComparison.Ordinal));

        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        Assert.True((await Workbook.OpenAsync(saved)).IsSuccess(out Workbook? again));
        ChartDetails reopened = Read(again.Sheets[0], columns);
        Assert.Equal(after.Title, reopened.Title);
        Assert.Equal(after.Types, reopened.Types);
        Assert.Equal(after.Series, reopened.Series);
    }

    [Fact]
    public async Task A_series_set_after_rows_were_inserted_stays_where_it_was_set()
    {
        (Workbook book, string columns, _) = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];
        Assert.True(sheet.InsertRows(0, 2).IsSuccess(out _, out _));

        Assert.True(sheet.SetChartSeries(columns, 1, new ChartSeries(null, "D4:D7")).IsSuccess(out _, out _));

        ChartDetails details = Read(sheet, columns);
        Assert.Equal("S!$D$4:$D$7", details.Series[1].Values.Replace("'", string.Empty, StringComparison.Ordinal));
        Assert.Null(details.Series[1].Categories);
        Assert.Null(details.Series[1].Name);
        Assert.EndsWith("$B$4:$B$7", details.Series[0].Values, StringComparison.Ordinal);
        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
    }

    [Fact]
    public async Task The_title_is_taken_away()
    {
        (Workbook book, string columns, _) = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        Assert.True(sheet.SetChartTitle(columns, null).IsSuccess(out _, out _));

        Assert.Null(Read(sheet, columns).Title);
        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string chart = TestFiles.ReadPart(saved, "xl/charts/chart1.xml");
        Assert.DoesNotContain("<c:title>", chart);
        Assert.Contains("<c:autoTitleDeleted val=\"1\" />", chart);
    }

    [Theory]
    [InlineData(ChartType.Line, "<c:lineChart>")]
    [InlineData(ChartType.Bar, "<c:barDir val=\"bar\" />")]
    [InlineData(ChartType.Area, "<c:areaChart>")]
    public async Task A_column_chart_becomes_another_type_in_its_family(ChartType type, string expected)
    {
        (Workbook book, string columns, _) = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        Assert.True(sheet.SetChartType(columns, type).IsSuccess(out _, out _));

        ChartDetails details = Read(sheet, columns);
        Assert.Equal([type], details.Types);
        Assert.Equal(2, details.Series.Count);
        Assert.Equal("Old title", details.Title);
        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        Assert.Contains(expected, TestFiles.ReadPart(saved, "xl/charts/chart1.xml"));
    }

    [Fact]
    public async Task A_pie_becomes_a_doughnut_or_a_column_chart_with_axes_and_back()
    {
        (Workbook book, string columns, string pie) = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        Assert.True(sheet.SetChartType(pie, ChartType.Doughnut).IsSuccess(out _, out _));
        Assert.Equal([ChartType.Doughnut], Read(sheet, pie).Types);
        Assert.True(sheet.SetChartType(pie, ChartType.Line).IsSuccess(out _, out _));
        Assert.True(sheet.SetChartType(columns, ChartType.Pie).IsSuccess(out _, out _));

        Assert.Equal([ChartType.Line], Read(sheet, pie).Types);
        Assert.Equal([ChartType.Pie], Read(sheet, columns).Types);
        Assert.Equal(2, Read(sheet, columns).Series.Count);
        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        string line = TestFiles.ReadPart(saved, "xl/charts/chart2.xml");
        Assert.Contains("<c:catAx>", line);
        Assert.Contains("<c:valAx>", line);
        string pieChart = TestFiles.ReadPart(saved, "xl/charts/chart1.xml");
        Assert.DoesNotContain("<c:catAx>", pieChart);
        Assert.DoesNotContain("<c:axId", pieChart);
    }

    [Fact]
    public async Task A_series_gets_its_own_type_and_the_whole_chart_one_again()
    {
        (Workbook book, string columns, _) = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        Assert.True(sheet.SetChartSeriesType(columns, 1, ChartType.Line).IsSuccess(out _, out _));
        Assert.Equal([ChartType.Column, ChartType.Line], Read(sheet, columns).Types);
        Assert.True(sheet.SetChartSeriesType(columns, 0, ChartType.Area).IsSuccess(out _, out _));
        Assert.Equal([ChartType.Line, ChartType.Area], Read(sheet, columns).Types.Order());
        Assert.Equal(ResultStatus.Invalid, sheet.SetChartSeriesType(columns, 0, ChartType.Bar).Status);
        Assert.Equal(ResultStatus.Invalid, sheet.SetChartSeriesType(columns, 5, ChartType.Line).Status);
        using MemoryStream combined = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(combined));

        Assert.True(sheet.SetChartType(columns, ChartType.Bar).IsSuccess(out _, out _));

        ChartDetails details = Read(sheet, columns);
        Assert.Equal([ChartType.Bar], details.Types);
        Assert.Equal(2, details.Series.Count);
        using MemoryStream saved = await SaveAsync(book);
        Assert.Empty(TestFiles.Validate(saved));
        Assert.Contains("<c:barDir val=\"bar\" />", TestFiles.ReadPart(saved, "xl/charts/chart1.xml"));
    }

    [Fact]
    public async Task What_cannot_be_changed_is_refused()
    {
        (Workbook book, string columns, string pie) = await OpenedAsync();
        Worksheet sheet = book.Sheets[0];

        Assert.Equal(ResultStatus.NotFound, sheet.SetChartTitle("No such chart", "x").Status);
        Assert.Equal(ResultStatus.NotFound, sheet.ReadChart("No such chart").Status);
        Assert.Equal(ResultStatus.Invalid, sheet.SetChartSeries(columns, 2, new ChartSeries(null, "B2:B5")).Status);
        Assert.Equal(ResultStatus.Invalid, sheet.RemoveChartSeries(pie, 0).Status);
        Assert.Equal(ResultStatus.Invalid, sheet.SetChartType(columns, ChartType.Scatter).Status);
    }
}
