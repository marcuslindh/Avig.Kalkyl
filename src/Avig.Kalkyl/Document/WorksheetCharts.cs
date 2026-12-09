using System.IO.Compression;
using System.Xml;
using System.Xml.Linq;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;
using Avig.Kalkyl.Reading;

namespace Avig.Kalkyl;

/// <summary>A chart as it is now: its title, the kinds of its chart groups and its series.</summary>
/// <param name="Title">The title's text, a formula (<c>=Sheet!$A$1</c>) for a title from a cell, or null when the chart has no title of its own.</param>
/// <param name="Types">The kind of each chart group: one for most charts, more for a combination chart.</param>
/// <param name="Series">The series, in the order of the chart.</param>
public sealed record ChartDetails(string? Title, IReadOnlyList<ChartType> Types, IReadOnlyList<ChartSeriesInfo> Series);

/// <summary>A series of a chart.</summary>
/// <param name="Name">The name as text, or null.</param>
/// <param name="NameReference">The cell the name comes from (<c>Sheet!$B$1</c>), or null.</param>
/// <param name="Values">The values (the y values of a scatter chart), such as <c>Sheet!$B$2:$B$9</c>.</param>
/// <param name="Categories">The categories (the x values of a scatter chart), or null.</param>
public sealed record ChartSeriesInfo(string? Name, string? NameReference, string Values, string? Categories);

/// <content>The charts of an opened file: read and changed where they are, with their look kept.</content>
public sealed partial class Worksheet
{
    /// <summary>A chart of the opened file on the sheet as it is now, with the changes made since the file was opened.</summary>
    /// <param name="name">The chart's name, as <see cref="Drawings"/> gives it.</param>
    /// <returns>The chart, or NotFound.</returns>
    public Result<ChartDetails> ReadChart(string name)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        if (TryGetFileChart(name, out _, out XElement? chart) == true)
        {
            List<ChartType> types = [];

            foreach (XElement group in ChartParts.Groups(chart))
            {
                if (ChartParts.TryGetType(group, out ChartType type) == true)
                {
                    types.Add(type);
                }
            }

            List<ChartSeriesInfo> series = [.. ChartParts.Series(chart).Select(ChartParts.Describe).Select(item => new ChartSeriesInfo(item.Name, item.NameReference, item.Values, item.Categories))];

            ChartParts.TryGetTitle(chart, out string? title);

            return new ChartDetails(title, types, series);
        }


        return Result<ChartDetails>.NotFound(NoChart(name));
    }

    /// <summary>
    /// Gives a chart of the file another title, keeping the font of the one it has, or takes the
    /// title away (null). A line break in the text starts a new line, as in Excel.
    /// </summary>
    /// <param name="name">The chart's name, as <see cref="Drawings"/> gives it.</param>
    /// <param name="title">The title, or null for none.</param>
    /// <returns>Success, or NotFound.</returns>
    public Result SetChartTitle(string name, string? title)
    {
        if (title is not null)
        {
            DrawingValues.XmlText(title, nameof(title));
        }

        return EditChart(name, part => new ChartEdit(part, ChartEditKind.Title) { Title = title });
    }

    /// <summary>
    /// Points a series of a chart of the file at other cells: its name, values and categories (the
    /// x values of a scatter chart) come from <paramref name="series"/>, its look stays the
    /// chart's. The values are read from the cells when Excel opens the file.
    /// </summary>
    /// <param name="name">The chart's name, as <see cref="Drawings"/> gives it.</param>
    /// <param name="index">The series, 0-based, in the order <see cref="ReadChart(string)"/> gives.</param>
    /// <param name="series">The name and the references; references without a sheet are on this sheet. Its colour and look are not used.</param>
    /// <returns>Success, NotFound, or Invalid when there is no such series.</returns>
    public Result SetChartSeries(string name, int index, ChartSeries series)
    {
        ArgumentNullException.ThrowIfNull(series);

        return EditChart(name, part => new ChartEdit(part, ChartEditKind.Series)
        {
            Index = index,
            SeriesName = series.Name,
            Values = series.Values.ToFormula(Name),
            Categories = series.Categories?.ToFormula(Name),
        });
    }

    /// <summary>Takes a series out of a chart of the file.</summary>
    /// <param name="name">The chart's name, as <see cref="Drawings"/> gives it.</param>
    /// <param name="index">The series, 0-based.</param>
    /// <returns>Success, NotFound, or Invalid when there is no such series or it is the last of its chart type.</returns>
    public Result RemoveChartSeries(string name, int index)
    {
        return EditChart(name, part => new ChartEdit(part, ChartEditKind.RemoveSeries) { Index = index });
    }

    /// <summary>
    /// Makes a chart of the file another type, as Excel's Change Chart Type, keeping its title, legend
    /// and series: column, bar, line, area, pie and doughnut charts change among themselves. Every series
    /// of a combination chart gets the new type. A chart that gets axes gets a category and a value axis
    /// as Excel makes them, and a pie or doughnut loses its axes. A 3D chart stays 3D: it changes among
    /// 3D column, bar, line and area charts, and a 3D pie stays a pie. The series get Excel's own colours
    /// when columns become lines or areas, or the other way round.
    /// </summary>
    /// <param name="name">The chart's name, as <see cref="Drawings"/> gives it.</param>
    /// <param name="type">The new type.</param>
    /// <returns>Success, NotFound, or Invalid for a type or chart this cannot change (scatter, radar, stock …; remove it and add a new one).</returns>
    public Result SetChartType(string name, ChartType type)
    {
        return EditChart(name, part => new ChartEdit(part, ChartEditKind.Type) { Type = type });
    }

    /// <summary>
    /// Gives one series of a chart of the file its own type, as Excel's Change Series Chart Type, which makes
    /// a combination chart: columns with a line, say. The series moves to a group of that type on the same
    /// axes. Excel combines column, line and area series of a 2D chart.
    /// </summary>
    /// <param name="name">The chart's name.</param>
    /// <param name="index">The series, 0-based, in the order <see cref="ReadChart"/> gives them.</param>
    /// <param name="type">Column, Line or Area.</param>
    /// <returns>Success, NotFound, or Invalid for another type, a 3D chart or a chart with other kinds of groups.</returns>
    public Result SetChartSeriesType(string name, int index, ChartType type)
    {
        return EditChart(name, part => new ChartEdit(part, ChartEditKind.SeriesType) { Index = index, Type = type });
    }

    private Result EditChart(string name, Func<string, ChartEdit> make)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        if (TryGetFileChart(name, out string part, out XElement? chart) == false)
        {

            return Result.NotFound(NoChart(name));
        }

        ChartEdit edit = make(part);
        string problem = ChartParts.Check(chart, edit, name);

        if (problem.Length > 0)
        {
            return Result.Invalid(problem);
        }

        Workbook.StructureChanges.Add((this, new FormulaMover.Change(Name, true, 0, 0) { ChartEdit = edit }));
        Workbook.MarkChanged();

        return Result.Success();
    }

    private string NoChart(string name)
    {
        return $"The sheet '{Name}' has no chart named '{name}'.";
    }


    /// <summary>A chart of the opened file by its name on this sheet: its part, and its XML with the changes made since (sheets renamed, rows moved, charts changed).</summary>
    private bool TryGetFileChart(string name, out string part, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out XElement? chart)
    {
        part = string.Empty;
        chart = null;

        if (TryGetFileDrawing(out XElement? drawing, out string drawingPath) == false || Workbook.Package is not byte[] package)
        {
            return false;
        }

        XElement? anchor = drawing.Elements().FirstOrDefault(item => string.Equals(StructureXml.AnchorName(item), name, StringComparison.OrdinalIgnoreCase) == true);
        XElement? reference = StructureXml.AnchorContent(anchor ?? new XElement("none"))?.Descendants().FirstOrDefault(element => element.Name.LocalName == "chart" && element.Parent?.Name.LocalName == "graphicData");
        string? id = (string?)reference?.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName == "id");

        if (id is null)
        {
            return false;
        }

        try
        {
            using ZipArchive archive = new(new MemoryStream(package, false), ZipArchiveMode.Read);
            string? target = null;

            if (XmlParts.TryFindEntry(archive, Ooxml.RelationshipsPath(drawingPath), out ZipArchiveEntry? rels) == true)
            {
                using Stream stream = rels.Open();
                using XmlReader xml = XmlParts.CreateReader(stream);

                while (xml.Read() == true && target is null)
                {
                    if (XmlParts.IsElement(xml, "Relationship") == true && xml.GetAttribute("Id") == id && xml.GetAttribute("TargetMode") is not "External")
                    {
                        target = xml.GetAttribute("Target");
                    }
                }
            }

            if (target is null || XmlParts.TryFindEntry(archive, Ooxml.ResolveTarget(drawingPath, target), out ZipArchiveEntry? entry) == false)
            {
                return false;
            }

            part = entry.FullName.Replace('\\', '/');
            using Stream content = entry.Open();
            using XmlReader reader = XmlParts.CreateReader(content);
            chart = XElement.Load(reader);
        }
        catch (XmlException)
        {
            return false;
        }

        foreach (XElement formula in chart.Descendants().Where(element => element.Name.LocalName == "f" && element.HasElements == false).ToList())
        {
            formula.Value = Workbook.ApplySheetNameChanges(formula.Value);
        }

        StructureXml.MoveChart(chart, Workbook.CurrentStructureChanges(), part);

        return true;
    }
}
