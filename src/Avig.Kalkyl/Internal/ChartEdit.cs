using System.Xml.Linq;

namespace Avig.Kalkyl.Internal;

/// <summary>What a change to a chart of the file does.</summary>
internal enum ChartEditKind
{
    Title,
    Series,
    RemoveSeries,
    Type,
    SeriesType,
}

/// <summary>
/// A change to a chart part of the opened file (its title, a series, its type), kept in the
/// workbook's ordered structure changes so that it is made in turn with the rows and columns
/// inserted and deleted around it: references set here move only with what comes after.
/// </summary>
/// <param name="Part">The chart part, such as <c>xl/charts/chart1.xml</c>.</param>
/// <param name="Kind">What the change does.</param>
internal sealed record ChartEdit(string Part, ChartEditKind Kind)
{
    public string? Title { get; init; }

    public int Index { get; init; }

    public string? SeriesName { get; init; }

    public string Values { get; init; } = string.Empty;

    public string? Categories { get; init; }

    public ChartType Type { get; init; }
}

/// <summary>Reads and changes the XML of a chart part: the title, the series and the type of its chart groups.</summary>
internal static class ChartParts
{
    public const string ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public const string DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";

    private static readonly XNamespace ChartNs = ChartNamespace;
    private static readonly XNamespace DrawingNs = DrawingNamespace;

    /// <summary>The children of a series in the schema's order, over every kind of series.</summary>
    private static readonly string[] SeriesOrder =
    [
        "idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "marker", "explosion", "dPt", "dLbls", "trendline",
        "errBars", "cat", "xVal", "val", "yVal", "shape", "smooth", "bubbleSize", "bubble3D", "extLst",
    ];

    /// <summary>The children of c:chart in the schema's order.</summary>
    private static readonly string[] ChartOrder =
    [
        "title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall", "plotArea", "legend", "plotVisOnly",
        "dispBlanksAs", "showDLblsOverMax", "extLst",
    ];

    /// <summary>The chart groups of a plot area: barChart, lineChart, pie3DChart …</summary>
    public static List<XElement> Groups(XElement root)
    {
        XElement? plotArea = Child(Child(root, "chart"), "plotArea");

        if (plotArea is null)
        {
            return [];
        }

        return [.. plotArea.Elements().Where(element => element.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal) == true)];
    }

    /// <summary>The series of every chart group, in the order of the part.</summary>
    public static List<XElement> Series(XElement root)
    {
        return [.. Groups(root).SelectMany(group => group.Elements().Where(element => element.Name.LocalName == "ser"))];
    }

    /// <summary>The kind of a chart group as a <see cref="ChartType"/>; false for one that has none.</summary>
    public static bool TryGetType(XElement group, out ChartType type)
    {
        type = ChartType.Column;
        string barDirection = (string?)Child(group, "barDir")?.Attribute("val") ?? "col";

        switch (group.Name.LocalName)
        {
            case "barChart" or "bar3DChart":
                type = ChartType.Column;

                if (barDirection == "bar")
                {
                    type = ChartType.Bar;
                }

                return true;
            case "lineChart" or "line3DChart":
                type = ChartType.Line;

                return true;
            case "areaChart" or "area3DChart":
                type = ChartType.Area;

                return true;
            case "pieChart" or "pie3DChart":
                type = ChartType.Pie;

                return true;
            case "doughnutChart":
                type = ChartType.Doughnut;

                return true;
            case "scatterChart":
                type = ChartType.Scatter;

                return true;
            case "bubbleChart":
                type = ChartType.Bubble;

                return true;
            case "radarChart":
                type = ChartType.Radar;

                return true;
            case "stockChart":
                type = ChartType.Stock;

                return true;
            case "surfaceChart" or "surface3DChart":
                type = ChartType.Surface;

                return true;
            case "ofPieChart":
                type = ChartType.PieOfPie;

                if ((string?)Child(group, "ofPieType")?.Attribute("val") == "bar")
                {
                    type = ChartType.BarOfPie;
                }

                return true;
            default:
                return false;
        }
    }

    /// <summary>The title as text: the rich text's runs, or the formula of a title from a cell; false when the chart has none of its own.</summary>
    public static bool TryGetTitle(XElement root, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out string? title)
    {
        title = null;
        XElement? text = Child(Child(Child(root, "chart"), "title"), "tx");

        if (text is null)
        {
            return false;
        }

        if (Child(Child(text, "strRef"), "f") is XElement formula)
        {
            title = "=" + formula.Value;

            return true;
        }

        title = string.Join("\n", text.Descendants().Where(element => element.Name.LocalName == "p").Select(paragraph => string.Concat(paragraph.Descendants().Where(element => element.Name.LocalName == "t").Select(element => element.Value))));

        return true;
    }

    /// <summary>A series' name (its text, or the formula of a name from a cell), its values and its categories (x values).</summary>
    public static (string? Name, string? NameReference, string Values, string? Categories) Describe(XElement series)
    {
        string? name = null;
        string? nameReference = null;
        XElement? text = Child(series, "tx");

        if (Child(Child(text, "strRef"), "f") is XElement nameFormula)
        {
            nameReference = nameFormula.Value;
        }
        else if (Child(text, "v") is XElement literal)
        {
            name = literal.Value;
        }

        string values = Reference(Child(series, "val") ?? Child(series, "yVal")) ?? string.Empty;
        string? categories = Reference(Child(series, "cat") ?? Child(series, "xVal"));

        return (name, nameReference, values, categories);
    }

    /// <summary>Makes a change; the caller has checked with <see cref="Check"/> that it can be made.</summary>
    public static void Apply(XElement root, ChartEdit edit)
    {
        switch (edit.Kind)
        {
            case ChartEditKind.Title:
                SetTitle(root, edit.Title);

                break;
            case ChartEditKind.Series:
                SetSeries(Series(root)[edit.Index], edit);

                break;
            case ChartEditKind.RemoveSeries:
                Series(root)[edit.Index].Remove();

                break;
            case ChartEditKind.Type:
                SetType(root, edit.Type);

                break;
            case ChartEditKind.SeriesType:
                SetSeriesType(root, edit.Index, edit.Type);

                break;
        }
    }

    /// <summary>Why a change cannot be made to the chart as it is, or an empty string.</summary>
    public static string Check(XElement root, ChartEdit edit, string chartName)
    {
        List<XElement> series = Series(root);

        if (edit.Kind is ChartEditKind.Series or ChartEditKind.RemoveSeries or ChartEditKind.SeriesType && (edit.Index < 0 || edit.Index >= series.Count))
        {
            return $"The chart '{chartName}' has {series.Count} series, numbered from 0; there is no series {edit.Index}.";
        }

        if (edit.Kind == ChartEditKind.RemoveSeries && series.Count == 1)
        {
            return $"Series {edit.Index} is the only one of the chart '{chartName}'; remove the chart instead.";
        }

        if (edit.Kind == ChartEditKind.RemoveSeries && series[edit.Index].Parent!.Elements(series[edit.Index].Name).Count() == 1)
        {
            return $"Series {edit.Index} is the only one of its chart type in the chart '{chartName}', which Excel does not keep without a series.";
        }

        if (edit.Kind == ChartEditKind.SeriesType)
        {
            return CheckSeriesType(root, edit, chartName, series);
        }

        if (edit.Kind != ChartEditKind.Type)
        {
            return string.Empty;
        }

        List<XElement> groups = Groups(root);
        List<ChartType> types = [];

        foreach (XElement group in groups)
        {
            if (TryGetType(group, out ChartType found) == false || Family(found) == 0)
            {
                return $"The chart '{chartName}' has a {group.Name.LocalName}, whose type cannot be changed here: column, bar, line, area, pie and doughnut charts can. Remove it and add a new one.";
            }

            types.Add(found);
        }

        if (groups.Count == 0)
        {
            return $"The chart '{chartName}' has no chart type to change.";
        }

        if (Family(edit.Type) == 0)
        {
            return $"The chart '{chartName}' cannot become a {edit.Type} chart here: column, bar, line, area, pie and doughnut charts change among themselves. Remove it and add a new one.";
        }

        if (groups.Any(IsThreeD) == true)
        {
            if (groups.Count > 1 || Family(types[0]) != Family(edit.Type) || edit.Type == ChartType.Doughnut)
            {
                return $"The chart '{chartName}' is three-dimensional: it changes among 3D column, bar, line and area charts, and a 3D pie stays a pie (Excel has no 3D doughnut).";
            }
        }

        return string.Empty;
    }

    /// <summary>Why one series cannot get its own type: only the column, line and area charts of a 2D chart combine.</summary>
    private static string CheckSeriesType(XElement root, ChartEdit edit, string chartName, List<XElement> series)
    {
        if (edit.Index < 0 || edit.Index >= series.Count)
        {
            return $"The chart '{chartName}' has {series.Count} series, numbered from 0; there is no series {edit.Index}.";
        }

        bool combines = edit.Type is ChartType.Column or ChartType.Line or ChartType.Area;

        foreach (XElement group in Groups(root))
        {
            combines &= IsThreeD(group) == false && TryGetType(group, out ChartType found) == true && found is ChartType.Column or ChartType.Line or ChartType.Area;
        }

        if (combines == false)
        {
            return $"A series of the chart '{chartName}' cannot become a {edit.Type} series: Excel combines column, line and area series of a 2D chart on the same axes.";
        }

        return string.Empty;
    }

    private static bool IsThreeD(XElement group)
    {
        return group.Name.LocalName.Contains("3D", StringComparison.Ordinal) == true;
    }

    /// <summary>1 for the charts with a category and a value axis, 2 for pie and doughnut, 0 for the rest.</summary>
    private static int Family(ChartType type)
    {
        return type switch
        {
            ChartType.Column or ChartType.Bar or ChartType.Line or ChartType.Area => 1,
            ChartType.Pie or ChartType.Doughnut => 2,
            _ => 0,
        };
    }

    private static void SetTitle(XElement root, string? title)
    {
        XElement chart = Child(root, "chart")!;
        XElement? existing = Child(chart, "title");
        XElement? deleted = Child(chart, "autoTitleDeleted");

        if (title is null)
        {
            existing?.Remove();

            if (deleted is null)
            {
                deleted = new XElement(ChartNs + "autoTitleDeleted");
                Insert(chart, deleted, ChartOrder);
            }

            deleted.SetAttributeValue("val", "1");

            return;
        }

        if (existing is null)
        {
            existing = new XElement(ChartNs + "title", new XElement(ChartNs + "overlay", new XAttribute("val", "0")));
            Insert(chart, existing, ChartOrder);
        }

        deleted?.SetAttributeValue("val", "0");

        // The first run's look and the first paragraph's stay, so that the title keeps its font.
        XElement? oldParagraph = existing.Descendants(DrawingNs + "p").FirstOrDefault();
        XElement? paragraphProperties = oldParagraph?.Element(DrawingNs + "pPr");
        XElement? runProperties = oldParagraph?.Descendants(DrawingNs + "rPr").FirstOrDefault();
        XElement? body = Child(Child(Child(existing, "tx"), "rich"), "bodyPr");
        XElement? list = Child(Child(Child(existing, "tx"), "rich"), "lstStyle");
        XElement rich = new(ChartNs + "rich", new XElement(body ?? new XElement(DrawingNs + "bodyPr")), new XElement(list ?? new XElement(DrawingNs + "lstStyle")));

        foreach (string line in title.Replace("\r\n", "\n", StringComparison.Ordinal).Split('\n'))
        {
            XElement run = new(DrawingNs + "r");

            if (runProperties is not null)
            {
                run.Add(new XElement(runProperties));
            }

            run.Add(new XElement(DrawingNs + "t", line));
            XElement paragraph = new(DrawingNs + "p");

            if (paragraphProperties is not null)
            {
                paragraph.Add(new XElement(paragraphProperties));
            }

            paragraph.Add(run);
            rich.Add(paragraph);
        }

        Child(existing, "tx")?.Remove();
        existing.AddFirst(new XElement(ChartNs + "tx", rich));
    }

    private static void SetSeries(XElement series, ChartEdit edit)
    {
        Child(series, "tx")?.Remove();

        if (edit.SeriesName is not null)
        {
            Insert(series, new XElement(ChartNs + "tx", new XElement(ChartNs + "v", edit.SeriesName)), SeriesOrder);
        }

        bool scatter = Child(series, "xVal") is not null || Child(series, "yVal") is not null || series.Parent?.Name.LocalName is "scatterChart" or "bubbleChart";
        string valuesName = "val";
        string categoriesName = "cat";

        if (scatter == true)
        {
            valuesName = "yVal";
            categoriesName = "xVal";
        }

        XElement? oldCategories = Child(series, categoriesName);
        string categoriesKind = "strRef";

        if (scatter == true || Child(oldCategories, "numRef") is not null)
        {
            categoriesKind = "numRef";
        }

        Child(series, valuesName)?.Remove();
        oldCategories?.Remove();

        if (edit.Categories is not null)
        {
            Insert(series, new XElement(ChartNs + categoriesName, new XElement(ChartNs + categoriesKind, new XElement(ChartNs + "f", edit.Categories))), SeriesOrder);
        }

        Insert(series, new XElement(ChartNs + valuesName, new XElement(ChartNs + "numRef", new XElement(ChartNs + "f", edit.Values))), SeriesOrder);
    }

    /// <summary>
    /// Makes the chart another type, as Excel's Change Chart Type for the whole chart: the series of
    /// every group (of a combination chart too) go into one group of the new kind, and the axes follow:
    /// a pie or doughnut has none, a chart that gets them gets a category and a value axis as Excel
    /// makes them, and axes no group uses any more go. A 3D chart stays 3D. The series' own colours go
    /// back to Excel's when the kind of group changes, since a fill of a column is not the line of a line chart.
    /// </summary>
    private static void SetType(XElement root, ChartType type)
    {
        List<XElement> groups = Groups(root);
        XElement first = groups[0];
        XElement plotArea = first.Parent!;
        bool threeD = IsThreeD(first);
        TryGetType(first, out ChartType current);

        // Only the bar direction changes: the group stays as it is.
        if (groups.Count == 1 && first.Name.LocalName is "barChart" or "bar3DChart" && type is ChartType.Column or ChartType.Bar)
        {
            if (current != type)
            {
                Child(first, "barDir")!.SetAttributeValue("val", BarDirection(type));
                SwapAxisPositions(first);
            }

            return;
        }

        List<XElement> axisIds = [.. first.Elements(ChartNs + "axId")];

        if (Family(type) == 2)
        {
            axisIds = [];
        }
        else if (axisIds.Count == 0)
        {
            axisIds = AddAxes(plotArea, threeD);
        }

        if (threeD == true && type == ChartType.Line && axisIds.Count == 2)
        {
            axisIds.Add(AddSeriesAxis(plotArea, axisIds));
        }

        XElement changed = BuildGroup(type, threeD, first, [.. groups.SelectMany(group => group.Elements(ChartNs + "ser"))], axisIds);
        first.ReplaceWith(changed);

        foreach (XElement other in groups.Skip(1))
        {
            other.Remove();
        }

        RemoveUnusedAxes(plotArea);

        if ((current == ChartType.Bar) != (type == ChartType.Bar) && axisIds.Count > 0)
        {
            SwapAxisPositions(changed);
        }
    }

    /// <summary>
    /// Gives one series its own type, as Excel's Change Series Chart Type: it moves to a group of that kind
    /// on the same axes (a new one after its group when there is none), and a group left without series goes.
    /// </summary>
    private static void SetSeriesType(XElement root, int index, ChartType type)
    {
        XElement series = Series(root)[index];
        XElement group = series.Parent!;
        string element = GroupElement(type, false);
        TryGetType(group, out ChartType current);

        if (current == type)
        {
            return;
        }

        List<string> axes = [.. group.Elements(ChartNs + "axId").Select(axis => (string?)axis.Attribute("val") ?? string.Empty)];
        XElement? target = Groups(root).FirstOrDefault(candidate => candidate.Name.LocalName == element && candidate.Elements(ChartNs + "axId").Select(axis => (string?)axis.Attribute("val") ?? string.Empty).SequenceEqual(axes) == true);
        series.Remove();

        if (target is null)
        {
            target = BuildGroup(type, false, group, [series], [.. group.Elements(ChartNs + "axId").Select(axis => new XElement(axis))]);
            group.AddAfterSelf(target);
        }
        else
        {
            XElement moved = ChangedSeries(series, element);
            XElement? last = target.Elements(ChartNs + "ser").LastOrDefault() ?? Child(target, "varyColors");

            if (last is null)
            {
                target.AddFirst(moved);
            }
            else
            {
                last.AddAfterSelf(moved);
            }
        }

        if (group.Elements(ChartNs + "ser").Any() == false)
        {
            group.Remove();
        }
    }

    private static string GroupElement(ChartType type, bool threeD)
    {
        string element = type switch
        {
            ChartType.Column or ChartType.Bar => "barChart",
            ChartType.Line => "lineChart",
            ChartType.Area => "areaChart",
            ChartType.Pie => "pieChart",
            _ => "doughnutChart",
        };

        if (threeD == true)
        {
            return element.Replace("Chart", "3DChart", StringComparison.Ordinal);
        }

        return element;
    }

    /// <summary>
    /// A chart group of a kind with series and axes, the settings of the group it replaces kept where the
    /// new kind has them (stacking, the first slice's angle, data labels), the rest as Excel makes them.
    /// </summary>
    private static XElement BuildGroup(ChartType type, bool threeD, XElement old, List<XElement> series, List<XElement> axisIds)
    {
        string element = GroupElement(type, threeD);
        string grouping = (string?)Child(old, "grouping")?.Attribute("val") ?? "standard";
        XElement? labels = Child(old, "dLbls");
        string? firstSlice = (string?)Child(old, "firstSliceAng")?.Attribute("val");
        XElement changed = new(ChartNs + element);

        if (element is "barChart" or "bar3DChart")
        {
            string barGrouping = grouping switch
            {
                "stacked" or "percentStacked" => grouping,
                _ => "clustered",
            };

            // A 3D column chart with a depth axis is a standard one: its series stand one behind the other.
            if (threeD == true && axisIds.Count == 3 && barGrouping == "clustered")
            {
                barGrouping = "standard";
            }

            changed.Add(new XElement(ChartNs + "barDir", new XAttribute("val", BarDirection(type))));
            changed.Add(new XElement(ChartNs + "grouping", new XAttribute("val", barGrouping)));
        }
        else if (element is "lineChart" or "areaChart" or "line3DChart" or "area3DChart")
        {
            changed.Add(new XElement(ChartNs + "grouping", new XAttribute("val", grouping switch { "stacked" or "percentStacked" => grouping, _ => "standard" })));
        }

        // Pie and doughnut charts colour each point; the others colour each series.
        string varyColors = "0";

        if (Family(type) == 2)
        {
            varyColors = "1";
        }

        changed.Add(new XElement(ChartNs + "varyColors", new XAttribute("val", varyColors)));
        string seriesKind = element.Replace("3D", string.Empty, StringComparison.Ordinal);

        foreach (XElement item in series)
        {
            if (item.Parent?.Name.LocalName.Replace("3D", string.Empty, StringComparison.Ordinal) == seriesKind)
            {
                changed.Add(new XElement(item));
            }
            else
            {
                changed.Add(ChangedSeries(item, seriesKind));
            }
        }

        if (labels is not null)
        {
            XElement copied = new(labels);
            copied.Descendants(ChartNs + "dLblPos").Remove();
            changed.Add(copied);
        }

        switch (element)
        {
            case "barChart":
                changed.Add(new XElement(ChartNs + "gapWidth", new XAttribute("val", "150")));

                if (grouping is "stacked" or "percentStacked")
                {
                    changed.Add(new XElement(ChartNs + "overlap", new XAttribute("val", "100")));
                }

                break;
            case "bar3DChart":
                changed.Add(new XElement(ChartNs + "gapWidth", new XAttribute("val", "150")));
                changed.Add(new XElement(ChartNs + "shape", new XAttribute("val", "box")));

                break;
            case "lineChart":
                changed.Add(new XElement(ChartNs + "marker", new XAttribute("val", "1")));

                break;
            case "pieChart" or "doughnutChart":
                changed.Add(new XElement(ChartNs + "firstSliceAng", new XAttribute("val", firstSlice ?? "0")));

                if (element == "doughnutChart")
                {
                    changed.Add(new XElement(ChartNs + "holeSize", new XAttribute("val", "50")));
                }

                break;
        }

        changed.Add(axisIds);

        return changed;
    }

    /// <summary>A category and a value axis as Excel makes them for a chart that had none, after the groups of the plot area; their ids.</summary>
    private static List<XElement> AddAxes(XElement plotArea, bool threeD)
    {
        string category = NewAxisId(plotArea, 0);
        string value = NewAxisId(plotArea, 1);
        XElement lastGroup = plotArea.Elements().Last(element => element.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal) == true);
        XElement categoryAxis = new(ChartNs + "catAx",
            new XElement(ChartNs + "axId", new XAttribute("val", category)),
            new XElement(ChartNs + "scaling", new XElement(ChartNs + "orientation", new XAttribute("val", "minMax"))),
            new XElement(ChartNs + "delete", new XAttribute("val", "0")),
            new XElement(ChartNs + "axPos", new XAttribute("val", "b")),
            new XElement(ChartNs + "numFmt", new XAttribute("formatCode", "General"), new XAttribute("sourceLinked", "1")),
            new XElement(ChartNs + "majorTickMark", new XAttribute("val", "none")),
            new XElement(ChartNs + "minorTickMark", new XAttribute("val", "none")),
            new XElement(ChartNs + "tickLblPos", new XAttribute("val", "nextTo")),
            new XElement(ChartNs + "crossAx", new XAttribute("val", value)),
            new XElement(ChartNs + "crosses", new XAttribute("val", "autoZero")),
            new XElement(ChartNs + "auto", new XAttribute("val", "1")),
            new XElement(ChartNs + "lblAlgn", new XAttribute("val", "ctr")),
            new XElement(ChartNs + "lblOffset", new XAttribute("val", "100")),
            new XElement(ChartNs + "noMultiLvlLbl", new XAttribute("val", "0")));
        XElement valueAxis = new(ChartNs + "valAx",
            new XElement(ChartNs + "axId", new XAttribute("val", value)),
            new XElement(ChartNs + "scaling", new XElement(ChartNs + "orientation", new XAttribute("val", "minMax"))),
            new XElement(ChartNs + "delete", new XAttribute("val", "0")),
            new XElement(ChartNs + "axPos", new XAttribute("val", "l")),
            new XElement(ChartNs + "majorGridlines"),
            new XElement(ChartNs + "numFmt", new XAttribute("formatCode", "General"), new XAttribute("sourceLinked", "1")),
            new XElement(ChartNs + "majorTickMark", new XAttribute("val", "none")),
            new XElement(ChartNs + "minorTickMark", new XAttribute("val", "none")),
            new XElement(ChartNs + "tickLblPos", new XAttribute("val", "nextTo")),
            new XElement(ChartNs + "crossAx", new XAttribute("val", category)),
            new XElement(ChartNs + "crosses", new XAttribute("val", "autoZero")),
            new XElement(ChartNs + "crossBetween", new XAttribute("val", "between")));
        lastGroup.AddAfterSelf(categoryAxis, valueAxis);

        return [new XElement(ChartNs + "axId", new XAttribute("val", category)), new XElement(ChartNs + "axId", new XAttribute("val", value))];
    }

    /// <summary>The depth axis a 3D line chart needs, after the other axes; its id.</summary>
    private static XElement AddSeriesAxis(XElement plotArea, List<XElement> axisIds)
    {
        string id = NewAxisId(plotArea, 2);
        string value = (string?)axisIds[1].Attribute("val") ?? string.Empty;
        XElement axis = new(ChartNs + "serAx",
            new XElement(ChartNs + "axId", new XAttribute("val", id)),
            new XElement(ChartNs + "scaling", new XElement(ChartNs + "orientation", new XAttribute("val", "minMax"))),
            new XElement(ChartNs + "delete", new XAttribute("val", "1")),
            new XElement(ChartNs + "axPos", new XAttribute("val", "b")),
            new XElement(ChartNs + "majorTickMark", new XAttribute("val", "out")),
            new XElement(ChartNs + "minorTickMark", new XAttribute("val", "none")),
            new XElement(ChartNs + "tickLblPos", new XAttribute("val", "nextTo")),
            new XElement(ChartNs + "crossAx", new XAttribute("val", value)),
            new XElement(ChartNs + "crosses", new XAttribute("val", "autoZero")));
        XElement last = plotArea.Elements().Last(element => element.Name.LocalName is "catAx" or "valAx" or "dateAx" or "serAx" || element.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal) == true);
        last.AddAfterSelf(axis);

        return new XElement(ChartNs + "axId", new XAttribute("val", id));
    }

    /// <summary>An axis id the plot area does not use, in the range Excel takes its ids from.</summary>
    private static string NewAxisId(XElement plotArea, int offset)
    {
        HashSet<string> used = [.. plotArea.Descendants().Where(element => element.Name.LocalName is "axId" or "crossAx").Select(element => (string?)element.Attribute("val") ?? string.Empty)];
        long id = 1_400_000_000 + (offset * 1_000);

        while (used.Contains(id.ToString(System.Globalization.CultureInfo.InvariantCulture)) == true)
        {
            id++;
        }

        return id.ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    /// <summary>Takes away the axes no chart group of the plot area points to any more.</summary>
    private static void RemoveUnusedAxes(XElement plotArea)
    {
        HashSet<string> used = [.. plotArea.Elements().Where(element => element.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal) == true).SelectMany(group => group.Elements(ChartNs + "axId")).Select(axis => (string?)axis.Attribute("val") ?? string.Empty)];

        foreach (XElement axis in plotArea.Elements().Where(element => element.Name.LocalName is "catAx" or "valAx" or "dateAx" or "serAx").ToList())
        {
            if (used.Contains((string?)Child(axis, "axId")?.Attribute("val") ?? string.Empty) == false)
            {
                axis.Remove();
            }
        }
    }

    private static string BarDirection(ChartType type)
    {
        if (type == ChartType.Bar)
        {
            return "bar";
        }

        return "col";
    }

    /// <summary>A series for another kind of group: only the children both kinds take, and a line without markers for a line chart.</summary>
    private static XElement ChangedSeries(XElement series, string group)
    {
        HashSet<string> kept = ["idx", "order", "tx", "dLbls", "trendline", "errBars", "cat", "val", "extLst"];

        if (group is "pieChart" or "doughnutChart")
        {
            kept = ["idx", "order", "tx", "spPr", "explosion", "dPt", "dLbls", "cat", "val", "extLst"];
        }

        XElement changed = new(series.Name, series.Elements().Where(child => kept.Contains(child.Name.LocalName) == true));

        foreach (XElement position in changed.Descendants(ChartNs + "dLblPos").ToList())
        {
            position.Remove();
        }

        if (group == "barChart")
        {
            Insert(changed, new XElement(ChartNs + "invertIfNegative", new XAttribute("val", "0")), SeriesOrder);
        }
        else if (group == "lineChart")
        {
            Insert(changed, new XElement(ChartNs + "marker", new XElement(ChartNs + "symbol", new XAttribute("val", "none"))), SeriesOrder);
            Insert(changed, new XElement(ChartNs + "smooth", new XAttribute("val", "0")), SeriesOrder);
        }

        return changed;
    }

    /// <summary>A bar chart's category axis is on the left and its value axis at the bottom; a column chart's the other way.</summary>
    private static void SwapAxisPositions(XElement group)
    {
        XElement? plotArea = group.Parent;

        if (plotArea is null)
        {
            return;
        }

        foreach (XElement position in plotArea.Elements().Where(axis => axis.Name.LocalName is "catAx" or "valAx" or "dateAx").Select(axis => Child(axis, "axPos")).OfType<XElement>())
        {
            string swapped = (string?)position.Attribute("val") switch
            {
                "b" => "l",
                "l" => "b",
                "t" => "r",
                "r" => "t",
                string other => other,
                null => "b",
            };

            position.SetAttributeValue("val", swapped);
        }
    }

    private static string? Reference(XElement? data)
    {
        return data?.Elements().Where(element => element.Name.LocalName is "numRef" or "strRef" or "multiLvlStrRef").Select(reference => Child(reference, "f")?.Value).FirstOrDefault();
    }

    /// <summary>Puts a child in its place by the schema's order: before the first sibling that comes after it.</summary>
    private static void Insert(XElement parent, XElement child, string[] order)
    {
        int rank = Array.IndexOf(order, child.Name.LocalName);
        XElement? before = parent.Elements().FirstOrDefault(sibling => Array.IndexOf(order, sibling.Name.LocalName) > rank);

        if (before is null)
        {
            parent.Add(child);
        }
        else
        {
            before.AddBeforeSelf(child);
        }
    }

    private static XElement? Child(XElement? parent, string localName)
    {
        return parent?.Elements().FirstOrDefault(element => element.Name.LocalName == localName);
    }
}
