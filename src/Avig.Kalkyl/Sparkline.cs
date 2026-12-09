using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

/// <summary>The kind of sparkline, as on Excel's Insert tab.</summary>
public enum SparklineType
{
    /// <summary>A line through the values.</summary>
    Line,

    /// <summary>A column per value.</summary>
    Column,

    /// <summary>A block up for a positive value and down for a negative one; the size does not count.</summary>
    WinLoss,
}

/// <summary>How a sparkline shows an empty cell in its data.</summary>
public enum SparklineEmptyCells
{
    /// <summary>A gap; Excel's default.</summary>
    Gap,

    /// <summary>As zero.</summary>
    Zero,

    /// <summary>The line goes straight on to the next value (line sparklines).</summary>
    Connect,
}

/// <summary>Where the vertical axis of each sparkline in a group starts or ends.</summary>
public enum SparklineScale
{
    /// <summary>Each sparkline from its own values; Excel's default.</summary>
    Individual,

    /// <summary>The same for every sparkline in the group, from all their values.</summary>
    Group,
}

/// <summary>
/// A group of sparklines: small charts in cells, one per row (or column) of the data, as Insert,
/// Sparklines makes them. Added with <see cref="Worksheet.AddSparklines(Sparklines, CellRange)"/> or
/// <see cref="SheetWriter.AddSparklines(Sparklines, CellRange)"/>. The colours are Excel's
/// own unless set.
/// </summary>
public sealed record Sparklines
{
    private readonly string color = "#376092";
    private readonly string negativeColor = "#D00000";
    private readonly string axisColor = "#000000";
    private readonly string markerColor = "#D00000";
    private readonly string firstColor = "#D00000";
    private readonly string lastColor = "#D00000";
    private readonly string highColor = "#D00000";
    private readonly string lowColor = "#D00000";
    private readonly double lineWeight = 0.75;
    private readonly SparklineType type;
    private readonly string data = string.Empty;
    private readonly SheetReference reference;

    /// <summary>Creates a group of sparklines.</summary>
    /// <param name="type">Line, column or win/loss.</param>
    /// <param name="data">The values: <c>B2:M5</c>, or on another sheet <c>'Sales 2026'!B2:M5</c>. Each row (or column) is one sparkline.</param>
    public Sparklines(SparklineType type, string data)
    {
        Type = type;
        Data = data;
    }

    /// <summary>Line, column or win/loss.</summary>
    public SparklineType Type
    {
        get => type;
        init
        {
            if (Enum.IsDefined(value) == false)
            {
                throw new ArgumentOutOfRangeException(nameof(Type), value, "Not a sparkline type.");
            }

            type = value;
        }
    }

    /// <summary>The values, as given: <c>B2:M5</c> or <c>'Sales 2026'!B2:M5</c>. Change it with <c>with</c> to give a group other data.</summary>
    public string Data
    {
        get => data;
        init
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(value, nameof(Data));
            reference = SheetReference.Parse(value, nameof(Data));
            data = value;
        }
    }

    /// <summary>The colour of the line or the columns, as <c>#RRGGBB</c>.</summary>
    public string Color { get => color; init => color = DrawingValues.Color(value, nameof(Color)); }

    /// <summary>The colour of negative points, when <see cref="ShowNegative"/> is set.</summary>
    public string NegativeColor { get => negativeColor; init => negativeColor = DrawingValues.Color(value, nameof(NegativeColor)); }

    /// <summary>The colour of the horizontal axis, when <see cref="ShowAxis"/> is set.</summary>
    public string AxisColor { get => axisColor; init => axisColor = DrawingValues.Color(value, nameof(AxisColor)); }

    /// <summary>The colour of the markers, when <see cref="ShowMarkers"/> is set.</summary>
    public string MarkerColor { get => markerColor; init => markerColor = DrawingValues.Color(value, nameof(MarkerColor)); }

    /// <summary>The colour of the first point, when <see cref="ShowFirst"/> is set.</summary>
    public string FirstColor { get => firstColor; init => firstColor = DrawingValues.Color(value, nameof(FirstColor)); }

    /// <summary>The colour of the last point, when <see cref="ShowLast"/> is set.</summary>
    public string LastColor { get => lastColor; init => lastColor = DrawingValues.Color(value, nameof(LastColor)); }

    /// <summary>The colour of the highest point, when <see cref="ShowHigh"/> is set.</summary>
    public string HighColor { get => highColor; init => highColor = DrawingValues.Color(value, nameof(HighColor)); }

    /// <summary>The colour of the lowest point, when <see cref="ShowLow"/> is set.</summary>
    public string LowColor { get => lowColor; init => lowColor = DrawingValues.Color(value, nameof(LowColor)); }

    /// <summary>A marker on every point (line sparklines).</summary>
    public bool ShowMarkers { get; init; }

    /// <summary>The highest point in <see cref="HighColor"/>.</summary>
    public bool ShowHigh { get; init; }

    /// <summary>The lowest point in <see cref="LowColor"/>.</summary>
    public bool ShowLow { get; init; }

    /// <summary>The first point in <see cref="FirstColor"/>.</summary>
    public bool ShowFirst { get; init; }

    /// <summary>The last point in <see cref="LastColor"/>.</summary>
    public bool ShowLast { get; init; }

    /// <summary>Negative points in <see cref="NegativeColor"/>.</summary>
    public bool ShowNegative { get; init; }

    /// <summary>The horizontal axis, at zero.</summary>
    public bool ShowAxis { get; init; }

    /// <summary>Values in hidden rows and columns are shown too.</summary>
    public bool ShowHidden { get; init; }

    /// <summary>The thickness of the line in points, 0 to 1584. 0.75 unless set.</summary>
    public double LineWeight
    {
        get => lineWeight;
        init
        {
            if (double.IsFinite(value) == false || value < 0 || value > 1584)
            {
                throw new ArgumentOutOfRangeException(nameof(LineWeight), value, "A sparkline's line is 0 to 1584 points thick.");
            }

            lineWeight = value;
        }
    }

    /// <summary>How an empty cell in the data is shown. A gap unless set.</summary>
    public SparklineEmptyCells EmptyCells { get; init; }

    /// <summary>Where the vertical axis starts when <see cref="Minimum"/> is not set.</summary>
    public SparklineScale MinimumScale { get; init; }

    /// <summary>Where the vertical axis ends when <see cref="Maximum"/> is not set.</summary>
    public SparklineScale MaximumScale { get; init; }

    /// <summary>A fixed start of the vertical axis for every sparkline in the group, or null.</summary>
    public double? Minimum { get; init; }

    /// <summary>A fixed end of the vertical axis for every sparkline in the group, or null.</summary>
    public double? Maximum { get; init; }

    internal SheetReference Reference => reference;
}

/// <summary>
/// A sparkline group a sheet has, the file's own or one added, as <see cref="Worksheet.SparklineGroups"/>
/// gives it: its settings and the sparkline of each cell.
/// </summary>
/// <param name="Sparklines">
/// The type, colours and other settings, and as <see cref="Sparklines.Data"/> the block of cells all the
/// sparklines show (the first one's data when they are not one block). A colour of the theme is read as
/// the theme's colour with its tint. Change it with <c>with</c> and give it to
/// <see cref="Worksheet.SetSparklines(int, Sparklines)"/>.
/// </param>
/// <param name="Cells">Each sparkline: its cell and the data it shows.</param>
public sealed record SparklineGroupInfo(Sparklines Sparklines, IReadOnlyList<SparklineCell> Cells)
{
    /// <summary>The block of cells the sparklines are in.</summary>
    public CellRange Location
    {
        get
        {
            int top = Cells.Min(cell => cell.Cell.Row);
            int left = Cells.Min(cell => cell.Cell.Column);
            int bottom = Cells.Max(cell => cell.Cell.Row);
            int right = Cells.Max(cell => cell.Cell.Column);

            return new CellRange(new CellAddress(top, left), new CellAddress(bottom, right));
        }
    }

    /// <summary>Whether the group is of the file, rather than added here.</summary>
    public bool FromFile { get; init; }
}

/// <summary>One sparkline of a group: the cell it is drawn in and the data it shows.</summary>
/// <param name="Cell">The cell.</param>
/// <param name="Data">The data, with its sheet, such as <c>Data!B2:M2</c>.</param>
public sealed record SparklineCell(CellAddress Cell, string Data);
