using System.Text.RegularExpressions;

namespace Avig.Kalkyl;

/// <summary>What the totals row of a table shows under a column, as in Excel's drop-down in that row.</summary>
public enum TotalsFunction
{
    /// <summary>Nothing.</summary>
    None,

    /// <summary>The sum, <c>SUBTOTAL(109, …)</c>.</summary>
    Sum,

    /// <summary>The mean, <c>SUBTOTAL(101, …)</c>.</summary>
    Average,

    /// <summary>The number of values that are not blank, <c>SUBTOTAL(103, …)</c>.</summary>
    Count,

    /// <summary>The number of numbers, <c>SUBTOTAL(102, …)</c>.</summary>
    CountNumbers,

    /// <summary>The largest number, <c>SUBTOTAL(104, …)</c>.</summary>
    Max,

    /// <summary>The smallest number, <c>SUBTOTAL(105, …)</c>.</summary>
    Min,

    /// <summary>The sample standard deviation, <c>SUBTOTAL(107, …)</c>.</summary>
    StandardDeviation,

    /// <summary>The sample variance, <c>SUBTOTAL(110, …)</c>.</summary>
    Variance,
}

/// <summary>Excel's built-in table styles, as on the Table Design tab. <see cref="Medium2"/> is the one Excel picks.</summary>
public enum TableStyle
{
    /// <summary>No style: the cells keep their own formatting.</summary>
    None,

#pragma warning disable CS1591 // The names are Excel's own: TableStyleLight1 and so on.
    Light1, Light2, Light3, Light4, Light5, Light6, Light7, Light8, Light9, Light10, Light11, Light12, Light13, Light14,
    Light15, Light16, Light17, Light18, Light19, Light20, Light21,
    Medium1, Medium2, Medium3, Medium4, Medium5, Medium6, Medium7, Medium8, Medium9, Medium10, Medium11, Medium12, Medium13,
    Medium14, Medium15, Medium16, Medium17, Medium18, Medium19, Medium20, Medium21, Medium22, Medium23, Medium24, Medium25,
    Medium26, Medium27, Medium28,
    Dark1, Dark2, Dark3, Dark4, Dark5, Dark6, Dark7, Dark8, Dark9, Dark10, Dark11,
#pragma warning restore CS1591
}

/// <summary>
/// An Excel table (Insert, Table): a block of cells with a name, a heading row, filter buttons, a
/// style and, if asked for, a totals row. Formulas can refer to it by name, as
/// <c>Sales[Amount]</c>, and so can <see cref="Fx.Table(string)"/> and a pivot table's source.
/// Added with <see cref="Worksheet.AddTable(Table, CellRange)"/>.
/// </summary>
public sealed partial class Table
{
    private string totalsLabel = "Total";

    /// <summary>Creates a table definition.</summary>
    /// <param name="name">
    /// The name formulas use: a letter, an underscore or a backslash first, then letters, digits,
    /// periods and underscores, at most 255 characters, and not something that reads as a cell
    /// (A1, R1C1) or as R or C.
    /// </param>
    public Table(string name)
    {
        if (TryValidateName(name, out string? error) == false)
        {
            throw new ArgumentException(error, nameof(name));
        }

        Name = name;
    }

    /// <summary>The name formulas use.</summary>
    public string Name { get; }

    /// <summary>The style. <see cref="TableStyle.Medium2"/> unless set.</summary>
    public TableStyle Style { get; init; } = TableStyle.Medium2;

    /// <summary>
    /// True (the default) when the first row of the range holds the headings; false makes Excel's
    /// headings Column1, Column2 … that the sheet does not show.
    /// </summary>
    public bool HeaderRow { get; init; } = true;

    /// <summary>Filter buttons in the heading row. True unless set; a table without a heading row has none.</summary>
    public bool FilterButtons { get; init; } = true;

    /// <summary>Every other row shaded. True unless set.</summary>
    public bool BandedRows { get; init; } = true;

    /// <summary>Every other column shaded.</summary>
    public bool BandedColumns { get; init; }

    /// <summary>The first column emphasized.</summary>
    public bool FirstColumn { get; init; }

    /// <summary>The last column emphasized.</summary>
    public bool LastColumn { get; init; }

    /// <summary>
    /// The totals row: a function per heading. When it has any, the table gets a totals row under
    /// its data, with <see cref="TotalsLabel"/> in the first column unless that column has a function.
    /// </summary>
    public IDictionary<string, TotalsFunction> Totals { get; } = new Dictionary<string, TotalsFunction>(StringComparer.OrdinalIgnoreCase);

    /// <summary>The text in the first column of the totals row. "Total" unless set.</summary>
    public string TotalsLabel
    {
        get => totalsLabel;
        init
        {
            ArgumentNullException.ThrowIfNull(value);
            totalsLabel = value;
        }
    }

    /// <summary>The totals row is shown when a column has a function.</summary>
    internal bool HasTotalsRow => Totals.Values.Any(function => function != TotalsFunction.None);

    /// <summary>The style's name in the file: TableStyleMedium2, or null for none.</summary>
    internal string? StyleName
    {
        get
        {
            if (Style == TableStyle.None)
            {
                return null;
            }

            return "TableStyle" + Style.ToString();
        }
    }

    /// <summary>Whether a name can be a table's name, and why not.</summary>
    internal static bool TryValidateName(string? name, out string? error)
    {
        error = null;

        if (string.IsNullOrEmpty(name) == true || name.Length > 255)
        {
            error = "A table name holds 1 to 255 characters.";

            return false;
        }

        if (NamePattern().IsMatch(name) == false)
        {
            error = $"'{name}' cannot be a table name: it must start with a letter, an underscore or a backslash, and hold only letters, digits, periods and underscores.";

            return false;
        }

        if (name.Length == 1 && (name[0] is 'R' or 'r' or 'C' or 'c'))
        {
            error = $"'{name}' cannot be a table name: Excel reads R and C as the current row and column.";

            return false;
        }

        if (CellLikePattern().IsMatch(name) == true || RowColumnPattern().IsMatch(name) == true)
        {
            error = $"'{name}' cannot be a table name: it reads as a cell reference.";

            return false;
        }

        return true;
    }

    [GeneratedRegex(@"^[\p{L}_\\][\p{L}\p{N}._]*$")]
    private static partial Regex NamePattern();

    [GeneratedRegex(@"^[A-Za-z]{1,3}[0-9]+$")]
    private static partial Regex CellLikePattern();

    [GeneratedRegex(@"^[Rr][0-9]*[Cc][0-9]*$")]
    private static partial Regex RowColumnPattern();
}

/// <summary>An Excel table in a workbook.</summary>
/// <param name="Name">Its name.</param>
/// <param name="Sheet">The sheet it is on.</param>
/// <param name="Range">Its cells, the heading and totals rows included.</param>
/// <param name="Columns">The headings.</param>
public sealed record TableInfo(string Name, string Sheet, CellRange Range, IReadOnlyList<string> Columns);
