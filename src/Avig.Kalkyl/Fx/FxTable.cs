namespace Avig.Kalkyl;

/// <summary>
/// An Excel table, to build structured references from: <c>Fx.Table("Sales")["Amount"]</c> is
/// <c>Sales[Amount]</c>. The table itself, where a reference is wanted, is its data
/// (<c>Sales</c>). Column names are escaped as Excel writes them (<c>Sales['#Items]</c>).
/// </summary>
public sealed class FxTable
{
    internal FxTable(string name)
    {
        Name = name;
    }

    /// <summary>The table's name.</summary>
    public string Name { get; }

    /// <summary>The data of the table, every column: <c>Sales</c>.</summary>
    public FxReference Data => new(Name);

    /// <summary>Every cell of the table, headings and totals included: <c>Sales[#All]</c>.</summary>
    public FxReference All => new(Name + "[#All]");

    /// <summary>The heading row: <c>Sales[#Headers]</c>.</summary>
    public FxReference Headers => new(Name + "[#Headers]");

    /// <summary>The totals row: <c>Sales[#Totals]</c>.</summary>
    public FxReference Totals => new(Name + "[#Totals]");

    /// <summary>The data of a column: <c>Sales[Amount]</c>.</summary>
    /// <param name="column">The heading.</param>
    /// <returns>The reference.</returns>
    public FxReference this[string column] => Column(column);

    /// <summary>The table's data, where a reference is wanted.</summary>
    /// <param name="table">The table.</param>
    public static implicit operator FxReference(FxTable table)
    {
        ArgumentNullException.ThrowIfNull(table);

        return table.Data;
    }

    /// <summary>The data of a column: <c>Sales[Amount]</c>.</summary>
    /// <param name="column">The heading.</param>
    /// <returns>The reference.</returns>
    public FxReference Column(string column)
    {
        return new FxReference(Name + "[" + Quote(column, false) + "]");
    }

    /// <summary>The data of the columns from one heading to another: <c>Sales[[Jan]:[Mar]]</c>.</summary>
    /// <param name="first">The first heading.</param>
    /// <param name="last">The last heading.</param>
    /// <returns>The reference.</returns>
    public FxReference Columns(string first, string last)
    {
        return new FxReference(Name + "[" + Quote(first, true) + ":" + Quote(last, true) + "]");
    }

    /// <summary>The cell of a column in the formula's own row, Excel's <c>[@Amount]</c>: <c>Sales[[#This Row],[Amount]]</c>.</summary>
    /// <param name="column">The heading.</param>
    /// <returns>The reference.</returns>
    public FxReference ThisRow(string column)
    {
        return new FxReference(Name + "[[#This Row]," + Quote(column, true) + "]");
    }

    /// <summary>The heading cell of a column: <c>Sales[[#Headers],[Amount]]</c>.</summary>
    /// <param name="column">The heading.</param>
    /// <returns>The reference.</returns>
    public FxReference Header(string column)
    {
        return new FxReference(Name + "[[#Headers]," + Quote(column, true) + "]");
    }

    /// <summary>The totals cell of a column: <c>Sales[[#Totals],[Amount]]</c>.</summary>
    /// <param name="column">The heading.</param>
    /// <returns>The reference.</returns>
    public FxReference Total(string column)
    {
        return new FxReference(Name + "[[#Totals]," + Quote(column, true) + "]");
    }

    /// <inheritdoc/>
    public override string ToString()
    {
        return Name;
    }

    /// <summary>
    /// A column as an item of a structured reference: ' [ ] # escaped with an apostrophe, and in
    /// brackets of its own when it is one of several. Excel writes a column alone in single brackets
    /// whatever else it holds (Sales[Unit Price], Sales[a,b]; checked via COM 2026-12-03).
    /// </summary>
    private static string Quote(string column, bool bracketed)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(column);

        if (column.Length > 255)
        {
            throw new ArgumentException("A table heading holds at most 255 characters.", nameof(column));
        }

        string escaped = Internal.TableRegistry.EscapeColumn(column);

        if (bracketed == true)
        {
            return "[" + escaped + "]";
        }

        return escaped;
    }
}
