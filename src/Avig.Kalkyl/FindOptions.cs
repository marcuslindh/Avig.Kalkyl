namespace Avig.Kalkyl;

/// <summary>What a search looks in, as in Excel's Find and Replace (Look in).</summary>
public enum FindIn
{
    /// <summary>
    /// The cells as the formula bar shows them: a formula with its leading <c>=</c>, as the file
    /// stores it (English function names, commas between arguments), and a constant as entered
    /// (numbers with a point, dates as yyyy-mm-dd, TRUE and FALSE). The only one Replace works in.
    /// </summary>
    Formulas,

    /// <summary>The cells as they show: a formula's result, and a number or date in its number format.</summary>
    Values,

    /// <summary>The text of notes.</summary>
    Notes,

    /// <summary>The text of comment threads, with their replies.</summary>
    Comments,
}

/// <summary>The order a search goes in.</summary>
public enum SearchOrder
{
    /// <summary>Row by row, from left to right.</summary>
    ByRows,

    /// <summary>Column by column, from the top down.</summary>
    ByColumns,
}

/// <summary>
/// How <see cref="Worksheet.FindAll(string, FindOptions?)"/> and <see cref="Worksheet.Replace(string, string, FindOptions?)"/>
/// search, with the options of Excel's Find and Replace. The text searched for takes Excel's
/// wildcards: <c>*</c> for any characters, <c>?</c> for one, and <c>~</c> before either to find it as itself.
/// </summary>
public sealed record FindOptions
{
    /// <summary>The options Excel starts with: in formulas, any part of a cell, without regard to case, by rows.</summary>
    public static FindOptions Default { get; } = new();

    /// <summary>What is searched. Formulas by default.</summary>
    public FindIn LookIn { get; init; } = FindIn.Formulas;

    /// <summary>True to tell upper and lower case apart.</summary>
    public bool MatchCase { get; init; }

    /// <summary>True to find only cells whose whole content matches, not a part of it.</summary>
    public bool MatchEntireCell { get; init; }

    /// <summary>The order the cells are found in.</summary>
    public SearchOrder Order { get; init; } = SearchOrder.ByRows;

    /// <summary>The range to search, or null for the whole sheet.</summary>
    public CellRange? Range { get; init; }
}

/// <summary>A cell found by <see cref="Workbook.FindAll(string, FindOptions?)"/>: its sheet and address.</summary>
/// <param name="Sheet">The sheet.</param>
/// <param name="Cell">The cell.</param>
public sealed record FoundCell(Worksheet Sheet, CellAddress Cell);
