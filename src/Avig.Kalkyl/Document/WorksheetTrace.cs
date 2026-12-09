using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl;

/// <summary>A range on a sheet, such as the cells a formula reads.</summary>
/// <param name="Sheet">The sheet.</param>
/// <param name="Range">The range.</param>
public sealed record SheetRange(Worksheet Sheet, CellRange Range)
{
    /// <summary>The range with its sheet, as a formula writes it: <c>'Q1 Budget'!B2:B9</c>.</summary>
    /// <returns>The reference.</returns>
    public override string ToString()
    {
        return FormulaLexer.QuoteSheet(Sheet.Name) + "!" + Range.ToString();
    }
}

/// <summary>Excel's Trace Precedents and Trace Dependents.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// The ranges a cell's formula reads, as Excel's Trace Precedents: <c>=SUM(B2:B9)*Rate</c> gives
    /// B2:B9 and the cell the name Rate refers to. With <paramref name="direct"/> false, also the
    /// ranges every formula in them reads, level by level, as Excel's Precedents. Ranges on other
    /// sheets are included (Excel's arrow points to a sheet icon). References made while the formula
    /// runs (INDIRECT, OFFSET) cannot be traced, as in Excel. Each call reads every formula of the workbook.
    /// </summary>
    /// <param name="cell">The cell.</param>
    /// <param name="direct">Only the formula's own references.</param>
    /// <returns>The ranges, the formula's own first; empty when the cell has no formula.</returns>
    public IReadOnlyList<SheetRange> Precedents(CellAddress cell, bool direct = true)
    {
        Check(cell.Row, cell.Column);

        return [.. Recalculator.TracePrecedents(Workbook, this, cell.Row, cell.Column, direct).Select(range => new SheetRange(range.Sheet, new CellRange(range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn)))];
    }

    /// <summary>As <see cref="Precedents(CellAddress, bool)"/>, for a cell in A1 notation.</summary>
    /// <param name="cell">The cell, such as <c>D5</c>.</param>
    /// <param name="direct">Only the formula's own references.</param>
    /// <returns>The ranges.</returns>
    public IReadOnlyList<SheetRange> Precedents(string cell, bool direct = true)
    {
        return Precedents(ParseAddress(cell), direct);
    }

    /// <summary>
    /// The formula cells that read a cell, on any sheet, as Excel's Trace Dependents. With
    /// <paramref name="direct"/> false, also every formula that reads them, level by level, as
    /// Excel's Dependents. Each call reads every formula of the workbook.
    /// </summary>
    /// <param name="cell">The cell, with or without a formula of its own.</param>
    /// <param name="direct">Only the formulas that refer to the cell themselves.</param>
    /// <returns>The cells, in sheet, row and column order.</returns>
    public IReadOnlyList<FoundCell> Dependents(CellAddress cell, bool direct = true)
    {
        Check(cell.Row, cell.Column);

        return [.. Recalculator.TraceDependents(Workbook, this, cell.Row, cell.Column, direct).Select(found => new FoundCell(found.Sheet, new CellAddress(found.Row, found.Column)))];
    }

    /// <summary>As <see cref="Dependents(CellAddress, bool)"/>, for a cell in A1 notation.</summary>
    /// <param name="cell">The cell, such as <c>B2</c>.</param>
    /// <param name="direct">Only the formulas that refer to the cell themselves.</param>
    /// <returns>The cells.</returns>
    public IReadOnlyList<FoundCell> Dependents(string cell, bool direct = true)
    {
        return Dependents(ParseAddress(cell), direct);
    }
}
