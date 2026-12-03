using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl;

/// <summary>
/// A reference to cells: <c>Fx.Ref("B2:B9")</c>, a <see cref="CellAddress"/> or
/// <see cref="CellRange"/>, or what OFFSET, INDEX and INDIRECT give. Made from cells it can be put
/// on another sheet (<see cref="On(string)"/>, which quotes the name as Excel needs), made absolute
/// (<see cref="Absolute"/>), or turned into the spill range of a dynamic array (<see cref="Spill"/>).
/// </summary>
public sealed class FxReference : FxValue
{
    private readonly ReferenceToken? token;
    private readonly bool spill;

    internal FxReference(string text)
        : base(text, FxPrecedence.Atom)
    {
    }

    private FxReference(ReferenceToken token, bool spill)
        : base(Format(token, spill), FxPrecedence.Atom)
    {
        this.token = token;
        this.spill = spill;
    }

    /// <summary>A reference to a cell.</summary>
    /// <param name="cell">The cell.</param>
    public static implicit operator FxReference(CellAddress cell)
    {
        return To(cell);
    }

    /// <summary>A reference to a range.</summary>
    /// <param name="range">The range.</param>
    public static implicit operator FxReference(CellRange range)
    {
        return To(range);
    }

    /// <summary>A reference to a cell.</summary>
    /// <param name="cell">The cell.</param>
    /// <returns>The reference, for example <c>C2</c>.</returns>
    public static FxReference To(CellAddress cell)
    {
        return new FxReference(new ReferenceToken(null, ReferenceKind.Cell, cell.Row, cell.Column, false, false, cell.Row, cell.Column, false, false), false);
    }

    /// <summary>A reference to a range; a range of one cell is that cell.</summary>
    /// <param name="range">The range.</param>
    /// <returns>The reference, for example <c>B2:B9</c>.</returns>
    public static FxReference To(CellRange range)
    {
        ReferenceKind kind = ReferenceKind.Area;

        if (range.First == range.Last)
        {
            kind = ReferenceKind.Cell;
        }

        return new FxReference(new ReferenceToken(null, kind, range.First.Row, range.First.Column, false, false, range.Last.Row, range.Last.Column, false, false), false);
    }

    /// <summary>Whole columns, 0-based: <c>Columns(0, 1)</c> is <c>A:B</c>.</summary>
    /// <param name="first">The first column.</param>
    /// <param name="last">The last column.</param>
    /// <returns>The reference.</returns>
    public static FxReference Columns(int first, int last)
    {
        CheckOrder(first, last, CellAddress.MaxColumns, nameof(last));

        return new FxReference(new ReferenceToken(null, ReferenceKind.Columns, -1, first, false, false, -1, last, false, false), false);
    }

    /// <summary>Whole rows, 0-based: <c>Rows(0, 2)</c> is <c>1:3</c>.</summary>
    /// <param name="first">The first row.</param>
    /// <param name="last">The last row.</param>
    /// <returns>The reference.</returns>
    public static FxReference Rows(int first, int last)
    {
        CheckOrder(first, last, CellAddress.MaxRows, nameof(last));

        return new FxReference(new ReferenceToken(null, ReferenceKind.Rows, first, -1, false, false, last, -1, false, false), false);
    }

    /// <summary>The same cells on another sheet. The name is quoted when Excel needs it ('Sales 2026'!B2).</summary>
    /// <param name="sheet">The sheet's name.</param>
    /// <returns>The reference.</returns>
    public FxReference On(string sheet)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheet);

        if (XlsxWriter.ValidateName(sheet).IsFailure(out string? error, out _) == true)
        {
            throw new ArgumentException(error, nameof(sheet));
        }

        return new FxReference(Cells() with { Sheet = sheet }, spill);
    }

    /// <summary>The same cells on another sheet.</summary>
    /// <param name="sheet">The sheet.</param>
    /// <returns>The reference.</returns>
    public FxReference On(Worksheet sheet)
    {
        ArgumentNullException.ThrowIfNull(sheet);

        return On(sheet.Name);
    }

    /// <summary>Absolute rows and columns ($B$2:$B$9), which stay when the formula is copied.</summary>
    /// <returns>The reference.</returns>
    public FxReference Absolute()
    {
        return new FxReference(Cells() with { FirstRowAbsolute = true, LastRowAbsolute = true, FirstColumnAbsolute = true, LastColumnAbsolute = true }, spill);
    }

    /// <summary>Absolute rows only (B$2:B$9).</summary>
    /// <returns>The reference.</returns>
    public FxReference AbsoluteRows()
    {
        return new FxReference(Cells() with { FirstRowAbsolute = true, LastRowAbsolute = true }, spill);
    }

    /// <summary>Absolute columns only ($B2:$B9).</summary>
    /// <returns>The reference.</returns>
    public FxReference AbsoluteColumns()
    {
        return new FxReference(Cells() with { FirstColumnAbsolute = true, LastColumnAbsolute = true }, spill);
    }

    /// <summary>The range the dynamic array in this cell spilled into, Excel's <c>D1#</c>.</summary>
    /// <returns>The reference.</returns>
    public FxReference Spill()
    {
        ReferenceToken cells = Cells();

        if (cells.Kind != ReferenceKind.Cell)
        {
            throw new InvalidOperationException($"Only a single cell has a spill range; {Text} is not one.");
        }

        return new FxReference(cells, true);
    }

    /// <summary>A reference written as Excel writes it: <c>B2</c>, <c>$B$2:B9</c>, <c>A:C</c>, <c>'Sales 2026'!B2</c>, <c>D1#</c>.</summary>
    internal static FxReference Parse(string reference)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(reference);
        string text = reference.Trim();
        bool spill = text.EndsWith('#') == true;

        if (spill == true)
        {
            text = text[..^1];
        }

        if (FormulaParser.Parse(text).IsSuccess(out Node? node) == false || node is not ReferenceNode parsed || parsed.Reference.Sheet?.Contains(':') == true)
        {
            throw new ArgumentException($"'{reference}' is not a reference to cells, such as B2, B2:B9, A:C or 'Sales 2026'!B2.", nameof(reference));
        }

        FxReference result = new(parsed.Reference, false);

        if (spill == true)
        {
            return result.Spill();
        }

        return result;
    }

    private ReferenceToken Cells()
    {
        if (token is null)
        {
            throw new InvalidOperationException($"{Text} is a function's result; only a reference made from cells can be moved, made absolute or spilled.");
        }

        return token;
    }

    private static string Format(ReferenceToken token, bool spill)
    {
        string text = token.Format();

        if (spill == true)
        {
            return text + "#";
        }

        return text;
    }

    private static void CheckOrder(int first, int last, int count, string name)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(first);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(last, count, name);

        if (last < first)
        {
            throw new ArgumentOutOfRangeException(name, last, "The last must not come before the first.");
        }
    }
}
