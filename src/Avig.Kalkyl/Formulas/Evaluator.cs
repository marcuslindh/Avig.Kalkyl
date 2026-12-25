using System.Runtime.CompilerServices;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl.Formulas;

/// <summary>Reads a formula cell that may still be waiting for its new value.</summary>
internal delegate bool PendingCellReader(Worksheet sheet, int row, int column, out Value value);

/// <summary>What the cell of a spilled array gives while its formula may still be waiting.</summary>
internal enum SpilledCell
{
    /// <summary>The value in it.</summary>
    Stored,

    /// <summary>The formula was calculated just now, so the cell is read again.</summary>
    ReadAgain,

    /// <summary>Nothing: the formula that fills the cell is the one being calculated.</summary>
    Blank,
}

/// <summary>
/// Where a formula is evaluated: the sheet and cell it belongs to (row and column 0-based), the
/// names LET and LAMBDA have given so far, and, for a cell of a shared formula evaluated with the
/// first cell's parsed formula, how far its relative references move (see <see cref="SharedOrigin"/>).
/// </summary>
internal readonly record struct EvaluationContext(Worksheet Sheet, int Row, int Column, LocalScope? Locals = null, int RowShift = 0, int ColumnShift = 0)
{
    /// <summary>The context for a formula of its own (a defined name, INDIRECT's text): nothing moves.</summary>
    public EvaluationContext Unshifted => this with { RowShift = 0, ColumnShift = 0 };
}

/// <summary>
/// Evaluates parsed formulas against a workbook. Cell values come from the document model; a
/// formula cell that the current recalculation has not reached yet is evaluated on demand
/// through <see cref="PendingCell"/>.
/// </summary>
internal sealed class Evaluator
{
    private const int MaxNameDepth = 32;

    /// <summary>
    /// The functions that can give an array. A formula that calls one is written as a dynamic
    /// array formula even when its result is one value; otherwise Excel takes it for an older
    /// formula and shows it as =@REGEXEXTRACT(…), intersected.
    /// </summary>
    /// <summary>
    /// The functions that give one of their arguments back. Lifted, they pair an argument that is
    /// an array with the arrays they are lifted over (IF(A1:A3>0, B1:B3, C1:C3)); any other function
    /// that gives an array for one item gives its first value there, as Excel does.
    /// </summary>
    private static readonly HashSet<string> PassThroughFunctions = new(StringComparer.Ordinal)
    {
        "IF", "IFS", "IFERROR", "IFNA", "CHOOSE", "SWITCH",
    };

    /// <summary>The functions that give a reference: lifted, they would give an array of references, which Excel does not have (#CALC!).</summary>
    private static readonly HashSet<string> ReferenceFunctions = new(StringComparer.Ordinal)
    {
        "OFFSET", "INDIRECT",
    };

    /// <summary>Whether a function gives one of its arguments back, as IF does.</summary>
    public static bool IsPassThrough(string name)
    {
        return PassThroughFunctions.Contains(name);
    }

    private static readonly HashSet<string> ArrayFunctions = new(StringComparer.Ordinal)
    {
        "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "RANDARRAY", "VSTACK", "HSTACK", "TAKE", "DROP",
        "CHOOSECOLS", "CHOOSEROWS", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND", "TEXTSPLIT",
        "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE", "GROUPBY", "PIVOTBY", "MAP", "SCAN", "BYROW", "BYCOL",
        "MAKEARRAY", "TRANSPOSE", "MMULT", "MINVERSE", "MUNIT", "FREQUENCY", "LINEST", "LOGEST", "TREND",
        "GROWTH", "MODE.MULT",
    };

    /// <summary>
    /// How deep LAMBDA calls may go. A LAMBDA in a defined name can call itself (recursion is how
    /// Excel loops without MAP); the stack check in <see cref="Evaluate"/> is the real limit, this
    /// one keeps an endless recursion short.
    /// </summary>
    private const int MaxCallDepth = 1024;

    private int callDepth;

    private readonly Dictionary<(string Name, int Scope), Node?> nameCache = [];
    private int nameDepth;

    public Evaluator(Workbook workbook, DateTime now)
    {
        Workbook = workbook;
        Now = now;
    }

    public Workbook Workbook { get; }

    /// <summary>The moment NOW() and TODAY() return, fixed for one recalculation so every cell agrees.</summary>
    public DateTime Now { get; }

    public bool Uses1904 => Workbook.Uses1904Dates;

    /// <summary>How text is read as numbers and dates: the workbook's date system and culture.</summary>
    public TextConversion Conversion => new(Workbook.Uses1904Dates, Workbook.Culture);

    /// <summary>Asked for a formula cell's value when it may not be calculated yet; false means "use the stored value".</summary>
    public PendingCellReader? PendingCell { get; set; }

    /// <summary>
    /// Asked, when a cell a dynamic array spilled into is read, to calculate the array's formula
    /// (the anchor) first if it is waiting; the answer is what the cell then gives.
    /// </summary>
    public Func<Worksheet, int, int, SpilledCell>? SpillPending { get; set; }

    /// <summary>
    /// Set when the formula being evaluated worked on arrays: an operator on ranges or arrays, or
    /// a LAMBDA called. Such a formula is written as a dynamic array formula even when its result
    /// is one value, as Excel writes SUM(A1:A5*B1:B5), so that Excel does not intersect it.
    /// </summary>
    public bool ArrayUsed { get; set; }

    /// <summary>
    /// Set while a dynamic array formula is evaluated. A function that wants a single value and
    /// gets an array or a range is then called once for each item, and gives an array
    /// (SUMIFS(B:B, A:A, D1#)); in an older formula the range is intersected with the formula's row.
    /// </summary>
    public bool Lifting { get; set; }

    /// <summary>Functions that were called but do not exist; they evaluate to #NAME?.</summary>
    public HashSet<string> UnknownFunctions { get; } = new(StringComparer.Ordinal);

    /// <summary>Stops an evaluation that takes too long; checked at every node of the formula.</summary>
    public CancellationToken CancellationToken { get; init; }

    public Value Evaluate(Node node, EvaluationContext context)
    {
        CancellationToken.ThrowIfCancellationRequested();

        // The parser limits nesting, but defined names, INDIRECT and formula cells calculated on
        // demand can still lead deeper. A stack overflow cannot be caught and ends the process,
        // so the formula fails instead while there is stack left.
        if (RuntimeHelpers.TryEnsureSufficientExecutionStack() == false)
        {
            return Value.Calc;
        }

        try
        {
            return EvaluateNode(node, context);
        }
        catch (ArrayTooLargeException)
        {
            // KalkylLimits.MaxArrayCells: the array would not fit, as a number too large is #NUM!.
            return Value.Num;
        }
    }

    private Value EvaluateNode(Node node, EvaluationContext context)
    {
        switch (node)
        {
            case LiteralNode literal:
                return literal.Value;

            case ReferenceNode reference:
                return Resolve(reference.Reference, context);

            case NameNode name:
                return EvaluateNameNode(name.Name, context);

            case FunctionNode function:
                return Call(function, context);

            case CallNode call:
                return CallValue(call, context);

            case StructuredNode structured:
                return StructuredReferences.Resolve(structured.Text, context, Workbook.Pivots.Loaded.TableDefinitions);

            case UnaryNode unary:
                return Unary(unary, context);

            case PercentNode percent:
                return Map(Evaluate(percent.Operand, context), context, value => Arithmetic(value, Value.FromNumber(100), "/"));

            case BinaryNode binary:
                return Binary(binary, context);

            case ArrayNode array:
                return ToArray(array);

            case MissingNode:
                return Value.Blank;

            default:
                return Value.ValueError;
        }
    }

    /// <summary>A cell's value as the formula engine sees it: dates are serial numbers.</summary>
    public Value CellValue(Worksheet sheet, int row, int column)
    {
        if (sheet.TryGetEntry(row, column, out CellEntry? entry) == false)
        {
            return Value.Blank;
        }

        return EntryValue(sheet, row, column, entry);
    }

    public Value FromCellValue(CellValue value)
    {
        switch (value.Kind)
        {
            case CellKind.Number:
                value.TryGetNumber(out double number);

                return Value.FromNumber(number);

            case CellKind.Text:
                value.TryGetText(out string? text);

                return Value.FromText(text!);

            case CellKind.Bool:
                value.TryGetBool(out bool flag);

                return Value.FromBool(flag);

            case CellKind.Date:
                value.TryGetDate(out DateTime date);

                return Value.FromNumber(ExcelDate.ToSerial(date, Uses1904));

            case CellKind.Error:
                value.TryGetError(out string? code);

                return Value.Error(code!);

            default:
                return Value.Blank;
        }
    }

    /// <summary>
    /// Turns a reference into a single value. A one-cell reference gives that cell. A wider one
    /// gives the cell in the formula's own row or column (Excel's implicit intersection), or
    /// #VALUE! when there is none. An array gives its first item.
    /// </summary>
    public Value Dereference(Value value, EvaluationContext context)
    {
        if (value.Kind == ValueKind.Array)
        {
            if (value.Array!.Rows > 0 && value.Array.Columns > 0)
            {
                return value.Array[0, 0];
            }

            return Value.ValueError;
        }

        if (value.Kind != ValueKind.Reference)
        {
            return value;
        }

        RangeReference range = value.Reference!;

        if (range.IsSingleCell == true)
        {
            return CellValue(range.Sheet, range.FirstRow, range.FirstColumn);
        }

        bool sameSheet = ReferenceEquals(range.Sheet, context.Sheet);

        if (sameSheet == true && range.FirstColumn == range.LastColumn && context.Row >= range.FirstRow && context.Row <= range.LastRow)
        {
            return CellValue(range.Sheet, context.Row, range.FirstColumn);
        }

        if (sameSheet == true && range.FirstRow == range.LastRow && context.Column >= range.FirstColumn && context.Column <= range.LastColumn)
        {
            return CellValue(range.Sheet, range.FirstRow, context.Column);
        }

        return Value.ValueError;
    }

    /// <summary>
    /// True when a range is so much larger than the rows its sheet holds that walking those rows
    /// is cheaper than visiting every position. One value in XFD1048576 makes the used area of
    /// A:XFD 17 billion positions. For a range about the size of the sheet both ways cost the
    /// same (measured), and a small range at the end of a long sheet is quicker position by position.
    /// </summary>
    public static bool PreferStored(Worksheet sheet, long area)
    {
        return area > 4_096 && area > 8L * (sheet.RowEntries.Count + 1);
    }

    /// <summary>
    /// The cells the sheet holds inside a range with their values, row by row and left to
    /// right, as the dense walk visits them, but without looking each one up again.
    /// </summary>
    public IEnumerable<(int Row, int Column, Value Value)> StoredValues(Worksheet sheet, int firstRow, int lastRow, int firstColumn, int lastColumn)
    {
        foreach ((int row, RowEntry entry) in sheet.RowEntries.Between(firstRow, lastRow))
        {
            CancellationToken.ThrowIfCancellationRequested();

            foreach ((int column, CellEntry cell) in entry.Cells.Between(firstColumn, lastColumn))
            {
                yield return (row, column, EntryValue(sheet, row, column, cell));
            }
        }
    }

    /// <summary>As <see cref="CellValue(Worksheet, int, int)"/>, for a cell already in hand.</summary>
    private Value EntryValue(Worksheet sheet, int row, int column, CellEntry entry)
    {
        Cell cell = entry.Cell;

        if (cell.Formula is not null && PendingCell is not null && PendingCell(sheet, row, column, out Value pending) == true)
        {
            return pending;
        }

        // A cell of a spilled array: its anchor may be about to spill something else into it.
        if (entry.SpillAnchor is (int anchorRow, int anchorColumn) && SpillPending is not null)
        {
            SpilledCell given = SpillPending(sheet, anchorRow, anchorColumn);

            if (given == SpilledCell.Blank)
            {
                return Value.Blank;
            }

            if (given == SpilledCell.ReadAgain)
            {
                if (sheet.TryGetEntry(row, column, out CellEntry? again) == false)
                {
                    return Value.Blank;
                }

                return FromCellValue(again.Cell.Value);
            }
        }

        return FromCellValue(cell.Value);
    }

    /// <summary>A reference or array as an array of values; a scalar becomes a 1×1 array. Whole columns stop at the last used row.</summary>
    public ValueArray ToValueArray(Value value)
    {
        if (value.Kind == ValueKind.Array)
        {
            return value.Array!;
        }

        if (value.Kind == ValueKind.Reference)
        {
            RangeReference range = value.Reference!;
            int rows = Math.Max(0, range.UsedLastRow - range.FirstRow + 1);
            int columns = Math.Max(0, range.UsedLastColumn - range.FirstColumn + 1);

            if (range.LastRow < CellAddress.MaxRows - 1)
            {
                rows = range.Rows;
            }

            if (range.LastColumn < CellAddress.MaxColumns - 1)
            {
                columns = range.Columns;
            }

            ValueArray array = new(rows, columns);

            for (int row = 0; row < rows; row++)
            {
                CancellationToken.ThrowIfCancellationRequested();

                for (int column = 0; column < columns; column++)
                {
                    array[row, column] = CellValue(range.Sheet, range.FirstRow + row, range.FirstColumn + column);
                }
            }

            return array;
        }

        ValueArray single = new(1, 1);
        single[0, 0] = value;

        return single;
    }

    public bool TryGetSheet(string? name, Worksheet current, out Worksheet sheet)
    {
        sheet = current;

        if (name is null)
        {
            return true;
        }

        Worksheet? found = Workbook.Sheets.FirstOrDefault(candidate => string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase) == true);

        if (found is null)
        {
            return false;
        }

        sheet = found;

        return true;
    }

    /// <summary>
    /// A name in a formula: a name LET or LAMBDA gave, else a defined name, else a built-in
    /// function written without its parentheses, which is the function as a value (GROUPBY(…, SUM)).
    /// </summary>
    private Value EvaluateNameNode(string name, EvaluationContext context)
    {
        if (LocalScope.TryFind(context.Locals, name, out Value local) == true)
        {
            return local;
        }

        if (TryGetName(name, context.Sheet, out _) == true)
        {
            return EvaluateName(name, context);
        }

        // A table name alone stands for the table's data.
        if (Workbook.Pivots.Loaded.TableDefinitions.TryGetValue(name, out TableDefinition? table) == true)
        {
            return StructuredReferences.Whole(table);
        }

        string function = FunctionName(name);

        if (FunctionLibrary.TryGet(function, out FunctionDefinition? definition) == true && IsSpecialForm(function) == false)
        {
            return Value.FromLambda(LambdaValue.Of(definition));
        }

        return Value.Name;
    }

    /// <summary>A function name as the library has it: upper case, without _xlfn., _xlws. and _xleta.</summary>
    private static string FunctionName(string name)
    {
        string normalized = FormulaParser.NormalizeName(name);

        if (normalized.StartsWith("_XLETA.", StringComparison.Ordinal) == true)
        {
            return normalized[7..];
        }

        return normalized;
    }

    /// <summary>LET and LAMBDA read their arguments as names, so they cannot be passed as values.</summary>
    private static bool IsSpecialForm(string name)
    {
        return name is "LET" or "LAMBDA";
    }

    /// <summary>The value of a parsed defined name's formula, or #NAME? when the name does not exist.</summary>
    public Value EvaluateName(string name, EvaluationContext context)
    {
        if (TryGetName(name, context.Sheet, out Node? node) == false)
        {
            return Value.Name;
        }

        if (nameDepth >= MaxNameDepth)
        {
            return Value.Name;
        }

        nameDepth++;

        try
        {
            // A defined name is a formula of its own: the names of a LET around it do not reach in.
            return Evaluate(node, context.Unshifted with { Locals = null });
        }
        finally
        {
            nameDepth--;
        }
    }

    /// <summary>
    /// Calls a function value. A LAMBDA gets its parameters as local names in front of the names it
    /// was made with; a built-in function gets the values as its arguments. The wrong number of
    /// arguments is #VALUE!, as in Excel.
    /// </summary>
    public Value Invoke(LambdaValue function, IReadOnlyList<Value> values, EvaluationContext context)
    {
        if (function.Takes(values.Count) == false)
        {
            return Value.ValueError;
        }

        if (function.BuiltIn is not null)
        {
            List<Node> arguments = [.. values.Select(value => (Node)new LiteralNode(value))];

            return Run(function.BuiltIn, new FunctionCall(this, context with { Locals = null }, arguments));
        }

        // A LAMBDA that calls itself through a defined name, without end, stops here.
        if (callDepth >= MaxCallDepth)
        {
            return Value.Calc;
        }

        ArrayUsed = true;
        LocalScope? scope = function.Captured;

        for (int index = 0; index < values.Count; index++)
        {
            scope = new LocalScope(function.Parameters[index], values[index], scope);
        }

        callDepth++;

        try
        {
            return Evaluate(function.Body!, context with { Locals = scope, RowShift = function.RowShift, ColumnShift = function.ColumnShift });
        }
        finally
        {
            callDepth--;
        }
    }

    /// <summary>LAMBDA(x, x+1)(3): the target evaluated to a function and called with the arguments.</summary>
    private Value CallValue(CallNode call, EvaluationContext context)
    {
        Value target = Evaluate(call.Target, context);

        if (target.IsError == true)
        {
            return target;
        }

        if (target.Kind != ValueKind.Lambda)
        {
            return Value.ValueError;
        }

        return Invoke(target.Lambda!, EvaluateAll(call.Arguments, context), context);
    }

    private Value[] EvaluateAll(IReadOnlyList<Node> arguments, EvaluationContext context)
    {
        Value[] values = new Value[arguments.Count];

        for (int index = 0; index < arguments.Count; index++)
        {
            values[index] = Evaluate(arguments[index], context);
        }

        return values;
    }

    /// <summary>A defined name's parsed formula. Names local to the sheet win over workbook names.</summary>
    public bool TryGetName(string name, Worksheet sheet, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out Node? node)
    {
        node = null;

        foreach (int scope in new[] { sheet.Index, -1 })
        {
            if (nameCache.TryGetValue((name.ToUpperInvariant(), scope), out Node? cached) == false)
            {
                DefinedName? definition = Workbook.DefinedNames.Find(candidate => candidate.Scope == scope && string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase) == true);
                cached = null;

                if (definition is not null && FormulaParser.Parse(definition.Formula).IsSuccess(out Node? parsed) == true)
                {
                    cached = parsed;
                }

                nameCache[(name.ToUpperInvariant(), scope)] = cached;
            }

            if (cached is not null)
            {
                node = cached;

                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// The functions Excel takes a 3D reference (Jan:Mar!B2) in: they get the values of the cells
    /// on every sheet from the first to the last (see <see cref="ThreeD"/>). Checked against Excel 365.
    /// </summary>
    private static readonly HashSet<string> ThreeDFunctions = new(StringComparer.Ordinal)
    {
        "SUM", "AVERAGE", "AVERAGEA", "COUNT", "COUNTA", "MAX", "MAXA", "MIN", "MINA", "PRODUCT", "SUMSQ",
        "STDEV", "STDEV.S", "STDEV.P", "STDEVA", "STDEVP", "STDEVPA", "VAR", "VAR.S", "VAR.P", "VARA", "VARP",
        "VARPA", "MEDIAN", "LARGE", "SMALL", "DEVSQ", "AVEDEV", "GEOMEAN", "HARMEAN", "PERCENTILE",
        "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC", "RANK", "RANK.EQ",
        "RANK.AVG", "KURT", "SKEW", "CONCAT", "TEXTJOIN", "AND", "OR", "VSTACK", "HSTACK",
    };

    /// <summary>The functions whose argument is a reference: a 3D reference there is #VALUE!, elsewhere #REF!, as in Excel.</summary>
    private static readonly HashSet<string> ReferenceArgumentFunctions = new(StringComparer.Ordinal)
    {
        "SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS", "ROWS",
        "COLUMNS", "COUNTBLANK", "AGGREGATE", "SUBTOTAL", "INDEX",
    };

    /// <summary>True for a reference to the same cells on a range of sheets (Jan:Mar!B2); a sheet name cannot hold a colon.</summary>
    public static bool IsThreeD(Node node)
    {
        return node is ReferenceNode { Reference.Sheet: string sheet } && sheet.Contains(':') == true;
    }

    /// <summary>
    /// A 3D reference as a function argument: in a function that takes one, the values the cells
    /// hold on every sheet from the first to the last, in the workbook's order (blank cells left
    /// out, as those functions skip them); elsewhere #REF! or #VALUE!, as Excel gives.
    /// </summary>
    public Value ThreeD(Node node, string function, EvaluationContext context)
    {
        if (ThreeDFunctions.Contains(function) == false)
        {
            if (ReferenceArgumentFunctions.Contains(function) == true)
            {
                return Value.ValueError;
            }

            return Value.Ref;
        }

        if (TryResolveSheets(((ReferenceNode)node).Reference, context, out List<RangeReference> ranges) == false)
        {
            return Value.Ref;
        }

        if (function is "VSTACK" or "HSTACK")
        {
            return Stacked(ranges, function == "VSTACK");
        }

        List<Value> values = [];

        foreach (RangeReference range in ranges)
        {
            int lastRow = Math.Min(range.LastRow, range.UsedLastRow);
            int lastColumn = Math.Min(range.LastColumn, range.UsedLastColumn);

            foreach ((_, _, Value value) in StoredValues(range.Sheet, range.FirstRow, lastRow, range.FirstColumn, lastColumn))
            {
                if (value.IsBlank == false)
                {
                    values.Add(value);
                }
            }
        }

        ValueArray array = new(1, values.Count);

        for (int index = 0; index < values.Count; index++)
        {
            array[0, index] = values[index];
        }

        return Value.FromArray(array);
    }

    /// <summary>
    /// A 3D reference in VSTACK or HSTACK: the cells of every sheet, from the first to the last,
    /// one sheet's block under (or beside) the one before, as Excel stacks them.
    /// </summary>
    private Value Stacked(List<RangeReference> ranges, bool vertical)
    {
        List<ValueArray> blocks = [.. ranges.Select(range => ToValueArray(Value.FromReference(range)))];
        int rows = blocks.Max(block => block.Rows);
        int columns = blocks.Max(block => block.Columns);

        if (vertical == true)
        {
            rows = blocks.Sum(block => block.Rows);
        }
        else
        {
            columns = blocks.Sum(block => block.Columns);
        }

        ValueArray stacked = new(rows, columns);
        int offset = 0;

        foreach (ValueArray block in blocks)
        {
            for (int row = 0; row < block.Rows; row++)
            {
                for (int column = 0; column < block.Columns; column++)
                {
                    if (vertical == true)
                    {
                        stacked[offset + row, column] = block[row, column];
                    }
                    else
                    {
                        stacked[row, offset + column] = block[row, column];
                    }
                }
            }

            if (vertical == true)
            {
                offset += block.Rows;
            }
            else
            {
                offset += block.Columns;
            }
        }

        return Value.FromArray(stacked);
    }

    /// <summary>
    /// The ranges a 3D reference stands for, one on each sheet from the first to the last in the
    /// workbook's order (either end may be written first). False when a sheet is not there.
    /// </summary>
    public bool TryResolveSheets(ReferenceToken reference, EvaluationContext context, out List<RangeReference> ranges)
    {
        ranges = [];
        string[] ends = reference.Sheet!.Split(':');

        if (ends.Length != 2 || TryGetSheet(ends[0], context.Sheet, out Worksheet first) == false || TryGetSheet(ends[1], context.Sheet, out Worksheet last) == false)
        {
            return false;
        }

        int from = Math.Min(first.Index, last.Index);
        int to = Math.Max(first.Index, last.Index);

        foreach (Worksheet sheet in Workbook.Sheets)
        {
            if (sheet.Index < from || sheet.Index > to)
            {
                continue;
            }

            if (Resolve(reference with { Sheet = null }, context with { Sheet = sheet }) is { Kind: ValueKind.Reference } resolved)
            {
                ranges.Add(resolved.Reference!);
            }
            else
            {
                return false;
            }
        }

        return true;
    }

    private Value Resolve(ReferenceToken reference, EvaluationContext context)
    {
        if (TryGetSheet(reference.Sheet, context.Sheet, out Worksheet sheet) == false)
        {
            return Value.Ref;
        }

        int firstRow = reference.FirstRow;
        int lastRow = reference.LastRow;
        int firstColumn = reference.FirstColumn;
        int lastColumn = reference.LastColumn;

        // A cell of a shared formula: its relative references move as FormulaShifter moves them
        // in its text, and one that leaves the sheet is #REF!.
        if (context.RowShift != 0 || context.ColumnShift != 0)
        {
            firstRow = Move(firstRow, reference.FirstRowAbsolute, context.RowShift);
            lastRow = Move(lastRow, reference.LastRowAbsolute, context.RowShift);
            firstColumn = Move(firstColumn, reference.FirstColumnAbsolute, context.ColumnShift);
            lastColumn = Move(lastColumn, reference.LastColumnAbsolute, context.ColumnShift);
            bool rowsOutside = reference.Kind != ReferenceKind.Columns && (Outside(firstRow, CellAddress.MaxRows) || Outside(lastRow, CellAddress.MaxRows));
            bool columnsOutside = reference.Kind != ReferenceKind.Rows && (Outside(firstColumn, CellAddress.MaxColumns) || Outside(lastColumn, CellAddress.MaxColumns));

            if (rowsOutside == true || columnsOutside == true)
            {
                return Value.Ref;
            }
        }

        if (reference.Kind == ReferenceKind.Columns)
        {
            firstRow = 0;
            lastRow = CellAddress.MaxRows - 1;
        }
        else if (reference.Kind == ReferenceKind.Rows)
        {
            firstColumn = 0;
            lastColumn = CellAddress.MaxColumns - 1;
        }

        return Value.FromReference(new RangeReference(sheet, Math.Min(firstRow, lastRow), Math.Min(firstColumn, lastColumn), Math.Max(firstRow, lastRow), Math.Max(firstColumn, lastColumn)));
    }

    private static int Move(int value, bool absolute, int delta)
    {
        if (absolute == true || value < 0)
        {
            return value;
        }

        return value + delta;
    }

    private static bool Outside(int value, int count)
    {
        return value < 0 || value >= count;
    }

    private Value Call(FunctionNode function, EvaluationContext context)
    {
        // A name LET gave a LAMBDA, or a defined name that is one: called with the arguments.
        if (LocalScope.TryFind(context.Locals, function.Name, out Value local) == true)
        {
            if (local.Kind != ValueKind.Lambda)
            {
                return Value.ValueError;
            }

            return Invoke(local.Lambda!, EvaluateAll(function.Arguments, context), context);
        }

        if (FunctionLibrary.TryGet(function.Name, out FunctionDefinition? definition) == false)
        {
            if (TryGetName(function.Name, context.Sheet, out _) == true)
            {
                Value named = EvaluateName(function.Name, context);

                if (named.Kind == ValueKind.Lambda)
                {
                    return Invoke(named.Lambda!, EvaluateAll(function.Arguments, context), context);
                }

                if (named.IsError == true)
                {
                    return named;
                }

                return Value.ValueError;
            }

            UnknownFunctions.Add(function.Name);

            return Value.Name;
        }

        if (function.Arguments.Count < definition.MinArguments || function.Arguments.Count > definition.MaxArguments)
        {
            return Value.ValueError;
        }

        if (ArrayFunctions.Contains(function.Name) == true)
        {
            ArrayUsed = true;
        }

        return Run(definition, new FunctionCall(this, context, function.Arguments, definition.Name));
    }

    /// <summary>
    /// Runs a function. When it asked for a single value from an argument that holds an array (see
    /// <see cref="Lifting"/>), it is run again for each item, the arrays paired up as the operators
    /// pair them, and the results make the array it gives.
    /// </summary>
    private Value Run(FunctionDefinition definition, FunctionCall call)
    {
        Value result = definition.Body(call);

        if (call.Lifted.Count == 0)
        {
            return result;
        }

        ArrayUsed = true;

        if (ReferenceFunctions.Contains(definition.Name) == true)
        {
            return Value.Calc;
        }

        // An item can ask for another argument the first run did not reach (it stopped at an
        // error): the lifting starts again with that argument too, so that every array is paired
        // item by item, as Excel pairs them, and not crossed. There are only so many arguments.
        List<int> lifted = [.. call.Lifted];

        while (true)
        {
            if (TryLift(definition, call, lifted, out Value lifting) == true)
            {
                return lifting;
            }
        }
    }

    /// <summary>One pass of <see cref="Run"/>'s lifting; false, with the argument added, when an item asked for a single value from another argument that holds an array.</summary>
    private bool TryLift(FunctionDefinition definition, FunctionCall call, List<int> lifted, out Value result)
    {
        result = Value.Blank;
        Value[] sources = new Value[lifted.Count];
        int rows = 0;
        int columns = 0;

        for (int index = 0; index < lifted.Count; index++)
        {
            sources[index] = call.Raw(lifted[index]);
            (int sourceRows, int sourceColumns) = Size(sources[index]);
            rows = Math.Max(rows, sourceRows);
            columns = Math.Max(columns, sourceColumns);
        }

        ValueArray lifting = new(rows, columns);
        bool passThrough = PassThroughFunctions.Contains(definition.Name);

        for (int row = 0; row < rows; row++)
        {
            CancellationToken.ThrowIfCancellationRequested();

            for (int column = 0; column < columns; column++)
            {
                Dictionary<int, Value> items = [];

                for (int index = 0; index < lifted.Count; index++)
                {
                    items[lifted[index]] = Item(sources[index], row, column);
                }

                FunctionCall itemCall = call.ForItems(items);
                Value item = definition.Body(itemCall);

                // An item that is itself an array (an array holding a range) asks for the same
                // argument again: it gives its first value, and only a new argument starts over.
                List<int> added = [.. itemCall.Lifted.Where(index => lifted.Contains(index) == false)];

                if (added.Count > 0)
                {
                    lifted.AddRange(added);

                    return false;
                }

                // IF(A1:A3>0, B1:B3, C1:C3) pairs the branches with the condition: an item that is
                // itself an array gives its item in the same place. SEQUENCE({2;3}) gives the first
                // value of each array.
                if (IsWide(item) == true && passThrough == true)
                {
                    item = Broadcast(ToValueArray(item), row, column);
                }

                if (item.Kind == ValueKind.Reference)
                {
                    item = CellValue(item.Reference!.Sheet, item.Reference.FirstRow, item.Reference.FirstColumn);
                }

                lifting[row, column] = Dereference(item, call.Context);
            }
        }

        result = Value.FromArray(lifting);

        return true;
    }

    private Value Unary(UnaryNode unary, EvaluationContext context)
    {
        Value operand = Evaluate(unary.Operand, context);

        if (unary.Operator == "+")
        {
            // The value is unchanged, but it is a value: +A1:A3 is an array and no reference.
            return Map(operand, context, value => value);
        }

        return Map(operand, context, value => Arithmetic(Value.FromNumber(0), value, "-"));
    }

    /// <summary>
    /// 1+1+…+1 parses into a tree as deep as it has terms, since the operators are
    /// left-associative, and a formula has room for 4 000 of them. Evaluating the left side
    /// recursively overflowed the stack at about 700. The left spine is walked in a loop
    /// instead, in the same order: the innermost left operand first, then each right operand.
    /// </summary>
    private Value Binary(BinaryNode binary, EvaluationContext context)
    {
        List<BinaryNode> spine = [binary];
        Node innermost = binary.Left;

        while (innermost is BinaryNode inner)
        {
            spine.Add(inner);
            innermost = inner.Left;
        }

        Value value = Evaluate(innermost, context);

        for (int index = spine.Count - 1; index >= 0; index--)
        {
            BinaryNode node = spine[index];
            value = Combine(node.Operator, value, Evaluate(node.Right, context), context);
        }

        return value;
    }

    private Value Combine(string op, Value left, Value right, EvaluationContext context)
    {
        if (op == ":")
        {
            return RangeUnion(left, right);
        }

        bool leftWide = IsWide(left);
        bool rightWide = IsWide(right);

        if (leftWide == false && rightWide == false)
        {
            return Scalar(op, Dereference(left, context), Dereference(right, context));
        }

        // Element by element, as in an array formula: SUMPRODUCT((A1:A9>0)*B1:B9) needs it.
        ArrayUsed = true;
        ValueArray leftArray = ToValueArray(left);
        ValueArray rightArray = ToValueArray(right);
        int rows = Math.Max(leftArray.Rows, rightArray.Rows);
        int columns = Math.Max(leftArray.Columns, rightArray.Columns);
        ValueArray result = new(rows, columns);

        for (int row = 0; row < rows; row++)
        {
            // An array can hold KalkylLimits.MaxArrayCells values, and a formula can combine many:
            // the caller's token is the limit on time, and it has to reach into this loop.
            CancellationToken.ThrowIfCancellationRequested();

            for (int column = 0; column < columns; column++)
            {
                Value leftItem = Broadcast(leftArray, row, column);
                Value rightItem = Broadcast(rightArray, row, column);
                result[row, column] = Scalar(op, leftItem, rightItem);
            }
        }

        return Value.FromArray(result);
    }

    private Value Scalar(string op, Value left, Value right)
    {
        switch (op)
        {
            case "+":
            case "-":
            case "*":
            case "/":
            case "^":
                return Arithmetic(left, right, op);

            case "&":
                Value leftText = Coerce.ToText(left, Conversion);

                if (leftText.IsError == true)
                {
                    return leftText;
                }

                Value rightText = Coerce.ToText(right, Conversion);

                if (rightText.IsError == true)
                {
                    return rightText;
                }

                return Value.FromText(leftText.Text + rightText.Text);

            default:
                if (left.IsError == true)
                {
                    return left;
                }

                if (right.IsError == true)
                {
                    return right;
                }

                int comparison = Coerce.Compare(left, right);

                return Value.FromBool(op switch
                {
                    "=" => comparison == 0,
                    "<>" => comparison != 0,
                    "<" => comparison < 0,
                    ">" => comparison > 0,
                    "<=" => comparison <= 0,
                    _ => comparison >= 0,
                });
        }
    }

    private Value Arithmetic(Value left, Value right, string op)
    {
        Value leftNumber = Coerce.ToNumber(left, Conversion);

        if (leftNumber.IsError == true)
        {
            return leftNumber;
        }

        Value rightNumber = Coerce.ToNumber(right, Conversion);

        if (rightNumber.IsError == true)
        {
            return rightNumber;
        }

        double first = leftNumber.Number;
        double second = rightNumber.Number;

        switch (op)
        {
            case "+":
                return Value.FromNumber(first + second);

            case "-":
                return Value.FromNumber(first - second);

            case "*":
                return Value.FromNumber(first * second);

            case "/":
                if (second == 0)
                {
                    return Value.Div0;
                }

                return Value.FromNumber(first / second);

            default:
                if (first == 0 && second == 0)
                {
                    return Value.Num;
                }

                if (first == 0 && second < 0)
                {
                    return Value.Div0;
                }

                return Value.FromNumber(Math.Pow(first, second));
        }
    }

    private Value Map(Value value, EvaluationContext context, Func<Value, Value> map)
    {
        if (IsWide(value) == false)
        {
            return map(Dereference(value, context));
        }

        ArrayUsed = true;
        ValueArray source = ToValueArray(value);
        ValueArray result = new(source.Rows, source.Columns);

        for (int row = 0; row < source.Rows; row++)
        {
            for (int column = 0; column < source.Columns; column++)
            {
                result[row, column] = map(source[row, column]);
            }
        }

        return Value.FromArray(result);
    }

    private static Value RangeUnion(Value left, Value right)
    {
        if (left.IsError == true)
        {
            return left;
        }

        if (right.IsError == true)
        {
            return right;
        }

        if (left.Kind != ValueKind.Reference || right.Kind != ValueKind.Reference || ReferenceEquals(left.Reference!.Sheet, right.Reference!.Sheet) == false)
        {
            return Value.ValueError;
        }

        RangeReference first = left.Reference;
        RangeReference second = right.Reference;

        return Value.FromReference(new RangeReference(
            first.Sheet,
            Math.Min(first.FirstRow, second.FirstRow),
            Math.Min(first.FirstColumn, second.FirstColumn),
            Math.Max(first.LastRow, second.LastRow),
            Math.Max(first.LastColumn, second.LastColumn)));
    }

    /// <summary>The rows and columns of an array or a reference.</summary>
    private static (int Rows, int Columns) Size(Value value)
    {
        if (value.Kind == ValueKind.Reference)
        {
            // As ToValueArray: whole columns and rows stop at the sheet's last used row or column.
            RangeReference range = value.Reference!;
            int rows = range.Rows;
            int columns = range.Columns;

            if (range.LastRow == CellAddress.MaxRows - 1)
            {
                rows = Math.Max(0, range.UsedLastRow - range.FirstRow + 1);
            }

            if (range.LastColumn == CellAddress.MaxColumns - 1)
            {
                columns = Math.Max(0, range.UsedLastColumn - range.FirstColumn + 1);
            }

            return (rows, columns);
        }

        return (value.Array!.Rows, value.Array.Columns);
    }

    /// <summary>
    /// One item of an argument a call is lifted over, broadcast as the operators broadcast. A
    /// range gives the one cell, as a reference, so ISBLANK and ISFORMULA still see a cell.
    /// </summary>
    private static Value Item(Value source, int row, int column)
    {
        if (source.Kind != ValueKind.Reference)
        {
            return Broadcast(source.Array!, row, column);
        }

        RangeReference range = source.Reference!;
        (int rows, int columns) = Size(source);
        int sourceRow = row;
        int sourceColumn = column;

        if (rows == 1)
        {
            sourceRow = 0;
        }

        if (columns == 1)
        {
            sourceColumn = 0;
        }

        if (sourceRow >= rows || sourceColumn >= columns)
        {
            return Value.NA;
        }

        return Value.FromReference(new RangeReference(range.Sheet, range.FirstRow + sourceRow, range.FirstColumn + sourceColumn, range.FirstRow + sourceRow, range.FirstColumn + sourceColumn));
    }

    /// <summary>True for an array, or a reference to more than one cell.</summary>
    public static bool IsWide(Value value)
    {
        return value.Kind == ValueKind.Array || (value.Kind == ValueKind.Reference && value.Reference!.IsSingleCell == false);
    }

    private static Value Broadcast(ValueArray array, int row, int column)
    {
        int sourceRow = row;
        int sourceColumn = column;

        if (array.Rows == 1)
        {
            sourceRow = 0;
        }

        if (array.Columns == 1)
        {
            sourceColumn = 0;
        }

        if (sourceRow >= array.Rows || sourceColumn >= array.Columns)
        {
            return Value.NA;
        }

        return array[sourceRow, sourceColumn];
    }

    private static Value ToArray(ArrayNode node)
    {
        ValueArray array = new(node.Rows.Count, node.Rows[0].Count);

        for (int row = 0; row < node.Rows.Count; row++)
        {
            for (int column = 0; column < node.Rows[row].Count; column++)
            {
                array[row, column] = node.Rows[row][column];
            }
        }

        return Value.FromArray(array);
    }
}

/// <summary>A defined name from the workbook. Scope is the index of the sheet it belongs to, or -1 for the whole workbook.</summary>
internal sealed record DefinedName(string Name, int Scope, string Formula);
