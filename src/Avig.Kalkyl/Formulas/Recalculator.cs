using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl.Formulas;

/// <summary>
/// Recalculates a workbook. Every formula is parsed once, its precedents (the cells and ranges
/// it reads, also through defined names) become edges in a dependency graph, and the formulas
/// that need calculating are evaluated in dependency order. A formula that the graph cannot
/// place — reached through INDIRECT or OFFSET — is evaluated on demand when it is read.
/// Formulas left over when no more can be placed are in a cycle; they get 0, as in Excel
/// without iterative calculation, and are listed in the report.
/// </summary>
internal sealed class Recalculator
{
    private readonly Workbook book;
    private readonly Evaluator evaluator;
    private readonly Dictionary<(Worksheet Sheet, int Row, int Column), FormulaCell> cells = [];
    private readonly Dictionary<Worksheet, SheetIndex> indexes = [];
    private readonly Dictionary<string, Result<Node>> parsed = new(StringComparer.Ordinal);
    private readonly List<string> circular = [];
    private readonly List<string> invalid = [];

    /// <summary>Set when a dynamic array spilled into other cells than before, so that what reads them is calculated again.</summary>
    private bool spillsMoved;

    private Recalculator(Workbook book, DateTime now, CancellationToken cancellationToken)
    {
        this.book = book;
        evaluator = new Evaluator(book, now) { CancellationToken = cancellationToken };

        evaluator.PendingCell = TryReadPending;
        evaluator.SpillPending = CalculateAnchor;
    }

    /// <summary>
    /// How many times the whole workbook is calculated again when dynamic arrays spill into other
    /// cells than before: a formula that reads such a cell may have been calculated before the
    /// array moved there, since the graph only knows the arrays the workbook had at the start.
    /// </summary>
    private const int MaxSpillPasses = 3;

    public static RecalculationReport Run(Workbook book, RecalculationScope scope, DateTime now, CancellationToken cancellationToken)
    {
        // The whole recalculation runs on this thread, so the array limit holds for all of it.
        using (ValueArray.LimitTo(book.Limits.MaxArrayCells))
        {
            Recalculator recalculator = new(book, now, cancellationToken);
            RecalculationReport report = recalculator.Run(scope, cancellationToken);

            for (int pass = 1; pass < MaxSpillPasses && recalculator.spillsMoved == true; pass++)
            {
                HashSet<(Worksheet Sheet, int Row, int Column)> known = recalculator.spillsInCircles;
                recalculator = new Recalculator(book, now, cancellationToken);
                recalculator.spillsInCircles.UnionWith(known);
                report = recalculator.Run(RecalculationScope.All, cancellationToken);
            }

            return report;
        }
    }

    /// <summary>
    /// The ranges a formula cell reads, as Excel's Trace Precedents: with <paramref name="direct"/>
    /// only its own, otherwise also those of every formula in them, level by level. Empty for a
    /// cell without a formula. References made at run time (INDIRECT, OFFSET) are not traced.
    /// </summary>
    internal static List<RangeReference> TracePrecedents(Workbook book, Worksheet sheet, int row, int column, bool direct)
    {
        using (ValueArray.LimitTo(book.Limits.MaxArrayCells))
        {
            Recalculator graph = Graph(book);
            List<RangeReference> found = [];

            if (graph.cells.TryGetValue((sheet, row, column), out FormulaCell? start) == false)
            {
                return found;
            }

            HashSet<FormulaCell> seen = [start];
            Queue<FormulaCell> pending = new([start]);

            while (pending.Count > 0)
            {
                FormulaCell cell = pending.Dequeue();

                foreach (RangeReference range in cell.Ranges)
                {
                    if (found.Contains(range) == false)
                    {
                        found.Add(range);
                    }

                    if (direct == true)
                    {
                        continue;
                    }

                    foreach (FormulaCell precedent in graph.FormulaCellsIn(range).Concat(graph.AnchorsSpillingInto(range)))
                    {
                        if (seen.Add(precedent) == true)
                        {
                            pending.Enqueue(precedent);
                        }
                    }
                }
            }

            return found;
        }
    }

    /// <summary>
    /// The formula cells that read a cell, as Excel's Trace Dependents: with <paramref name="direct"/>
    /// only those whose own references take it in, otherwise also every formula that reads them, level
    /// by level. In sheet, row and column order.
    /// </summary>
    internal static List<(Worksheet Sheet, int Row, int Column)> TraceDependents(Workbook book, Worksheet sheet, int row, int column, bool direct)
    {
        using (ValueArray.LimitTo(book.Limits.MaxArrayCells))
        {
            Recalculator graph = Graph(book);
            HashSet<FormulaCell> seen = [];
            Queue<FormulaCell> pending = new();

            foreach (FormulaCell cell in graph.cells.Values)
            {
                if (cell.Ranges.Any(range => range.Contains(sheet, row, column) == true) == true && seen.Add(cell) == true)
                {
                    pending.Enqueue(cell);
                }
            }

            while (direct == false && pending.Count > 0)
            {
                FormulaCell cell = pending.Dequeue();

                foreach (FormulaCell dependent in cell.Dependents)
                {
                    if (seen.Add(dependent) == true)
                    {
                        pending.Enqueue(dependent);
                    }
                }
            }

            return [.. seen.OrderBy(cell => cell.Sheet.Index).ThenBy(cell => cell.Row).ThenBy(cell => cell.Column).Select(cell => (cell.Sheet, cell.Row, cell.Column))];
        }
    }

    /// <summary>Every formula of the workbook parsed and connected, nothing calculated.</summary>
    private static Recalculator Graph(Workbook book)
    {
        Recalculator graph = new(book, book.Clock.GetLocalNow().DateTime, CancellationToken.None);
        graph.Collect();
        graph.Connect();

        return graph;
    }

    private RecalculationReport Run(RecalculationScope scope, CancellationToken cancellationToken)
    {
        if (book.EverythingChanged == true)
        {
            scope = RecalculationScope.All;
        }

        Collect();
        Connect();
        FindAffected(scope);

        // In the order of the sheets, not in the order the changes led to them, so that a change gives what
        // calculating everything gives.
        List<FormulaCell> affected = [.. cells.Values.Where(cell => cell.Affected)];
        int calculated = 0;
        Queue<FormulaCell> ready = new();

        List<List<FormulaCell>> circles = [];

        if (book.Iteration is null)
        {
            circles = FindCircles(affected);
        }

        foreach (FormulaCell cell in affected)
        {
            if (book.Iteration is not null)
            {
                cell.Circular = cell.ReadsItself;
            }
            else if (spillsInCircles.Contains((cell.Sheet, cell.Row, cell.Column)) == true)
            {
                SetCircular(cell);
            }
        }

        foreach (FormulaCell cell in affected)
        {
            cell.Waiting = cell.Precedents.Count(precedent => precedent.Affected == true && ReferenceEquals(precedent, cell) == false);

            if (cell.Waiting == 0)
            {
                ready.Enqueue(cell);
            }
        }

        CalculateReady(ready, cancellationToken);

        // What the first of the circles needs is calculated now, so its cells can be: those that read themselves are 0,
        // and what is outside the circle and depends on it follows, as in Excel.
        foreach (List<FormulaCell> circle in circles)
        {
            CalculateCircle(circle);

            foreach (FormulaCell cell in circle)
            {
                if (cell.Finished == false)
                {
                    Finish(cell, ready);
                }
            }

            CalculateReady(ready, cancellationToken);
        }

        if (book.Iteration is IterativeCalculation iteration)
        {
            List<FormulaCell> circle = [.. affected.Where(cell => cell.State != CellState.Done || cell.Circular == true).OrderBy(cell => cell.Sheet.Index).ThenBy(cell => cell.Row).ThenBy(cell => cell.Column)];

            if (circle.Count > 0)
            {
                Iterate(circle, iteration, cancellationToken);
            }
        }

        foreach (FormulaCell cell in affected)
        {
            if (cell.State != CellState.Done)
            {
                cell.Result = Value.FromNumber(0);
                cell.State = CellState.Done;
                cell.Circular = true;
            }

            if (cell.Circular == true)
            {
                // A formula that read itself while it was calculated (=A1+1 in A1) is 0 too, as in Excel.
                cell.Result = Value.FromNumber(0);
                circular.Add(Describe(cell));
            }

            Store(cell);
            calculated++;
        }

        book.ChangedCells.Clear();
        book.EverythingChanged = false;

        return new RecalculationReport(calculated, circular.Distinct().ToList(), evaluator.UnknownFunctions.Order(StringComparer.Ordinal).ToList(), invalid);
    }

    private void CalculateReady(Queue<FormulaCell> ready, CancellationToken cancellationToken)
    {
        while (ready.Count > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            FormulaCell cell = ready.Dequeue();

            if (cell.Finished == true)
            {
                continue;
            }

            CalculateOne(cell);
            Finish(cell, ready);
        }
    }

    /// <summary>The formulas that only waited for this one are ready now.</summary>
    private static void Finish(FormulaCell cell, Queue<FormulaCell> ready)
    {
        cell.Finished = true;

        foreach (FormulaCell dependent in cell.Dependents)
        {
            if (dependent.Affected == false || ReferenceEquals(dependent, cell) == true)
            {
                continue;
            }

            dependent.Waiting--;

            if (dependent.Waiting == 0)
            {
                ready.Enqueue(dependent);
            }
        }
    }

    /// <summary>Calculates a formula that is not calculated yet, on its own or with the circle it may be in.</summary>
    private void CalculateOne(FormulaCell cell)
    {
        if (cell.State != CellState.NotStarted)
        {
            return;
        }

        if (cell.Circle is not null)
        {
            CalculateCircle(cell.Circle);

            return;
        }

        CalculateAlone(cell);
    }

    private void CalculateAlone(FormulaCell cell)
    {
        calculating.Push(cell);
        Calculate(cell);
        calculating.Pop();

        if (cell.Circular == true && book.Iteration is null)
        {
            SetCircular(cell);
        }
    }

    /// <summary>
    /// Formulas that refer to each other in a circle. Whether they also read each other in one depends on their values:
    /// in =IF(A1>0, B1, 1) the reference to B1 may never be followed, and Excel then has no circle. So each is
    /// calculated, always in the same order, and those found to read themselves are 0. Each calls the next, so a circle
    /// too long for the stack is all 0.
    /// </summary>
    private void CalculateCircle(List<FormulaCell> circle)
    {
        foreach (FormulaCell cell in circle)
        {
            cell.Circle = null;
        }

        foreach (FormulaCell cell in circle)
        {
            if (cell.State != CellState.NotStarted)
            {
                continue;
            }

            if (circle.Count > MaxCircleDepth)
            {
                SetCircular(cell);
            }
            else
            {
                CalculateAlone(cell);
            }
        }
    }

    /// <summary>A cell being calculated is read: it and every formula on the way from it to the one that reads it are the circle.</summary>
    private void MarkCircle(FormulaCell cell)
    {
        foreach (FormulaCell each in calculating)
        {
            each.Circular = true;

            if (ReferenceEquals(each, cell) == true)
            {
                break;
            }
        }
    }

    private void Collect()
    {
        foreach (Worksheet sheet in book.Sheets)
        {
            SheetIndex index = new();
            indexes[sheet] = index;

            foreach ((int row, RowEntry entry) in sheet.RowEntries)
            {
                foreach ((int column, CellEntry cellEntry) in entry.Cells)
                {
                    string? formula = cellEntry.Cell.Formula;

                    if (formula is null)
                    {
                        continue;
                    }

                    FormulaCell cell = new(sheet, row, column);
                    // A cell of a shared formula is evaluated with its first cell's parsed formula,
                    // its references moved: parsing each cell's own text was most of the time it
                    // took to recalculate a sheet of 478 000 of them.
                    Result<Node>? tree = null;

                    if (cellEntry.Cell.Shared is SharedOrigin origin)
                    {
                        Result<Node> first = Parsed(origin.Formula);

                        if (first.IsSuccess(out _) == true)
                        {
                            tree = first;
                            cell.RowShift = origin.Rows;
                            cell.ColumnShift = origin.Columns;
                        }
                    }

                    tree ??= Parsed(formula);

                    if (tree.IsSuccess(out Node? node) == true)
                    {
                        cell.Tree = node;
                    }
                    else
                    {
                        invalid.Add(Describe(cell) + ": " + tree.Error);
                    }

                    cells[(sheet, row, column)] = cell;
                    index.Add(cell);
                }
            }
        }
    }

    /// <summary>A formula parsed, once for each text.</summary>
    private Result<Node> Parsed(string formula)
    {
        if (parsed.TryGetValue(formula, out Result<Node>? tree) == false)
        {
            tree = FormulaParser.Parse(formula);
            parsed[formula] = tree;
        }

        return tree;
    }

    private void Connect()
    {
        foreach (FormulaCell cell in cells.Values)
        {
            if (cell.Tree is null)
            {
                continue;
            }

            List<RangeReference> ranges = [];
            bool isVolatile = false;
            CollectPrecedents(cell.Tree, cell.Context, ranges, ref isVolatile, 0);
            cell.Volatile = isVolatile;
            cell.Ranges = ranges;

            foreach (RangeReference range in ranges)
            {
                foreach (FormulaCell precedent in FormulaCellsIn(range).Concat(AnchorsSpillingInto(range)).Distinct())
                {
                    if (ReferenceEquals(precedent, cell) == true)
                    {
                        // Its own spilled cells it may read: they are blank to it, as in Excel.
                        cell.ReadsItself = cell.ReadsItself || range.Contains(cell.Sheet, cell.Row, cell.Column);

                        continue;
                    }

                    if (precedent.Dependents.Contains(cell) == false)
                    {
                        precedent.Dependents.Add(cell);
                        cell.Precedents.Add(precedent);
                    }
                }
            }
        }
    }

    private void CollectPrecedents(Node node, EvaluationContext context, List<RangeReference> ranges, ref bool isVolatile, int depth)
    {
        switch (node)
        {
            case ReferenceNode reference when Evaluator.IsThreeD(reference) == true:
                // Jan:Mar!B2 reads B2 on every sheet from Jan to Mar.
                if (evaluator.TryResolveSheets(reference.Reference, context, out List<RangeReference> sheets) == true)
                {
                    ranges.AddRange(sheets);
                }

                break;

            case ReferenceNode reference:
                Value resolved = evaluator.Evaluate(reference, context);

                if (resolved.Kind == ValueKind.Reference)
                {
                    ranges.Add(resolved.Reference!);
                }

                break;

            case NameNode name when depth < 16:
                if (evaluator.TryGetName(name.Name, context.Sheet, out Node? definition) == true)
                {
                    CollectPrecedents(definition, context.Unshifted, ranges, ref isVolatile, depth + 1);
                }
                else if (evaluator.Workbook.Pivots.Loaded.TableDefinitions.ContainsKey(name.Name) == true && evaluator.Evaluate(name, context) is { Kind: ValueKind.Reference } whole)
                {
                    // A table name alone reads the table's data.
                    ranges.Add(whole.Reference!);
                }

                break;

            case FunctionNode function:
                if (FunctionLibrary.TryGet(function.Name, out FunctionDefinition? known) == true && known.Volatile == true)
                {
                    isVolatile = true;
                }

                foreach (Node argument in function.Arguments)
                {
                    CollectPrecedents(argument, context, ranges, ref isVolatile, depth);
                }

                break;

            case StructuredNode structured:
                Value table = evaluator.Evaluate(structured, context);

                if (table.Kind == ValueKind.Reference)
                {
                    ranges.Add(table.Reference!);
                }

                break;

            case CallNode call:
                CollectPrecedents(call.Target, context, ranges, ref isVolatile, depth);

                foreach (Node argument in call.Arguments)
                {
                    CollectPrecedents(argument, context, ranges, ref isVolatile, depth);
                }

                break;

            case UnaryNode unary:
                CollectPrecedents(unary.Operand, context, ranges, ref isVolatile, depth);

                break;

            case PercentNode percent:
                CollectPrecedents(percent.Operand, context, ranges, ref isVolatile, depth);

                break;

            case BinaryNode binary:
                // The left spine of 1+1+…+1 is as long as the formula has terms, so it is walked
                // in a loop rather than recursively (see Evaluator.Binary).
                Node current = binary;

                while (current is BinaryNode chain)
                {
                    CollectPrecedents(chain.Right, context, ranges, ref isVolatile, depth);

                    if (chain.Operator == ":")
                    {
                        Value span = evaluator.Evaluate(chain, context);

                        if (span.Kind == ValueKind.Reference)
                        {
                            ranges.Add(span.Reference!);
                        }
                    }

                    current = chain.Left;
                }

                CollectPrecedents(current, context, ranges, ref isVolatile, depth);

                break;
        }
    }

    private void FindAffected(RecalculationScope scope)
    {
        Queue<FormulaCell> pending = new();

        // With iterative calculation the circles are calculated in every recalculation, as in Excel.
        HashSet<FormulaCell> circles = [];

        if (book.Iteration is not null && scope == RecalculationScope.Changed)
        {
            circles = InCircles();
        }

        foreach (FormulaCell cell in cells.Values)
        {
            bool seed = scope == RecalculationScope.All || cell.Volatile == true || book.ChangedCells.Contains((cell.Sheet, cell.Row, cell.Column)) == true || circles.Contains(cell) == true;

            // A dynamic array is calculated again when a cell in its way changed, and when it could
            // not spill, since the cell that was in the way may have been emptied.
            if (seed == false && book.ChangedCells.Count > 0 && cell.Sheet.Spills.TryGetValue((cell.Row, cell.Column), out (int LastRow, int LastColumn) end) == true)
            {
                seed = book.ChangedCells.Any(changed => ReferenceEquals(changed.Sheet, cell.Sheet) && changed.Row >= cell.Row && changed.Row <= end.LastRow && changed.Column >= cell.Column && changed.Column <= end.LastColumn) == true;
            }

            if (seed == false && book.ChangedCells.Count > 0 && cell.Sheet[cell.Row, cell.Column].Value.TryGetError(out string? code) == true && code == SpillError)
            {
                seed = true;
            }

            if (seed == false && book.ChangedCells.Count > 0)
            {
                seed = cell.Ranges.Any(range => book.ChangedCells.Any(changed => range.Contains(changed.Sheet, changed.Row, changed.Column) == true)) == true;
            }

            if (seed == true)
            {
                cell.Affected = true;
                pending.Enqueue(cell);
            }
        }

        while (pending.Count > 0)
        {
            FormulaCell cell = pending.Dequeue();

            foreach (FormulaCell dependent in cell.Dependents)
            {
                if (dependent.Affected == false)
                {
                    dependent.Affected = true;
                    pending.Enqueue(dependent);
                }
            }
        }
    }

    /// <summary>A formula in a circular reference is 0 and spills nothing.</summary>
    private void SetCircular(FormulaCell cell)
    {
        if (cell.Sheet.Spills.ContainsKey((cell.Row, cell.Column)) == true)
        {
            // Without its spilled cells there may be no circle, and it would spill again in the next pass, and so on.
            Forget(cell, true);
            spillsInCircles.Add((cell.Sheet, cell.Row, cell.Column));
        }

        cell.Circular = true;
        cell.ArrayFormula = false;
        cell.Result = Value.FromNumber(0);
        cell.State = CellState.Done;
    }

    /// <summary>
    /// The formulas that refer to themselves, directly or through others, but not those that only depend on such a
    /// formula, circle by circle in dependency order. Tarjan's algorithm for strongly connected components, with a
    /// stack of its own: a chain of formulas can be as long as a sheet.
    /// </summary>
    private static List<List<FormulaCell>> FindCircles(List<FormulaCell> affected)
    {
        List<List<FormulaCell>> circles = [];
        Dictionary<FormulaCell, int> waiting = [];
        Queue<FormulaCell> ready = new();

        // What can be put in dependency order is in no circle, and that is nearly always everything.
        foreach (FormulaCell cell in affected)
        {
            int count = cell.Precedents.Count(precedent => precedent.Affected == true);
            waiting[cell] = count;

            if (count == 0)
            {
                ready.Enqueue(cell);
            }
        }

        while (ready.Count > 0)
        {
            foreach (FormulaCell dependent in ready.Dequeue().Dependents)
            {
                if (dependent.Affected == false)
                {
                    continue;
                }

                waiting[dependent]--;

                if (waiting[dependent] == 0)
                {
                    ready.Enqueue(dependent);
                }
            }
        }

        Dictionary<FormulaCell, int> numbers = [];
        Dictionary<FormulaCell, int> lowest = [];
        HashSet<FormulaCell> open = [];
        Stack<FormulaCell> component = new();
        Stack<(FormulaCell Cell, int Next)> path = new();

        foreach (FormulaCell start in affected)
        {
            if (waiting[start] == 0 || numbers.ContainsKey(start) == true)
            {
                continue;
            }

            path.Push((start, 0));

            while (path.Count > 0)
            {
                (FormulaCell cell, int next) = path.Pop();

                if (next == 0)
                {
                    numbers[cell] = numbers.Count;
                    lowest[cell] = numbers[cell];
                    component.Push(cell);
                    open.Add(cell);
                }
                else if (open.Contains(cell.Dependents[next - 1]) == true)
                {
                    lowest[cell] = Math.Min(lowest[cell], lowest[cell.Dependents[next - 1]]);
                }

                if (next < cell.Dependents.Count)
                {
                    path.Push((cell, next + 1));
                    FormulaCell dependent = cell.Dependents[next];

                    if (numbers.ContainsKey(dependent) == false && waiting[dependent] > 0)
                    {
                        path.Push((dependent, 0));
                    }

                    continue;
                }

                if (lowest[cell] != numbers[cell])
                {
                    continue;
                }

                List<FormulaCell> members = [];

                while (open.Contains(cell) == true)
                {
                    FormulaCell member = component.Pop();
                    open.Remove(member);
                    members.Add(member);
                }

                if (members.Count > 1)
                {
                    members.Sort((left, right) => (left.Sheet.Index, left.Row, left.Column).CompareTo((right.Sheet.Index, right.Row, right.Column)));
                    circles.Add(members);

                    foreach (FormulaCell member in members)
                    {
                        member.Circle = members;
                    }
                }
            }
        }

        // A circle is found after those that depend on it.
        circles.Reverse();

        return circles;
    }

    /// <summary>The formulas in a circular reference and those that depend on one: what cannot be put in dependency order.</summary>
    private HashSet<FormulaCell> InCircles()
    {
        Dictionary<FormulaCell, int> waiting = [];
        Queue<FormulaCell> ready = new();

        foreach (FormulaCell cell in cells.Values)
        {
            waiting[cell] = cell.Precedents.Count;

            if (cell.Precedents.Count == 0)
            {
                ready.Enqueue(cell);
            }
        }

        while (ready.Count > 0)
        {
            foreach (FormulaCell dependent in ready.Dequeue().Dependents)
            {
                waiting[dependent]--;

                if (waiting[dependent] == 0)
                {
                    ready.Enqueue(dependent);
                }
            }
        }

        return [.. cells.Values.Where(cell => waiting[cell] > 0 || cell.ReadsItself == true)];
    }

    /// <summary>The formulas whose arrays spill into a range: reading a spilled cell depends on its anchor.</summary>
    private IEnumerable<FormulaCell> AnchorsSpillingInto(RangeReference range)
    {
        foreach (((int row, int column), (int lastRow, int lastColumn)) in range.Sheet.Spills)
        {
            bool overlaps = row <= range.LastRow && lastRow >= range.FirstRow && column <= range.LastColumn && lastColumn >= range.FirstColumn;

            if (overlaps == true && cells.TryGetValue((range.Sheet, row, column), out FormulaCell? anchor) == true)
            {
                yield return anchor;
            }
        }
    }

    private IEnumerable<FormulaCell> FormulaCellsIn(RangeReference range)
    {
        if (indexes.TryGetValue(range.Sheet, out SheetIndex? index) == false)
        {
            return [];
        }

        return index.Within(range);
    }

    private const string SpillError = "#SPILL!";

    private void Calculate(FormulaCell cell)
    {
        cell.State = CellState.InProgress;
        Value result = Value.Name;
        bool dynamic = cell.Sheet.TryGetEntry(cell.Row, cell.Column, out CellEntry? entry) == true && entry.Cell.Dynamic == true;
        bool outerArrayUsed = evaluator.ArrayUsed;
        bool outerLifting = evaluator.Lifting;
        evaluator.ArrayUsed = false;
        evaluator.Lifting = dynamic;

        if (cell.Tree is not null)
        {
            EvaluationContext context = cell.Context;

            using (ValueArray.BeginFormula())
            {
                Value raw = evaluator.Evaluate(cell.Tree, context);

                if (dynamic == true)
                {
                    result = Spill(cell, raw, context);
                }
                else
                {
                    result = evaluator.Dereference(raw, context);
                }
            }
        }

        if (result.IsBlank == true)
        {
            result = Value.FromNumber(0);
        }

        // A formula that gave an array is a dynamic array formula also when it could not spill:
        // written as an ordinary one, Excel would show its first value instead of #SPILL!.
        bool spilling = cell.Sheet.Spills.ContainsKey((cell.Row, cell.Column)) == true || (result.IsError == true && result.Text == SpillError);
        cell.ArrayFormula = dynamic == true && (evaluator.ArrayUsed == true || spilling == true);
        evaluator.ArrayUsed = outerArrayUsed;
        evaluator.Lifting = outerLifting;
        cell.Result = result;
        cell.State = CellState.Done;
    }

    /// <summary>
    /// The result of a dynamic array formula. An array (or a range of more than one cell) spills:
    /// its values go into the cells below and to the right, and the formula's own cell shows the
    /// first. When a cell in the way holds something, or the array would leave the sheet, the
    /// formula is #SPILL! and spills nothing.
    /// </summary>
    private Value Spill(FormulaCell cell, Value raw, EvaluationContext context)
    {
        Worksheet sheet = cell.Sheet;
        sheet.Spills.TryGetValue((cell.Row, cell.Column), out (int LastRow, int LastColumn) before);
        bool spilledBefore = sheet.Spills.ContainsKey((cell.Row, cell.Column));
        bool wide = raw.Kind == ValueKind.Array || (raw.Kind == ValueKind.Reference && raw.Reference!.IsSingleCell == false);

        if (wide == false)
        {
            Forget(cell, spilledBefore);

            return evaluator.Dereference(raw, context);
        }

        ValueArray array;

        try
        {
            array = evaluator.ToValueArray(raw);
        }
        catch (ArrayTooLargeException)
        {
            // A range alone in the cell becomes an array first here, where the evaluator no longer catches it.
            Forget(cell, spilledBefore);

            return Value.Num;
        }

        if (array.Rows == 0 || array.Columns == 0)
        {
            Forget(cell, spilledBefore);

            return Value.Calc;
        }

        if (array.Rows == 1 && array.Columns == 1)
        {
            Forget(cell, spilledBefore);

            return Spilled(array[0, 0]);
        }

        int lastRow = cell.Row + array.Rows - 1;
        int lastColumn = cell.Column + array.Columns - 1;

        if (sheet.CanSpill(cell.Row, cell.Column, lastRow, lastColumn) == false)
        {
            Forget(cell, spilledBefore);

            return Value.Error(SpillError);
        }

        CellValue[,] values = new CellValue[array.Rows, array.Columns];

        for (int row = 0; row < array.Rows; row++)
        {
            for (int column = 0; column < array.Columns; column++)
            {
                Style style = sheet[cell.Row + row, cell.Column + column].Style;
                values[row, column] = ToCellValue(Spilled(array[row, column]), style, book.Uses1904Dates);
            }
        }

        sheet.Spill(cell.Row, cell.Column, values);

        if (spilledBefore == false || before != (lastRow, lastColumn))
        {
            spillsMoved = true;
        }

        return Spilled(array[0, 0]);
    }

    /// <summary>An item of a spilled array as a cell shows it: a blank is 0, as in Excel.</summary>
    private static Value Spilled(Value item)
    {
        if (item.IsBlank == true)
        {
            return Value.FromNumber(0);
        }

        if (item.Kind is ValueKind.Lambda or ValueKind.Reference or ValueKind.Array)
        {
            return Value.Calc;
        }

        return item;
    }

    private void Forget(FormulaCell cell, bool spilledBefore)
    {
        if (spilledBefore == true)
        {
            cell.Sheet.ClearSpill(cell.Row, cell.Column);
            spillsMoved = true;
        }
    }

    /// <summary>A cell of a spilled array is read: its anchor is calculated first if it is waiting.</summary>
    private SpilledCell CalculateAnchor(Worksheet sheet, int row, int column)
    {
        if (cells.TryGetValue((sheet, row, column), out FormulaCell? anchor) == false || anchor.Affected == false || anchor.State == CellState.Done)
        {
            return SpilledCell.Stored;
        }

        if (anchor.State == CellState.NotStarted)
        {
            CalculateOne(anchor);

            return SpilledCell.ReadAgain;
        }

        if (calculating.TryPeek(out FormulaCell? reader) == true && ReferenceEquals(reader, anchor) == true)
        {
            return SpilledCell.Blank;
        }

        if (iterating == true)
        {
            return SpilledCell.Stored;
        }

        MarkCircle(anchor);

        return SpilledCell.Blank;
    }

    /// <summary>A formula cell read during the recalculation: its new value, calculated now if needed.</summary>
    private bool TryReadPending(Worksheet sheet, int row, int column, out Value value)
    {
        value = Value.Blank;

        if (cells.TryGetValue((sheet, row, column), out FormulaCell? cell) == false || cell.Affected == false)
        {
            return false;
        }

        switch (cell.State)
        {
            case CellState.Done:
                value = cell.Result;

                break;

            case CellState.InProgress:
                if (iterating == true)
                {
                    // A circle calculated again reads the value its cell had in the round before.
                    value = cell.Result;

                    break;
                }

                MarkCircle(cell);
                value = Value.FromNumber(0);

                break;

            default:
                CalculateOne(cell);
                value = cell.Result;

                break;
        }

        return true;
    }

    /// <summary>The longest circle that is calculated to see whether its formulas read each other; each call takes some of the stack.</summary>
    private const int MaxCircleDepth = 100;

    /// <summary>The formulas being calculated, each called for by the one below it.</summary>
    private readonly Stack<FormulaCell> calculating = new();

    /// <summary>The arrays that were in a circle through a cell they spilled into, kept from one pass to the next.</summary>
    private readonly HashSet<(Worksheet Sheet, int Row, int Column)> spillsInCircles = [];

    /// <summary>Set while the formulas of circular references are calculated in rounds.</summary>
    private bool iterating;

    /// <summary>
    /// Excel's iterative calculation: the formulas in circles, and what depends on them, are calculated
    /// in rounds in sheet, row and column order, each from the values of the round before (at first
    /// the values they had), until a round changes no number by MaxChange or more, or MaxIterations
    /// rounds are done. Excel gives the same: =A1+1 is 100 after one recalculation, 200 after two.
    /// </summary>
    private void Iterate(List<FormulaCell> circle, IterativeCalculation iteration, CancellationToken cancellationToken)
    {
        iterating = true;

        foreach (FormulaCell cell in circle)
        {
            cell.Result = evaluator.FromCellValue(cell.Sheet[cell.Row, cell.Column].Value);
            cell.State = CellState.Done;
            cell.Circular = false;
        }

        for (int round = 0; round < iteration.MaxIterations; round++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            double change = 0;

            foreach (FormulaCell cell in circle)
            {
                Value before = cell.Result;
                CalculateAlone(cell);
                change = Math.Max(change, Change(before, cell.Result));
            }

            if (change < iteration.MaxChange)
            {
                break;
            }
        }

        iterating = false;
    }

    /// <summary>How much a value changed in a round: the difference of two numbers, otherwise nothing or everything.</summary>
    private static double Change(Value before, Value after)
    {
        if (before.Kind == ValueKind.Number && after.Kind == ValueKind.Number)
        {
            return Math.Abs(after.Number - before.Number);
        }

        if (before.Equals(after) == true)
        {
            return 0;
        }

        return double.PositiveInfinity;
    }

    private void Store(FormulaCell cell)
    {
        Style style = cell.Sheet[cell.Row, cell.Column].Style;
        cell.Sheet.SetCalculated(cell.Row, cell.Column, ToCellValue(cell.Result, style, book.Uses1904Dates));
        cell.Sheet.SetArrayFormula(cell.Row, cell.Column, cell.ArrayFormula);
    }

    /// <summary>A result as a cell value. A number in a cell with a date format becomes a date.</summary>
    internal static CellValue ToCellValue(Value result, Style style, bool uses1904)
    {
        switch (result.Kind)
        {
            case ValueKind.Number:
                if (style.NumberFormat is not null && NumberFormats.IsDateFormat(style.NumberFormat) == true && ExcelDate.TryFromSerial(result.Number, uses1904, out DateTime date) == true)
                {
                    return CellValue.Date(date);
                }

                return CellValue.Number(result.Number);

            case ValueKind.Text when result.Text!.Length > CellValue.MaxTextLength:
                return CellValue.Error("#VALUE!");

            case ValueKind.Text:
                return CellValue.Text(result.Text!);

            case ValueKind.Bool:
                return CellValue.Bool(result.Bool);

            case ValueKind.Error:
                return CellValue.Error(result.Text!);

            // A function cannot be shown in a cell: =LAMBDA(x, x) is #CALC! in Excel.
            case ValueKind.Lambda:
                return CellValue.Error("#CALC!");

            default:
                return CellValue.Number(0);
        }
    }

    private static string Describe(FormulaCell cell)
    {
        return FormulaLexer.QuoteSheet(cell.Sheet.Name) + "!" + new CellAddress(cell.Row, cell.Column).ToString();
    }

    private enum CellState
    {
        NotStarted,
        InProgress,
        Done,
    }

    private sealed class FormulaCell(Worksheet sheet, int row, int column)
    {
        public Worksheet Sheet { get; } = sheet;

        public int Row { get; } = row;

        public int Column { get; } = column;

        public Node? Tree { get; set; }

        /// <summary>For a cell of a shared formula, how far it is from the first cell, whose parsed formula <see cref="Tree"/> is.</summary>
        public int RowShift { get; set; }

        /// <inheritdoc cref="RowShift"/>
        public int ColumnShift { get; set; }

        public EvaluationContext Context => new(Sheet, Row, Column, null, RowShift, ColumnShift);

        public IReadOnlyList<RangeReference> Ranges { get; set; } = [];

        public List<FormulaCell> Precedents { get; } = [];

        public List<FormulaCell> Dependents { get; } = [];

        public bool Volatile { get; set; }

        /// <summary>Whether the formula is written as a dynamic array formula (see <see cref="Worksheet.IsArrayFormula"/>).</summary>
        public bool ArrayFormula { get; set; }

        public bool Affected { get; set; }

        /// <summary>Whether the formula was found to read itself, directly or through others.</summary>
        public bool Circular { get; set; }

        /// <summary>Whether the formula refers to its own cell; whether it also reads it depends on the values.</summary>
        public bool ReadsItself { get; set; }

        /// <summary>The formulas this one refers to in a circle, itself included, until they are calculated; otherwise null.</summary>
        public List<FormulaCell>? Circle { get; set; }

        /// <summary>Whether the formulas that depend on this one have been told that it is calculated.</summary>
        public bool Finished { get; set; }

        public int Waiting { get; set; }

        public CellState State { get; set; }

        public Value Result { get; set; }
    }

    /// <summary>
    /// The formula cells of one sheet, by row and by column, so that the cells inside a range are
    /// found without visiting every formula. A whole column, as in SUMIF(B:B,...), spans every
    /// row; walking the rows for it made 10 000 such formulas take 9 seconds to connect. The
    /// index takes whichever way has fewer rows or columns with formulas in the range.
    /// </summary>
    private sealed class SheetIndex
    {
        private readonly Dictionary<int, List<FormulaCell>> byRow = [];
        private readonly Dictionary<int, List<FormulaCell>> byColumn = [];
        private int[]? rowKeys;
        private List<FormulaCell>[]? rowLists;
        private int[]? columnKeys;
        private List<FormulaCell>[]? columnLists;

        public void Add(FormulaCell cell)
        {
            AddTo(byRow, cell.Row, cell);
            AddTo(byColumn, cell.Column, cell);
            rowKeys = null;
            columnKeys = null;
        }

        public IEnumerable<FormulaCell> Within(RangeReference range)
        {
            if (rowKeys is null || columnKeys is null)
            {
                (rowKeys, rowLists) = Sorted(byRow);
                (columnKeys, columnLists) = Sorted(byColumn);
            }

            (int firstRowIndex, int rowCount) = Span(rowKeys, range.FirstRow, range.LastRow);
            (int firstColumnIndex, int columnCount) = Span(columnKeys, range.FirstColumn, range.LastColumn);

            if (columnCount <= rowCount)
            {
                return Collect(columnLists!, firstColumnIndex, columnCount, cell => cell.Row, range.FirstRow, range.LastRow);
            }

            return Collect(rowLists!, firstRowIndex, rowCount, cell => cell.Column, range.FirstColumn, range.LastColumn);
        }

        private static void AddTo(Dictionary<int, List<FormulaCell>> index, int key, FormulaCell cell)
        {
            if (index.TryGetValue(key, out List<FormulaCell>? list) == false)
            {
                list = [];
                index[key] = list;
            }

            list.Add(cell);
        }

        /// <summary>The keys ascending, and each key's cells sorted by the other coordinate, so that both can be searched.</summary>
        private static (int[] Keys, List<FormulaCell>[] Lists) Sorted(Dictionary<int, List<FormulaCell>> index)
        {
            int[] keys = [.. index.Keys.Order()];
            List<FormulaCell>[] lists = new List<FormulaCell>[keys.Length];

            for (int position = 0; position < keys.Length; position++)
            {
                lists[position] = index[keys[position]];
                lists[position].Sort(static (left, right) => (left.Row, left.Column).CompareTo((right.Row, right.Column)));
            }

            return (keys, lists);
        }

        /// <summary>Where the keys from <paramref name="first"/> to <paramref name="last"/> start, and how many there are.</summary>
        private static (int Start, int Count) Span(int[] keys, int first, int last)
        {
            int start = LowerBound(keys, first);
            int end = LowerBound(keys, last + 1);

            return (start, end - start);
        }

        private static int LowerBound(int[] keys, int value)
        {
            int found = Array.BinarySearch(keys, value);

            if (found < 0)
            {
                return ~found;
            }

            return found;
        }

        private static IEnumerable<FormulaCell> Collect(List<FormulaCell>[] lists, int start, int count, Func<FormulaCell, int> other, int first, int last)
        {
            for (int position = start; position < start + count; position++)
            {
                List<FormulaCell> list = lists[position];
                int low = 0;
                int high = list.Count;

                // The list is sorted by the other coordinate (row for a column, column for a row): find where the range starts.
                while (low < high)
                {
                    int middle = (low + high) / 2;

                    if (other(list[middle]) < first)
                    {
                        low = middle + 1;
                    }
                    else
                    {
                        high = middle;
                    }
                }

                for (int index = low; index < list.Count && other(list[index]) <= last; index++)
                {
                    yield return list[index];
                }
            }
        }
    }
}
