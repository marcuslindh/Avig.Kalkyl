using System.Globalization;
using System.Text.RegularExpressions;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>recalc</c> — calculating only what changed gives what calculating everything gives. The same edits are made to
/// two small workbooks full of formulas that refer to each other; now and then one calculates the changed cells and
/// what depends on them, the other every formula, and then the two must be equal, cell by cell.
/// </summary>
internal static class RecalculateTarget
{
    public const int StepLength = 5;

    private const int MaxSteps = 60;

    private const int Rows = 9;

    private const int Columns = 6;

    /// <summary>{0} and {1} are cells, {2} is a range, {3} a cell on the other sheet.</summary>
    private static readonly string[] Formulas =
    [
        "{0}+1", "{0}*{1}", "SUM({2})", "{3}&\"x\"", "IF({0}>2,{1},{3})", "IFERROR({0}/{1},-1)", "SEQUENCE(3)", "{2}*2", "SORT({2})", "COUNTIF({2},\">1\")",
        "INDEX({2},2,1)", "SUM({0}#)", "INDIRECT(\"{0}\")+1", "OFFSET({0},1,0)", "SUM(A:A)", "Name1+{0}", "LET(x,{0},x+x)", "XLOOKUP({0},{2},{2},\"none\")",
        "SUBTOTAL(9,{2})", "SUBTOTAL(109,{2})", "MAX({2},{3})", "UNIQUE({2})", "SUM(First:Second!{0})", "VLOOKUP({0},{2},1,FALSE)", "COUNT({2})", "NOW()+{0}", "ROW()+COLUMN()", "FILTER({2},{2}>1,0)",
        "SUMPRODUCT({2},{2})", "TEXT({0},\"0.0\")", "{0}={1}", "SUM(Table1[Two])", "CHOOSE({0},{1},{3})", "MAP({2},LAMBDA(v,v+{0}))",
    ];

    /// <summary>The formulas above that spill.</summary>
    private static readonly Regex Arrays = new("SEQUENCE|SORT|UNIQUE|FILTER|MAP|[*]2$|XLOOKUP");

    private static readonly string[] Texts = ["", "a", "2", "x", "TRUE"];

    public static FuzzTarget Create()
    {
        return new FuzzTarget("recalc", "calculating what changed gives the same as calculating everything", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        byte[] recipe = new byte[random.Next(4, MaxSteps + 1) * StepLength];
        random.NextBytes(recipe);

        return recipe;
    }

    private static async Task RunAsync(byte[] input)
    {
        Workbook changed = NewWorkbook();
        Workbook whole = NewWorkbook();
        List<byte[]> steps = [.. input.Chunk(StepLength).Where(step => step.Length == StepLength).Take(MaxSteps)];

        for (int index = 0; index < steps.Count; index++)
        {
            string did = Do(changed, steps[index]);
            _ = Do(whole, steps[index]);

            if (PackageTarget.DumpDirectory.Length > 0)
            {
                Console.WriteLine($"  {index + 1}. {did}");
            }

            // Not after every step: what several changes do together is what the graph can miss.
            if (did.Length > 0 && index + 1 < steps.Count && steps[index][0] < 200)
            {
                continue;
            }

            using CancellationTokenSource stop = new(TimeSpan.FromSeconds(3));
            await changed.RecalculateAsync(RecalculationScope.Changed, stop.Token);
            RecalculationReport report = await whole.RecalculateAsync(RecalculationScope.All, stop.Token);

            // An array in a circle through what it spills has no settled answer, in Excel either: it depends on which came first.
            if (report.CircularReferences.Count > 0 && whole.Sheets.SelectMany(sheet => sheet.Rows).SelectMany(row => row.Cells).Any(cell => cell.Formula is not null && Arrays.IsMatch(cell.Formula) == true))
            {
                return;
            }

            DamagedFile.Compare($"Calculating what changed up to step {index + 1} differs from calculating everything", DamagedFile.Describe(whole, true, false, null), DamagedFile.Describe(changed, true, false, null));

            // And once more changes nothing.
            await changed.RecalculateAsync(RecalculationScope.All, stop.Token);
            DamagedFile.Compare($"Calculating everything after step {index + 1} changes what was calculated", DamagedFile.Describe(whole, true, false, null), DamagedFile.Describe(changed, true, false, null));
        }
    }

    private static Workbook NewWorkbook()
    {
        Workbook book = Workbook.Create();
        book.Clock = FixedClock.Instance;
        book.Culture = CultureInfo.GetCultureInfo("en-US");

        foreach (string name in new[] { "First", "Second" })
        {
            if (book.AddSheet(name).IsSuccess(out Worksheet? sheet) == false)
            {
                throw new InvalidOperationException("The start of the recipe cannot be built.");
            }

            for (int row = 0; row < Rows; row++)
            {
                for (int column = 0; column < 3; column++)
                {
                    sheet[row, column] = (row * 3 % 5) + column;
                }
            }
        }

        Worksheet first = book.Sheets[0];
        first["L1"] = "One";
        first["M1"] = "Two";
        first["M2"] = 4;
        first["M3"] = 5;
        _ = first.AddTable(new Table("Table1"), "L1:M3");
        _ = book.DefineName("Name1", "First!$B$2");

        return book;
    }

    private static string Do(Workbook book, byte[] step)
    {
        Worksheet sheet = book.Sheets[step[1] % book.Sheets.Count];
        Worksheet other = book.Sheets[(step[1] + 1) % book.Sheets.Count];
        int row = step[2] % Rows;
        int column = (step[2] / Rows) % Columns;
        CellAddress cell = new(row, column);
        string where = $"{sheet.Name} {cell}";

        switch (step[0] % 20)
        {
            case 0 or 1 or 2 or 3:
                sheet[row, column] = step[3] % 7;

                return $"{where} = {step[3] % 7}";
            case 4:
                sheet[row, column] = Texts[step[3] % Texts.Length];

                return $"{where} = '{Texts[step[3] % Texts.Length]}'";
            case 5:
                sheet.Clear(row, column);

                return $"{where} cleared";
            case 6:
                return $"{sheet.Name} insert {step[3] % 2 + 1} rows at {row}: {sheet.InsertRows(row, step[3] % 2 + 1).IsSuccess(out _, out _)}";
            case 7:
                return $"{sheet.Name} delete row {row}: {sheet.DeleteRows(row, 1).IsSuccess(out _, out _)}";
            case 8:
                sheet.SetRowHidden(row, (step[3] & 1) == 1);

                return $"{sheet.Name} row {row} hidden {(step[3] & 1) == 1}";
            case 9:
                return $"Name1 is {where}: {book.DefineName("Name1", $"{sheet.Name}!{new CellAddress(row, column)}").IsSuccess(out _, out _)}";
            default:
                CellAddress one = new(step[3] % Rows, (step[3] / Rows) % Columns);
                CellAddress two = new(step[4] % Rows, (step[4] / Rows) % Columns);
                CellRange range = new(new CellAddress(Math.Min(one.Row, two.Row), Math.Min(one.Column, two.Column)), new CellAddress(Math.Max(one.Row, two.Row), Math.Max(one.Column, two.Column)));
                string formula = string.Format(CultureInfo.InvariantCulture, Formulas[(step[0] + step[4]) % Formulas.Length], one, two, range, $"{other.Name}!{one}");
                sheet.SetFormula(row, column, formula);

                return $"{where} = {formula}";
        }
    }
}
