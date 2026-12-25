using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// Random formulas calculated here and by Excel. No other target knows what the right answer is; this one asks. It is
/// not a fuzz target but two steps with Excel in between: <c>--excel-formulas DIR</c> writes the formulas, the workbook
/// they read and what the engine makes of them, compare-with-excel.ps1 has Excel calculate the same, and
/// <c>--excel-compare DIR</c> lists where they differ. The arguments are of the types functions.txt says a function
/// takes, since a formula of random parts is an error in both and says nothing.
/// </summary>
internal static class ExcelFormulas
{
    /// <summary>What depends on the clock, chance, the computer or a service, and what Excel does not take in a cell.</summary>
    private static readonly HashSet<string> LeftOut = new(StringComparer.Ordinal)
    {
        "NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "CELL", "INFO", "HYPERLINK", "GETPIVOTDATA", "WEBSERVICE", "IMAGE", "ANCHORARRAY", "SINGLE", "ISOMITTED",
    };

    private static readonly string[] Numbers = ["0", "1", "2", "3", "5", "10", "-1", "-2.5", "0.5", "0.05", "0.95", "1.5", "7", "12", "100", "365", "45000", "45678.75", "1000000", "0.001", "A1", "A2", "A5", "A8", "B3", "B6"];

    private static readonly string[] Texts = ["\"\"", "\"a\"", "\"Hello World\"", "\"abcabc\"", "\"b\"", "\"10\"", "\"0.00\"", "\"yyyy-mm-dd\"", "\"a,b;c\"", "\",\"", "\"MMXXIV\"", "\"FF\"", "\"101\"", "\"3+4i\"", "\"[a-c]+\"", "C2", "C3", "C5"];

    private static readonly string[] Ranges = ["A1:A8", "B1:B8", "A1:B4", "C1:C8", "A1:D8", "D1:D8", "A2:A2", "A1:D1", "E1:E8"];

    private static readonly string[] Anything = ["{1,2,3}", "{1;2;3}", "{3,1;2,4}", "{\"a\",\"b\"}", "TRUE", "FALSE", "E1", "D4", "#N/A", "C1", "D2"];

    private static readonly string[] Criteria = ["\">2\"", "\"a*\"", "\"<>\"", "\"=5\"", "3", "\"apple\"", "\"?ear\"", "A3", "\"\""];

    private static readonly Regex Argument = new("^(?<name>[A-Za-z0-9]+):(?<kind>[NTLRVF])(?<many>[?+*]?)$");

    private sealed record Function(string Name, char Returns, List<string> Arguments);

    /// <summary>Writes formulas.txt, here.txt and data.xlsx in a folder.</summary>
    public static async Task<int> WriteAsync(string directory, int count, int seed)
    {
        Directory.CreateDirectory(directory);
        List<Function> functions = [.. await ReadTableAsync()];
        Random random = new(seed);
        Workbook book = NewData();
        Worksheet sheet = book.Sheets[0];
        List<string> formulas = [];
        List<string> results = [];
        await File.WriteAllBytesAsync(Path.Combine(directory, "data.xlsx"), await DamagedFile.SaveAsync(book));

        for (int index = 0; index < count; index++)
        {
            // Every function in turn, so that none is left to luck.
            Function function = functions[index % functions.Count];
            string formula = Call(random, functions, function, 2);
            sheet[0, 9] = Cell.FromFormula(formula);

            using (CancellationTokenSource stop = new(TimeSpan.FromSeconds(10)))
            {
                await book.RecalculateAsync(RecalculationScope.All, stop.Token);
            }

            formulas.Add(formula);
            results.Add(Result(sheet));
            sheet[0, 9] = 0;
        }

        await File.WriteAllLinesAsync(Path.Combine(directory, "formulas.txt"), formulas);
        await File.WriteAllLinesAsync(Path.Combine(directory, "here.txt"), results);
        Console.WriteLine($"{count} formulas over {functions.Count} functions in {directory}");

        return 0;
    }

    /// <summary>Compares here.txt with excel.txt, which compare-with-excel.ps1 wrote, and prints the differences by function.</summary>
    public static async Task<int> CompareAsync(string directory)
    {
        string[] formulas = await File.ReadAllLinesAsync(Path.Combine(directory, "formulas.txt"));
        string[] here = await File.ReadAllLinesAsync(Path.Combine(directory, "here.txt"));
        string[] excel = await File.ReadAllLinesAsync(Path.Combine(directory, "excel.txt"));
        Dictionary<string, List<string>> differences = new(StringComparer.Ordinal);
        int refused = 0;
        int errors = 0;
        int same = 0;

        for (int index = 0; index < Math.Min(formulas.Length, excel.Length); index++)
        {
            if (excel[index] == "refused")
            {
                refused++;

                continue;
            }

            if (AreSame(here[index], excel[index]) == true)
            {
                same++;

                if (excel[index].StartsWith("1x1|e", StringComparison.Ordinal) == true)
                {
                    errors++;
                }

                continue;
            }

            string name = formulas[index][..formulas[index].IndexOf('(', StringComparison.Ordinal)];

            if (differences.TryGetValue(name, out List<string>? list) == false)
            {
                list = [];
                differences.Add(name, list);
            }

            list.Add($"={formulas[index]}\n      here  {Shorten(here[index])}\n      Excel {Shorten(excel[index])}");
        }

        foreach ((string name, List<string> list) in differences.OrderBy(pair => pair.Key, StringComparer.Ordinal))
        {
            Console.WriteLine($"{name}: {list.Count}");

            foreach (string difference in list.OrderBy(text => text.Length).Take(3))
            {
                Console.WriteLine("   " + difference);
            }
        }

        Console.WriteLine($"{same} the same ({errors} of them errors), {differences.Values.Sum(list => list.Count)} different in {differences.Count} functions, {refused} Excel does not take.");

        return Math.Min(1, differences.Count);
    }

    private static string Shorten(string text)
    {
        return text[..Math.Min(text.Length, 160)];
    }

    private static string Readable(string item)
    {
        if (item.StartsWith('t') == true)
        {
            return $"'{InEnglish(item)}'";
        }

        return item;
    }

    private static bool AreSame(string here, string excel)
    {
        string[] left = here.Split('|');
        string[] right = excel.Split('|');

        // An error in one argument is given once here and in every cell of the array there: the same answer in more cells.
        if (left[^1].StartsWith('e') == true && left.Skip(1).Concat(right.Skip(1)).All(item => item == left[^1]) == true)
        {
            return true;
        }

        if (left.Length != right.Length || left[0] != right[0])
        {
            return false;
        }

        for (int index = 1; index < left.Length; index++)
        {
            if (left[index] == right[index] || InEnglish(left[index]) == InEnglish(right[index]))
            {
                continue;
            }

            if (left[index].StartsWith('n') == false || right[index].StartsWith('n') == false)
            {
                return false;
            }

            double one = double.Parse(left[index].AsSpan(1), CultureInfo.InvariantCulture);
            double two = double.Parse(right[index].AsSpan(1), CultureInfo.InvariantCulture);

            // Excel's own distributions are not exact to the last digits.
            if (Math.Abs(one - two) > 1e-8 * Math.Max(1e-4, Math.Max(Math.Abs(one), Math.Abs(two))))
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>The words Excel writes in the language of its menus, which the engine writes in English.</summary>
    private static string InEnglish(string item)
    {
        if (item.StartsWith('t') == false)
        {
            return item;
        }

        return Encoding.UTF8.GetString(Convert.FromBase64String(item[1..])).Replace("SANT", "TRUE", StringComparison.Ordinal).Replace("FALSKT", "FALSE", StringComparison.Ordinal).Replace("Totalt", "Total", StringComparison.Ordinal);
    }

    /// <summary>What the formula in J1 gives: the size, and each value with its kind.</summary>
    private static string Result(Worksheet sheet)
    {
        int rows = 1;
        int columns = 1;

        if (sheet.Spills.TryGetValue((0, 9), out (int LastRow, int LastColumn) end) == true)
        {
            rows = end.LastRow + 1;
            columns = end.LastColumn - 8;
        }

        StringBuilder text = new();
        text.Append(CultureInfo.InvariantCulture, $"{rows}x{columns}");

        for (int row = 0; row < Math.Min(rows, 40); row++)
        {
            for (int column = 0; column < Math.Min(columns, 40); column++)
            {
                text.Append('|').Append(Described(sheet[row, 9 + column].Value));
            }
        }

        return text.ToString();
    }

    private static string Described(CellValue value)
    {
        if (value.TryGetError(out string? code) == true)
        {
            return "e" + code;
        }

        if (value.TryGetText(out string? text) == true)
        {
            return "t" + Convert.ToBase64String(Encoding.UTF8.GetBytes(text));
        }

        if (value.TryGetBool(out bool logical) == true)
        {
            return "b" + logical;
        }

        if (value.TryGetNumber(out double number) == true)
        {
            return "n" + number.ToString("R", CultureInfo.InvariantCulture);
        }

        return "?" + value.Kind;
    }

    private static Workbook NewData()
    {
        Workbook book = Workbook.Create();
        book.Clock = FixedClock.Instance;

        // Excel on this computer reads and writes text as its own language does, so the engine must too.
        book.Culture = CultureInfo.CurrentCulture;

        if (book.AddSheet("Data").IsSuccess(out Worksheet? sheet) == false)
        {
            throw new InvalidOperationException("The data cannot be built.");
        }

        double[] first = [1, 2, 3, 5, 8, 13, 21, 34];
        double[] second = [4.5, -2, 7, 7, 0, 100, 0.25, 12];
        string[] words = ["apple", "Pear", "fig", "apple", "b c", "10", "zebra", "a"];

        for (int row = 0; row < 8; row++)
        {
            sheet[row, 0] = first[row];
            sheet[row, 1] = second[row];
            sheet[row, 2] = words[row];
            sheet[row, 4] = 45000 + (row * 31);
        }

        sheet["D1"] = true;
        sheet["D2"] = "text";
        sheet["D3"] = 3;
        sheet["D5"] = false;
        sheet["D6"] = -4;
        sheet["D8"] = 3;

        return book;
    }

    private static async Task<List<Function>> ReadTableAsync()
    {
        string table = Path.Combine(Program.ProjectDirectory(), "..", "..", "src", "Avig.Kalkyl", "Fx", "functions.txt");
        List<Function> functions = [];

        foreach (string line in await File.ReadAllLinesAsync(table))
        {
            string[] parts = line.Split(' ', StringSplitOptions.RemoveEmptyEntries);

            if (line.StartsWith('#') == true || parts.Length < 3 || LeftOut.Contains(parts[0]) == true || parts[0] is "LET" or "LAMBDA")
            {
                continue;
            }

            functions.Add(new Function(parts[0], parts[2].TrimStart('!').PadRight(1, 'A')[0], [.. parts.Skip(3)]));
        }

        return functions;
    }

    private static string Call(Random random, List<Function> functions, Function function, int depth)
    {
        List<string> arguments = [];
        int arrays = 0;

        foreach (string argument in function.Arguments)
        {
            // [a:K,b:K]+ is a pair that repeats.
            if (argument.StartsWith('[') == true)
            {
                int pairs = random.Next(1, 3);

                if (argument.EndsWith('*') == true)
                {
                    pairs = random.Next(0, 3);
                }

                string[] pair = argument[1..argument.LastIndexOf(']')].Split(',');

                for (int index = 0; index < pairs; index++)
                {
                    arguments.AddRange(pair.Select(each => Value(random, functions, function, each, depth, 0)));
                }

                continue;
            }

            Match match = Argument.Match(argument);

            if (match.Success == false)
            {
                continue;
            }

            string many = match.Groups["many"].Value;
            int count = many switch
            {
                "?" => random.Next(2),
                "+" => random.Next(1, 4),
                "*" => random.Next(0, 3),
                _ => 1,
            };

            // After an optional argument that is left out there can be no more.
            if (count == 0)
            {
                break;
            }

            for (int index = 0; index < count; index++)
            {
                if (match.Groups["kind"].Value != "F")
                {
                    arrays++;
                }

                arguments.Add(Value(random, functions, function, argument, depth, arrays));
            }
        }

        return $"{function.Name}({string.Join(',', arguments)})";
    }

    private static string Value(Random random, List<Function> functions, Function function, string argument, int depth, int arrays)
    {
        Match match = Argument.Match(argument);
        string name = match.Groups["name"].Value;
        char kind = match.Groups["kind"].Value.FirstOrDefault('V');

        if (kind == 'F')
        {
            return function.Name switch
            {
                "REDUCE" or "SCAN" or "MAKEARRAY" => "LAMBDA(x,y,x+y)",
                "MAP" when arrays == 2 => "LAMBDA(x,y,x&y)",
                "MAP" when arrays > 2 => "LAMBDA(x,y,z,x&y&z)",
                "BYROW" or "BYCOL" => "LAMBDA(x,SUM(x))",
                "MAP" => "LAMBDA(x,x*2)",
                _ => "SUM",
            };
        }

        if (name.Contains("criteria", StringComparison.OrdinalIgnoreCase) == true && kind == 'V')
        {
            return Inputs.Pick(random, Criteria);
        }

        if (depth > 0 && kind != 'R' && random.Next(5) == 0)
        {
            List<Function> fitting = [.. functions.Where(each => each.Returns == kind)];

            if (fitting.Count > 0)
            {
                return Call(random, functions, Inputs.Pick(random, fitting), depth - 1);
            }
        }

        return kind switch
        {
            'N' when random.Next(8) == 0 => Inputs.Pick(random, Ranges),
            'N' => Inputs.Pick(random, Numbers),
            'T' when random.Next(10) == 0 => Inputs.Pick(random, Numbers),
            'T' => Inputs.Pick(random, Texts),
            'L' => Inputs.Pick(random, ["TRUE", "FALSE", "1", "0", "A1>2"]),
            'R' => Inputs.Pick(random, Ranges),
            _ => random.Next(4) switch
            {
                0 => Inputs.Pick(random, Numbers),
                1 => Inputs.Pick(random, Anything),
                2 => Inputs.Pick(random, Texts),
                _ => Inputs.Pick(random, Ranges),
            },
        };
    }
}
