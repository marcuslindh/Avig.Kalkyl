using System.Buffers.Binary;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace Avig.Kalkyl.Fuzz;

/// <summary>
/// <c>xlsx-edit</c> — a real workbook and up to 30 calls in a row, as a program that edits it would make them. Each call
/// has tests of its own; what this looks for is what one leaves behind for the next. Three things must hold: rows put in
/// and taken out again leave the workbook as it was, saving and opening gives the same workbook, and saving in the middle
/// of the calls makes no difference to what they end in.
/// </summary>
internal static class EditTarget
{
    /// <summary>The file (4 bytes), after which step to save in between (1 byte) and what to check (1 byte).</summary>
    private const int Header = 6;

    /// <summary>The call, the row, the column, how many, and two bytes for what the call needs besides.</summary>
    private const int StepLength = 6;

    private const int MaxSteps = 30;

    /// <summary>A file has dates only as numbers with a date format, so a number given one, or a date given another format, comes back as the other.</summary>
    private static readonly Regex DateValue = new(@"(?<= )Date (\d{4}-\d\d-\d\dT[\d:.]+)");

    private static readonly Regex NumberValue = new(@"(?<= Number )-?\d+\.\d{7,}(?= )");

    private static string Rounded(Match number)
    {
        return Math.Round(double.Parse(number.Value, CultureInfo.InvariantCulture), 6).ToString("R", CultureInfo.InvariantCulture);
    }

    private static string Serial(Match date)
    {
        DateTime time = DateTime.Parse(date.Groups[1].Value, CultureInfo.InvariantCulture);
        double days = (time - new DateTime(1899, 12, 30)).TotalDays;

        if (days < 61)
        {
            days--;
        }

        return "Number " + Math.Round(days, 6).ToString("R", CultureInfo.InvariantCulture);
    }

    /// <summary>What was added is numbered after what the drawing has then, so the numbers depend on when it was saved.</summary>
    private static readonly Regex DrawingName = new("( drawing DrawingInfo { )Name = [^,]*, ");

    private static readonly Regex GivenWhenWritten = new("( drawing DrawingInfo { )Name = [^,]*, |( format [^ ]+ (?:containsText|notContainsText|beginsWith|endsWith) ).*");

    public static FuzzTarget Create()
    {
        return new FuzzTarget("xlsx-edit", "a real workbook and up to 30 calls that change it; saving in between makes no difference", RunAsync, Generate);
    }

    private static byte[] Generate(Random random)
    {
        int steps = random.Next(2, 9);

        if (random.Next(4) == 0)
        {
            steps = random.Next(9, MaxSteps + 1);
        }

        byte[] recipe = new byte[Header + (steps * StepLength)];
        random.NextBytes(recipe);

        return recipe;
    }

    private static async Task RunAsync(byte[] input)
    {
        if (input.Length < Header + StepLength)
        {
            return;
        }

        (_, string name, byte[] file) = RealFiles.PickSmall(BinaryPrimitives.ReadUInt32LittleEndian(input));
        List<byte[]> steps = [.. input.Skip(Header).Chunk(StepLength).Where(step => step.Length == StepLength).Take(MaxSteps)];
        int middle = input[4] % steps.Count;
        await PackageTarget.DumpAsync("input.xlsx", file);

        if (PackageTarget.DumpDirectory.Length > 0)
        {
            Console.WriteLine($"File: {name}, saved in between after step {middle + 1}");
        }

        if ((await OpenAsync(file)).IsSuccess(out Workbook? whole) == false || whole.Sheets.Count == 0)
        {
            return;
        }

        try
        {
            await CheckAsync(file, steps, middle, input[5]);
        }
        catch (InvalidDataException exception)
        {
            throw new InvariantViolationException("A workbook that is not damaged is called damaged.", exception);
        }
    }

    /// <summary>Takes away every step the finding does not need, and prints and saves what is left.</summary>
    public static async Task<byte[]> ShrinkAsync(byte[] input)
    {
        string wanted = await FailureOfAsync(input);
        bool shorter = wanted.Length > 0;

        while (shorter == true)
        {
            shorter = false;

            for (int step = ((input.Length - Header) / StepLength) - 1; step >= 0; step--)
            {
                byte[] without = [.. input.Take(Header + (step * StepLength)), .. input.Skip(Header + ((step + 1) * StepLength))];

                for (int middle = 0; middle < Math.Max(1, (without.Length - Header) / StepLength); middle++)
                {
                    without[4] = (byte)middle;

                    if (await FailureOfAsync(without) == wanted)
                    {
                        input = [.. without];
                        shorter = true;

                        break;
                    }
                }
            }
        }

        return input;
    }

    /// <summary>What kind of failure an input gives: the start of the message, without what differs from one input to another.</summary>
    private static async Task<string> FailureOfAsync(byte[] input)
    {
        try
        {
            await RunAsync(input);

            return string.Empty;
        }
        catch (Exception exception)
        {
            string message = Regex.Replace(exception.Message, "[0-9]+", "0");
            string kind = Regex.Match(message, " (drawing|format|validation|table|link|note|comment|name|row|column|pivot cache|sparklines|merged) ").Value;

            return exception.GetType().Name + message[..Math.Min(message.Length, 38)] + kind;
        }
    }

    private static async Task CheckAsync(byte[] file, List<byte[]> steps, int middle, byte checks)
    {
        (Workbook book, List<string> outcomes) = await RunStepsAsync(file, steps, -1, true);

        // What a workbook made here can do and one from a file cannot, and the reverse, is in the documentation (moving a
        // chart's data, say). From the first call with two answers on there is nothing to compare, so the calls stop there.
        (Workbook interrupted, List<string> interruptedOutcomes) = await RunStepsAsync(file, steps, middle, false);
        int same = outcomes.Zip(interruptedOutcomes).TakeWhile(pair => pair.First == pair.Second).Count();

        if (PackageTarget.DumpDirectory.Length > 0)
        {
            for (int index = 0; index < outcomes.Count; index++)
            {
                Console.WriteLine($"  {index + 1}. {outcomes[index]}");

                if (same == index)
                {
                    Console.WriteLine($"     with the save in between: {interruptedOutcomes[index]}");
                }
            }
        }

        if (same < steps.Count)
        {
            steps = steps[..same];
            (book, _) = await RunStepsAsync(file, steps, -1, false);
            (interrupted, _) = await RunStepsAsync(file, steps, middle, false);
        }

        List<string> expected = DamagedFile.Describe(book, true, false, null);
        await DumpAsync("edited.txt", expected);
        byte[] saved = await DamagedFile.SaveAsync(book);
        await PackageTarget.DumpAsync("saved.xlsx", saved);
        List<string> reopened = DamagedFile.Describe(await DamagedFile.OpenSavedAsync(saved, DamagedFile.Limits), true, false, null);
        await DumpAsync("saved.txt", reopened);
        DamagedFile.Compare("The saved file differs from what was saved", Unnamed(expected), Unnamed(reopened));

        if (middle < steps.Count)
        {
            // Errors that a file has no word for (#SPILL!) are saved as #VALUE!, so this too is compared as saved.
            byte[] savedInterrupted = await DamagedFile.SaveAsync(interrupted);
            await PackageTarget.DumpAsync("saved-interrupted.xlsx", savedInterrupted);
            List<string> actual = DamagedFile.Describe(await DamagedFile.OpenSavedAsync(savedInterrupted, DamagedFile.Limits), true, false, null);
            await DumpAsync("interrupted.txt", actual);
            DamagedFile.Compare($"Saving after step {middle + 1} changes what the steps end in", Ordered(reopened), Ordered(actual));
        }

        // The validator is slow, so it judges one file in four.
        if ((checks & 3) == 0)
        {
            SchemaJudge.Check(file, saved);
        }
    }

    /// <summary>What was added here gets its name, and a rule on texts its formula, when it is written: before that they are empty.</summary>
    private static List<string> Unnamed(List<string> lines)
    {
        List<string> given = [.. lines.Select(line => NumberValue.Replace(DateValue.Replace(GivenWhenWritten.Replace(line, "$1$2"), Serial), Rounded))];

        // The names of the workbook are written in another order than they were defined in.
        return [.. given.Where(line => line.StartsWith("name ", StringComparison.Ordinal) == true).Order(StringComparer.Ordinal), .. given.Where(line => line.StartsWith("name ", StringComparison.Ordinal) == false)];
    }

    /// <summary>One rule over two ranges is what a rule added over both is when some cells between them are cleared.</summary>
    private static IEnumerable<string> OneRange(string line)
    {
        Match rule = SeveralRanges.Match(line);

        if (rule.Success == false)
        {
            return [line];
        }

        return rule.Groups[2].Value.Split(' ').Select(range => rule.Groups[1].Value + range + rule.Groups[3].Value);
    }

    private static readonly Regex SeveralRanges = new("^(.* validation DataValidationInfo { Ranges = )([^,]*)(,.*)$");

    /// <summary>In which order a sheet lists its notes, comments, links and drawings says nothing; that of its rules does.</summary>
    private static List<string> Ordered(List<string> lines)
    {
        List<string> unnamed = [.. lines.Select(line => DrawingName.Replace(line, "$1")).SelectMany(OneRange)];

        return [.. unnamed.Where(line => line.Contains(" format ", StringComparison.Ordinal) == true), .. unnamed.Order(StringComparer.Ordinal)];
    }

    private static async Task DumpAsync(string name, List<string> lines)
    {
        await PackageTarget.DumpAsync(name, Encoding.UTF8.GetBytes(string.Join("\n", lines)));
    }

    /// <summary>Makes the calls and says what each answered.</summary>
    private static async Task<(Workbook Book, List<string> Outcomes)> RunStepsAsync(byte[] file, List<byte[]> steps, int saveAfter, bool check)
    {
        (await OpenAsync(file)).IsSuccess(out Workbook? opened);
        Workbook book = opened!;
        List<string> outcomes = [];

        for (int index = 0; index < steps.Count; index++)
        {
            outcomes.Add(await EditSteps.RunAsync(book, steps[index], check));

            if (index == saveAfter)
            {
                byte[] saved = await DamagedFile.SaveAsync(book);
                await PackageTarget.DumpAsync("between.xlsx", saved);
                book = await DamagedFile.OpenSavedAsync(saved, DamagedFile.Limits);
                book.Clock = FixedClock.Instance;
            }
        }

        return (book, outcomes);
    }

    private static async Task<Result<Workbook>> OpenAsync(byte[] file)
    {
        Result<Workbook> opened = await Workbook.OpenAsync(new MemoryStream(file), DamagedFile.Limits);

        if (opened.IsSuccess(out Workbook? book) == true)
        {
            book.Culture = CultureInfo.GetCultureInfo("en-US");
            book.Clock = FixedClock.Instance;
        }

        return opened;
    }
}
