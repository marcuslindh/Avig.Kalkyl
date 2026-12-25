using System.Text.RegularExpressions;

namespace Avig.Kalkyl.Formulas.Functions;

/// <summary>
/// REGEXTEST, REGEXEXTRACT and REGEXREPLACE. A pattern can come from a file, so it must not be
/// able to hang the process: patterns run with <see cref="RegexOptions.NonBacktracking"/>,
/// which takes time linear in the text, and the few that need backtracking (backreferences,
/// lookarounds) get a time limit, past which the formula is #CALC!. Excel uses PCRE2, whose
/// syntax .NET shares for everything but those rarer constructs.
/// </summary>
internal static class RegexFunctions
{
    private const int CacheSize = 64;

    private static readonly TimeSpan Timeout = TimeSpan.FromSeconds(1);

    private static readonly Dictionary<(string Pattern, bool IgnoreCase), Regex?> Cache = [];

    private static readonly Lock CacheLock = new();

    public static void Register(FunctionTable table)
    {
        table.Add("REGEXTEST", 2, 3, call => Lift(call, Test));
        table.Add("REGEXEXTRACT", 2, 4, Extract);
        table.Add("REGEXREPLACE", 3, 5, call => Lift(call, Replace));
    }

    /// <summary>REGEXTEST(text, pattern, [case_sensitivity]): whether the pattern matches somewhere in the text.</summary>
    private static Value Test(FunctionCall call, Value item)
    {
        if (TryText(call, item, out string text, out Value error) == false || TryRegex(call, 1, 2, out Regex? regex, out error) == false)
        {
            return error;
        }

        return Guard(() => Value.FromBool(regex.IsMatch(text)));
    }

    /// <summary>
    /// REGEXEXTRACT(text, pattern, [return_mode], [case_sensitivity]): 0 the first match, 1 every
    /// match, 2 the capturing groups of the first match, both as a row. No match is #N/A.
    /// </summary>
    private static Value Extract(FunctionCall call)
    {
        if (call.TryInteger(2, 0, out long mode, out Value error) == false)
        {
            return error;
        }

        if (mode is not (0 or 1 or 2))
        {
            return Value.ValueError;
        }

        if (mode == 0)
        {
            return Lift(call, (inner, item) => ExtractFirst(inner, item));
        }

        if (TryText(call, call.Scalar(0), out string text, out error) == false || TryRegex(call, 1, 3, out Regex? regex, out error) == false)
        {
            return error;
        }

        return Guard(() =>
        {
            if (mode == 1)
            {
                MatchCollection matches = regex.Matches(text);

                if (matches.Count == 0)
                {
                    return Value.NA;
                }

                ValueArray all = new(1, matches.Count);

                for (int index = 0; index < matches.Count; index++)
                {
                    all[0, index] = Value.FromText(matches[index].Value);
                }

                return Value.FromArray(all);
            }

            Match first = regex.Match(text);

            if (first.Success == false)
            {
                return Value.NA;
            }

            // Group 0 is the whole match; a pattern without groups of its own has nothing to give.
            if (first.Groups.Count == 1)
            {
                return Value.ValueError;
            }

            ValueArray groups = new(1, first.Groups.Count - 1);

            for (int index = 1; index < first.Groups.Count; index++)
            {
                groups[0, index - 1] = Value.FromText(first.Groups[index].Value);
            }

            return Value.FromArray(groups);
        });
    }

    private static Value ExtractFirst(FunctionCall call, Value item)
    {
        if (TryText(call, item, out string text, out Value error) == false || TryRegex(call, 1, 3, out Regex? regex, out error) == false)
        {
            return error;
        }

        return Guard(() =>
        {
            Match match = regex.Match(text);

            if (match.Success == false)
            {
                return Value.NA;
            }

            return Value.FromText(match.Value);
        });
    }

    /// <summary>
    /// REGEXREPLACE(text, pattern, replacement, [occurrence], [case_sensitivity]): every match
    /// replaced (occurrence 0), or only the n-th, counted from the end when negative. The
    /// replacement can name groups as $1.
    /// </summary>
    private static Value Replace(FunctionCall call, Value item)
    {
        if (TryText(call, item, out string text, out Value error) == false
            || TryRegex(call, 1, 4, out Regex? regex, out error) == false
            || call.TryText(2, out string replacement, out error) == false
            || call.TryInteger(3, 0, out long occurrence, out error) == false)
        {
            return error;
        }

        return Guard(() =>
        {
            if (occurrence == 0)
            {
                return Result(regex.Replace(text, replacement));
            }

            MatchCollection matches = regex.Matches(text);
            long wanted = occurrence - 1;

            if (occurrence < 0)
            {
                wanted = matches.Count + occurrence;
            }

            if (wanted < 0 || wanted >= matches.Count)
            {
                return Value.FromText(text);
            }

            Match match = matches[(int)wanted];

            return Result(text[..match.Index] + match.Result(replacement) + text[(match.Index + match.Length)..]);
        });
    }

    private static Value Result(string text)
    {
        if (text.Length > CellValue.MaxTextLength)
        {
            return Value.ValueError;
        }

        return Value.FromText(text);
    }

    /// <summary>The function for each item when the text is a range or an array, as Excel lifts these functions.</summary>
    private static Value Lift(FunctionCall call, Func<FunctionCall, Value, Value> body)
    {
        Value raw = call.Raw(0);

        if (raw.Kind == ValueKind.Array || (raw.Kind == ValueKind.Reference && raw.Reference!.IsSingleCell == false))
        {
            ValueArray source = call.Evaluator.ToValueArray(raw);
            ValueArray result = new(source.Rows, source.Columns);

            for (int row = 0; row < source.Rows; row++)
            {
                for (int column = 0; column < source.Columns; column++)
                {
                    result[row, column] = body(call, source[row, column]);
                }
            }

            return Value.FromArray(result);
        }

        return body(call, call.Scalar(0));
    }

    private static bool TryText(FunctionCall call, Value item, out string text, out Value error)
    {
        Value converted = Coerce.ToText(item, call.Conversion);
        text = string.Empty;
        error = Value.Blank;

        if (converted.IsError == true)
        {
            error = converted;

            return false;
        }

        text = converted.Text!;

        return true;
    }

    /// <summary>The pattern and case_sensitivity arguments as a regex; a pattern that does not parse is #VALUE!.</summary>
    private static bool TryRegex(FunctionCall call, int patternIndex, int caseIndex, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out Regex? regex, out Value error)
    {
        regex = null;

        if (call.TryText(patternIndex, out string pattern, out error) == false || call.TryInteger(caseIndex, 0, out long caseMode, out error) == false)
        {
            return false;
        }

        if (caseMode is not (0 or 1))
        {
            error = Value.ValueError;

            return false;
        }

        if (TryCompile(pattern, caseMode == 1, out regex) == false)
        {
            error = Value.ValueError;

            return false;
        }

        return true;
    }

    /// <summary>The pattern as a regex, from the cache when it was compiled before. False when it does not parse.</summary>
    private static bool TryCompile(string pattern, bool ignoreCase, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out Regex? regex)
    {
        lock (CacheLock)
        {
            if (Cache.TryGetValue((pattern, ignoreCase), out regex) == true)
            {
                return regex is not null;
            }
        }

        RegexOptions options = RegexOptions.CultureInvariant;

        if (ignoreCase == true)
        {
            options |= RegexOptions.IgnoreCase;
        }

        regex = null;

        try
        {
            regex = new Regex(pattern, options | RegexOptions.NonBacktracking);
        }
        catch (NotSupportedException)
        {
            // Backreferences, lookarounds and atomic groups need backtracking: with a time limit.
            try
            {
                regex = new Regex(pattern, options, Timeout);
            }
            catch (ArgumentException)
            {
                regex = null;
            }
        }
        catch (ArgumentException)
        {
            regex = null;
        }

        lock (CacheLock)
        {
            if (Cache.Count >= CacheSize)
            {
                Cache.Clear();
            }

            Cache[(pattern, ignoreCase)] = regex;
        }

        return regex is not null;
    }

    /// <summary>A match that takes longer than the time limit is #CALC!, not a hang.</summary>
    private static Value Guard(Func<Value> body)
    {
        try
        {
            return body();
        }
        catch (RegexMatchTimeoutException)
        {
            return Value.Calc;
        }
    }
}
