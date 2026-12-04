using System;
using System.Collections.Generic;

namespace Avig.Kalkyl.Generators;

/// <summary>A function call found in a formula: the name as written, where it starts, and how many arguments it has.</summary>
internal sealed class FormulaCall
{
    public FormulaCall(string name, int start)
    {
        Name = name;
        Start = start;
    }

    public string Name { get; }

    /// <summary>The position of the name in the formula.</summary>
    public int Start { get; }

    public int Arguments { get; set; }

    /// <summary>The text of each argument, trimmed, for the names LET and LAMBDA bind.</summary>
    public List<string> ArgumentTexts { get; } = [];
}

/// <summary>
/// Reads a formula far enough to check it at compile time: the function calls with their numbers
/// of arguments, and the mistakes that make it unreadable (a parenthesis, a quote or a bracket not
/// closed). It does not evaluate anything; the formula engine has the full parser.
/// </summary>
internal sealed class FormulaScanner
{
    private readonly string text;
    private int position;

    private FormulaScanner(string text)
    {
        this.text = text;
    }

    public List<FormulaCall> Calls { get; } = [];

    /// <summary>The names LET and LAMBDA bind, which may be called like functions: LET(f, LAMBDA(x, x*2), f(3)).</summary>
    public HashSet<string> LocalNames { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>What is wrong with the formula's shape, or null.</summary>
    public string? Error { get; private set; }

    /// <summary>Where the mistake is, in the formula.</summary>
    public int ErrorPosition { get; private set; }

    public static FormulaScanner Scan(string formula)
    {
        FormulaScanner scanner = new(formula);
        scanner.Run();

        return scanner;
    }

    private void Run()
    {
        if (text.StartsWith("=", StringComparison.Ordinal) == true)
        {
            position = 1;
        }

        if (text.Substring(position).Trim().Length == 0)
        {
            Fail("The formula is empty.", position);

            return;
        }

        // Each open parenthesis: the call it belongs to (null for one that only groups), and the
        // position after it, where its argument starts.
        Stack<(FormulaCall? Call, int ArgumentStart, int Open)> open = new();
        int braces = 0;

        while (position < text.Length && Error is null)
        {
            char character = text[position];

            if (character == '"')
            {
                SkipQuoted('"', "A text in the formula has no closing quote.");
            }
            else if (character == '\'')
            {
                SkipQuoted('\'', "A sheet name in the formula has no closing apostrophe.");
            }
            else if (character == '[')
            {
                SkipBrackets();
            }
            else if (character == '{')
            {
                braces++;
                position++;
            }
            else if (character == '}')
            {
                if (braces == 0)
                {
                    Fail("The formula has a } without a {.", position);

                    return;
                }

                braces--;
                position++;
            }
            else if (character == '(')
            {
                open.Push((null, position + 1, position));
                position++;
            }
            else if (character == ')')
            {
                if (open.Count == 0)
                {
                    Fail("The formula has a ) without a (.", position);

                    return;
                }

                (FormulaCall? call, int argumentStart, _) = open.Pop();

                if (call is not null)
                {
                    string argument = text.Substring(argumentStart, position - argumentStart).Trim();

                    // NOW() has none; F(1,) has two, the last empty.
                    if (argument.Length > 0 || call.Arguments > 0)
                    {
                        call.Arguments++;
                        call.ArgumentTexts.Add(argument);
                    }

                    Bind(call);
                }

                position++;
            }
            else if (character == ',' && braces == 0 && open.Count > 0)
            {
                (FormulaCall? call, int argumentStart, int at) = open.Pop();

                if (call is not null)
                {
                    call.Arguments++;
                    call.ArgumentTexts.Add(text.Substring(argumentStart, position - argumentStart).Trim());
                }

                open.Push((call, position + 1, at));
                position++;
            }
            else if (IsNameStart(character) == true)
            {
                int start = position;

                while (position < text.Length && IsNamePart(text[position]) == true)
                {
                    position++;
                }

                string name = text.Substring(start, position - start);

                if (position < text.Length && text[position] == '(')
                {
                    FormulaCall call = new(name, start);
                    Calls.Add(call);
                    open.Push((call, position + 1, position));
                    position++;
                }
            }
            else
            {
                position++;
            }
        }

        if (Error is null && open.Count > 0)
        {
            Fail("A ( in the formula is not closed.", open.Peek().Open);
        }
        else if (Error is null && braces > 0)
        {
            Fail("A { in the formula is not closed.", text.Length);
        }
    }

    /// <summary>The names a LET binds (every other argument but the last) or a LAMBDA takes (all but the last).</summary>
    private void Bind(FormulaCall call)
    {
        string name = Unprefixed(call.Name);

        if (string.Equals(name, "LET", StringComparison.OrdinalIgnoreCase) == true)
        {
            for (int index = 0; index < call.ArgumentTexts.Count - 1; index += 2)
            {
                LocalNames.Add(Unprefixed(call.ArgumentTexts[index]));
            }
        }
        else if (string.Equals(name, "LAMBDA", StringComparison.OrdinalIgnoreCase) == true)
        {
            for (int index = 0; index < call.ArgumentTexts.Count - 1; index++)
            {
                LocalNames.Add(Unprefixed(call.ArgumentTexts[index]));
            }
        }
    }

    /// <summary>A name without the prefixes a file gives newer functions and LAMBDA parameters (_xlfn., _xlws., _xlpm.).</summary>
    public static string Unprefixed(string name)
    {
        foreach (string prefix in new[] { "_xlfn._xlws.", "_xlfn.", "_xlws.", "_xlpm.", "_xleta." })
        {
            if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) == true)
            {
                return name.Substring(prefix.Length);
            }
        }

        return name;
    }

    private void SkipQuoted(char quote, string error)
    {
        int start = position;
        position++;

        while (position < text.Length)
        {
            if (text[position] == quote)
            {
                // A doubled quote is one quote inside.
                if (position + 1 < text.Length && text[position + 1] == quote)
                {
                    position += 2;

                    continue;
                }

                position++;

                return;
            }

            position++;
        }

        Fail(error, start);
    }

    /// <summary>A structured reference's brackets, which may nest ([[#This Row],[Amount]]); an apostrophe escapes the next character.</summary>
    private void SkipBrackets()
    {
        int start = position;
        int depth = 0;

        while (position < text.Length)
        {
            char character = text[position];

            if (character == '\'' && position + 1 < text.Length)
            {
                position += 2;

                continue;
            }

            if (character == '[')
            {
                depth++;
            }
            else if (character == ']')
            {
                depth--;

                if (depth == 0)
                {
                    position++;

                    return;
                }
            }

            position++;
        }

        Fail("A [ in the formula is not closed.", start);
    }

    private void Fail(string message, int at)
    {
        Error = message;
        ErrorPosition = at;
    }

    private static bool IsNameStart(char character)
    {
        return char.IsLetter(character) == true || character == '_' || character == '\\';
    }

    private static bool IsNamePart(char character)
    {
        return char.IsLetterOrDigit(character) == true || character is '_' or '.' or '\\' or '$';
    }
}
