using System.Globalization;
using System.Text;

namespace Avig.Kalkyl.FxGen;

/// <summary>One argument of a function in the table.</summary>
/// <param name="Name">The parameter's name.</param>
/// <param name="Kind">N, T, L, R, V or F.</param>
/// <param name="Repeat">"" once, "?" optional, "+" one or more, "*" any number.</param>
public sealed record FxArgument(string Name, char Kind, string Repeat);

/// <summary>A function in the table: its Excel name, its method name, what it gives and its arguments.</summary>
/// <param name="Name">The Excel name, such as SUMIFS.</param>
/// <param name="Method">The method on Fx, such as SumIfs.</param>
/// <param name="Returns">N, T, L, R or A; '!' when the method is written by hand.</param>
/// <param name="Arguments">The arguments; a repeating pair is in <paramref name="Pair"/>.</param>
/// <param name="Pair">The pair that repeats, or empty.</param>
/// <param name="PairRepeat">"+" when at least one pair is needed, "*" when none is.</param>
public sealed record FxFunction(string Name, string Method, char Returns, IReadOnlyList<FxArgument> Arguments, IReadOnlyList<FxArgument> Pair, string PairRepeat)
{
    /// <summary>Whether the method is written by hand in Fx.cs.</summary>
    public bool Manual => Returns == '!';

    /// <summary>The fewest arguments a call has.</summary>
    public int MinArguments => Arguments.Count(argument => argument.Repeat is "" or "+") + RequiredPairs;

    /// <summary>The most arguments a call has; 255 when they repeat.</summary>
    public int MaxArguments
    {
        get
        {
            if (Pair.Count > 0 || Arguments.Any(argument => argument.Repeat is "+" or "*") == true)
            {
                return 255;
            }

            return Arguments.Count;
        }
    }

    private int RequiredPairs
    {
        get
        {
            if (PairRepeat == "+")
            {
                return Pair.Count;
            }

            return 0;
        }
    }
}

/// <summary>Reads the table of functions and writes the Fx methods for them.</summary>
public static class FxGenerator
{
    /// <summary>The table, from the repository's root.</summary>
    public const string TablePath = "src/Avig.Kalkyl/Fx/functions.txt";

    /// <summary>The generated file, from the repository's root.</summary>
    public const string OutputPath = "src/Avig.Kalkyl/Fx/Fx.Functions.g.cs";

    /// <summary>The analyzer's table of the functions, from the repository's root.</summary>
    public const string FormulaTablePath = "src/Avig.Kalkyl.Generators/FormulaFunctions.g.cs";

    /// <summary>The repository's root above a folder: the one with Avig.Kalkyl.slnx.</summary>
    /// <param name="start">The folder to start from.</param>
    /// <param name="root">The root.</param>
    /// <returns>False when there is none.</returns>
    public static bool TryFindRoot(string start, out string root)
    {
        DirectoryInfo? folder = new(start);
        root = string.Empty;

        while (folder is not null)
        {
            if (File.Exists(Path.Combine(folder.FullName, "Avig.Kalkyl.slnx")) == true)
            {
                root = folder.FullName;

                return true;
            }

            folder = folder.Parent;
        }

        return false;
    }

    /// <summary>The functions in the table, in its order.</summary>
    /// <param name="table">The table's text.</param>
    /// <returns>The functions.</returns>
    public static IReadOnlyList<FxFunction> Parse(string table)
    {
        ArgumentNullException.ThrowIfNull(table);
        List<FxFunction> functions = [];

        foreach (string raw in table.Split('\n'))
        {
            string line = raw.Trim();

            if (line.Length == 0 || line.StartsWith('#') == true)
            {
                continue;
            }

            string[] parts = line.Split(' ', StringSplitOptions.RemoveEmptyEntries);

            if (parts.Length < 3 || parts[2].Length != 1)
            {
                throw new FormatException("A line of the table has no name, method or result: " + line);
            }

            List<FxArgument> arguments = [];
            List<FxArgument> pair = [];
            string pairRepeat = string.Empty;

            foreach (string part in parts.Skip(3))
            {
                if (part.StartsWith('[') == true)
                {
                    int close = part.IndexOf(']', StringComparison.Ordinal);
                    pair.AddRange(part[1..close].Split(',').Select(ParseArgument));
                    pairRepeat = part[(close + 1)..];

                    continue;
                }

                arguments.Add(ParseArgument(part));
            }

            functions.Add(new FxFunction(parts[0], parts[1], parts[2][0], arguments, pair, pairRepeat));
        }

        return functions;
    }

    /// <summary>
    /// The table the formula analyzer and the Fx refactoring read: each function's name, its Fx
    /// method (empty for one written by hand, which the refactoring leaves alone) and its fewest and
    /// most arguments.
    /// </summary>
    /// <param name="table">The table's text.</param>
    /// <returns>The file's text, with CRLF line ends.</returns>
    public static string GenerateFormulaTable(string table)
    {
        StringBuilder builder = new();
        builder.Append("""
            // <auto-generated>
            // Made by tools/Avig.Kalkyl.FxGen from src/Avig.Kalkyl/Fx/functions.txt. Change the table and
            // run the tool (dotnet run --project tools/Avig.Kalkyl.FxGen) instead of changing this file.
            // </auto-generated>

            #nullable enable

            using System;
            using System.Collections.Generic;

            namespace Avig.Kalkyl.Generators;

            /// <summary>The worksheet functions Avig.Kalkyl calculates: Fx method, fewest and most arguments.</summary>
            internal static class FormulaFunctions
            {
                public static readonly Dictionary<string, (string Method, int Min, int Max)> All = new(StringComparer.OrdinalIgnoreCase)
                {

            """);

        foreach (FxFunction function in Parse(table))
        {
            string method = function.Method;

            if (function.Manual == true)
            {
                method = string.Empty;
            }

            builder.Append("        [\"").Append(function.Name).Append("\"] = (\"").Append(method).Append("\", ")
                .Append(function.MinArguments.ToString(System.Globalization.CultureInfo.InvariantCulture)).Append(", ")
                .Append(function.MaxArguments.ToString(System.Globalization.CultureInfo.InvariantCulture)).Append("),\n");
        }

        builder.Append("    };\n}\n");

        return builder.ToString().Replace("\r\n", "\n", StringComparison.Ordinal).Replace("\n", "\r\n", StringComparison.Ordinal);
    }

    /// <summary>The C# file with a method on Fx for every function in the table not written by hand.</summary>
    /// <param name="table">The table's text.</param>
    /// <returns>The file's text, with CRLF line ends.</returns>
    public static string Generate(string table)
    {
        StringBuilder builder = new();
        builder.Append("""
            // <auto-generated>
            // Made by tools/Avig.Kalkyl.FxGen from Fx/functions.txt. Change the table and run the tool
            // (dotnet run --project tools/Avig.Kalkyl.FxGen) instead of changing this file.
            // </auto-generated>

            #nullable enable

            namespace Avig.Kalkyl;

            /// <content>The worksheet functions, generated from Fx/functions.txt.</content>
            public static partial class Fx
            {

            """);

        bool first = true;

        foreach (FxFunction function in Parse(table).Where(function => function.Manual == false))
        {
            if (first == false)
            {
                builder.Append('\n');
            }

            first = false;
            WriteMethod(builder, function);
        }

        builder.Append("}\n");

        return builder.ToString().Replace("\r\n", "\n", StringComparison.Ordinal).Replace("\n", "\r\n", StringComparison.Ordinal);
    }

    private static FxArgument ParseArgument(string text)
    {
        int colon = text.IndexOf(':', StringComparison.Ordinal);

        if (colon <= 0 || colon + 1 >= text.Length)
        {
            throw new FormatException("An argument is not name:Kind: " + text);
        }

        return new FxArgument(text[..colon], text[colon + 1], text[(colon + 2)..]);
    }

    private static void WriteMethod(StringBuilder builder, FxFunction function)
    {
        List<string> parameters = [];
        List<string> body = [];
        List<string> initial = [];

        foreach (FxArgument argument in function.Arguments)
        {
            string type = TypeOf(argument.Kind);

            switch (argument.Repeat)
            {
                case "?":
                    parameters.Add(type + "? " + argument.Name + " = null");
                    initial.Add(argument.Name);

                    break;

                case "+":
                    parameters.Add(type + " " + argument.Name);
                    parameters.Add("params " + type + "[] more");
                    body.Add("ArgumentNullException.ThrowIfNull(" + argument.Name + ");");
                    initial.Add(argument.Name);

                    break;

                case "*":
                    parameters.Add("params " + type + "[] " + argument.Name);

                    break;

                default:
                    parameters.Add(type + " " + argument.Name);
                    body.Add("ArgumentNullException.ThrowIfNull(" + argument.Name + ");");
                    initial.Add(argument.Name);

                    break;
            }
        }

        if (function.PairRepeat == "+")
        {
            foreach (FxArgument argument in function.Pair)
            {
                parameters.Add(TypeOf(argument.Kind) + " " + argument.Name);
                body.Add("ArgumentNullException.ThrowIfNull(" + argument.Name + ");");
                initial.Add(argument.Name);
            }
        }

        if (function.Pair.Count > 0)
        {
            string elements = string.Join(", ", function.Pair.Select(argument => TypeOf(argument.Kind) + " " + Pascal(argument.Name)));
            parameters.Add("params (" + elements + ")[] more");
        }

        builder.Append("    /// <summary>Excel's ").Append(function.Name).Append(" function.</summary>\n");
        builder.Append("    public static ").Append(ReturnTypeOf(function.Returns)).Append(' ').Append(function.Method).Append('(').Append(string.Join(", ", parameters)).Append(")\n");
        builder.Append("    {\n");

        foreach (string line in body)
        {
            builder.Append("        ").Append(line).Append('\n');
        }

        builder.Append("        List<FxValue?> arguments = [").Append(string.Join(", ", initial)).Append("];\n");

        foreach (FxArgument argument in function.Arguments)
        {
            if (argument.Repeat == "+")
            {
                builder.Append("        AddAll(arguments, more, nameof(more));\n");
            }

            if (argument.Repeat == "*")
            {
                builder.Append("        AddAll(arguments, ").Append(argument.Name).Append(", nameof(").Append(argument.Name).Append("));\n");
            }
        }

        if (function.Pair.Count > 0)
        {
            builder.Append("        ArgumentNullException.ThrowIfNull(more);\n\n");
            builder.Append("        foreach ((").Append(string.Join(", ", function.Pair.Select(argument => TypeOf(argument.Kind) + " " + Pascal(argument.Name)))).Append(") item in more)\n");
            builder.Append("        {\n");

            foreach (FxArgument argument in function.Pair)
            {
                builder.Append("            ArgumentNullException.ThrowIfNull(item.").Append(Pascal(argument.Name)).Append(", nameof(more));\n");
                builder.Append("            arguments.Add(item.").Append(Pascal(argument.Name)).Append(");\n");
            }

            builder.Append("        }\n\n");
        }

        builder.Append("        return Call<").Append(ReturnTypeOf(function.Returns)).Append(">(\"").Append(function.Name).Append("\", arguments);\n");
        builder.Append("    }\n");
    }

    private static string Pascal(string name)
    {
        return char.ToUpper(name[0], CultureInfo.InvariantCulture) + name[1..];
    }

    private static string TypeOf(char kind)
    {
        return kind switch
        {
            'N' => "FxNumber",
            'T' => "FxText",
            'L' => "FxLogical",
            'R' => "FxReference",
            'F' => "FxLambda",
            'V' => "FxValue",
            _ => throw new FormatException("Unknown kind of argument: " + kind),
        };
    }

    private static string ReturnTypeOf(char kind)
    {
        return kind switch
        {
            'N' => "FxNumber",
            'T' => "FxText",
            'L' => "FxLogical",
            'R' => "FxReference",
            'A' => "FxAny",
            _ => throw new FormatException("Unknown kind of result: " + kind),
        };
    }
}
