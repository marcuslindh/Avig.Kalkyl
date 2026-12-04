using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using Avig.Kalkyl.Generators;
using Microsoft.CodeAnalysis.CSharp;

namespace Avig.Kalkyl.CodeFixes;

/// <summary>
/// Turns a formula written as text into the C# that builds it with Fx:
/// <c>=ROUND(SUM(A1:A3)*1.25,0)</c> becomes <c>Fx.Round(Fx.Sum(Fx.Ref("A1:A3")) * 1.25, 0)</c>.
/// What has no Fx form (arrays, LET and LAMBDA, the intersection and union operators, a function
/// given as a value, an argument left empty at the end) gives no translation, and the refactoring
/// is not offered. The names of Fx and FxValue are the caller's: Fx where it is in scope, else global::Avig.Kalkyl.Fx.
/// </summary>
internal sealed class FormulaToFx
{

    private static readonly Regex ReferencePattern = new(
        @"\G(?:(?:'(?:[^']|'')+'|[A-Za-z_\\][\w.]*)!)?(?:\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?#?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d+:\$?\d+)(?![\w.(\[!])",
        RegexOptions.CultureInvariant);

    private static readonly Regex NumberPattern = new(@"\G\d+(?:\.\d+)?(?:[eE][+-]?\d+)?|\G\.\d+(?:[eE][+-]?\d+)?", RegexOptions.CultureInvariant);

    private static readonly Regex NamePattern = new(@"\G[\p{L}_\\][\p{L}\p{N}_.\\]*", RegexOptions.CultureInvariant);

    private readonly List<Token> tokens = [];
    private readonly Func<string, int, IReadOnlyList<string>> parameterNames;
    private readonly string fxType;
    private readonly string valueType;
    private int index;

    private FormulaToFx(Func<string, int, IReadOnlyList<string>> parameterNames, string fxType, string valueType)
    {
        this.parameterNames = parameterNames;
        this.fxType = fxType;
        this.valueType = valueType;
    }

    private enum Kind
    {
        Number,
        Text,
        Logical,
        Reference,
        Name,
        Function,
        Structured,
        Error,
        Operator,
        Open,
        Close,
        Comma,
        End,
    }

    /// <summary>
    /// The C# for a formula, or false when it has no Fx form. <paramref name="parameterNames"/> gives
    /// the parameter names of an Fx method that takes a number of arguments, for an argument left
    /// empty between others (named arguments then follow it).
    /// </summary>
    public static bool TryTranslate(string formula, Func<string, int, IReadOnlyList<string>> parameterNames, string fxType, string valueType, out string csharp)
    {
        csharp = string.Empty;
        FormulaToFx translator = new(parameterNames, fxType, valueType);

        if (translator.Lex(formula) == false)
        {
            return false;
        }

        Node node = translator.ParseExpression(0);

        if (node.Failed == true || translator.Peek.Kind != Kind.End)
        {
            return false;
        }

        csharp = node.Text;

        return true;
    }

    private Token Peek => tokens[index];

    private bool Lex(string formula)
    {
        int position = 0;

        if (formula.StartsWith("=", StringComparison.Ordinal) == true)
        {
            position = 1;
        }

        while (position < formula.Length)
        {
            char character = formula[position];

            if (char.IsWhiteSpace(character) == true)
            {
                position++;

                // Space between two operands is Excel's intersection operator, which Fx does not have.
                if (tokens.Count > 0 && IsOperand(tokens[tokens.Count - 1].Kind) == true)
                {
                    int next = position;

                    while (next < formula.Length && char.IsWhiteSpace(formula[next]) == true)
                    {
                        next++;
                    }

                    if (next < formula.Length && (char.IsLetterOrDigit(formula[next]) == true || formula[next] is '$' or '\'' or '(' or '"'))
                    {
                        return false;
                    }
                }

                continue;
            }

            if (character == '"')
            {
                int end = position + 1;
                StringBuilder text = new();

                while (true)
                {
                    if (end >= formula.Length)
                    {
                        return false;
                    }

                    if (formula[end] == '"')
                    {
                        if (end + 1 < formula.Length && formula[end + 1] == '"')
                        {
                            text.Append('"');
                            end += 2;

                            continue;
                        }

                        break;
                    }

                    text.Append(formula[end]);
                    end++;
                }

                tokens.Add(new Token(Kind.Text, text.ToString()));
                position = end + 1;

                continue;
            }

            if (character == '#')
            {
                if (string.Compare(formula, position, "#N/A", 0, 4, StringComparison.OrdinalIgnoreCase) == 0)
                {
                    tokens.Add(new Token(Kind.Error, "#N/A"));
                    position += 4;

                    continue;
                }

                return false;
            }

            Match reference = ReferencePattern.Match(formula, position);

            if (reference.Success == true && IsCellReference(reference.Value) == true)
            {
                tokens.Add(new Token(Kind.Reference, reference.Value));
                position += reference.Length;

                continue;
            }

            Match number = NumberPattern.Match(formula, position);

            if (number.Success == true)
            {
                tokens.Add(new Token(Kind.Number, number.Value));
                position += number.Length;

                continue;
            }

            Match name = NamePattern.Match(formula, position);

            if (name.Success == true)
            {
                string word = name.Value;
                position += name.Length;

                if (position < formula.Length && formula[position] == '(')
                {
                    tokens.Add(new Token(Kind.Function, FormulaScanner.Unprefixed(word)));
                    tokens.Add(new Token(Kind.Open, "("));
                    position++;
                }
                else if (position < formula.Length && formula[position] == '[')
                {
                    int end = BracketEnd(formula, position);

                    if (end < 0)
                    {
                        return false;
                    }

                    tokens.Add(new Token(Kind.Structured, word + "\u0001" + formula.Substring(position + 1, end - position - 1)));
                    position = end + 1;
                }
                else if (string.Equals(word, "TRUE", StringComparison.OrdinalIgnoreCase) == true || string.Equals(word, "FALSE", StringComparison.OrdinalIgnoreCase) == true)
                {
                    tokens.Add(new Token(Kind.Logical, word.ToUpperInvariant()));
                }
                else
                {
                    tokens.Add(new Token(Kind.Name, FormulaScanner.Unprefixed(word)));
                }

                continue;
            }

            switch (character)
            {
                case '(':
                    tokens.Add(new Token(Kind.Open, "("));
                    position++;

                    continue;
                case ')':
                    tokens.Add(new Token(Kind.Close, ")"));
                    position++;

                    continue;
                case ',':
                    tokens.Add(new Token(Kind.Comma, ","));
                    position++;

                    continue;
                case '<' when position + 1 < formula.Length && formula[position + 1] is '=' or '>':
                case '>' when position + 1 < formula.Length && formula[position + 1] == '=':
                    tokens.Add(new Token(Kind.Operator, formula.Substring(position, 2)));
                    position += 2;

                    continue;
                case '+' or '-' or '*' or '/' or '^' or '&' or '=' or '<' or '>' or '%':
                    tokens.Add(new Token(Kind.Operator, character.ToString()));
                    position++;

                    continue;
                default:
                    // An array ({1,2}), a structured reference without its table ([@Amount]), anything else.
                    return false;
            }
        }

        tokens.Add(new Token(Kind.End, string.Empty));

        return true;
    }

    private static bool IsOperand(Kind kind)
    {
        return kind is Kind.Number or Kind.Text or Kind.Logical or Kind.Reference or Kind.Name or Kind.Structured or Kind.Error or Kind.Close;
    }

    /// <summary>A reference whose columns are Excel's (A to XFD); LOG10 is a cell only when not followed by "(".</summary>
    private static bool IsCellReference(string text)
    {
        string cells = text.Substring(text.LastIndexOf('!') + 1).TrimEnd('#');

        foreach (string part in cells.Split(':'))
        {
            string letters = new([.. part.Where(char.IsLetter)]);

            if (letters.Length > 0 && (letters.Length > 3 || (letters.Length == 3 && string.CompareOrdinal(letters.ToUpperInvariant(), "XFD") > 0)))
            {
                return false;
            }
        }

        return true;
    }

    private static int BracketEnd(string formula, int start)
    {
        int depth = 0;

        for (int position = start; position < formula.Length; position++)
        {
            char character = formula[position];

            if (character == '\'' && position + 1 < formula.Length)
            {
                position++;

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
                    return position;
                }
            }
        }

        return -1;
    }

    /// <summary>Excel's binary operators: precedence (higher binds tighter) and the C# form.</summary>
    private static bool TryBinary(string symbol, out int precedence, out string csharp)
    {
        (precedence, csharp) = symbol switch
        {
            "^" => (60, "^"),
            "*" => (50, "*"),
            "/" => (50, "/"),
            "+" => (40, "+"),
            "-" => (40, "-"),
            "&" => (30, "&"),
            "=" => (20, "=="),
            "<>" => (20, "!="),
            "<" => (20, "<"),
            ">" => (20, ">"),
            "<=" => (20, "<="),
            ">=" => (20, ">="),
            _ => (0, string.Empty),
        };

        return precedence > 0;
    }

    /// <summary>A precedence-climbing parser over the tokens; each node carries its C# text.</summary>
    private Node ParseExpression(int minimum)
    {
        Node left = ParseUnary();

        while (left.Failed == false && Peek.Kind == Kind.Operator)
        {
            if (Peek.Text == "%")
            {
                index++;
                left = Node.Postfix(Literal(left).Text + ".Percent()");

                continue;
            }

            if (TryBinary(Peek.Text, out int precedence, out string csharp) == false || precedence < minimum)
            {
                break;
            }

            index++;
            Node right = ParseExpression(precedence + 1);

            if (right.Failed == true)
            {
                return Node.Fail;
            }

            if (csharp == "^")
            {
                left = Node.Postfix(Primary(Literal(left)) + ".Power(" + right.Text + ")");

                continue;
            }

            if (left.IsLiteral == true && right.IsLiteral == true)
            {
                left = Literal(left);
            }

            int own = CSharpPrecedence(csharp);
            left = Node.Binary(Wrap(left, own, false) + " " + csharp + " " + Wrap(right, own, true), own);
        }

        return left;
    }

    private Node ParseUnary()
    {
        if (Peek.Kind == Kind.Operator && Peek.Text is "-" or "+")
        {
            string symbol = Peek.Text;
            index++;
            Node operand = ParseUnary();

            if (operand.Failed == true)
            {
                return Node.Fail;
            }

            // Excel's unary plus does nothing.
            if (symbol == "+")
            {
                return operand;
            }

            if (operand.Kind == NodeKind.Number && operand.Text.StartsWith("-", StringComparison.Ordinal) == false)
            {
                return Node.Literal(NodeKind.Number, "-" + operand.Text);
            }

            string inner = operand.Text;

            if (operand.Precedence < 14 || operand.Text.StartsWith("-", StringComparison.Ordinal) == true)
            {
                inner = "(" + inner + ")";
            }

            if (operand.IsLiteral == true)
            {
                inner = "((" + valueType + ")" + operand.Text + ")";
            }

            return Node.Binary("-" + inner, 14);
        }

        return ParsePrimary();
    }

    private Node ParsePrimary()
    {
        Token token = Peek;
        index++;

        switch (token.Kind)
        {
            case Kind.Number:
                return Node.Literal(NodeKind.Number, token.Text);
            case Kind.Text:
                return Node.Literal(NodeKind.Text, SymbolDisplay.FormatLiteral(token.Text, true));
            case Kind.Logical:
                return Node.Literal(NodeKind.Logical, token.Text.ToLowerInvariant());
            case Kind.Error:
                return Node.Postfix(fxType + "." + FormulaFunctions.All["NA"].Method + "()");
            case Kind.Reference:
                return Node.Postfix(fxType + ".Ref(" + SymbolDisplay.FormatLiteral(token.Text, true) + ")");
            case Kind.Name:
                // A function given as a value (GROUPBY(…, SUM)) has no Fx form here.
                if (FormulaFunctions.All.ContainsKey(token.Text) == true)
                {
                    return Node.Fail;
                }

                return Node.Postfix(fxType + ".Name(" + SymbolDisplay.FormatLiteral(token.Text, true) + ")");
            case Kind.Structured:
                return Structured(token.Text);
            case Kind.Function:
                return Call(token.Text);
            case Kind.Open:
                Node inner = ParseExpression(0);

                if (inner.Failed == true || Peek.Kind != Kind.Close)
                {
                    return Node.Fail;
                }

                index++;

                return inner;
            default:
                return Node.Fail;
        }
    }

    private Node Call(string name)
    {
        if (FormulaFunctions.All.TryGetValue(name, out (string Method, int Min, int Max) function) == false || function.Method.Length == 0)
        {
            return Node.Fail;
        }

        // The "(" after the name.
        index++;
        List<Node> arguments = [];

        if (Peek.Kind == Kind.Close)
        {
            index++;
        }
        else
        {
            while (true)
            {
                if (Peek.Kind is Kind.Comma or Kind.Close)
                {
                    arguments.Add(Node.Missing);
                }
                else
                {
                    Node argument = ParseExpression(0);

                    if (argument.Failed == true)
                    {
                        return Node.Fail;
                    }

                    arguments.Add(argument);
                }

                if (Peek.Kind == Kind.Comma)
                {
                    index++;

                    continue;
                }

                if (Peek.Kind == Kind.Close)
                {
                    index++;

                    break;
                }

                return Node.Fail;
            }
        }

        // Fx leaves out what is not given at the end, so an argument written empty there cannot be kept.
        if (arguments.Count > 0 && arguments[arguments.Count - 1].IsMissing == true)
        {
            return Node.Fail;
        }

        List<string> written = [];
        IReadOnlyList<string> names = [];
        bool named = false;

        for (int position = 0; position < arguments.Count; position++)
        {
            Node argument = arguments[position];

            if (argument.IsMissing == true)
            {
                if (named == false)
                {
                    names = parameterNames(function.Method, arguments.Count);
                }

                if (names.Count < arguments.Count)
                {
                    return Node.Fail;
                }

                named = true;

                continue;
            }

            if (named == true)
            {
                written.Add(names[position] + ": " + argument.Text);
            }
            else
            {
                written.Add(argument.Text);
            }
        }

        return Node.Postfix(fxType + "." + function.Method + "(" + string.Join(", ", written) + ")");
    }

    /// <summary>Sales[Amount], Sales[#All], Sales[[#This Row],[Amount]], Sales[[Jan]:[Mar]] as Fx.Table(…).</summary>
    private Node Structured(string token)
    {
        int separator = token.IndexOf('\u0001');
        string table = token.Substring(0, separator);
        string inside = token.Substring(separator + 1).Trim();
        string start = fxType + ".Table(" + SymbolDisplay.FormatLiteral(table, true) + ")";

        if (inside.Length == 0)
        {
            return Node.Postfix(start + ".Data");
        }

        if (inside[0] != '[')
        {
            string special = Special(inside);

            if (special.Length > 0)
            {
                return Node.Postfix(start + "." + special);
            }

            if (inside.StartsWith("#", StringComparison.Ordinal) == true || inside.StartsWith("@", StringComparison.Ordinal) == true)
            {
                return Node.Fail;
            }

            return Node.Postfix(start + "[" + SymbolDisplay.FormatLiteral(Unescape(inside), true) + "]");
        }

        List<string> items = [];
        int position = 0;

        while (position < inside.Length)
        {
            if (inside[position] == '[')
            {
                int end = BracketEnd(inside, position);

                if (end < 0)
                {
                    return Node.Fail;
                }

                items.Add(inside.Substring(position + 1, end - position - 1));
                position = end + 1;
            }
            else if (inside[position] is ',' or ' ')
            {
                position++;
            }
            else if (inside[position] == ':')
            {
                items.Add(":");
                position++;
            }
            else
            {
                return Node.Fail;
            }
        }

        if (items.Count == 2 && items[1] != ":" && string.Equals(items[0], "#This Row", StringComparison.OrdinalIgnoreCase) == true)
        {
            return Node.Postfix(start + ".ThisRow(" + SymbolDisplay.FormatLiteral(Unescape(items[1]), true) + ")");
        }

        if (items.Count == 2 && string.Equals(items[0], "#Headers", StringComparison.OrdinalIgnoreCase) == true)
        {
            return Node.Postfix(start + ".Header(" + SymbolDisplay.FormatLiteral(Unescape(items[1]), true) + ")");
        }

        if (items.Count == 2 && string.Equals(items[0], "#Totals", StringComparison.OrdinalIgnoreCase) == true)
        {
            return Node.Postfix(start + ".Total(" + SymbolDisplay.FormatLiteral(Unescape(items[1]), true) + ")");
        }

        if (items.Count == 3 && items[1] == ":" && items[0].StartsWith("#", StringComparison.Ordinal) == false && items[2].StartsWith("#", StringComparison.Ordinal) == false)
        {
            return Node.Postfix(start + ".Columns(" + SymbolDisplay.FormatLiteral(Unescape(items[0]), true) + ", " + SymbolDisplay.FormatLiteral(Unescape(items[2]), true) + ")");
        }

        if (items.Count == 1 && items[0].StartsWith("#", StringComparison.Ordinal) == false && items[0].StartsWith("@", StringComparison.Ordinal) == false)
        {
            return Node.Postfix(start + "[" + SymbolDisplay.FormatLiteral(Unescape(items[0]), true) + "]");
        }

        if (items.Count == 1 && Special(items[0]) is { Length: > 0 } single)
        {
            return Node.Postfix(start + "." + single);
        }

        return Node.Fail;
    }

    private static string Special(string item)
    {
        return item.ToUpperInvariant() switch
        {
            "#ALL" => "All",
            "#DATA" => "Data",
            "#HEADERS" => "Headers",
            "#TOTALS" => "Totals",
            _ => string.Empty,
        };
    }

    /// <summary>A column name as written in a structured reference, without the apostrophes that escape ' [ ] #.</summary>
    private static string Unescape(string column)
    {
        StringBuilder text = new(column.Length);

        for (int position = 0; position < column.Length; position++)
        {
            if (column[position] == '\'' && position + 1 < column.Length)
            {
                position++;
            }

            text.Append(column[position]);
        }

        return text.ToString();
    }

    /// <summary>A literal as an Fx value, so that an operator on it is Fx's: ((FxValue)1).</summary>
    private Node Literal(Node node)
    {
        if (node.IsLiteral == false)
        {
            return node;
        }

        return Node.Postfix("((" + valueType + ")" + node.Text + ")");
    }

    private static string Primary(Node node)
    {
        if (node.Precedence < 15)
        {
            return "(" + node.Text + ")";
        }

        return node.Text;
    }

    /// <summary>C# precedence of the operators Fx has: unary 14, * / 13, + - 12, relational 10, equality 9, &amp; 8.</summary>
    private static int CSharpPrecedence(string csharp)
    {
        return csharp switch
        {
            "*" or "/" => 13,
            "+" or "-" => 12,
            "<" or ">" or "<=" or ">=" => 10,
            "==" or "!=" => 9,
            _ => 8,
        };
    }

    /// <summary>An operand in parentheses when C# would otherwise group it differently from Excel, or when both are comparisons.</summary>
    private static string Wrap(Node node, int parent, bool right)
    {
        bool comparisons = node.Precedence is 9 or 10 && parent is 9 or 10;

        if (node.Precedence < parent || (right == true && node.Precedence == parent) || comparisons == true)
        {
            return "(" + node.Text + ")";
        }

        return node.Text;
    }

    private readonly struct Token
    {
        public Token(Kind kind, string text)
        {
            Kind = kind;
            Text = text;
        }

        public Kind Kind { get; }

        public string Text { get; }
    }

    private enum NodeKind
    {
        Number,
        Text,
        Logical,
        Expression,
    }

    private sealed class Node
    {
        private Node(NodeKind kind, string text, int precedence)
        {
            Kind = kind;
            Text = text;
            Precedence = precedence;
        }

        public NodeKind Kind { get; }

        public string Text { get; }

        /// <summary>The C# precedence of the text's outermost operator; 15 for a call, a member or a literal.</summary>
        public int Precedence { get; }

        /// <summary>A C# literal, which needs an Fx operand beside it for an Fx operator to apply.</summary>
        public bool IsLiteral => Kind != NodeKind.Expression;

        /// <summary>No translation: what the formula has here has no Fx form.</summary>
        public static Node Fail { get; } = new(NodeKind.Expression, string.Empty, 15);

        /// <summary>An argument left empty between others.</summary>
        public static Node Missing { get; } = new(NodeKind.Expression, string.Empty, 15);

        public bool Failed => ReferenceEquals(this, Fail);

        public bool IsMissing => ReferenceEquals(this, Missing);

        public static Node Literal(NodeKind kind, string text)
        {
            int precedence = 15;

            if (text.StartsWith("-", StringComparison.Ordinal) == true)
            {
                precedence = 14;
            }

            return new Node(kind, text, precedence);
        }

        public static Node Postfix(string text)
        {
            return new Node(NodeKind.Expression, text, 15);
        }

        public static Node Binary(string text, int precedence)
        {
            return new Node(NodeKind.Expression, text, precedence);
        }
    }
}
