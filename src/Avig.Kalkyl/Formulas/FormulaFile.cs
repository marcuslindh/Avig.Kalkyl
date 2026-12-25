using System.Text;

namespace Avig.Kalkyl.Formulas;

/// <summary>
/// A formula as Excel stores it in a file. Functions newer than Excel 2007 carry the prefix
/// <c>_xlfn.</c> (FILTER and SORT <c>_xlfn._xlws.</c>), the names LET and LAMBDA give carry
/// <c>_xlpm.</c>, a built-in function passed as a value carries <c>_xleta.</c>, and <c>A1#</c>
/// is <c>_xlfn.ANCHORARRAY(A1)</c>. Without them Excel shows #NAME? until the formula is typed
/// again. The formula engine reads both forms, so a formula from a file keeps working.
/// </summary>
internal static partial class FormulaFile
{
    /// <summary>The functions Excel writes with _xlfn.: those added in Excel 2010 and later.</summary>
    private static readonly HashSet<string> Future = new(StringComparer.Ordinal)
    {
        "ACOT", "ACOTH", "AGGREGATE", "ANCHORARRAY", "ARABIC", "ARRAYTOTEXT", "BASE", "BETA.DIST", "BETA.INV",
        "BINOM.DIST", "BINOM.DIST.RANGE", "BINOM.INV", "BITAND", "BITLSHIFT", "BITOR", "BITRSHIFT", "BITXOR",
        "BYCOL", "BYROW", "CEILING.MATH", "CEILING.PRECISE", "CHISQ.DIST", "CHISQ.DIST.RT", "CHISQ.INV",
        "CHISQ.INV.RT", "CHISQ.TEST", "CHOOSECOLS", "CHOOSEROWS", "COMBINA", "CONCAT", "CONFIDENCE.NORM",
        "CONFIDENCE.T", "COT", "COTH", "COVARIANCE.P", "COVARIANCE.S", "CSC", "CSCH", "DAYS", "DECIMAL", "DROP",
        "ECMA.CEILING", "ERF.PRECISE", "ERFC.PRECISE", "EXPAND", "EXPON.DIST", "F.DIST", "F.DIST.RT", "F.INV",
        "F.INV.RT", "F.TEST", "FIELDVALUE", "FILTER", "FILTERXML", "FLOOR.MATH", "FLOOR.PRECISE",
        "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT",
        "FORECAST.LINEAR", "FORMULATEXT", "GAMMA", "GAMMA.DIST", "GAMMA.INV", "GAMMALN.PRECISE", "GAUSS",
        "GROUPBY", "HSTACK", "HYPGEOM.DIST", "IFNA", "IFS", "IMAGE", "IMCOSH", "IMCOT", "IMCSC", "IMCSCH",
        "IMSEC", "IMSECH", "IMSINH", "IMTAN", "ISFORMULA", "ISO.CEILING", "ISOMITTED", "ISOWEEKNUM", "LAMBDA",
        "LET", "LOGNORM.DIST", "LOGNORM.INV", "MAKEARRAY", "MAP", "MAXIFS", "MINIFS", "MODE.MULT", "MODE.SNGL",
        "MUNIT", "NEGBINOM.DIST", "NETWORKDAYS.INTL", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV",
        "NUMBERVALUE", "PDURATION", "PERCENTILE.EXC", "PERCENTILE.INC", "PERCENTOF", "PERCENTRANK.EXC",
        "PERCENTRANK.INC", "PERMUTATIONA", "PHI", "PIVOTBY", "POISSON.DIST", "QUARTILE.EXC", "QUARTILE.INC",
        "QUERYSTRING", "RANDARRAY", "RANK.AVG", "RANK.EQ", "REDUCE", "REGEXEXTRACT", "REGEXREPLACE",
        "REGEXTEST", "RRI", "SCAN", "SEC", "SECH", "SEQUENCE", "SHEET", "SHEETS", "SKEW.P", "SORT", "SORTBY",
        "STDEV.P", "STDEV.S", "STOCKHISTORY", "SWITCH", "T.DIST", "T.DIST.2T", "T.DIST.RT", "T.INV", "T.INV.2T",
        "T.TEST", "TAKE", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TOCOL", "TOROW", "TRIMRANGE", "UNICHAR",
        "UNICODE", "UNIQUE", "VALUETOTEXT", "VAR.P", "VAR.S", "VSTACK", "WEBSERVICE", "WEIBULL.DIST",
        "WORKDAY.INTL", "WRAPCOLS", "WRAPROWS", "XLOOKUP", "XMATCH", "XOR", "Z.TEST",
    };

    /// <summary>The functions Excel writes with _xlfn._xlws.</summary>
    private static readonly HashSet<string> WorksheetFunctions = new(StringComparer.Ordinal) { "FILTER", "SORT" };

    /// <summary>
    /// The formula with the prefixes Excel writes. <paramref name="isDefinedName"/> tells a
    /// defined name from a function name written without parentheses; a formula that does not
    /// tokenize is returned as it is.
    /// </summary>
    public static string ToFile(string formula, Func<string, bool>? isDefinedName = null)
    {
        if (MayNeedPrefix(formula) == false)
        {
            return formula;
        }

        Result<List<Token>> tokenized = FormulaLexer.Tokenize(formula);

        if (tokenized.IsSuccess(out List<Token>? tokens) == false)
        {
            return formula;
        }

        HashSet<string> locals = Locals(tokens);
        StringBuilder builder = new();
        int copied = 0;

        for (int index = 0; index < tokens.Count; index++)
        {
            Token token = tokens[index];
            string? replacement = null;
            int end = token.Start + token.Text.Length;

            switch (token.Kind)
            {
                case TokenKind.Function:
                    replacement = FunctionText(token.Text, locals);

                    break;

                case TokenKind.Name:
                    replacement = NameText(token.Text, locals, isDefinedName);

                    break;

                case TokenKind.Reference when token.Reference is { Trim: not ReferenceTrim.None } trimmed:
                    replacement = trimmed.Trim switch
                    {
                        ReferenceTrim.Leading => "_xlfn._TRO_LEADING(",
                        ReferenceTrim.Trailing => "_xlfn._TRO_TRAILING(",
                        _ => "_xlfn._TRO_ALL(",
                    } + (trimmed with { Trim = ReferenceTrim.None }).Format() + ")";

                    break;

                case TokenKind.Reference when index + 1 < tokens.Count && tokens[index + 1].Kind == TokenKind.Operator && tokens[index + 1].Text == "#":
                    replacement = "_xlfn.ANCHORARRAY(" + token.Text + ")";
                    end = tokens[index + 1].Start + 1;
                    index++;

                    break;
            }

            if (replacement is null)
            {
                continue;
            }

            builder.Append(formula, copied, token.Start - copied).Append(replacement);
            copied = end;
        }

        builder.Append(formula, copied, formula.Length - copied);

        return builder.ToString();
    }

    /// <summary>
    /// False when no prefix can be needed: outside text and quoted sheet names the formula has no
    /// # and no word that is a newer function, LET or LAMBDA, or a function written without its
    /// parentheses. Tokenizing every formula took two thirds of the time it took to save a sheet
    /// of 478 000; nearly all of them only use the functions Excel 2007 had.
    /// </summary>
    private static bool MayNeedPrefix(string formula)
    {
        int index = 0;

        while (index < formula.Length)
        {
            char current = formula[index];

            if (current is '"' or '\'')
            {
                int close = formula.IndexOf(current, index + 1);

                // A doubled quote inside is two closes in a row, which this loop passes over the same way.
                if (close < 0)
                {
                    return true;
                }

                index = close + 1;

                continue;
            }

            if (current is '#' or '[')
            {
                return true;
            }

            // A trim reference: A1:.A9, A1.:A9.
            if (current == ':' && ((index > 0 && formula[index - 1] == '.') || (index + 1 < formula.Length && formula[index + 1] == '.')))
            {
                return true;
            }

            if (char.IsAsciiLetter(current) == false && current != '_')
            {
                index++;

                continue;
            }

            int start = index;

            while (index < formula.Length && (char.IsAsciiLetterOrDigit(formula[index]) == true || formula[index] is '.' or '_'))
            {
                index++;
            }

            string word = formula[start..index].ToUpperInvariant();
            bool called = index < formula.Length && formula[index] == '(';
            bool sheet = index < formula.Length && formula[index] == '!';

            if (sheet == true)
            {
                continue;
            }

            if (Future.Contains(word) == true || word.StartsWith("_XL", StringComparison.Ordinal) == true)
            {
                return true;
            }

            if (called == false && FunctionLibrary.TryGet(word, out _) == true)
            {
                return true;
            }
        }

        return false;
    }

    private static string FunctionText(string text, HashSet<string> locals)
    {
        string name = FormulaParser.NormalizeName(text);

        if (locals.Contains(LocalScope.Normalize(text)) == true)
        {
            return "_xlpm." + WithoutPrefix(text);
        }

        if (WorksheetFunctions.Contains(name) == true)
        {
            return "_xlfn._xlws." + name;
        }

        if (Future.Contains(name) == true)
        {
            return "_xlfn." + name;
        }

        return text;
    }

    private static string NameText(string text, HashSet<string> locals, Func<string, bool>? isDefinedName)
    {
        if (locals.Contains(LocalScope.Normalize(text)) == true)
        {
            return "_xlpm." + WithoutPrefix(text);
        }

        string function = FormulaParser.NormalizeName(text);

        if (function.StartsWith("_XLETA.", StringComparison.Ordinal) == true)
        {
            function = function[7..];
        }

        bool defined = isDefinedName is not null && isDefinedName(text) == true;

        if (defined == false && function is not ("LET" or "LAMBDA") && FunctionLibrary.TryGet(function, out _) == true)
        {
            return "_xleta." + function;
        }

        return text;
    }

    /// <summary>A LET or LAMBDA name as it was written, without the _xlpm. a file gives it: Excel keeps the case.</summary>
    private static string WithoutPrefix(string text)
    {
        if (text.StartsWith("_xlpm.", StringComparison.OrdinalIgnoreCase) == true)
        {
            return text[6..];
        }

        return text;
    }

    /// <summary>
    /// The formula without the prefixes, as the formula bar shows it; <see cref="ToFile"/> puts them back. Texts and
    /// quoted sheet names are left alone, and so is <c>_xlfn._TRO_ALL</c> (A1:.A9), which is only read with its prefix.
    /// </summary>
    public static string WithoutPrefixes(string formula)
    {
        if (formula.Contains("_xl", StringComparison.OrdinalIgnoreCase) == false)
        {
            return formula;
        }

        return Prefixes().Replace(formula, match =>
        {
            if (match.Value[0] is '"' or '\'')
            {
                return match.Value;
            }

            return string.Empty;
        });
    }

    [System.Text.RegularExpressions.GeneratedRegex("\"[^\"]*\"|'[^']*'|(?<![\\w.])(?:_xlfn\\.(?!_TRO_)(?:_xlws\\.)?|_xlpm\\.|_xleta\\.)", System.Text.RegularExpressions.RegexOptions.IgnoreCase | System.Text.RegularExpressions.RegexOptions.CultureInvariant)]
    private static partial System.Text.RegularExpressions.Regex Prefixes();

    /// <summary>
    /// The names LET and LAMBDA give in the formula: an argument that is a name alone, in LET at
    /// an even position before the last, in LAMBDA anywhere before the last.
    /// </summary>
    private static HashSet<string> Locals(List<Token> tokens)
    {
        HashSet<string> locals = new(StringComparer.Ordinal);
        Stack<Frame> frames = new();

        for (int index = 0; index < tokens.Count; index++)
        {
            Token token = tokens[index];

            switch (token.Kind)
            {
                case TokenKind.OpenParen:
                    string binder = string.Empty;

                    if (index > 0 && tokens[index - 1].Kind == TokenKind.Function)
                    {
                        binder = FormulaParser.NormalizeName(tokens[index - 1].Text);
                    }

                    frames.Push(new Frame(binder));

                    break;

                case TokenKind.OpenBrace:
                    frames.Push(new Frame(string.Empty));

                    break;

                case TokenKind.Comma when frames.Count > 0:
                    frames.Peek().EndArgument();

                    break;

                case TokenKind.CloseParen or TokenKind.CloseBrace when frames.Count > 0:
                    Frame frame = frames.Pop();
                    frame.EndArgument();
                    frame.CollectInto(locals);

                    break;

                default:
                    if (frames.Count > 0)
                    {
                        frames.Peek().Add(token);
                    }

                    break;
            }
        }

        return locals;
    }

    /// <summary>The arguments of one call while the tokens are walked: which of them are a name alone.</summary>
    private sealed class Frame(string binder)
    {
        private readonly List<string?> arguments = [];
        private readonly List<Token> current = [];

        public void Add(Token token)
        {
            current.Add(token);
        }

        public void EndArgument()
        {
            string? name = null;

            if (current.Count == 1 && current[0].Kind == TokenKind.Name)
            {
                name = LocalScope.Normalize(current[0].Text);
            }

            arguments.Add(name);
            current.Clear();
        }

        public void CollectInto(HashSet<string> locals)
        {
            for (int index = 0; index < arguments.Count - 1; index++)
            {
                bool binds = binder == "LAMBDA" || (binder == "LET" && index % 2 == 0);

                if (binds == true && arguments[index] is string name)
                {
                    locals.Add(name);
                }
            }
        }
    }
}
