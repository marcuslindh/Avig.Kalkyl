using System.Text;

namespace Avig.Kalkyl.Formulas;

/// <summary>
/// Sheet names in formulas, for <see cref="Worksheet.Rename"/> and <see cref="Workbook.RemoveSheet(Worksheet)"/>:
/// a reference to a renamed sheet gets the new name (quoted when it needs to be), one end of a
/// 3D range too; a reference to a removed sheet becomes #REF!, as Excel makes it. Names in text,
/// such as INDIRECT("Data!A1"), are not references and stay, as they do in Excel.
/// </summary>
internal static class SheetNames
{
    /// <summary>
    /// The formula with the references to <paramref name="oldName"/> renamed, or made #REF! when
    /// <paramref name="newName"/> is null. A 3D range (Jan:Mar!A1) that loses an end sheet moves
    /// that end to the next sheet inside it, as Excel does; <paramref name="order"/> is the tab
    /// order before the removal, and without it the range is #REF!.
    /// </summary>
    public static string Rename(string formula, string oldName, string? newName, IReadOnlyList<string>? order = null)
    {
        Result<List<Token>> tokenized = FormulaLexer.Tokenize(formula);

        if (tokenized.IsSuccess(out List<Token>? tokens) == false)
        {
            return formula;
        }

        int offset = 0;

        if (formula.StartsWith('=') == true)
        {
            offset = 1;
        }

        StringBuilder builder = new();
        int copied = 0;

        for (int index = 0; index < tokens.Count; index++)
        {
            Token token = tokens[index];

            if (token.Kind != TokenKind.Reference || token.Reference?.Sheet is not string sheet)
            {
                continue;
            }

            string[] ends = sheet.Split(':');

            if (ends.Any(end => string.Equals(end, oldName, StringComparison.OrdinalIgnoreCase) == true) == false)
            {
                continue;
            }

            string replacement = "#REF!";
            int end = token.Start + token.Text.Length;
            bool afterColonHere = token.Start > offset && formula[token.Start - 1] == ':';

            if (newName is null && ends.Length == 2 && TryShrink(ends, oldName, order, out string remaining) == true)
            {
                replacement = (token.Reference with { Sheet = remaining }).Format(afterColonHere);
            }
            else if (newName is not null)
            {
                string renamed = string.Join(':', ends.Select(part => Replaced(part, oldName, newName)));
                bool afterColon = token.Start > offset && formula[token.Start - 1] == ':';
                replacement = (token.Reference with { Sheet = renamed }).Format(afterColon);
            }
            else if (index + 1 < tokens.Count && tokens[index + 1].Kind == TokenKind.Operator && tokens[index + 1].Text == "#")
            {
                // A spill reference to a removed sheet is #REF! without the #.
                end = tokens[index + 1].Start + 1;
            }

            builder.Append(formula, copied, token.Start - copied).Append(replacement);
            copied = end;
        }

        builder.Append(formula, copied, formula.Length - copied);

        return builder.ToString();
    }

    /// <summary>A 3D range without the removed end sheet: the next sheet inside it takes its place; null when none is left.</summary>
    private static bool TryShrink(string[] ends, string removed, IReadOnlyList<string>? order, out string remaining)
    {
        remaining = string.Empty;

        if (order is null)
        {
            return false;
        }

        int first = IndexOf(order, ends[0]);
        int last = IndexOf(order, ends[1]);

        if (first < 0 || last < 0 || first >= last)
        {
            return false;
        }

        if (string.Equals(ends[0], removed, StringComparison.OrdinalIgnoreCase) == true)
        {
            first++;
        }
        else
        {
            last--;
        }

        if (first > last)
        {
            return false;
        }

        remaining = order[first];

        if (first < last)
        {
            remaining += ":" + order[last];
        }

        return true;
    }

    private static int IndexOf(IReadOnlyList<string> order, string name)
    {
        for (int index = 0; index < order.Count; index++)
        {
            if (string.Equals(order[index], name, StringComparison.OrdinalIgnoreCase) == true)
            {
                return index;
            }
        }

        return -1;
    }

    private static string Replaced(string part, string oldName, string newName)
    {
        if (string.Equals(part, oldName, StringComparison.OrdinalIgnoreCase) == true)
        {
            return newName;
        }

        return part;
    }
}
