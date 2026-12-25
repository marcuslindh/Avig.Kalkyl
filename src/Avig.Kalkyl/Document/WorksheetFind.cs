using System.Globalization;
using System.Text.RegularExpressions;
using Avig.Kalkyl.Formulas;
using Avig.Kalkyl.Internal;

namespace Avig.Kalkyl;

public sealed partial class Worksheet
{
    /// <summary>
    /// Finds the cells that match, as Excel's Find All does: text with Excel's wildcards, in the
    /// formulas, the values, the notes or the comments (<see cref="FindOptions.LookIn"/>).
    /// </summary>
    /// <param name="what">The text to find; <c>*</c> and <c>?</c> are wildcards, <c>~</c> before one finds it as itself.</param>
    /// <param name="options">How to search, or null for Excel's defaults.</param>
    /// <returns>The cells, row by row (or column by column) from the top left.</returns>
    public IReadOnlyList<CellAddress> FindAll(string what, FindOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrEmpty(what);
        options ??= FindOptions.Default;
        Regex pattern = FindPattern(what, options, false);
        List<CellAddress> found = [];

        foreach ((CellAddress cell, string text) in Searched(options))
        {
            if (pattern.IsMatch(text) == true)
            {
                found.Add(cell);
            }
        }

        if (options.Order == SearchOrder.ByColumns)
        {
            found.Sort((left, right) => (left.Column, left.Row).CompareTo((right.Column, right.Row)));
        }

        return found;
    }

    /// <summary>Finds the first cell that matches; see <see cref="FindAll(string, FindOptions?)"/>.</summary>
    /// <param name="what">The text to find, with Excel's wildcards.</param>
    /// <param name="options">How to search, or null for Excel's defaults.</param>
    /// <returns>The first cell from the top left, or NotFound.</returns>
    public Result<CellAddress> Find(string what, FindOptions? options = null)
    {
        IReadOnlyList<CellAddress> found = FindAll(what, options);

        if (found.Count == 0)
        {
            return Result<CellAddress>.NotFound($"No cell on '{Name}' contains '{what}'.");
        }

        return found[0];
    }

    /// <summary>
    /// Replaces text in the cells, as Excel's Replace All does: in a formula its text (the file's
    /// English form), in a constant the text it was entered as, which is then read again, so that a
    /// number stays a number. A <c>*</c> matches as little as it can, unless it ends the text. Text
    /// that becomes <c>=</c>... stays text, unlike in Excel, so that the replacement cannot make a
    /// formula of a constant; a cell with the Text format (<c>@</c>) stays text.
    /// </summary>
    /// <remarks>Never pass text from a user as the replacement when formulas are searched: it goes into them.</remarks>
    /// <param name="what">The text to find, with Excel's wildcards.</param>
    /// <param name="replacement">The text to put in its place.</param>
    /// <param name="options">How to search, or null for Excel's defaults; only <see cref="FindIn.Formulas"/> can be replaced.</param>
    /// <returns>How many cells changed, or Invalid when a formula would no longer be one (then nothing changes).</returns>
    public Result<int> Replace(string what, string replacement, FindOptions? options = null)
    {
        if (PlanReplace(what, replacement, options).IsFailure(out string? error, out _, out List<(int Row, int Column, Cell Cell)>? changes) == true)
        {
            return Result<int>.Invalid(error);
        }

        ApplyReplace(changes);

        return changes.Count;
    }

    /// <summary>The changes a replacement makes, or why it cannot be made; nothing is changed yet.</summary>
    internal Result<List<(int Row, int Column, Cell Cell)>> PlanReplace(string what, string replacement, FindOptions? options)
    {
        ArgumentException.ThrowIfNullOrEmpty(what);
        ArgumentNullException.ThrowIfNull(replacement);
        options ??= FindOptions.Default;

        if (options.LookIn != FindIn.Formulas)
        {
            throw new ArgumentException("Excel replaces only in formulas (FindIn.Formulas), not in values, notes or comments.", nameof(options));
        }

        Regex pattern = FindPattern(what, options, true);
        List<(int Row, int Column, Cell Cell)> changes = [];

        foreach ((CellAddress address, string text) in Searched(options))
        {
            if (pattern.IsMatch(text) == false)
            {
                continue;
            }

            string changed = pattern.Replace(text, match => Replacement(match, replacement));

            if (string.Equals(changed, text, StringComparison.Ordinal) == true)
            {
                continue;
            }

            Cell old = this[address.Row, address.Column];
            Cell cell;

            if (old.Formula is not null && changed.StartsWith('=') == true)
            {
                if (FormulaParser.Parse(changed[1..]).IsFailure(out string? parseError, out _) == true)
                {
                    return Result<List<(int Row, int Column, Cell Cell)>>.Invalid($"Replacing '{what}' with '{replacement}' in cell {address} (row {address.Row}, column {address.Column}) would give '{changed}', which is not a formula: {parseError} Nothing was replaced.");
                }

                cell = old.WithFormula(changed[1..]);
            }
            else
            {
                cell = Entered(changed, old.Style);
            }

            changes.Add((address.Row, address.Column, cell));
        }

        return changes;
    }

    internal void ApplyReplace(List<(int Row, int Column, Cell Cell)> changes)
    {
        foreach ((int row, int column, Cell cell) in changes)
        {
            Put(row, column, cell);
        }
    }

    /// <summary>The replacement for one match; an empty match (of a lone *) is left as it is, as Excel does.</summary>
    private static string Replacement(Match match, string replacement)
    {
        if (match.Length == 0)
        {
            return string.Empty;
        }

        return replacement;
    }

    private static Regex FindPattern(string what, FindOptions options, bool lazy)
    {
        string body = Criteria.WildcardToRegex(what, lazy && options.MatchEntireCell == false);

        if (options.MatchEntireCell == true)
        {
            body = "^(?:" + body + ")$";
        }

        RegexOptions flags = RegexOptions.CultureInvariant | RegexOptions.Singleline;

        if (options.MatchCase == false)
        {
            flags |= RegexOptions.IgnoreCase;
        }

        return new Regex(body, flags, TimeSpan.FromSeconds(1));
    }

    /// <summary>Text entered in a cell again after a replacement, in the cell's style: a number, a date or a logical value as Excel reads it, else text.</summary>
    private static Cell Entered(string text, Style style)
    {
        if (string.Equals(style.NumberFormat, "@", StringComparison.Ordinal) == true || text.TrimStart().StartsWith('=') == true)
        {
            return Cell.Of(text).WithStyle(style);
        }

        Cell parsed = CsvCell(text, CultureInfo.InvariantCulture);

        if (style.NumberFormat is null && parsed.Style.NumberFormat is not null)
        {
            style = style with { NumberFormat = parsed.Style.NumberFormat };
        }

        if (parsed.Value.Kind == CellKind.Date && (style.NumberFormat is null || NumberFormats.IsDateFormat(style.NumberFormat) == false))
        {
            style = style with { NumberFormat = CellXml.DefaultFormat(parsed.Value) };
        }

        return Cell.Of(parsed.Value).WithStyle(style);
    }

    /// <summary>The searched text of each cell (or note, or thread) in the options' range, row by row.</summary>
    private IEnumerable<(CellAddress Cell, string Text)> Searched(FindOptions options)
    {
        CellRange range = options.Range ?? new CellRange(0, 0, CellAddress.MaxRows - 1, CellAddress.MaxColumns - 1);

        if (options.LookIn == FindIn.Notes)
        {
            foreach (NoteInfo note in Notes.Where(note => range.Contains(note.Cell)).OrderBy(note => (note.Cell.Row, note.Cell.Column)))
            {
                yield return (note.Cell, note.Text);
            }

            yield break;
        }

        if (options.LookIn == FindIn.Comments)
        {
            foreach (CommentInfo thread in Comments.Where(thread => range.Contains(thread.Cell)).OrderBy(thread => (thread.Cell.Row, thread.Cell.Column)))
            {
                string text = string.Join("\n", [thread.Comment.Text, .. thread.Comment.Replies.Select(reply => reply.Text)]);

                yield return (thread.Cell, text);
            }

            yield break;
        }

        Dictionary<(string Format, double Number), string> formatted = [];

        foreach ((int rowIndex, RowEntry entry) in rows.Between(range.First.Row, range.Last.Row).ToList())
        {
            foreach ((int columnIndex, CellEntry cell) in entry.Cells.Between(range.First.Column, range.Last.Column).ToList())
            {
                if (cell.Cell.Picture is not null)
                {
                    continue;
                }

                if (options.LookIn == FindIn.Values)
                {
                    if (cell.Cell.Value.IsEmpty == false)
                    {
                        yield return (new CellAddress(rowIndex, columnIndex), DisplayText(cell.Cell.Value, cell.Cell.Style, formatted));
                    }

                    continue;
                }

                if (cell.SpillAnchor is not null)
                {
                    continue;
                }

                if (FormulaBarText(cell.Cell, out string? text) == true)
                {
                    yield return (new CellAddress(rowIndex, columnIndex), text);
                }
            }
        }
    }

    /// <summary>A cell as the formula bar shows it, in the file's English form; false for an empty cell.</summary>
    private static bool FormulaBarText(Cell cell, [System.Diagnostics.CodeAnalysis.NotNullWhen(true)] out string? text)
    {
        text = null;

        if (cell.Formula is not null)
        {
            text = "=" + FormulaFile.WithoutPrefixes(cell.Formula);

            return true;
        }

        CellValue value = cell.Value;

        if (value.TryGetText(out string? found) == true)
        {
            text = found;
        }
        else if (value.TryGetDate(out DateTime date) == true)
        {
            text = date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

            if (date.TimeOfDay != TimeSpan.Zero)
            {
                text += date.ToString(" HH:mm:ss", CultureInfo.InvariantCulture);
            }
        }
        else if (value.TryGetNumber(out double number) == true)
        {
            if (cell.Style.NumberFormat is string format && IsPercentFormat(format) == true)
            {
                text = (number * 100).ToString("G15", CultureInfo.InvariantCulture) + "%";
            }
            else
            {
                text = number.ToString("G15", CultureInfo.InvariantCulture);
            }
        }
        else if (value.TryGetBool(out bool logical) == true)
        {
            text = "FALSE";

            if (logical == true)
            {
                text = "TRUE";
            }
        }
        else if (value.TryGetError(out string? code) == true)
        {
            text = code;
        }

        return text is not null;
    }

    /// <summary>Whether a number format shows a percentage: a % outside quotes and backslash escapes.</summary>
    private static bool IsPercentFormat(string format)
    {
        bool quoted = false;

        for (int index = 0; index < format.Length; index++)
        {
            char current = format[index];

            if (current == '"')
            {
                quoted = quoted == false;
            }
            else if (current == '\\' && quoted == false)
            {
                index++;
            }
            else if (current == '%' && quoted == false)
            {
                return true;
            }
        }

        return false;
    }
}
