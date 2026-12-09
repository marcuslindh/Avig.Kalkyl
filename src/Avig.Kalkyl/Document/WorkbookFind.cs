namespace Avig.Kalkyl;

public sealed partial class Workbook
{
    /// <summary>Finds the matching cells on every worksheet, in the order of the tabs; see <see cref="Worksheet.FindAll(string, FindOptions?)"/>.</summary>
    /// <param name="what">The text to find, with Excel's wildcards.</param>
    /// <param name="options">How to search, or null for Excel's defaults. A range applies on every sheet.</param>
    /// <returns>The cells with their sheets.</returns>
    public IReadOnlyList<FoundCell> FindAll(string what, FindOptions? options = null)
    {
        List<FoundCell> found = [];

        foreach (Worksheet sheet in Sheets)
        {
            found.AddRange(sheet.FindAll(what, options).Select(cell => new FoundCell(sheet, cell)));
        }

        return found;
    }

    /// <summary>Replaces text on every worksheet, as Excel's Replace All within the workbook; see <see cref="Worksheet.Replace(string, string, FindOptions?)"/>.</summary>
    /// <remarks>Never pass text from a user as the replacement: it goes into formulas.</remarks>
    /// <param name="what">The text to find, with Excel's wildcards.</param>
    /// <param name="replacement">The text to put in its place.</param>
    /// <param name="options">How to search, or null for Excel's defaults.</param>
    /// <returns>How many cells changed, or Invalid when a formula would no longer be one (then nothing changes on any sheet).</returns>
    public Result<int> Replace(string what, string replacement, FindOptions? options = null)
    {
        List<(Worksheet Sheet, List<(int Row, int Column, Cell Cell)> Changes)> planned = [];

        foreach (Worksheet sheet in Sheets)
        {
            if (sheet.PlanReplace(what, replacement, options).IsFailure(out string? error, out _, out List<(int Row, int Column, Cell Cell)>? changes) == true)
            {
                return Result<int>.Invalid(error);
            }

            planned.Add((sheet, changes));
        }

        int count = 0;

        foreach ((Worksheet sheet, List<(int Row, int Column, Cell Cell)> changes) in planned)
        {
            sheet.ApplyReplace(changes);
            count += changes.Count;
        }

        return count;
    }
}
