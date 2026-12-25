using System.Globalization;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl;

/// <summary>A defined name: what it stands for, and the sheet it belongs to, or null for the whole workbook.</summary>
/// <param name="Name">The name.</param>
/// <param name="Formula">What it stands for, without a leading <c>=</c>, such as <c>Data!$B$2:$B$9</c> or <c>0.25</c>.</param>
/// <param name="Sheet">The sheet it is local to, or null for a name of the whole workbook.</param>
public sealed record DefinedNameInfo(string Name, string Formula, string? Sheet);

/// <content>Defined names.</content>
public sealed partial class Workbook
{
    /// <summary>The names defined or redefined here: written from the model when the workbook is saved.</summary>
    internal List<(string Name, Worksheet? Scope)> ChangedNames { get; } = [];

    /// <summary>The file's names taken away: left out when the workbook is saved.</summary>
    internal List<(string Name, Worksheet? Scope)> RemovedNames { get; } = [];

    /// <summary>
    /// The defined names, as Formulas, Name Manager lists them: the file's and those defined here.
    /// Excel's own names (the print area, a filter's range) are in the list too, starting with <c>_xlnm.</c>.
    /// </summary>
    public IReadOnlyList<DefinedNameInfo> Names
    {
        get
        {
            List<DefinedNameInfo> names = [];

            foreach (DefinedName name in DefinedNames)
            {
                string? sheet = null;

                if (name.Scope >= 0 && name.Scope < sheets.Count)
                {
                    sheet = sheets[name.Scope].Name;
                }

                names.Add(new DefinedNameInfo(name.Name, name.Formula, sheet));
            }

            return names;
        }
    }

    /// <summary>
    /// Defines a name, or gives one that exists a new formula, as Formulas, Define Name does. Formulas
    /// that use the name get what it stands for when the workbook is recalculated.
    /// </summary>
    /// <param name="name">The name: a letter, _ or \ first, then letters, digits, _, . and \; not a cell reference such as A1 or R1C1.</param>
    /// <param name="formula">What it stands for, with or without a leading <c>=</c>: a range (<c>Data!$B$2:$B$9</c>), a value or a formula.</param>
    /// <param name="scope">The sheet the name is local to, or null for the whole workbook.</param>
    /// <returns>Success; Invalid for a name Excel does not take; Conflict when a table has the name.</returns>
    public Result DefineName(string name, string formula, Worksheet? scope = null)
    {
        ArgumentNullException.ThrowIfNull(name);
        ArgumentException.ThrowIfNullOrWhiteSpace(formula);

        if (ValidateDefinedName(name).IsFailure(out string? error, out _) == true)
        {
            return Result.Invalid(error);
        }

        if (scope is not null && (ReferenceEquals(scope.Workbook, this) == false || sheets.Contains(scope) == false))
        {
            throw new ArgumentException("The sheet is not one of this workbook's.", nameof(scope));
        }

        if (Pivots.Loaded.TableDefinitions.ContainsKey(name) == true)
        {
            return Result.Conflict($"The workbook has a table named '{name}'; a name cannot be the same as a table's.");
        }

        string text = formula.Trim();

        if (text.StartsWith('=') == true)
        {
            text = text[1..];
        }

        if (FormulaParser.Parse(text).IsFailure(out string? parseError, out _) == true)
        {
            throw new ArgumentException($"'{formula}' is not a formula: {parseError}", nameof(formula));
        }

        int index = scope?.Index ?? -1;
        int existing = DefinedNames.FindIndex(defined => defined.Scope == index && string.Equals(defined.Name, name, StringComparison.OrdinalIgnoreCase) == true);

        if (existing >= 0)
        {
            DefinedNames[existing] = DefinedNames[existing] with { Formula = text };
        }
        else
        {
            DefinedNames.Add(new DefinedName(name, index, text));
        }

        ChangedNames.RemoveAll(changed => SameName(changed, name, scope) == true);
        ChangedNames.Add((name, scope));
        EverythingChanged = true;
        MarkChanged();

        return Result.Success();
    }

    /// <summary>Takes a name away, the file's or one defined here. Formulas that use it give #NAME? when recalculated, as in Excel.</summary>
    /// <param name="name">The name.</param>
    /// <param name="scope">The sheet it is local to, or null for a name of the whole workbook.</param>
    /// <returns>Success, or NotFound when there is no such name.</returns>
    public Result RemoveName(string name, Worksheet? scope = null)
    {
        ArgumentNullException.ThrowIfNull(name);
        int index = scope?.Index ?? -1;
        int existing = DefinedNames.FindIndex(defined => defined.Scope == index && string.Equals(defined.Name, name, StringComparison.OrdinalIgnoreCase) == true);

        if (existing < 0 || (scope is not null && ReferenceEquals(scope.Workbook, this) == false))
        {
            string where = "the workbook";

            if (scope is not null)
            {
                where = "the sheet '" + scope.Name + "'";
            }

            return Result.NotFound($"There is no name '{name}' in {where}.");
        }

        DefinedNames.RemoveAt(existing);
        ChangedNames.RemoveAll(changed => SameName(changed, name, scope) == true);

        if (Package is not null)
        {
            RemovedNames.Add((name, scope));
        }

        EverythingChanged = true;
        MarkChanged();

        return Result.Success();
    }

    /// <summary>Whether a name Excel takes: 1 to 255 characters, a letter, _ or \ first, then letters, digits, _, . or \, and not a cell reference.</summary>
    internal static Result ValidateDefinedName(string name)
    {
        if (name.Length == 0 || name.Length > 255)
        {
            return Result.Invalid($"The name '{name}' must be 1 to 255 characters long.");
        }

        if (char.IsLetter(name[0]) == false && name[0] is not ('_' or '\\'))
        {
            return Result.Invalid($"The name '{name}' must start with a letter, _ or \\.");
        }

        if (name.Any(character => char.IsLetterOrDigit(character) == false && character is not ('_' or '.' or '\\')) == true)
        {
            return Result.Invalid($"The name '{name}' holds a character Excel does not take in a name; letters, digits, _, . and \\ are allowed.");
        }

        string upper = name.ToUpperInvariant();

        if (upper is "R" or "C" || CellAddress.TryParse(name, out _) == true || IsR1C1(upper) == true)
        {
            return Result.Invalid($"The name '{name}' is a cell reference, which Excel does not take as a name.");
        }

        return Result.Success();
    }

    private static bool IsR1C1(string upper)
    {
        return System.Text.RegularExpressions.Regex.IsMatch(upper, "^R[0-9]*C[0-9]*$", System.Text.RegularExpressions.RegexOptions.None, TimeSpan.FromSeconds(1));
    }

    private static bool SameName((string Name, Worksheet? Scope) entry, string name, Worksheet? scope)
    {
        return ReferenceEquals(entry.Scope, scope) == true && string.Equals(entry.Name, name, StringComparison.OrdinalIgnoreCase) == true;
    }


    /// <summary>The names defined here as definedName elements for the saved workbook, with the scope's position in the sheet list written.</summary>
    internal List<string> ChangedNameElements(Func<Worksheet, int> position)
    {
        List<string> elements = [];

        foreach ((string name, Worksheet? scope) in ChangedNames)
        {
            if (scope is not null && sheets.Contains(scope) == false)
            {
                continue;
            }

            int index = scope?.Index ?? -1;
            DefinedName? defined = DefinedNames.Find(candidate => candidate.Scope == index && string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase) == true);

            if (defined is null)
            {
                continue;
            }

            string local = string.Empty;

            if (scope is not null)
            {
                local = " localSheetId=\"" + position(scope).ToString(CultureInfo.InvariantCulture) + "\"";
            }

            string formula = FormulaFile.ToFile(defined.Formula, candidate => DefinedNames.Exists(other => string.Equals(other.Name, candidate, StringComparison.OrdinalIgnoreCase) == true));
            elements.Add("<definedName name=\"" + System.Security.SecurityElement.Escape(defined.Name) + "\"" + local + ">" + System.Security.SecurityElement.Escape(formula) + "</definedName>");
        }

        return elements;
    }

    /// <summary>Whether a name of the file (by name and the sheet it is local to, or null) was taken away or defined again here, so that the file's element is left out.</summary>
    internal bool ReplacesFileName(string name, Worksheet? scope)
    {
        return RemovedNames.Exists(removed => SameName(removed, name, scope) == true) || ChangedNames.Exists(changed => SameName(changed, name, scope) == true);
    }
}
