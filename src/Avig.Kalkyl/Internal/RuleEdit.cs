using System.Xml.Linq;
using Avig.Kalkyl.Reading;
using Avig.Kalkyl.Formulas;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// A change to a conditional format or data validation of an opened file, made to the sheet part in
/// turn with the rows and columns inserted and deleted (see <see cref="StructureXml.MoveSheetElement"/>).
/// A conditional format is found by its priority, which is the sheet's own number for each rule (also
/// the x14 ones); a data validation by its cells as they are when the change is made, since two
/// validations cannot share a cell.
/// </summary>
/// <param name="Validation">A data validation; otherwise a conditional format.</param>
/// <param name="Priority">The priority of the conditional format.</param>
/// <param name="Ranges">The cells of the data validation.</param>
internal sealed record RuleEdit(bool Validation, int Priority, string Ranges)
{
    /// <summary>The main namespace's formulas of x14 rules live in xm:f.</summary>
    private static readonly XNamespace Xm = "http://schemas.microsoft.com/office/excel/2006/main";

    /// <summary>
    /// The id that ties a rule to its x14 twin (a data bar has one in the sheet's rules and one with its
    /// newer settings in the extension list), or null; both change together.
    /// </summary>
    public string? LinkId { get; init; }

    /// <summary>Takes the rule away.</summary>
    public bool Remove { get; init; }

    /// <summary>The new cells, space-separated, or null to keep them.</summary>
    public string? NewRanges { get; init; }

    /// <summary>The new formulas in file form (with prefixes), or null to keep them; for a validation formula1 and formula2.</summary>
    public IReadOnlyList<string>? NewFormulas { get; init; }

    /// <summary>Makes the change in an element of the sheet part. False when nothing of the element is left.</summary>
    public bool Apply(XElement element)
    {
        if (Validation == true)
        {
            return ApplyToValidation(element);
        }

        return ApplyToFormat(element);
    }

    /// <summary>The ranges of a conditionalFormatting or dataValidation: its sqref attribute, or the xm:sqref child of an x14 one.</summary>
    public static string? RangesOf(XElement owner)
    {
        return (string?)owner.Attribute("sqref") ?? owner.Elements().FirstOrDefault(child => child.Name.LocalName == "sqref")?.Value;
    }

    private bool ApplyToFormat(XElement element)
    {
        foreach (XElement rule in element.DescendantsAndSelf().Where(Matches).ToList())
        {
            if (rule.Parent is XElement owner && ApplyToRule(element, rule, owner) == false)
            {
                return false;
            }
        }

        return true;
    }

    /// <summary>Whether a cfRule is the one changed: by its priority, or by the id it shares with its twin.</summary>
    private bool Matches(XElement item)
    {
        if (item.Name.LocalName != "cfRule")
        {
            return false;
        }

        if (LinkId is not null && ((string?)item.Attribute("id") == LinkId || LinkOf(item) == LinkId))
        {
            return true;
        }

        return Priority > 0 && XmlParts.Number(item.Attribute("priority"), int.MinValue) == Priority;
    }

    /// <summary>The x14:id inside a rule's extension list, which names its x14 twin.</summary>
    public static string? LinkOf(XElement rule)
    {
        return rule.Elements().Where(child => child.Name.LocalName == "extLst").Descendants().FirstOrDefault(child => child.Name.LocalName == "id")?.Value;
    }

    private bool ApplyToRule(XElement element, XElement rule, XElement owner)
    {
        if (Remove == true)
        {
            rule.Remove();

            if (owner.Elements().Any(child => child.Name.LocalName == "cfRule") == false)
            {
                if (ReferenceEquals(owner, element) == true)
                {
                    return false;
                }

                owner.Remove();
            }

            return true;
        }

        if (NewRanges is not null)
        {
            // A rule's formulas are written as for its first cell, and move with it, as in Excel. The rules that share the cells do too.
            if (TryFirstCell(RangesOf(owner), out CellAddress old) == true && TryFirstCell(NewRanges, out CellAddress first) == true)
            {
                foreach (XElement formula in owner.Elements().Where(child => child.Name.LocalName == "cfRule").Elements().Where(child => child.Name.LocalName == "formula" || (child.Name.LocalName == "f" && child.Name.Namespace == Xm)))
                {
                    if (FormulaShifter.Shift(formula.Value, first.Row - old.Row, first.Column - old.Column).IsSuccess(out string? moved) == true)
                    {
                        formula.Value = moved;
                    }
                }
            }

            SetRanges(owner, NewRanges);
        }

        if (NewFormulas is not null)
        {
            bool x14 = IsX14(rule);
            rule.Elements().Where(child => child.Name.LocalName is "formula" || (child.Name.LocalName == "f" && child.Name.Namespace == Xm)).Remove();

            for (int index = NewFormulas.Count - 1; index >= 0; index--)
            {
                if (x14 == true)
                {
                    rule.AddFirst(new XElement(Xm + "f", NewFormulas[index]));
                }
                else
                {
                    rule.AddFirst(new XElement(rule.Name.Namespace + "formula", NewFormulas[index]));
                }
            }
        }

        return true;
    }

    private bool ApplyToValidation(XElement element)
    {
        XElement? rule = element.DescendantsAndSelf().FirstOrDefault(item => item.Name.LocalName == "dataValidation" && RangesOf(item) == Ranges);

        if (rule is null)
        {
            return true;
        }

        if (Remove == true)
        {
            if (ReferenceEquals(rule, element) == true)
            {
                return false;
            }

            rule.Remove();

            return true;
        }

        if (NewRanges is not null)
        {
            SetRanges(rule, NewRanges);
        }

        if (NewFormulas is not null)
        {
            bool x14 = IsX14(rule);

            // A list Excel wrote twice (x12ac:list and a fallback formula1) becomes one plain formula1.
            rule.Elements().Where(child => child.Name.LocalName == "AlternateContent").Remove();

            for (int index = 0; index < 2; index++)
            {
                string name = "formula" + (index + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
                XElement? existing = rule.Elements().FirstOrDefault(child => child.Name.LocalName == name);
                string? formula = null;

                if (index < NewFormulas.Count)
                {
                    formula = NewFormulas[index];
                }

                if (formula is null)
                {
                    existing?.Remove();

                    continue;
                }

                XElement replacement = new(rule.Name.Namespace + name, formula);

                if (x14 == true)
                {
                    replacement = new XElement(rule.Name.Namespace + name, new XElement(Xm + "f", formula));
                }

                if (existing is not null)
                {
                    existing.ReplaceWith(replacement);
                }
                else if (index == 1 && rule.Elements().FirstOrDefault(child => child.Name.LocalName == "formula1") is XElement first)
                {
                    first.AddAfterSelf(replacement);
                }
                else
                {
                    rule.AddFirst(replacement);
                }
            }
        }

        return true;
    }

    /// <summary>An x14 rule: in the x14 namespace, with its formulas in xm:f.</summary>
    private static bool IsX14(XElement rule)
    {
        return rule.Name.NamespaceName.Contains("/office/spreadsheetml/2009/9/main", StringComparison.Ordinal) == true;
    }

    private static bool TryFirstCell(string? ranges, out CellAddress cell)
    {
        cell = default;

        if (CellRange.TryParse((ranges ?? string.Empty).Split(' ', StringSplitOptions.RemoveEmptyEntries).FirstOrDefault(), out CellRange range) == false)
        {
            return false;
        }

        cell = range.First;

        return true;
    }

    private static void SetRanges(XElement owner, string ranges)
    {
        if (owner.Attribute("sqref") is XAttribute attribute)
        {
            attribute.Value = ranges;
        }
        else if (owner.Elements().FirstOrDefault(child => child.Name.LocalName == "sqref") is XElement sqref)
        {
            sqref.Value = ranges;
        }
    }

    /// <summary>Whether a change is a rule edit of this sheet.</summary>
    public static bool IsFor(FormulaMover.Change change, string sheet)
    {
        return change.RuleEdit is not null && string.Equals(change.Sheet, sheet, StringComparison.OrdinalIgnoreCase) == true;
    }
}
