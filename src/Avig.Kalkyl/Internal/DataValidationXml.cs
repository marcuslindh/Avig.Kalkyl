using System.Globalization;
using System.Xml;
using System.Xml.Linq;

namespace Avig.Kalkyl.Internal;

/// <summary>
/// Writes &lt;dataValidations&gt;, as Excel 365 writes it: the defaults (between, stop) left out,
/// <c>showDropDown="1"</c> for a list without its arrow. Shared by the streaming writer and the document model.
/// </summary>
internal static class DataValidationXml
{
    /// <summary>Excel's limit on the data validations of one sheet.</summary>
    public const int MaxPerSheet = 65_534;

    /// <summary>
    /// Writes the element: the file's own rules first (<paramref name="original"/>, already moved
    /// and renamed by the caller), then the ones added. Nothing when there are none.
    /// </summary>
    public static async Task WriteAsync(XmlWriter xml, IReadOnlyList<(CellRange Range, DataValidation Rule)> rules, XElement? original)
    {
        List<XElement> own = [];

        if (original is not null)
        {
            own = [.. original.Elements().Where(element => element.Name.LocalName == "dataValidation")];
        }

        if (own.Count + rules.Count == 0)
        {
            return;
        }

        await xml.WriteStartElementAsync(null, "dataValidations", null);
        await xml.WriteAttributeStringAsync(null, "count", null, (own.Count + rules.Count).ToString(CultureInfo.InvariantCulture));

        if (original is not null)
        {
            foreach (XAttribute attribute in original.Attributes().Where(attribute => attribute.IsNamespaceDeclaration == false && attribute.Name.LocalName != "count"))
            {
                await xml.WriteAttributeStringAsync(null, attribute.Name.LocalName, attribute.Name.NamespaceName, attribute.Value);
            }
        }

        foreach (XElement element in own)
        {
            await element.WriteToAsync(xml, CancellationToken.None);
        }

        foreach ((CellRange range, DataValidation rule) in rules)
        {
            await WriteRuleAsync(xml, range, rule);
        }

        await xml.WriteEndElementAsync();
    }

    private static async Task WriteRuleAsync(XmlWriter xml, CellRange range, DataValidation rule)
    {
        await xml.WriteStartElementAsync(null, "dataValidation", null);
        await xml.WriteAttributeStringAsync(null, "type", null, TypeName(rule.Kind));

        if (rule.Alert != ValidationAlert.Stop)
        {
            await xml.WriteAttributeStringAsync(null, "errorStyle", null, AlertName(rule.Alert));
        }

        string name = OperatorName(rule);

        if (name != "between")
        {
            await xml.WriteAttributeStringAsync(null, "operator", null, name);
        }

        await FlagAsync(xml, "allowBlank", rule.AllowBlank);

        // The attribute hides the arrow: Excel's name says the opposite of what it does.
        await FlagAsync(xml, "showDropDown", rule.Kind == DataValidationKind.List && rule.ShowDropDown == false);
        await FlagAsync(xml, "showInputMessage", rule.ShowInputMessage);
        await FlagAsync(xml, "showErrorMessage", rule.ShowErrorMessage);
        await TextAsync(xml, "errorTitle", rule.ErrorTitle);
        await TextAsync(xml, "error", rule.ErrorMessage);
        await TextAsync(xml, "promptTitle", rule.InputTitle);
        await TextAsync(xml, "prompt", rule.InputMessage);
        await xml.WriteAttributeStringAsync(null, "sqref", null, range.ToString());
        await xml.WriteElementStringAsync(null, "formula1", null, rule.First);

        if (rule.Second is not null)
        {
            await xml.WriteElementStringAsync(null, "formula2", null, rule.Second);
        }

        await xml.WriteEndElementAsync();
    }

    private static async Task FlagAsync(XmlWriter xml, string name, bool value)
    {
        if (value == true)
        {
            await xml.WriteAttributeStringAsync(null, name, null, "1");
        }
    }

    private static async Task TextAsync(XmlWriter xml, string name, string? value)
    {
        if (value is not null)
        {
            await xml.WriteAttributeStringAsync(null, name, null, value);
        }
    }

    internal static string TypeName(DataValidationKind kind)
    {
        return kind switch
        {
            DataValidationKind.List => "list",
            DataValidationKind.WholeNumber => "whole",
            DataValidationKind.Decimal => "decimal",
            DataValidationKind.Date => "date",
            DataValidationKind.Time => "time",
            DataValidationKind.TextLength => "textLength",
            _ => "custom",
        };
    }

    private static string AlertName(ValidationAlert alert)
    {
        return alert switch
        {
            ValidationAlert.Warning => "warning",
            _ => "information",
        };
    }

    /// <summary>The operator attribute; between, the default, is not written, and lists and custom rules have none.</summary>
    private static string OperatorName(DataValidation rule)
    {
        if (rule.Kind is DataValidationKind.List or DataValidationKind.Custom)
        {
            return "between";
        }

        if (rule.Operator is not ComparisonOperator comparison)
        {
            if (rule.Negated == true)
            {
                return "notBetween";
            }

            return "between";
        }

        return comparison switch
        {
            ComparisonOperator.Equal => "equal",
            ComparisonOperator.NotEqual => "notEqual",
            ComparisonOperator.GreaterThan => "greaterThan",
            ComparisonOperator.GreaterThanOrEqual => "greaterThanOrEqual",
            ComparisonOperator.LessThan => "lessThan",
            _ => "lessThanOrEqual",
        };
    }
}
