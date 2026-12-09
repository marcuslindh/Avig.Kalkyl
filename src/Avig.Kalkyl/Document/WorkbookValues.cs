namespace Avig.Kalkyl;

/// <summary>Formulas replaced by their values in every sheet.</summary>
public sealed partial class Workbook
{
    /// <summary>
    /// Replaces every formula in every sheet by the value it last had, as <see cref="Worksheet.ConvertToValues()"/>
    /// does for one sheet: a file to send on that shows its numbers and not how they were reached.
    /// Defined names, conditional formatting, validation and charts keep their formulas.
    /// </summary>
    /// <returns>The number of formulas replaced.</returns>
    public int ConvertToValues()
    {
        int count = 0;

        foreach (Worksheet sheet in Sheets)
        {
            count += sheet.ConvertToValues();
        }

        return count;
    }
}
