namespace Avig.Kalkyl.Features;

/// <summary>Drop-down lists and input rules.</summary>
public sealed class DataValidationSample : FeatureSample
{
    public override string Folder => "35-data-validation";

    public override string Title => "Data validation";

    public override string Description => """
        `AddDataValidation` is Data, Data Validation: a drop-down list (written out or from cells), whole numbers,
        decimals, dates and lengths within limits, or a formula of your own. A rule can show an input message when
        the cell is selected, and an error message that stops the input, warns or only informs.
        """;

    public override string ResultFile => "timesheet.xlsx";

    public override string ResultSheet => "Hours";

    public override string ResultRange => "A1:E4";

    public override async Task RunAsync()
    {
        #region sample
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Hours"));
        Worksheet lists = SampleData.Check(book.AddSheet("Lists"));
        string[] headings = ["Task", "Status", "Person", "Hours", "Date"];

        for (int column = 0; column < headings.Length; column++)
        {
            sheet[0, column] = Cell.Of(headings[column]).Bold().Background("#DDEBF7");
        }

        lists["A1"] = "Ada";
        lists["A2"] = "Bo";
        sheet["A2"] = "Order chairs";
        sheet["B2"] = "Open";
        sheet["C2"] = "Ada";
        sheet["D2"] = 6;
        sheet["E2"] = Cell.Of(new DateOnly(2026, 3, 2)).NumberFormat("yyyy-mm-dd");
        sheet.SetColumnWidth(0, 16);
        sheet.SetColumnWidth(4, 12);

        sheet.AddDataValidation("B2:B100", DataValidation.List("Open", "Done", "Cancelled"));
        sheet.AddDataValidation("C2:C100", DataValidation.ListFrom("Lists!$A$1:$A$20"));     // the values in cells

        DataValidation hours = DataValidation.Between(ValidationType.Number, 0, 24) with
        {
            InputTitle = "Hours",
            InputMessage = "Hours worked that day, 0–24.",
            ErrorMessage = "A day has 24 hours.",
        };

        sheet.AddDataValidation("D2:D100", hours);
        sheet.AddDataValidation("E2:E100", DataValidation.Compare(ComparisonOperator.GreaterThanOrEqual, new DateOnly(2026, 1, 1)));

        foreach (DataValidationInfo rule in sheet.DataValidations)
        {
            Console.WriteLine($"{rule.Type} on {rule.Ranges}: {rule.Formula1}");
        }

        await book.SaveAsync("timesheet.xlsx");
        #endregion
    }
}
