namespace Avig.Kalkyl.Features;

/// <summary>Listing and removing what a sheet has.</summary>
public sealed class RemoveSample : FeatureSample
{
    public override string Folder => "41-listing-and-removing";

    public override string Title => "Listing and removing";

    public override string Description => """
        A sheet lists its notes, comments, links, conditional formats and data validations, the file's own and those
        added, and removes them: a note or a link by its cell, rules over a range (a rule keeps the cells outside
        it), as Excel's Clear and Delete do.
        """;

    public override string Prepared => "The sample starts from `review.xlsx`: a sheet with a note, a link, a rule and a validation.";

    public override async Task PrepareAsync()
    {
        Workbook book = Workbook.Create();
        Worksheet sheet = SampleData.Check(book.AddSheet("Review"));
        sheet["A1"] = "Help";
        SampleData.Check(sheet.AddHyperlink("A1", Hyperlink.ToUrl("https://example.com/help")));
        SampleData.Check(sheet.AddNote("D2", new Note("Check this")));
        sheet.AddConditionalFormat("B2:B20", ConditionalFormat.WhenCell(ComparisonOperator.GreaterThan, 10, new Style { Bold = true }));
        sheet.AddDataValidation("C2:C20", DataValidation.List("Yes", "No"));
        SampleData.Check(await book.SaveAsync("review.xlsx"));
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("review.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
        {
            return;
        }

        Worksheet sheet = book.Sheets[0];

        foreach (ConditionalFormatInfo rule in sheet.ConditionalFormats)
        {
            Console.WriteLine($"Rule: {rule.Type} on {rule.Ranges}");
        }

        Console.WriteLine($"{sheet.Notes.Count} note, {sheet.Hyperlinks.Count} link, {sheet.DataValidations.Count} validation");

        sheet.ClearConditionalFormats("B10:B20");           // the rule keeps B2:B9
        sheet.ClearDataValidation("C2:C20");
        sheet.RemoveNote("D2");
        sheet.RemoveHyperlink("A1");
        Console.WriteLine($"Remove a comment that is not there: {sheet.RemoveComment("E5").Status}");

        Console.WriteLine($"Now: rule on {sheet.ConditionalFormats[0].Ranges}, {sheet.Notes.Count} notes, {sheet.Hyperlinks.Count} links, {sheet.DataValidations.Count} validations");
        await book.SaveAsync("review.xlsx");
        #endregion
    }
}
