namespace Avig.Kalkyl.Features;

/// <summary>The workbook's properties: title, author, company, dates and custom properties.</summary>
public sealed class DocumentPropertiesSample : FeatureSample
{
    public override string Folder => "55-document-properties";

    public override string Title => "Document properties";

    public override string Description => """
        `Workbook.Properties` has what File, Info and the Properties dialog show: title, subject, author, keywords,
        comments, category, status, company, manager, the dates and the custom properties (text, a number, TRUE or
        FALSE, or a date). An opened file's own are read; only what changes is written back, so the rest of the
        file's properties stays. A new workbook has none until they are set. `XlsxWriter.Properties` and
        `XlsxReader.GetPropertiesAsync` do the same for the streaming writer and reader. Nothing shows in the cells,
        so the result is the console.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`, a budget whose author is set.";

    public override async Task PrepareAsync()
    {
        Workbook book = SampleData.Budget();
        book.Properties.Author = "Finance";
        book.Properties.SetCustom("Department", "Sales");
        await book.SaveAsync("budget.xlsx");
    }

    public override async Task RunAsync()
    {
        #region sample
        if ((await Workbook.OpenAsync("budget.xlsx")).IsSuccess(out Workbook? book) == false)
        {
            return;
        }

        DocumentProperties properties = book.Properties;
        Console.WriteLine($"Author: {properties.Author}, custom: {string.Join(", ", properties.Custom.Select(custom => custom.Name))}");

        properties.Title = "Budget 2027";
        properties.Subject = "Monthly amounts and targets";
        properties.Keywords = "budget; 2027";
        properties.Company = "Example AB";
        properties.Status = "Draft";
        properties.Created = new DateTimeOffset(2026, 12, 1, 8, 0, 0, TimeSpan.Zero);
        properties.Modified = new DateTimeOffset(2026, 12, 9, 14, 30, 0, TimeSpan.Zero);

        properties.SetCustom("Version", 3);
        properties.SetCustom("Approved", true);
        properties.SetCustom("Due", new DateTime(2027, 1, 31));      // local time, as Excel takes it
        properties.RemoveCustom("Department");
        await book.SaveAsync("budget-2027.xlsx");

        // The streaming writer sets them before CompleteAsync.
        await using (XlsxWriter writer = await XlsxWriter.CreateAsync(File.Create("report.xlsx")))
        {
            writer.Properties.Title = "Monthly report";
            writer.Properties.SetCustom("Rows", 12);
            await writer.AddSheetAsync("Report");
        }

        // The streaming reader reads them without the cells.
        if ((await XlsxReader.OpenAsync("budget-2027.xlsx")).IsSuccess(out XlsxReader? reader) == true)
        {
            await using (reader)
            {
                DocumentProperties read = await reader.GetPropertiesAsync();
                Console.WriteLine($"{read.Title} ({read.Status}) by {read.Author}, {read.Company}, saved {read.Modified:yyyy-MM-dd HH:mm} UTC");

                foreach (CustomProperty custom in read.Custom)
                {
                    Console.WriteLine($"  {custom.Name} = {custom.Value} ({custom.Value.Kind})");
                }
            }
        }
        #endregion
    }
}
