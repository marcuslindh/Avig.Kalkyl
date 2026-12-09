using Avig.OpenXml;

namespace Avig.Kalkyl.Features;

/// <summary>Finding and removing macros and other active content.</summary>
public sealed class ActiveContentSample : FeatureSample
{
    public override string Folder => "54-macros-and-active-content";

    public override string Title => "Macros and active content";

    public override string Description => """
        A workbook from outside may run code or reach out when it is opened: macros, ActiveX controls, links to other
        files, DDE, data connections and Power Query. `ActiveContent` says what a file has, `ExternalReferences` where
        its links go, and `RemoveMacros` and `RemoveActiveContent` take it all out, so the saved file is an ordinary
        .xlsx; linked cells keep their last values. A zip file that says two things is refused as damaged.
        """;

    public override string Prepared => "The sample starts from `upload.xlsx`, a plain workbook as most uploads are.";

    public override Task PrepareAsync()
    {
        return SampleData.BudgetAsync("upload.xlsx");
    }

    public override async Task RunAsync()
    {
        #region sample
        if ((await Workbook.OpenAsync("upload.xlsx")).IsSuccess(out Workbook? book) == false)
        {
            return;
        }

        Console.WriteLine($"Active content: {book.ActiveContent}, macros: {book.HasMacros}");

        if (book.ActiveContent != ActiveContent.None)
        {
            foreach (OpcExternalRelationship link in book.ExternalReferences)
            {
                Console.WriteLine($"{link.Kind}: {link.Target}");   // externalLinkPath: file:///\\server\share\other.xlsx …
            }

            if (book.RemoveActiveContent().IsFailure(out string? error, out _) == true)
            {
                Console.WriteLine(error);                // a slicer on a pivot table fed by a connection

                return;
            }
        }

        await book.SaveAsync("clean.xlsx");             // no macros, no links; the linked cells keep their last values
        Console.WriteLine("Saved clean.xlsx");
        #endregion
    }
}
