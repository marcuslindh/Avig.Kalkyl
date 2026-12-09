namespace Avig.Kalkyl.Features;

/// <summary>Results instead of exceptions.</summary>
public sealed class ResultsSample : FeatureSample
{
    public override string Folder => "01-results";

    public override string Title => "Results instead of exceptions";

    public override string Description => """
        Everything that can go wrong for a reason outside your code (a missing file, a damaged upload, a sheet
        name Excel refuses) returns a `Result` or `Result<T>` from [Avig.Result](https://www.nuget.org/packages/Avig.Result).
        `IsFailure(out error, out status, out value)` gives either the error and its `ResultStatus`, or the
        value, in one call. Exceptions are kept for programming errors, such as a row number below zero.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`, a small budget made by the program.";

    public override Task PrepareAsync()
    {
        return SampleData.BudgetAsync("budget.xlsx");
    }

    public override async Task RunAsync()
    {
        #region sample
        // A file that is not there: NotFound, and no exception.
        Result<Workbook> missing = await Workbook.OpenAsync("no-such-file.xlsx");

        if (missing.IsFailure(out string? error, out ResultStatus status, out _) == true)
        {
            Console.WriteLine($"{status}: {error}");
        }

        // One call gives either the error and its status, or the value.
        if ((await Workbook.OpenAsync("budget.xlsx")).IsFailure(out error, out status, out Workbook? book) == true)
        {
            Console.WriteLine($"{status}: {error}");

            return;
        }

        // A sheet name Excel refuses is Invalid; a name that is taken is Conflict.
        Console.WriteLine(book.AddSheet("Q1/Q2").Status);
        Console.WriteLine(book.AddSheet("budget").Status);

        // When only success matters, or only the value:
        bool saved = (await book.SaveAsync("copy.xlsx")).IsSuccess(out _, out _);

        if (book.Sheet("Budget").IsSuccess(out Worksheet? sheet) == true)
        {
            Console.WriteLine($"{sheet.Name} has {sheet.RowCount} rows; saved a copy: {saved}");
        }
        #endregion
    }
}
