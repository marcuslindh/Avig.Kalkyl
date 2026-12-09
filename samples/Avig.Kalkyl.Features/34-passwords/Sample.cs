namespace Avig.Kalkyl.Features;

/// <summary>Encrypted files and workbook protection.</summary>
public sealed class PasswordsSample : FeatureSample
{
    public override string Folder => "34-passwords";

    public override string Title => "Passwords";

    public override string Description => """
        `Workbook.Password` encrypts the file as Excel 365 does (Agile encryption): Excel asks for the password to
        open it. `OpenAsync` with the password opens such a file, also one encrypted by Excel 2007. `Protection`
        locks the workbook's structure, so that no sheets are added, removed or renamed.
        """;

    public override string Prepared => "The sample starts from `budget.xlsx`, a small budget.";

    public override Task PrepareAsync()
    {
        return SampleData.BudgetAsync("budget.xlsx");
    }

    public override async Task RunAsync()
    {
        #region sample
        Result<Workbook> opened = await Workbook.OpenAsync("budget.xlsx");

        if (opened.IsFailure(out string? error, out _, out Workbook? book) == true)
        {
            return;
        }

        book.Protection = new WorkbookProtection { Password = "structure" };   // no sheets added, removed or renamed

        book.Password = "open sesame";                      // the file is encrypted: Excel asks for this to open it
        await book.SaveAsync("budget-locked.xlsx");

        Result<Workbook> locked = await Workbook.OpenAsync("budget-locked.xlsx");
        Console.WriteLine($"Without the password: {locked.ErrorKind()}");

        Result<Workbook> wrong = await Workbook.OpenAsync("budget-locked.xlsx", "guess");
        Console.WriteLine($"With a wrong one: {wrong.Status}");

        if ((await Workbook.OpenAsync("budget-locked.xlsx", "open sesame")).IsFailure(out error, out _, out Workbook? again) == true)
        {
            Console.WriteLine(error);

            return;
        }

        Console.WriteLine($"With the right one: {again.Sheets[0]["B14"].Value}");
        again.Password = null;                              // saved without a password from now on
        await again.SaveAsync("budget-open.xlsx");
        #endregion
    }
}
