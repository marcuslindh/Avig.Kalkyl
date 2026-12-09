namespace Avig.Kalkyl.Features;

/// <summary>CellValue.</summary>
public sealed class ValuesSample : FeatureSample
{
    public override string Folder => "09-values";

    public override string Title => "Values";

    public override string Description => """
        `CellValue` is text, a number, true or false, a date, an error or nothing. Excel stores dates as numbers
        with a date format; Kalkyl turns them back into `DateTime`, including the made-up 29 February 1900 and
        workbooks that count from 1904. Strings, numbers, booleans and dates convert to a `CellValue` by
        themselves, and the `TryGet…` methods read one back.
        """;

    public override Task RunAsync()
    {
        #region sample
        CellValue text = "Ada";                          // implicit from string, double, int, long, decimal, bool, DateTime, DateOnly
        CellValue number = CellValue.Number(42.5);
        CellValue date = new DateOnly(2026, 11, 24);
        CellValue error = CellValue.Error("#N/A");
        CellValue nothing = CellValue.Empty;

        foreach (CellValue value in new[] { text, number, date, error, nothing, CellValue.Bool(true) })
        {
            string kind = value.Kind switch
            {
                CellKind.Text => "text",
                CellKind.Number => "a number",
                CellKind.Bool => "true or false",
                CellKind.Date => "a date",
                CellKind.Error => "an error",
                _ => "empty",
            };

            Console.WriteLine($"'{value}' is {kind}");
        }

        if (number.TryGetNumber(out double amount) == true && date.TryGetDate(out DateTime day) == true && error.TryGetError(out string? code) == true)
        {
            Console.WriteLine($"{amount}, {day:yyyy-MM-dd}, {code}");
        }

        Console.WriteLine($"A cell holds at most {CellValue.MaxTextLength} characters; empty: {nothing.IsEmpty}");
        #endregion

        return Task.CompletedTask;
    }
}
