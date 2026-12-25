namespace Avig.Kalkyl.Fuzz;

/// <summary>A clock that stands still, so that NOW() and the date of a comment are the same in every run of an input.</summary>
internal sealed class FixedClock : TimeProvider
{
    /// <summary>The clock every workbook of a comparison gets.</summary>
    public static FixedClock Instance { get; } = new();

    /// <inheritdoc />
    public override TimeZoneInfo LocalTimeZone => TimeZoneInfo.Utc;

    /// <inheritdoc />
    public override DateTimeOffset GetUtcNow()
    {
        return new DateTimeOffset(2026, 5, 6, 7, 8, 9, TimeSpan.Zero);
    }

    /// <summary>Whether a workbook has a formula that gives another value every time.</summary>
    public static bool HasChance(Workbook book)
    {
        return book.Sheets.SelectMany(sheet => sheet.Rows).SelectMany(row => row.Cells).Any(cell => cell.Formula?.Contains("RAND", StringComparison.OrdinalIgnoreCase) == true)
            || book.Names.Any(name => name.Formula.Contains("RAND", StringComparison.OrdinalIgnoreCase));
    }
}
