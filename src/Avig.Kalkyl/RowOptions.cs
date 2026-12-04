namespace Avig.Kalkyl;

/// <summary>
/// How a row looks, for <see cref="SheetWriter.WriteRowAsync(IReadOnlyList{Cell}, RowOptions, CancellationToken)"/>:
/// its height, whether it is hidden, and its outline level (how deep in groups it is).
/// </summary>
public sealed record RowOptions
{
    private readonly double? height;
    private readonly int outlineLevel;

    /// <summary>The height in points, 0 to 409; null for Excel's own, which fits the contents.</summary>
    public double? Height
    {
        get => height;
        init
        {
            if (value is double points && (double.IsFinite(points) == false || points < 0 || points > 409))
            {
                throw new ArgumentOutOfRangeException(nameof(Height), value, "A row is 0 to 409 points high.");
            }

            height = value;
        }
    }

    /// <summary>The row is hidden.</summary>
    public bool Hidden { get; init; }

    /// <summary>How many groups the row is in, 0 to 7, as Data, Group makes them; the rows of a group share a level.</summary>
    public int OutlineLevel
    {
        get => outlineLevel;
        init
        {
            ArgumentOutOfRangeException.ThrowIfNegative(value, nameof(OutlineLevel));
            ArgumentOutOfRangeException.ThrowIfGreaterThan(value, 7, nameof(OutlineLevel));
            outlineLevel = value;
        }
    }

    /// <summary>The row under a collapsed group: Excel shows the group's + button on it. The group's own rows are <see cref="Hidden"/>.</summary>
    public bool Collapsed { get; init; }
}