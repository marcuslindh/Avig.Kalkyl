using System.Globalization;

namespace Avig.Kalkyl;

/// <summary>
/// Excel's iterative calculation (File, Options, Formulas, Enable iterative calculation): formulas in a
/// circular reference are calculated again and again, each time from the values of the time before,
/// until no value changes by more than <see cref="MaxChange"/> or <see cref="MaxIterations"/> rounds
/// have been calculated. Every formula in a circle, in the whole workbook, takes part in each round.
/// </summary>
/// <param name="MaxIterations">The most rounds of one recalculation, 1 to 32767; Excel's default is 100.</param>
/// <param name="MaxChange">The change under which the values count as settled; Excel's default is 0.001.</param>
public sealed record IterativeCalculation(int MaxIterations = 100, double MaxChange = 0.001)
{
    /// <summary>The most rounds Excel allows.</summary>
    public const int MaxAllowedIterations = 32767;

    /// <summary>The most rounds of one recalculation.</summary>
    public int MaxIterations { get; } = Check(MaxIterations);

    /// <summary>The change under which the values count as settled, 0 or more.</summary>
    public double MaxChange { get; } = CheckChange(MaxChange);

    /// <summary>The settings from calcPr's iterateCount and iterateDelta, with Excel's defaults for what is missing or wrong.</summary>
    internal static IterativeCalculation Read(string? count, string? delta)
    {
        int iterations = 100;
        double change = 0.001;

        if (int.TryParse(count, NumberStyles.None, CultureInfo.InvariantCulture, out int parsed) == true && parsed >= 1 && parsed <= MaxAllowedIterations)
        {
            iterations = parsed;
        }

        if (double.TryParse(delta, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsedChange) == true && parsedChange >= 0 && double.IsFinite(parsedChange) == true)
        {
            change = parsedChange;
        }

        return new IterativeCalculation(iterations, change);
    }

    private static int Check(int iterations)
    {
        ArgumentOutOfRangeException.ThrowIfLessThan(iterations, 1, nameof(MaxIterations));
        ArgumentOutOfRangeException.ThrowIfGreaterThan(iterations, MaxAllowedIterations, nameof(MaxIterations));

        return iterations;
    }

    private static double CheckChange(double change)
    {
        if (change < 0 || double.IsFinite(change) == false)
        {
            throw new ArgumentOutOfRangeException(nameof(change), change, "The change (MaxChange) must be a number, 0 or more.");
        }

        return change;
    }
}
