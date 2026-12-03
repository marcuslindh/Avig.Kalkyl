using System.Globalization;

namespace Avig.Kalkyl;

/// <summary>A formula that gives a number: <c>Fx.Sum(...)</c>, <c>Fx.Year(...)</c>, a number written in C#.</summary>
public sealed class FxNumber : FxValue
{
    internal FxNumber(string text, int precedence = FxPrecedence.Atom)
        : base(text, precedence)
    {
    }

    /// <summary>A number literal.</summary>
    /// <param name="number">The number; it must be finite.</param>
    public static implicit operator FxNumber(double number)
    {
        return Of(number);
    }

    /// <summary>A reference, whose cells give the numbers.</summary>
    /// <param name="reference">The reference.</param>
    public static implicit operator FxNumber(FxReference reference)
    {
        ArgumentNullException.ThrowIfNull(reference);

        return new FxNumber(reference.Text, reference.Precedence);
    }

    /// <summary>A value of any kind used as a number, as Excel converts it.</summary>
    /// <param name="value">The value.</param>
    public static implicit operator FxNumber(FxAny value)
    {
        ArgumentNullException.ThrowIfNull(value);

        return new FxNumber(value.Text, value.Precedence);
    }

    /// <summary>A reference to a cell.</summary>
    /// <param name="cell">The cell.</param>
    public static implicit operator FxNumber(CellAddress cell)
    {
        return FxReference.To(cell);
    }

    /// <summary>A reference to a range.</summary>
    /// <param name="range">The range.</param>
    public static implicit operator FxNumber(CellRange range)
    {
        return FxReference.To(range);
    }

    internal static FxNumber Of(double number)
    {
        if (double.IsFinite(number) == false)
        {
            throw new ArgumentOutOfRangeException(nameof(number), number, "Excel has no infinite numbers and no NaN.");
        }

        string text = number.ToString("R", CultureInfo.InvariantCulture);

        if (number < 0)
        {
            return new FxNumber(text, FxPrecedence.Negation);
        }

        return new FxNumber(text);
    }
}
