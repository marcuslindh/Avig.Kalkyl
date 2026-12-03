using System.Diagnostics.CodeAnalysis;

namespace Avig.Kalkyl;

/// <summary>A formula that gives TRUE or FALSE: a comparison, <c>Fx.IsBlank(...)</c>, a bool written in C#.</summary>
[SuppressMessage("Usage", "CA2225:Operator overloads have named alternates", Justification = "Fx.Not, Fx.And and Fx.Or are the named forms.")]
public sealed class FxLogical : FxValue
{
    internal FxLogical(string text, int precedence = FxPrecedence.Atom)
        : base(text, precedence)
    {
    }

    /// <summary>TRUE or FALSE.</summary>
    /// <param name="flag">The value.</param>
    public static implicit operator FxLogical(bool flag)
    {
        return Of(flag);
    }

    /// <summary>A reference, whose cells give the values.</summary>
    /// <param name="reference">The reference.</param>
    public static implicit operator FxLogical(FxReference reference)
    {
        ArgumentNullException.ThrowIfNull(reference);

        return new FxLogical(reference.Text, reference.Precedence);
    }

    /// <summary>A value of any kind used as TRUE or FALSE, as Excel converts it.</summary>
    /// <param name="value">The value.</param>
    public static implicit operator FxLogical(FxAny value)
    {
        ArgumentNullException.ThrowIfNull(value);

        return new FxLogical(value.Text, value.Precedence);
    }

    /// <summary>A reference to a cell.</summary>
    /// <param name="cell">The cell.</param>
    public static implicit operator FxLogical(CellAddress cell)
    {
        return FxReference.To(cell);
    }

    /// <summary>A reference to a range.</summary>
    /// <param name="range">The range.</param>
    public static implicit operator FxLogical(CellRange range)
    {
        return FxReference.To(range);
    }

    /// <summary>NOT(value).</summary>
    /// <param name="value">The value.</param>
    public static FxLogical operator !(FxLogical value)
    {
        return Fx.Not(value);
    }

    internal static FxLogical Of(bool flag)
    {
        if (flag == true)
        {
            return new FxLogical("TRUE");
        }

        return new FxLogical("FALSE");
    }
}
