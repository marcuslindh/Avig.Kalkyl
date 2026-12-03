namespace Avig.Kalkyl;

/// <summary>
/// A function as a value, for MAP, REDUCE, BYROW, GROUPBY and the like: a LAMBDA made with
/// <see cref="Fx.Lambda(Func{FxAny, FxValue})"/>, or one of Excel's functions by name
/// (<see cref="Sum"/>, <see cref="Average"/> …).
/// </summary>
public sealed class FxLambda : FxValue
{
    internal FxLambda(string text)
        : base(text, FxPrecedence.Atom)
    {
    }

    /// <summary>SUM as a value.</summary>
    public static FxLambda Sum { get; } = new("SUM");

    /// <summary>AVERAGE as a value.</summary>
    public static FxLambda Average { get; } = new("AVERAGE");

    /// <summary>COUNT as a value.</summary>
    public static FxLambda Count { get; } = new("COUNT");

    /// <summary>COUNTA as a value.</summary>
    public static FxLambda CountA { get; } = new("COUNTA");

    /// <summary>MAX as a value.</summary>
    public static FxLambda Max { get; } = new("MAX");

    /// <summary>MIN as a value.</summary>
    public static FxLambda Min { get; } = new("MIN");

    /// <summary>PRODUCT as a value.</summary>
    public static FxLambda Product { get; } = new("PRODUCT");

    /// <summary>MEDIAN as a value.</summary>
    public static FxLambda Median { get; } = new("MEDIAN");

    /// <summary>STDEV.S as a value.</summary>
    public static FxLambda StDevS { get; } = new("STDEV.S");

    /// <summary>STDEV.P as a value.</summary>
    public static FxLambda StDevP { get; } = new("STDEV.P");

    /// <summary>VAR.S as a value.</summary>
    public static FxLambda VarS { get; } = new("VAR.S");

    /// <summary>VAR.P as a value.</summary>
    public static FxLambda VarP { get; } = new("VAR.P");

    /// <summary>CONCAT as a value.</summary>
    public static FxLambda Concat { get; } = new("CONCAT");

    /// <summary>ARRAYTOTEXT as a value.</summary>
    public static FxLambda ArrayToText { get; } = new("ARRAYTOTEXT");
}
