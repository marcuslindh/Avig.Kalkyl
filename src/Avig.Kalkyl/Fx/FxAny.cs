namespace Avig.Kalkyl;

/// <summary>
/// A formula that can give a value of any kind, or an array: <c>Fx.If(...)</c>,
/// <c>Fx.VLookup(...)</c>, <c>Fx.Filter(...)</c>, a name a LAMBDA or LET gives. It is taken
/// wherever a number, text or a boolean is, as Excel converts it.
/// </summary>
public sealed class FxAny : FxValue
{
    internal FxAny(string text, int precedence = FxPrecedence.Atom)
        : base(text, precedence)
    {
    }
}
