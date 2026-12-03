using System.Diagnostics.CodeAnalysis;

namespace Avig.Kalkyl;

/// <summary>
/// A formula built in C#: <c>Fx.Sum(Fx.Ref("B2:B9")) * 1.25</c>. Every Excel function is a method
/// on <see cref="Fx"/>, so a misspelled function, a missing argument or text where a number goes
/// is a compile error rather than #NAME? or #VALUE! in Excel. The result converts to a
/// <see cref="Cell"/> (<c>sheet["B10"] = Fx.Sum(...)</c>), and <see cref="ToString"/> gives the
/// formula's text, the same text <see cref="Cell.FromFormula(string)"/> takes.
/// </summary>
/// <remarks>
/// The kinds of value are <see cref="FxNumber"/>, <see cref="FxText"/>, <see cref="FxLogical"/>
/// and <see cref="FxReference"/>; a function that can give any of them (IF, VLOOKUP, FILTER) gives
/// <see cref="FxAny"/>. A reference and an <see cref="FxAny"/> are taken wherever a value is, as in
/// Excel; numbers, text and booleans written in C# become literals. The operators are Excel's:
/// <c>+ - * /</c>, comparisons that give an <see cref="FxLogical"/>, and <c>&amp;</c> to join text.
/// </remarks>
[SuppressMessage("Usage", "CA2225:Operator overloads have named alternates", Justification = "The operators stand for Excel's; Fx has the functions.")]
public abstract class FxValue
{
    private protected FxValue(string text, int precedence)
    {
        Text = text;
        Precedence = precedence;
    }

    /// <summary>The formula text, without a leading =.</summary>
    internal string Text { get; }

    /// <summary>How tightly the expression binds (see <see cref="FxPrecedence"/>), to know when it needs parentheses.</summary>
    internal int Precedence { get; }

    /// <summary>A number literal.</summary>
    /// <param name="number">The number; it must be finite.</param>
    public static implicit operator FxValue(double number)
    {
        return FxNumber.Of(number);
    }

    /// <summary>A text literal.</summary>
    /// <param name="text">The text, at most 255 characters, as Excel allows in a formula.</param>
    public static implicit operator FxValue(string text)
    {
        return FxText.Of(text);
    }

    /// <summary>TRUE or FALSE.</summary>
    /// <param name="flag">The value.</param>
    public static implicit operator FxValue(bool flag)
    {
        return FxLogical.Of(flag);
    }

    /// <summary>A reference to a cell.</summary>
    /// <param name="cell">The cell.</param>
    public static implicit operator FxValue(CellAddress cell)
    {
        return FxReference.To(cell);
    }

    /// <summary>A reference to a range.</summary>
    /// <param name="range">The range.</param>
    public static implicit operator FxValue(CellRange range)
    {
        return FxReference.To(range);
    }

    /// <summary>The formula as a cell, as <see cref="Cell.FromFormula(FxValue)"/> makes it.</summary>
    /// <param name="formula">The formula.</param>
    public static implicit operator Cell(FxValue formula)
    {
        return Cell.FromFormula(formula);
    }

    /// <summary>Addition.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxNumber operator +(FxValue left, FxValue right)
    {
        return new FxNumber(Binary(left, "+", right, FxPrecedence.Add), FxPrecedence.Add);
    }

    /// <summary>Subtraction.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxNumber operator -(FxValue left, FxValue right)
    {
        return new FxNumber(Binary(left, "-", right, FxPrecedence.Add), FxPrecedence.Add);
    }

    /// <summary>Multiplication.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxNumber operator *(FxValue left, FxValue right)
    {
        return new FxNumber(Binary(left, "*", right, FxPrecedence.Multiply), FxPrecedence.Multiply);
    }

    /// <summary>Division.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxNumber operator /(FxValue left, FxValue right)
    {
        return new FxNumber(Binary(left, "/", right, FxPrecedence.Multiply), FxPrecedence.Multiply);
    }

    /// <summary>Negation.</summary>
    /// <param name="value">The value.</param>
    public static FxNumber operator -(FxValue value)
    {
        ArgumentNullException.ThrowIfNull(value);

        return new FxNumber("-" + Operand(value, FxPrecedence.Negation, false), FxPrecedence.Negation);
    }

    /// <summary>Joins two values as text, Excel's &amp;.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxText operator &(FxValue left, FxValue right)
    {
        return new FxText(Binary(left, "&", right, FxPrecedence.Concatenate), FxPrecedence.Concatenate);
    }

    /// <summary>Excel's =: TRUE when the two are equal (text without regard to case).</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxLogical operator ==(FxValue left, FxValue right)
    {
        return Compare(left, "=", right);
    }

    /// <summary>Excel's &lt;&gt;.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxLogical operator !=(FxValue left, FxValue right)
    {
        return Compare(left, "<>", right);
    }

    /// <summary>Excel's &lt;.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxLogical operator <(FxValue left, FxValue right)
    {
        return Compare(left, "<", right);
    }

    /// <summary>Excel's &gt;.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxLogical operator >(FxValue left, FxValue right)
    {
        return Compare(left, ">", right);
    }

    /// <summary>Excel's &lt;=.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxLogical operator <=(FxValue left, FxValue right)
    {
        return Compare(left, "<=", right);
    }

    /// <summary>Excel's &gt;=.</summary>
    /// <param name="left">The left side.</param>
    /// <param name="right">The right side.</param>
    public static FxLogical operator >=(FxValue left, FxValue right)
    {
        return Compare(left, ">=", right);
    }

    /// <summary>The value raised to a power, Excel's ^.</summary>
    /// <param name="exponent">The power.</param>
    /// <returns>The expression.</returns>
    public FxNumber Power(FxValue exponent)
    {
        return new FxNumber(Binary(this, "^", exponent, FxPrecedence.Power), FxPrecedence.Power);
    }

    /// <summary>The value as a percentage, Excel's %: 50% is 0.5.</summary>
    /// <returns>The expression.</returns>
    public FxNumber Percent()
    {
        return new FxNumber(Operand(this, FxPrecedence.Percent, false) + "%", FxPrecedence.Percent);
    }

    /// <summary>The formula text, without a leading =, for example <c>SUM(B2:B9)*1.25</c>.</summary>
    /// <returns>The text.</returns>
    public override string ToString()
    {
        return Text;
    }

    /// <summary>True for an expression of the same kind with the same text.</summary>
    /// <param name="obj">The other object.</param>
    /// <returns>Whether they are equal.</returns>
    public override bool Equals(object? obj)
    {
        return obj is FxValue other && other.GetType() == GetType() && string.Equals(other.Text, Text, StringComparison.Ordinal) == true;
    }

    /// <summary>A hash of the text.</summary>
    /// <returns>The hash.</returns>
    public override int GetHashCode()
    {
        return Text.GetHashCode(StringComparison.Ordinal);
    }

    /// <summary>An operand with parentheses when it binds less tightly than the operator around it.</summary>
    internal static string Operand(FxValue value, int precedence, bool right)
    {
        if (value.Precedence < precedence || (right == true && value.Precedence == precedence))
        {
            return "(" + value.Text + ")";
        }

        return value.Text;
    }

    private static string Binary(FxValue left, string op, FxValue right, int precedence)
    {
        ArgumentNullException.ThrowIfNull(left);
        ArgumentNullException.ThrowIfNull(right);

        return Operand(left, precedence, false) + op + Operand(right, precedence, true);
    }

    private static FxLogical Compare(FxValue left, string op, FxValue right)
    {
        return new FxLogical(Binary(left, op, right, FxPrecedence.Compare), FxPrecedence.Compare);
    }
}

/// <summary>Excel's operator precedence, tightest first: references, negation, %, ^, * and /, + and -, &amp;, comparisons.</summary>
internal static class FxPrecedence
{
    public const int Atom = 100;

    public const int Negation = 80;

    public const int Percent = 70;

    public const int Power = 60;

    public const int Multiply = 50;

    public const int Add = 40;

    public const int Concatenate = 30;

    public const int Compare = 20;
}
