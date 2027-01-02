using System.Globalization;

namespace SheetPdf.Bridge;

internal enum FormulaValueKind
{
    Empty = 0,
    Number = 1,
    Text = 2,
    Boolean = 3
}

/// <summary>
/// Typed result of an Excel formula expression (<see cref="FormulaValueKind.Empty"/>,
/// <see cref="FormulaValueKind.Number"/>, <see cref="FormulaValueKind.Text"/>, or
/// <see cref="FormulaValueKind.Boolean"/>), encapsulating Excel's scalar coercion rules.
/// </summary>
internal readonly struct FormulaValue
{
    private readonly string? _textValue;

    private FormulaValue(FormulaValueKind kind, double numberValue, string? textValue, bool boolValue)
    {
        Kind = kind;
        NumberValue = numberValue;
        _textValue = textValue;
        BoolValue = boolValue;
    }

    public FormulaValueKind Kind { get; }
    public double NumberValue { get; }
    public string TextValue => _textValue ?? string.Empty;
    public bool BoolValue { get; }

    public static FormulaValue Empty => default;

    public static FormulaValue FromNumber(double value) =>
        new(FormulaValueKind.Number, value, null, false);

    public static FormulaValue FromText(string? value) =>
        new(FormulaValueKind.Text, 0.0, value ?? string.Empty, false);

    public static FormulaValue FromBoolean(bool value) =>
        new(FormulaValueKind.Boolean, 0.0, null, value);

    /// <summary>
    /// Coerces a scalar value to a finite number following Excel arithmetic rules:
    /// blank cells evaluate to <c>0</c>, booleans map to <c>1</c>/<c>0</c>, and numeric text is parsed with invariant culture.
    /// </summary>
    public bool TryGetNumber(out double number)
    {
        switch (Kind)
        {
            case FormulaValueKind.Number:
                if (double.IsFinite(NumberValue))
                {
                    number = NumberValue;
                    return true;
                }

                number = 0.0;
                return false;

            case FormulaValueKind.Boolean:
                number = BoolValue ? 1.0 : 0.0;
                return true;

            case FormulaValueKind.Empty:
                number = 0.0;
                return true;

            case FormulaValueKind.Text:
                if (double.TryParse(TextValue.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed) &&
                    double.IsFinite(parsed))
                {
                    number = parsed;
                    return true;
                }

                number = 0.0;
                return false;

            default:
                number = 0.0;
                return false;
        }
    }

    /// <summary>
    /// Coerces a scalar value to a boolean condition following Excel <c>IF</c> rules:
    /// numbers treat non-zero as <see langword="true"/>, blank cells are <see langword="false"/>, and text is rejected.
    /// </summary>
    public bool TryGetBool(out bool flag)
    {
        switch (Kind)
        {
            case FormulaValueKind.Boolean:
                flag = BoolValue;
                return true;

            case FormulaValueKind.Number:
                if (!double.IsFinite(NumberValue))
                {
                    flag = false;
                    return false;
                }

                flag = Math.Abs(NumberValue) > 1e-15;
                return true;

            case FormulaValueKind.Empty:
                flag = false;
                return true;

            default:
                // Excel does not coerce arbitrary text (even "TRUE") inside IF() conditions.
                flag = false;
                return false;
        }
    }

    /// <summary>
    /// Converts the value to its plain Excel display text using <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public string AsText()
    {
        return Kind switch
        {
            FormulaValueKind.Text => TextValue,
            FormulaValueKind.Boolean => BoolValue ? "TRUE" : "FALSE",
            FormulaValueKind.Number => double.IsFinite(NumberValue)
                ? NumberValue.ToString("G15", CultureInfo.InvariantCulture)
                : string.Empty,
            _ => string.Empty
        };
    }
}
