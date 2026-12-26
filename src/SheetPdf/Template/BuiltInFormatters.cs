using System.Globalization;

namespace SheetPdf.Template;

internal sealed class DateTemplateFormatter : ITemplateFormatter
{
    public static readonly DateTemplateFormatter Instance = new();

    public string Name => "date";

    public string Format(object? value, string? argument, CultureInfo culture)
    {
        if (value is null)
        {
            return string.Empty;
        }

        string format = string.IsNullOrEmpty(argument) ? "yyyy-MM-dd" : argument;

        return value switch
        {
            DateTime dt => dt.ToString(format, culture),
            DateTimeOffset dto => dto.ToString(format, culture),
            DateOnly d => d.ToString(format, culture),
            TimeOnly t => t.ToString(format, culture),
            IFormattable f => f.ToString(format, culture),
            _ => Convert.ToString(value, culture) ?? string.Empty
        };
    }
}

internal sealed class NumberTemplateFormatter : ITemplateFormatter
{
    public static readonly NumberTemplateFormatter Instance = new();

    public string Name => "number";

    public string Format(object? value, string? argument, CultureInfo culture)
    {
        if (value is null)
        {
            return string.Empty;
        }

        string format = string.IsNullOrEmpty(argument) ? "#,##0.##" : argument;

        return value switch
        {
            IFormattable f => f.ToString(format, culture),
            _ => Convert.ToString(value, culture) ?? string.Empty
        };
    }
}

internal sealed class CurrencyTemplateFormatter : ITemplateFormatter
{
    private static readonly HashSet<string> KnownCultureNames = BuildKnownCultureSet();

    public static readonly CurrencyTemplateFormatter Instance = new();

    public string Name => "currency";

    public string Format(object? value, string? argument, CultureInfo culture)
    {
        if (value is null)
        {
            return string.Empty;
        }

        if (!TryConvertToDecimal(value, culture, out decimal amount))
        {
            return Convert.ToString(value, culture) ?? string.Empty;
        }

        string defaultPattern = amount == Math.Truncate(amount) ? "#,##0" : "#,##0.00";
        if (string.IsNullOrWhiteSpace(argument))
        {
            return amount.ToString(defaultPattern, culture);
        }

        string arg = argument.Trim();

        // 1. Custom numeric format string (e.g., "#,##0.00" or "N2")
        if (arg.Contains('#', StringComparison.Ordinal) ||
            arg.Contains('0', StringComparison.Ordinal))
        {
            return amount.ToString(arg, culture);
        }

        // 2. Explicit culture code (e.g., "vi-VN", "en-US", "de-DE")
        if (KnownCultureNames.Contains(arg))
        {
            CultureInfo targetCulture = CultureInfo.GetCultureInfo(arg);
            return amount.ToString(defaultPattern, targetCulture);
        }

        // 3. Currency code or symbol suffix/prefix (e.g., "VND", "USD", "$")
        string formatted = amount.ToString(defaultPattern, culture);
        return arg.Length == 1 && !char.IsLetterOrDigit(arg[0])
            ? string.Concat(arg, formatted)
            : string.Concat(formatted, " ", arg);
    }

    internal static bool TryConvertToDecimal(object value, CultureInfo culture, out decimal result)
    {
        switch (value)
        {
            case decimal dec:
                result = dec;
                return true;

            case byte or sbyte or short or ushort or int or uint or long or ulong:
                result = Convert.ToDecimal(value, CultureInfo.InvariantCulture);
                return true;

            case double dbl when !double.IsNaN(dbl) && !double.IsInfinity(dbl):
                result = (decimal)dbl;
                return true;

            case float flt when !float.IsNaN(flt) && !float.IsInfinity(flt):
                result = (decimal)flt;
                return true;

            case string str:
                return decimal.TryParse(str, NumberStyles.Number, culture, out result) ||
                       decimal.TryParse(str, NumberStyles.Number, CultureInfo.InvariantCulture, out result);

            default:
                result = 0m;
                return false;
        }
    }

    private static HashSet<string> BuildKnownCultureSet()
    {
        CultureInfo[] cultures = CultureInfo.GetCultures(CultureTypes.AllCultures);
        HashSet<string> set = new(cultures.Length, StringComparer.OrdinalIgnoreCase);
        foreach (CultureInfo ci in cultures)
        {
            if (!string.IsNullOrEmpty(ci.Name))
            {
                set.Add(ci.Name);
            }
        }

        return set;
    }
}

internal sealed class VietnameseWordsTemplateFormatter : ITemplateFormatter
{
    public static readonly VietnameseWordsTemplateFormatter Instance = new();

    public string Name => "vi_words";

    public string Format(object? value, string? argument, CultureInfo culture)
    {
        if (value is null)
        {
            return string.Empty;
        }

        return CurrencyTemplateFormatter.TryConvertToDecimal(value, culture, out decimal amount)
            ? NumberToWordsConverter.ToVietnamese(amount, argument)
            : Convert.ToString(value, culture) ?? string.Empty;
    }
}

internal sealed class EnglishWordsTemplateFormatter : ITemplateFormatter
{
    public static readonly EnglishWordsTemplateFormatter Instance = new();

    public string Name => "en_words";

    public string Format(object? value, string? argument, CultureInfo culture)
    {
        if (value is null)
        {
            return string.Empty;
        }

        return CurrencyTemplateFormatter.TryConvertToDecimal(value, culture, out decimal amount)
            ? NumberToWordsConverter.ToEnglish(amount, argument)
            : Convert.ToString(value, culture) ?? string.Empty;
    }
}
