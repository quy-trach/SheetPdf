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
