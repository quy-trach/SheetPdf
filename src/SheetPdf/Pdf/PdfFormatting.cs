using System.Globalization;
using System.Text;

namespace SheetPdf.Pdf;

/// <summary>
/// Culture-invariant ISO 32000 formatting helpers for numbers, colors, dates, and PDF string encodings.
/// </summary>
internal static class PdfFormatting
{
    private const string HexDigits = "0123456789ABCDEF";
    private static readonly string[] ColorComponents = BuildColorComponentTable();

    private static string[] BuildColorComponentTable()
    {
        string[] table = new string[256];
        table[0] = "0";
        table[255] = "1";
        for (int i = 1; i < 255; i++)
        {
            table[i] = (i / 255.0).ToString("0.####", CultureInfo.InvariantCulture);
        }

        return table;
    }

    /// <summary>
    /// Formats a real number using invariant decimal notation suitable for PDF content streams and dictionaries.
    /// Eliminates trailing zeroes and negative zero.
    /// </summary>
    public static string FormatNumber(double value)
    {
        if (!double.IsFinite(value))
        {
            throw new ArgumentOutOfRangeException(nameof(value), value, "PDF numeric values must be finite.");
        }

        if (Math.Abs(value) < 0.00005)
        {
            return "0";
        }

        string formatted = value.ToString("0.####", CultureInfo.InvariantCulture);
        return formatted == "-0" ? "0" : formatted;
    }

    /// <summary>
    /// Appends a PDF-formatted real number directly to <paramref name="sb"/> without intermediate string allocations.
    /// </summary>
    public static void AppendNumber(StringBuilder sb, double value)
    {
        if (!double.IsFinite(value))
        {
            throw new ArgumentOutOfRangeException(nameof(value), value, "PDF numeric values must be finite.");
        }

        if (Math.Abs(value) < 0.00005)
        {
            sb.Append('0');
            return;
        }

        Span<char> buffer = stackalloc char[32];
        if (value.TryFormat(buffer, out int written, "0.####", CultureInfo.InvariantCulture))
        {
            if (written == 2 && buffer[0] == '-' && buffer[1] == '0')
            {
                sb.Append('0');
            }
            else
            {
                sb.Append(buffer[..written]);
            }

            return;
        }

        sb.Append(FormatNumber(value));
    }

    /// <summary>
    /// Appends a 16-bit glyph ID as 4 uppercase hexadecimal characters directly to <paramref name="sb"/>.
    /// </summary>
    public static void AppendHex4(StringBuilder sb, ushort value)
    {
        sb.Append(HexDigits[(value >> 12) & 0xF]);
        sb.Append(HexDigits[(value >> 8) & 0xF]);
        sb.Append(HexDigits[(value >> 4) & 0xF]);
        sb.Append(HexDigits[value & 0xF]);
    }

    /// <summary>
    /// Formats an 8-bit color channel (0..255) as a normalized PDF real number in [0, 1].
    /// </summary>
    public static string FormatColorComponent(byte channel) => ColorComponents[channel];

    /// <summary>
    /// Formats an RGB color as three space-separated PDF real components (<c>r g b</c>).
    /// </summary>
    public static string FormatRgb(PdfColor color)
        => string.Create(
            CultureInfo.InvariantCulture,
            $"{ColorComponents[color.R]} {ColorComponents[color.G]} {ColorComponents[color.B]}");

    /// <summary>
    /// Appends an RGB color (<c>r g b</c>) directly to <paramref name="sb"/> without allocating a formatted string.
    /// </summary>
    public static void AppendRgb(StringBuilder sb, PdfColor color)
    {
        sb.Append(ColorComponents[color.R]);
        sb.Append(' ');
        sb.Append(ColorComponents[color.G]);
        sb.Append(' ');
        sb.Append(ColorComponents[color.B]);
    }

    /// <summary>
    /// Encodes a string as an ISO 32000 literal string (<c>(...)</c>) using WinAnsi single-byte mapping
    /// suitable for Standard 14 Type 1 fonts. Unsupported characters fall back to <c>'?'</c>.
    /// </summary>
    public static string FormatWinAnsiLiteralString(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        var sb = new StringBuilder(text.Length + 2);
        sb.Append('(');

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];

            // Collapse CRLF into a single space for single-line PDF text operators.
            if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
            {
                i++;
                sb.Append(' ');
                continue;
            }

            if (ch is '\r' or '\n' or '\t')
            {
                sb.Append(' ');
                continue;
            }

            // Skip undefined ASCII C0/DEL control codes that have no glyphs in WinAnsiEncoding.
            if (ch < 0x20 || ch == 0x7F)
            {
                continue;
            }

            byte b = MapCharToWinAnsiByte(ch);
            AppendEscapedPdfByte(sb, b);
        }

        sb.Append(')');
        return sb.ToString();
    }

    /// <summary>
    /// Encodes a Unicode string as an ISO 32000 UTF-16BE hexadecimal string with BOM (<c>&lt;FEFF...&gt;</c>)
    /// for document metadata (<c>/Info</c>) or outline titles, or as a simple literal string when pure ASCII.
    /// </summary>
    public static string FormatTextString(string text)
    {
        ArgumentNullException.ThrowIfNull(text);

        bool pureAscii = true;
        foreach (char ch in text)
        {
            if (ch < 0x20 || ch > 0x7E)
            {
                pureAscii = false;
                break;
            }
        }

        if (pureAscii)
        {
            var sb = new StringBuilder(text.Length + 2);
            sb.Append('(');
            foreach (char ch in text)
            {
                AppendEscapedPdfByte(sb, (byte)ch);
            }

            sb.Append(')');
            return sb.ToString();
        }

        byte[] utf16Be = Encoding.BigEndianUnicode.GetBytes(text);
        var hex = new StringBuilder(utf16Be.Length * 2 + 6);
        hex.Append("<FEFF");
        foreach (byte b in utf16Be)
        {
            hex.Append(b.ToString("X2", CultureInfo.InvariantCulture));
        }

        hex.Append('>');
        return hex.ToString();
    }

    /// <summary>
    /// Formats a <see cref="DateTimeOffset"/> as an ISO 32000 §7.9.4 PDF date literal string.
    /// </summary>
    public static string FormatPdfDate(DateTimeOffset date)
    {
        string core = date.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture);
        TimeSpan offset = date.Offset;

        if (offset == TimeSpan.Zero)
        {
            return string.Create(CultureInfo.InvariantCulture, $"(D:{core}Z)");
        }

        char sign = offset < TimeSpan.Zero ? '-' : '+';
        TimeSpan abs = offset.Duration();
        return string.Create(
            CultureInfo.InvariantCulture,
            $"(D:{core}{sign}{abs.Hours:D2}'{abs.Minutes:D2}')");
    }

    private static void AppendEscapedPdfByte(StringBuilder sb, byte b)
    {
        switch (b)
        {
            case (byte)'\\':
                sb.Append(@"\\");
                break;
            case (byte)'(':
                sb.Append(@"\(");
                break;
            case (byte)')':
                sb.Append(@"\)");
                break;
            case (byte)'\r':
                sb.Append(@"\r");
                break;
            case (byte)'\n':
                sb.Append(@"\n");
                break;
            case (byte)'\t':
                sb.Append(@"\t");
                break;
            default:
                if (b < 0x20 || b > 0x7E)
                {
                    sb.Append('\\');
                    sb.Append(Convert.ToString(b, 8).PadLeft(3, '0'));
                }
                else
                {
                    sb.Append((char)b);
                }

                break;
        }
    }

    /// <summary>
    /// Maps a Unicode BMP character to Windows-1252 (PDF WinAnsiEncoding) byte without relying on code page providers.
    /// </summary>
    private static byte MapCharToWinAnsiByte(char ch)
    {
        if (ch <= 0x7F)
        {
            return (byte)ch;
        }

        if (ch >= 0xA0 && ch <= 0xFF)
        {
            return (byte)ch;
        }

        return ch switch
        {
            '\u20AC' => 0x80, // Euro sign
            '\u201A' => 0x82,
            '\u0192' => 0x83,
            '\u201E' => 0x84,
            '\u2026' => 0x85, // Horizontal ellipsis
            '\u2020' => 0x86,
            '\u2021' => 0x87,
            '\u02C6' => 0x88,
            '\u2030' => 0x89,
            '\u0160' => 0x8A,
            '\u2039' => 0x8B,
            '\u0152' => 0x8C,
            '\u017D' => 0x8E,
            '\u2018' => 0x91, // Left single quote
            '\u2019' => 0x92, // Right single quote
            '\u201C' => 0x93, // Left double quote
            '\u201D' => 0x94, // Right double quote
            '\u2022' => 0x95, // Bullet
            '\u2013' => 0x96, // En dash
            '\u2014' => 0x97, // Em dash
            '\u02DC' => 0x98,
            '\u2122' => 0x99, // Trademark
            '\u0161' => 0x9A,
            '\u203A' => 0x9B,
            '\u0153' => 0x9C,
            '\u017E' => 0x9E,
            '\u0178' => 0x9F,
            _ => (byte)'?'
        };
    }
}
