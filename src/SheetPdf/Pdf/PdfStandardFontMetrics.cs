namespace SheetPdf.Pdf;

/// <summary>
/// Adobe AFM glyph advance widths (in 1/1000 em units) and PDF BaseFont names for Standard 14 Type 1 fonts.
/// </summary>
internal static class PdfStandardFontMetrics
{
    // Printable ASCII 0x20 (' ') through 0x7E ('~') — 95 entries from Adobe Helvetica AFM.
    private static readonly short[] HelveticaWidths =
    [
        278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278, // ' ' .. '/'
        556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556, // '0' .. '?'
        1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, // '@' .. 'O'
        667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556, // 'P' .. '_'
        333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, // '`' .. 'o'
        556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584       // 'p' .. '~'
    ];

    // Printable ASCII 0x20 (' ') through 0x7E ('~') — 95 entries from Adobe Helvetica-Bold AFM.
    private static readonly short[] HelveticaBoldWidths =
    [
        278, 333, 474, 556, 556, 889, 722, 238, 333, 333, 389, 584, 278, 333, 278, 278, // ' ' .. '/'
        556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 333, 333, 584, 584, 584, 611, // '0' .. '?'
        975, 722, 722, 722, 722, 667, 611, 778, 722, 278, 556, 722, 611, 833, 722, 778, // '@' .. 'O'
        667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 333, 278, 333, 584, 556, // 'P' .. '_'
        333, 556, 611, 556, 611, 556, 333, 611, 611, 278, 278, 556, 278, 889, 611, 611, // '`' .. 'o'
        611, 611, 389, 556, 333, 611, 556, 778, 556, 556, 500, 389, 280, 389, 584       // 'p' .. '~'
    ];

    // Printable ASCII 0x20 (' ') through 0x7E ('~') — 95 entries from Adobe Times-Roman AFM.
    private static readonly short[] TimesRomanWidths =
    [
        250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278, // ' ' .. '/'
        500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444, // '0' .. '?'
        921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722, // '@' .. 'O'
        556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500, // 'P' .. '_'
        333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500, // '`' .. 'o'
        500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541       // 'p' .. '~'
    ];

    // Printable ASCII 0x20 (' ') through 0x7E ('~') — 95 entries from Adobe Times-Bold AFM.
    private static readonly short[] TimesBoldWidths =
    [
        250, 333, 555, 500, 500, 1000, 833, 278, 333, 333, 500, 570, 250, 333, 250, 278, // ' ' .. '/'
        500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 333, 333, 570, 570, 570, 500,  // '0' .. '?'
        930, 722, 667, 722, 722, 667, 611, 778, 778, 389, 500, 778, 667, 944, 722, 778,  // '@' .. 'O'
        611, 778, 722, 556, 667, 722, 722, 1000, 722, 722, 667, 333, 278, 333, 581, 500, // 'P' .. '_'
        333, 500, 556, 444, 556, 444, 333, 500, 556, 278, 333, 556, 278, 833, 556, 500,  // '`' .. 'o'
        556, 556, 444, 389, 333, 556, 500, 722, 500, 500, 444, 394, 220, 394, 520        // 'p' .. '~'
    ];

    public static string GetBaseFontName(PdfStandardFont font) => font switch
    {
        PdfStandardFont.Helvetica => "Helvetica",
        PdfStandardFont.HelveticaBold => "Helvetica-Bold",
        PdfStandardFont.HelveticaOblique => "Helvetica-Oblique",
        PdfStandardFont.HelveticaBoldOblique => "Helvetica-BoldOblique",
        PdfStandardFont.Courier => "Courier",
        PdfStandardFont.CourierBold => "Courier-Bold",
        PdfStandardFont.TimesRoman => "Times-Roman",
        PdfStandardFont.TimesBold => "Times-Bold",
        _ => throw new ArgumentOutOfRangeException(nameof(font), font, "Unsupported standard PDF font.")
    };

    public static string GetResourceName(PdfStandardFont font) => font switch
    {
        PdfStandardFont.Helvetica => "F1",
        PdfStandardFont.HelveticaBold => "F2",
        PdfStandardFont.HelveticaOblique => "F3",
        PdfStandardFont.HelveticaBoldOblique => "F4",
        PdfStandardFont.Courier => "F5",
        PdfStandardFont.CourierBold => "F6",
        PdfStandardFont.TimesRoman => "F7",
        PdfStandardFont.TimesBold => "F8",
        _ => throw new ArgumentOutOfRangeException(nameof(font), font, "Unsupported standard PDF font.")
    };

    public static double MeasureWidth(string text, double fontSize, PdfStandardFont font)
    {
        if (string.IsNullOrEmpty(text))
        {
            return 0;
        }

        if (font is PdfStandardFont.Courier or PdfStandardFont.CourierBold)
        {
            int visibleChars = 0;
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
                {
                    i++;
                    visibleChars++;
                    continue;
                }

                if (ch is '\r' or '\n' or '\t')
                {
                    visibleChars++;
                    continue;
                }

                if (ch < 0x20 || ch == 0x7F)
                {
                    continue;
                }

                visibleChars++;
            }

            return visibleChars * 0.6 * fontSize;
        }

        short[] table = font switch
        {
            PdfStandardFont.Helvetica or PdfStandardFont.HelveticaOblique => HelveticaWidths,
            PdfStandardFont.HelveticaBold or PdfStandardFont.HelveticaBoldOblique => HelveticaBoldWidths,
            PdfStandardFont.TimesRoman => TimesRomanWidths,
            PdfStandardFont.TimesBold => TimesBoldWidths,
            _ => HelveticaWidths
        };

        int totalUnits = 0;
        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];

            if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n')
            {
                i++;
                totalUnits += table[0]; // space width
                continue;
            }

            if (ch is '\r' or '\n' or '\t' or '\u00A0')
            {
                totalUnits += table[0]; // space width
                continue;
            }

            if (ch < 0x20 || ch == 0x7F)
            {
                continue;
            }

            if (ch >= 0x20 && ch <= 0x7E)
            {
                totalUnits += table[ch - 0x20];
            }
            else
            {
                totalUnits += MeasureWinAnsiExtendedWidth(ch, font);
            }
        }

        return totalUnits * fontSize / 1000.0;
    }

    private static int MeasureWinAnsiExtendedWidth(char ch, PdfStandardFont font)
    {
        bool isSerif = font is PdfStandardFont.TimesRoman or PdfStandardFont.TimesBold;

        return ch switch
        {
            '\u2014' => 1000,                  // Em dash —
            '\u2013' => isSerif ? 500 : 556,   // En dash –
            '\u2026' => 1000,                  // Ellipsis …
            '\u20AC' => isSerif ? 500 : 556,   // Euro €
            '\u2022' => 350,                   // Bullet •
            '\u2018' or '\u2019' => isSerif ? 333 : 222, // Curly single quotes
            '\u201C' or '\u201D' => isSerif ? 444 : 333, // Curly double quotes
            '\u00A9' or '\u00AE' => isSerif ? 760 : 737, // © ®
            '\u00B0' => 400,                   // Degree °
            '\u00B1' => 549,                   // Plus-minus ±
            _ => isSerif ? 500 : 556
        };
    }
}
