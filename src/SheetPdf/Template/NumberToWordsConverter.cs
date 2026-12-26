using System.Globalization;
using System.Text;

namespace SheetPdf.Template;

/// <summary>
/// Converts numeric amounts into standard Vietnamese and English financial wording.
/// </summary>
internal static class NumberToWordsConverter
{
    private static readonly string[] ViDigits =
    [
        "không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín"
    ];

    private static readonly string[] EnOnes =
    [
        "zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine",
        "ten", "eleven", "twelve", "thirteen", "fourteen", "fifteen", "sixteen",
        "seventeen", "eighteen", "nineteen"
    ];

    private static readonly string[] EnTens =
    [
        "", "", "twenty", "thirty", "forty", "fifty", "sixty", "seventy", "eighty", "ninety"
    ];

    private static readonly string[] EnScales =
    [
        "", "thousand", "million", "billion", "trillion", "quadrillion", "quintillion", "sextillion", "septillion", "octillion"
    ];

    public static string ToVietnamese(decimal number, string? unitArgument)
    {
        // When argument is omitted (null), default to "đồng"; when explicitly empty (""), omit unit suffix.
        string unit = unitArgument is null ? "đồng" : unitArgument.Trim();

        bool isNegative = number < 0m;
        decimal abs = Math.Abs(number);
        decimal intPart = Math.Truncate(abs);
        decimal fracPart = abs - intPart;

        List<string> words = [];
        if (isNegative && abs > 0m)
        {
            words.Add("âm");
        }

        AppendVietnameseIntegerWords(intPart, words);

        string fracDigits = ExtractTrimmedFractionDigits(fracPart);
        if (fracDigits.Length > 0)
        {
            words.Add("phẩy");
            AppendVietnameseFractionWords(fracDigits, words);
        }

        if (!string.IsNullOrEmpty(unit))
        {
            words.Add(unit);
        }

        return CapitalizeFirst(string.Join(' ', words));
    }

    public static string ToEnglish(decimal number, string? unitArgument)
    {
        string unit = unitArgument?.Trim() ?? string.Empty;

        bool isNegative = number < 0m;
        decimal abs = Math.Abs(number);
        decimal intPart = Math.Truncate(abs);
        decimal fracPart = abs - intPart;

        List<string> words = [];
        string fracDigits = ExtractTrimmedFractionDigits(fracPart);
        bool useDollarCentsMode =
            fracDigits.Length > 0 &&
            !string.IsNullOrEmpty(unit) &&
            (string.Equals(unit, "USD", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(unit, "dollars", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(unit, "dollar", StringComparison.OrdinalIgnoreCase));

        if (useDollarCentsMode)
        {
            int cents = (int)Math.Round(fracPart * 100m, MidpointRounding.AwayFromZero);
            if (cents >= 100)
            {
                intPart += 1m;
                cents -= 100;
            }

            if (isNegative && (intPart > 0m || cents > 0))
            {
                words.Add("minus");
            }

            AppendEnglishIntegerWords(intPart, words);
            words.Add(ResolveEnglishUnit(unit, intPart));

            if (cents > 0)
            {
                words.Add("and");
                AppendEnglishBelowThousand(cents, words);
                words.Add(cents == 1 ? "cent" : "cents");
            }

            return CapitalizeFirst(string.Join(' ', words));
        }

        if (isNegative && abs > 0m)
        {
            words.Add("minus");
        }

        AppendEnglishIntegerWords(intPart, words);

        if (fracDigits.Length > 0)
        {
            words.Add("point");
            foreach (char ch in fracDigits)
            {
                words.Add(EnOnes[ch - '0']);
            }
        }

        if (!string.IsNullOrEmpty(unit))
        {
            words.Add(ResolveEnglishUnit(unit, intPart));
        }

        return CapitalizeFirst(string.Join(' ', words));
    }

    private static string ResolveEnglishUnit(string unit, decimal intPart)
    {
        if (string.Equals(unit, "dollars", StringComparison.OrdinalIgnoreCase) && intPart == 1m)
        {
            return "dollar";
        }

        if (string.Equals(unit, "dollar", StringComparison.OrdinalIgnoreCase) && intPart != 1m)
        {
            return "dollars";
        }

        return unit;
    }

    private static void AppendVietnameseIntegerWords(decimal intPart, List<string> words)
    {
        if (intPart == 0m)
        {
            words.Add("không");
            return;
        }

        // Decompose into base-1,000,000,000 ("tỷ") super-groups so numbers >= 1,000 tỷ read naturally ("một nghìn năm trăm tỷ")
        List<int> billionGroups = [];
        decimal rem = intPart;
        while (rem > 0m)
        {
            int group = (int)(rem % 1_000_000_000m);
            billionGroups.Add(group);
            rem = Math.Truncate(rem / 1_000_000_000m);
        }

        bool hasEmittedHigher = false;
        for (int b = billionGroups.Count - 1; b >= 0; b--)
        {
            int superGroup = billionGroups[b];
            if (superGroup == 0)
            {
                // If an intermediate billion super-group is zero after higher billions, attach "tỷ" once at the lowest boundary if needed
                if (b > 0 && hasEmittedHigher)
                {
                    words.Add("tỷ");
                }

                continue;
            }

            int millions = superGroup / 1_000_000;
            int thousands = (superGroup / 1_000) % 1_000;
            int ones = superGroup % 1_000;

            if (millions > 0)
            {
                AppendVietnameseThreeDigits(millions, requireLeadingZeroHundred: hasEmittedHigher, words);
                words.Add("triệu");
                hasEmittedHigher = true;
            }

            if (thousands > 0)
            {
                AppendVietnameseThreeDigits(thousands, requireLeadingZeroHundred: hasEmittedHigher, words);
                words.Add("nghìn");
                hasEmittedHigher = true;
            }

            if (ones > 0)
            {
                AppendVietnameseThreeDigits(ones, requireLeadingZeroHundred: hasEmittedHigher, words);
                hasEmittedHigher = true;
            }

            if (b > 0)
            {
                words.Add("tỷ");
            }
        }
    }

    private static void AppendVietnameseThreeDigits(int value, bool requireLeadingZeroHundred, List<string> words)
    {
        int h = value / 100;
        int t = (value / 10) % 10;
        int u = value % 10;

        bool emittedHundred = false;
        if (h > 0 || requireLeadingZeroHundred)
        {
            words.Add(ViDigits[h]);
            words.Add("trăm");
            emittedHundred = true;
        }

        if (t == 0)
        {
            if (u > 0 && emittedHundred)
            {
                words.Add("linh");
            }
        }
        else if (t == 1)
        {
            words.Add("mười");
        }
        else
        {
            words.Add(ViDigits[t]);
            words.Add("mươi");
        }

        if (u == 0)
        {
            return;
        }

        if (u == 1 && t >= 2)
        {
            words.Add("mốt");
        }
        else if (u == 4 && t >= 2)
        {
            words.Add("tư");
        }
        else if (u == 5 && t >= 1)
        {
            words.Add("lăm");
        }
        else
        {
            words.Add(ViDigits[u]);
        }
    }

    private static void AppendVietnameseFractionWords(string fracDigits, List<string> words)
    {
        // Leading-zero fractions such as ".05" read digit-by-digit ("không năm"); otherwise read as integer up to 3 digits
        if (fracDigits[0] != '0' && fracDigits.Length <= 3 &&
            int.TryParse(fracDigits, NumberStyles.None, CultureInfo.InvariantCulture, out int fracVal))
        {
            AppendVietnameseThreeDigits(fracVal, requireLeadingZeroHundred: false, words);
            return;
        }

        foreach (char ch in fracDigits)
        {
            words.Add(ViDigits[ch - '0']);
        }
    }

    private static void AppendEnglishIntegerWords(decimal intPart, List<string> words)
    {
        if (intPart == 0m)
        {
            words.Add("zero");
            return;
        }

        List<int> groups = [];
        decimal rem = intPart;
        while (rem > 0m)
        {
            groups.Add((int)(rem % 1_000m));
            rem = Math.Truncate(rem / 1_000m);
        }

        for (int i = groups.Count - 1; i >= 0; i--)
        {
            int g = groups[i];
            if (g == 0)
            {
                continue;
            }

            AppendEnglishBelowThousand(g, words);
            if (i > 0 && i < EnScales.Length)
            {
                words.Add(EnScales[i]);
            }
        }
    }

    private static void AppendEnglishBelowThousand(int value, List<string> words)
    {
        int h = value / 100;
        int rem = value % 100;

        if (h > 0)
        {
            words.Add(EnOnes[h]);
            words.Add("hundred");
        }

        if (rem == 0)
        {
            return;
        }

        if (rem < 20)
        {
            words.Add(EnOnes[rem]);
            return;
        }

        int t = rem / 10;
        int u = rem % 10;
        words.Add(u > 0 ? string.Concat(EnTens[t], "-", EnOnes[u]) : EnTens[t]);
    }

    private static string ExtractTrimmedFractionDigits(decimal fracPart)
    {
        if (fracPart <= 0m)
        {
            return string.Empty;
        }

        string text = fracPart.ToString("0.############################", CultureInfo.InvariantCulture);
        int dot = text.IndexOf('.', StringComparison.Ordinal);
        return dot >= 0 && dot + 1 < text.Length ? text[(dot + 1)..] : string.Empty;
    }

    private static string CapitalizeFirst(string input)
    {
        if (string.IsNullOrEmpty(input))
        {
            return string.Empty;
        }

        StringBuilder sb = new(input.Length);
        sb.Append(char.ToUpperInvariant(input[0]));
        if (input.Length > 1)
        {
            sb.Append(input, 1, input.Length - 1);
        }

        return sb.ToString();
    }
}
