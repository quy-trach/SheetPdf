using System.Text;

namespace SheetPdf;

/// <summary>
/// A contiguous text segment resolved to a single <see cref="PdfFont"/> after fallback chain evaluation.
/// </summary>
internal readonly record struct PdfTextRun(PdfFont Font, string Text);

/// <summary>
/// Thread-safe TrueType font registry and multilingual fallback resolver for cross-platform PDF rendering
/// (Windows, Linux, macOS, and minimal Docker containers).
/// </summary>
public sealed class FontRegistry
{
#if NET9_0_OR_GREATER
    private readonly Lock _sync = new();
#else
    private readonly object _sync = new();
#endif
    private readonly List<PdfFont> _fonts = [];
    private readonly List<string> _fallbackOrder = [];
    private readonly Dictionary<string, List<PdfFont>> _byFamily = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Gets a snapshot of all TrueType fonts currently registered.
    /// </summary>
    public IReadOnlyList<PdfFont> RegisteredFonts
    {
        get
        {
            lock (_sync)
            {
                return _fonts.ToArray();
            }
        }
    }

    /// <summary>
    /// Registers an already-loaded <see cref="PdfFont"/> under its family name (and optional alias).
    /// </summary>
    public FontRegistry AddFont(PdfFont font, string? familyAlias = null)
    {
        ArgumentNullException.ThrowIfNull(font);

        lock (_sync)
        {
            RegisterCore(font, familyAlias);
        }

        return this;
    }

    /// <summary>
    /// Loads and registers all TrueType faces from a <c>.ttf</c> or <c>.ttc</c> file on disk.
    /// </summary>
    public FontRegistry AddFont(string filePath, string? familyAlias = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        IReadOnlyList<PdfFont> faces = PdfFont.LoadCollection(filePath);

        lock (_sync)
        {
            foreach (PdfFont face in faces)
            {
                RegisterCore(face, familyAlias);
            }
        }

        return this;
    }

    /// <summary>
    /// Loads and registers all TrueType faces from a readable <c>.ttf</c> or <c>.ttc</c> stream.
    /// </summary>
    public FontRegistry AddFont(Stream stream, string? familyAlias = null)
    {
        ArgumentNullException.ThrowIfNull(stream);
        IReadOnlyList<PdfFont> faces = PdfFont.LoadCollection(stream);

        lock (_sync)
        {
            foreach (PdfFont face in faces)
            {
                RegisterCore(face, familyAlias);
            }
        }

        return this;
    }

    /// <summary>
    /// Loads and registers all TrueType faces from an in-memory <c>.ttf</c> or <c>.ttc</c> byte array.
    /// </summary>
    public FontRegistry AddFont(byte[] fontData, string? familyAlias = null)
    {
        ArgumentNullException.ThrowIfNull(fontData);
        IReadOnlyList<PdfFont> faces = PdfFont.LoadCollection(fontData);

        lock (_sync)
        {
            foreach (PdfFont face in faces)
            {
                RegisterCore(face, familyAlias);
            }
        }

        return this;
    }

    /// <summary>
    /// Scans <paramref name="directoryPath"/> for <c>.ttf</c> and <c>.ttc</c> files and registers all valid TrueType faces.
    /// Non-TrueType or unreadable files are skipped gracefully.
    /// </summary>
    public FontRegistry AddDirectory(string directoryPath, bool recursive = false)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(directoryPath);
        if (!Directory.Exists(directoryPath))
        {
            throw new DirectoryNotFoundException($"Font directory not found: '{directoryPath}'.");
        }

        SearchOption option = recursive ? SearchOption.AllDirectories : SearchOption.TopDirectoryOnly;
        foreach (string file in Directory.EnumerateFiles(directoryPath, "*.*", option))
        {
            string ext = Path.GetExtension(file);
            if (!ext.Equals(".ttf", StringComparison.OrdinalIgnoreCase)
                && !ext.Equals(".ttc", StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            try
            {
                AddFont(file);
            }
            catch (NotSupportedException)
            {
                // Skip OpenType CFF ('OTTO') files stored with .ttf extension.
            }
            catch (InvalidDataException)
            {
                // Skip corrupt or non-TrueType files during directory scanning.
            }
        }

        return this;
    }

    /// <summary>
    /// Registers common enterprise TrueType fonts installed on the current operating system
    /// (Windows, Linux, or macOS) without scanning unrelated decorative fonts.
    /// Missing system files are ignored cleanly, making this safe in minimal Docker containers.
    /// </summary>
    public FontRegistry UseSystemFonts()
    {
        string[] candidates =
        [
            // Windows core Latin / Vietnamese & Office fonts
            @"C:\Windows\Fonts\arial.ttf",
            @"C:\Windows\Fonts\arialbd.ttf",
            @"C:\Windows\Fonts\ariali.ttf",
            @"C:\Windows\Fonts\arialbi.ttf",
            @"C:\Windows\Fonts\calibri.ttf",
            @"C:\Windows\Fonts\calibrib.ttf",
            @"C:\Windows\Fonts\calibrii.ttf",
            @"C:\Windows\Fonts\calibriz.ttf",
            @"C:\Windows\Fonts\times.ttf",
            @"C:\Windows\Fonts\timesbd.ttf",
            @"C:\Windows\Fonts\timesi.ttf",
            @"C:\Windows\Fonts\timesbi.ttf",
            @"C:\Windows\Fonts\tahoma.ttf",
            @"C:\Windows\Fonts\tahomabd.ttf",
            @"C:\Windows\Fonts\segoeui.ttf",
            @"C:\Windows\Fonts\segoeuib.ttf",
            // Windows CJK collections (Traditional & Simplified Chinese)
            @"C:\Windows\Fonts\msjh.ttc",
            @"C:\Windows\Fonts\msjhbd.ttc",
            @"C:\Windows\Fonts\simsun.ttc",
            // Linux common TrueType fonts
            "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Italic.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-BoldItalic.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Oblique.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-BoldOblique.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf",
            "/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            // macOS common TrueType fonts
            "/System/Library/Fonts/Supplemental/Arial.ttf",
            "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
            "/System/Library/Fonts/Supplemental/Times New Roman.ttf"
        ];

        foreach (string path in candidates)
        {
            if (!File.Exists(path))
            {
                continue;
            }

            try
            {
                AddFont(path);
            }
            catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or IOException or UnauthorizedAccessException)
            {
                // Ignore inaccessible or incompatible system font files.
            }
        }

        return this;
    }

    /// <summary>
    /// Configures the ordered list of font family names consulted when a glyph is missing from the primary font
    /// (for example, <c>SetFallbackOrder("Arial", "Microsoft JhengHei")</c>).
    /// </summary>
    public FontRegistry SetFallbackOrder(params string[] familyNames)
        => SetFallbackOrder((IEnumerable<string>)familyNames);

    /// <summary>
    /// Configures the ordered list of font family names consulted when a glyph is missing from the primary font.
    /// </summary>
    public FontRegistry SetFallbackOrder(IEnumerable<string> familyNames)
    {
        ArgumentNullException.ThrowIfNull(familyNames);

        lock (_sync)
        {
            _fallbackOrder.Clear();
            foreach (string name in familyNames)
            {
                if (!string.IsNullOrWhiteSpace(name))
                {
                    _fallbackOrder.Add(name.Trim());
                }
            }
        }

        return this;
    }

    /// <summary>
    /// Looks up the best-matching registered <see cref="PdfFont"/> for <paramref name="familyName"/> and style.
    /// Returns <see langword="null"/> if the family is not registered.
    /// </summary>
    public PdfFont? GetFont(string familyName, bool bold = false, bool italic = false)
    {
        if (string.IsNullOrWhiteSpace(familyName))
        {
            return null;
        }

        lock (_sync)
        {
            return FindBestInFamilyLocked(familyName.Trim(), bold, italic);
        }
    }

    /// <summary>
    /// Resolves an ordered, deduplicated fallback font chain starting with <paramref name="primaryFamily"/>
    /// (when provided and registered), followed by the configured fallback order in matching bold/italic style.
    /// </summary>
    public IReadOnlyList<PdfFont> ResolveChain(string? primaryFamily = null, bool bold = false, bool italic = false)
    {
        lock (_sync)
        {
            if (_fonts.Count == 0)
            {
                throw new InvalidOperationException(
                    "FontRegistry contains no registered fonts. Call AddFont(...), AddDirectory(...), or UseSystemFonts() first.");
            }

            var chain = new List<PdfFont>();
            var seen = new HashSet<PdfFont>(ReferenceEqualityComparer.Instance);

            if (!string.IsNullOrWhiteSpace(primaryFamily))
            {
                PdfFont? primary = FindBestInFamilyLocked(primaryFamily.Trim(), bold, italic);
                if (primary is not null && seen.Add(primary))
                {
                    chain.Add(primary);
                }
            }

            if (_fallbackOrder.Count > 0)
            {
                foreach (string fallbackFamily in _fallbackOrder)
                {
                    PdfFont? candidate = FindBestInFamilyLocked(fallbackFamily, bold, italic);
                    if (candidate is not null && seen.Add(candidate))
                    {
                        chain.Add(candidate);
                    }
                }
            }
            else
            {
                // When no explicit fallback order is configured, fall back across all other registered families
                // in registration order (matching bold/italic style).
                foreach (string fam in _byFamily.Keys)
                {
                    PdfFont? candidate = FindBestInFamilyLocked(fam, bold, italic);
                    if (candidate is not null && seen.Add(candidate))
                    {
                        chain.Add(candidate);
                    }
                }
            }

            if (chain.Count == 0)
            {
                foreach (string fam in _byFamily.Keys)
                {
                    PdfFont? candidate = FindBestInFamilyLocked(fam, bold, italic);
                    if (candidate is not null && seen.Add(candidate))
                    {
                        chain.Add(candidate);
                    }
                }
            }

            return chain;
        }
    }

    /// <summary>
    /// Measures the exact combined advance width of <paramref name="text"/> after Unicode NFC normalization
    /// and per-glyph font fallback resolution.
    /// </summary>
    public double MeasureTextWidth(
        string text,
        double fontSize,
        string? primaryFamily = null,
        bool bold = false,
        bool italic = false)
    {
        IReadOnlyList<PdfFont> chain = ResolveChain(primaryFamily, bold, italic);
        return MeasureTextWidth(text, fontSize, chain);
    }

    /// <summary>
    /// Measures the exact combined advance width of <paramref name="text"/> across an explicit fallback <paramref name="fontChain"/>.
    /// </summary>
    public static double MeasureTextWidth(string text, double fontSize, IReadOnlyList<PdfFont> fontChain)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(fontChain);
        if (fontChain.Count == 0)
        {
            throw new ArgumentException("Font fallback chain must contain at least one font.", nameof(fontChain));
        }

        if (!double.IsFinite(fontSize) || fontSize <= 0)
        {
            throw new ArgumentOutOfRangeException(nameof(fontSize), fontSize, "Font size must be finite and greater than zero.");
        }

        if (text.Length == 0)
        {
            return 0;
        }

        if (fontChain.Count == 1)
        {
            return fontChain[0].MeasureTextWidth(text, fontSize);
        }

        string normalized = PdfFont.NormalizeSingleLineText(text);
        if (normalized.Length == 0)
        {
            return 0;
        }

        PdfFont primary = fontChain[0];
        double total = 0;
        foreach (Rune rune in normalized.EnumerateRunes())
        {
            PdfFont chosen = primary;
            ushort gid = 0;
            for (int i = 0; i < fontChain.Count; i++)
            {
                ushort candidateGid = fontChain[i].GetGlyphId(rune.Value);
                if (candidateGid != 0)
                {
                    chosen = fontChain[i];
                    gid = candidateGid;
                    break;
                }
            }

            total += chosen.Data.AdvanceWidths[gid] * fontSize / chosen.Data.UnitsPerEm;
        }

        return total;
    }

    /// <summary>
    /// Normalizes <paramref name="text"/> (Unicode NFC + single-line control sanitization) and splits it into
    /// contiguous <see cref="PdfTextRun"/> segments where each character is assigned to the first font in
    /// <paramref name="fontChain"/> that contains a glyph for it.
    /// </summary>
    internal static List<PdfTextRun> SegmentText(string text, IReadOnlyList<PdfFont> fontChain)
    {
        var runs = new List<PdfTextRun>();
        if (text.Length == 0 || fontChain.Count == 0)
        {
            return runs;
        }

        string normalized = PdfFont.NormalizeSingleLineText(text);
        if (normalized.Length == 0)
        {
            return runs;
        }

        if (fontChain.Count == 1)
        {
            runs.Add(new PdfTextRun(fontChain[0], normalized));
            return runs;
        }

        PdfFont primary = fontChain[0];
        PdfFont? currentFont = null;
        var currentBuffer = new StringBuilder(normalized.Length);

        foreach (Rune rune in normalized.EnumerateRunes())
        {
            PdfFont chosen = primary;
            for (int i = 0; i < fontChain.Count; i++)
            {
                if (fontChain[i].HasGlyph(rune.Value))
                {
                    chosen = fontChain[i];
                    break;
                }
            }

            if (currentFont is null)
            {
                currentFont = chosen;
            }
            else if (!ReferenceEquals(currentFont, chosen))
            {
                runs.Add(new PdfTextRun(currentFont, currentBuffer.ToString()));
                currentBuffer.Clear();
                currentFont = chosen;
            }

            currentBuffer.Append(rune);
        }

        if (currentFont is not null && currentBuffer.Length > 0)
        {
            runs.Add(new PdfTextRun(currentFont, currentBuffer.ToString()));
        }

        return runs;
    }

    private void RegisterCore(PdfFont font, string? familyAlias)
    {
        // Reuse an already-registered identical face (prevents duplicate PDF font embedding when
        // callers combine AddFont(...) with UseSystemFonts() or AddDirectory(...)).
        PdfFont effective = _fonts.FirstOrDefault(existing =>
            ReferenceEquals(existing, font)
            || (existing.PostScriptName.Equals(font.PostScriptName, StringComparison.Ordinal)
                && existing.GlyphCount == font.GlyphCount
                && existing.FaceIndex == font.FaceIndex
                && existing.FamilyName.Equals(font.FamilyName, StringComparison.Ordinal)))
            ?? font;

        if (ReferenceEquals(effective, font))
        {
            _fonts.Add(effective);
        }

        AddFamilyKeyLocked(effective.FamilyName, effective);

        if (!string.IsNullOrWhiteSpace(effective.FullName)
            && !effective.FullName.Equals(effective.FamilyName, StringComparison.OrdinalIgnoreCase))
        {
            AddFamilyKeyLocked(effective.FullName, effective);
        }

        if (!string.IsNullOrWhiteSpace(familyAlias))
        {
            AddFamilyKeyLocked(familyAlias.Trim(), effective);
        }
    }

    private void AddFamilyKeyLocked(string key, PdfFont font)
    {
        if (!_byFamily.TryGetValue(key, out List<PdfFont>? list))
        {
            list = [];
            _byFamily[key] = list;
        }

        if (!list.Contains(font))
        {
            list.Add(font);
        }
    }

    private PdfFont? FindBestInFamilyLocked(string familyName, bool bold, bool italic)
    {
        if (!_byFamily.TryGetValue(familyName, out List<PdfFont>? candidates) || candidates.Count == 0)
        {
            return null;
        }

        PdfFont best = candidates[0];
        int bestScore = int.MinValue;

        foreach (PdfFont candidate in candidates)
        {
            int score = 0;
            if (candidate.IsBold == bold)
            {
                score += 100;
            }

            if (candidate.IsItalic == italic)
            {
                score += 50;
            }

            // Prefer standard Regular / Bold / Italic faces over Light, Condensed, Narrow, or UI variants.
            if (!bold && !italic && candidate.SubfamilyName.Equals("Regular", StringComparison.OrdinalIgnoreCase))
            {
                score += 20;
            }
            else if (bold && !italic && candidate.SubfamilyName.Equals("Bold", StringComparison.OrdinalIgnoreCase))
            {
                score += 20;
            }
            else if (!bold && italic && (candidate.SubfamilyName.Equals("Italic", StringComparison.OrdinalIgnoreCase)
                || candidate.SubfamilyName.Equals("Oblique", StringComparison.OrdinalIgnoreCase)))
            {
                score += 20;
            }

            if (candidate.FullName.Contains("UI", StringComparison.OrdinalIgnoreCase)
                && !familyName.Contains("UI", StringComparison.OrdinalIgnoreCase))
            {
                score -= 10;
            }

            if (score > bestScore)
            {
                bestScore = score;
                best = candidate;
            }
        }

        return best;
    }
}
