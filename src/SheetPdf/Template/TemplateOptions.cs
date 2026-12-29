using System.Globalization;
using System.IO.Compression;
using SheetPdf.OpenXml;
using SheetPdf.Template;

namespace SheetPdf;

/// <summary>
/// Controls how repeating table template rows behave when the bound collection contains zero items.
/// </summary>
public enum EmptyCollectionBehavior
{
    /// <summary>
    /// Keeps a single blank row with placeholders cleared so aggregate formulas such as <c>=SUM(F10:F10)</c> remain valid.
    /// </summary>
    KeepBlankRow = 0,

    /// <summary>
    /// Removes the template row from the worksheet and rewrites single-row aggregate formulas referencing it to <c>0</c>.
    /// </summary>
    RemoveRow = 1
}

/// <summary>
/// Controls how unresolved template placeholders behave during rendering.
/// </summary>
public enum MissingPropertyBehavior
{
    /// <summary>
    /// Replaces unresolved placeholders with an empty value.
    /// </summary>
    Empty = 0,

    /// <summary>
    /// Leaves the original placeholder token (e.g., <c>{{Unknown}}</c>) unchanged in the cell.
    /// </summary>
    KeepPlaceholder = 1,

    /// <summary>
    /// Throws a <see cref="TemplateBindingException"/> when a placeholder path cannot be resolved.
    /// </summary>
    Throw = 2
}

/// <summary>
/// Defines a custom value formatter invoked via <c>{{Property|name:argument}}</c> inside Excel templates.
/// </summary>
public interface ITemplateFormatter
{
    /// <summary>
    /// Gets the case-insensitive formatter identifier (e.g., <c>date</c>, <c>number</c>, <c>vi_words</c>).
    /// </summary>
    string Name { get; }

    /// <summary>
    /// Formats the resolved value into display text.
    /// </summary>
    /// <param name="value">Resolved data value (may be <see langword="null"/>).</param>
    /// <param name="argument">Optional format argument following the first colon, or <see langword="null"/>.</param>
    /// <param name="culture">Target formatting culture configured on <see cref="TemplateOptions"/>.</param>
    /// <returns>Formatted display text.</returns>
    string Format(object? value, string? argument, CultureInfo culture);
}

/// <summary>
/// Exception thrown when strict template binding fails (for example, an unresolved placeholder under <see cref="MissingPropertyBehavior.Throw"/>
/// or an unknown formatter name).
/// </summary>
public sealed class TemplateBindingException : Exception
{
    /// <summary>
    /// Initializes a new instance of the <see cref="TemplateBindingException"/> class.
    /// </summary>
    public TemplateBindingException()
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="TemplateBindingException"/> class with a specified error message.
    /// </summary>
    /// <param name="message">The message that describes the error.</param>
    public TemplateBindingException(string message)
        : base(message)
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="TemplateBindingException"/> class with a specified error message and inner exception.
    /// </summary>
    /// <param name="message">The message that describes the error.</param>
    /// <param name="innerException">The exception that caused the current exception.</param>
    public TemplateBindingException(string message, Exception innerException)
        : base(message, innerException)
    {
    }
}

/// <summary>
/// Configures how <see cref="SheetTemplate"/> compiles and renders Excel templates.
/// </summary>
public sealed class TemplateOptions
{
    private readonly Dictionary<string, ITemplateFormatter> _formatters = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Initializes a new instance of the <see cref="TemplateOptions"/> class with built-in formatters registered.
    /// </summary>
    public TemplateOptions()
    {
        RegisterFormatter(DateTemplateFormatter.Instance);
        RegisterFormatter(NumberTemplateFormatter.Instance);
        RegisterFormatter(CurrencyTemplateFormatter.Instance);
        RegisterFormatter(VietnameseWordsTemplateFormatter.Instance);
        RegisterFormatter(EnglishWordsTemplateFormatter.Instance);
    }

    /// <summary>
    /// Gets or sets a value indicating whether legacy Aspose Smart Markers (<c>&amp;=Root.Field</c>) are normalized into <c>{{Root.Field}}</c>.
    /// Defaults to <see langword="false"/>.
    /// </summary>
    public bool AllowSmartMarkers { get; set; }

    /// <summary>
    /// Gets or sets the behavior when a repeating collection has zero items.
    /// Defaults to <see cref="EmptyCollectionBehavior.KeepBlankRow"/>.
    /// </summary>
    public EmptyCollectionBehavior EmptyCollectionBehavior { get; set; } = EmptyCollectionBehavior.KeepBlankRow;

    /// <summary>
    /// Gets or sets the behavior when a placeholder property path is missing on the data model.
    /// Defaults to <see cref="MissingPropertyBehavior.Empty"/>.
    /// </summary>
    public MissingPropertyBehavior MissingPropertyBehavior { get; set; } = MissingPropertyBehavior.Empty;

    /// <summary>
    /// Gets or sets an optional whitelist of worksheet names to render. When <see langword="null"/> or empty, all worksheets are processed.
    /// </summary>
    public IReadOnlyList<string>? SheetNames { get; set; }

    /// <summary>
    /// Gets or sets the culture used by text formatters when no explicit culture is supplied.
    /// Defaults to <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public CultureInfo FormatCulture { get; set; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// Gets or sets the maximum decompressed archive size in bytes permitted when loading <c>.xlsx</c> templates.
    /// Defaults to <c>128 MB</c>.
    /// </summary>
    public long MaxDecompressedBytes { get; set; } = XlsxPackage.DefaultMaxDecompressedBytes;

    /// <summary>
    /// Gets or sets the ZIP compression level used when saving <c>.xlsx</c> workbooks.
    /// Defaults to <see cref="CompressionLevel.Fastest"/> for high throughput on large spreadsheets.
    /// </summary>
    public CompressionLevel CompressionLevel { get; set; } = CompressionLevel.Fastest;

    /// <summary>
    /// Registers or replaces a named <see cref="ITemplateFormatter"/>.
    /// </summary>
    /// <param name="formatter">Formatter instance to register.</param>
    /// <returns>This <see cref="TemplateOptions"/> instance for fluent configuration.</returns>
    public TemplateOptions RegisterFormatter(ITemplateFormatter formatter)
    {
        ArgumentNullException.ThrowIfNull(formatter);
        if (string.IsNullOrWhiteSpace(formatter.Name))
        {
            throw new ArgumentException("Formatter name cannot be empty.", nameof(formatter));
        }

        _formatters[formatter.Name.Trim()] = formatter;
        return this;
    }

    internal bool TryGetFormatter(string name, out ITemplateFormatter? formatter) =>
        _formatters.TryGetValue(name, out formatter);

    internal TemplateOptions CloneFrozen()
    {
        TemplateOptions copy = new()
        {
            AllowSmartMarkers = AllowSmartMarkers,
            EmptyCollectionBehavior = EmptyCollectionBehavior,
            MissingPropertyBehavior = MissingPropertyBehavior,
            SheetNames = SheetNames is not null ? SheetNames.ToArray() : null,
            FormatCulture = FormatCulture ?? CultureInfo.InvariantCulture,
            MaxDecompressedBytes = MaxDecompressedBytes,
            CompressionLevel = CompressionLevel
        };

        copy._formatters.Clear();
        foreach (KeyValuePair<string, ITemplateFormatter> kvp in _formatters)
        {
            copy._formatters[kvp.Key] = kvp.Value;
        }

        return copy;
    }
}
