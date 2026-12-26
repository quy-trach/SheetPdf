using System.Globalization;
using SheetPdf.OpenXml;

namespace SheetPdf;

/// <summary>
/// Configures worksheet selection, multi-row header offsets, template header validation,
/// and type parsing rules for <see cref="ExcelImporter"/>.
/// </summary>
public sealed class ExcelImportOptions
{
    /// <summary>
    /// Gets or sets the target worksheet name (case-insensitive).
    /// When <see langword="null"/> or empty, <see cref="SheetIndex"/> is used.
    /// </summary>
    public string? SheetName { get; set; }

    /// <summary>
    /// Gets or sets the 0-based worksheet index used when <see cref="SheetName"/> is not specified.
    /// Defaults to <c>0</c> (the first worksheet).
    /// </summary>
    public int SheetIndex { get; set; }

    /// <summary>
    /// Gets or sets the 1-based row number containing column header names (or <c>0</c> for headerless positional mapping via <see cref="ExcelColumnAttribute.ColumnIndex"/>).
    /// Defaults to <c>1</c>.
    /// </summary>
    public int HeaderRow { get; set; } = 1;

    /// <summary>
    /// Gets or sets the 1-based row number where data rows begin.
    /// When <see langword="null"/>, defaults to <c>HeaderRow + 1</c> (set explicitly, e.g. <c>4</c>, to skip sample/instruction rows).
    /// </summary>
    public int? DataStartRow { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether completely blank rows are skipped during import.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool SkipBlankRows { get; set; } = true;

    /// <summary>
    /// Gets or sets a value indicating whether leading and trailing whitespace is trimmed from imported string values.
    /// Defaults to <see langword="true"/>.
    /// </summary>
    public bool TrimStrings { get; set; } = true;

    /// <summary>
    /// Gets or sets the culture used for fallback number and date string parsing.
    /// Defaults to <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// Gets or sets optional custom date/time format strings tried before standard enterprise date formats.
    /// </summary>
    public IReadOnlyList<string>? DateFormats { get; set; }

    /// <summary>
    /// Gets or sets an optional path to a reference <c>.xlsx</c> template whose <see cref="HeaderRow"/> must match the uploaded file's headers.
    /// </summary>
    public string? TemplatePathForHeaderValidation { get; set; }

    /// <summary>
    /// Gets or sets optional in-memory bytes of a reference <c>.xlsx</c> template whose <see cref="HeaderRow"/> must match the uploaded file's headers.
    /// </summary>
    public byte[]? TemplateBytesForHeaderValidation { get; set; }

    /// <summary>
    /// Gets or sets an optional explicit list of required header names verified against <see cref="HeaderRow"/> before parsing data rows.
    /// </summary>
    public IReadOnlyList<string>? ExpectedHeaders { get; set; }

    /// <summary>
    /// Gets or sets the maximum number of data rows permitted per import operation.
    /// Defaults to <c>100,000</c>.
    /// </summary>
    public int MaxRows { get; set; } = 100_000;

    /// <summary>
    /// Gets or sets the maximum decompressed archive size in bytes permitted when loading <c>.xlsx</c> uploads.
    /// Defaults to <c>128 MB</c>.
    /// </summary>
    public long MaxDecompressedBytes { get; set; } = XlsxPackage.DefaultMaxDecompressedBytes;

    /// <summary>
    /// Configures header validation against a reference <c>.xlsx</c> template file at <paramref name="templatePath"/>.
    /// </summary>
    /// <param name="templatePath">File path of the reference <c>.xlsx</c> template.</param>
    /// <returns>This <see cref="ExcelImportOptions"/> instance for fluent configuration.</returns>
    public ExcelImportOptions ValidateHeadersAgainst(string templatePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(templatePath);
        TemplatePathForHeaderValidation = templatePath;
        TemplateBytesForHeaderValidation = null;
        return this;
    }

    /// <summary>
    /// Configures header validation against a reference <c>.xlsx</c> template <paramref name="templateStream"/>.
    /// </summary>
    /// <param name="templateStream">Readable stream containing the reference <c>.xlsx</c> template.</param>
    /// <returns>This <see cref="ExcelImportOptions"/> instance for fluent configuration.</returns>
    public ExcelImportOptions ValidateHeadersAgainst(Stream templateStream)
    {
        ArgumentNullException.ThrowIfNull(templateStream);
        using MemoryStream copy = new();
        templateStream.CopyTo(copy);
        TemplateBytesForHeaderValidation = copy.ToArray();
        TemplatePathForHeaderValidation = null;
        return this;
    }

    /// <summary>
    /// Configures header validation against in-memory <paramref name="templateBytes"/> of a reference <c>.xlsx</c> template.
    /// </summary>
    /// <param name="templateBytes">Byte array containing the reference <c>.xlsx</c> template.</param>
    /// <returns>This <see cref="ExcelImportOptions"/> instance for fluent configuration.</returns>
    public ExcelImportOptions ValidateHeadersAgainst(byte[] templateBytes)
    {
        ArgumentNullException.ThrowIfNull(templateBytes);
        TemplateBytesForHeaderValidation = templateBytes;
        TemplatePathForHeaderValidation = null;
        return this;
    }
}
