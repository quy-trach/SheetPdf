namespace SheetPdf;

/// <summary>
/// Customizes how <see cref="ExcelImporter"/> maps an Excel worksheet column to a target property.
/// </summary>
[AttributeUsage(AttributeTargets.Property, AllowMultiple = false, Inherited = true)]
public sealed class ExcelColumnAttribute : Attribute
{
    /// <summary>
    /// Initializes a new instance of the <see cref="ExcelColumnAttribute"/> class.
    /// </summary>
    public ExcelColumnAttribute()
    {
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="ExcelColumnAttribute"/> class bound to the specified header <paramref name="name"/>.
    /// </summary>
    /// <param name="name">Expected column header text (case-insensitive).</param>
    public ExcelColumnAttribute(string name)
    {
        Name = name;
    }

    /// <summary>
    /// Gets or sets the expected column header name in the header row (matched case-insensitively).
    /// When omitted, the C# property name is used.
    /// </summary>
    public string? Name { get; set; }

    /// <summary>
    /// Gets or sets an explicit 1-based Excel column index (<c>1 = A</c>, <c>2 = B</c>, ...).
    /// When greater than zero, binds directly by column position without requiring a header name match.
    /// </summary>
    public int ColumnIndex { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether an empty or whitespace cell produces a validation error in <see cref="ImportResult{T}.Errors"/>.
    /// </summary>
    public bool Required { get; set; }

    /// <summary>
    /// Gets or sets an explicit date/time format pattern (e.g., <c>dd-MMM-yyyy</c>) tried first when parsing text date cells.
    /// </summary>
    public string? DateFormat { get; set; }

    /// <summary>
    /// Gets or sets a value indicating whether <see cref="ExcelImporter"/> ignores this property.
    /// </summary>
    public bool Ignore { get; set; }
}
