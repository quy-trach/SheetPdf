namespace SheetPdf;

/// <summary>
/// Provides assembly-level metadata for the SheetPdf library.
/// </summary>
public static class SheetPdfInfo
{
    /// <summary>
    /// Gets the library name.
    /// </summary>
    public const string Name = "SheetPdf";

    /// <summary>
    /// Gets the current library version string.
    /// </summary>
    public static string Version =>
        typeof(SheetPdfInfo).Assembly.GetName().Version?.ToString() ?? "0.0.1";
}
