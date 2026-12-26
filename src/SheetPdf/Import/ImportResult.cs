namespace SheetPdf;

/// <summary>
/// Describes a structured validation or type-conversion failure on a specific worksheet cell during <see cref="ExcelImporter"/> execution.
/// </summary>
/// <param name="RowNumber">1-based Excel worksheet row number where the error occurred.</param>
/// <param name="ColumnName">Resolved column header or target property name.</param>
/// <param name="CellAddress">A1 cell coordinate (e.g., <c>C9</c>).</param>
/// <param name="RawValue">Original raw cell text, or <see langword="null"/> if the cell was empty.</param>
/// <param name="Message">Human-readable diagnostic message describing why validation or conversion failed.</param>
public sealed record ImportCellError(
    int RowNumber,
    string ColumnName,
    string CellAddress,
    string? RawValue,
    string Message);

/// <summary>
/// Contains the parsed records and structured cell-level diagnostics produced by <see cref="ExcelImporter.Read{T}(string, ExcelImportOptions?)"/>.
/// </summary>
/// <typeparam name="T">Target row record or POCO type.</typeparam>
public sealed class ImportResult<T>
{
    internal ImportResult(
        IReadOnlyList<T> rows,
        IReadOnlyList<ImportCellError> errors,
        int totalRowsRead,
        bool headerMismatch)
    {
        Rows = rows;
        Errors = errors;
        TotalRowsRead = totalRowsRead;
        HeaderMismatch = headerMismatch;
    }

    /// <summary>
    /// Gets the list of rows that passed all column mapping, required-field, and type-conversion checks.
    /// </summary>
    public IReadOnlyList<T> Rows { get; }

    /// <summary>
    /// Gets the structured list of header and cell-level errors discovered during import.
    /// </summary>
    public IReadOnlyList<ImportCellError> Errors { get; }

    /// <summary>
    /// Gets the total number of non-blank data rows inspected.
    /// </summary>
    public int TotalRowsRead { get; }

    /// <summary>
    /// Gets a value indicating whether template or expected header validation failed prior to row parsing.
    /// </summary>
    public bool HeaderMismatch { get; }

    /// <summary>
    /// Gets a value indicating whether the import succeeded with zero errors.
    /// </summary>
    public bool IsValid => Errors.Count == 0 && !HeaderMismatch;
}
