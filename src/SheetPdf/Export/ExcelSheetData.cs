using System.Collections;

namespace SheetPdf;

/// <summary>
/// Represents a single worksheet payload for multi-sheet exports via <see cref="ExcelExporter.WriteSheets(IEnumerable{ExcelSheetData}, string, ExcelExportOptions?)"/>.
/// </summary>
public sealed class ExcelSheetData
{
    private ExcelSheetData(string sheetName, IEnumerable rows, Type? elementType, ExcelExportOptions? options)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(sheetName);
        ArgumentNullException.ThrowIfNull(rows);

        SheetName = sheetName;
        Rows = rows;
        ElementType = elementType;
        Options = options;
    }

    /// <summary>
    /// Gets the requested worksheet name.
    /// </summary>
    public string SheetName { get; }

    /// <summary>
    /// Gets the sequence of row objects (POCOs, records, anonymous objects, or dictionaries).
    /// </summary>
    public IEnumerable Rows { get; }

    /// <summary>
    /// Gets the static element type of <see cref="Rows"/> when known (enables emitting headers even for empty sequences).
    /// </summary>
    public Type? ElementType { get; }

    /// <summary>
    /// Gets optional per-sheet export settings overriding the workbook defaults.
    /// </summary>
    public ExcelExportOptions? Options { get; }

    /// <summary>
    /// Creates an <see cref="ExcelSheetData"/> definition for a strongly-typed sequence of <typeparamref name="T"/> rows.
    /// </summary>
    /// <typeparam name="T">Row item type.</typeparam>
    /// <param name="sheetName">Worksheet name.</param>
    /// <param name="rows">Row sequence to export.</param>
    /// <param name="options">Optional per-sheet export configuration.</param>
    /// <returns>An <see cref="ExcelSheetData"/> instance.</returns>
    public static ExcelSheetData From<T>(string sheetName, IEnumerable<T> rows, ExcelExportOptions? options = null) =>
        new(sheetName, rows, typeof(T), options);
}
