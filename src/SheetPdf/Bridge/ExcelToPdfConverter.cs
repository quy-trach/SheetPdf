using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf;

/// <summary>
/// Standalone zero-dependency converter that transforms any OpenXML (<c>.xlsx</c>) workbook
/// directly into an ISO 32000 PDF document, honoring styles, theme colors, merged cells,
/// embedded images, page setup, repeating print titles, and live formula evaluation.
/// </summary>
public static class ExcelToPdfConverter
{
    /// <summary>
    /// Converts an <c>.xlsx</c> file on disk directly to a PDF file at <paramref name="pdfOutputPath"/>.
    /// </summary>
    public static void Convert(string xlsxPath, string pdfOutputPath, PdfExportOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(xlsxPath);
        ArgumentException.ThrowIfNullOrWhiteSpace(pdfOutputPath);

        PdfDocument pdf = ConvertToDocument(xlsxPath, options);
        pdf.Save(pdfOutputPath);
    }

    /// <summary>
    /// Converts an <c>.xlsx</c> stream directly into <paramref name="pdfOutputStream"/> without closing either stream.
    /// </summary>
    public static void Convert(Stream xlsxStream, Stream pdfOutputStream, PdfExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(xlsxStream);
        ArgumentNullException.ThrowIfNull(pdfOutputStream);

        PdfDocument pdf = ConvertToDocument(xlsxStream, options);
        pdf.Save(pdfOutputStream);
    }

    /// <summary>
    /// Converts an <c>.xlsx</c> file on disk into an in-memory PDF byte array.
    /// </summary>
    public static byte[] ConvertToBytes(string xlsxPath, PdfExportOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(xlsxPath);
        return ConvertToDocument(xlsxPath, options).ToBytes();
    }

    /// <summary>
    /// Converts an <c>.xlsx</c> stream into an in-memory PDF byte array.
    /// </summary>
    public static byte[] ConvertToBytes(Stream xlsxStream, PdfExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(xlsxStream);
        return ConvertToDocument(xlsxStream, options).ToBytes();
    }

    /// <summary>
    /// Converts an <c>.xlsx</c> byte array into an in-memory PDF byte array.
    /// </summary>
    public static byte[] ConvertToBytes(byte[] xlsxBytes, PdfExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(xlsxBytes);
        return ConvertToDocument(xlsxBytes, options).ToBytes();
    }

    /// <summary>
    /// Converts an <c>.xlsx</c> file on disk into a <see cref="PdfDocument"/> for further inspection or saving.
    /// </summary>
    public static PdfDocument ConvertToDocument(string xlsxPath, PdfExportOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(xlsxPath);
        XlsxPackage package = XlsxPackage.Load(xlsxPath);
        return ConvertPackage(package, options);
    }

    /// <summary>
    /// Converts an <c>.xlsx</c> stream into a <see cref="PdfDocument"/>.
    /// </summary>
    public static PdfDocument ConvertToDocument(Stream xlsxStream, PdfExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(xlsxStream);
        XlsxPackage package = XlsxPackage.Load(xlsxStream);
        return ConvertPackage(package, options);
    }

    /// <summary>
    /// Converts an <c>.xlsx</c> byte array into a <see cref="PdfDocument"/>.
    /// </summary>
    public static PdfDocument ConvertToDocument(byte[] xlsxBytes, PdfExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(xlsxBytes);
        XlsxPackage package = XlsxPackage.Load(xlsxBytes);
        return ConvertPackage(package, options);
    }

    internal static PdfDocument ConvertPackage(XlsxPackage package, PdfExportOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(package);
        PdfExportOptions effectiveOptions = options ?? new PdfExportOptions();
        WorkbookStructure workbook = WorkbookStructure.Load(package);

        Func<WorksheetDescriptor, CellAddress, FormulaValue?>? formulaResolver = null;
        if (effectiveOptions.EvaluateFormulas)
        {
            ExcelFormulaEvaluator evaluator = new(workbook);
            formulaResolver = evaluator.TryEvaluateValue;
        }

        return ExcelWorksheetPdfRenderer.Render(workbook, effectiveOptions, formulaResolver);
    }
}
