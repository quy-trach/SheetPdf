using SheetPdf.Pdf;

namespace SheetPdf;

/// <summary>
/// Immutable, thread-safe raster image (JPEG or PNG, including alpha transparency) decoded in pure C#
/// for PDF embedding via <c>/XObject /Image</c> (<c>/DCTDecode</c> for JPEG, <c>/FlateDecode</c> + <c>/SMask</c> for PNG).
/// A single <see cref="PdfImage"/> instance can be reused across multiple pages and concurrent renders with zero duplication.
/// </summary>
public sealed class PdfImage
{
    private PdfImage(DecodedPdfImage decoded)
    {
        Decoded = decoded;
    }

    internal DecodedPdfImage Decoded { get; }

    /// <summary>
    /// Gets the image pixel width.
    /// </summary>
    public int PixelWidth => Decoded.Width;

    /// <summary>
    /// Gets the image pixel height.
    /// </summary>
    public int PixelHeight => Decoded.Height;

    /// <summary>
    /// Gets the natural width-to-height aspect ratio (<see cref="PixelWidth"/> / <see cref="PixelHeight"/>).
    /// </summary>
    public double AspectRatio => (double)Decoded.Width / Decoded.Height;

    /// <summary>
    /// Gets a value indicating whether the image contains non-opaque alpha transparency (<c>/SMask</c>).
    /// </summary>
    public bool HasTransparency => Decoded.AlphaMaskPayload is not null;

    /// <summary>
    /// Loads a JPEG or PNG image from a file on disk.
    /// </summary>
    public static PdfImage FromFile(string filePath)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(filePath);
        return FromBytes(File.ReadAllBytes(filePath));
    }

    /// <summary>
    /// Loads a JPEG or PNG image from a readable stream.
    /// </summary>
    public static PdfImage FromStream(Stream stream)
    {
        ArgumentNullException.ThrowIfNull(stream);
        using var ms = new MemoryStream();
        stream.CopyTo(ms);
        return FromBytes(ms.ToArray());
    }

    /// <summary>
    /// Loads a JPEG or PNG image from an in-memory byte buffer.
    /// </summary>
    public static PdfImage FromBytes(byte[] imageBytes)
    {
        ArgumentNullException.ThrowIfNull(imageBytes);
        return new PdfImage(PdfImageDecoder.Decode(imageBytes));
    }
}
