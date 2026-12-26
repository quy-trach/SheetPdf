using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace SheetPdf.Pdf;

/// <summary>
/// Low-level ISO 32000-1 (<c>%PDF-1.4</c>) binary writer managing indirect object allocation,
/// <see cref="ZLibStream"/> (<c>/FlateDecode</c>) stream compression, exact 20-byte <c>xref</c> offsets,
/// and <c>trailer</c>/<c>startxref</c> serialization without requiring a seekable output stream.
/// </summary>
internal sealed class PdfWriter
{
    private static readonly byte[] PdfHeader = "%PDF-1.4\n"u8.ToArray();

    // ISO 32000-1 §7.5.2 binary file comment (at least four bytes >= 128).
    private static readonly byte[] BinaryMarker = [0x25, 0xE2, 0xE3, 0xCF, 0xD3, 0x0A];

    private static readonly byte[] EndObjBytes = "\nendobj\n"u8.ToArray();
    private static readonly byte[] StreamStartBytes = "\nstream\n"u8.ToArray();
    private static readonly byte[] StreamEndBytes = "\nendstream"u8.ToArray();
    private static readonly byte[] FreeXrefEntry = "0000000000 65535 f \n"u8.ToArray();

    private readonly List<PdfObjectEntry?> _objects = [];

    /// <summary>
    /// Reserves the next 1-based indirect object identifier for later assignment.
    /// </summary>
    public int AllocateObjectId()
    {
        _objects.Add(null);
        return _objects.Count;
    }

    /// <summary>
    /// Assigns a non-stream PDF object body (dictionary, array, or primitive) to a previously allocated object ID.
    /// </summary>
    public void SetObject(int objectId, string body)
    {
        ValidateObjectId(objectId);
        ArgumentNullException.ThrowIfNull(body);

        _objects[objectId - 1] = new PdfObjectEntry(
            Encoding.ASCII.GetBytes(body),
            StreamPayload: null);
    }

    /// <summary>
    /// Allocates a new object ID and immediately assigns a non-stream PDF object body.
    /// </summary>
    public int AddObject(string body)
    {
        int id = AllocateObjectId();
        SetObject(id, body);
        return id;
    }

    /// <summary>
    /// Assigns a PDF stream object to a previously allocated object ID.
    /// When <paramref name="compress"/> is <see langword="true"/>, the payload is compressed with RFC 1950
    /// <see cref="ZLibStream"/> and tagged with <c>/Filter /FlateDecode</c>.
    /// </summary>
    /// <param name="objectId">Previously allocated 1-based object identifier.</param>
    /// <param name="extraDictionaryEntries">
    /// Optional additional stream dictionary entries (without outer <c>&lt;&lt;</c> / <c>&gt;&gt;</c>),
    /// e.g. <c>/Type /XObject /Subtype /Image ...</c>.
    /// </param>
    /// <param name="payload">Raw uncompressed (or pre-encoded, e.g. JPEG) stream bytes.</param>
    /// <param name="compress">Whether to compress <paramref name="payload"/> with <c>/FlateDecode</c>.</param>
    public void SetStreamObject(
        int objectId,
        string? extraDictionaryEntries,
        ReadOnlySpan<byte> payload,
        bool compress = true)
    {
        ValidateObjectId(objectId);

        byte[] storedPayload = compress ? CompressZLib(payload) : payload.ToArray();
        var dict = new StringBuilder();
        dict.Append("<<");

        if (!string.IsNullOrWhiteSpace(extraDictionaryEntries))
        {
            dict.Append(' ');
            dict.Append(extraDictionaryEntries.Trim());
        }

        if (compress)
        {
            dict.Append(" /Filter /FlateDecode");
        }

        dict.Append(" /Length ");
        dict.Append(storedPayload.Length.ToString(CultureInfo.InvariantCulture));
        dict.Append(" >>");

        _objects[objectId - 1] = new PdfObjectEntry(
            Encoding.ASCII.GetBytes(dict.ToString()),
            storedPayload);
    }

    /// <summary>
    /// Allocates a new object ID and immediately assigns a PDF stream object.
    /// </summary>
    public int AddStreamObject(
        string? extraDictionaryEntries,
        ReadOnlySpan<byte> payload,
        bool compress = true)
    {
        int id = AllocateObjectId();
        SetStreamObject(id, extraDictionaryEntries, payload, compress);
        return id;
    }

    /// <summary>
    /// Serializes the complete PDF file (header, indirect objects, byte-exact <c>xref</c> table,
    /// <c>trailer</c>, <c>startxref</c>, and <c>%%EOF</c>) to <paramref name="output"/>.
    /// Works on both seekable and non-seekable streams.
    /// </summary>
    public void WriteTo(Stream output, int catalogObjectId, int? infoObjectId = null)
    {
        ArgumentNullException.ThrowIfNull(output);
        ValidateObjectId(catalogObjectId);

        if (infoObjectId.HasValue)
        {
            ValidateObjectId(infoObjectId.Value);
        }

        int objectCount = _objects.Count;
        for (int i = 0; i < objectCount; i++)
        {
            if (_objects[i] is null)
            {
                throw new InvalidOperationException(
                    $"PDF object {i + 1} was allocated but never populated before serialization.");
            }
        }

        long bytesWritten = 0;
        long[] offsets = new long[objectCount];

        WriteBytes(output, PdfHeader, ref bytesWritten);
        WriteBytes(output, BinaryMarker, ref bytesWritten);

        for (int i = 0; i < objectCount; i++)
        {
            int objectId = i + 1;
            PdfObjectEntry entry = _objects[i]!;

            offsets[i] = bytesWritten;
            string headerLine = string.Create(CultureInfo.InvariantCulture, $"{objectId} 0 obj\n");
            WriteAscii(output, headerLine, ref bytesWritten);
            WriteBytes(output, entry.BodyBytes, ref bytesWritten);

            if (entry.StreamPayload is not null)
            {
                WriteBytes(output, StreamStartBytes, ref bytesWritten);
                WriteBytes(output, entry.StreamPayload, ref bytesWritten);
                WriteBytes(output, StreamEndBytes, ref bytesWritten);
            }

            WriteBytes(output, EndObjBytes, ref bytesWritten);
        }

        long xrefOffset = bytesWritten;
        int totalEntries = objectCount + 1;

        WriteAscii(output, string.Create(CultureInfo.InvariantCulture, $"xref\n0 {totalEntries}\n"), ref bytesWritten);
        WriteBytes(output, FreeXrefEntry, ref bytesWritten);

        for (int i = 0; i < objectCount; i++)
        {
            // ISO 32000-1 §7.5.4: exactly 20 bytes per entry: "nnnnnnnnnn ggggg n \n"
            string xrefLine = string.Create(CultureInfo.InvariantCulture, $"{offsets[i]:D10} 00000 n \n");
            WriteAscii(output, xrefLine, ref bytesWritten);
        }

        var trailer = new StringBuilder();
        trailer.Append("trailer\n<< /Size ");
        trailer.Append(totalEntries.ToString(CultureInfo.InvariantCulture));
        trailer.Append(" /Root ");
        trailer.Append(catalogObjectId.ToString(CultureInfo.InvariantCulture));
        trailer.Append(" 0 R");

        if (infoObjectId.HasValue)
        {
            trailer.Append(" /Info ");
            trailer.Append(infoObjectId.Value.ToString(CultureInfo.InvariantCulture));
            trailer.Append(" 0 R");
        }

        trailer.Append(" >>\nstartxref\n");
        trailer.Append(xrefOffset.ToString(CultureInfo.InvariantCulture));
        trailer.Append("\n%%EOF\n");

        WriteAscii(output, trailer.ToString(), ref bytesWritten);
    }

    /// <summary>
    /// Compresses raw bytes into RFC 1950 zlib format required by PDF <c>/FlateDecode</c>.
    /// </summary>
    internal static byte[] CompressZLib(ReadOnlySpan<byte> payload)
    {
        using var ms = new MemoryStream(Math.Max(64, payload.Length / 2));
        using (var zlib = new ZLibStream(ms, CompressionLevel.Optimal, leaveOpen: true))
        {
            zlib.Write(payload);
        }

        return ms.ToArray();
    }

    private void ValidateObjectId(int objectId)
    {
        if (objectId < 1 || objectId > _objects.Count)
        {
            throw new ArgumentOutOfRangeException(
                nameof(objectId),
                objectId,
                $"PDF object ID must be between 1 and {_objects.Count}.");
        }
    }

    private static void WriteBytes(Stream output, ReadOnlySpan<byte> bytes, ref long bytesWritten)
    {
        if (bytes.Length == 0)
        {
            return;
        }

        output.Write(bytes);
        bytesWritten += bytes.Length;
    }

    private static void WriteAscii(Stream output, string ascii, ref long bytesWritten)
    {
        byte[] bytes = Encoding.ASCII.GetBytes(ascii);
        output.Write(bytes);
        bytesWritten += bytes.Length;
    }

    private sealed record PdfObjectEntry(byte[] BodyBytes, byte[]? StreamPayload);
}
