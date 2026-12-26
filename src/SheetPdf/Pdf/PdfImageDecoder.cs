using System.Buffers.Binary;
using System.IO.Compression;
using System.Text;

namespace SheetPdf.Pdf;

internal enum PdfImageFormat
{
    Jpeg,
    Png
}

internal enum PdfImageColorSpace
{
    DeviceGray,
    DeviceRGB,
    DeviceCMYK
}

internal sealed class DecodedPdfImage
{
    public required PdfImageFormat Format { get; init; }
    public required int Width { get; init; }
    public required int Height { get; init; }
    public required PdfImageColorSpace ColorSpace { get; init; }
    public required int BitsPerComponent { get; init; }
    public required bool InvertCmykDecode { get; init; }

    /// <summary>
    /// For JPEG: raw unmodified JPEG bytes embedded with <c>/Filter /DCTDecode</c>.
    /// For PNG: uncompressed 8-bit color channel bytes (Gray or RGB) ready for <c>/Filter /FlateDecode</c>.
    /// </summary>
    public required byte[] ColorPayload { get; init; }

    /// <summary>
    /// Optional 8-bit grayscale alpha channel payload for PDF <c>/SMask</c> (only present when at least one pixel has alpha &lt; 255).
    /// </summary>
    public byte[]? AlphaMaskPayload { get; init; }
}

/// <summary>
/// Pure C# zero-dependency image decoder for PDF embedding:
/// <list type="bullet">
///   <item>JPEG: parses SOF0/SOF1/SOF2 dimensions, color channels, and Adobe APP14 CMYK marker for direct <c>/DCTDecode</c> passthrough.</item>
///   <item>PNG: decodes IHDR, PLTE, tRNS, IDAT (<see cref="ZLibStream"/>), all 5 scanline filters (including Paeth), Adam7 interlacing, and splits RGB/Gray + alpha (<c>/SMask</c>).</item>
/// </list>
/// </summary>
internal static class PdfImageDecoder
{
    // Cap decoded pixel buffer to prevent decompression bombs on untrusted web uploads (~64M pixels = ~192 MB RGB).
    private const long MaxPixelCount = 64_000_000;

    private static readonly byte[] PngSignature = [0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A];

    // Adam7 interlace pass parameters: (startX, startY, stepX, stepY)
    private static readonly (int StartX, int StartY, int StepX, int StepY)[] Adam7Passes =
    [
        (0, 0, 8, 8),
        (4, 0, 8, 8),
        (0, 4, 4, 8),
        (2, 0, 4, 4),
        (0, 2, 2, 4),
        (1, 0, 2, 2),
        (0, 1, 1, 2)
    ];

    public static DecodedPdfImage Decode(byte[] bytes)
    {
        ArgumentNullException.ThrowIfNull(bytes);

        if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xD8)
        {
            return DecodeJpeg(bytes);
        }

        if (bytes.Length >= 8 && bytes.AsSpan(0, 8).SequenceEqual(PngSignature))
        {
            return DecodePng(bytes);
        }

        throw new NotSupportedException(
            "Unsupported image format. SheetPdf supports JPEG (.jpg/.jpeg) and PNG (.png) images.");
    }

    private static DecodedPdfImage DecodeJpeg(byte[] bytes)
    {
        int pos = 2;
        bool hasAdobeApp14 = false;
        byte adobeTransform = 0;

        bool hasSof = false;
        int width = 0;
        int height = 0;
        PdfImageColorSpace colorSpace = PdfImageColorSpace.DeviceRGB;

        while (pos < bytes.Length)
        {
            // Advance to next 0xFF marker prefix.
            if (bytes[pos] != 0xFF)
            {
                throw new InvalidDataException($"Invalid JPEG marker alignment at byte offset {pos}.");
            }

            while (pos < bytes.Length && bytes[pos] == 0xFF)
            {
                pos++;
            }

            if (pos >= bytes.Length)
            {
                break;
            }

            byte marker = bytes[pos++];

            // Standalone markers without length field (TEM, RST0..RST7, SOI, EOI).
            if (marker is 0x01 or 0xD8 or 0xD9 || (marker >= 0xD0 && marker <= 0xD7))
            {
                if (marker == 0xD9)
                {
                    break;
                }

                continue;
            }

            // Start Of Scan marks the start of entropy-coded image data; stop header scan here.
            if (marker == 0xDA)
            {
                break;
            }

            if (pos + 2 > bytes.Length)
            {
                throw new InvalidDataException("Truncated JPEG segment header.");
            }

            int segmentLength = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(pos, 2));
            if (segmentLength < 2 || pos + segmentLength > bytes.Length)
            {
                throw new InvalidDataException($"Invalid JPEG segment length {segmentLength} at offset {pos}.");
            }

            // APP14 Adobe marker (identifies inverted CMYK JPEGs created by Photoshop).
            if (marker == 0xEE && segmentLength >= 14)
            {
                ReadOnlySpan<byte> adobeSig = bytes.AsSpan(pos + 2, 5);
                if (adobeSig.SequenceEqual("Adobe"u8))
                {
                    hasAdobeApp14 = true;
                    adobeTransform = bytes[pos + 13];
                }
            }

            // SOF0 (Baseline), SOF1 (Extended Sequential), SOF2 (Progressive).
            if (!hasSof && marker is 0xC0 or 0xC1 or 0xC2)
            {
                if (segmentLength < 8)
                {
                    throw new InvalidDataException("Truncated JPEG SOF frame header.");
                }

                int precision = bytes[pos + 2];
                height = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(pos + 3, 2));
                width = BinaryPrimitives.ReadUInt16BigEndian(bytes.AsSpan(pos + 5, 2));
                int components = bytes[pos + 7];

                if (width <= 0 || height <= 0)
                {
                    throw new InvalidDataException($"Invalid JPEG dimensions {width}x{height}.");
                }

                if ((long)width * height > MaxPixelCount)
                {
                    throw new InvalidDataException($"JPEG dimensions {width}x{height} exceed the maximum supported pixel count.");
                }

                if (precision != 8)
                {
                    throw new NotSupportedException($"JPEG precision {precision}-bit is not supported by PDF 1.4 DCTDecode (expected 8-bit).");
                }

                colorSpace = components switch
                {
                    1 => PdfImageColorSpace.DeviceGray,
                    3 => PdfImageColorSpace.DeviceRGB,
                    4 => PdfImageColorSpace.DeviceCMYK,
                    _ => throw new NotSupportedException($"Unsupported JPEG component count: {components}.")
                };

                hasSof = true;
            }

            pos += segmentLength;
        }

        if (!hasSof)
        {
            throw new InvalidDataException("JPEG image does not contain a supported SOF0/SOF1/SOF2 frame header.");
        }

        bool invertCmyk = colorSpace == PdfImageColorSpace.DeviceCMYK && hasAdobeApp14 && adobeTransform is 0 or 2;
        return new DecodedPdfImage
        {
            Format = PdfImageFormat.Jpeg,
            Width = width,
            Height = height,
            ColorSpace = colorSpace,
            BitsPerComponent = 8,
            InvertCmykDecode = invertCmyk,
            ColorPayload = (byte[])bytes.Clone(),
            AlphaMaskPayload = null
        };
    }

    private static DecodedPdfImage DecodePng(byte[] bytes)
    {
        int pos = 8;
        bool hasIhdr = false;
        int width = 0;
        int height = 0;
        byte bitDepth = 0;
        byte colorType = 0;
        byte interlace = 0;

        byte[]? palette = null;
        byte[]? transparency = null;
        using var idatBuffer = new MemoryStream();

        while (pos + 12 <= bytes.Length)
        {
            uint chunkLenU32 = BinaryPrimitives.ReadUInt32BigEndian(bytes.AsSpan(pos, 4));
            string chunkType = Encoding.ASCII.GetString(bytes, pos + 4, 4);
            pos += 8;

            if (chunkLenU32 > int.MaxValue || (long)pos + chunkLenU32 + 4 > bytes.Length)
            {
                throw new InvalidDataException($"Truncated PNG '{chunkType}' chunk.");
            }

            int chunkLen = (int)chunkLenU32;
            ReadOnlySpan<byte> chunkData = bytes.AsSpan(pos, chunkLen);
            pos += chunkLen + 4; // payload + 4-byte CRC

            switch (chunkType)
            {
                case "IHDR":
                    if (chunkLen < 13)
                    {
                        throw new InvalidDataException("PNG IHDR chunk is too short.");
                    }

                    uint widthU32 = BinaryPrimitives.ReadUInt32BigEndian(chunkData.Slice(0, 4));
                    uint heightU32 = BinaryPrimitives.ReadUInt32BigEndian(chunkData.Slice(4, 4));
                    if (widthU32 == 0 || heightU32 == 0 || widthU32 > int.MaxValue || heightU32 > int.MaxValue)
                    {
                        throw new InvalidDataException($"Invalid PNG dimensions {widthU32}x{heightU32}.");
                    }

                    width = (int)widthU32;
                    height = (int)heightU32;
                    bitDepth = chunkData[8];
                    colorType = chunkData[9];
                    byte compression = chunkData[10];
                    byte filterMethod = chunkData[11];
                    interlace = chunkData[12];

                    if ((long)width * height > MaxPixelCount)
                    {
                        throw new InvalidDataException($"PNG dimensions {width}x{height} exceed the maximum supported pixel count.");
                    }

                    if (compression != 0 || filterMethod != 0)
                    {
                        throw new NotSupportedException($"Unsupported PNG compression ({compression}) or filter method ({filterMethod}).");
                    }

                    if (interlace is not (0 or 1))
                    {
                        throw new NotSupportedException($"Unsupported PNG interlace method {interlace}.");
                    }

                    ValidatePngBitDepthAndColorType(bitDepth, colorType);
                    hasIhdr = true;
                    break;

                case "PLTE":
                    if (chunkLen % 3 != 0 || chunkLen == 0)
                    {
                        throw new InvalidDataException("Invalid PNG PLTE palette length.");
                    }

                    palette = chunkData.ToArray();
                    break;

                case "tRNS":
                    transparency = chunkData.ToArray();
                    break;

                case "IDAT":
                    idatBuffer.Write(chunkData);
                    break;

                case "IEND":
                    pos = bytes.Length; // End parsing cleanly
                    break;
            }
        }

        if (!hasIhdr)
        {
            throw new InvalidDataException("PNG image is missing required IHDR chunk.");
        }

        if (colorType == 3 && palette is null)
        {
            throw new InvalidDataException("Indexed PNG (color type 3) is missing required PLTE chunk.");
        }

        if (idatBuffer.Length == 0)
        {
            throw new InvalidDataException("PNG image is missing IDAT pixel data.");
        }

        // Decompress concatenated IDAT stream via RFC 1950 ZLibStream.
        byte[] rawDecompressed = DecompressZLibWithLimit(idatBuffer.ToArray(), ComputeExpectedPngStreamSize(width, height, bitDepth, colorType, interlace));

        int channels = GetPngChannelCount(colorType);
        bool isGrayOutput = colorType is 0 or 4;
        PdfImageColorSpace outputColorSpace = isGrayOutput ? PdfImageColorSpace.DeviceGray : PdfImageColorSpace.DeviceRGB;
        int outColorStride = isGrayOutput ? 1 : 3;

        byte[] colorPayload = new byte[checked(width * height * outColorStride)];
        byte[]? alphaCandidate = HasPossibleAlpha(colorType, transparency) ? new byte[checked(width * height)] : null;
        if (alphaCandidate is not null)
        {
            Array.Fill(alphaCandidate, (byte)255);
        }

        bool anyTransparency = false;

        if (interlace == 0)
        {
            int rawCursor = 0;
            DecodePngPass(
                rawDecompressed,
                ref rawCursor,
                passWidth: width,
                passHeight: height,
                startX: 0,
                startY: 0,
                stepX: 1,
                stepY: 1,
                fullWidth: width,
                bitDepth,
                colorType,
                channels,
                palette,
                transparency,
                colorPayload,
                alphaCandidate,
                ref anyTransparency);
        }
        else
        {
            int rawCursor = 0;
            foreach ((int startX, int startY, int stepX, int stepY) in Adam7Passes)
            {
                if (startX >= width || startY >= height)
                {
                    continue;
                }

                int passW = (width - startX + stepX - 1) / stepX;
                int passH = (height - startY + stepY - 1) / stepY;

                DecodePngPass(
                    rawDecompressed,
                    ref rawCursor,
                    passW,
                    passH,
                    startX,
                    startY,
                    stepX,
                    stepY,
                    fullWidth: width,
                    bitDepth,
                    colorType,
                    channels,
                    palette,
                    transparency,
                    colorPayload,
                    alphaCandidate,
                    ref anyTransparency);
            }
        }

        return new DecodedPdfImage
        {
            Format = PdfImageFormat.Png,
            Width = width,
            Height = height,
            ColorSpace = outputColorSpace,
            BitsPerComponent = 8,
            InvertCmykDecode = false,
            ColorPayload = colorPayload,
            AlphaMaskPayload = anyTransparency ? alphaCandidate : null
        };
    }

    private static void DecodePngPass(
        byte[] raw,
        ref int rawCursor,
        int passWidth,
        int passHeight,
        int startX,
        int startY,
        int stepX,
        int stepY,
        int fullWidth,
        byte bitDepth,
        byte colorType,
        int channels,
        byte[]? palette,
        byte[]? transparency,
        byte[] colorOut,
        byte[]? alphaOut,
        ref bool anyTransparency)
    {
        int bitsPerPixel = bitDepth * channels;
        int bytesPerPixel = Math.Max(1, (bitsPerPixel + 7) / 8);
        int scanlineBytes = (int)(((long)passWidth * bitsPerPixel + 7) / 8);

        byte[] prevRow = new byte[scanlineBytes];
        byte[] currRow = new byte[scanlineBytes];

        for (int py = 0; py < passHeight; py++)
        {
            if (rawCursor + 1 + scanlineBytes > raw.Length)
            {
                throw new InvalidDataException("Truncated PNG IDAT scanline data.");
            }

            byte filterType = raw[rawCursor++];
            Buffer.BlockCopy(raw, rawCursor, currRow, 0, scanlineBytes);
            rawCursor += scanlineBytes;

            UnfilterScanline(filterType, currRow, prevRow, bytesPerPixel);

            int destY = startY + (py * stepY);
            ConvertScanlineToOutput(
                currRow,
                passWidth,
                startX,
                stepX,
                destY,
                fullWidth,
                bitDepth,
                colorType,
                palette,
                transparency,
                colorOut,
                alphaOut,
                ref anyTransparency);

            // Swap buffers for next row's Up/Average/Paeth reference.
            (prevRow, currRow) = (currRow, prevRow);
        }
    }

    private static void UnfilterScanline(byte filterType, byte[] curr, byte[] prev, int bpp)
    {
        switch (filterType)
        {
            case 0: // None
                return;

            case 1: // Sub
                for (int i = bpp; i < curr.Length; i++)
                {
                    curr[i] = unchecked((byte)(curr[i] + curr[i - bpp]));
                }

                return;

            case 2: // Up
                for (int i = 0; i < curr.Length; i++)
                {
                    curr[i] = unchecked((byte)(curr[i] + prev[i]));
                }

                return;

            case 3: // Average
                for (int i = 0; i < curr.Length; i++)
                {
                    int a = i >= bpp ? curr[i - bpp] : 0;
                    int b = prev[i];
                    curr[i] = unchecked((byte)(curr[i] + ((a + b) >> 1)));
                }

                return;

            case 4: // Paeth
                for (int i = 0; i < curr.Length; i++)
                {
                    int a = i >= bpp ? curr[i - bpp] : 0;
                    int b = prev[i];
                    int c = i >= bpp ? prev[i - bpp] : 0;
                    curr[i] = unchecked((byte)(curr[i] + PaethPredictor(a, b, c)));
                }

                return;

            default:
                throw new InvalidDataException($"Invalid PNG scanline filter type {filterType}.");
        }
    }

    private static int PaethPredictor(int a, int b, int c)
    {
        int p = a + b - c;
        int pa = Math.Abs(p - a);
        int pb = Math.Abs(p - b);
        int pc = Math.Abs(p - c);

        if (pa <= pb && pa <= pc)
        {
            return a;
        }

        return pb <= pc ? b : c;
    }

    private static void ConvertScanlineToOutput(
        byte[] scanline,
        int passWidth,
        int startX,
        int stepX,
        int destY,
        int fullWidth,
        byte bitDepth,
        byte colorType,
        byte[]? palette,
        byte[]? transparency,
        byte[] colorOut,
        byte[]? alphaOut,
        ref bool anyTransparency)
    {
        switch (colorType)
        {
            case 0: // Grayscale (1, 2, 4, 8, or 16 bit)
            {
                int transparentGray = transparency is { Length: >= 2 }
                    ? BinaryPrimitives.ReadUInt16BigEndian(transparency.AsSpan(0, 2))
                    : -1;

                for (int px = 0; px < passWidth; px++)
                {
                    int rawSample = ReadSample(scanline, px, bitDepth);
                    byte gray8 = ScaleSampleToByte(rawSample, bitDepth);

                    int destIdx = (destY * fullWidth) + startX + (px * stepX);
                    colorOut[destIdx] = gray8;

                    if (alphaOut is not null && rawSample == transparentGray)
                    {
                        alphaOut[destIdx] = 0;
                        anyTransparency = true;
                    }
                }

                break;
            }

            case 2: // Truecolor RGB (8 or 16 bit)
            {
                bool hasTrns = transparency is { Length: >= 6 };
                int trR = hasTrns ? BinaryPrimitives.ReadUInt16BigEndian(transparency.AsSpan(0, 2)) : -1;
                int trG = hasTrns ? BinaryPrimitives.ReadUInt16BigEndian(transparency.AsSpan(2, 2)) : -1;
                int trB = hasTrns ? BinaryPrimitives.ReadUInt16BigEndian(transparency.AsSpan(4, 2)) : -1;

                int bytesPerChannel = bitDepth == 16 ? 2 : 1;
                for (int px = 0; px < passWidth; px++)
                {
                    int srcOff = px * 3 * bytesPerChannel;
                    int rRaw = bitDepth == 16 ? BinaryPrimitives.ReadUInt16BigEndian(scanline.AsSpan(srcOff, 2)) : scanline[srcOff];
                    int gRaw = bitDepth == 16 ? BinaryPrimitives.ReadUInt16BigEndian(scanline.AsSpan(srcOff + 2, 2)) : scanline[srcOff + 1];
                    int bRaw = bitDepth == 16 ? BinaryPrimitives.ReadUInt16BigEndian(scanline.AsSpan(srcOff + 4, 2)) : scanline[srcOff + 2];

                    int destIdx = (destY * fullWidth) + startX + (px * stepX);
                    int outOff = destIdx * 3;
                    colorOut[outOff] = bitDepth == 16 ? (byte)(rRaw >> 8) : (byte)rRaw;
                    colorOut[outOff + 1] = bitDepth == 16 ? (byte)(gRaw >> 8) : (byte)gRaw;
                    colorOut[outOff + 2] = bitDepth == 16 ? (byte)(bRaw >> 8) : (byte)bRaw;

                    if (alphaOut is not null && hasTrns && rRaw == trR && gRaw == trG && bRaw == trB)
                    {
                        alphaOut[destIdx] = 0;
                        anyTransparency = true;
                    }
                }

                break;
            }

            case 3: // Indexed Palette (1, 2, 4, or 8 bit)
            {
                byte[] pal = palette!;
                int paletteEntries = pal.Length / 3;

                for (int px = 0; px < passWidth; px++)
                {
                    int palIdx = ReadSample(scanline, px, bitDepth);
                    if (palIdx >= paletteEntries)
                    {
                        palIdx = 0;
                    }

                    int destIdx = (destY * fullWidth) + startX + (px * stepX);
                    int outOff = destIdx * 3;
                    colorOut[outOff] = pal[palIdx * 3];
                    colorOut[outOff + 1] = pal[(palIdx * 3) + 1];
                    colorOut[outOff + 2] = pal[(palIdx * 3) + 2];

                    if (alphaOut is not null && transparency is not null && palIdx < transparency.Length)
                    {
                        byte a = transparency[palIdx];
                        alphaOut[destIdx] = a;
                        if (a < 255)
                        {
                            anyTransparency = true;
                        }
                    }
                }

                break;
            }

            case 4: // Grayscale + Alpha (8 or 16 bit)
            {
                int bytesPerChannel = bitDepth == 16 ? 2 : 1;
                for (int px = 0; px < passWidth; px++)
                {
                    int srcOff = px * 2 * bytesPerChannel;
                    byte gray = scanline[srcOff]; // High byte is exact 8-bit value for both 8-bit and 16-bit BE
                    byte alpha = scanline[srcOff + bytesPerChannel];

                    int destIdx = (destY * fullWidth) + startX + (px * stepX);
                    colorOut[destIdx] = gray;

                    if (alphaOut is not null)
                    {
                        alphaOut[destIdx] = alpha;
                        if (alpha < 255)
                        {
                            anyTransparency = true;
                        }
                    }
                }

                break;
            }

            case 6: // Truecolor RGBA (8 or 16 bit)
            {
                int bytesPerChannel = bitDepth == 16 ? 2 : 1;
                for (int px = 0; px < passWidth; px++)
                {
                    int srcOff = px * 4 * bytesPerChannel;
                    byte r = scanline[srcOff];
                    byte g = scanline[srcOff + bytesPerChannel];
                    byte b = scanline[srcOff + (2 * bytesPerChannel)];
                    byte a = scanline[srcOff + (3 * bytesPerChannel)];

                    int destIdx = (destY * fullWidth) + startX + (px * stepX);
                    int outOff = destIdx * 3;
                    colorOut[outOff] = r;
                    colorOut[outOff + 1] = g;
                    colorOut[outOff + 2] = b;

                    if (alphaOut is not null)
                    {
                        alphaOut[destIdx] = a;
                        if (a < 255)
                        {
                            anyTransparency = true;
                        }
                    }
                }

                break;
            }
        }
    }

    private static int ReadSample(byte[] scanline, int pixelIndex, byte bitDepth)
    {
        return bitDepth switch
        {
            8 => scanline[pixelIndex],
            16 => BinaryPrimitives.ReadUInt16BigEndian(scanline.AsSpan(pixelIndex * 2, 2)),
            4 => (scanline[pixelIndex >> 1] >> ((1 - (pixelIndex & 1)) * 4)) & 0x0F,
            2 => (scanline[pixelIndex >> 2] >> ((3 - (pixelIndex & 3)) * 2)) & 0x03,
            1 => (scanline[pixelIndex >> 3] >> (7 - (pixelIndex & 7))) & 0x01,
            _ => throw new NotSupportedException($"Unsupported PNG bit depth {bitDepth}.")
        };
    }

    private static byte ScaleSampleToByte(int sample, byte bitDepth)
    {
        return bitDepth switch
        {
            8 => (byte)sample,
            16 => (byte)(sample >> 8),
            4 => (byte)(sample * 17),
            2 => (byte)(sample * 85),
            1 => sample == 0 ? (byte)0 : (byte)255,
            _ => (byte)sample
        };
    }

    private static bool HasPossibleAlpha(byte colorType, byte[]? transparency)
        => colorType is 4 or 6 || transparency is { Length: > 0 };

    private static int GetPngChannelCount(byte colorType) => colorType switch
    {
        0 => 1,
        2 => 3,
        3 => 1,
        4 => 2,
        6 => 4,
        _ => throw new NotSupportedException($"Unsupported PNG color type {colorType}.")
    };

    private static void ValidatePngBitDepthAndColorType(byte bitDepth, byte colorType)
    {
        bool valid = colorType switch
        {
            0 => bitDepth is 1 or 2 or 4 or 8 or 16,
            2 => bitDepth is 8 or 16,
            3 => bitDepth is 1 or 2 or 4 or 8,
            4 => bitDepth is 8 or 16,
            6 => bitDepth is 8 or 16,
            _ => false
        };

        if (!valid)
        {
            throw new InvalidDataException($"Invalid PNG bit depth ({bitDepth}) for color type ({colorType}).");
        }
    }

    private static long ComputeExpectedPngStreamSize(int width, int height, byte bitDepth, byte colorType, byte interlace)
    {
        int bpp = bitDepth * GetPngChannelCount(colorType);
        if (interlace == 0)
        {
            long rowBytes = ((long)width * bpp + 7) / 8;
            return (rowBytes + 1) * height;
        }

        long total = 0;
        foreach ((int startX, int startY, int stepX, int stepY) in Adam7Passes)
        {
            if (startX >= width || startY >= height)
            {
                continue;
            }

            int passW = (width - startX + stepX - 1) / stepX;
            int passH = (height - startY + stepY - 1) / stepY;
            long rowBytes = ((long)passW * bpp + 7) / 8;
            total += (rowBytes + 1) * passH;
        }

        return total;
    }

    private static byte[] DecompressZLibWithLimit(byte[] compressed, long expectedMaxBytes)
    {
        // Allow small slack while blocking malicious zip-bomb IDAT streams.
        long hardCap = Math.Max(expectedMaxBytes + 1024, 65_536);

        using var input = new MemoryStream(compressed, writable: false);
        using var zlib = new ZLibStream(input, CompressionMode.Decompress);
        using var output = new MemoryStream((int)Math.Min(expectedMaxBytes, int.MaxValue));

        byte[] chunk = new byte[16_384];
        int read;
        while ((read = zlib.Read(chunk, 0, chunk.Length)) > 0)
        {
            if (output.Length + read > hardCap)
            {
                throw new InvalidDataException("PNG IDAT decompressed payload exceeds expected image dimensions.");
            }

            output.Write(chunk, 0, read);
        }

        return output.ToArray();
    }
}
