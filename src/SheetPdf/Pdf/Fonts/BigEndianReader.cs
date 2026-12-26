using System.Buffers.Binary;
using System.Text;

namespace SheetPdf.Pdf.Fonts;

/// <summary>
/// Bounds-checked Big-Endian binary reader over a TrueType / OpenType font buffer.
/// </summary>
internal ref struct BigEndianReader
{
    private readonly ReadOnlySpan<byte> _data;
    private int _position;

    public BigEndianReader(ReadOnlySpan<byte> data, int startOffset = 0)
    {
        if (startOffset < 0 || startOffset > data.Length)
        {
            throw new InvalidDataException($"Font binary offset {startOffset} is out of bounds (length {data.Length}).");
        }

        _data = data;
        _position = startOffset;
    }

    public int Position => _position;

    public int Length => _data.Length;

    public int Remaining => _data.Length - _position;

    public void Seek(int offset)
    {
        if (offset < 0 || offset > _data.Length)
        {
            throw new InvalidDataException($"Font binary seek offset {offset} is out of bounds (length {_data.Length}).");
        }

        _position = offset;
    }

    public void Skip(int byteCount)
    {
        if (byteCount < 0 || _position + byteCount > _data.Length)
        {
            throw new InvalidDataException($"Unexpected end of TrueType font data while skipping {byteCount} bytes at offset {_position}.");
        }

        _position += byteCount;
    }

    public byte ReadByte()
    {
        EnsureAvailable(1);
        return _data[_position++];
    }

    public short ReadInt16()
    {
        EnsureAvailable(2);
        short value = BinaryPrimitives.ReadInt16BigEndian(_data.Slice(_position, 2));
        _position += 2;
        return value;
    }

    public ushort ReadUInt16()
    {
        EnsureAvailable(2);
        ushort value = BinaryPrimitives.ReadUInt16BigEndian(_data.Slice(_position, 2));
        _position += 2;
        return value;
    }

    public int ReadInt32()
    {
        EnsureAvailable(4);
        int value = BinaryPrimitives.ReadInt32BigEndian(_data.Slice(_position, 4));
        _position += 4;
        return value;
    }

    public uint ReadUInt32()
    {
        EnsureAvailable(4);
        uint value = BinaryPrimitives.ReadUInt32BigEndian(_data.Slice(_position, 4));
        _position += 4;
        return value;
    }

    public double ReadFixed16Dot16()
    {
        int raw = ReadInt32();
        return raw / 65536.0;
    }

    public string ReadTag()
    {
        EnsureAvailable(4);
        string tag = Encoding.ASCII.GetString(_data.Slice(_position, 4));
        _position += 4;
        return tag;
    }

    public ReadOnlySpan<byte> ReadBytes(int count)
    {
        if (count < 0)
        {
            throw new InvalidDataException($"Negative byte length {count} in TrueType font data.");
        }

        EnsureAvailable(count);
        ReadOnlySpan<byte> slice = _data.Slice(_position, count);
        _position += count;
        return slice;
    }

    public ushort ReadUInt16At(int offset)
    {
        if (offset < 0 || offset + 2 > _data.Length)
        {
            throw new InvalidDataException($"TrueType uint16 read at offset {offset} exceeds buffer length {_data.Length}.");
        }

        return BinaryPrimitives.ReadUInt16BigEndian(_data.Slice(offset, 2));
    }

    private readonly void EnsureAvailable(int count)
    {
        if (_position + count > _data.Length)
        {
            throw new InvalidDataException(
                $"Unexpected end of TrueType font data at offset {_position}: needed {count} bytes, only {_data.Length - _position} remaining.");
        }
    }
}
