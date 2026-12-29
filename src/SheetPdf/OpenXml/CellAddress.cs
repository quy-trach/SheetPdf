using System.Globalization;

namespace SheetPdf;

/// <summary>
/// Represents a 1-based Excel cell coordinate (e.g., <c>A1</c>, <c>$F$10</c>, <c>AA25</c>).
/// </summary>
public readonly record struct CellAddress : IComparable<CellAddress>
{
    /// <summary>
    /// Maximum 1-based row index supported by OpenXML (<c>1,048,576</c>).
    /// </summary>
    public const int MaxRow = 1_048_576;

    /// <summary>
    /// Maximum 1-based column index supported by OpenXML (<c>16,384</c>, column <c>XFD</c>).
    /// </summary>
    public const int MaxColumn = 16_384;

    private static readonly string[] CachedColumnNames = BuildColumnNameCache(702);

    private static string[] BuildColumnNameCache(int count)
    {
        string[] cache = new string[count + 1];
        cache[0] = string.Empty;
        Span<char> buffer = stackalloc char[3];
        for (int col = 1; col <= count; col++)
        {
            int pos = buffer.Length;
            int current = col;
            while (current > 0)
            {
                current--;
                pos--;
                buffer[pos] = (char)('A' + (current % 26));
                current /= 26;
            }

            cache[col] = new string(buffer[pos..]);
        }

        return cache;
    }

    /// <summary>
    /// Initializes a new instance of the <see cref="CellAddress"/> struct.
    /// </summary>
    /// <param name="row">1-based row index (<c>1..1048576</c>).</param>
    /// <param name="column">1-based column index (<c>1..16384</c>).</param>
    /// <param name="isColumnAbsolute">Whether the column reference is prefixed with <c>$</c>.</param>
    /// <param name="isRowAbsolute">Whether the row reference is prefixed with <c>$</c>.</param>
    public CellAddress(int row, int column, bool isColumnAbsolute = false, bool isRowAbsolute = false)
    {
        if (row < 1 || row > MaxRow)
        {
            throw new ArgumentOutOfRangeException(nameof(row), row, "Excel row must be between 1 and 1,048,576.");
        }

        if (column < 1 || column > MaxColumn)
        {
            throw new ArgumentOutOfRangeException(nameof(column), column, "Excel column must be between 1 and 16,384.");
        }

        Row = row;
        Column = column;
        IsColumnAbsolute = isColumnAbsolute;
        IsRowAbsolute = isRowAbsolute;
    }

    /// <summary>
    /// Gets the 1-based row index.
    /// </summary>
    public int Row { get; }

    /// <summary>
    /// Gets the 1-based column index.
    /// </summary>
    public int Column { get; }

    /// <summary>
    /// Gets a value indicating whether the column is fixed with <c>$</c>.
    /// </summary>
    public bool IsColumnAbsolute { get; }

    /// <summary>
    /// Gets a value indicating whether the row is fixed with <c>$</c>.
    /// </summary>
    public bool IsRowAbsolute { get; }

    /// <summary>
    /// Gets a value indicating whether this cell address represents a valid initialized 1-based Excel coordinate.
    /// </summary>
    public bool IsValid => Row is >= 1 and <= MaxRow && Column is >= 1 and <= MaxColumn;

    /// <summary>
    /// Gets the uppercase Excel column letters (e.g., <c>A</c>, <c>Z</c>, <c>AA</c>), or an empty string if uninitialized.
    /// </summary>
    public string ColumnName => IsValid ? ColumnIndexToName(Column) : string.Empty;

    /// <summary>
    /// Converts a 1-based column index into uppercase Excel column letters.
    /// </summary>
    /// <param name="column">1-based column index (<c>1..16384</c>).</param>
    /// <returns>Uppercase column letters such as <c>A</c> or <c>XFD</c>.</returns>
    public static string ColumnIndexToName(int column)
    {
        if (column < 1 || column > MaxColumn)
        {
            throw new ArgumentOutOfRangeException(nameof(column), column, "Excel column must be between 1 and 16,384.");
        }

        if (column < CachedColumnNames.Length)
        {
            return CachedColumnNames[column];
        }

        Span<char> buffer = stackalloc char[3];
        int pos = buffer.Length;
        int current = column;

        while (current > 0)
        {
            current--;
            pos--;
            buffer[pos] = (char)('A' + (current % 26));
            current /= 26;
        }

        return new string(buffer[pos..]);
    }

    internal static int WriteRelativeAddress(Span<char> destination, int row, int column)
    {
        int written = 0;
        if ((uint)column < (uint)CachedColumnNames.Length)
        {
            string colName = CachedColumnNames[column];
            colName.AsSpan().CopyTo(destination);
            written = colName.Length;
        }
        else
        {
            Span<char> colBuf = stackalloc char[3];
            int pos = colBuf.Length;
            int current = column;
            while (current > 0)
            {
                current--;
                pos--;
                colBuf[pos] = (char)('A' + (current % 26));
                current /= 26;
            }

            ReadOnlySpan<char> colSlice = colBuf[pos..];
            colSlice.CopyTo(destination);
            written = colSlice.Length;
        }

        if (!row.TryFormat(destination[written..], out int rowLen, provider: CultureInfo.InvariantCulture))
        {
            throw new InvalidOperationException("Destination buffer is too small for cell address.");
        }

        return written + rowLen;
    }

    /// <summary>
    /// Converts Excel column letters (case-insensitive) into a 1-based column index.
    /// </summary>
    /// <param name="columnName">Column letters such as <c>A</c>, <c>aa</c>, or <c>XFD</c>.</param>
    /// <returns>1-based column index.</returns>
    public static int ColumnNameToIndex(ReadOnlySpan<char> columnName)
    {
        if (!TryColumnNameToIndex(columnName, out int index))
        {
            throw new FormatException($"Invalid Excel column name '{columnName.ToString()}'.");
        }

        return index;
    }

    /// <summary>
    /// Attempts to convert Excel column letters into a 1-based column index.
    /// </summary>
    /// <param name="columnName">Column letters to parse.</param>
    /// <param name="column">When successful, receives the 1-based column index.</param>
    /// <returns><see langword="true"/> if valid; otherwise <see langword="false"/>.</returns>
    public static bool TryColumnNameToIndex(ReadOnlySpan<char> columnName, out int column)
    {
        column = 0;
        if (columnName.IsEmpty || columnName.Length > 3)
        {
            return false;
        }

        int acc = 0;
        foreach (char ch in columnName)
        {
            char upper = ch is >= 'a' and <= 'z' ? (char)(ch - ('a' - 'A')) : ch;
            if (upper is < 'A' or > 'Z')
            {
                return false;
            }

            acc = (acc * 26) + (upper - 'A' + 1);
        }

        if (acc < 1 || acc > MaxColumn)
        {
            return false;
        }

        column = acc;
        return true;
    }

    /// <summary>
    /// Parses an Excel cell reference such as <c>B2</c> or <c>$F$10</c>.
    /// </summary>
    /// <param name="address">The cell reference text.</param>
    /// <returns>The parsed <see cref="CellAddress"/>.</returns>
    public static CellAddress Parse(ReadOnlySpan<char> address)
    {
        if (!TryParse(address, out CellAddress parsed))
        {
            throw new FormatException($"Invalid Excel cell address '{address.ToString()}'.");
        }

        return parsed;
    }

    /// <summary>
    /// Attempts to parse an Excel cell reference such as <c>B2</c> or <c>$F$10</c>.
    /// </summary>
    /// <param name="address">The cell reference text.</param>
    /// <param name="result">When successful, receives the parsed <see cref="CellAddress"/>.</param>
    /// <returns><see langword="true"/> if valid; otherwise <see langword="false"/>.</returns>
    public static bool TryParse(ReadOnlySpan<char> address, out CellAddress result)
    {
        result = default;
        ReadOnlySpan<char> span = address.Trim();
        if (span.Length < 2)
        {
            return false;
        }

        int i = 0;
        bool colAbs = false;
        if (span[i] == '$')
        {
            colAbs = true;
            i++;
        }

        int colStart = i;
        while (i < span.Length && ((span[i] >= 'A' && span[i] <= 'Z') || (span[i] >= 'a' && span[i] <= 'z')))
        {
            i++;
        }

        ReadOnlySpan<char> colSpan = span[colStart..i];
        if (!TryColumnNameToIndex(colSpan, out int column))
        {
            return false;
        }

        bool rowAbs = false;
        if (i < span.Length && span[i] == '$')
        {
            rowAbs = true;
            i++;
        }

        ReadOnlySpan<char> rowSpan = span[i..];
        if (rowSpan.IsEmpty || rowSpan[0] == '0')
        {
            return false;
        }

        if (!int.TryParse(rowSpan, NumberStyles.None, CultureInfo.InvariantCulture, out int row))
        {
            return false;
        }

        if (row < 1 || row > MaxRow)
        {
            return false;
        }

        result = new CellAddress(row, column, colAbs, rowAbs);
        return true;
    }

    /// <summary>
    /// Returns a new address shifted vertically by <paramref name="rowDelta"/>.
    /// </summary>
    /// <param name="rowDelta">Signed row offset.</param>
    /// <param name="shiftAbsolute">If <see langword="false"/>, leaves <c>$</c>-pinned rows unchanged.</param>
    /// <returns>The shifted <see cref="CellAddress"/>.</returns>
    public CellAddress ShiftRow(int rowDelta, bool shiftAbsolute = false)
    {
        if (rowDelta == 0 || (IsRowAbsolute && !shiftAbsolute))
        {
            return this;
        }

        return new CellAddress(Row + rowDelta, Column, IsColumnAbsolute, IsRowAbsolute);
    }

    /// <summary>
    /// Compares two cell addresses in row-major order (Row, then Column).
    /// </summary>
    /// <param name="other">Other address to compare.</param>
    /// <returns>Signed comparison value.</returns>
    public int CompareTo(CellAddress other)
    {
        int rowCmp = Row.CompareTo(other.Row);
        return rowCmp != 0 ? rowCmp : Column.CompareTo(other.Column);
    }

    /// <summary>
    /// Determines whether <paramref name="left"/> precedes <paramref name="right"/> in row-major order.
    /// </summary>
    /// <param name="left">Left operand.</param>
    /// <param name="right">Right operand.</param>
    /// <returns><see langword="true"/> if <paramref name="left"/> precedes <paramref name="right"/>.</returns>
    public static bool operator <(CellAddress left, CellAddress right) => left.CompareTo(right) < 0;

    /// <summary>
    /// Determines whether <paramref name="left"/> precedes or equals <paramref name="right"/> in row-major order.
    /// </summary>
    /// <param name="left">Left operand.</param>
    /// <param name="right">Right operand.</param>
    /// <returns><see langword="true"/> if <paramref name="left"/> precedes or equals <paramref name="right"/>.</returns>
    public static bool operator <=(CellAddress left, CellAddress right) => left.CompareTo(right) <= 0;

    /// <summary>
    /// Determines whether <paramref name="left"/> follows <paramref name="right"/> in row-major order.
    /// </summary>
    /// <param name="left">Left operand.</param>
    /// <param name="right">Right operand.</param>
    /// <returns><see langword="true"/> if <paramref name="left"/> follows <paramref name="right"/>.</returns>
    public static bool operator >(CellAddress left, CellAddress right) => left.CompareTo(right) > 0;

    /// <summary>
    /// Determines whether <paramref name="left"/> follows or equals <paramref name="right"/> in row-major order.
    /// </summary>
    /// <param name="left">Left operand.</param>
    /// <param name="right">Right operand.</param>
    /// <returns><see langword="true"/> if <paramref name="left"/> follows or equals <paramref name="right"/>.</returns>
    public static bool operator >=(CellAddress left, CellAddress right) => left.CompareTo(right) >= 0;

    /// <summary>
    /// Formats the cell address without <c>$</c> markers (e.g., <c>F10</c>), or an empty string if uninitialized.
    /// </summary>
    /// <returns>Relative A1 notation string.</returns>
    public string ToRelativeString() =>
        IsValid
            ? string.Concat(ColumnName, Row.ToString(CultureInfo.InvariantCulture))
            : string.Empty;

    /// <inheritdoc />
    public override string ToString()
    {
        if (!IsValid)
        {
            return string.Empty;
        }

        string colPrefix = IsColumnAbsolute ? "$" : string.Empty;
        string rowPrefix = IsRowAbsolute ? "$" : string.Empty;
        return string.Concat(colPrefix, ColumnName, rowPrefix, Row.ToString(CultureInfo.InvariantCulture));
    }
}
