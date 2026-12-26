namespace SheetPdf;

/// <summary>
/// Represents a rectangular range of Excel cells (e.g., <c>A1:F16</c> or <c>$A$1:$F$16</c>).
/// </summary>
public readonly record struct CellRange
{
    /// <summary>
    /// Initializes a new instance of the <see cref="CellRange"/> struct, normalizing top-left and bottom-right bounds.
    /// </summary>
    /// <param name="first">First corner address.</param>
    /// <param name="second">Opposite corner address.</param>
    public CellRange(CellAddress first, CellAddress second)
    {
        int minRow = Math.Min(first.Row, second.Row);
        int maxRow = Math.Max(first.Row, second.Row);
        int minCol = Math.Min(first.Column, second.Column);
        int maxCol = Math.Max(first.Column, second.Column);

        bool startColAbs = first.Column <= second.Column ? first.IsColumnAbsolute : second.IsColumnAbsolute;
        bool endColAbs = first.Column <= second.Column ? second.IsColumnAbsolute : first.IsColumnAbsolute;
        bool startRowAbs = first.Row <= second.Row ? first.IsRowAbsolute : second.IsRowAbsolute;
        bool endRowAbs = first.Row <= second.Row ? second.IsRowAbsolute : first.IsRowAbsolute;

        Start = new CellAddress(minRow, minCol, startColAbs, startRowAbs);
        End = new CellAddress(maxRow, maxCol, endColAbs, endRowAbs);
    }

    /// <summary>
    /// Gets the top-left cell address of the range.
    /// </summary>
    public CellAddress Start { get; }

    /// <summary>
    /// Gets the bottom-right cell address of the range.
    /// </summary>
    public CellAddress End { get; }

    /// <summary>
    /// Gets a value indicating whether both start and end bounds are valid initialized Excel coordinates.
    /// </summary>
    public bool IsValid => Start.IsValid && End.IsValid;

    /// <summary>
    /// Gets the number of rows spanned by this range, or <c>0</c> if uninitialized.
    /// </summary>
    public int RowCount => IsValid ? (End.Row - Start.Row) + 1 : 0;

    /// <summary>
    /// Gets the number of columns spanned by this range, or <c>0</c> if uninitialized.
    /// </summary>
    public int ColumnCount => IsValid ? (End.Column - Start.Column) + 1 : 0;

    /// <summary>
    /// Parses an Excel range string such as <c>A1:F16</c> or a single-cell range <c>B2</c>.
    /// </summary>
    /// <param name="range">The range expression.</param>
    /// <returns>The parsed <see cref="CellRange"/>.</returns>
    public static CellRange Parse(ReadOnlySpan<char> range)
    {
        if (!TryParse(range, out CellRange parsed))
        {
            throw new FormatException($"Invalid Excel cell range '{range.ToString()}'.");
        }

        return parsed;
    }

    /// <summary>
    /// Attempts to parse an Excel range string such as <c>A1:F16</c> or <c>B2</c>.
    /// </summary>
    /// <param name="range">The range expression.</param>
    /// <param name="result">When successful, receives the parsed <see cref="CellRange"/>.</param>
    /// <returns><see langword="true"/> if valid; otherwise <see langword="false"/>.</returns>
    public static bool TryParse(ReadOnlySpan<char> range, out CellRange result)
    {
        result = default;
        ReadOnlySpan<char> span = range.Trim();
        if (span.IsEmpty)
        {
            return false;
        }

        int colonIndex = span.IndexOf(':');
        if (colonIndex < 0)
        {
            if (!CellAddress.TryParse(span, out CellAddress single))
            {
                return false;
            }

            result = new CellRange(single, single);
            return true;
        }

        ReadOnlySpan<char> left = span[..colonIndex];
        ReadOnlySpan<char> right = span[(colonIndex + 1)..];
        if (right.IndexOf(':') >= 0)
        {
            return false;
        }

        if (!CellAddress.TryParse(left, out CellAddress start) ||
            !CellAddress.TryParse(right, out CellAddress end))
        {
            return false;
        }

        result = new CellRange(start, end);
        return true;
    }

    /// <summary>
    /// Determines whether the specified cell coordinate lies inside this range.
    /// </summary>
    /// <param name="address">Cell coordinate to test.</param>
    /// <returns><see langword="true"/> if inside; otherwise <see langword="false"/>.</returns>
    public bool Contains(CellAddress address) =>
        IsValid &&
        address.IsValid &&
        address.Row >= Start.Row &&
        address.Row <= End.Row &&
        address.Column >= Start.Column &&
        address.Column <= End.Column;

    /// <inheritdoc />
    public override string ToString()
    {
        if (!IsValid)
        {
            return string.Empty;
        }

        return Start.Row == End.Row && Start.Column == End.Column &&
               Start.IsColumnAbsolute == End.IsColumnAbsolute && Start.IsRowAbsolute == End.IsRowAbsolute
            ? Start.ToString()
            : string.Concat(Start.ToString(), ":", End.ToString());
    }
}
