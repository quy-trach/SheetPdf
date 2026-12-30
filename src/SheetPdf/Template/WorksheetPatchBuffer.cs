using System.Globalization;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

internal enum CellPatchKind : byte
{
    StyleOnly = 0,
    Blank = 1,
    SharedString = 2,
    Boolean = 3,
    Int64 = 4,
    Decimal = 5,
    Double = 6,
    OaDate = 7
}

internal struct CellPatch
{
    public int Column;
    public CellPatchKind Kind;
    public CellStyle? Style;
    public int ResolvedBase0Style;
    public long Int64OrSstValue;
    public decimal DecimalValue;
    public double DoubleValue;
}

/// <summary>
/// Compact, array-backed row cell buffer kept sorted in ascending column order with O(1) ascending append.
/// Avoids all per-cell <c>XElement</c>/<c>XAttribute</c> heap allocations on large dynamic writes.
/// </summary>
internal sealed class RowPatchBuffer
{
    private CellPatch[] _cells;
    private int _count;

    public RowPatchBuffer(int initialCapacity = 8)
    {
        _cells = initialCapacity > 0 ? new CellPatch[initialCapacity] : [];
    }

    public int Count => _count;

    public double? ExplicitHeight { get; set; }

    public ReadOnlySpan<CellPatch> Cells => _cells.AsSpan(0, _count);

    public ref CellPatch GetCellRef(int index) => ref _cells[index];

    public void SetCell(in CellPatch incoming, bool preserveExistingStyleWhenNull, DynamicStyleComposer styleComposer)
    {
        int col = incoming.Column;

        // O(1) fast path for ascending column writes (both row-major and column-major loops)
        if (_count == 0 || col > _cells[_count - 1].Column)
        {
            EnsureCapacity(_count + 1);
            _cells[_count++] = incoming;
            return;
        }

        if (col == _cells[_count - 1].Column)
        {
            MergeIntoSlot(ref _cells[_count - 1], in incoming, preserveExistingStyleWhenNull, styleComposer);
            return;
        }

        int idx = BinarySearchColumn(col);
        if (idx >= 0)
        {
            MergeIntoSlot(ref _cells[idx], in incoming, preserveExistingStyleWhenNull, styleComposer);
            return;
        }

        int insertAt = ~idx;
        EnsureCapacity(_count + 1);
        if (insertAt < _count)
        {
            Array.Copy(_cells, insertAt, _cells, insertAt + 1, _count - insertAt);
        }

        _cells[insertAt] = incoming;
        _count++;
    }

    public void ApplyStyleOnly(int column, CellStyle overlayStyle, DynamicStyleComposer styleComposer)
    {
        if (_count == 0 || column > _cells[_count - 1].Column)
        {
            EnsureCapacity(_count + 1);
            _cells[_count++] = new CellPatch
            {
                Column = column,
                Kind = CellPatchKind.StyleOnly,
                Style = overlayStyle,
                ResolvedBase0Style = styleComposer.ResolveStyle(0, overlayStyle)
            };
            return;
        }

        if (column == _cells[_count - 1].Column)
        {
            OverlayStyleOnSlot(ref _cells[_count - 1], overlayStyle, styleComposer);
            return;
        }

        int idx = BinarySearchColumn(column);
        if (idx >= 0)
        {
            OverlayStyleOnSlot(ref _cells[idx], overlayStyle, styleComposer);
            return;
        }

        int insertAt = ~idx;
        EnsureCapacity(_count + 1);
        if (insertAt < _count)
        {
            Array.Copy(_cells, insertAt, _cells, insertAt + 1, _count - insertAt);
        }

        _cells[insertAt] = new CellPatch
        {
            Column = column,
            Kind = CellPatchKind.StyleOnly,
            Style = overlayStyle,
            ResolvedBase0Style = styleComposer.ResolveStyle(0, overlayStyle)
        };
        _count++;
    }

    public bool TryGetCell(int column, out CellPatch patch)
    {
        int idx = BinarySearchColumn(column);
        if (idx >= 0)
        {
            patch = _cells[idx];
            return true;
        }

        patch = default;
        return false;
    }

    private static void MergeIntoSlot(
        ref CellPatch target,
        in CellPatch incoming,
        bool preserveExistingStyleWhenNull,
        DynamicStyleComposer styleComposer)
    {
        CellStyle? existingStyle = target.Style;
        int existingBase0 = target.ResolvedBase0Style;

        target = incoming;

        if (incoming.Style is null && preserveExistingStyleWhenNull)
        {
            target.Style = existingStyle;
            target.ResolvedBase0Style = existingBase0;
        }
        else if (incoming.Style is not null && existingStyle is not null)
        {
            CellStyle merged = CellStyle.Merge(existingStyle, incoming.Style);
            target.Style = merged;
            target.ResolvedBase0Style = styleComposer.ResolveStyle(0, merged);
        }
    }

    private static void OverlayStyleOnSlot(ref CellPatch target, CellStyle overlayStyle, DynamicStyleComposer styleComposer)
    {
        if (target.Style is null)
        {
            target.Style = overlayStyle;
            target.ResolvedBase0Style = styleComposer.ResolveStyle(0, overlayStyle);
        }
        else
        {
            CellStyle merged = CellStyle.Merge(target.Style, overlayStyle);
            target.Style = merged;
            target.ResolvedBase0Style = styleComposer.ResolveStyle(0, merged);
        }
    }

    private int BinarySearchColumn(int column)
    {
        int lo = 0;
        int hi = _count - 1;
        while (lo <= hi)
        {
            int mid = lo + ((hi - lo) >> 1);
            int midCol = _cells[mid].Column;
            if (midCol == column)
            {
                return mid;
            }

            if (midCol < column)
            {
                lo = mid + 1;
            }
            else
            {
                hi = mid - 1;
            }
        }

        return ~lo;
    }

    private void EnsureCapacity(int required)
    {
        if (_cells.Length >= required)
        {
            return;
        }

        int newCap = _cells.Length == 0 ? 8 : Math.Max(required, _cells.Length * 2);
        Array.Resize(ref _cells, newCap);
    }
}

/// <summary>
/// Sparse, DOM-free worksheet overlay storing dynamic cell values, cell styles, column widths,
/// and row heights for a single worksheet until streamed out on flush.
/// </summary>
internal sealed class WorksheetPatchBuffer
{
    private RowPatchBuffer?[] _rows = [];
    private int _maxActiveRow;

    public bool HasAnyCellPatches { get; private set; }

    public int MinPatchedRow { get; private set; } = int.MaxValue;

    public int MaxPatchedRow { get; private set; }

    public int MinPatchedCol { get; private set; } = int.MaxValue;

    public int MaxPatchedCol { get; private set; }

    public int MaxActiveRow => _maxActiveRow;

    public Dictionary<int, double> ColumnWidths { get; } = [];

    public SortedSet<int> HorizontalPageBreaks { get; } = [];

    public bool HasAnyChanges => HasAnyCellPatches || ColumnWidths.Count > 0 || HorizontalPageBreaks.Count > 0 || _maxActiveRow > 0;

    public RowPatchBuffer? GetRowOrNull(int row) =>
        row >= 1 && row <= _maxActiveRow && row < _rows.Length ? _rows[row] : null;

    public void SetCell(
        int row,
        int column,
        object? value,
        CellStyle? style,
        SharedStringTable sharedStrings,
        DynamicStyleComposer styleComposer,
        CultureInfo formatCulture)
    {
        RowPatchBuffer rowBuf = GetOrCreateRow(row);
        int base0Style = style is not null && style.HasAnyOverride
            ? styleComposer.ResolveStyle(0, style)
            : -1;

        CellPatch patch = BuildCellPatch(
            column,
            value,
            style is not null && style.HasAnyOverride ? style : null,
            base0Style,
            sharedStrings,
            formatCulture);

        rowBuf.SetCell(in patch, preserveExistingStyleWhenNull: true, styleComposer);
        RecordCellBounds(row, column);
    }

    public void SetRangeStyle(
        int startRow,
        int startCol,
        int endRow,
        int endCol,
        CellStyle style,
        DynamicStyleComposer styleComposer)
    {
        if (!style.HasAnyOverride)
        {
            return;
        }

        EnsureRowArrayCapacity(endRow);
        for (int r = startRow; r <= endRow; r++)
        {
            RowPatchBuffer rowBuf = GetOrCreateRow(r);
            for (int c = startCol; c <= endCol; c++)
            {
                rowBuf.ApplyStyleOnly(c, style, styleComposer);
            }
        }

        RecordBoundsRange(startRow, startCol, endRow, endCol);
    }

    public void SetColumnWidth(int column, double width)
    {
        ColumnWidths[column] = width;
    }

    public void SetRowHeight(int row, double heightPoints)
    {
        RowPatchBuffer rowBuf = GetOrCreateRow(row);
        rowBuf.ExplicitHeight = heightPoints;
    }

    public void AddHorizontalPageBreak(int afterRow)
    {
        HorizontalPageBreaks.Add(afterRow);
    }

    public bool ReplaceTextInSharedStrings(string oldValue, string newValue, SharedStringTable sharedStrings)
    {
        if (!HasAnyCellPatches)
        {
            return false;
        }

        bool modified = false;
        for (int r = 1; r <= _maxActiveRow; r++)
        {
            RowPatchBuffer? rowBuf = _rows[r];
            if (rowBuf is null || rowBuf.Count == 0)
            {
                continue;
            }

            for (int i = 0; i < rowBuf.Count; i++)
            {
                ref CellPatch cell = ref rowBuf.GetCellRef(i);
                if (cell.Kind != CellPatchKind.SharedString)
                {
                    continue;
                }

                int sstIdx = (int)cell.Int64OrSstValue;
                if (sstIdx < 0 || sstIdx >= sharedStrings.Count)
                {
                    continue;
                }

                SharedStringItem item = sharedStrings[sstIdx];
                if (!item.LogicalText.Contains(oldValue, StringComparison.Ordinal))
                {
                    continue;
                }

                SharedStringItem updated = RichTextReplacer.ReplaceLiteralText(item, oldValue, newValue);
                cell.Int64OrSstValue = updated.IsRichText
                    ? sharedStrings.AddItem(updated)
                    : sharedStrings.GetOrAddPlainString(updated.LogicalText);
                modified = true;
            }
        }

        return modified;
    }

    private RowPatchBuffer GetOrCreateRow(int row)
    {
        EnsureRowArrayCapacity(row);
        RowPatchBuffer? existing = _rows[row];
        if (existing is null)
        {
            existing = new RowPatchBuffer();
            _rows[row] = existing;
        }

        if (row > _maxActiveRow)
        {
            _maxActiveRow = row;
        }

        return existing;
    }

    private void EnsureRowArrayCapacity(int maxRow)
    {
        if (maxRow < _rows.Length)
        {
            return;
        }

        int newLength = _rows.Length == 0
            ? Math.Max(64, maxRow + 1)
            : Math.Max(maxRow + 1, _rows.Length * 2);
        Array.Resize(ref _rows, newLength);
    }

    private void RecordCellBounds(int row, int col)
    {
        HasAnyCellPatches = true;
        if (row < MinPatchedRow)
        {
            MinPatchedRow = row;
        }

        if (row > MaxPatchedRow)
        {
            MaxPatchedRow = row;
        }

        if (col < MinPatchedCol)
        {
            MinPatchedCol = col;
        }

        if (col > MaxPatchedCol)
        {
            MaxPatchedCol = col;
        }
    }

    private void RecordBoundsRange(int r1, int c1, int r2, int c2)
    {
        HasAnyCellPatches = true;
        if (r1 < MinPatchedRow)
        {
            MinPatchedRow = r1;
        }

        if (r2 > MaxPatchedRow)
        {
            MaxPatchedRow = r2;
        }

        if (c1 < MinPatchedCol)
        {
            MinPatchedCol = c1;
        }

        if (c2 > MaxPatchedCol)
        {
            MaxPatchedCol = c2;
        }
    }

    private static CellPatch BuildCellPatch(
        int column,
        object? value,
        CellStyle? style,
        int base0Style,
        SharedStringTable sharedStrings,
        CultureInfo formatCulture)
    {
        if (value is null)
        {
            return new CellPatch
            {
                Column = column,
                Kind = CellPatchKind.Blank,
                Style = style,
                ResolvedBase0Style = base0Style
            };
        }

        switch (value)
        {
            case SharedStringItem richItem:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.SharedString,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = sharedStrings.AddItem(richItem)
                };

            case string strVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.SharedString,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = sharedStrings.GetOrAddPlainString(SanitizeXmlString(strVal))
                };

            case bool boolVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Boolean,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = boolVal ? 1 : 0
                };

            case DateTime dtVal:
                return BuildDatePatch(column, dtVal, style, base0Style, sharedStrings, formatCulture);

            case DateTimeOffset dtoVal:
                return BuildDatePatch(column, dtoVal.DateTime, style, base0Style, sharedStrings, formatCulture);

            case DateOnly dateOnlyVal:
                return BuildDatePatch(column, dateOnlyVal.ToDateTime(TimeOnly.MinValue), style, base0Style, sharedStrings, formatCulture);

            case int intVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Int64,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = intVal
                };

            case long longVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Int64,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = longVal
                };

            case short shortVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Int64,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = shortVal
                };

            case byte byteVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Int64,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = byteVal
                };

            case sbyte sbyteVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Int64,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = sbyteVal
                };

            case ushort ushortVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Int64,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = ushortVal
                };

            case uint uintVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Int64,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = uintVal
                };

            case ulong ulongVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Decimal,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    DecimalValue = ulongVal
                };

            case decimal decVal:
                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Decimal,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    DecimalValue = decVal
                };

            case double dblVal:
                if (double.IsNaN(dblVal) || double.IsInfinity(dblVal))
                {
                    return new CellPatch
                    {
                        Column = column,
                        Kind = CellPatchKind.SharedString,
                        Style = style,
                        ResolvedBase0Style = base0Style,
                        Int64OrSstValue = sharedStrings.GetOrAddPlainString(dblVal.ToString(CultureInfo.InvariantCulture))
                    };
                }

                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Double,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    DoubleValue = dblVal
                };

            case float fltVal:
                if (float.IsNaN(fltVal) || float.IsInfinity(fltVal))
                {
                    return new CellPatch
                    {
                        Column = column,
                        Kind = CellPatchKind.SharedString,
                        Style = style,
                        ResolvedBase0Style = base0Style,
                        Int64OrSstValue = sharedStrings.GetOrAddPlainString(fltVal.ToString(CultureInfo.InvariantCulture))
                    };
                }

                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.Double,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    DoubleValue = fltVal
                };

            default:
            {
                string text = value is IFormattable formattable
                    ? formattable.ToString(null, formatCulture)
                    : Convert.ToString(value, formatCulture) ?? string.Empty;

                return new CellPatch
                {
                    Column = column,
                    Kind = CellPatchKind.SharedString,
                    Style = style,
                    ResolvedBase0Style = base0Style,
                    Int64OrSstValue = sharedStrings.GetOrAddPlainString(SanitizeXmlString(text))
                };
            }
        }
    }

    private static CellPatch BuildDatePatch(
        int column,
        DateTime dtVal,
        CellStyle? style,
        int base0Style,
        SharedStringTable sharedStrings,
        CultureInfo formatCulture)
    {
        if (dtVal.Year < 1900)
        {
            return new CellPatch
            {
                Column = column,
                Kind = CellPatchKind.SharedString,
                Style = style,
                ResolvedBase0Style = base0Style,
                Int64OrSstValue = sharedStrings.GetOrAddPlainString(dtVal.ToString("yyyy-MM-dd", formatCulture))
            };
        }

        return new CellPatch
        {
            Column = column,
            Kind = CellPatchKind.OaDate,
            Style = style,
            ResolvedBase0Style = base0Style,
            DoubleValue = dtVal.ToOADate()
        };
    }

    internal static string SanitizeXmlString(string text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return string.Empty;
        }

        for (int i = 0; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch < 0x20 && ch is not ('\t' or '\n' or '\r'))
            {
                return RemoveInvalidXmlControlChars(text, i);
            }
        }

        return text;
    }

    private static string RemoveInvalidXmlControlChars(string text, int firstInvalidIndex)
    {
        char[] buf = new char[text.Length];
        text.AsSpan(0, firstInvalidIndex).CopyTo(buf);
        int pos = firstInvalidIndex;
        for (int i = firstInvalidIndex + 1; i < text.Length; i++)
        {
            char ch = text[i];
            if (ch >= 0x20 || ch is '\t' or '\n' or '\r')
            {
                buf[pos++] = ch;
            }
        }

        return new string(buf, 0, pos);
    }
}
