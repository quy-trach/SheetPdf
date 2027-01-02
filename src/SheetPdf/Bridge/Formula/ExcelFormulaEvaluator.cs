using SheetPdf.OpenXml;

namespace SheetPdf.Bridge;

/// <summary>
/// Lightweight in-memory Excel formula evaluator supporting core arithmetic and aggregate functions
/// (<c>SUM</c>, <c>COUNT</c>, <c>COUNTA</c>, <c>AVERAGE</c>, <c>MIN</c>, <c>MAX</c>, <c>ROUND</c>,
/// <c>ROUNDUP</c>, <c>ROUNDDOWN</c>, <c>ABS</c>, <c>INT</c>, <c>MOD</c>, <c>PRODUCT</c>, <c>SUBTOTAL</c>,
/// <c>IF</c>, <c>IFERROR</c>), cell/range references, cross-sheet references, memoization, and
/// circular-reference protection.
/// Out-of-scope formulas return <see langword="null"/> so rendering falls back to cached <c>&lt;v&gt;</c> values.
/// </summary>
internal sealed class ExcelFormulaEvaluator
{
    private const int MaxRecursionDepth = 128;

    private readonly WorkbookStructure _workbook;
    private readonly Dictionary<string, WorksheetDescriptor> _sheetsByName;
    private readonly Dictionary<string, Dictionary<CellAddress, ParsedCell>> _cellsBySheet = new(StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<(string SheetName, CellAddress Address), FormulaValue?> _cache = [];
    private readonly HashSet<(string SheetName, CellAddress Address)> _evaluating = [];

    public ExcelFormulaEvaluator(WorkbookStructure workbook)
    {
        ArgumentNullException.ThrowIfNull(workbook);
        _workbook = workbook;
        _sheetsByName = new Dictionary<string, WorksheetDescriptor>(StringComparer.OrdinalIgnoreCase);
        foreach (WorksheetDescriptor sheet in workbook.Worksheets)
        {
            _sheetsByName[sheet.Name] = sheet;
        }
    }

    public double? TryEvaluate(WorksheetDescriptor worksheet, CellAddress address)
    {
        FormulaValue? value = TryEvaluateValue(worksheet, address);
        if (value is { } evaluated &&
            evaluated.Kind is FormulaValueKind.Number or FormulaValueKind.Boolean &&
            evaluated.TryGetNumber(out double number))
        {
            return number;
        }

        return null;
    }

    public FormulaValue? TryEvaluateValue(WorksheetDescriptor worksheet, CellAddress address)
    {
        ArgumentNullException.ThrowIfNull(worksheet);
        return EvaluateCell(worksheet.Name, address, depth: 0);
    }

    internal Dictionary<CellAddress, ParsedCell> GetSheetCells(string sheetName)
    {
        if (_cellsBySheet.TryGetValue(sheetName, out Dictionary<CellAddress, ParsedCell>? cells))
        {
            return cells;
        }

        if (!_sheetsByName.TryGetValue(sheetName, out WorksheetDescriptor? sheet))
        {
            cells = [];
            _cellsBySheet[sheetName] = cells;
            return cells;
        }

        cells = _workbook.ReadWorksheetCells(sheet);
        _cellsBySheet[sheetName] = cells;
        return cells;
    }

    internal bool IsCellNonEmpty(string sheetName, CellAddress address, int depth)
    {
        Dictionary<CellAddress, ParsedCell> cells = GetSheetCells(sheetName);
        if (!cells.TryGetValue(address, out ParsedCell? cell))
        {
            return false;
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula))
        {
            FormulaValue? evaluated = EvaluateCell(sheetName, address, depth + 1);
            return evaluated is { Kind: not FormulaValueKind.Empty } || !string.IsNullOrEmpty(cell.RawText);
        }

        return cell.Kind switch
        {
            OpenXmlCellKind.Empty => false,
            OpenXmlCellKind.Text => !string.IsNullOrEmpty(cell.RawText),
            _ => true
        };
    }

    internal double? TryGetCellNumericForAggregate(string sheetName, CellAddress address, int depth)
    {
        Dictionary<CellAddress, ParsedCell> cells = GetSheetCells(sheetName);
        if (!cells.TryGetValue(address, out ParsedCell? cell))
        {
            return null;
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula))
        {
            FormulaValue? evaluated = EvaluateCell(sheetName, address, depth + 1);
            return evaluated is { Kind: FormulaValueKind.Number } numVal && numVal.TryGetNumber(out double num)
                ? num
                : null;
        }

        return cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime
            ? cell.NumericValue
            : null;
    }

    internal FormulaValue? GetCellValueForScalarRef(string sheetName, CellAddress address, int depth)
    {
        Dictionary<CellAddress, ParsedCell> cells = GetSheetCells(sheetName);
        if (!cells.TryGetValue(address, out ParsedCell? cell) ||
            (cell.Kind == OpenXmlCellKind.Empty && string.IsNullOrWhiteSpace(cell.Formula)))
        {
            return FormulaValue.Empty;
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula))
        {
            return EvaluateCell(sheetName, address, depth + 1);
        }

        return ExtractLiteralCellValue(cell);
    }

    internal double? GetCellNumericForScalarRef(string sheetName, CellAddress address, int depth)
    {
        FormulaValue? value = GetCellValueForScalarRef(sheetName, address, depth);
        return value is { } evaluated && evaluated.TryGetNumber(out double number)
            ? number
            : null;
    }

    private FormulaValue? EvaluateCell(string sheetName, CellAddress address, int depth)
    {
        if (depth > MaxRecursionDepth)
        {
            return null;
        }

        // Normalize sheet name casing in the cache key so "Sheet1" and "SHEET1" share one entry.
        (string SheetName, CellAddress Address) key = (sheetName.ToUpperInvariant(), address);
        if (_cache.TryGetValue(key, out FormulaValue? cached))
        {
            return cached;
        }

        if (!_evaluating.Add(key))
        {
            // Break circular reference cleanly without overflowing the call stack.
            return null;
        }

        try
        {
            Dictionary<CellAddress, ParsedCell> sheetCells = GetSheetCells(sheetName);
            if (!sheetCells.TryGetValue(address, out ParsedCell? cell))
            {
                _cache[key] = FormulaValue.Empty;
                return FormulaValue.Empty;
            }

            FormulaValue? result;
            if (!string.IsNullOrWhiteSpace(cell.Formula))
            {
                result = EvaluateFormulaExpression(sheetName, cell.Formula, depth + 1);
                if (!result.HasValue)
                {
                    // Fallback to Excel's cached XML value for unsupported formulas (e.g., VLOOKUP/XLOOKUP).
                    result = ExtractCachedFormulaFallback(cell);
                }
            }
            else
            {
                result = ExtractLiteralCellValue(cell);
            }

            if (result is { Kind: FormulaValueKind.Number } numResult && !double.IsFinite(numResult.NumberValue))
            {
                result = null;
            }

            _cache[key] = result;
            return result;
        }
        finally
        {
            _evaluating.Remove(key);
        }
    }

    private static FormulaValue? ExtractLiteralCellValue(ParsedCell cell)
    {
        if (cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime &&
            cell.NumericValue.HasValue &&
            double.IsFinite(cell.NumericValue.Value))
        {
            return FormulaValue.FromNumber(cell.NumericValue.Value);
        }

        if (cell.Kind == OpenXmlCellKind.Boolean && cell.BooleanValue.HasValue)
        {
            return FormulaValue.FromBoolean(cell.BooleanValue.Value);
        }

        if (cell.Kind == OpenXmlCellKind.Text)
        {
            return FormulaValue.FromText(cell.RawText);
        }

        if (cell.Kind == OpenXmlCellKind.Empty)
        {
            return FormulaValue.Empty;
        }

        return null;
    }

    private static FormulaValue? ExtractCachedFormulaFallback(ParsedCell cell)
    {
        if (cell.NumericValue.HasValue && double.IsFinite(cell.NumericValue.Value))
        {
            return FormulaValue.FromNumber(cell.NumericValue.Value);
        }

        if (cell.Kind == OpenXmlCellKind.Boolean && cell.BooleanValue.HasValue)
        {
            return FormulaValue.FromBoolean(cell.BooleanValue.Value);
        }

        if (cell.Kind == OpenXmlCellKind.Text && !string.IsNullOrEmpty(cell.RawText))
        {
            return FormulaValue.FromText(cell.RawText);
        }

        return null;
    }

    private FormulaValue? EvaluateFormulaExpression(string currentSheetName, string formula, int depth)
    {
        if (depth > MaxRecursionDepth || string.IsNullOrWhiteSpace(formula))
        {
            return null;
        }

        string trimmed = formula.Trim();
        if (trimmed.StartsWith('='))
        {
            trimmed = trimmed[1..].TrimStart();
        }

        if (trimmed.Length == 0)
        {
            return null;
        }

        List<FormulaToken>? tokens = FormulaLexer.Tokenize(trimmed);
        if (tokens is null || tokens.Count == 0)
        {
            return null;
        }

        FormulaParser parser = new(this, currentSheetName, tokens, depth);
        FormulaValue? value = parser.ParseExpression();
        if (!parser.IsAtEnd || !value.HasValue)
        {
            return null;
        }

        if (value.Value.Kind == FormulaValueKind.Number && !double.IsFinite(value.Value.NumberValue))
        {
            return null;
        }

        return value.Value;
    }
}
