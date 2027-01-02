using System.Globalization;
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
    private readonly Dictionary<(string SheetName, CellAddress Address), double?> _cache = [];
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
            double? evaluated = EvaluateCell(sheetName, address, depth + 1);
            return evaluated.HasValue || !string.IsNullOrEmpty(cell.RawText);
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
            return EvaluateCell(sheetName, address, depth + 1);
        }

        return cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime
            ? cell.NumericValue
            : null;
    }

    internal double? GetCellNumericForScalarRef(string sheetName, CellAddress address, int depth)
    {
        Dictionary<CellAddress, ParsedCell> cells = GetSheetCells(sheetName);
        if (!cells.TryGetValue(address, out ParsedCell? cell) ||
            (cell.Kind == OpenXmlCellKind.Empty && string.IsNullOrWhiteSpace(cell.Formula)))
        {
            // Blank cells evaluate to 0 in scalar Excel arithmetic (e.g., =A1*B1).
            return 0.0;
        }

        if (!string.IsNullOrWhiteSpace(cell.Formula))
        {
            return EvaluateCell(sheetName, address, depth + 1);
        }

        if (cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime && cell.NumericValue.HasValue)
        {
            return cell.NumericValue.Value;
        }

        if (cell.Kind == OpenXmlCellKind.Boolean && cell.BooleanValue.HasValue)
        {
            return cell.BooleanValue.Value ? 1.0 : 0.0;
        }

        if (cell.Kind == OpenXmlCellKind.Text &&
            double.TryParse(cell.RawText.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out double parsedTextNum))
        {
            return parsedTextNum;
        }

        return null;
    }

    private double? EvaluateCell(string sheetName, CellAddress address, int depth)
    {
        if (depth > MaxRecursionDepth)
        {
            return null;
        }

        // Normalize sheet name casing in the cache key so "Sheet1" and "SHEET1" share one entry.
        (string SheetName, CellAddress Address) key = (sheetName.ToUpperInvariant(), address);
        if (_cache.TryGetValue(key, out double? cached))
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
                _cache[key] = null;
                return null;
            }

            double? result;
            if (!string.IsNullOrWhiteSpace(cell.Formula))
            {
                result = EvaluateFormulaExpression(sheetName, cell.Formula, depth + 1);
                if (!result.HasValue && cell.NumericValue.HasValue && double.IsFinite(cell.NumericValue.Value))
                {
                    // Fallback to Excel's cached <v> for unsupported formulas (e.g., VLOOKUP/XLOOKUP).
                    result = cell.NumericValue.Value;
                }
            }
            else if (cell.Kind is OpenXmlCellKind.Number or OpenXmlCellKind.DateTime && cell.NumericValue.HasValue)
            {
                result = cell.NumericValue.Value;
            }
            else if (cell.Kind == OpenXmlCellKind.Boolean && cell.BooleanValue.HasValue)
            {
                result = cell.BooleanValue.Value ? 1.0 : 0.0;
            }
            else
            {
                result = null;
            }

            if (result.HasValue && !double.IsFinite(result.Value))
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

    private double? EvaluateFormulaExpression(string currentSheetName, string formula, int depth)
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
        double? value = parser.ParseExpression();
        if (!parser.IsAtEnd || !value.HasValue || !double.IsFinite(value.Value))
        {
            return null;
        }

        return value.Value;
    }
}
