using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Records a completed row-expansion operation on a worksheet so workbook defined names
/// and cross-sheet formula references stay synchronized.
/// </summary>
internal readonly record struct RowShiftOperation(
    string SheetName,
    int TemplateRow,
    int ItemCount,
    int Delta,
    bool IsBlockShift = false);

/// <summary>
/// Expands repeating table rows (<c>{{Items.Field}}</c> / <c>{{Items.$index}}</c>) inside an OpenXML worksheet
/// and shifts downstream cell coordinates, formulas, merged cells, sheet dimensions, drawing anchors,
/// and workbook <c>Print_Area</c> / defined names.
/// </summary>
internal static class TableRowRepeater
{
    public static List<RowShiftOperation> ExpandWorksheetTables(
        XlsxPackage package,
        WorksheetDescriptor sheet,
        XDocument sheetDoc,
        object? rootModel,
        TemplateOptions options,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer,
        HashSet<XElement> processedRows,
        out bool sheetModified)
    {
        sheetModified = false;
        List<RowShiftOperation> operations = [];

        XElement? root = sheetDoc.Root;
        if (root is null)
        {
            return operations;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
        XElement? sheetData = root.Element(ns + "sheetData");
        if (sheetData is null)
        {
            return operations;
        }

        bool sharedFormulaspreExpanded = false;
        XName rowName = ns + "row";
        List<XElement> currentRows = sheetData.Elements(rowName).ToList();
        int scanIndex = 0;

        while (scanIndex < currentRows.Count)
        {
            XElement candidateRow = currentRows[scanIndex];
            if (processedRows.Contains(candidateRow))
            {
                scanIndex++;
                continue;
            }

            if (!TryDetectRepeatingCollectionOnRow(
                    candidateRow,
                    ns,
                    rootModel,
                    options,
                    sharedStrings,
                    out string? collectionName,
                    out List<object?>? items,
                    out bool skipKeepPlaceholder))
            {
                scanIndex++;
                continue;
            }

            if (skipKeepPlaceholder || collectionName is null || items is null)
            {
                processedRows.Add(candidateRow);
                scanIndex++;
                continue;
            }

            if (!sharedFormulaspreExpanded)
            {
                MaterializeSharedFormulas(sheetData, ns);
                sharedFormulaspreExpanded = true;
            }

            int templateRowNumber = ParseRowNumber(candidateRow, scanIndex + 1);
            int itemCount = items.Count;
            int delta = (itemCount == 0 && options.EmptyCollectionBehavior == EmptyCollectionBehavior.KeepBlankRow)
                ? 0
                : itemCount - 1;

            // 1. Rewrite non-template formulas across the entire sheet BEFORE replacing candidateRow.
            RewriteNonTemplateRowFormulas(sheetData, ns, candidateRow, sheet.Name, templateRowNumber, itemCount, options.EmptyCollectionBehavior);

            if (itemCount == 0)
            {
                if (options.EmptyCollectionBehavior == EmptyCollectionBehavior.KeepBlankRow)
                {
                    ClearRowValuesAndFormulasKeepStyles(candidateRow, ns);
                    processedRows.Add(candidateRow);
                    scanIndex++;
                }
                else
                {
                    candidateRow.Remove();
                    ShiftDownstreamRowElements(sheetData, ns, templateRowNumber, delta: -1);
                }
            }
            else
            {
                if (delta != 0)
                {
                    ShiftDownstreamRowElements(sheetData, ns, templateRowNumber, delta);
                }

                TemplateRowPlan rowPlan = BuildTemplateRowPlan(candidateRow, ns, options, sharedStrings);
                List<XElement> expandedRows = new(itemCount);
                for (int k = 0; k < itemCount; k++)
                {
                    XElement clonedRow = BuildBoundItemRow(
                        rowPlan,
                        ns,
                        sheet.Name,
                        templateRowNumber,
                        k,
                        delta,
                        collectionName,
                        items[k],
                        rootModel,
                        options,
                        sharedStrings,
                        styles,
                        styleComposer);

                    expandedRows.Add(clonedRow);
                    processedRows.Add(clonedRow);
                }

                candidateRow.ReplaceWith(expandedRows);
                scanIndex += itemCount;
            }

            // 2. Synchronize <mergeCells>, <dimension>, <autoFilter>/<conditionalFormatting>/<dataValidations>/<hyperlinks>, and linked drawing*.xml anchors
            UpdateMergeCells(root, ns, templateRowNumber, itemCount, options.EmptyCollectionBehavior);
            UpdateWorksheetDimension(root, sheetData, ns, templateRowNumber, delta);
            UpdateAuxiliaryWorksheetRanges(package, sheet.PartPath, root, ns, templateRowNumber, itemCount, options.EmptyCollectionBehavior, delta);

            if (delta != 0)
            {
                ShiftWorksheetDrawings(package, sheet.PartPath, root, templateRowNumber, delta);
            }

            operations.Add(new RowShiftOperation(sheet.Name, templateRowNumber, itemCount, delta));
            sheetModified = true;
            currentRows = sheetData.Elements(rowName).ToList();
        }

        return operations;
    }

    public static void ApplyWorkbookAndCrossSheetUpdates(
        XlsxPackage package,
        WorkbookStructure workbook,
        Dictionary<string, XDocument> dirtySheetDocs,
        IReadOnlyList<RowShiftOperation> operations,
        EmptyCollectionBehavior emptyBehavior)
    {
        if (operations.Count == 0)
        {
            return;
        }

        // 1. Update workbook.xml <definedNames> (_xlnm.Print_Area, _xlnm.Print_Titles, named ranges)
        XDocument? workbookDoc = package.LoadPartXml(workbook.WorkbookPartPath);
        if (workbookDoc?.Root is not null)
        {
            XNamespace wbNs = OpenXmlNamespaces.GetSpreadsheetNamespace(workbookDoc.Root);
            XElement? definedNames = workbookDoc.Root.Element(wbNs + "definedNames");
            if (definedNames is not null)
            {
                bool wbModified = false;
                foreach (XElement defName in definedNames.Elements(wbNs + "definedName"))
                {
                    string original = defName.Value;
                    string current = original;

                    foreach (RowShiftOperation op in operations)
                    {
                        if (op.Delta != 0)
                        {
                            current = FormulaShifter.ShiftDefinedNameFormula(current, op.SheetName, op.TemplateRow, op.Delta);
                        }
                    }

                    if (!string.Equals(current, original, StringComparison.Ordinal))
                    {
                        defName.Value = current;
                        wbModified = true;
                    }
                }

                if (wbModified)
                {
                    package.SetPartXml(workbook.WorkbookPartPath, workbookDoc);
                }
            }
        }

        // 2. Update cross-sheet formulas (e.g., Summary sheet containing =SUM(Invoice!F10:F10))
        foreach (WorksheetDescriptor otherSheet in workbook.Worksheets)
        {
            List<RowShiftOperation> externalOps = operations
                .Where(op => !string.Equals(op.SheetName, otherSheet.Name, StringComparison.OrdinalIgnoreCase) &&
                             (op.Delta != 0 || (op.ItemCount == 0 && emptyBehavior == EmptyCollectionBehavior.RemoveRow)))
                .ToList();

            if (externalOps.Count == 0)
            {
                continue;
            }

            if (!dirtySheetDocs.TryGetValue(otherSheet.PartPath, out XDocument? otherDoc))
            {
                otherDoc = package.LoadPartXml(otherSheet.PartPath, preserveWhitespace: true);
            }

            XElement? otherRoot = otherDoc?.Root;
            if (otherDoc is null || otherRoot is null)
            {
                continue;
            }

            XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(otherRoot);
            XElement? sheetData = otherRoot.Element(ns + "sheetData");
            if (sheetData is null)
            {
                continue;
            }

            MaterializeSharedFormulas(sheetData, ns);

            bool modified = false;
            foreach (XElement rowEl in sheetData.Elements(ns + "row"))
            {
                foreach (XElement cellEl in rowEl.Elements(ns + "c"))
                {
                    XElement? fEl = cellEl.Element(ns + "f");
                    if (fEl is null || string.IsNullOrEmpty(fEl.Value))
                    {
                        continue;
                    }

                    string origFormula = fEl.Value;
                    string updatedFormula = origFormula;
                    foreach (RowShiftOperation op in externalOps)
                    {
                        updatedFormula = op.IsBlockShift
                            ? FormulaShifter.ShiftRowsInRange(
                                updatedFormula,
                                op.SheetName,
                                op.TemplateRow + 1,
                                CellAddress.MaxRow,
                                op.Delta,
                                isCurrentSheet: false)
                            : FormulaShifter.ShiftWorksheetFormula(
                                updatedFormula,
                                op.SheetName,
                                isTargetSheet: false,
                                op.TemplateRow,
                                op.ItemCount,
                                emptyBehavior);
                    }

                    if (!string.Equals(updatedFormula, origFormula, StringComparison.Ordinal))
                    {
                        fEl.Value = updatedFormula;
                        StripStaleFormulaCacheOnCell(cellEl, ns);
                        modified = true;
                    }
                }
            }

            if (modified)
            {
                dirtySheetDocs[otherSheet.PartPath] = otherDoc;
            }
        }
    }

    private static bool TryDetectRepeatingCollectionOnRow(
        XElement rowEl,
        XNamespace ns,
        object? rootModel,
        TemplateOptions options,
        SharedStringTable sharedStrings,
        out string? collectionName,
        out List<object?>? items,
        out bool skipKeepPlaceholder)
    {
        collectionName = null;
        items = null;
        skipKeepPlaceholder = false;

        string? detectedRoot = null;
        PlaceholderToken firstCollectionToken = default;

        foreach (XElement cellEl in rowEl.Elements(ns + "c"))
        {
            if (!TryReadCellText(cellEl, ns, sharedStrings, out SharedStringItem? textItem) || textItem is null)
            {
                continue;
            }

            List<PlaceholderToken> tokens = PlaceholderParser.ParseTokens(textItem.LogicalText, options.AllowSmartMarkers);
            foreach (PlaceholderToken token in tokens)
            {
                if (!DataBinder.IsRepeatingCollectionRoot(rootModel, token.Path))
                {
                    continue;
                }

                int dot = token.Path.IndexOf('.', StringComparison.Ordinal);
                string candidateRoot = token.Path[..dot].Trim();

                if (detectedRoot is null)
                {
                    detectedRoot = candidateRoot;
                    firstCollectionToken = token;
                }
                else if (!string.Equals(detectedRoot, candidateRoot, StringComparison.OrdinalIgnoreCase))
                {
                    int rowNum = ParseRowNumber(rowEl, 0);
                    throw new TemplateBindingException(
                        $"Row {rowNum.ToString(CultureInfo.InvariantCulture)} references multiple repeating collections ('{detectedRoot}' and '{candidateRoot}') on the same row.");
                }
            }
        }

        if (detectedRoot is null)
        {
            return false;
        }

        collectionName = detectedRoot;
        if (DataBinder.TryResolveRepeatingCollection(rootModel, detectedRoot, out List<object?> resolvedItems, out bool memberFound))
        {
            items = resolvedItems;
            return true;
        }

        // Collection was recognized via .$index or .$value, but property was missing on rootModel
        if (!memberFound)
        {
            switch (options.MissingPropertyBehavior)
            {
                case MissingPropertyBehavior.Throw:
                    throw new TemplateBindingException(
                        $"Placeholder '{firstCollectionToken.RawToken}' could not resolve repeating collection '{detectedRoot}'.");

                case MissingPropertyBehavior.KeepPlaceholder:
                    skipKeepPlaceholder = true;
                    return true;

                default:
                    items = [];
                    return true;
            }
        }

        return false;
    }

    private sealed record TemplateRowPlan(
        List<XAttribute> RowAttributesWithoutR,
        TemplateCellPlan[] Cells);

    private sealed record TemplateCellPlan(
        int Column,
        string? StyleAttrValue,
        XElement SourceCell,
        bool HasFormula,
        string? RawFormula,
        bool HasNonFormulaExtraAttributes,
        SharedStringItem? SourceTextItem,
        List<PlaceholderToken>? Tokens,
        bool IsSinglePurePlaceholder);

    private static TemplateRowPlan BuildTemplateRowPlan(
        XElement templateRow,
        XNamespace ns,
        TemplateOptions options,
        SharedStringTable sharedStrings)
    {
        List<XAttribute> rowAttrs = [];
        foreach (XAttribute attr in templateRow.Attributes())
        {
            if (attr.Name.Namespace == XNamespace.None && string.Equals(attr.Name.LocalName, "r", StringComparison.Ordinal))
            {
                continue;
            }

            rowAttrs.Add(attr);
        }

        List<TemplateCellPlan> cells = [];
        XName cName = ns + "c";
        XName fName = ns + "f";
        int fallbackCol = 1;

        foreach (XElement cellEl in templateRow.Elements(cName))
        {
            string? rAttr = cellEl.Attribute("r")?.Value;
            int colIndex = (!string.IsNullOrEmpty(rAttr) && CellAddress.TryParse(rAttr, out CellAddress origAddr))
                ? origAddr.Column
                : fallbackCol;
            fallbackCol = colIndex + 1;

            string? sAttr = cellEl.Attribute("s")?.Value;
            bool hasExtraAttrs = false;
            foreach (XAttribute a in cellEl.Attributes())
            {
                if (a.Name.Namespace != XNamespace.None ||
                    (!string.Equals(a.Name.LocalName, "r", StringComparison.Ordinal) &&
                     !string.Equals(a.Name.LocalName, "s", StringComparison.Ordinal) &&
                     !string.Equals(a.Name.LocalName, "t", StringComparison.Ordinal)))
                {
                    hasExtraAttrs = true;
                    break;
                }
            }

            XElement? fEl = cellEl.Element(fName);
            if (fEl is not null)
            {
                cells.Add(new TemplateCellPlan(
                    colIndex,
                    sAttr,
                    cellEl,
                    HasFormula: true,
                    RawFormula: fEl.Value,
                    HasNonFormulaExtraAttributes: hasExtraAttrs,
                    SourceTextItem: null,
                    Tokens: null,
                    IsSinglePurePlaceholder: false));
                continue;
            }

            if (TryReadCellText(cellEl, ns, sharedStrings, out SharedStringItem? sourceItem) && sourceItem is not null)
            {
                List<PlaceholderToken> tokens = PlaceholderParser.ParseTokens(sourceItem.LogicalText, options.AllowSmartMarkers);
                if (tokens.Count > 0)
                {
                    bool isPure = PlaceholderParser.IsSinglePurePlaceholder(sourceItem.LogicalText, tokens);
                    cells.Add(new TemplateCellPlan(
                        colIndex,
                        sAttr,
                        cellEl,
                        HasFormula: false,
                        RawFormula: null,
                        HasNonFormulaExtraAttributes: hasExtraAttrs,
                        SourceTextItem: sourceItem,
                        Tokens: tokens,
                        IsSinglePurePlaceholder: isPure));
                    continue;
                }
            }

            cells.Add(new TemplateCellPlan(
                colIndex,
                sAttr,
                cellEl,
                HasFormula: false,
                RawFormula: null,
                HasNonFormulaExtraAttributes: hasExtraAttrs,
                SourceTextItem: null,
                Tokens: null,
                IsSinglePurePlaceholder: false));
        }

        return new TemplateRowPlan(rowAttrs, cells.ToArray());
    }

    private static XElement BuildBoundItemRow(
        TemplateRowPlan plan,
        XNamespace ns,
        string sheetName,
        int templateRowNumber,
        int itemOffset,
        int totalDelta,
        string collectionName,
        object? currentItem,
        object? rootModel,
        TemplateOptions options,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        int targetRowNumber = templateRowNumber + itemOffset;
        XElement rowEl = new(ns + "row", new XAttribute("r", targetRowNumber.ToString(CultureInfo.InvariantCulture)));
        for (int a = 0; a < plan.RowAttributesWithoutR.Count; a++)
        {
            XAttribute attr = plan.RowAttributesWithoutR[a];
            rowEl.Add(new XAttribute(attr.Name, attr.Value));
        }

        XName cName = ns + "c";
        XName fName = ns + "f";
        Span<char> addrBuf = stackalloc char[16];

        for (int i = 0; i < plan.Cells.Length; i++)
        {
            TemplateCellPlan cellPlan = plan.Cells[i];
            int addrLen = CellAddress.WriteRelativeAddress(addrBuf, targetRowNumber, cellPlan.Column);
            string targetRef = new(addrBuf[..addrLen]);

            // 1. Intra-row formula cell
            if (cellPlan.HasFormula)
            {
                XElement clonedCell = new(cellPlan.SourceCell);
                clonedCell.SetAttributeValue("r", targetRef);
                XElement? fEl = clonedCell.Element(fName);
                if (fEl is not null)
                {
                    fEl.Attribute("t")?.Remove();
                    fEl.Attribute("ref")?.Remove();
                    fEl.Attribute("si")?.Remove();

                    if (!string.IsNullOrEmpty(cellPlan.RawFormula))
                    {
                        fEl.Value = FormulaShifter.ShiftIntraRowFormula(
                            cellPlan.RawFormula,
                            sheetName,
                            templateRowNumber,
                            itemOffset,
                            totalDelta);
                    }
                }

                StripStaleFormulaCacheOnCell(clonedCell, ns);
                rowEl.Add(clonedCell);
                continue;
            }

            // 2. Static cell (no placeholders, no formulas) -> clone directly with updated coordinate
            if (cellPlan.Tokens is null || cellPlan.SourceTextItem is null)
            {
                XElement clonedStatic = new(cellPlan.SourceCell);
                clonedStatic.SetAttributeValue("r", targetRef);
                rowEl.Add(clonedStatic);
                continue;
            }

            // 3. Pure single-placeholder cell -> construct fresh cell directly without cloning/removing stale <v>
            if (cellPlan.IsSinglePurePlaceholder)
            {
                PlaceholderToken single = cellPlan.Tokens[0];
                if (TryResolveItemOrOuterToken(
                        single,
                        collectionName,
                        currentItem,
                        itemOffset,
                        rootModel,
                        options,
                        out object? resolvedVal,
                        out bool keepOriginal))
                {
                    if (keepOriginal)
                    {
                        XElement kept = new(cellPlan.SourceCell);
                        kept.SetAttributeValue("r", targetRef);
                        rowEl.Add(kept);
                        continue;
                    }

                    XElement cellEl = CreateFreshCellElement(cName, targetRef, cellPlan);
                    WorksheetMutator.WriteTypedValue(
                        cellEl,
                        resolvedVal,
                        sharedStrings,
                        styles,
                        styleComposer,
                        options.FormatCulture);
                    rowEl.Add(cellEl);
                    continue;
                }

                XElement unresolved = new(cellPlan.SourceCell);
                unresolved.SetAttributeValue("r", targetRef);
                rowEl.Add(unresolved);
                continue;
            }

            // 4. Mixed-text, multi-placeholder, or formatted placeholder
            List<(PlaceholderToken Token, string Replacement)> replacements = new(cellPlan.Tokens.Count);
            for (int t = 0; t < cellPlan.Tokens.Count; t++)
            {
                PlaceholderToken token = cellPlan.Tokens[t];
                if (TryResolveItemOrOuterToken(
                        token,
                        collectionName,
                        currentItem,
                        itemOffset,
                        rootModel,
                        options,
                        out object? rawVal,
                        out bool keepOriginal) &&
                    !keepOriginal)
                {
                    string formatted = FormatTokenText(rawVal, token, options);
                    replacements.Add((token, formatted));
                }
            }

            if (replacements.Count > 0)
            {
                SharedStringItem updated = RichTextReplacer.ReplacePlaceholders(cellPlan.SourceTextItem, replacements);
                object toWrite = updated.IsRichText ? updated : updated.LogicalText;
                XElement cellEl = CreateFreshCellElement(cName, targetRef, cellPlan);
                WorksheetMutator.WriteTypedValue(
                    cellEl,
                    toWrite,
                    sharedStrings,
                    styles,
                    styleComposer,
                    options.FormatCulture);
                rowEl.Add(cellEl);
            }
            else
            {
                XElement untouched = new(cellPlan.SourceCell);
                untouched.SetAttributeValue("r", targetRef);
                rowEl.Add(untouched);
            }
        }

        return rowEl;
    }

    private static XElement CreateFreshCellElement(XName cName, string targetRef, TemplateCellPlan plan)
    {
        if (!plan.HasNonFormulaExtraAttributes)
        {
            return plan.StyleAttrValue is not null
                ? new XElement(cName, new XAttribute("r", targetRef), new XAttribute("s", plan.StyleAttrValue))
                : new XElement(cName, new XAttribute("r", targetRef));
        }

        XElement cell = new(cName, new XAttribute("r", targetRef));
        foreach (XAttribute attr in plan.SourceCell.Attributes())
        {
            if (attr.Name.Namespace == XNamespace.None &&
                (string.Equals(attr.Name.LocalName, "r", StringComparison.Ordinal) ||
                 string.Equals(attr.Name.LocalName, "t", StringComparison.Ordinal)))
            {
                continue;
            }

            cell.Add(new XAttribute(attr.Name, attr.Value));
        }

        return cell;
    }

    private static bool TryResolveItemOrOuterToken(
        PlaceholderToken token,
        string collectionName,
        object? currentItem,
        int itemOffset,
        object? rootModel,
        TemplateOptions options,
        out object? resolvedValue,
        out bool keepOriginal)
    {
        keepOriginal = false;
        resolvedValue = null;

        int dotIndex = token.Path.IndexOf('.', StringComparison.Ordinal);
        if (dotIndex > 0)
        {
            string prefix = token.Path[..dotIndex].Trim();
            if (string.Equals(prefix, collectionName, StringComparison.OrdinalIgnoreCase))
            {
                string tail = token.Path[(dotIndex + 1)..].Trim();

                if (string.Equals(tail, "$index", StringComparison.OrdinalIgnoreCase))
                {
                    resolvedValue = itemOffset + 1;
                    return true;
                }

                if (string.Equals(tail, "$value", StringComparison.OrdinalIgnoreCase))
                {
                    resolvedValue = currentItem;
                    return true;
                }

                if (currentItem is null)
                {
                    resolvedValue = null;
                    return true;
                }

                if (DataBinder.TryResolvePath(currentItem, tail, out resolvedValue))
                {
                    return true;
                }

                return HandleMissingToken(token, options, out resolvedValue, out keepOriginal);
            }
        }

        if (DataBinder.TryResolvePath(rootModel, token.Path, out resolvedValue))
        {
            return true;
        }

        return HandleMissingToken(token, options, out resolvedValue, out keepOriginal);
    }

    private static bool HandleMissingToken(
        PlaceholderToken token,
        TemplateOptions options,
        out object? resolvedValue,
        out bool keepOriginal)
    {
        resolvedValue = null;
        keepOriginal = false;

        switch (options.MissingPropertyBehavior)
        {
            case MissingPropertyBehavior.KeepPlaceholder:
                keepOriginal = true;
                return true;

            case MissingPropertyBehavior.Throw:
                throw new TemplateBindingException(
                    $"Placeholder '{token.RawToken}' could not resolve property path '{token.Path}'.");

            default:
                return true;
        }
    }

    private static string FormatTokenText(object? value, PlaceholderToken token, TemplateOptions options)
    {
        if (token.HasFormatter)
        {
            if (!options.TryGetFormatter(token.FormatterName!, out ITemplateFormatter? formatter) || formatter is null)
            {
                throw new TemplateBindingException(
                    $"Unknown template formatter '{token.FormatterName}' in placeholder '{token.RawToken}'.");
            }

            return formatter.Format(value, token.FormatterArgument, options.FormatCulture);
        }

        if (value is null)
        {
            return string.Empty;
        }

        return value is IFormattable formattable
            ? formattable.ToString(null, options.FormatCulture)
            : Convert.ToString(value, options.FormatCulture) ?? string.Empty;
    }

    internal static void MaterializeSharedFormulas(XElement sheetData, XNamespace ns)
    {
        XName rowName = ns + "row";
        XName cName = ns + "c";
        XName fName = ns + "f";

        Dictionary<string, (CellAddress MasterAddress, string MasterFormula)> masters = new(StringComparer.Ordinal);
        bool hasAnyShared = false;

        // Pass 1: Discover shared formula masters (<f t="shared" si="..." ref="...">...</f>)
        foreach (XElement rowEl in sheetData.Elements(rowName))
        {
            int fallbackRow = ParseRowNumber(rowEl, 1);
            int fallbackCol = 1;

            foreach (XElement cellEl in rowEl.Elements(cName))
            {
                string? rAttr = cellEl.Attribute("r")?.Value;
                CellAddress cellAddr = (!string.IsNullOrEmpty(rAttr) && CellAddress.TryParse(rAttr, out CellAddress parsedAddr))
                    ? parsedAddr
                    : new CellAddress(fallbackRow, fallbackCol);
                fallbackCol = cellAddr.Column + 1;

                XElement? fEl = cellEl.Element(fName);
                if (fEl is null || !string.Equals(fEl.Attribute("t")?.Value, "shared", StringComparison.Ordinal))
                {
                    continue;
                }

                hasAnyShared = true;
                string? si = fEl.Attribute("si")?.Value;
                if (!string.IsNullOrEmpty(si) && !string.IsNullOrEmpty(fEl.Value))
                {
                    masters[si] = (cellAddr, fEl.Value);
                }
            }
        }

        if (!hasAnyShared)
        {
            return;
        }

        // Pass 2: Materialize every shared formula cell into an explicit standalone <f> expression
        foreach (XElement rowEl in sheetData.Elements(rowName))
        {
            int fallbackRow = ParseRowNumber(rowEl, 1);
            int fallbackCol = 1;

            foreach (XElement cellEl in rowEl.Elements(cName))
            {
                string? rAttr = cellEl.Attribute("r")?.Value;
                CellAddress cellAddr = (!string.IsNullOrEmpty(rAttr) && CellAddress.TryParse(rAttr, out CellAddress parsedAddr))
                    ? parsedAddr
                    : new CellAddress(fallbackRow, fallbackCol);
                fallbackCol = cellAddr.Column + 1;

                XElement? fEl = cellEl.Element(fName);
                if (fEl is null || !string.Equals(fEl.Attribute("t")?.Value, "shared", StringComparison.Ordinal))
                {
                    continue;
                }

                string? si = fEl.Attribute("si")?.Value;
                if (string.IsNullOrEmpty(fEl.Value) &&
                    !string.IsNullOrEmpty(si) &&
                    masters.TryGetValue(si, out (CellAddress MasterAddress, string MasterFormula) master))
                {
                    int rowDiff = cellAddr.Row - master.MasterAddress.Row;
                    int colDiff = cellAddr.Column - master.MasterAddress.Column;
                    fEl.Value = FormulaShifter.OffsetSharedFormula(master.MasterFormula, rowDiff, colDiff);
                }

                fEl.Attribute("t")?.Remove();
                fEl.Attribute("ref")?.Remove();
                fEl.Attribute("si")?.Remove();
            }
        }
    }

    private static void RewriteNonTemplateRowFormulas(
        XElement sheetData,
        XNamespace ns,
        XElement templateRowElement,
        string sheetName,
        int templateRowNumber,
        int itemCount,
        EmptyCollectionBehavior emptyBehavior)
    {
        foreach (XElement rowEl in sheetData.Elements(ns + "row"))
        {
            if (ReferenceEquals(rowEl, templateRowElement))
            {
                continue;
            }

            foreach (XElement cellEl in rowEl.Elements(ns + "c"))
            {
                XElement? fEl = cellEl.Element(ns + "f");
                if (fEl is null || string.IsNullOrEmpty(fEl.Value))
                {
                    continue;
                }

                string updated = FormulaShifter.ShiftWorksheetFormula(
                    fEl.Value,
                    sheetName,
                    isTargetSheet: true,
                    templateRowNumber,
                    itemCount,
                    emptyBehavior);

                if (!string.Equals(updated, fEl.Value, StringComparison.Ordinal))
                {
                    fEl.Value = updated;
                }

                StripStaleFormulaCacheOnCell(cellEl, ns);
            }
        }
    }

    private static void ClearRowValuesAndFormulasKeepStyles(XElement rowEl, XNamespace ns)
    {
        foreach (XElement cellEl in rowEl.Elements(ns + "c"))
        {
            cellEl.Attribute("t")?.Remove();
            cellEl.Elements(ns + "f").Remove();
            cellEl.Elements(ns + "v").Remove();
            cellEl.Elements(ns + "is").Remove();
        }
    }

    private static void ShiftDownstreamRowElements(XElement sheetData, XNamespace ns, int templateRowNumber, int delta)
    {
        XName rowName = ns + "row";
        XName cName = ns + "c";

        foreach (XElement rowEl in sheetData.Elements(rowName))
        {
            int currentRow = ParseRowNumber(rowEl, 0);
            if (currentRow <= templateRowNumber)
            {
                continue;
            }

            int shiftedRow = currentRow + delta;
            rowEl.SetAttributeValue("r", shiftedRow.ToString(CultureInfo.InvariantCulture));

            foreach (XElement cellEl in rowEl.Elements(cName))
            {
                string? rAttr = cellEl.Attribute("r")?.Value;
                if (!string.IsNullOrEmpty(rAttr) && CellAddress.TryParse(rAttr, out CellAddress addr))
                {
                    cellEl.SetAttributeValue("r", new CellAddress(shiftedRow, addr.Column).ToRelativeString());
                }
            }
        }
    }

    private static void UpdateMergeCells(
        XElement worksheetRoot,
        XNamespace ns,
        int templateRow,
        int itemCount,
        EmptyCollectionBehavior emptyBehavior)
    {
        XElement? mergeCellsEl = worksheetRoot.Element(ns + "mergeCells");
        if (mergeCellsEl is null)
        {
            return;
        }

        XName mergeCellName = ns + "mergeCell";
        List<XElement> existingMerges = mergeCellsEl.Elements(mergeCellName).ToList();
        if (existingMerges.Count == 0)
        {
            mergeCellsEl.Remove();
            return;
        }

        int delta = (itemCount == 0 && emptyBehavior == EmptyCollectionBehavior.KeepBlankRow)
            ? 0
            : itemCount - 1;

        List<XElement> updatedMerges = new(existingMerges.Count + Math.Max(0, delta));

        foreach (XElement mergeEl in existingMerges)
        {
            string? refAttr = mergeEl.Attribute("ref")?.Value;
            if (string.IsNullOrEmpty(refAttr) || !CellRange.TryParse(refAttr, out CellRange range))
            {
                updatedMerges.Add(mergeEl);
                continue;
            }

            // 1. Strictly above templateRow -> untouched
            if (range.End.Row < templateRow)
            {
                updatedMerges.Add(mergeEl);
                continue;
            }

            // 2. Intra-row horizontal merge on templateRow -> duplicate across all repeated rows
            if (range.Start.Row == templateRow && range.End.Row == templateRow)
            {
                if (itemCount == 0)
                {
                    if (emptyBehavior == EmptyCollectionBehavior.KeepBlankRow)
                    {
                        updatedMerges.Add(mergeEl);
                    }
                }
                else
                {
                    for (int k = 0; k < itemCount; k++)
                    {
                        int r = templateRow + k;
                        CellRange dupRange = new(
                            new CellAddress(r, range.Start.Column),
                            new CellAddress(r, range.End.Column));
                        updatedMerges.Add(new XElement(mergeCellName, new XAttribute("ref", dupRange.ToString())));
                    }
                }

                continue;
            }

            // 3. Strictly below templateRow -> shift both endpoints by delta
            if (range.Start.Row > templateRow)
            {
                if (delta == 0)
                {
                    updatedMerges.Add(mergeEl);
                }
                else
                {
                    CellRange shifted = new(
                        new CellAddress(range.Start.Row + delta, range.Start.Column),
                        new CellAddress(range.End.Row + delta, range.End.Column));
                    updatedMerges.Add(new XElement(mergeCellName, new XAttribute("ref", shifted.ToString())));
                }

                continue;
            }

            // 4. Vertical/block merge spanning across templateRow (Start.Row <= templateRow && End.Row >= templateRow)
            int newEndRow = range.End.Row + delta;
            if (newEndRow < range.Start.Row)
            {
                continue;
            }

            // Excel rejects single-cell <mergeCell ref="A10:A10"/>
            if (range.Start.Row == newEndRow && range.Start.Column == range.End.Column)
            {
                continue;
            }

            CellRange expanded = new(
                new CellAddress(range.Start.Row, range.Start.Column),
                new CellAddress(newEndRow, range.End.Column));
            updatedMerges.Add(new XElement(mergeCellName, new XAttribute("ref", expanded.ToString())));
        }

        if (updatedMerges.Count == 0)
        {
            mergeCellsEl.Remove();
            return;
        }

        mergeCellsEl.ReplaceNodes(updatedMerges);
        mergeCellsEl.SetAttributeValue("count", updatedMerges.Count.ToString(CultureInfo.InvariantCulture));
    }

    private static void UpdateWorksheetDimension(
        XElement worksheetRoot,
        XElement sheetData,
        XNamespace ns,
        int templateRow,
        int delta)
    {
        XElement? dimEl = worksheetRoot.Element(ns + "dimension");
        if (dimEl is null)
        {
            return;
        }

        string? refText = dimEl.Attribute("ref")?.Value;
        if (string.IsNullOrEmpty(refText) || !CellRange.TryParse(refText, out CellRange dimRange))
        {
            return;
        }

        int minRow = dimRange.Start.Row > templateRow
            ? Math.Max(1, dimRange.Start.Row + delta)
            : dimRange.Start.Row;
        int minCol = dimRange.Start.Column;
        int maxCol = dimRange.End.Column;
        int maxRow = dimRange.End.Row >= templateRow
            ? Math.Max(minRow, dimRange.End.Row + delta)
            : dimRange.End.Row;

        // Ensure actual rows/cells fit within the updated dimension bounds
        foreach (XElement rowEl in sheetData.Elements(ns + "row"))
        {
            int r = ParseRowNumber(rowEl, 0);
            if (r > 0)
            {
                minRow = Math.Min(minRow, r);
                maxRow = Math.Max(maxRow, r);
            }

            foreach (XElement cellEl in rowEl.Elements(ns + "c"))
            {
                string? cellRef = cellEl.Attribute("r")?.Value;
                if (!string.IsNullOrEmpty(cellRef) && CellAddress.TryParse(cellRef, out CellAddress addr))
                {
                    minCol = Math.Min(minCol, addr.Column);
                    maxCol = Math.Max(maxCol, addr.Column);
                }
            }
        }

        CellRange updated = new(new CellAddress(minRow, minCol), new CellAddress(maxRow, maxCol));
        dimEl.SetAttributeValue("ref", updated.ToString());
    }

    internal static void UpdateAuxiliaryWorksheetRanges(
        XlsxPackage package,
        string sheetPartPath,
        XElement worksheetRoot,
        XNamespace ns,
        int templateRow,
        int itemCount,
        EmptyCollectionBehavior emptyBehavior,
        int delta,
        bool shiftRowBreaks = true)
    {
        if (delta == 0 && !(itemCount == 0 && emptyBehavior == EmptyCollectionBehavior.RemoveRow))
        {
            return;
        }

        // 1. <autoFilter ref="A6:F7"/>
        XElement? autoFilterEl = worksheetRoot.Element(ns + "autoFilter");
        string? autoFilterRef = autoFilterEl?.Attribute("ref")?.Value;
        if (autoFilterEl is not null && !string.IsNullOrEmpty(autoFilterRef))
        {
            if (TryShiftWorksheetRangeToken(autoFilterRef, templateRow, itemCount, emptyBehavior, delta, out string? newFilterRef))
            {
                if (newFilterRef is null)
                {
                    autoFilterEl.Remove();
                }
                else
                {
                    autoFilterEl.SetAttributeValue("ref", newFilterRef);
                }
            }
        }

        // 2. <conditionalFormatting sqref="F10:F10 D10:D10">
        foreach (XElement cfEl in worksheetRoot.Elements(ns + "conditionalFormatting").ToList())
        {
            UpdateSqrefAttribute(cfEl, templateRow, itemCount, emptyBehavior, delta);
        }

        // 3. <dataValidations count="..."><dataValidation sqref="C10:C10"/></dataValidations>
        XElement? dvsEl = worksheetRoot.Element(ns + "dataValidations");
        if (dvsEl is not null)
        {
            foreach (XElement dvEl in dvsEl.Elements(ns + "dataValidation").ToList())
            {
                UpdateSqrefAttribute(dvEl, templateRow, itemCount, emptyBehavior, delta);
            }

            int remainingDv = dvsEl.Elements(ns + "dataValidation").Count();
            if (remainingDv == 0)
            {
                dvsEl.Remove();
            }
            else
            {
                dvsEl.SetAttributeValue("count", remainingDv.ToString(CultureInfo.InvariantCulture));
            }
        }

        // 3b. <rowBreaks><brk id="..." .../></rowBreaks>
        XElement? rowBreaksEl = shiftRowBreaks ? worksheetRoot.Element(ns + "rowBreaks") : null;
        if (rowBreaksEl is not null && delta != 0)
        {
            List<XElement> shiftedBreaks = [];
            int manualCount = 0;
            foreach (XElement brkEl in rowBreaksEl.Elements(ns + "brk"))
            {
                string? idVal = brkEl.Attribute("id")?.Value;
                if (!int.TryParse(idVal, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) || id < 1)
                {
                    continue;
                }

                int newId = id >= templateRow ? id + delta : id;
                if (newId < 1)
                {
                    continue;
                }

                brkEl.SetAttributeValue("id", newId.ToString(CultureInfo.InvariantCulture));
                shiftedBreaks.Add(brkEl);

                string? man = brkEl.Attribute("man")?.Value;
                if (string.Equals(man, "1", StringComparison.Ordinal) ||
                    string.Equals(man, "true", StringComparison.OrdinalIgnoreCase))
                {
                    manualCount++;
                }
            }

            if (shiftedBreaks.Count == 0)
            {
                rowBreaksEl.Remove();
            }
            else
            {
                rowBreaksEl.ReplaceNodes(shiftedBreaks);
                rowBreaksEl.SetAttributeValue("count", shiftedBreaks.Count.ToString(CultureInfo.InvariantCulture));
                rowBreaksEl.SetAttributeValue("manualBreakCount", manualCount.ToString(CultureInfo.InvariantCulture));
            }
        }

        // 4. <hyperlinks><hyperlink ref="A16" r:id="..."/></hyperlinks>
        XElement? hyperlinksEl = worksheetRoot.Element(ns + "hyperlinks");
        if (hyperlinksEl is not null)
        {
            List<string> removedRelIds = [];
            foreach (XElement hlEl in hyperlinksEl.Elements(ns + "hyperlink").ToList())
            {
                string? hlRef = hlEl.Attribute("ref")?.Value;
                if (string.IsNullOrEmpty(hlRef))
                {
                    continue;
                }

                if (TryShiftWorksheetRangeToken(hlRef, templateRow, itemCount, emptyBehavior, delta, out string? newHlRef))
                {
                    if (newHlRef is null)
                    {
                        string? rId = OpenXmlNamespaces.GetRelationshipId(hlEl);
                        if (!string.IsNullOrEmpty(rId))
                        {
                            removedRelIds.Add(rId);
                        }

                        hlEl.Remove();
                    }
                    else
                    {
                        hlEl.SetAttributeValue("ref", newHlRef);
                    }
                }
            }

            HashSet<string> stillUsedRelIds = hyperlinksEl
                .Elements(ns + "hyperlink")
                .Select(h => OpenXmlNamespaces.GetRelationshipId(h))
                .Where(id => !string.IsNullOrEmpty(id))
                .ToHashSet(StringComparer.Ordinal)!;

            if (!hyperlinksEl.Elements(ns + "hyperlink").Any())
            {
                hyperlinksEl.Remove();
            }

            if (removedRelIds.Count > 0)
            {
                PruneOrphanedHyperlinkRelationships(package, sheetPartPath, removedRelIds, stillUsedRelIds);
            }
        }
    }

    private static void PruneOrphanedHyperlinkRelationships(
        XlsxPackage package,
        string sheetPartPath,
        IReadOnlyList<string> candidateRelIds,
        HashSet<string> stillUsedRelIds)
    {
        string relsPath = XlsxPackage.GetRelsPathForPart(sheetPartPath);
        XDocument? relsDoc = package.LoadPartXml(relsPath);
        if (relsDoc?.Root is null)
        {
            return;
        }

        XNamespace pkgRelNs = OpenXmlNamespaces.PackageRelationships;
        bool modified = false;

        foreach (string relId in candidateRelIds)
        {
            if (stillUsedRelIds.Contains(relId))
            {
                continue;
            }

            List<XElement> matches = relsDoc.Root
                .Elements(pkgRelNs + "Relationship")
                .Where(r => string.Equals(r.Attribute("Id")?.Value, relId, StringComparison.Ordinal) &&
                            OpenXmlNamespaces.IsOfficeRelationshipType(r.Attribute("Type")?.Value, "hyperlink"))
                .ToList();

            foreach (XElement match in matches)
            {
                match.Remove();
                modified = true;
            }
        }

        if (modified)
        {
            package.SetPartXml(relsPath, relsDoc);
        }
    }

    private static void UpdateSqrefAttribute(
        XElement element,
        int templateRow,
        int itemCount,
        EmptyCollectionBehavior emptyBehavior,
        int delta)
    {
        string? sqref = element.Attribute("sqref")?.Value;
        if (string.IsNullOrWhiteSpace(sqref))
        {
            return;
        }

        string[] tokens = sqref.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        List<string> updatedTokens = new(tokens.Length);
        bool changed = false;

        foreach (string token in tokens)
        {
            if (TryShiftWorksheetRangeToken(token, templateRow, itemCount, emptyBehavior, delta, out string? shifted))
            {
                changed = true;
                if (shifted is not null)
                {
                    updatedTokens.Add(shifted);
                }
            }
            else
            {
                updatedTokens.Add(token);
            }
        }

        if (!changed)
        {
            return;
        }

        if (updatedTokens.Count == 0)
        {
            element.Remove();
        }
        else
        {
            element.SetAttributeValue("sqref", string.Join(' ', updatedTokens));
        }
    }

    private static bool TryShiftWorksheetRangeToken(
        string token,
        int templateRow,
        int itemCount,
        EmptyCollectionBehavior emptyBehavior,
        int delta,
        out string? updatedToken)
    {
        updatedToken = token;
        if (!CellRange.TryParse(token, out CellRange range) || range.End.Row < templateRow)
        {
            return false;
        }

        if (itemCount == 0 && emptyBehavior == EmptyCollectionBehavior.RemoveRow &&
            range.Start.Row == templateRow && range.End.Row == templateRow)
        {
            updatedToken = null;
            return true;
        }

        int newStartRow = range.Start.Row > templateRow
            ? Math.Max(1, range.Start.Row + delta)
            : range.Start.Row;

        int newEndRow = range.End.Row >= templateRow
            ? Math.Max(newStartRow, range.End.Row + delta)
            : range.End.Row;

        CellRange shifted = new(
            new CellAddress(newStartRow, range.Start.Column, range.Start.IsColumnAbsolute, range.Start.IsRowAbsolute),
            new CellAddress(newEndRow, range.End.Column, range.End.IsColumnAbsolute, range.End.IsRowAbsolute));

        updatedToken = shifted.ToString();
        return !string.Equals(updatedToken, token, StringComparison.Ordinal);
    }

    internal static void ShiftWorksheetDrawings(
        XlsxPackage package,
        string sheetPartPath,
        XElement worksheetRoot,
        int templateRowOneBased,
        int delta)
    {
        string relsPath = XlsxPackage.GetRelsPathForPart(sheetPartPath);
        Dictionary<string, (string Type, string TargetPartPath)> rels = WorkbookStructure.LoadRelationships(package, relsPath);
        if (rels.Count == 0)
        {
            return;
        }

        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(worksheetRoot);
        foreach (XElement drawingRefEl in worksheetRoot.Elements(ns + "drawing"))
        {
            string? rId = OpenXmlNamespaces.GetRelationshipId(drawingRefEl);
            if (string.IsNullOrEmpty(rId) || !rels.TryGetValue(rId, out (string Type, string TargetPartPath) rel))
            {
                continue;
            }

            if (!OpenXmlNamespaces.IsOfficeRelationshipType(rel.Type, "drawing"))
            {
                continue;
            }

            XDocument? drawingDoc = package.LoadPartXml(rel.TargetPartPath);
            XElement? drawingRoot = drawingDoc?.Root;
            if (drawingDoc is null || drawingRoot is null)
            {
                continue;
            }

            XNamespace xdr = drawingRoot.Name.Namespace;
            bool drawingModified = false;

            foreach (XElement anchor in drawingRoot.Elements())
            {
                string localName = anchor.Name.LocalName;
                if (!string.Equals(localName, "twoCellAnchor", StringComparison.Ordinal) &&
                    !string.Equals(localName, "oneCellAnchor", StringComparison.Ordinal))
                {
                    continue;
                }

                XElement? fromRowEl = anchor.Element(xdr + "from")?.Element(xdr + "row");
                if (fromRowEl is null ||
                    !int.TryParse(fromRowEl.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBasedFromRow))
                {
                    continue;
                }

                int oneBasedFromRow = zeroBasedFromRow + 1;
                XElement? toRowEl = anchor.Element(xdr + "to")?.Element(xdr + "row");

                if (oneBasedFromRow > templateRowOneBased)
                {
                    int newFromZeroBased = Math.Max(0, zeroBasedFromRow + delta);
                    fromRowEl.Value = newFromZeroBased.ToString(CultureInfo.InvariantCulture);
                    drawingModified = true;

                    if (toRowEl is not null &&
                        int.TryParse(toRowEl.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBasedToRow))
                    {
                        int newToZeroBased = Math.Max(newFromZeroBased, zeroBasedToRow + delta);
                        toRowEl.Value = newToZeroBased.ToString(CultureInfo.InvariantCulture);
                    }
                }
                else if (string.Equals(localName, "twoCellAnchor", StringComparison.Ordinal) &&
                         toRowEl is not null &&
                         int.TryParse(toRowEl.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zeroBasedToRow))
                {
                    string? editAs = anchor.Attribute("editAs")?.Value;
                    bool movesAndSizesWithCells = string.IsNullOrEmpty(editAs) ||
                                                  string.Equals(editAs, "twoCell", StringComparison.OrdinalIgnoreCase);

                    int oneBasedToRow = zeroBasedToRow + 1;
                    if (movesAndSizesWithCells && oneBasedToRow >= templateRowOneBased)
                    {
                        int newToZeroBased = Math.Max(zeroBasedFromRow, zeroBasedToRow + delta);
                        toRowEl.Value = newToZeroBased.ToString(CultureInfo.InvariantCulture);
                        drawingModified = true;
                    }
                }
            }

            if (drawingModified)
            {
                package.SetPartXml(rel.TargetPartPath, drawingDoc);
            }
        }
    }

    private static bool TryReadCellText(
        XElement cellEl,
        XNamespace ns,
        SharedStringTable sharedStrings,
        out SharedStringItem? item)
    {
        item = null;
        string? typeAttr = cellEl.Attribute("t")?.Value;

        if (string.Equals(typeAttr, "s", StringComparison.Ordinal))
        {
            string? rawIdx = cellEl.Element(ns + "v")?.Value;
            if (int.TryParse(rawIdx, NumberStyles.Integer, CultureInfo.InvariantCulture, out int sstIdx) &&
                sstIdx >= 0 && sstIdx < sharedStrings.Count)
            {
                item = sharedStrings[sstIdx];
                return true;
            }

            return false;
        }

        if (string.Equals(typeAttr, "inlineStr", StringComparison.Ordinal))
        {
            XElement? isEl = cellEl.Element(ns + "is");
            if (isEl is not null)
            {
                item = SharedStringItem.ParseElement(isEl);
                return true;
            }

            return false;
        }

        if (string.Equals(typeAttr, "str", StringComparison.Ordinal) && cellEl.Element(ns + "f") is null)
        {
            string? strVal = cellEl.Element(ns + "v")?.Value;
            if (strVal is not null)
            {
                item = SharedStringItem.FromPlainText(strVal);
                return true;
            }
        }

        return false;
    }

    private static void StripStaleFormulaCacheOnCell(XElement cellEl, XNamespace ns)
    {
        if (string.Equals(cellEl.Attribute("t")?.Value, "e", StringComparison.Ordinal))
        {
            cellEl.Attribute("t")?.Remove();
        }

        cellEl.Elements(ns + "v").Remove();
    }

    private static int ParseRowNumber(XElement rowEl, int fallback)
    {
        string? rAttr = rowEl.Attribute("r")?.Value;
        return int.TryParse(rAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed) && parsed >= 1
            ? parsed
            : fallback;
    }
}
