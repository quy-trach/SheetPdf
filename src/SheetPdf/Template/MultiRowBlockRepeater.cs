using System.Globalization;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Expands multi-row repeating template blocks delimited by <c>{{#Collection}}</c> (or <c>{{#Collection:pagebreak}}</c>)
/// and <c>{{/Collection}}</c> marker rows, preserving row heights, styles, merged cells, formulas, nested single-row
/// repeating tables inside each block, and optional horizontal page breaks (<c>&lt;rowBreaks&gt;</c>) between records.
/// </summary>
internal static class MultiRowBlockRepeater
{
    private static readonly HashSet<string> ElementsAfterRowBreaks = new(StringComparer.Ordinal)
    {
        "colBreaks",
        "customProperties",
        "cellWatches",
        "ignoredErrors",
        "smartTags",
        "drawing",
        "drawingHF",
        "picture",
        "oleObjects",
        "controls",
        "webPublishItems",
        "tableParts",
        "extLst"
    };

    private static readonly HashSet<string> ElementsAfterMergeCells = new(StringComparer.Ordinal)
    {
        "phoneticPr",
        "conditionalFormatting",
        "dataValidations",
        "hyperlinks",
        "printOptions",
        "pageMargins",
        "pageSetup",
        "headerFooter",
        "rowBreaks",
        "colBreaks",
        "customProperties",
        "cellWatches",
        "ignoredErrors",
        "smartTags",
        "drawing",
        "drawingHF",
        "picture",
        "oleObjects",
        "controls",
        "webPublishItems",
        "tableParts",
        "extLst"
    };

    public static List<RowShiftOperation> ExpandWorksheetBlocks(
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

        bool sharedFormulasExpanded = false;
        XName rowName = ns + "row";
        int scanStartRowIndex = 0;

        while (true)
        {
            List<XElement> rows = sheetData.Elements(rowName).ToList();
            if (!TryFindFirstBlock(rows, scanStartRowIndex, ns, sharedStrings, out BlockSpec spec))
            {
                break;
            }

            if (!sharedFormulasExpanded)
            {
                TableRowRepeater.MaterializeSharedFormulas(sheetData, ns);
                sharedFormulasExpanded = true;
            }

            List<object?> items = ResolveBlockItems(rootModel, spec.CollectionPath, options, out bool keepPlaceholder);
            if (keepPlaceholder)
            {
                for (int r = spec.OpenRowListIndex; r <= spec.CloseRowListIndex; r++)
                {
                    processedRows.Add(rows[r]);
                }

                scanStartRowIndex = spec.CloseRowListIndex + 1;
                continue;
            }

            // Collect body row templates and intra-block merged cells
            int bodyStartRowNum = spec.OpenRowNumber + 1;
            int bodyEndRowNum = spec.CloseRowNumber - 1;
            int bodyRowSpan = Math.Max(0, bodyEndRowNum - bodyStartRowNum + 1);
            int originalTotalSpan = spec.CloseRowNumber - spec.OpenRowNumber + 1;

            List<(int RelativeOffset, XElement RowElement)> bodyTemplateRows = [];
            for (int idx = spec.OpenRowListIndex + 1; idx < spec.CloseRowListIndex; idx++)
            {
                int rNum = ParseRowNumber(rows[idx], bodyStartRowNum);
                bodyTemplateRows.Add((rNum - bodyStartRowNum, rows[idx]));
            }

            List<CellRange> allMerges = LoadMergeRanges(root, ns);
            List<CellRange> mergesAbove = [];
            List<CellRange> blockMerges = [];
            List<CellRange> mergesBelow = [];

            foreach (CellRange mr in allMerges)
            {
                if (mr.End.Row < spec.OpenRowNumber)
                {
                    mergesAbove.Add(mr);
                }
                else if (mr.Start.Row > spec.CloseRowNumber)
                {
                    mergesBelow.Add(mr);
                }
                else if (mr.Start.Row >= bodyStartRowNum && mr.End.Row <= bodyEndRowNum)
                {
                    blockMerges.Add(mr);
                }
            }

            List<XElement> emittedRows = [];
            List<CellRange> emittedBlockMerges = [];
            List<int> generatedPageBreaks = [];
            int currentStartRow = spec.OpenRowNumber;

            if (items.Count == 0)
            {
                if (options.EmptyCollectionBehavior == EmptyCollectionBehavior.KeepBlankRow && bodyRowSpan > 0)
                {
                    int offset = currentStartRow - bodyStartRowNum;
                    foreach ((int rel, XElement tplRow) in bodyTemplateRows)
                    {
                        int targetRow = currentStartRow + rel;
                        XElement cleared = CloneRowShifted(tplRow, ns, sheet.Name, bodyStartRowNum, bodyEndRowNum, offset, targetRow);
                        ClearRowValuesKeepStyles(cleared, ns);
                        emittedRows.Add(cleared);
                        processedRows.Add(cleared);
                    }

                    foreach (CellRange bm in blockMerges)
                    {
                        emittedBlockMerges.Add(new CellRange(
                            new CellAddress(bm.Start.Row + offset, bm.Start.Column),
                            new CellAddress(bm.End.Row + offset, bm.End.Column)));
                    }

                    currentStartRow += bodyRowSpan;
                }
            }
            else
            {
                for (int itemIdx = 0; itemIdx < items.Count; itemIdx++)
                {
                    object? item = items[itemIdx];
                    int baseOffset = currentStartRow - bodyStartRowNum;

                    List<XElement> instanceRows = new(bodyTemplateRows.Count);
                    foreach ((int rel, XElement tplRow) in bodyTemplateRows)
                    {
                        int targetRow = currentStartRow + rel;
                        XElement cloned = CloneRowShifted(tplRow, ns, sheet.Name, bodyStartRowNum, bodyEndRowNum, baseOffset, targetRow);
                        instanceRows.Add(cloned);
                    }

                    List<CellRange> instanceMerges = new(blockMerges.Count);
                    foreach (CellRange bm in blockMerges)
                    {
                        instanceMerges.Add(new CellRange(
                            new CellAddress(bm.Start.Row + baseOffset, bm.Start.Column),
                            new CellAddress(bm.End.Row + baseOffset, bm.End.Column)));
                    }

                    int instanceHeight = bodyRowSpan;

                    // 1. Expand nested single-row repeating tables (e.g. {{Details.Item}}) inside this block instance
                    ExpandInnerTablesInBlock(
                        instanceRows,
                        instanceMerges,
                        ref instanceHeight,
                        ns,
                        sheet.Name,
                        item,
                        rootModel,
                        options,
                        sharedStrings,
                        styles,
                        styleComposer);

                    // 2. Bind remaining scalar/formatted/rich-text placeholders in this block against (item, rootModel)
                    BindBlockScalarPlaceholders(
                        instanceRows,
                        ns,
                        item,
                        itemIdx,
                        rootModel,
                        options,
                        sharedStrings,
                        styles,
                        styleComposer);

                    foreach (XElement rEl in instanceRows)
                    {
                        emittedRows.Add(rEl);
                        processedRows.Add(rEl);
                    }

                    emittedBlockMerges.AddRange(instanceMerges);

                    int blockLastRow = instanceHeight > 0
                        ? currentStartRow + instanceHeight - 1
                        : currentStartRow;

                    if (spec.PageBreakBetweenItems && itemIdx < items.Count - 1 && instanceHeight > 0)
                    {
                        generatedPageBreaks.Add(blockLastRow);
                    }

                    currentStartRow += instanceHeight;
                }
            }

            int emittedTotalRows = currentStartRow - spec.OpenRowNumber;
            int netDelta = emittedTotalRows - originalTotalSpan;

            // Shift all downstream XML rows (> CloseRowNumber) by netDelta
            if (netDelta != 0)
            {
                for (int idx = spec.CloseRowListIndex + 1; idx < rows.Count; idx++)
                {
                    ShiftRowElement(rows[idx], ns, sheet.Name, spec.CloseRowNumber + 1, netDelta);
                }
            }

            // Splice emitted rows into <sheetData> replacing [OpenRowListIndex .. CloseRowListIndex]
            XElement openMarkerEl = rows[spec.OpenRowListIndex];
            for (int idx = spec.OpenRowListIndex + 1; idx <= spec.CloseRowListIndex; idx++)
            {
                rows[idx].Remove();
            }

            if (emittedRows.Count > 0)
            {
                openMarkerEl.ReplaceWith(emittedRows);
            }
            else
            {
                openMarkerEl.Remove();
            }

            // Rebuild <mergeCells>
            List<CellRange> finalMerges = new(mergesAbove.Count + emittedBlockMerges.Count + mergesBelow.Count);
            finalMerges.AddRange(mergesAbove);
            finalMerges.AddRange(emittedBlockMerges);
            foreach (CellRange mb in mergesBelow)
            {
                finalMerges.Add(netDelta == 0
                    ? mb
                    : new CellRange(
                        new CellAddress(mb.Start.Row + netDelta, mb.Start.Column),
                        new CellAddress(mb.End.Row + netDelta, mb.End.Column)));
            }

            WriteMergeCells(root, ns, finalMerges);

            // Shift existing <rowBreaks> below CloseRowNumber and merge generated per-item page breaks
            UpdateRowBreaks(root, ns, spec.CloseRowNumber, netDelta, generatedPageBreaks);

            // Shift downstream <autoFilter>, <conditionalFormatting>, <dataValidations>, <hyperlinks>, and <drawing> anchors
            if (netDelta != 0)
            {
                TableRowRepeater.UpdateAuxiliaryWorksheetRanges(
                    package,
                    sheet.PartPath,
                    root,
                    ns,
                    spec.CloseRowNumber,
                    items.Count,
                    options.EmptyCollectionBehavior,
                    netDelta,
                    shiftRowBreaks: false);
                TableRowRepeater.ShiftWorksheetDrawings(package, sheet.PartPath, root, spec.CloseRowNumber, netDelta);
            }

            // Recompute <dimension> from actual sheetData bounds
            UpdateDimensionFromSheetData(root, sheetData, ns);

            operations.Add(new RowShiftOperation(sheet.Name, spec.CloseRowNumber, items.Count, netDelta, IsBlockShift: true));
            sheetModified = true;
            scanStartRowIndex = spec.OpenRowListIndex + emittedRows.Count;
        }

        return operations;
    }

    private static bool TryFindFirstBlock(
        List<XElement> rows,
        int startRowIndex,
        XNamespace ns,
        SharedStringTable sharedStrings,
        out BlockSpec spec)
    {
        spec = default;
        int openIdx = -1;
        int openRowNum = 0;
        string? collectionPath = null;
        bool pageBreak = false;

        for (int i = startRowIndex; i < rows.Count; i++)
        {
            XElement rowEl = rows[i];
            int rowNum = ParseRowNumber(rowEl, i + 1);

            foreach (XElement cellEl in rowEl.Elements(ns + "c"))
            {
                if (!TryReadCellText(cellEl, ns, sharedStrings, out SharedStringItem? item) || item is null)
                {
                    continue;
                }

                string text = item.LogicalText.Trim();
                if (openIdx < 0)
                {
                    if (TryParseOpenMarker(text, out string? path, out bool hasPageBreak) && path is not null)
                    {
                        openIdx = i;
                        openRowNum = rowNum;
                        collectionPath = path;
                        pageBreak = hasPageBreak;
                        break;
                    }
                }
                else
                {
                    if (TryParseCloseMarker(text, out string? closePath) &&
                        string.Equals(closePath, collectionPath, StringComparison.OrdinalIgnoreCase))
                    {
                        spec = new BlockSpec(openIdx, i, openRowNum, rowNum, collectionPath!, pageBreak);
                        return true;
                    }
                }
            }
        }

        if (openIdx >= 0)
        {
            throw new TemplateBindingException(
                $"Unclosed multi-row block marker '{{{{#{collectionPath}}}}}' on row {openRowNum.ToString(CultureInfo.InvariantCulture)}. Expected matching '{{{{/{collectionPath}}}}}'.");
        }

        return false;
    }

    private static bool TryParseOpenMarker(string trimmedText, out string? collectionPath, out bool pageBreak)
    {
        collectionPath = null;
        pageBreak = false;

        if (!trimmedText.StartsWith("{{#", StringComparison.Ordinal) ||
            !trimmedText.EndsWith("}}", StringComparison.Ordinal) ||
            trimmedText.Length <= 5)
        {
            return false;
        }

        string inner = trimmedText[3..^2].Trim();
        if (inner.Length == 0 || inner.Contains("{{", StringComparison.Ordinal) || inner.Contains("}}", StringComparison.Ordinal))
        {
            return false;
        }

        int colonIdx = inner.IndexOf(':', StringComparison.Ordinal);
        if (colonIdx >= 0)
        {
            string pathPart = inner[..colonIdx].Trim();
            string flagPart = inner[(colonIdx + 1)..].Trim();
            if (pathPart.Length == 0)
            {
                return false;
            }

            collectionPath = pathPart;
            pageBreak = string.Equals(flagPart, "pagebreak", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(flagPart, "page-break", StringComparison.OrdinalIgnoreCase);
            return true;
        }

        collectionPath = inner;
        return true;
    }

    private static bool TryParseCloseMarker(string trimmedText, out string? collectionPath)
    {
        collectionPath = null;

        if (!trimmedText.StartsWith("{{/", StringComparison.Ordinal) ||
            !trimmedText.EndsWith("}}", StringComparison.Ordinal) ||
            trimmedText.Length <= 5)
        {
            return false;
        }

        string inner = trimmedText[3..^2].Trim();
        if (inner.Length == 0 || inner.Contains("{{", StringComparison.Ordinal) || inner.Contains("}}", StringComparison.Ordinal))
        {
            return false;
        }

        collectionPath = inner;
        return true;
    }

    private static List<object?> ResolveBlockItems(
        object? rootModel,
        string collectionPath,
        TemplateOptions options,
        out bool keepPlaceholder)
    {
        keepPlaceholder = false;
        if (DataBinder.TryResolvePath(rootModel, collectionPath, out object? resolved))
        {
            if (resolved is null)
            {
                return [];
            }

            if (DataBinder.IsRepeatingCollectionValue(resolved) && resolved is System.Collections.IEnumerable enumerable)
            {
                List<object?> list = [];
                foreach (object? element in enumerable)
                {
                    list.Add(element);
                }

                return list;
            }

            throw new TemplateBindingException(
                $"Multi-row block path '{collectionPath}' did not resolve to a repeatable collection.");
        }

        switch (options.MissingPropertyBehavior)
        {
            case MissingPropertyBehavior.Throw:
                throw new TemplateBindingException(
                    $"Multi-row block marker '{{{{#{collectionPath}}}}}' could not resolve collection path '{collectionPath}'.");

            case MissingPropertyBehavior.KeepPlaceholder:
                keepPlaceholder = true;
                return [];

            default:
                return [];
        }
    }

    private static void ExpandInnerTablesInBlock(
        List<XElement> blockRows,
        List<CellRange> blockMerges,
        ref int blockHeight,
        XNamespace ns,
        string sheetName,
        object? itemModel,
        object? rootModel,
        TemplateOptions options,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        int scanIdx = 0;
        while (scanIdx < blockRows.Count)
        {
            XElement candidateRow = blockRows[scanIdx];
            if (!TryDetectInnerTableRow(candidateRow, ns, itemModel, options, sharedStrings, out string? innerCollection, out List<object?>? innerItems, out bool skipKeepPlaceholder))
            {
                scanIdx++;
                continue;
            }

            if (skipKeepPlaceholder || innerCollection is null || innerItems is null)
            {
                scanIdx++;
                continue;
            }

            int tplRowNum = ParseRowNumber(candidateRow, 1);
            int count = innerItems.Count;
            int delta = (count == 0 && options.EmptyCollectionBehavior == EmptyCollectionBehavior.KeepBlankRow)
                ? 0
                : count - 1;

            // 1. Shift formulas on OTHER rows inside this block instance (e.g., =SUM(C15:C15) in block Total row)
            for (int r = 0; r < blockRows.Count; r++)
            {
                if (r == scanIdx)
                {
                    continue;
                }

                foreach (XElement cellEl in blockRows[r].Elements(ns + "c"))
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
                        tplRowNum,
                        count,
                        options.EmptyCollectionBehavior);
                    if (!string.Equals(updated, fEl.Value, StringComparison.Ordinal))
                    {
                        fEl.Value = updated;
                    }

                    StripFormulaCache(cellEl, ns);
                }
            }

            // 2. Expand or clear the inner repeating row
            if (count == 0)
            {
                if (options.EmptyCollectionBehavior == EmptyCollectionBehavior.KeepBlankRow)
                {
                    ClearRowValuesKeepStyles(candidateRow, ns);
                    scanIdx++;
                }
                else
                {
                    blockRows.RemoveAt(scanIdx);
                    for (int r = scanIdx; r < blockRows.Count; r++)
                    {
                        ShiftRowCoordinatesOnly(blockRows[r], ns, -1);
                    }

                    ShiftMergeListForRowDelta(blockMerges, tplRowNum, count: 0, options.EmptyCollectionBehavior, delta: -1);
                    blockHeight -= 1;
                }

                continue;
            }

            if (delta != 0)
            {
                for (int r = scanIdx + 1; r < blockRows.Count; r++)
                {
                    ShiftRowCoordinatesOnly(blockRows[r], ns, delta);
                }
            }

            List<XElement> expandedInner = new(count);
            for (int k = 0; k < count; k++)
            {
                int targetRow = tplRowNum + k;
                XElement cloned = new(candidateRow);
                cloned.SetAttributeValue("r", targetRow.ToString(CultureInfo.InvariantCulture));
                int fallbackCol = 1;

                foreach (XElement cellEl in cloned.Elements(ns + "c"))
                {
                    int col = ParseCellColumn(cellEl, fallbackCol);
                    fallbackCol = col + 1;
                    cellEl.SetAttributeValue("r", new CellAddress(targetRow, col).ToRelativeString());

                    XElement? fEl = cellEl.Element(ns + "f");
                    if (fEl is not null)
                    {
                        fEl.Attribute("t")?.Remove();
                        fEl.Attribute("ref")?.Remove();
                        fEl.Attribute("si")?.Remove();
                        if (!string.IsNullOrEmpty(fEl.Value))
                        {
                            fEl.Value = FormulaShifter.ShiftIntraRowFormula(fEl.Value, sheetName, tplRowNum, k, delta);
                        }

                        StripFormulaCache(cellEl, ns);
                        continue;
                    }

                    BindCellAgainstScope(
                        cellEl,
                        ns,
                        innerCollection,
                        innerItems[k],
                        k,
                        itemModel,
                        rootModel,
                        options,
                        sharedStrings,
                        styles,
                        styleComposer);
                }

                expandedInner.Add(cloned);
            }

            blockRows.RemoveAt(scanIdx);
            blockRows.InsertRange(scanIdx, expandedInner);
            ShiftMergeListForRowDelta(blockMerges, tplRowNum, count, options.EmptyCollectionBehavior, delta);
            blockHeight += delta;
            scanIdx += count;
        }
    }

    private static bool TryDetectInnerTableRow(
        XElement rowEl,
        XNamespace ns,
        object? itemModel,
        TemplateOptions options,
        SharedStringTable sharedStrings,
        out string? collectionName,
        out List<object?>? items,
        out bool skipKeepPlaceholder)
    {
        collectionName = null;
        items = null;
        skipKeepPlaceholder = false;

        foreach (XElement cellEl in rowEl.Elements(ns + "c"))
        {
            if (!TryReadCellText(cellEl, ns, sharedStrings, out SharedStringItem? textItem) || textItem is null)
            {
                continue;
            }

            List<PlaceholderToken> tokens = PlaceholderParser.ParseTokens(textItem.LogicalText, options.AllowSmartMarkers);
            foreach (PlaceholderToken token in tokens)
            {
                if (!DataBinder.IsRepeatingCollectionRoot(itemModel, token.Path))
                {
                    continue;
                }

                int dot = token.Path.IndexOf('.', StringComparison.Ordinal);
                string candidateRoot = token.Path[..dot].Trim();
                if (DataBinder.TryResolveRepeatingCollection(itemModel, candidateRoot, out List<object?> resolved, out bool memberFound))
                {
                    collectionName = candidateRoot;
                    items = resolved;
                    return true;
                }

                if (!memberFound)
                {
                    collectionName = candidateRoot;
                    switch (options.MissingPropertyBehavior)
                    {
                        case MissingPropertyBehavior.Throw:
                            throw new TemplateBindingException(
                                $"Placeholder '{token.RawToken}' could not resolve inner repeating collection '{candidateRoot}'.");

                        case MissingPropertyBehavior.KeepPlaceholder:
                            skipKeepPlaceholder = true;
                            return true;

                        default:
                            items = [];
                            return true;
                    }
                }
            }
        }

        return false;
    }

    private static void BindBlockScalarPlaceholders(
        List<XElement> blockRows,
        XNamespace ns,
        object? itemModel,
        int itemIndex,
        object? rootModel,
        TemplateOptions options,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        foreach (XElement rowEl in blockRows)
        {
            foreach (XElement cellEl in rowEl.Elements(ns + "c"))
            {
                if (cellEl.Element(ns + "f") is not null)
                {
                    continue;
                }

                BindCellAgainstScope(
                    cellEl,
                    ns,
                    innerCollectionName: null,
                    currentItem: itemModel,
                    itemOffset: itemIndex,
                    parentItem: rootModel,
                    outerRoot: rootModel,
                    options,
                    sharedStrings,
                    styles,
                    styleComposer);
            }
        }
    }

    private static void BindCellAgainstScope(
        XElement cellEl,
        XNamespace ns,
        string? innerCollectionName,
        object? currentItem,
        int itemOffset,
        object? parentItem,
        object? outerRoot,
        TemplateOptions options,
        SharedStringTable sharedStrings,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        if (!TryReadCellText(cellEl, ns, sharedStrings, out SharedStringItem? sourceItem) || sourceItem is null)
        {
            return;
        }

        string logicalText = sourceItem.LogicalText;
        List<PlaceholderToken> tokens = PlaceholderParser.ParseTokens(logicalText, options.AllowSmartMarkers);
        if (tokens.Count == 0)
        {
            return;
        }

        if (PlaceholderParser.IsSinglePurePlaceholder(logicalText, tokens))
        {
            PlaceholderToken single = tokens[0];
            if (TryResolveScopedToken(single, innerCollectionName, currentItem, itemOffset, parentItem, outerRoot, options, out object? resolved, out bool keepOriginal) &&
                !keepOriginal)
            {
                WorksheetMutator.WriteTypedValue(
                    cellEl,
                    resolved,
                    sharedStrings,
                    styles,
                    styleComposer,
                    options.FormatCulture);
            }

            return;
        }

        List<(PlaceholderToken Token, string Replacement)> replacements = new(tokens.Count);
        foreach (PlaceholderToken token in tokens)
        {
            if (TryResolveScopedToken(token, innerCollectionName, currentItem, itemOffset, parentItem, outerRoot, options, out object? rawVal, out bool keepOriginal) &&
                !keepOriginal)
            {
                string formatted = FormatValue(rawVal, token, options);
                replacements.Add((token, formatted));
            }
        }

        if (replacements.Count > 0)
        {
            SharedStringItem updated = RichTextReplacer.ReplacePlaceholders(sourceItem, replacements);
            object toWrite = updated.IsRichText ? updated : updated.LogicalText;
            WorksheetMutator.WriteTypedValue(
                cellEl,
                toWrite,
                sharedStrings,
                styles,
                styleComposer,
                options.FormatCulture);
        }
    }

    private static bool TryResolveScopedToken(
        PlaceholderToken token,
        string? innerCollectionName,
        object? currentItem,
        int itemOffset,
        object? parentItem,
        object? outerRoot,
        TemplateOptions options,
        out object? resolvedValue,
        out bool keepOriginal)
    {
        keepOriginal = false;
        resolvedValue = null;
        string path = token.Path.Trim();

        if (!string.IsNullOrEmpty(innerCollectionName))
        {
            int dot = path.IndexOf('.', StringComparison.Ordinal);
            if (dot > 0 && string.Equals(path[..dot].Trim(), innerCollectionName, StringComparison.OrdinalIgnoreCase))
            {
                string tail = path[(dot + 1)..].Trim();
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

                if (currentItem is not null && DataBinder.TryResolvePath(currentItem, tail, out resolvedValue))
                {
                    return true;
                }
            }
        }
        else
        {
            if (string.Equals(path, "$index", StringComparison.OrdinalIgnoreCase))
            {
                resolvedValue = itemOffset + 1;
                return true;
            }

            if (string.Equals(path, "$value", StringComparison.OrdinalIgnoreCase))
            {
                resolvedValue = currentItem;
                return true;
            }

            if (currentItem is not null && DataBinder.TryResolvePath(currentItem, path, out resolvedValue))
            {
                return true;
            }
        }

        if (parentItem is not null && !ReferenceEquals(parentItem, currentItem) &&
            DataBinder.TryResolvePath(parentItem, path, out resolvedValue))
        {
            return true;
        }

        if (outerRoot is not null && !ReferenceEquals(outerRoot, parentItem) &&
            DataBinder.TryResolvePath(outerRoot, path, out resolvedValue))
        {
            return true;
        }

        switch (options.MissingPropertyBehavior)
        {
            case MissingPropertyBehavior.KeepPlaceholder:
                keepOriginal = true;
                return true;

            case MissingPropertyBehavior.Throw:
                throw new TemplateBindingException(
                    $"Placeholder '{token.RawToken}' could not resolve property path '{token.Path}'.");

            default:
                resolvedValue = null;
                return true;
        }
    }

    private static string FormatValue(object? value, PlaceholderToken token, TemplateOptions options)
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

    private static XElement CloneRowShifted(
        XElement sourceRow,
        XNamespace ns,
        string sheetName,
        int blockMinRow,
        int blockMaxRow,
        int rowOffset,
        int targetRowNum)
    {
        XElement cloned = new(sourceRow);
        cloned.SetAttributeValue("r", targetRowNum.ToString(CultureInfo.InvariantCulture));

        int fallbackCol = 1;
        foreach (XElement cellEl in cloned.Elements(ns + "c"))
        {
            int col = ParseCellColumn(cellEl, fallbackCol);
            fallbackCol = col + 1;
            cellEl.SetAttributeValue("r", new CellAddress(targetRowNum, col).ToRelativeString());

            XElement? fEl = cellEl.Element(ns + "f");
            if (fEl is not null)
            {
                fEl.Attribute("t")?.Remove();
                fEl.Attribute("ref")?.Remove();
                fEl.Attribute("si")?.Remove();
                if (!string.IsNullOrEmpty(fEl.Value) && rowOffset != 0)
                {
                    fEl.Value = FormulaShifter.ShiftRowsInRange(fEl.Value, sheetName, blockMinRow, blockMaxRow, rowOffset);
                }

                StripFormulaCache(cellEl, ns);
            }
        }

        return cloned;
    }

    private static void ShiftRowCoordinatesOnly(XElement rowEl, XNamespace ns, int delta)
    {
        int oldRow = ParseRowNumber(rowEl, 1);
        int newRow = oldRow + delta;
        rowEl.SetAttributeValue("r", newRow.ToString(CultureInfo.InvariantCulture));

        int fallbackCol = 1;
        foreach (XElement cellEl in rowEl.Elements(ns + "c"))
        {
            int col = ParseCellColumn(cellEl, fallbackCol);
            fallbackCol = col + 1;
            cellEl.SetAttributeValue("r", new CellAddress(newRow, col).ToRelativeString());
        }
    }

    private static void ShiftRowElement(XElement rowEl, XNamespace ns, string sheetName, int minFormulaShiftRow, int delta)
    {
        int oldRow = ParseRowNumber(rowEl, 1);
        int newRow = oldRow + delta;
        rowEl.SetAttributeValue("r", newRow.ToString(CultureInfo.InvariantCulture));

        int fallbackCol = 1;
        foreach (XElement cellEl in rowEl.Elements(ns + "c"))
        {
            int col = ParseCellColumn(cellEl, fallbackCol);
            fallbackCol = col + 1;
            cellEl.SetAttributeValue("r", new CellAddress(newRow, col).ToRelativeString());

            XElement? fEl = cellEl.Element(ns + "f");
            if (fEl is not null && !string.IsNullOrEmpty(fEl.Value))
            {
                fEl.Value = FormulaShifter.ShiftRowsInRange(fEl.Value, sheetName, minFormulaShiftRow, CellAddress.MaxRow, delta);
                StripFormulaCache(cellEl, ns);
            }
        }
    }

    private static void ShiftMergeListForRowDelta(
        List<CellRange> merges,
        int templateRow,
        int count,
        EmptyCollectionBehavior emptyBehavior,
        int delta)
    {
        if (merges.Count == 0)
        {
            return;
        }

        List<CellRange> updated = new(merges.Count + Math.Max(0, count));
        foreach (CellRange range in merges)
        {
            if (range.End.Row < templateRow)
            {
                updated.Add(range);
                continue;
            }

            if (range.Start.Row == templateRow && range.End.Row == templateRow)
            {
                if (count == 0)
                {
                    if (emptyBehavior == EmptyCollectionBehavior.KeepBlankRow)
                    {
                        updated.Add(range);
                    }

                    continue;
                }

                for (int k = 0; k < count; k++)
                {
                    int targetRow = templateRow + k;
                    updated.Add(new CellRange(
                        new CellAddress(targetRow, range.Start.Column),
                        new CellAddress(targetRow, range.End.Column)));
                }

                continue;
            }

            if (range.Start.Row > templateRow)
            {
                updated.Add(delta == 0
                    ? range
                    : new CellRange(
                        new CellAddress(range.Start.Row + delta, range.Start.Column),
                        new CellAddress(range.End.Row + delta, range.End.Column)));
                continue;
            }

            int newEndRow = range.End.Row + delta;
            if (newEndRow >= range.Start.Row && !(newEndRow == range.Start.Row && range.Start.Column == range.End.Column))
            {
                updated.Add(new CellRange(
                    new CellAddress(range.Start.Row, range.Start.Column),
                    new CellAddress(newEndRow, range.End.Column)));
            }
        }

        merges.Clear();
        merges.AddRange(updated);
    }

    private static List<CellRange> LoadMergeRanges(XElement root, XNamespace ns)
    {
        List<CellRange> result = [];
        XElement? mergeCells = root.Element(ns + "mergeCells");
        if (mergeCells is null)
        {
            return result;
        }

        foreach (XElement mc in mergeCells.Elements(ns + "mergeCell"))
        {
            string? refAttr = mc.Attribute("ref")?.Value;
            if (!string.IsNullOrEmpty(refAttr) && CellRange.TryParse(refAttr, out CellRange range))
            {
                result.Add(range);
            }
        }

        return result;
    }

    private static void WriteMergeCells(XElement root, XNamespace ns, List<CellRange> merges)
    {
        XElement? existing = root.Element(ns + "mergeCells");
        if (merges.Count == 0)
        {
            existing?.Remove();
            return;
        }

        XElement mergeCellsEl = new(ns + "mergeCells", new XAttribute("count", merges.Count.ToString(CultureInfo.InvariantCulture)));
        foreach (CellRange r in merges)
        {
            mergeCellsEl.Add(new XElement(ns + "mergeCell", new XAttribute("ref", r.ToString())));
        }

        if (existing is not null)
        {
            existing.ReplaceWith(mergeCellsEl);
            return;
        }

        XElement? insertBefore = root.Elements().FirstOrDefault(e => ElementsAfterMergeCells.Contains(e.Name.LocalName));
        if (insertBefore is not null)
        {
            insertBefore.AddBeforeSelf(mergeCellsEl);
        }
        else
        {
            root.Add(mergeCellsEl);
        }
    }

    private static void UpdateRowBreaks(
        XElement root,
        XNamespace ns,
        int closeMarkerRow,
        int netDelta,
        List<int> generatedPageBreaks)
    {
        SortedDictionary<int, XElement> breaksByRow = [];
        XElement? existing = root.Element(ns + "rowBreaks");
        if (existing is not null)
        {
            foreach (XElement brk in existing.Elements(ns + "brk"))
            {
                if (int.TryParse(brk.Attribute("id")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) &&
                    id >= 1)
                {
                    int newId = id > closeMarkerRow ? id + netDelta : id;
                    if (newId >= 1)
                    {
                        XElement copy = new(brk);
                        copy.SetAttributeValue("id", newId.ToString(CultureInfo.InvariantCulture));
                        breaksByRow[newId] = copy;
                    }
                }
            }
        }

        foreach (int afterRow in generatedPageBreaks)
        {
            if (afterRow >= 1)
            {
                breaksByRow[afterRow] = new XElement(
                    ns + "brk",
                    new XAttribute("id", afterRow.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("max", "16383"),
                    new XAttribute("man", "1"));
            }
        }

        if (breaksByRow.Count == 0)
        {
            existing?.Remove();
            return;
        }

        int manualCount = 0;
        foreach (XElement brk in breaksByRow.Values)
        {
            string? man = brk.Attribute("man")?.Value;
            if (string.Equals(man, "1", StringComparison.Ordinal) ||
                string.Equals(man, "true", StringComparison.OrdinalIgnoreCase))
            {
                manualCount++;
            }
        }

        XElement rowBreaksEl = new(
            ns + "rowBreaks",
            new XAttribute("count", breaksByRow.Count.ToString(CultureInfo.InvariantCulture)),
            new XAttribute("manualBreakCount", manualCount.ToString(CultureInfo.InvariantCulture)));
        foreach (XElement brk in breaksByRow.Values)
        {
            rowBreaksEl.Add(brk);
        }

        if (existing is not null)
        {
            existing.ReplaceWith(rowBreaksEl);
            return;
        }

        XElement? insertBefore = root.Elements().FirstOrDefault(e => ElementsAfterRowBreaks.Contains(e.Name.LocalName));
        if (insertBefore is not null)
        {
            insertBefore.AddBeforeSelf(rowBreaksEl);
        }
        else
        {
            root.Add(rowBreaksEl);
        }
    }

    private static void UpdateDimensionFromSheetData(XElement root, XElement sheetData, XNamespace ns)
    {
        int minRow = int.MaxValue;
        int maxRow = 0;
        int minCol = int.MaxValue;
        int maxCol = 0;

        foreach (XElement rowEl in sheetData.Elements(ns + "row"))
        {
            int r = ParseRowNumber(rowEl, 0);
            if (r > 0)
            {
                if (r < minRow)
                {
                    minRow = r;
                }

                if (r > maxRow)
                {
                    maxRow = r;
                }
            }

            foreach (XElement cellEl in rowEl.Elements(ns + "c"))
            {
                string? refAttr = cellEl.Attribute("r")?.Value;
                if (!string.IsNullOrEmpty(refAttr) && CellAddress.TryParse(refAttr, out CellAddress addr))
                {
                    if (addr.Column < minCol)
                    {
                        minCol = addr.Column;
                    }

                    if (addr.Column > maxCol)
                    {
                        maxCol = addr.Column;
                    }
                }
            }
        }

        XElement? dimEl = root.Element(ns + "dimension");
        if (dimEl is null || maxRow == 0 || maxCol == 0)
        {
            return;
        }

        CellRange updated = new(new CellAddress(minRow, minCol), new CellAddress(maxRow, maxCol));
        dimEl.SetAttributeValue("ref", updated.ToString());
    }

    private static void ClearRowValuesKeepStyles(XElement rowEl, XNamespace ns)
    {
        foreach (XElement cellEl in rowEl.Elements(ns + "c"))
        {
            cellEl.Attribute("t")?.Remove();
            cellEl.Elements(ns + "f").Remove();
            cellEl.Elements(ns + "v").Remove();
            cellEl.Elements(ns + "is").Remove();
        }
    }

    private static void StripFormulaCache(XElement cellEl, XNamespace ns)
    {
        if (string.Equals(cellEl.Attribute("t")?.Value, "e", StringComparison.Ordinal))
        {
            cellEl.Attribute("t")?.Remove();
        }

        cellEl.Elements(ns + "v").Remove();
    }

    private static bool TryReadCellText(XElement cellEl, XNamespace ns, SharedStringTable sharedStrings, out SharedStringItem? item)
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

    private static int ParseRowNumber(XElement rowEl, int fallback)
    {
        string? rAttr = rowEl.Attribute("r")?.Value;
        return !string.IsNullOrEmpty(rAttr) &&
               int.TryParse(rAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int r)
            ? r
            : fallback;
    }

    private static int ParseCellColumn(XElement cellEl, int fallback)
    {
        string? rAttr = cellEl.Attribute("r")?.Value;
        return !string.IsNullOrEmpty(rAttr) && CellAddress.TryParse(rAttr, out CellAddress addr)
            ? addr.Column
            : fallback;
    }

    private readonly record struct BlockSpec(
        int OpenRowListIndex,
        int CloseRowListIndex,
        int OpenRowNumber,
        int CloseRowNumber,
        string CollectionPath,
        bool PageBreakBetweenItems);
}
