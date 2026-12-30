using System.Globalization;
using System.Text;
using System.Xml;
using System.Xml.Linq;
using SheetPdf.OpenXml;

namespace SheetPdf.Template;

/// <summary>
/// Streams a merged OpenXML worksheet (<c>XDocument</c> template structure + <see cref="WorksheetPatchBuffer"/> overlay)
/// directly to UTF-8 XML bytes without materializing <c>XElement</c> trees for dynamic cells.
/// </summary>
internal static class WorksheetStreamingSerializer
{
    private static readonly UTF8Encoding Utf8NoBom = new(encoderShouldEmitUTF8Identifier: false);

    private static readonly HashSet<string> ElementsBeforeSheetData = new(StringComparer.Ordinal)
    {
        "sheetPr",
        "dimension",
        "sheetViews",
        "sheetFormatPr",
        "cols"
    };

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

    public static byte[] Serialize(
        XDocument sheetDoc,
        WorksheetPatchBuffer? patchBuffer,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer,
        bool clearStaleFormulaCaches)
    {
        XElement root = sheetDoc.Root ?? throw new InvalidDataException("Worksheet document has no root element.");
        XNamespace ns = OpenXmlNamespaces.GetSpreadsheetNamespace(root);
        string nsUri = ns.NamespaceName;
        string? rootPrefix = root.GetPrefixOfNamespace(ns);
        bool useFastRaw = string.IsNullOrEmpty(rootPrefix);

        // Compute merged <dimension> once (instead of reparsing on every SetCell call)
        string? updatedDimension = ComputeMergedDimension(root, ns, patchBuffer);

        // Build merged <cols> element once if any column widths were set/auto-fitted
        XElement? updatedCols = (patchBuffer is not null && patchBuffer.ColumnWidths.Count > 0)
            ? BuildMergedColsElement(root.Element(ns + "cols"), ns, patchBuffer.ColumnWidths)
            : null;

        // Build merged <rowBreaks> element once if any horizontal page breaks were added
        XElement? updatedRowBreaks = (patchBuffer is not null && patchBuffer.HorizontalPageBreaks.Count > 0)
            ? BuildMergedRowBreaksElement(root.Element(ns + "rowBreaks"), ns, patchBuffer.HorizontalPageBreaks)
            : null;

        int estimatedBytes = EstimateBufferSize(patchBuffer);
        using MemoryStream ms = new(estimatedBytes);
        XmlWriterSettings settings = new()
        {
            Encoding = Utf8NoBom,
            Indent = false,
            OmitXmlDeclaration = false,
            CloseOutput = false
        };

        using (XmlWriter writer = XmlWriter.Create(ms, settings))
        {
            writer.WriteStartDocument(standalone: true);
            if (string.IsNullOrEmpty(rootPrefix))
            {
                writer.WriteStartElement(root.Name.LocalName, nsUri);
            }
            else
            {
                writer.WriteStartElement(rootPrefix, root.Name.LocalName, nsUri);
            }

            // Preserve all original root attributes and namespace declarations (xmlns:r, xmlns:mc, mc:Ignorable, xmlns:x14ac, etc.)
            foreach (XAttribute attr in root.Attributes())
            {
                if (attr.IsNamespaceDeclaration)
                {
                    if (attr.Name.Namespace == XNamespace.None && attr.Name.LocalName == "xmlns")
                    {
                        continue;
                    }

                    if (!string.IsNullOrEmpty(rootPrefix) &&
                        attr.Name.Namespace == XNamespace.Xmlns &&
                        string.Equals(attr.Name.LocalName, rootPrefix, StringComparison.Ordinal))
                    {
                        continue;
                    }

                    writer.WriteAttributeString("xmlns", attr.Name.LocalName, null, attr.Value);
                }
                else if (attr.Name.Namespace == XNamespace.None)
                {
                    writer.WriteAttributeString(attr.Name.LocalName, attr.Value);
                }
                else
                {
                    string? attrPrefix = root.GetPrefixOfNamespace(attr.Name.Namespace);
                    writer.WriteAttributeString(attrPrefix, attr.Name.LocalName, attr.Name.NamespaceName, attr.Value);
                }
            }

            bool wroteDimension = false;
            bool wroteCols = false;
            bool wroteSheetData = false;
            bool wroteRowBreaks = false;
            XElement? existingSheetData = root.Element(ns + "sheetData");

            foreach (XElement child in root.Elements())
            {
                string local = child.Name.LocalName;

                if (string.Equals(local, "dimension", StringComparison.Ordinal))
                {
                    if (updatedDimension is not null)
                    {
                        WriteElementStart(writer, rootPrefix, "dimension", nsUri);
                        writer.WriteAttributeString("ref", updatedDimension);
                        writer.WriteEndElement();
                    }
                    else
                    {
                        child.WriteTo(writer);
                    }

                    wroteDimension = true;
                    continue;
                }

                // If template omitted <dimension>, emit it strictly after <sheetPr> (OOXML CT_Worksheet sequence)
                if (!wroteDimension && updatedDimension is not null && !string.Equals(local, "sheetPr", StringComparison.Ordinal))
                {
                    WriteElementStart(writer, rootPrefix, "dimension", nsUri);
                    writer.WriteAttributeString("ref", updatedDimension);
                    writer.WriteEndElement();
                    wroteDimension = true;
                }

                if (string.Equals(local, "cols", StringComparison.Ordinal))
                {
                    if (updatedCols is not null)
                    {
                        updatedCols.WriteTo(writer);
                    }
                    else
                    {
                        child.WriteTo(writer);
                    }

                    wroteCols = true;
                    continue;
                }

                if (string.Equals(local, "sheetData", StringComparison.Ordinal))
                {
                    if (updatedCols is not null && !wroteCols)
                    {
                        updatedCols.WriteTo(writer);
                        wroteCols = true;
                    }

                    WriteMergedSheetData(
                        writer,
                        rootPrefix,
                        ns,
                        nsUri,
                        useFastRaw,
                        existingSheetData,
                        patchBuffer,
                        styles,
                        styleComposer,
                        clearStaleFormulaCaches);
                    wroteSheetData = true;
                    continue;
                }

                if (!wroteSheetData && !ElementsBeforeSheetData.Contains(local))
                {
                    if (updatedCols is not null && !wroteCols)
                    {
                        updatedCols.WriteTo(writer);
                        wroteCols = true;
                    }

                    WriteMergedSheetData(
                        writer,
                        rootPrefix,
                        ns,
                        nsUri,
                        useFastRaw,
                        existingSheetData: null,
                        patchBuffer,
                        styles,
                        styleComposer,
                        clearStaleFormulaCaches);
                    wroteSheetData = true;
                }

                if (string.Equals(local, "rowBreaks", StringComparison.Ordinal))
                {
                    if (updatedRowBreaks is not null)
                    {
                        updatedRowBreaks.WriteTo(writer);
                    }
                    else
                    {
                        child.WriteTo(writer);
                    }

                    wroteRowBreaks = true;
                    continue;
                }

                if (updatedRowBreaks is not null && !wroteRowBreaks && wroteSheetData && ElementsAfterRowBreaks.Contains(local))
                {
                    updatedRowBreaks.WriteTo(writer);
                    wroteRowBreaks = true;
                }

                child.WriteTo(writer);
            }

            if (!wroteSheetData)
            {
                if (!wroteDimension && updatedDimension is not null)
                {
                    WriteElementStart(writer, rootPrefix, "dimension", nsUri);
                    writer.WriteAttributeString("ref", updatedDimension);
                    writer.WriteEndElement();
                }

                if (updatedCols is not null && !wroteCols)
                {
                    updatedCols.WriteTo(writer);
                }

                WriteMergedSheetData(
                    writer,
                    rootPrefix,
                    ns,
                    nsUri,
                    useFastRaw,
                    existingSheetData: null,
                    patchBuffer,
                    styles,
                    styleComposer,
                    clearStaleFormulaCaches);
            }

            if (updatedRowBreaks is not null && !wroteRowBreaks)
            {
                updatedRowBreaks.WriteTo(writer);
            }

            writer.WriteEndElement();
            writer.WriteEndDocument();
        }

        return ms.ToArray();
    }

    private static void WriteMergedSheetData(
        XmlWriter writer,
        string? prefix,
        XNamespace ns,
        string nsUri,
        bool useFastRaw,
        XElement? existingSheetData,
        WorksheetPatchBuffer? patchBuffer,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer,
        bool clearStaleFormulaCaches)
    {
        WriteElementStart(writer, prefix, "sheetData", nsUri);

        XName rowName = ns + "row";
        XName cName = ns + "c";
        XName fName = ns + "f";
        XName vName = ns + "v";

        List<(int RowNum, XElement Element)> xmlRows = [];
        if (existingSheetData is not null)
        {
            int fallbackRow = 1;
            int prevRow = 0;
            bool rowsSorted = true;
            foreach (XElement rowEl in existingSheetData.Elements(rowName))
            {
                int r = ParseRowNumber(rowEl, fallbackRow);
                fallbackRow = r + 1;
                if (r < prevRow)
                {
                    rowsSorted = false;
                }

                prevRow = r;
                xmlRows.Add((r, rowEl));
            }

            if (!rowsSorted)
            {
                xmlRows.Sort(static (a, b) => a.RowNum.CompareTo(b.RowNum));
            }
        }

        int maxPatchRow = patchBuffer?.MaxActiveRow ?? 0;
        int xmlIdx = 0;
        int patchRowNum = 1;

        RawCharWriter rawWriter = new(writer, 16_384);

        while (xmlIdx < xmlRows.Count || patchRowNum <= maxPatchRow)
        {
            // Advance patchRowNum to next non-null RowPatchBuffer
            RowPatchBuffer? currentPatchRow = null;
            while (patchRowNum <= maxPatchRow)
            {
                currentPatchRow = patchBuffer!.GetRowOrNull(patchRowNum);
                if (currentPatchRow is not null && (currentPatchRow.Count > 0 || currentPatchRow.ExplicitHeight.HasValue))
                {
                    break;
                }

                patchRowNum++;
            }

            bool hasXml = xmlIdx < xmlRows.Count;
            bool hasPatch = patchRowNum <= maxPatchRow && currentPatchRow is not null;

            if (!hasXml && !hasPatch)
            {
                break;
            }

            int xmlRowNum = hasXml ? xmlRows[xmlIdx].RowNum : int.MaxValue;
            int activePatchNum = hasPatch ? patchRowNum : int.MaxValue;

            if (xmlRowNum < activePatchNum)
            {
                rawWriter.Flush();
                WriteXmlOnlyRow(writer, xmlRows[xmlIdx].Element, cName, fName, vName, clearStaleFormulaCaches);
                xmlIdx++;
            }
            else if (activePatchNum < xmlRowNum)
            {
                if (useFastRaw)
                {
                    WritePatchOnlyRowRaw(ref rawWriter, activePatchNum, currentPatchRow!, styles, styleComposer);
                }
                else
                {
                    WritePatchOnlyRowXml(writer, prefix, nsUri, activePatchNum, currentPatchRow!, styles, styleComposer);
                }

                patchRowNum++;
            }
            else
            {
                rawWriter.Flush();
                WriteMergedRow(
                    writer,
                    ref rawWriter,
                    prefix,
                    ns,
                    nsUri,
                    useFastRaw,
                    xmlRowNum,
                    xmlRows[xmlIdx].Element,
                    currentPatchRow!,
                    cName,
                    fName,
                    vName,
                    styles,
                    styleComposer,
                    clearStaleFormulaCaches);
                xmlIdx++;
                patchRowNum++;
            }
        }

        rawWriter.Flush();
        writer.WriteEndElement();
    }

    private static void WriteXmlOnlyRow(
        XmlWriter writer,
        XElement rowEl,
        XName cName,
        XName fName,
        XName vName,
        bool clearStaleFormulaCaches)
    {
        if (clearStaleFormulaCaches)
        {
            foreach (XElement cellEl in rowEl.Elements(cName))
            {
                if (cellEl.Element(fName) is not null)
                {
                    if (string.Equals(cellEl.Attribute("t")?.Value, "e", StringComparison.Ordinal))
                    {
                        cellEl.Attribute("t")?.Remove();
                    }

                    cellEl.Elements(vName).Remove();
                }
            }
        }

        rowEl.WriteTo(writer);
    }

    private static void WritePatchOnlyRowRaw(
        ref RawCharWriter raw,
        int rowNum,
        RowPatchBuffer patchRow,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        raw.Append("<row r=\"");
        raw.AppendInt(rowNum);
        raw.Append('"');

        if (patchRow.ExplicitHeight.HasValue)
        {
            raw.Append(" ht=\"");
            raw.AppendDouble(patchRow.ExplicitHeight.Value);
            raw.Append("\" customHeight=\"1\"");
        }

        ReadOnlySpan<CellPatch> cells = patchRow.Cells;
        if (cells.Length == 0)
        {
            raw.Append("/>");
            return;
        }

        raw.Append('>');
        for (int i = 0; i < cells.Length; i++)
        {
            ref readonly CellPatch patch = ref cells[i];
            int styleIdx = ResolvePatchedStyleForNewCell(in patch, styles, styleComposer);
            WritePatchedCellRaw(ref raw, rowNum, in patch, styleIdx);
        }

        raw.Append("</row>");
    }

    private static void WritePatchOnlyRowXml(
        XmlWriter writer,
        string? prefix,
        string nsUri,
        int rowNum,
        RowPatchBuffer patchRow,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        WriteElementStart(writer, prefix, "row", nsUri);
        writer.WriteAttributeString("r", rowNum.ToString(CultureInfo.InvariantCulture));
        if (patchRow.ExplicitHeight.HasValue)
        {
            writer.WriteAttributeString("ht", patchRow.ExplicitHeight.Value.ToString("G15", CultureInfo.InvariantCulture));
            writer.WriteAttributeString("customHeight", "1");
        }

        ReadOnlySpan<CellPatch> cells = patchRow.Cells;
        for (int i = 0; i < cells.Length; i++)
        {
            ref readonly CellPatch patch = ref cells[i];
            int styleIdx = ResolvePatchedStyleForNewCell(in patch, styles, styleComposer);
            WritePatchedCellXml(writer, prefix, nsUri, rowNum, in patch, styleIdx);
        }

        writer.WriteEndElement();
    }

    private static void WriteMergedRow(
        XmlWriter writer,
        ref RawCharWriter raw,
        string? prefix,
        XNamespace ns,
        string nsUri,
        bool useFastRaw,
        int rowNum,
        XElement xmlRow,
        RowPatchBuffer patchRow,
        XName cName,
        XName fName,
        XName vName,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer,
        bool clearStaleFormulaCaches)
    {
        WriteElementStart(writer, prefix, "row", nsUri);

        bool hasHeightOverride = patchRow.ExplicitHeight.HasValue;
        bool hasPatchedCells = patchRow.Count > 0;
        foreach (XAttribute attr in xmlRow.Attributes())
        {
            if (attr.Name.Namespace == XNamespace.None)
            {
                if (hasHeightOverride &&
                    (string.Equals(attr.Name.LocalName, "ht", StringComparison.Ordinal) ||
                     string.Equals(attr.Name.LocalName, "customHeight", StringComparison.Ordinal)))
                {
                    continue;
                }

                if (hasPatchedCells && string.Equals(attr.Name.LocalName, "spans", StringComparison.Ordinal))
                {
                    continue;
                }
            }

            WriteAttribute(writer, xmlRow, attr);
        }

        if (hasHeightOverride)
        {
            writer.WriteAttributeString("ht", patchRow.ExplicitHeight!.Value.ToString("G15", CultureInfo.InvariantCulture));
            writer.WriteAttributeString("customHeight", "1");
        }

        // Gather XML cells in this row (defensively sorted for sloppy third-party templates)
        List<(int Col, XElement El)> xmlCells = [];
        int fallbackCol = 1;
        int prevCol = 0;
        bool cellsSorted = true;
        foreach (XElement cellEl in xmlRow.Elements(cName))
        {
            int c = ParseCellColumn(cellEl, fallbackCol);
            fallbackCol = c + 1;
            if (c < prevCol)
            {
                cellsSorted = false;
            }

            prevCol = c;
            xmlCells.Add((c, cellEl));
        }

        if (!cellsSorted)
        {
            xmlCells.Sort(static (a, b) => a.Col.CompareTo(b.Col));
        }

        ReadOnlySpan<CellPatch> patches = patchRow.Cells;
        int xIdx = 0;
        int pIdx = 0;

        while (xIdx < xmlCells.Count || pIdx < patches.Length)
        {
            int xCol = xIdx < xmlCells.Count ? xmlCells[xIdx].Col : int.MaxValue;
            int pCol = pIdx < patches.Length ? patches[pIdx].Column : int.MaxValue;

            if (xCol < pCol)
            {
                raw.Flush();
                XElement xCell = xmlCells[xIdx].El;
                if (clearStaleFormulaCaches && xCell.Element(fName) is not null)
                {
                    if (string.Equals(xCell.Attribute("t")?.Value, "e", StringComparison.Ordinal))
                    {
                        xCell.Attribute("t")?.Remove();
                    }

                    xCell.Elements(vName).Remove();
                }

                xCell.WriteTo(writer);
                xIdx++;
            }
            else if (pCol < xCol)
            {
                ref readonly CellPatch patch = ref patches[pIdx];
                int styleIdx = ResolvePatchedStyleForNewCell(in patch, styles, styleComposer);
                if (useFastRaw)
                {
                    WritePatchedCellRaw(ref raw, rowNum, in patch, styleIdx);
                }
                else
                {
                    WritePatchedCellXml(writer, prefix, nsUri, rowNum, in patch, styleIdx);
                }

                pIdx++;
            }
            else
            {
                XElement xCell = xmlCells[xIdx].El;
                ref readonly CellPatch patch = ref patches[pIdx];
                int baseStyleIdx = ParseStyleIndex(xCell);
                int finalStyleIdx = ResolvePatchedStyleForExistingCell(baseStyleIdx, in patch, styles, styleComposer);

                if (patch.Kind == CellPatchKind.StyleOnly)
                {
                    raw.Flush();
                    WriteXmlCellWithUpdatedStyle(writer, prefix, nsUri, xCell, finalStyleIdx, fName, vName, clearStaleFormulaCaches);
                }
                else if (useFastRaw)
                {
                    WritePatchedCellRaw(ref raw, rowNum, in patch, finalStyleIdx);
                }
                else
                {
                    WritePatchedCellXml(writer, prefix, nsUri, rowNum, in patch, finalStyleIdx);
                }

                xIdx++;
                pIdx++;
            }
        }

        raw.Flush();
        writer.WriteEndElement();
    }

    private static int ResolvePatchedStyleForNewCell(
        in CellPatch patch,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        int styleIdx = patch.ResolvedBase0Style >= 0
            ? patch.ResolvedBase0Style
            : (patch.Style is not null ? styleComposer.ResolveStyle(0, patch.Style) : 0);

        if (patch.Kind == CellPatchKind.OaDate && !styles.IsDateStyle(styleIdx))
        {
            styleIdx = styleComposer.ResolveDateStyle(styleIdx);
        }

        return styleIdx;
    }

    private static int ResolvePatchedStyleForExistingCell(
        int baseStyleIdx,
        in CellPatch patch,
        StyleSheetInfo styles,
        DynamicStyleComposer styleComposer)
    {
        int styleIdx;
        if (patch.Style is null)
        {
            styleIdx = baseStyleIdx;
        }
        else if (baseStyleIdx == 0 && patch.ResolvedBase0Style >= 0)
        {
            styleIdx = patch.ResolvedBase0Style;
        }
        else
        {
            styleIdx = styleComposer.ResolveStyle(baseStyleIdx, patch.Style);
        }

        if (patch.Kind == CellPatchKind.OaDate && !styles.IsDateStyle(styleIdx))
        {
            styleIdx = styleComposer.ResolveDateStyle(styleIdx);
        }

        return styleIdx;
    }

    private static void WritePatchedCellRaw(ref RawCharWriter raw, int rowNum, in CellPatch patch, int styleIdx)
    {
        raw.Append("<c r=\"");
        raw.AppendCellAddress(rowNum, patch.Column);
        raw.Append('"');

        if (styleIdx > 0)
        {
            raw.Append(" s=\"");
            raw.AppendInt(styleIdx);
            raw.Append('"');
        }

        switch (patch.Kind)
        {
            case CellPatchKind.StyleOnly:
            case CellPatchKind.Blank:
                raw.Append("/>");
                return;

            case CellPatchKind.SharedString:
                raw.Append(" t=\"s\"><v>");
                raw.AppendInt64(patch.Int64OrSstValue);
                raw.Append("</v></c>");
                return;

            case CellPatchKind.Boolean:
                raw.Append(patch.Int64OrSstValue != 0 ? " t=\"b\"><v>1</v></c>" : " t=\"b\"><v>0</v></c>");
                return;

            case CellPatchKind.Int64:
                raw.Append("><v>");
                raw.AppendInt64(patch.Int64OrSstValue);
                raw.Append("</v></c>");
                return;

            case CellPatchKind.Decimal:
                raw.Append("><v>");
                raw.AppendDecimal(patch.DecimalValue);
                raw.Append("</v></c>");
                return;

            case CellPatchKind.Double:
            case CellPatchKind.OaDate:
                raw.Append("><v>");
                raw.AppendDouble(patch.DoubleValue);
                raw.Append("</v></c>");
                return;

            default:
                raw.Append("/>");
                return;
        }
    }

    private static void WritePatchedCellXml(
        XmlWriter writer,
        string? prefix,
        string nsUri,
        int rowNum,
        in CellPatch patch,
        int styleIdx)
    {
        WriteElementStart(writer, prefix, "c", nsUri);
        writer.WriteAttributeString("r", new CellAddress(rowNum, patch.Column).ToRelativeString());
        if (styleIdx > 0)
        {
            writer.WriteAttributeString("s", styleIdx.ToString(CultureInfo.InvariantCulture));
        }

        switch (patch.Kind)
        {
            case CellPatchKind.SharedString:
                writer.WriteAttributeString("t", "s");
                WriteElementStart(writer, prefix, "v", nsUri);
                writer.WriteString(patch.Int64OrSstValue.ToString(CultureInfo.InvariantCulture));
                writer.WriteEndElement();
                break;

            case CellPatchKind.Boolean:
                writer.WriteAttributeString("t", "b");
                WriteElementStart(writer, prefix, "v", nsUri);
                writer.WriteString(patch.Int64OrSstValue != 0 ? "1" : "0");
                writer.WriteEndElement();
                break;

            case CellPatchKind.Int64:
                WriteElementStart(writer, prefix, "v", nsUri);
                writer.WriteString(patch.Int64OrSstValue.ToString(CultureInfo.InvariantCulture));
                writer.WriteEndElement();
                break;

            case CellPatchKind.Decimal:
                WriteElementStart(writer, prefix, "v", nsUri);
                writer.WriteString(patch.DecimalValue.ToString(CultureInfo.InvariantCulture));
                writer.WriteEndElement();
                break;

            case CellPatchKind.Double:
            case CellPatchKind.OaDate:
                WriteElementStart(writer, prefix, "v", nsUri);
                writer.WriteString(patch.DoubleValue.ToString("G17", CultureInfo.InvariantCulture));
                writer.WriteEndElement();
                break;
        }

        writer.WriteEndElement();
    }

    private static void WriteXmlCellWithUpdatedStyle(
        XmlWriter writer,
        string? prefix,
        string nsUri,
        XElement xCell,
        int finalStyleIdx,
        XName fName,
        XName vName,
        bool clearStaleFormulaCaches)
    {
        bool hasFormula = clearStaleFormulaCaches && xCell.Element(fName) is not null;

        WriteElementStart(writer, prefix, "c", nsUri);
        foreach (XAttribute attr in xCell.Attributes())
        {
            if (attr.Name.Namespace == XNamespace.None)
            {
                if (string.Equals(attr.Name.LocalName, "s", StringComparison.Ordinal))
                {
                    continue;
                }

                if (hasFormula &&
                    string.Equals(attr.Name.LocalName, "t", StringComparison.Ordinal) &&
                    string.Equals(attr.Value, "e", StringComparison.Ordinal))
                {
                    continue;
                }
            }

            WriteAttribute(writer, xCell, attr);
        }

        if (finalStyleIdx > 0)
        {
            writer.WriteAttributeString("s", finalStyleIdx.ToString(CultureInfo.InvariantCulture));
        }

        foreach (XNode child in xCell.Nodes())
        {
            if (hasFormula && child is XElement childEl && childEl.Name == vName)
            {
                continue;
            }

            child.WriteTo(writer);
        }

        writer.WriteEndElement();
    }

    private static string? ComputeMergedDimension(XElement root, XNamespace ns, WorksheetPatchBuffer? patchBuffer)
    {
        XElement? dimEl = root.Element(ns + "dimension");
        string? existingRef = dimEl?.Attribute("ref")?.Value;
        if (patchBuffer is null || !patchBuffer.HasAnyCellPatches)
        {
            return existingRef;
        }

        if (string.IsNullOrEmpty(existingRef) || !CellRange.TryParse(existingRef, out CellRange current))
        {
            return new CellRange(
                new CellAddress(patchBuffer.MinPatchedRow, patchBuffer.MinPatchedCol),
                new CellAddress(patchBuffer.MaxPatchedRow, patchBuffer.MaxPatchedCol)).ToString();
        }

        int minRow = Math.Min(current.Start.Row, patchBuffer.MinPatchedRow);
        int maxRow = Math.Max(current.End.Row, patchBuffer.MaxPatchedRow);
        int minCol = Math.Min(current.Start.Column, patchBuffer.MinPatchedCol);
        int maxCol = Math.Max(current.End.Column, patchBuffer.MaxPatchedCol);

        return new CellRange(new CellAddress(minRow, minCol), new CellAddress(maxRow, maxCol)).ToString();
    }

    private static XElement BuildMergedColsElement(
        XElement? existingColsEl,
        XNamespace ns,
        Dictionary<int, double> overriddenWidths)
    {
        // Collect existing column spans and split cleanly around overridden column indices
        List<(int Min, int Max, XElement Element)> rawSpans = [];

        if (existingColsEl is not null)
        {
            foreach (XElement colEl in existingColsEl.Elements(ns + "col"))
            {
                if (int.TryParse(colEl.Attribute("min")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int min) &&
                    int.TryParse(colEl.Attribute("max")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int max) &&
                    min >= 1 && max >= min)
                {
                    rawSpans.Add((min, max, colEl));
                }
            }
        }

        List<int> sortedOverrides = overriddenWidths.Keys.ToList();
        sortedOverrides.Sort();

        // Build final disjoint segments ordered strictly by min..max
        List<(int Min, int Max, XElement Element)> finalSpans = [];

        foreach ((int min, int max, XElement el) in rawSpans)
        {
            int curStart = min;
            for (int i = 0; i < sortedOverrides.Count; i++)
            {
                int ovCol = sortedOverrides[i];
                if (ovCol < curStart)
                {
                    continue;
                }

                if (ovCol > max)
                {
                    break;
                }

                if (ovCol > curStart)
                {
                    XElement leftSlice = new(el);
                    leftSlice.SetAttributeValue("min", curStart.ToString(CultureInfo.InvariantCulture));
                    leftSlice.SetAttributeValue("max", (ovCol - 1).ToString(CultureInfo.InvariantCulture));
                    finalSpans.Add((curStart, ovCol - 1, leftSlice));
                }

                curStart = ovCol + 1;
            }

            if (curStart <= max)
            {
                XElement rightSlice = new(el);
                rightSlice.SetAttributeValue("min", curStart.ToString(CultureInfo.InvariantCulture));
                rightSlice.SetAttributeValue("max", max.ToString(CultureInfo.InvariantCulture));
                finalSpans.Add((curStart, max, rightSlice));
            }
        }

        foreach (int col in sortedOverrides)
        {
            double width = overriddenWidths[col];
            XElement? template = null;
            for (int i = 0; i < rawSpans.Count; i++)
            {
                if (col >= rawSpans[i].Min && col <= rawSpans[i].Max)
                {
                    template = rawSpans[i].Element;
                    break;
                }
            }

            XElement newCol = template is not null ? new XElement(template) : new XElement(ns + "col");
            string colStr = col.ToString(CultureInfo.InvariantCulture);
            newCol.SetAttributeValue("min", colStr);
            newCol.SetAttributeValue("max", colStr);
            newCol.SetAttributeValue("width", Math.Round(width, 2).ToString(CultureInfo.InvariantCulture));
            newCol.SetAttributeValue("customWidth", "1");
            newCol.Attribute("bestFit")?.Remove();
            finalSpans.Add((col, col, newCol));
        }

        finalSpans.Sort(static (a, b) => a.Min.CompareTo(b.Min));

        XElement colsEl = new(ns + "cols");
        for (int i = 0; i < finalSpans.Count; i++)
        {
            colsEl.Add(finalSpans[i].Element);
        }

        return colsEl;
    }

    private static XElement BuildMergedRowBreaksElement(
        XElement? existingRowBreaksEl,
        XNamespace ns,
        SortedSet<int> addedBreaks)
    {
        SortedDictionary<int, XElement> breaksByRow = [];
        if (existingRowBreaksEl is not null)
        {
            foreach (XElement brk in existingRowBreaksEl.Elements(ns + "brk"))
            {
                if (int.TryParse(brk.Attribute("id")?.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int id) &&
                    id >= 1)
                {
                    breaksByRow[id] = new XElement(brk);
                }
            }
        }

        foreach (int afterRow in addedBreaks)
        {
            if (!breaksByRow.ContainsKey(afterRow))
            {
                breaksByRow[afterRow] = new XElement(
                    ns + "brk",
                    new XAttribute("id", afterRow.ToString(CultureInfo.InvariantCulture)),
                    new XAttribute("max", "16383"),
                    new XAttribute("man", "1"));
            }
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

        return rowBreaksEl;
    }

    private static int EstimateBufferSize(WorksheetPatchBuffer? patchBuffer)
    {
        if (patchBuffer is null || !patchBuffer.HasAnyCellPatches)
        {
            return 16_384;
        }

        long approxCells = (long)(patchBuffer.MaxPatchedRow - patchBuffer.MinPatchedRow + 1) *
                           Math.Max(1, patchBuffer.MaxPatchedCol - patchBuffer.MinPatchedCol + 1);
        long estimate = Math.Clamp(approxCells * 34L, 32_768L, 64L * 1024L * 1024L);
        return (int)estimate;
    }

    private static void WriteElementStart(XmlWriter writer, string? prefix, string localName, string nsUri)
    {
        if (string.IsNullOrEmpty(prefix))
        {
            writer.WriteStartElement(localName, nsUri);
        }
        else
        {
            writer.WriteStartElement(prefix, localName, nsUri);
        }
    }

    private static void WriteAttribute(XmlWriter writer, XElement owner, XAttribute attr)
    {
        if (attr.Name.Namespace == XNamespace.None)
        {
            writer.WriteAttributeString(attr.Name.LocalName, attr.Value);
        }
        else
        {
            string? pfx = owner.GetPrefixOfNamespace(attr.Name.Namespace);
            writer.WriteAttributeString(pfx, attr.Name.LocalName, attr.Name.NamespaceName, attr.Value);
        }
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

    private static int ParseStyleIndex(XElement cellEl)
    {
        string? sAttr = cellEl.Attribute("s")?.Value;
        return !string.IsNullOrEmpty(sAttr) &&
               int.TryParse(sAttr, NumberStyles.Integer, CultureInfo.InvariantCulture, out int s)
            ? s
            : 0;
    }

    /// <summary>
    /// Zero-allocation chunked raw XML character writer flushing directly to <see cref="XmlWriter.WriteRaw(char[], int, int)"/>.
    /// </summary>
    private ref struct RawCharWriter
    {
        private readonly XmlWriter _writer;
        private readonly char[] _buffer;
        private int _pos;

        public RawCharWriter(XmlWriter writer, int capacity)
        {
            _writer = writer;
            _buffer = new char[capacity];
            _pos = 0;
        }

        public void Append(char ch)
        {
            if (_pos >= _buffer.Length)
            {
                Flush();
            }

            _buffer[_pos++] = ch;
        }

        public void Append(string text)
        {
            if (text.Length > _buffer.Length)
            {
                Flush();
                _writer.WriteRaw(text);
                return;
            }

            if (_pos + text.Length > _buffer.Length)
            {
                Flush();
            }

            text.AsSpan().CopyTo(_buffer.AsSpan(_pos));
            _pos += text.Length;
        }

        public void AppendCellAddress(int row, int col)
        {
            if (_pos + 16 > _buffer.Length)
            {
                Flush();
            }

            _pos += CellAddress.WriteRelativeAddress(_buffer.AsSpan(_pos), row, col);
        }

        public void AppendInt(int value)
        {
            if (_pos + 16 > _buffer.Length)
            {
                Flush();
            }

            if (value.TryFormat(_buffer.AsSpan(_pos), out int written, provider: CultureInfo.InvariantCulture))
            {
                _pos += written;
            }
        }

        public void AppendInt64(long value)
        {
            if (_pos + 24 > _buffer.Length)
            {
                Flush();
            }

            if (value.TryFormat(_buffer.AsSpan(_pos), out int written, provider: CultureInfo.InvariantCulture))
            {
                _pos += written;
            }
        }

        public void AppendDecimal(decimal value)
        {
            if (_pos + 40 > _buffer.Length)
            {
                Flush();
            }

            if (value.TryFormat(_buffer.AsSpan(_pos), out int written, default, CultureInfo.InvariantCulture))
            {
                _pos += written;
            }
        }

        public void AppendDouble(double value)
        {
            if (_pos + 32 > _buffer.Length)
            {
                Flush();
            }

            if (value.TryFormat(_buffer.AsSpan(_pos), out int written, "G17", CultureInfo.InvariantCulture))
            {
                _pos += written;
            }
        }

        public void Flush()
        {
            if (_pos > 0)
            {
                _writer.WriteRaw(_buffer, 0, _pos);
                _pos = 0;
            }
        }
    }
}
