using System.IO.Compression;
using System.Text;
using SheetPdf.Bridge;
using SheetPdf.OpenXml;

namespace SheetPdf.Tests;

public sealed class FormulaEvaluatorTests
{
    [Fact]
    public void FormulaValue_TryGetNumber_FollowsExcelScalarCoercionRules()
    {
        Assert.True(FormulaValue.Empty.TryGetNumber(out double emptyNum));
        Assert.Equal(0.0, emptyNum);

        Assert.True(FormulaValue.FromBoolean(true).TryGetNumber(out double trueNum));
        Assert.Equal(1.0, trueNum);

        Assert.True(FormulaValue.FromBoolean(false).TryGetNumber(out double falseNum));
        Assert.Equal(0.0, falseNum);

        Assert.True(FormulaValue.FromText(" 12.5 ").TryGetNumber(out double parsedNum));
        Assert.Equal(12.5, parsedNum);

        Assert.False(FormulaValue.FromText("OK").TryGetNumber(out _));
        Assert.False(FormulaValue.FromNumber(double.NaN).TryGetNumber(out _));
    }

    [Fact]
    public void FormulaValue_TryGetBool_FollowsExcelIfConditionRules()
    {
        Assert.True(FormulaValue.FromBoolean(true).TryGetBool(out bool bTrue));
        Assert.True(bTrue);

        Assert.True(FormulaValue.FromNumber(2.5).TryGetBool(out bool numTrue));
        Assert.True(numTrue);

        Assert.True(FormulaValue.FromNumber(0.0).TryGetBool(out bool numFalse));
        Assert.False(numFalse);

        Assert.True(FormulaValue.Empty.TryGetBool(out bool emptyFalse));
        Assert.False(emptyFalse);

        // Excel rejects text strings inside IF() logical conditions.
        Assert.False(FormulaValue.FromText("TRUE").TryGetBool(out _));
    }

    [Fact]
    public void FormulaValue_AsText_FormatsAllKindsWithInvariantCulture()
    {
        Assert.Equal(string.Empty, FormulaValue.Empty.AsText());
        Assert.Equal("TRUE", FormulaValue.FromBoolean(true).AsText());
        Assert.Equal("FALSE", FormulaValue.FromBoolean(false).AsText());
        Assert.Equal("1234.5", FormulaValue.FromNumber(1234.5).AsText());
        Assert.Equal("Approved", FormulaValue.FromText("Approved").AsText());
    }

    [Fact]
    public void TryEvaluateValue_ReturnsTypedNumberTextBooleanEmptyAndFormulaResults()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1"><v>42.5</v></c>
              <c r="B1" t="inlineStr"><is><t>Approved</t></is></c>
              <c r="C1" t="b"><v>1</v></c>
              <c r="D1"><f>A1*2</f></c>
              <c r="E1" t="str"><f>UNSUPPORTED_FN(A1)</f><v>Cached Text</v></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        FormulaValue? num = eval.TryEvaluateValue(sheet, CellAddress.Parse("A1"));
        Assert.Equal(FormulaValueKind.Number, num?.Kind);
        Assert.Equal(42.5, num?.NumberValue);

        FormulaValue? text = eval.TryEvaluateValue(sheet, CellAddress.Parse("B1"));
        Assert.Equal(FormulaValueKind.Text, text?.Kind);
        Assert.Equal("Approved", text?.TextValue);
        Assert.Null(eval.TryEvaluate(sheet, CellAddress.Parse("B1")));

        FormulaValue? flag = eval.TryEvaluateValue(sheet, CellAddress.Parse("C1"));
        Assert.Equal(FormulaValueKind.Boolean, flag?.Kind);
        Assert.True(flag?.BoolValue);
        Assert.Equal(1.0, eval.TryEvaluate(sheet, CellAddress.Parse("C1")));

        FormulaValue? formulaNum = eval.TryEvaluateValue(sheet, CellAddress.Parse("D1"));
        Assert.Equal(FormulaValueKind.Number, formulaNum?.Kind);
        Assert.Equal(85.0, formulaNum?.NumberValue);

        FormulaValue? cachedFallback = eval.TryEvaluateValue(sheet, CellAddress.Parse("E1"));
        Assert.Equal(FormulaValueKind.Text, cachedFallback?.Kind);
        Assert.Equal("Cached Text", cachedFallback?.TextValue);

        FormulaValue? missing = eval.TryEvaluateValue(sheet, CellAddress.Parse("Z9"));
        Assert.Equal(FormulaValueKind.Empty, missing?.Kind);
    }

    [Fact]
    public void FormulaParser_EvaluatesStringIf_IfError_CaseInsensitiveComparison_AndConcatenation()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1"><v>150</v></c>
              <c r="B1" t="inlineStr"><is><t>Approved</t></is></c>
              <c r="C1"><v>0</v></c>
            </row>
            <row r="2">
              <c r="A2"><f>IF(A1&gt;0,"OK","No")</f></c>
              <c r="B2"><f>IF(C1&gt;0,"OK","No")</f></c>
              <c r="C2"><f>IFERROR(10/C1,"N/A")</f></c>
              <c r="D2"><f>IF(B1="approved","Yes","No")</f></c>
              <c r="E2"><f>B1&amp;" - "&amp;A1</f></c>
              <c r="F2"><f>10+5&amp;" items"</f></c>
              <c r="G2"><f>IF(Z9="","Blank","Filled")</f></c>
              <c r="H2"><f>IF(C1&gt;0,"OnlyTrue")</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        Assert.Equal("OK", eval.TryEvaluateValue(sheet, CellAddress.Parse("A2"))?.TextValue);
        Assert.Equal("No", eval.TryEvaluateValue(sheet, CellAddress.Parse("B2"))?.TextValue);
        Assert.Equal("N/A", eval.TryEvaluateValue(sheet, CellAddress.Parse("C2"))?.TextValue);
        Assert.Equal("Yes", eval.TryEvaluateValue(sheet, CellAddress.Parse("D2"))?.TextValue);
        Assert.Equal("Approved - 150", eval.TryEvaluateValue(sheet, CellAddress.Parse("E2"))?.TextValue);
        Assert.Equal("15 items", eval.TryEvaluateValue(sheet, CellAddress.Parse("F2"))?.TextValue);
        Assert.Equal("Blank", eval.TryEvaluateValue(sheet, CellAddress.Parse("G2"))?.TextValue);

        FormulaValue? twoArgFalse = eval.TryEvaluateValue(sheet, CellAddress.Parse("H2"));
        Assert.Equal(FormulaValueKind.Boolean, twoArgFalse?.Kind);
        Assert.False(twoArgFalse?.BoolValue);
    }

    [Fact]
    public void ExcelToPdfConverter_RendersEvaluatedStringAndBooleanFormulasWithoutCachedXmlValues()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1"><v>150</v></c>
              <c r="B1" t="inlineStr"><is><t>Approved</t></is></c>
              <c r="C1"><v>0</v></c>
            </row>
            <row r="2">
              <c r="A2"><f>IF(A1&gt;100,"PASS","FAIL")</f></c>
              <c r="B2"><f>IFERROR(10/C1,"N/A")</f></c>
              <c r="C2"><f>B1&amp;" - "&amp;A1</f></c>
              <c r="D2"><f>A1&gt;100</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        PdfDocument doc = ExcelToPdfConverter.ConvertToDocument(ms.ToArray(), new PdfExportOptions
        {
            Fonts = new FontRegistry(),
            EvaluateFormulas = true
        });
        doc.CompressStreams = false;

        string rawPdf = Encoding.Latin1.GetString(doc.ToBytes());
        Assert.Contains("(PASS)", rawPdf, StringComparison.Ordinal);
        Assert.Contains("(N/A)", rawPdf, StringComparison.Ordinal);
        Assert.Contains("(Approved - 150)", rawPdf, StringComparison.Ordinal);
        Assert.Contains("(TRUE)", rawPdf, StringComparison.Ordinal);
    }

    [Fact]
    public void FormulaFunctions_EvaluatesLogicAndTextFunctions()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1"><v>10</v></c>
              <c r="B1"><v>0</v></c>
              <c r="C1" t="inlineStr"><is><t>  Sheet   Pdf  </t></is></c>
              <c r="D1" t="inlineStr"><is><t>VN-2027-001</t></is></c>
            </row>
            <row r="2">
              <c r="A2"><f>AND(A1&gt;0,B1=0)</f></c>
              <c r="B2"><f>AND(A1:B1)</f></c>
              <c r="C2"><f>OR(A1:B1)</f></c>
              <c r="D2"><f>NOT(B1)</f></c>
              <c r="E2"><f>IF(AND(A1&gt;5,NOT(B1)),"Ready","Hold")</f></c>
            </row>
            <row r="3">
              <c r="A3"><f>LEN(D1)</f></c>
              <c r="B3"><f>LEFT(D1,2)</f></c>
              <c r="C3"><f>RIGHT(D1,3)</f></c>
              <c r="D3"><f>MID(D1,4,4)</f></c>
              <c r="E3"><f>TRIM(C1)</f></c>
              <c r="F3"><f>UPPER(TRIM(C1))</f></c>
              <c r="G3"><f>LOWER(D1)</f></c>
              <c r="H3"><f>CONCAT(LEFT(D1,2),"-",RIGHT(D1,3))</f></c>
              <c r="I3"><f>CONCATENATE(B3,C3)</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        Assert.True(eval.TryEvaluateValue(sheet, CellAddress.Parse("A2"))?.BoolValue);
        Assert.False(eval.TryEvaluateValue(sheet, CellAddress.Parse("B2"))?.BoolValue);
        Assert.True(eval.TryEvaluateValue(sheet, CellAddress.Parse("C2"))?.BoolValue);
        Assert.True(eval.TryEvaluateValue(sheet, CellAddress.Parse("D2"))?.BoolValue);
        Assert.Equal("Ready", eval.TryEvaluateValue(sheet, CellAddress.Parse("E2"))?.TextValue);

        Assert.Equal(11.0, eval.TryEvaluateValue(sheet, CellAddress.Parse("A3"))?.NumberValue);
        Assert.Equal("VN", eval.TryEvaluateValue(sheet, CellAddress.Parse("B3"))?.TextValue);
        Assert.Equal("001", eval.TryEvaluateValue(sheet, CellAddress.Parse("C3"))?.TextValue);
        Assert.Equal("2027", eval.TryEvaluateValue(sheet, CellAddress.Parse("D3"))?.TextValue);
        Assert.Equal("Sheet Pdf", eval.TryEvaluateValue(sheet, CellAddress.Parse("E3"))?.TextValue);
        Assert.Equal("SHEET PDF", eval.TryEvaluateValue(sheet, CellAddress.Parse("F3"))?.TextValue);
        Assert.Equal("vn-2027-001", eval.TryEvaluateValue(sheet, CellAddress.Parse("G3"))?.TextValue);
        Assert.Equal("VN-001", eval.TryEvaluateValue(sheet, CellAddress.Parse("H3"))?.TextValue);
        Assert.Equal("VN001", eval.TryEvaluateValue(sheet, CellAddress.Parse("I3"))?.TextValue);
    }

    [Fact]
    public void FormulaFunctions_EvaluatesCountIfAndSumIf()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="B1"><v>100</v></c>
            </row>
            <row r="2">
              <c r="A2" t="inlineStr"><is><t>paid-vip</t></is></c>
              <c r="B2"><v>250</v></c>
            </row>
            <row r="3">
              <c r="A3" t="inlineStr"><is><t>Void</t></is></c>
              <c r="B3"><v>50</v></c>
            </row>
            <row r="4">
              <c r="B4"><v>75</v></c>
            </row>
            <row r="5">
              <c r="A5" t="inlineStr"><is><t>A*1</t></is></c>
              <c r="B5"><v>300</v></c>
            </row>
            <row r="6">
              <c r="A6" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="B6" t="inlineStr"><is><t>N/A</t></is></c>
            </row>
            <row r="7">
              <c r="A7" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="D1"><f>COUNTIF(A1:A6,"paid")</f></c>
              <c r="D2"><f>COUNTIF(A1:A6,"paid*")</f></c>
              <c r="D3"><f>COUNTIF(A1:A6,"a~*?")</f></c>
              <c r="D4"><f>COUNTIF(A1:A6,"")</f></c>
              <c r="D5"><f>COUNTIF(A1:A6,"&lt;&gt;")</f></c>
              <c r="D6"><f>COUNTIF(B1:B6,"&gt;=100")</f></c>
              <c r="D7"><f>COUNTIF(A1:A6,A7)</f></c>
              <c r="E1"><f>SUMIF(B1:B6,"&gt;100")</f></c>
              <c r="E2"><f>SUMIF(A1:A6,"paid*",B1:B6)</f></c>
              <c r="E3"><f>SUMIF(A1:A6,"",B1:B6)</f></c>
              <c r="E4"><f>SUMIF(A1:A6,"&lt;&gt;Void",B1:B6)</f></c>
              <c r="E5"><f>SUMIF(A1:A6,"Paid",B1)</f></c>
              <c r="E6"><f>SUMIF(A1:A1048576,"Paid",B1:B1048576)</f></c>
              <c r="E7"><f>COUNTIF(A1:A1048576,"")</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("D1")));
        Assert.Equal(3.0, eval.TryEvaluate(sheet, CellAddress.Parse("D2")));
        Assert.Equal(1.0, eval.TryEvaluate(sheet, CellAddress.Parse("D3")));
        Assert.Equal(1.0, eval.TryEvaluate(sheet, CellAddress.Parse("D4")));
        Assert.Equal(5.0, eval.TryEvaluate(sheet, CellAddress.Parse("D5")));
        Assert.Equal(3.0, eval.TryEvaluate(sheet, CellAddress.Parse("D6")));
        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("D7")));

        Assert.Equal(550.0, eval.TryEvaluate(sheet, CellAddress.Parse("E1")));
        Assert.Equal(350.0, eval.TryEvaluate(sheet, CellAddress.Parse("E2")));
        Assert.Equal(75.0, eval.TryEvaluate(sheet, CellAddress.Parse("E3")));
        Assert.Equal(725.0, eval.TryEvaluate(sheet, CellAddress.Parse("E4")));
        Assert.Equal(100.0, eval.TryEvaluate(sheet, CellAddress.Parse("E5")));
        Assert.Equal(100.0, eval.TryEvaluate(sheet, CellAddress.Parse("E6")));
        Assert.Equal(1_048_570.0, eval.TryEvaluate(sheet, CellAddress.Parse("E7")));
    }

    [Fact]
    public void FormulaFunctions_EvaluatesCountIfsAndSumIfs()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1" t="inlineStr"><is><t>North</t></is></c>
              <c r="B1" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="C1"><v>100</v></c>
            </row>
            <row r="2">
              <c r="A2" t="inlineStr"><is><t>North</t></is></c>
              <c r="B2" t="inlineStr"><is><t>Pending</t></is></c>
              <c r="C2"><v>250</v></c>
            </row>
            <row r="3">
              <c r="A3" t="inlineStr"><is><t>South</t></is></c>
              <c r="B3" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="C3"><v>300</v></c>
            </row>
            <row r="4">
              <c r="A4" t="inlineStr"><is><t>North</t></is></c>
              <c r="B4" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="C4"><v>150</v></c>
            </row>
            <row r="5">
              <c r="C5"><v>90</v></c>
            </row>
            <row r="6">
              <c r="E1"><f>COUNTIFS(A1:A5,"North",B1:B5,"Paid")</f></c>
              <c r="E2"><f>COUNTIFS(A1:A5,"North",C1:C5,"&gt;=150")</f></c>
              <c r="E3"><f>COUNTIFS(A1:A1048576,"",B1:B1048576,"")</f></c>
              <c r="E4"><f>COUNTIFS(A1:A1048576,"",C1:C1048576,"&gt;0")</f></c>
              <c r="E5"><f>SUMIFS(C1:C5,A1:A5,"North",B1:B5,"Paid")</f></c>
              <c r="E6"><f>SUMIFS(C1:C1048576,A1:A1048576,"North",C1:C1048576,"&gt;100")</f></c>
              <c r="E7"><f>SUMIFS(C1:C5,A1:A5,"",B1:B5,"")</f></c>
              <c r="E8"><f>SUMIFS(C1:C5,A1:A4,"North")</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("E1")));
        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("E2")));
        Assert.Equal(1_048_572.0, eval.TryEvaluate(sheet, CellAddress.Parse("E3")));
        Assert.Equal(1.0, eval.TryEvaluate(sheet, CellAddress.Parse("E4")));
        Assert.Equal(250.0, eval.TryEvaluate(sheet, CellAddress.Parse("E5")));
        Assert.Equal(400.0, eval.TryEvaluate(sheet, CellAddress.Parse("E6")));
        Assert.Equal(90.0, eval.TryEvaluate(sheet, CellAddress.Parse("E7")));
        // Mismatched range dimensions must fail cleanly (null) rather than misaligning rows.
        Assert.Null(eval.TryEvaluate(sheet, CellAddress.Parse("E8")));
    }

    [Fact]
    public void FormulaParser_EvaluatesWholeColumnRanges()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="B1"><v>100</v></c>
            </row>
            <row r="2">
              <c r="A2" t="inlineStr"><is><t>Open</t></is></c>
              <c r="B2"><v>250</v></c>
            </row>
            <row r="3">
              <c r="A3" t="inlineStr"><is><t>Paid</t></is></c>
              <c r="B3"><v>300</v></c>
            </row>
            <row r="4">
              <c r="D1"><f>SUM(B:B)</f></c>
              <c r="D2"><f>COUNTIF(A:A,"Paid")</f></c>
              <c r="D3"><f>SUMIF($A:$A,"Paid",$B:$B)</f></c>
              <c r="D4"><f>SUMIFS(B:B,A:A,"Paid",B:B,"&gt;150")</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        Assert.Equal(650.0, eval.TryEvaluate(sheet, CellAddress.Parse("D1")));
        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("D2")));
        Assert.Equal(400.0, eval.TryEvaluate(sheet, CellAddress.Parse("D3")));
        Assert.Equal(300.0, eval.TryEvaluate(sheet, CellAddress.Parse("D4")));
    }

    [Fact]
    public void FormulaFunctions_EvaluatesIndexAndMatch()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1" t="inlineStr"><is><t>SKU-01</t></is></c>
              <c r="B1" t="inlineStr"><is><t>Keyboard</t></is></c>
              <c r="C1"><v>10</v></c>
              <c r="D1"><v>300</v></c>
            </row>
            <row r="2">
              <c r="A2" t="inlineStr"><is><t>SKU-02</t></is></c>
              <c r="B2" t="inlineStr"><is><t>Monitor</t></is></c>
              <c r="C2"><v>20</v></c>
              <c r="D2"><v>200</v></c>
            </row>
            <row r="3">
              <c r="A3" t="inlineStr"><is><t>SKU-03</t></is></c>
              <c r="B3" t="inlineStr"><is><t>Mouse</t></is></c>
              <c r="C3"><v>30</v></c>
              <c r="D3"><v>100</v></c>
            </row>
            <row r="5">
              <c r="F1"><f>MATCH("sku-02",A1:A3,0)</f></c>
              <c r="F2"><f>MATCH("Mon*",B:B,0)</f></c>
              <c r="F3"><f>MATCH(25,C1:C3,1)</f></c>
              <c r="F4"><f>MATCH(250,D1:D3,-1)</f></c>
              <c r="F5"><f>INDEX(A1:C3,2,2)</f></c>
              <c r="F6"><f>INDEX(A1:D1,3)</f></c>
              <c r="F7"><f>INDEX(B1:B3,MATCH("SKU-03",A1:A3,0))</f></c>
              <c r="F8"><f>IFERROR(INDEX(B1:B3,MATCH("NONE",A1:A3,0)),"Not Found")</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("F1")));
        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("F2")));
        Assert.Equal(2.0, eval.TryEvaluate(sheet, CellAddress.Parse("F3")));
        Assert.Equal(1.0, eval.TryEvaluate(sheet, CellAddress.Parse("F4")));
        Assert.Equal("Monitor", eval.TryEvaluateValue(sheet, CellAddress.Parse("F5"))?.TextValue);
        Assert.Equal(10.0, eval.TryEvaluate(sheet, CellAddress.Parse("F6")));
        Assert.Equal("Mouse", eval.TryEvaluateValue(sheet, CellAddress.Parse("F7"))?.TextValue);
        Assert.Equal("Not Found", eval.TryEvaluateValue(sheet, CellAddress.Parse("F8"))?.TextValue);
    }

    [Fact]
    public void FormulaFunctions_EvaluatesVLookupExactAndApproximate()
    {
        string rowsXml = """
            <row r="1">
              <c r="A1" t="inlineStr"><is><t>SKU-01</t></is></c>
              <c r="B1" t="inlineStr"><is><t>Keyboard</t></is></c>
              <c r="C1"><v>45</v></c>
              <c r="D1"><v>0</v></c>
              <c r="E1" t="inlineStr"><is><t>Standard</t></is></c>
            </row>
            <row r="2">
              <c r="A2" t="inlineStr"><is><t>SKU-02</t></is></c>
              <c r="B2" t="inlineStr"><is><t>Monitor</t></is></c>
              <c r="C2"><v>220</v></c>
              <c r="D2"><v>100</v></c>
              <c r="E2" t="inlineStr"><is><t>Silver</t></is></c>
            </row>
            <row r="3">
              <c r="A3" t="inlineStr"><is><t>SKU-03</t></is></c>
              <c r="B3" t="inlineStr"><is><t>Mouse</t></is></c>
              <c r="C3"><v>25</v></c>
              <c r="D3"><v>500</v></c>
              <c r="E3" t="inlineStr"><is><t>Gold</t></is></c>
            </row>
            <row r="5">
              <c r="G1"><f>VLOOKUP("sku-02",A1:C3,2,FALSE)</f></c>
              <c r="G2"><f>VLOOKUP("SKU-0*",A:C,3,0)</f></c>
              <c r="G3"><f>VLOOKUP(250,D1:E3,2,TRUE)</f></c>
              <c r="G4"><f>VLOOKUP(600,D1:E3,2)</f></c>
              <c r="G5"><f>VLOOKUP("SKU-01",A1:C3,4,FALSE)</f></c>
              <c r="G6"><f>IFERROR(VLOOKUP("MISSING",A:C,2,FALSE),"N/A")</f></c>
            </row>
            """;

        using MemoryStream ms = CreateSingleSheetWorkbook(rowsXml);
        WorkbookStructure wb = WorkbookStructure.Load(XlsxPackage.Load(ms));
        WorksheetDescriptor sheet = wb.GetWorksheet("Sheet1");
        ExcelFormulaEvaluator eval = new(wb);

        Assert.Equal("Monitor", eval.TryEvaluateValue(sheet, CellAddress.Parse("G1"))?.TextValue);
        Assert.Equal(45.0, eval.TryEvaluate(sheet, CellAddress.Parse("G2")));
        Assert.Equal("Silver", eval.TryEvaluateValue(sheet, CellAddress.Parse("G3"))?.TextValue);
        Assert.Equal("Gold", eval.TryEvaluateValue(sheet, CellAddress.Parse("G4"))?.TextValue);
        Assert.Null(eval.TryEvaluateValue(sheet, CellAddress.Parse("G5")));
        Assert.Equal("N/A", eval.TryEvaluateValue(sheet, CellAddress.Parse("G6"))?.TextValue);
    }

    private static MemoryStream CreateSingleSheetWorkbook(string sheetDataRowsXml)
    {
        MemoryStream ms = new();
        using (ZipArchive zip = new(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            WriteZipEntry(zip, "[Content_Types].xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
                  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
                </Types>
                """);

            WriteZipEntry(zip, "_rels/.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
                </Relationships>
                """);

            WriteZipEntry(zip, "xl/workbook.xml", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """);

            WriteZipEntry(zip, "xl/_rels/workbook.xml.rels", """
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
                </Relationships>
                """);

            WriteZipEntry(zip, "xl/worksheets/sheet1.xml", $"""
                <?xml version="1.0" encoding="UTF-8" standalone="yes"?>
                <worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
                  <sheetData>{sheetDataRowsXml}</sheetData>
                </worksheet>
                """);
        }

        ms.Position = 0;
        return ms;
    }

    private static void WriteZipEntry(ZipArchive zip, string path, string content)
    {
        ZipArchiveEntry entry = zip.CreateEntry(path);
        using StreamWriter writer = new(entry.Open(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
        writer.Write(content);
    }
}
