using System.Xml.Linq;

namespace SheetPdf.OpenXml;

internal static class OpenXmlNamespaces
{
    public static readonly XNamespace Main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public static readonly XNamespace StrictMain = "http://purl.oclc.org/ooxml/spreadsheetml/main";

    public static readonly XNamespace OfficeRelationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace StrictOfficeRelationships = "http://purl.oclc.org/ooxml/officeDocument/relationships";

    public static readonly XNamespace PackageRelationships = "http://schemas.openxmlformats.org/package/2006/relationships";
    public static readonly XNamespace ContentTypes = "http://schemas.openxmlformats.org/package/2006/content-types";
    public static readonly XNamespace DrawingSpreadsheet = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
    public static readonly XNamespace DrawingMain = "http://schemas.openxmlformats.org/drawingml/2006/main";

    private const string TransitionalRelPrefix = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
    private const string StrictRelPrefix = "http://purl.oclc.org/ooxml/officeDocument/relationships/";

    public static XNamespace GetSpreadsheetNamespace(XElement? root) =>
        root is not null && !string.IsNullOrEmpty(root.Name.NamespaceName)
            ? root.Name.Namespace
            : Main;

    public static string? GetRelationshipId(XElement element, string localAttributeName = "id") =>
        element.Attribute(OfficeRelationships + localAttributeName)?.Value
        ?? element.Attribute(StrictOfficeRelationships + localAttributeName)?.Value;

    public static bool IsOfficeRelationshipType(string? relationshipType, string expectedKind)
    {
        if (string.IsNullOrEmpty(relationshipType))
        {
            return false;
        }

        return string.Equals(relationshipType, string.Concat(TransitionalRelPrefix, expectedKind), StringComparison.OrdinalIgnoreCase) ||
               string.Equals(relationshipType, string.Concat(StrictRelPrefix, expectedKind), StringComparison.OrdinalIgnoreCase);
    }

    public static string GetRelationshipTypeForNamespace(XNamespace spreadsheetNamespace, string kind) =>
        spreadsheetNamespace == StrictMain
            ? string.Concat(StrictRelPrefix, kind)
            : string.Concat(TransitionalRelPrefix, kind);
}
