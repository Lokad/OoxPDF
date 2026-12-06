using System.Xml.Linq;

namespace Lokad.OoxPdf.Ooxml;

// Single home for OOXML namespace URIs. Per-file XNamespace copies had
// drifted into near-identical declarations (Drawing x8, Presentation x6),
// so new code should use these instead of redeclaring the strings.
// Names keep the historical Namespace suffix so existing usages compile
// unchanged once a file adds using static OoxNamespaces.
internal static class OoxNamespaces
{
    public static readonly XNamespace DrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/main";
    public static readonly XNamespace DrawingSvgNamespace = "http://schemas.microsoft.com/office/drawing/2016/SVG/main";
    public static readonly XNamespace DrawingHyperlinkColorNamespace = "http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor";
    public static readonly XNamespace PictureNamespace = "http://schemas.openxmlformats.org/drawingml/2006/picture";
    public static readonly XNamespace PresentationNamespace = "http://schemas.openxmlformats.org/presentationml/2006/main";
    public static readonly XNamespace ChartNamespace = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    public static readonly XNamespace DiagramNamespace = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
    public static readonly XNamespace WordprocessingNamespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    public static readonly XNamespace WordprocessingDrawingNamespace = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    public static readonly XNamespace Office2010WordDrawingNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
    public static readonly XNamespace MathNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/math";
    public static readonly XNamespace RelationshipsNamespace = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    public static readonly XNamespace PackageRelationshipsNamespace = "http://schemas.openxmlformats.org/package/2006/relationships";
    public static readonly XNamespace VmlNamespace = "urn:schemas-microsoft-com:vml";
    public static readonly XNamespace OfficeVmlNamespace = "urn:schemas-microsoft-com:office:office";
    public static readonly XNamespace Office2010WordNamespace = "http://schemas.microsoft.com/office/word/2010/wordml";
    public static readonly XNamespace WordprocessingShapeNamespace = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
    public static readonly XNamespace Office2012WordNamespace = "http://schemas.microsoft.com/office/word/2012/wordml";
    public static readonly XNamespace ContentTypesNamespace = "http://schemas.openxmlformats.org/package/2006/content-types";
    public static readonly XNamespace SpreadsheetNamespace = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    public static readonly XNamespace MarkupCompatibilityNamespace = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    public static readonly XNamespace ChartStyle2010Namespace = "http://schemas.microsoft.com/office/drawing/2007/8/2/chart";
    public static readonly XNamespace Chart2013Namespace = "http://schemas.microsoft.com/office/drawing/2012/chart";

    // Retain Strict origin after adapting common DOCX vocabulary. Other Strict
    // families remain unsupported and must not become silently blank conversions.
    public static bool IsStrictOoxmlNamespace(string? namespaceName)
    {
        return namespaceName?.StartsWith("http://purl.oclc.org/ooxml/", StringComparison.Ordinal) == true;
    }

    public static bool HasStrictOoxmlOrigin(XDocument? document)
    {
        return IsStrictOoxmlNamespace(document?.Root?.Name.NamespaceName) ||
            (document is not null && OoxStrictDocx.HasNormalizedRoot(document));
    }

    // Strict relationship arcs name the same targets under a purl family (O02).
    // Normalizing at parse keeps every relationship-type comparison working for
    // both dialects; package-level (OPC) relationship namespaces are unchanged
    // in Strict and pass through untouched.
    public static string NormalizeRelationshipType(string type)
    {
        const string strictPrefix = "http://purl.oclc.org/ooxml/officeDocument/relationships/";
        const string transitionalPrefix = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/";
        return type.StartsWith(strictPrefix, StringComparison.Ordinal)
            ? transitionalPrefix + type.Substring(strictPrefix.Length)
            : type;
    }
}
