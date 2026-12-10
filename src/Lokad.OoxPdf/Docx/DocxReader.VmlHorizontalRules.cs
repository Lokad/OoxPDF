using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static DocxHorizontalRule? ReadVmlHorizontalRuleShape(XElement shape, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace, office = OfficeVmlNamespace;
        if (shape.Name != VmlNamespace + "rect" || shape.HasElements ||
            shape.Parent is not { } pict || pict.Name != w + "pict" ||
            pict.Parent is not { } run || run.Name != w + "r" ||
            DocxSourceXml.FindStoredSourceOwner(run, token) is not { } paragraph || paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name != w + "body" ||
            OoxXml.TrimXmlToken((string?)shape.Attribute(office + "hr")) is not ("t" or "true" or "1") ||
            OoxXml.TrimXmlToken((string?)shape.Attribute(office + "hrstd")) is not ("t" or "true" or "1") ||
            (string?)shape.Attribute(office + "hralign") != "center" ||
            OoxXml.TrimXmlToken((string?)shape.Attribute("stroked")) is not ("f" or "false" or "0") ||
            (string?)shape.Attribute("fillcolor") is not ['#', ..] fill ||
            !RgbColor.TryParse(fill[1..], out var color) ||
            shape.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                !(attribute.Name.Namespace == office && attribute.Name.LocalName is "hr" or "hrstd" or "hralign") &&
                !(attribute.Name.Namespace == XNamespace.None && attribute.Name.LocalName is "id" or "alt" or "style" or "fillcolor" or "stroked")) ||
            (string?)shape.Attribute("style") is not { } style)
            return null;

        // The rule owns a blank paragraph slot. Read the stored content so
        // bookmarks and editing containers leave the same visible owner.
        if (pict.Elements().Take(2).Count() != 1 ||
            DocxSourceXml.EnumerateStoredInlineContent(paragraph, token).Any(child =>
                !(child.Parent == paragraph && child.Name == w + "pPr") &&
                !IsTransparentDrawingBoundaryMarker(child) && (child.Name != w + "r" ||
                    child.Elements().Any(payload => payload.Name != w + "rPr" && payload != pict))))
            return null;

        double? width = null;
        double? height = null;
        ReadOnlySpan<char> declarations = style;
        foreach (Range range in declarations.Split(';'))
        {
            token.ThrowIfCancellationRequested();
            var declaration = declarations[range].Trim();
            if (declaration.IsEmpty) continue;
            int colon = declaration.IndexOf(':');
            if (colon < 1) return null;
            var name = declaration[..colon].Trim();
            var value = declaration[(colon + 1)..].Trim();
            if ((name.Equals("mso-width-percent", StringComparison.OrdinalIgnoreCase) ||
                 name.Equals("mso-height-percent", StringComparison.OrdinalIgnoreCase)) && value.SequenceEqual("0"))
                continue;
            if (name.Equals("width", StringComparison.OrdinalIgnoreCase) && width is null &&
                TryParseVmlLengthPoints(value.ToString(), out double wpt, allowNonPositive: true) && wpt >= 0d)
                width = wpt;
            else if (name.Equals("height", StringComparison.OrdinalIgnoreCase) && height is null &&
                TryParseVmlLengthPoints(value.ToString(), out double hpt))
                height = hpt;
            else
                return null;
        }

        return width is double wPoints && height is double hPoints ? new(wPoints, hPoints, color) : null;
    }
}
