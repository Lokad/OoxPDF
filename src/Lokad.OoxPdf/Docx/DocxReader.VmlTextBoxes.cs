using System.Globalization;
using System.Xml.Linq;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    // A flat, unpainted VML textbox with explicit margin offsets has the same
    // ownership and frame as a no-wrap DrawingML textbox. Project only this
    // carrier, so bookmark, image and paragraph readers see the same story.
    private static void ProjectPositionedVmlTextBoxes(XDocument document, DocxStyleSet styles,
        OoxPdfDocxMarkupMode markupMode, CancellationToken token, ref List<PositionedVmlTextBoxProjection>? projections)
    {
        XNamespace w = WordprocessingNamespace;
        if (document.Root?.Element(w + "body") is not { } body) return;
        Dictionary<XElement, (XElement Content, VmlTextBoxFrame Frame)>? candidates = null;
        foreach (XElement paragraph in body.Elements(w + "p"))
        {
            token.ThrowIfCancellationRequested();
            foreach (XElement run in paragraph.Elements(w + "r"))
            {
                token.ThrowIfCancellationRequested();
                if (run.Element(w + "pict") is not { } pict ||
                    run.Elements().Any(child => child != pict && child.Name != w + "rPr") ||
                    !TryReadPositionedVmlTextBox(pict, out var content, out var frame))
                    continue;

                string? styleId = ReadEffectiveParagraphStyleId(paragraph.Element(w + "pPr"), styles);
                if (ResolveRunProperties(run.Element(w + "rPr"), styleId, ReadCharacterStyleId(run), styles, null, out _).Hidden == true)
                    continue;

                (candidates ??= new(ReferenceEqualityComparer.Instance)).Add(pict, (content, frame));
            }
        }

        if (candidates is null) return;
        // A picture in field instructions or a cached field result belongs to
        // that field. Only promote carriers from the ordinary paragraph flow.
        ReadComplexFieldFlow(body, markupMode, token, pict => candidates.Remove(pict));
        foreach (var (pict, (content, frame)) in candidates)
        {
            token.ThrowIfCancellationRequested();
            XNamespace wp = WordprocessingDrawingNamespace, a = DrawingNamespace, wps = WordprocessingShapeNamespace;
            var textBox = new XElement(wps + "txbx");
            var shape = new XElement(wps + "wsp",
                new XElement(wps + "spPr",
                    new XElement(a + "prstGeom", new XAttribute("prst", "rect")),
                    new XElement(a + "noFill"), new XElement(a + "ln", new XElement(a + "noFill"))),
                textBox,
                new XElement(wps + "bodyPr", new XAttribute("lIns", 0), new XAttribute("tIns", 0),
                    new XAttribute("rIns", 0), new XAttribute("bIns", 0)));
            var anchor = new XElement(wp + "anchor", new XAttribute("relativeHeight", frame.ZOrder),
                new XElement(wp + "positionH", new XAttribute("relativeFrom", "margin"), new XElement(wp + "posOffset", frame.X)),
                new XElement(wp + "positionV", new XAttribute("relativeFrom", "margin"), new XElement(wp + "posOffset", frame.Y)),
                new XElement(wp + "extent", new XAttribute("cx", frame.Width), new XAttribute("cy", frame.Height)),
                new XElement(wp + "wrapNone"),
                new XElement(a + "graphic", new XElement(a + "graphicData", new XAttribute("uri", wps.NamespaceName), shape)));
            var drawing = new XElement(w + "drawing", anchor);

            // Move the existing story during this read. The package caches
            // its XML, so restore the original nodes even on cancellation.
            var projection = new PositionedVmlTextBoxProjection(pict, drawing, content, content.Parent!, content.NextNode);
            (projections ??= []).Add(projection);
            content.Remove();
            textBox.Add(content);
            pict.ReplaceWith(drawing);
        }
    }

    private readonly record struct VmlTextBoxFrame(int X, int Y, int Width, int Height, uint ZOrder);

    private static bool TryReadPositionedVmlTextBox(XElement pict, out XElement content, out VmlTextBoxFrame frame)
    {
        content = null!;
        frame = default;
        XNamespace v = VmlNamespace, w = WordprocessingNamespace;
        var owners = pict.Elements().Where(child => child.Name != v + "shapetype").Take(2).ToArray();
        if (owners is not [var shape] || shape.Name != v + "shape" ||
            shape.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != XNamespace.None ||
                 attribute.Name.LocalName is not ("id" or "type" or "style" or "filled" or "stroked"))) ||
            shape.Attribute("type") is { } type && !IsStockVmlTextBoxType(pict, type.Value) ||
            (string?)shape.Attribute("filled") is not ("f" or "false" or "0") ||
            (string?)shape.Attribute("stroked") is not ("f" or "false" or "0") ||
            shape.Elements().Take(2).ToArray() is not [var box] || box.Name != v + "textbox" ||
            box.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "inset") ||
            ((string?)box.Attribute("inset"))?.Split(',') is not [var left, var top, var right, var bottom] ||
            !IsZeroLength(left) || !IsZeroLength(top) || !IsZeroLength(right) || !IsZeroLength(bottom) ||
            box.Elements().Take(2).ToArray() is not [var story] || story.Name != w + "txbxContent" ||
            !story.HasElements || story.Elements().Any(child => child.Name != w + "p") ||
            (string?)shape.Attribute("style") is not { } style)
            return false;

        var properties = new Dictionary<string, string>(StringComparer.Ordinal);
        ReadOnlySpan<char> declarations = style;
        foreach (Range range in declarations.Split(';'))
        {
            var declaration = declarations[range].Trim();
            if (declaration.IsEmpty) continue;
            int separator = declaration.IndexOf(':');
            if (separator <= 0) return false;
            string name = declaration[..separator].Trim().ToString().ToLowerInvariant();
            if (name is not ("position" or "mso-position-horizontal-relative" or "mso-position-vertical-relative" or
                "mso-position-horizontal" or "mso-position-vertical" or "margin-left" or "margin-top" or "width" or "height" or "z-index") ||
                !properties.TryAdd(name, declaration[(separator + 1)..].Trim().ToString()))
                return false;
        }

        if (!properties.Remove("position", out var position) || !position.Equals("absolute", StringComparison.OrdinalIgnoreCase) ||
            !properties.Remove("mso-position-horizontal-relative", out var horizontal) || !horizontal.Equals("margin", StringComparison.OrdinalIgnoreCase) ||
            !properties.Remove("mso-position-vertical-relative", out var vertical) || !vertical.Equals("margin", StringComparison.OrdinalIgnoreCase) ||
            !IsDefaultOrAbsolute("mso-position-horizontal") || !IsDefaultOrAbsolute("mso-position-vertical") ||
            !ReadEmus("margin-left", out int x) || !ReadEmus("margin-top", out int y) ||
            !ReadEmus("width", out int width) || width <= 0 || !ReadEmus("height", out int height) || height <= 0)
            return false;

        uint zOrder = 0;
        if (properties.Remove("z-index", out var stacking) &&
            !uint.TryParse(stacking, NumberStyles.None, CultureInfo.InvariantCulture, out zOrder))
            return false;
        content = story;
        frame = new(x, y, width, height, zOrder);
        return true;

        bool IsDefaultOrAbsolute(string name) =>
            !properties.Remove(name, out var value) || value.Equals("absolute", StringComparison.OrdinalIgnoreCase);

        static bool IsZeroLength(string value) => TryParseVmlLengthPoints(value, out double points, allowNonPositive: true) && points == 0d;

        bool ReadEmus(string name, out int result)
        {
            result = 0;
            if (!properties.Remove(name, out var value) || !TryParseVmlLengthPoints(value, out double points, allowNonPositive: true))
                return false;
            double emus = Math.Round(points * 12700d);
            if (emus is < int.MinValue or > int.MaxValue) return false;
            result = (int)emus;
            return true;
        }
    }

    private static bool IsStockVmlTextBoxType(XElement pict, string reference)
    {
        XNamespace v = VmlNamespace, office = OfficeVmlNamespace;
        if (!reference.StartsWith('#') || reference.Length == 1) return false;
        string id = reference[1..];
        if (pict.Elements(v + "shapetype").Where(type => (string?)type.Attribute("id") == id)
                .Take(2).ToArray() is not [var type])
            return false;

        // Office's rectangular textbox type. A custom type can substitute
        // its own text rectangle independently of the shape's paint.
        return (string?)type.Attribute(office + "spt") == "202" &&
            (string?)type.Attribute("coordsize") is null or "21600,21600" &&
            (string?)type.Attribute("path") is null or "m,l,21600r21600,l21600,xe" &&
            type.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == office + "spt" ||
                attribute.Name.Namespace == XNamespace.None && attribute.Name.LocalName is ("id" or "coordsize" or "path")) &&
            type.Elements().All(child => child.Name == v + "stroke" ||
                child.Name == v + "path" && !child.HasElements && child.Attributes().All(attribute =>
                    attribute.IsNamespaceDeclaration || attribute.Name == "gradientshapeok" || attribute.Name == office + "connecttype"));
    }

    private sealed record PositionedVmlTextBoxProjection(XElement Pict, XElement Drawing, XElement Content,
        XElement TextBox, XNode? FollowingContentNode)
    {
        public void Restore()
        {
            Drawing.ReplaceWith(Pict);
            Content.Remove();
            if (FollowingContentNode is { } next) next.AddBeforeSelf(Content);
            else TextBox.Add(Content);
        }
    }
}
