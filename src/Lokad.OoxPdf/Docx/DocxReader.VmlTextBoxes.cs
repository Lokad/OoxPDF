using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Pptx;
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
        foreach (var block in EnumerateRevisionScopedChildren(body.Elements(), markupMode, token, ParagraphFlowBlocks))
        {
            token.ThrowIfCancellationRequested();
            XElement paragraph = block.Element;
            if (paragraph.Name != w + "p" ||
                DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false) != body)
                continue;
            foreach (XElement run in paragraph.Elements(w + "r"))
            {
                token.ThrowIfCancellationRequested();
                if (run.Element(w + "pict") is not { } pict ||
                    run.Elements().Any(child => child != pict && child.Name != w + "rPr") ||
                    !TryReadPositionedVmlTextBox(pict, out var content, out var frame))
                    continue;

                if (IsHiddenDrawingRun(run, styles)) continue;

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

    private static bool TryReadStockBodyVmlTextBox(XElement paragraph, int block, CancellationToken token,
        out XElement content, out DocxFloatingDrawing drawing)
    {
        content = null!;
        drawing = null!;
        XNamespace w = WordprocessingNamespace, v = VmlNamespace, w10 = "urn:schemas-microsoft-com:office:word";
        if (paragraph.Elements().FirstOrDefault(child => child.Name != w + "pPr") is not { } payload ||
            DocxSourceXml.FindSingleStoredInlineRun(payload, token) is not { } run ||
            run.Element(w + "pict") is not { } pict ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name != w + "body" ||
            paragraph.Element(w + "pPr")?.Elements().Any(property => property.Name != w + "jc") == true ||
            payload.ElementsAfterSelf().Any(child => child.Name != w + "pPr") ||
            run.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            run.Elements().Any(child => child != pict) ||
            pict.Elements().Take(3).ToArray() is not [var type, var shape] ||
            shape.Name != v + "shape" || (string?)shape.Attribute("type") is not { } reference || !IsStockVmlTextBoxType(pict, reference) ||
            type.Elements(v + "stroke").Any(stroke => stroke.HasElements || stroke.Attributes().Any(attribute =>
                !attribute.IsNamespaceDeclaration && (attribute.Name != "joinstyle" || attribute.Value != "miter"))) ||
            shape.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && (attribute.Name.Namespace != XNamespace.None ||
                attribute.Name.LocalName is not ("id" or "type" or "style" or "fillcolor"))) ||
            (string?)shape.Attribute("fillcolor") is not ['#', ..] fill || !RgbColor.TryParse(fill[1..], out var color) ||
            shape.Elements().Take(3).ToArray() is not [var box, var wrap] || box.Name != v + "textbox" ||
            box.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            wrap.Name != w10 + "wrap" || wrap.HasElements || (string?)wrap.Attribute("type") != "topAndBottom" ||
            wrap.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "type" &&
                !(attribute.Name.Namespace == XNamespace.None && attribute.Name.LocalName is "anchorx" or "anchory" && attribute.Value == "text")) ||
            box.Elements().Take(2).ToArray() is not [var story] || story.Name != w + "txbxContent" ||
            story.Elements().Take(2).ToArray() is not [var note] || note.Name != w + "p" ||
            !note.Elements().Any() || note.Elements().Any(textRun => textRun.Name != w + "r" ||
                textRun.Elements().Take(2).ToArray() is not [var text] || text.Name != w + "t" || text.HasElements) ||
            !TryReadStockVmlWrapSize(shape, out int width, out int height, out uint zOrder))
            return false;

        // Word uses column and paragraph references when the corresponding
        // VML text anchor is omitted. The solid outline extends by half its width.
        content = story;
        drawing = new DocxFloatingDrawing(null, null, null, null, null, zOrder.ToString(CultureInfo.InvariantCulture), "0", null, null, null,
            width.ToString(CultureInfo.InvariantCulture), height.ToString(CultureInfo.InvariantCulture), "column", null, "0", "paragraph", null, "0",
            DocxFloatingWrapKind.TopAndBottom, null, null, null, block, block,
            "91440", "45720", "91440", "45720", "9525", "000000")
        {
            LayoutBlockIndex = block, IsLegacyParagraphFrame = true, IsVmlBodyTextBox = true,
            WrapEffectExtentPoints = (.375d, .375d, .375d, .375d), TextBoxBackingFill = (color, 1d)
        };
        return true;
    }

    private static bool TryReadStockVmlWrapSize(XElement shape, out int width, out int height, out uint zOrder)
    {
        width = height = 0;
        zOrder = 0;
        if (ReadVmlTextBoxStyle(shape) is not { } properties) return false;
        return properties.Remove("position", out var position) && position.Equals("absolute", StringComparison.OrdinalIgnoreCase) &&
            properties.Remove("margin-left", out var left) && TryParseVmlLengthPoints(left, out double x, allowNonPositive: true) && x == 0d &&
            properties.Remove("margin-top", out var top) && TryParseVmlLengthPoints(top, out double y, allowNonPositive: true) && y == 0d &&
            properties.Remove("z-index", out var z) && uint.TryParse(z, NumberStyles.None, CultureInfo.InvariantCulture, out zOrder) &&
            ReadSize("width", out width) && ReadSize("height", out height) && properties.Count == 0;

        bool ReadSize(string name, out int extent)
        {
            extent = 0;
            if (!properties.Remove(name, out var value) || !TryParseVmlLengthPoints(value, out double points)) return false;
            double emu = Math.Round(points * 12700d);
            if (emu is < 1d or > int.MaxValue) return false;
            extent = (int)emu;
            return true;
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
            !story.HasElements || story.Elements().Any(child => child.Name != w + "p"))
            return false;

        if (ReadVmlTextBoxStyle(shape) is not { } properties ||
            !properties.Remove("position", out var position) || !position.Equals("absolute", StringComparison.OrdinalIgnoreCase) ||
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
        if (properties.Count != 0) return false;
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

    private static Dictionary<string, string>? ReadVmlTextBoxStyle(XElement shape)
    {
        if ((string?)shape.Attribute("style") is not { } style) return null;
        var properties = new Dictionary<string, string>(StringComparer.Ordinal);
        ReadOnlySpan<char> declarations = style;
        foreach (Range range in declarations.Split(';'))
        {
            var declaration = declarations[range].Trim();
            if (declaration.IsEmpty) continue;
            int separator = declaration.IndexOf(':');
            if (separator <= 0) return null;
            string name = declaration[..separator].Trim().ToString().ToLowerInvariant();
            if (!properties.TryAdd(name, declaration[(separator + 1)..].Trim().ToString())) return null;
        }
        return properties;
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
