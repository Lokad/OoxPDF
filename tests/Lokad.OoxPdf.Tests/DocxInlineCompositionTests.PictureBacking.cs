using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxRectangularSvgPictureBackingMatchesSameFramePaint()
    {
        const string fixture = "docx-svg-alpha";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        const string green = "00FF00";
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var renderer = MathContentControlRenderer(mode);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var ordinary = Render(ReadMutation(fixture, mode, false, false));
        var shape = Render(ReadShapeBacking());
        var svg = Render(ReadMutation(fixture, mode, false, false, (xml, _, _) =>
        {
            var root = xml.Root!;
            XNamespace ns = root.Name.Namespace;
            var foreground = root.Element(ns + "rect")!;
            foreground.AddBeforeSelf(new XElement(ns + "rect", new XAttribute("width", "120"),
                new XAttribute("height", "60"), new XAttribute("fill", "#" + green)));
        }, partOverride: "word/media/vector.svg"));

        var frame = Regex.Match(svg.Content, @"(?m)^([-\d.]+) ([-\d.]+) (144) (72) re W n\r?$");
        TestAssert.True(frame.Success && svg.Content.Contains("0 1 0 rg", StringComparison.Ordinal),
            "The SVG control paints green over the retained Word picture frame.");
        var backing = DocxParagraphShadingTests.ReadRectangles(shape.Content).Single(rect => rect.Color == green);
        TestAssert.Equal((double.Parse(frame.Groups[1].Value, CultureInfo.InvariantCulture),
            double.Parse(frame.Groups[2].Value, CultureInfo.InvariantCulture), 144d, 72d),
            (backing.X, backing.Y, backing.Width, backing.Height));
        int gradient = shape.Content.IndexOf(" sh", StringComparison.Ordinal);
        TestAssert.True(gradient > backing.Position, "The backing paints before the overlapping transparent gradient.");
        TestAssert.Equal(ordinary.Shadings.Count, shape.Shadings.Count);
        TestAssert.Equal(DocxPageFootnoteNumberingTests.DecodeText(ordinary), DocxPageFootnoteNumberingTests.DecodeText(shape));
        foreach (XElement color in new[]
        {
            new XElement(a + "srgbClr", new XAttribute("val", "FF00FF"), new XElement(a + "inv")),
            new XElement(a + "scrgbClr", new XAttribute("r", "0"), new XAttribute("g", "100000"), new XAttribute("b", "0")),
            new XElement(a + "prstClr", new XAttribute("val", "lime")),
            new XElement(a + "hslClr", new XAttribute("hue", "7200000"), new XAttribute("sat", "100000"), new XAttribute("lum", "50000"))
        })
        {
            TestAssert.Equal(shape.Content, Render(ReadShapeBacking(color)).Content);
            TestAssert.Equal(ordinary.Content, Render(ReadShapeBacking(color, alpha: "0")).Content);
        }
        TestAssert.Equal(shape.Content, Render(ReadShapeBacking(
            precedingColor: new XElement(a + "prstClr", new XAttribute("val", "red")))).Content);
        TestAssert.Equal(ordinary.Content, Render(ReadShapeBacking(alpha: "0")).Content);
        TestAssert.Equal(ordinary.Content, Render(ReadShapeBacking(noFill: true)).Content);
        TestAssert.True(diagnostics.Count == 0, "Both picture layers and neutral controls convert without diagnostics.");

        PdfPage Render(DocxDocument source) =>
            renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();

        DocxDocument ReadShapeBacking(XElement? color = null, string? alpha = null, bool noFill = false,
            XElement? precedingColor = null) =>
            ReadMutation(fixture, mode, false, false, (xml, _, _) =>
            {
                var shapeProperties = xml.Descendants(OoxNamespaces.PictureNamespace + "spPr").Single();
                var declaration = color is null ? new XElement(a + "srgbClr", new XAttribute("val", green)) : new XElement(color);
                if (alpha is not null) declaration.Add(new XElement(a + "alpha", new XAttribute("val", alpha)));
                shapeProperties.Add(noFill ? new XElement(a + "noFill") :
                    new XElement(a + "solidFill", precedingColor, declaration));
            });
    }
}
