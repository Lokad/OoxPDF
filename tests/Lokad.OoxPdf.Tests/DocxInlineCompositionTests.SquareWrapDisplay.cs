using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxSquareWrapKeepsStandaloneDisplayFractionVisible()
    {
        const string fixture = "Composition/composed-static-cell-report";
        const string target = "https://example.org/method";
        XNamespace wp = WordprocessingDrawingNamespace;
        XNamespace a = DrawingNamespace;
        XNamespace r = RelationshipsNamespace;

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            PdfPage noWrap = Render(wrap: false);
            PdfPage wrapped = Render(wrap: true);
            PdfRectangle picture = ReadPictureRangeFrame(wrapped);
            TestAssert.Equal(ReadPictureRangeFrame(noWrap), picture);
            TestAssert.Equal(noWrap.Images.Single().Image.ResourceKey, wrapped.Images.Single().Image.ResourceKey);

            // The no-wrap rule still uses the original full body width. This
            // intentionally places it behind the opaque picture.
            PdfRectangle unwrappedRule = ReadVisibleFilledRectangles(noWrap)
                .Single(rect => rect.Height is > 0d and < 2d && rect.Width > 10d);
            TestAssert.True(unwrappedRule.X >= picture.X && unwrappedRule.X + unwrappedRule.Width <= picture.X + picture.Width &&
                unwrappedRule.Y >= picture.Y && unwrappedRule.Y + unwrappedRule.Height <= picture.Y + picture.Height,
                "A picture without wrapping keeps the display fraction in its original overlapping slot.");

            var numerator = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, "x+2", mathOnly: true);
            var denominator = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, "y", mathOnly: true);
            TestAssert.Equal(4, numerator.Count + denominator.Count);
            PdfRectangle rule = ReadVisibleFractionRule(ReadVisibleFilledRectangles(wrapped), numerator[0].Origin,
                numerator[^1].Origin, denominator[0].Origin, denominator[^1].Origin);
            TestAssert.True(rule.X >= picture.X + picture.Width && rule.Y > picture.Y &&
                rule.Y + rule.Height < picture.Y + picture.Height &&
                numerator.Concat(denominator).All(glyph => glyph.Ink.X >= picture.X + picture.Width),
                "The entire fraction fits beside the picture in the wide right interval, without dropping below it.");
            var opening = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, "Opening prose.");
            TestAssert.True(picture.X - opening[0].Origin.X is > 0d && picture.X - opening[0].Origin.X < rule.Width,
                "The left interval exists but is too narrow for the complete fraction.");
            TestAssert.True(opening.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(noWrap, "Opening prose.")),
                "The opening line retains the picture's original source owner.");
            PortableRenderingTests.ReadPaintedSourceLabel(wrapped, "Trailing prose.");
            var link = wrapped.Annotations.Single(annotation => annotation.Uri == target);
            TestAssert.True(Math.Abs(link.X - picture.X) < .01d && Math.Abs(link.Y - picture.Y) < .01d &&
                Math.Abs(link.Width - picture.Width) < .01d && Math.Abs(link.Height - picture.Height) < .01d,
                "The surviving picture click covers the actually painted raster.");

            PdfPage Render(bool wrap)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = ReadMutation(fixture, mode, false, false, (xml, w, m) =>
                {
                    var body = xml.Root!.Element(w + "body")!;
                    XElement pictureDrawing = body.Descendants(wp + "inline").Single();
                    XElement graphic = new(pictureDrawing.Element(a + "graphic")!);
                    XElement dimensions = graphic.Descendants(a + "xfrm").Single().Element(a + "ext")!;
                    dimensions.SetAttributeValue("cx", 300 * 12700);
                    dimensions.SetAttributeValue("cy", 56 * 12700);
                    XElement anchor = new(wp + "anchor", new XAttribute("simplePos", 0), new XAttribute("relativeHeight", 0),
                        new XAttribute("behindDoc", 0), new XAttribute("locked", 0), new XAttribute("layoutInCell", 1),
                        new XAttribute("allowOverlap", 1),
                        new XElement(wp + "simplePos", new XAttribute("x", 0), new XAttribute("y", 0)),
                        Position("positionH", "page", 48), Position("positionV", "line", 24),
                        new XElement(wp + "extent", new XAttribute("cx", 300 * 12700), new XAttribute("cy", 56 * 12700)),
                        wrap ? new XElement(wp + "wrapSquare", new XAttribute("wrapText", "bothSides")) : new XElement(wp + "wrapNone"),
                        new XElement(wp + "docPr", new XAttribute("id", 1), new XAttribute("name", "Linked picture"),
                            new XElement(a + "hlinkClick", new XAttribute(r + "id", "link"))), graphic);
                    XElement fraction = new(m + "oMath", new XElement(m + "f", FractionPart("num", "x+2"), FractionPart("den", "y")));
                    body.ReplaceNodes(
                        new XElement(w + "p", Spacing(w, 480, "exact"), new XElement(w + "r", new XElement(w + "drawing", anchor)),
                            Run(w, "Opening prose.")),
                        new XElement(w + "p", Spacing(w, 240, "auto"), new XElement(m + "oMathPara", fraction)),
                        new XElement(w + "p", Spacing(w, 480, "exact"), Run(w, "Trailing prose.")),
                        new XElement(w + "sectPr",
                            new XElement(w + "pgSz", new XAttribute(w + "w", 12240), new XAttribute(w + "h", 15840)),
                            new XElement(w + "pgMar", new[] { "top", "right", "bottom", "left" }.Select(edge => new XAttribute(w + edge, 720)))));

                    XElement FractionPart(string name, string text) => new(m + name,
                        new XElement(m + "r", new XElement(m + "t", text)));
                }, diagnosticSink: diagnostics.Add);
                PdfPage page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
                TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_EQUATION" ||
                    diagnostic.PartName != "/word/document.xml"),
                    "The standalone source fraction must reach native painting.");
                return page;
            }
        }

        XElement Position(string axis, string frame, int points) => new(wp + axis,
            new XAttribute("relativeFrom", frame), new XElement(wp + "posOffset", points * 12700));

        static XElement Spacing(XNamespace w, int line, string rule) => new(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
            new XAttribute(w + "line", line), new XAttribute(w + "lineRule", rule)));

        static XElement Run(XNamespace w, string text) => new(w + "r", new XElement(w + "t", text));
    }
}
