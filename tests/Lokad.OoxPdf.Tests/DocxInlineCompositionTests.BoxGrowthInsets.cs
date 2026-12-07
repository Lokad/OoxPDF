using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxGrowingInlineBoxesRetainCompleteChildInkAcrossContainers()
    {
        foreach (string story in new[] { "body", "cell", "header", "footer" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var source = ReadGrowingInlineBox(story, mode, 20d, 15d);
            var page = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode))
                .RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            AssertSourceLabelsPaint(page, mode, GrowthLabels(), "growing " + story);
        }
    }

    public static void DocxGrowingInlineBoxFrameOwnsBothVerticalInsets()
    {
        foreach (double scale in new[] { 1d, .75d })
        {
            var source = ReadGrowingInlineBox("body", OoxPdfDocxMarkupMode.Final, 0d, 0d);
            var box = source.Paragraphs.Single(paragraph => paragraph.InlineTextBoxes.Count != 0).InlineTextBoxes.Single();
            var measurer = new DocxTests.FamilyWidthTextMeasurer();
            DocxInlineTextBoxLayout Place(DocxInlineTextBox candidate) => TestAssert.NotNull(
                DocxLayoutEngine.CreateInlineTextBoxLayout(candidate, 0, 0d, 400d * scale, 0d,
                    DocxTextAlignment.Left, measurer, 36d, scale, 1, default));
            var original = Place(box);
            foreach (var (top, bottom, topValue, bottomValue) in new[]
            {
                (20d, 0d, "254000", "0"),
                (0d, 15d, "0", "190500"),
                (20d, 15d, "254000", "190500"),
                (20.5d, 15.25d, "20.5pt", "15.25pt")
            })
            {
                var actual = Place(box with { TextBoxInsetTopValue = topValue, TextBoxInsetBottomValue = bottomValue });
                TestAssert.True(Math.Abs(actual.BoxHeight - original.BoxHeight - (top + bottom) * scale) < .000001d,
                    "Growing a frame retains each authored inset in the container's scale.");
                TestAssert.True(Math.Abs(actual.TextLines[0].BaselineY - original.TextLines[0].BaselineY + top * scale) < .000001d,
                    "The top inset moves children; the bottom inset owns following clearance.");
            }
        }
    }

    public static void DocxFixedInlineCellBoxClipsOverflowWithoutGrowingRow()
    {
        var labels = GrowthLabels();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            const string trailer = "NEXT ROW LABEL";
            var fixedPage = Render(fixedHeight: true);
            var flowingPage = Render(fixedHeight: false);
            AssertSourceLabelsPaint(fixedPage, mode, [.. labels[..2], trailer], "fixed inline box");
            AssertSourceLabelsPaint(flowingPage, mode, [.. labels, trailer], "inline box with ordinary flow");
            AssertLaterLinesAreClipped(fixedPage);
            TestAssert.True(TrailerBaseline(fixedPage) > TrailerBaseline(flowingPage) + 35d,
                "The next row starts below the authored frame without reserving the hidden box lines.");

            PdfPage Render(bool fixedHeight)
            {
                var source = ReadGrowingInlineBox("cell", mode, 0d, 0d, (xml, w, _) =>
                {
                    XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                    XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
                    XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                    var box = xml.Descendants(wp + "inline").Single(element => element.Descendants(wps + "wsp").Any());
                    box.Descendants(a + "prstGeom").Single().SetAttributeValue("prst", "rect");
                    var properties = box.Descendants(wps + "bodyPr").Single();
                    properties.SetAttributeValue("anchor", "t");
                    properties.Element(a + "spAutoFit")!.Remove();
                    if (fixedHeight) properties.Add(new XElement(a + "noAutofit"));
                    foreach (var extent in box.Descendants().Where(element =>
                                 (element.Name == wp + "extent" || element.Name == a + "ext") && element.Attribute("cy") is not null))
                        extent.SetAttributeValue("cy", 24 * 12700);
                    foreach (var spacing in box.Descendants(w + "spacing"))
                        spacing.SetAttributeValue(w + "lineRule", "exact");
                    box.Ancestors(w + "tr").First().AddAfterSelf(new XElement(w + "tr",
                        new XElement(w + "tc", new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", trailer))))));
                });
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            }

            double TrailerBaseline(PdfPage page) =>
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                    .Single(show => show.Text.Trim() == trailer).Y;

            void AssertLaterLinesAreClipped(PdfPage page)
            {
                foreach (var frame in DocxNoteClippingTests.ReadPhysicalPaintFrames(page))
                foreach (var show in DocxCommentsTests.ReadEmbeddedGlyphTextShows(new(page.Width, page.Height, frame.Block, page.Fonts)))
                {
                    if (!labels.Skip(2).Contains(show.Text.Trim(), StringComparer.Ordinal)) continue;
                    var font = show.Font.Font;
                    foreach (char character in show.Text.Where(character => !char.IsWhiteSpace(character)))
                    {
                        TestAssert.True(font.TryGetGlyphBounds(font.MapCodePoint(character), out var ink),
                            "The portable font supplies the clipped glyph.");
                        double glyphTop = (show.Y + ink.YMax * show.Size / font.UnitsPerEm) * frame.Transform.M22 + frame.Transform.M32;
                        TestAssert.True(glyphTop <= frame.Clip.Y + .01d, "Later box lines leave no ink below the fixed frame.");
                    }
                }
            }
        }
    }

    private static string[] GrowthLabels() => Enumerable.Range(1, 6).Select(index => "GROWTH LINE " + index + " pyg").ToArray();

    private static DocxDocument ReadGrowingInlineBox(string story, OoxPdfDocxMarkupMode mode, double top, double bottom,
        Action<XDocument, XNamespace, XNamespace>? mutate = null)
    {
        string fixture = story == "body" ? "inline-box-body-equation-inline-box-valid" : "inline-box-math-" + story;
        return ReadMutation("InlineBoxMath/" + fixture, mode, false, false, (xml, w, m) =>
        {
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            XNamespace wps = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            var content = xml.Descendants(w + "txbxContent").Single();
            content.ReplaceNodes(GrowthLabels().Select(label => new XElement(w + "p", new XElement(w + "pPr",
                new XElement(w + "spacing", new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0"),
                    new XAttribute(w + "line", "240"), new XAttribute(w + "lineRule", "auto"))),
                new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "rFonts",
                    new XAttribute(w + "ascii", "Arial"), new XAttribute(w + "hAnsi", "Arial")),
                    new XElement(w + "sz", new XAttribute(w + "val", "20"))), new XElement(w + "t", label)))));
            var properties = xml.Descendants(wps + "bodyPr").Single();
            properties.SetAttributeValue("tIns", top * 12700d);
            properties.SetAttributeValue("bIns", bottom * 12700d);
            properties.Elements().Where(element => element.Name == a + "spAutoFit" || element.Name == a + "normAutofit" || element.Name == a + "noAutofit").Remove();
            properties.Add(new XElement(a + "spAutoFit"));
            xml.Descendants().Where(element => element.Name == m + "oMath" || element.Name == m + "oMathPara").Remove();
            foreach (var extent in xml.Descendants().Where(element => (element.Name == wp + "extent" || element.Name == a + "ext") && element.Attribute("cy") is not null))
                extent.SetAttributeValue("cy", 18 * 12700);
            mutate?.Invoke(xml, w, m);
        }, partOverride: story is "header" or "footer" ? "word/inline-box-" + story + ".xml" : null);
    }
}
