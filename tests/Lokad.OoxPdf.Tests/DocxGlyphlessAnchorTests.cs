using System.Globalization;
using System.IO.Compression;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxGlyphlessAnchorTests
{
    public static void DocxGlyphlessFloatingImagePaintsWithoutFontPrograms()
    {
        string input = CreateDocument();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage page = Render(input, new EmptyProgramResolver(), mode, geometry).Single();
            TestAssert.Equal(0, page.Fonts.Count);
            double[] frame = PaintedFrame(page);
            double[] expected = [144d, 72d, 234d, page.Height - 149d];
            TestAssert.True(frame.Zip(expected).All(p => Math.Abs(p.First - p.Second) < .001d), "Fontless drawing placement keeps the source extent, centered column and5pt paragraph offset.");
        }
    }

    public static void DocxGlyphlessFloatingFramesMatchAnExplicitFontControl()
    {
        string input = CreateDocument();
        foreach (var (mode, geometry) in Views())
        {
            double[] missing = PaintedFrame(Render(input, new EmptyProgramResolver(), mode, geometry).Single());
            double[] available = PaintedFrame(Render(input, new PortableRenderingTests.PinnedResolver(), mode, geometry).Single());
            TestAssert.True(missing.Zip(available).All(p => Math.Abs(p.First - p.Second) < .001d), "An unavailable font does not change a glyphless floating picture's physical frame.");
        }
    }

    public static void DocxFloatingPicturesUseFixedPageMarginFrames()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XDocument document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement anchor = document.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "extent")!.SetAttributeValue("cx", 24 * 12700);
        anchor.Element(wp + "extent")!.SetAttributeValue("cy", 16 * 12700);
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        XElement margins = document.Descendants(w + "pgMar").Single();
        margins.SetAttributeValue(w + "left", 1680);
        margins.SetAttributeValue(w + "right", 1200);
        margins.SetAttributeValue(w + "top", 960);
        margins.SetAttributeValue(w + "bottom", 1920);
        var resolver = new EmptyProgramResolver();

        foreach (var (mode, geometry) in Views().Append((OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.ReserveMarkupMargin)))
        foreach (var (horizontal, vertical, placement, x, y) in new[]
        {
            ("leftMargin", "topMargin", "align", 30, 16),
            ("rightMargin", "bottomMargin", "align", 570, 736),
            ("rightMargin", "bottomMargin", "posOffset", 564, 703)
        })
        {
            string control = WritePosition("page", "page", "posOffset", x * 12700, y * 12700);
            string relative = placement == "align"
                ? WritePosition(horizontal, vertical, placement, "center", "center")
                : WritePosition(horizontal, vertical, placement, 12 * 12700, 7 * 12700);
            PdfPage expected = Render(control, resolver, mode, geometry).Single();
            PdfPage actual = Render(relative, resolver, mode, geometry).Single();
            double[] frame = PaintedFrame(actual);
            TestAssert.True(frame.SequenceEqual(PaintedFrame(expected)), "The margin band and page coordinate describe the same painted frame.");
            TestAssert.Equal(expected.Content, actual.Content);
        }

        string WritePosition(string horizontal, string vertical, string placement, object x, object y)
        {
            XElement h = anchor.Element(wp + "positionH")!;
            XElement v = anchor.Element(wp + "positionV")!;
            h.SetAttributeValue("relativeFrom", horizontal);
            v.SetAttributeValue("relativeFrom", vertical);
            h.ReplaceNodes(new XElement(wp + placement, x));
            v.ReplaceNodes(new XElement(wp + placement, y));
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }
    }

    public static void DocxFloatingPicturesResolveFacingPageMarginBands()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement first = document.Descendants(w + "p").Single();
        XElement anchor = first.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "extent")!.SetAttributeValue("cx", 24 * 12700);
        anchor.Element(wp + "extent")!.SetAttributeValue("cy", 16 * 12700);
        anchor.Element(wp + "positionV")!.SetAttributeValue("relativeFrom", "page");
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        var second = new XElement(first);
        second.AddFirst(new XElement(w + "pPr", new XElement(w + "pageBreakBefore")));
        first.AddAfterSelf(second);
        XElement margins = document.Descendants(w + "pgMar").Single();
        margins.SetAttributeValue(w + "left", 1680);
        margins.SetAttributeValue(w + "right", 1200);
        var resolver = new EmptyProgramResolver();

        foreach (var (mode, geometry) in Views())
        foreach (var (axis, authored, onOdd, onEven, placement) in new[]
        {
            ("positionH", ("insideMargin", "152400"), ("leftMargin", "152400"), ("rightMargin", "152400"), "posOffset"),
            ("positionH", ("outsideMargin", "center"), ("rightMargin", "center"), ("leftMargin", "center"), "align"),
            ("positionH", ("page", "inside"), ("page", "left"), ("page", "right"), "align"),
            ("positionH", ("margin", "outside"), ("margin", "right"), ("margin", "left"), "align"),
            ("positionH", ("column", "inside"), ("column", "left"), ("column", "right"), "align"),
            ("positionH", ("column", "outside"), ("column", "right"), ("column", "left"), "align"),
            ("positionV", ("insideMargin", "50800"), ("topMargin", "50800"), ("bottomMargin", "50800"), "posOffset"),
            ("positionV", ("outsideMargin", "center"), ("bottomMargin", "center"), ("topMargin", "center"), "align")
        })
        {
            PdfPage[] expected = RenderAt(onOdd, onEven);
            PdfPage[] actual = RenderAt(authored, authored);
            TestAssert.Equal(2, actual.Length);
            for (int page = 0; page < actual.Length; page++)
            {
                TestAssert.True(PaintedFrame(expected[page]).SequenceEqual(PaintedFrame(actual[page])),
                    "Facing margins and alignment follow the physical page of each drawing.");
                TestAssert.Equal(expected[page].Content, actual[page].Content);
            }

            PdfPage[] RenderAt((string Reference, string Value) odd, (string Reference, string Value) even)
            {
                var variant = new XDocument(document);
                if (axis == "positionV")
                {
                    XElement verticalMargins = variant.Descendants(w + "pgMar").Single();
                    verticalMargins.SetAttributeValue(w + "top", 1920);
                    verticalMargins.SetAttributeValue(w + "bottom", 960);
                }
                XElement[] positions = variant.Descendants(wp + axis).ToArray();
                positions[0].SetAttributeValue("relativeFrom", odd.Reference);
                positions[1].SetAttributeValue("relativeFrom", even.Reference);
                positions[0].ReplaceNodes(new XElement(wp + placement, odd.Value));
                positions[1].ReplaceNodes(new XElement(wp + placement, even.Value));
                parts["word/document.xml"] = TestFixtures.Utf8(variant.ToString(SaveOptions.DisableFormatting));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry);
            }
        }
    }

    public static void DocxFloatingSvgPreservesColumnInsideAlignment()
    {
        const string svgFill = "0.133 0.333 0.8 rg";
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var (authored, authoredDiagnostics) = RenderVariant();
            TestAssert.Contains(svgFill, authored.Content);
            var (paddedReferences, referenceDiagnostics) = RenderVariant(reference: " \tcolumn\r\n ", verticalReference: " \tparagraph\r\n ");
            TestAssert.Equal(authored.Content, paddedReferences.Content);
            TestAssert.True(authoredDiagnostics.SequenceEqual(referenceDiagnostics),
                "Column and paragraph tokens keep their placement and diagnostic disposition with XML whitespace.");
            foreach (string alignment in new[] { "left", "inside" })
            {
                var (placed, diagnostics) = RenderVariant(alignment);
                TestAssert.Equal(authored.Content, placed.Content);
                TestAssert.True(authoredDiagnostics.SequenceEqual(diagnostics),
                    "Equivalent column alignment keeps the original drawing diagnostic disposition.");
            }
            var (paddedAlignments, alignmentDiagnostics) = RenderVariant(" \tleft\n ", verticalAlignment: " \ttop\n ");
            var (literalAlignments, literalDiagnostics) = RenderVariant("left", verticalAlignment: "top");
            TestAssert.Contains(svgFill, literalAlignments.Content);
            TestAssert.Equal(literalAlignments.Content, paddedAlignments.Content);
            TestAssert.True(literalDiagnostics.SequenceEqual(alignmentDiagnostics),
                "Equivalent alignment tokens retain the original SVG and diagnostic disposition.");

            var (fallback, fallbackDiagnostics) = RenderVariant("inside", "leftMargin");
            TestAssert.DoesNotContain(svgFill, fallback.Content);
            TestAssert.True(fallbackDiagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "Other relative frames retain the unsupported facing-alignment fallback.");
            PortableRenderingTests.ReadPaintedSourceLabels(fallback, ["Before", "After"]);
            var (nonXmlWhitespace, nonXmlDiagnostics) = RenderVariant(reference: "\u00A0column\u00A0");
            TestAssert.DoesNotContain(svgFill, nonXmlWhitespace.Content);
            TestAssert.True(nonXmlDiagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "Nonbreaking spaces keep the unsupported relative-frame fallback.");

            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) RenderVariant(string? alignment = null, string reference = "column",
                string? verticalReference = null, string? verticalAlignment = null)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = DocxInlineCompositionTests.ReadMutation("docx-svg-anchor", mode, false, false, (xml, _, _) =>
                {
                    var position = xml.Descendants(wp + "positionH").Single();
                    position.SetAttributeValue("relativeFrom", reference);
                    if (alignment is not null)
                        position.ReplaceNodes(new XElement(wp + "align", alignment));
                    var vertical = xml.Descendants(wp + "positionV").Single();
                    if (verticalReference is not null)
                        vertical.SetAttributeValue("relativeFrom", verticalReference);
                    if (verticalAlignment is not null)
                        vertical.ReplaceNodes(new XElement(wp + "align", verticalAlignment));
                }, diagnosticSink: diagnostics.Add);
                var drawing = source.FloatingDrawings.Single();
                TestAssert.Equal(reference, drawing.HorizontalRelativeFromValue);
                TestAssert.Equal(alignment, drawing.HorizontalAlignValue);
                TestAssert.Equal(verticalReference ?? "paragraph", drawing.VerticalRelativeFromValue);
                TestAssert.Equal(verticalAlignment, drawing.VerticalAlignValue);
                var page = new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(source, diagnostics.Add, default)
                    .ToBlockingEnumerable().Single();
                return (page, diagnostics);
            }
        }
    }

    public static void DocxFloatingPicturesUseOwnedPercentageOffsets()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace w14 = OoxNamespaces.Office2010WordDrawingNamespace;
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace mc = OoxNamespaces.MarkupCompatibilityNamespace;
        XNamespace extension = "urn:ooxpdf-position-wrapper";
        XDocument document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        document.Root!.SetAttributeValue(XNamespace.Xmlns + "wp14", w14.NamespaceName);
        document.Root.SetAttributeValue(XNamespace.Xmlns + "e", extension.NamespaceName);
        document.Root.SetAttributeValue(mc + "Ignorable", "wp14 e");
        document.Root.SetAttributeValue(mc + "ProcessContent", "e:position");
        XElement anchor = document.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "extent")!.SetAttributeValue("cx", 24 * 12700);
        anchor.Element(wp + "extent")!.SetAttributeValue("cy", 16 * 12700);
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        document.Descendants(w + "pgMar").Single().SetAttributeValue(w + "bottom", "960");
        XElement h = anchor.Element(wp + "positionH")!;
        h.SetAttributeValue("relativeFrom", "page");
        XElement v = anchor.Element(wp + "positionV")!;
        v.SetAttributeValue("relativeFrom", "bottomMargin");

        foreach (var (mode, geometry) in Views())
        {
            PdfPage literal = RenderAt(Absolute(153), Absolute(-12));
            PdfPage declaration = RenderAt(new XElement(w14 + "pctPosHOffset", "25%"), new XElement(w14 + "pctPosVOffset", "-25000"));
            PdfPage choice = RenderAt(
                Alternate(new XElement(w14 + "pctPosHOffset", "25000"), 120),
                Alternate(new XElement(w14 + "pctPosVOffset", "-25%"), -24));
            PdfPage fallback = RenderAt(
                Alternate(new XElement(w14 + "pctPosHOffset", "unusable"), 153),
                Alternate(new XElement(w14 + "unrecognizedPosition", "50000"), -12));
            PdfPage malformed = RenderAt(new XElement(w14 + "pctPosHOffset", "unusable"), Absolute(-12), expectUnsupported: true);

            double[] frame = PaintedFrame(literal);
            TestAssert.True(frame.SequenceEqual(new double[] { 24d, 16d, 153d, 44d }),
                "A quarter-page offset and a negative quarter of the bottom margin place the picture at the literal frame.");
            TestAssert.Equal(literal.Content, declaration.Content);
            TestAssert.Equal(literal.Content, choice.Content);
            TestAssert.Equal(literal.Content, fallback.Content);
            TestAssert.Equal(0, malformed.Images.Count);

            TestAssert.Equal(literal.Content, RenderAt(
                new XElement(extension + "position", new XElement(w14 + "pctPosHOffset", "25%")),
                new XElement(mc + "AlternateContent",
                    new XElement(mc + "Choice", new XAttribute("Requires", "e"), Absolute(-24)),
                    new XElement(mc + "Fallback", new XElement(w14 + "pctPosVOffset", "-25%")))).Content);
            TestAssert.Equal(literal.Content, RenderAt(
                Alternate(new XElement(w14 + "pctPosHOffset", "25000"), 120),
                Alternate(new XElement(w14 + "pctPosVOffset", "-25%"), -24), wrapPositions: true).Content);
            TestAssert.Equal(literal.Content, RenderAt(
                Alternate(new XElement(w14 + "pctPosVOffset", "25%"), 153),
                Alternate(new XElement(w14 + "pctPosVOffset", "unusable"), -12), wrapPositions: true).Content);

            PdfPage RenderAt(XElement x, XElement y, bool expectUnsupported = false, bool wrapPositions = false)
            {
                h.ReplaceNodes(x);
                v.ReplaceNodes(y);
                XDocument input = document;
                if (wrapPositions)
                {
                    input = new XDocument(document);
                    foreach (XElement position in input.Descendants(wp + "anchor").Single().Elements()
                        .Where(element => element.Name == wp + "positionH" || element.Name == wp + "positionV").ToArray())
                    {
                        position.ReplaceWith(new XElement(extension + "position", position));
                    }
                }
                parts["word/document.xml"] = TestFixtures.Utf8(input.ToString(SaveOptions.DisableFormatting));
                bool unsupported = false;
                var page = Render(TestFixtures.WriteTempPackage(".docx", parts), new EmptyProgramResolver(), mode, geometry,
                    diagnostic => unsupported |= diagnostic.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING").Single();
                TestAssert.Equal(expectUnsupported, unsupported);
                return page;
            }
        }

        XElement Absolute(int offset) => new(wp + "posOffset", offset * 12700);
        XElement Alternate(XElement preferred, int fallback) => new(mc + "AlternateContent",
            new XElement(mc + "Choice", new XAttribute("Requires", "wp14"), preferred),
            new XElement(mc + "Fallback", Absolute(fallback)));
    }

    public static void DocxFloatingPictureKeepsFirstFragmentFrameAcrossPagesAndColumns()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement source = document.Descendants(w + "p").Single();
        XElement anchor = source.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 24 * 12700), new XAttribute("cy", 16 * 12700));
        anchor.Element(wp + "positionH")!.ReplaceNodes(new XElement(wp + "posOffset", 180 * 12700));
        anchor.Element(wp + "positionV")!.ReplaceNodes(new XElement(wp + "posOffset", -12 * 12700));
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        source.AddFirst(ParagraphProperties());
        source.AddBeforeSelf(new XElement(w + "p", ParagraphProperties(),
            Enumerable.Range(1, 8).Select(i => TextLine($"PRELUDE {i}", i > 1))));
        source.Add(TextLine("ANCHORED FIRST", false), TextLine("ANCHORED SECOND", true));
        XElement section = document.Descendants(w + "sectPr").Single();
        section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 6240);
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            section.Element(w + "pgMar")!.SetAttributeValue(w + edge, 720);
        var resolver = new PortableRenderingTests.PinnedResolver();

        foreach (bool columns in new[] { false, true })
        {
            var fit = new XDocument(document);
            if (columns)
                fit.Descendants(w + "sectPr").Single().Add(new XElement(w + "cols", new XAttribute(w + "num", 2)));
            var split = new XDocument(fit);
            split.Descendants(w + "p").Last().Add(Enumerable.Range(1, 5).Select(i => TextLine($"CONTINUATION {i}", true)));
            string control = Write(fit);
            string candidate = Write(split);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage first = Render(control, resolver, mode, geometry).Single();
                PdfPage[] pages = Render(candidate, resolver, mode, geometry);
                TestAssert.Equal(columns ? 1 : 2, pages.Length);
                TestAssert.True(PaintedFrame(first).SequenceEqual(PaintedFrame(pages[0])),
                    "Following fragments preserve the picture frame of the anchored first fragment.");
                TestAssert.Equal(1, pages.Sum(page => page.Images.Count));
                TestAssert.Contains("CONTINUATION 5", DocxPageFootnoteNumberingTests.DecodeText(pages[^1]));
            }
        }

        XElement ParagraphProperties() => new(w + "pPr",
            new XElement(w + "spacing", new XAttribute(w + "after", 0), new XAttribute(w + "before", 0),
                new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact")),
            new XElement(w + "widowControl", new XAttribute(w + "val", 0)));

        XElement TextLine(string text, bool breakBefore) => new(w + "r",
            breakBefore ? new XElement(w + "br") : null, new XElement(w + "t", text));

        string Write(XDocument variant)
        {
            parts["word/document.xml"] = TestFixtures.Utf8(variant.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }
    }

    public static void DocxFloatingPictureUsesPlacedLineAndCharacter()
    {
        const string uri = "https://example.invalid/leading-picture";
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XDocument relationships = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rIdLink"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
            new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
        XDocument document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement paragraph = document.Descendants(w + "p").Single();
        XElement anchor = paragraph.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        anchor.Element(wp + "wrapNone")!.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", "1"),
            new XAttribute("name", "Leading picture"), new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdLink"))));
        paragraph.AddFirst(new XElement(w + "pPr",
            new XElement(w + "ind", new XAttribute(w + "left", "1200"), new XAttribute(w + "firstLine", "240")),
            FixedSpacing()));
        paragraph.Add(new XElement(w + "r", new XElement(w + "t", "The owning text line")));
        paragraph.AddBeforeSelf(new XElement(w + "p", new XElement(w + "pPr",
            FixedSpacing()),
            new XElement(w + "r", new XElement(w + "t", "One fixed-height preceding line"))));

        foreach (bool afterSoftBreak in new[] { false, true })
        {
            if (afterSoftBreak)
                paragraph.Element(w + "r")!.AddFirst(new XElement(w + "t", "The first line"),
                    new XElement(w + "br"));
            int pageX = afterSoftBreak ? 150 : 162;
            int pageY = afterSoftBreak ? 240 : 216;
            foreach (var (mode, geometry) in Views())
            {
                PdfPage literal = RenderAt("page", pageX, "page", pageY);
                foreach (var (horizontal, x, vertical, y) in new[]
                {
                    ("character", 18, "page", pageY),
                    ("page", pageX, "line", 120),
                    ("character", 18, "line", 120),
                    (" \tcharacter\r\n ", 18, " \tline\r\n ", 120)
                })
                {
                    PdfPage page = RenderAt(horizontal, x, vertical, y);
                    TestAssert.Equal(literal.Content, page.Content);
                    double[] frame = PaintedFrame(page);
                    double bottom = 792d - pageY - 72d;
                    TestAssert.True(frame.SequenceEqual(new double[] { 144d, 72d, pageX, bottom }),
                        $"The owning line sets the expected picture rectangle. Found {string.Join(", ", frame)}.");
                    var link = page.Annotations.Single();
                    TestAssert.Equal(uri, link.Uri);
                    TestAssert.Equal(((double)pageX, bottom, 144d, 72d), (link.X, link.Y, link.Width, link.Height));
                }

                PdfPage RenderAt(string horizontal, int x, string vertical, int y)
                {
                    Position("positionH", horizontal, x);
                    Position("positionV", vertical, y);
                    parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                    bool unsupported = false;
                    var page = Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
                        mode, geometry, d => unsupported |= d.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING").Single();
                    TestAssert.True(!unsupported, "The anchored picture has a placed source line.");
                    return page;
                }
            }
        }

        // The text runs remain in one source paragraph. Page admission, not
        // an authored page break, moves the drawing's line to the second page.
        paragraph.ElementsBeforeSelf().Single().Remove();
        XElement properties = paragraph.Element(w + "pPr")!;
        properties.Element(w + "ind")!.Remove();
        properties.Add(new XElement(w + "widowControl", new XAttribute(w + "val", "0")));
        document.Descendants(w + "pgSz").Single().SetAttributeValue(w + "h", "3600");
        XElement margins = document.Descendants(w + "pgMar").Single();
        foreach (string edge in new[] { "left", "right", "top", "bottom" })
            margins.SetAttributeValue(w + edge, "720");
        XElement drawingRun = paragraph.Element(w + "r")!;
        drawingRun.Element(w + "t")!.Remove();
        drawingRun.Element(w + "br")!.Remove();
        for (int line = 0; line < 4; line++)
            drawingRun.Element(w + "drawing")!.AddBeforeSelf(new XElement(w + "t", "An earlier line"), new XElement(w + "br"));
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 40 * 12700), new XAttribute("cy", 16 * 12700));
        Position("positionH", "character", 200);
        Position("positionV", "line", 40);
        parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
        string input = TestFixtures.WriteTempPackage(".docx", parts);
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] pages = Render(input, new PortableRenderingTests.PinnedResolver(), mode, geometry);
            TestAssert.Equal(2, pages.Length);
            TestAssert.Equal(0, pages[0].Images.Count);
            TestAssert.Equal(0, pages[0].Annotations.Count);
            double[] frame = PaintedFrame(pages[1]);
            TestAssert.True(frame.SequenceEqual(new double[] { 40d, 16d, 236d, 88d }),
                $"Automatic pagination must carry the picture to page two. Found {string.Join(", ", frame)}.");
            var link = pages[1].Annotations.Single();
            TestAssert.Equal(uri, link.Uri);
            TestAssert.Equal((236d, 88d, 40d, 16d), (link.X, link.Y, link.Width, link.Height));
        }

        void Position(string axis, string frame, int points)
        {
            XElement position = anchor.Element(wp + axis)!;
            position.SetAttributeValue("relativeFrom", frame);
            position.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
        }

        XElement FixedSpacing() => new(w + "spacing", new XAttribute(w + "line", "480"),
            new XAttribute(w + "lineRule", "exact"), new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0"));
    }

    public static void DocxRelativeFloatingPictureKeepsItsOrderAmongInlinePictures()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XDocument document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement paragraph = document.Descendants(w + "p").Single();
        XElement run = paragraph.Element(w + "r")!;
        XElement floating = run.Element(w + "drawing")!;
        XElement anchor = floating.Element(wp + "anchor")!;
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        XElement graphic = anchor.Element(a + "graphic")!;
        paragraph.AddFirst(new XElement(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "line", "480"), new XAttribute(w + "lineRule", "exact"),
            new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0"))));
        run.AddBeforeSelf(new XElement(w + "r", new XElement(w + "t", "An earlier label"), new XElement(w + "br")));
        run.AddAfterSelf(new XElement(w + "r", new XElement(w + "t", "Text follows both pictures")));

        foreach (var (index, absoluteX) in new[] { (0, 90), (1, 110), (2, 134) })
        {
            run.RemoveNodes();
            int picture = 0;
            for (int position = 0; position < 3; position++)
            {
                if (position == index)
                {
                    run.Add(floating);
                    continue;
                }
                int width = picture++ == 0 ? 20 : 24;
                run.Add(new XElement(w + "drawing", new XElement(wp + "inline",
                    new XElement(wp + "extent", new XAttribute("cx", width * 12700), new XAttribute("cy", 12 * 12700)),
                    new XElement(wp + "docPr", new XAttribute("id", picture), new XAttribute("name", $"Inline {picture}")),
                    new XElement(graphic))));
            }
            foreach (var (mode, geometry) in Views())
            {
                PdfPage literal = RenderAt("page", absoluteX, "page", 216);
                PdfPage authored = RenderAt("character", 18, "line", 120);
                TestAssert.Equal(3, Regex.Matches(authored.Content, @"/\w+ Do").Count);
                TestAssert.Equal(literal.Content, authored.Content);

                PdfPage RenderAt(string horizontal, int x, string vertical, int y)
                {
                    Position("positionH", horizontal, x);
                    Position("positionV", vertical, y);
                    parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                    bool unsupported = false;
                    var page = Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
                        mode, geometry, d => unsupported |= d.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING").Single();
                    TestAssert.True(!unsupported, "Each source boundary has a placed picture frame.");
                    return page;
                }
            }
        }

        // A body comment reserves a balloon lane and changes the print scale.
        // The last iteration left the anchor after both inline pictures.
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string uri = "https://example.invalid/scaled-picture";
        anchor.Element(wp + "wrapNone")!.AddAfterSelf(new XElement(wp + "docPr",
            new XAttribute("id", "3"), new XAttribute("name", "Anchored picture"),
            new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdLink"))));
        AddPrintedCommentAfter(paragraph, parts);
        var relations = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relations.Add(new XElement(relations.Name.Namespace + "Relationship", new XAttribute("Id", "rIdLink"),
            new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri),
            new XAttribute("TargetMode", "External")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relations.ToString(SaveOptions.DisableFormatting));
        parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
        var diagnostics = new List<OoxPdfDiagnostic>();
        var scaled = Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
            OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, diagnostics.Add).Single();
        TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_COMMENTS") &&
            diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"), "The Review lane retains the source drawing.");
        var pictures = scaled.Images.Select(image => PaintedFrame(scaled, image)).OrderBy(frame => frame[0]).ToArray();
        TestAssert.Equal(3, pictures.Length);
        double scale = pictures[0][0] / 20d;
        TestAssert.True(scale is > 0d and < 1d, "The balloon lane scales the pictures.");
        double caret = pictures[1][2] + pictures[1][0];
        double baseline = pictures[1][3];
        double[] expected = [144d * scale, 72d * scale, caret + 18d * scale, baseline - (120d + 72d - 19.2d) * scale];
        var frame = pictures[2];
        TestAssert.True(expected.Zip(frame, (a, b) => Math.Abs(a - b) < .003).All(near => near),
            $"The scaled anchor follows the inline caret and fixed line. Found {string.Join(", ", frame)}.");
        var link = scaled.Annotations.Single(annotation => annotation.Uri == uri);
        TestAssert.True(new[] { link.Width, link.Height, link.X, link.Y }
            .Zip(frame, (a, b) => Math.Abs(a - b) < .001).All(near => near), "The painted frame owns the picture link.");

        void Position(string axis, string frame, int points)
        {
            XElement position = anchor.Element(wp + axis)!;
            position.SetAttributeValue("relativeFrom", frame);
            position.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
        }
    }

    private static void AddPrintedCommentAfter(XElement paragraph, Dictionary<string, byte[]> parts)
    {
        XNamespace w = paragraph.Name.Namespace;
        paragraph.AddAfterSelf(new XElement(w + "p",
            new XElement(w + "commentRangeStart", new XAttribute(w + "id", "0")),
            new XElement(w + "r", new XElement(w + "t", "Commented label")),
            new XElement(w + "commentRangeEnd", new XAttribute(w + "id", "0")),
            new XElement(w + "r", new XElement(w + "commentReference", new XAttribute(w + "id", "0")))));
        var comments = new XElement(w + "comments", new XElement(w + "comment",
            new XAttribute(w + "id", "0"), new XAttribute(w + "author", "Reviewer"),
            new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "Review this label")))));
        parts["word/comments.xml"] = TestFixtures.Utf8(comments.ToString(SaveOptions.DisableFormatting));
        var relations = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relations.Add(new XElement(relations.Name.Namespace + "Relationship", new XAttribute("Id", "rIdComments"),
            new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"),
            new XAttribute("Target", "comments.xml")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relations.ToString(SaveOptions.DisableFormatting));
        var types = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
        types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", "/word/comments.xml"),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml")));
        parts["[Content_Types].xml"] = TestFixtures.Utf8(types.ToString(SaveOptions.DisableFormatting));
    }

    public static void DocxRelativeFloatingPictureUsesCellHeaderAndFooterLines()
    {
        var source = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        foreach (var (owner, top) in new[] { ("cell", 100), ("header", 40), ("footer", 760) })
        {
            var parts = new Dictionary<string, byte[]>(source);
            XDocument document = Xml("word/document.xml");
            XElement paragraph = document.Descendants(w + "p").Single();
            XElement anchor = paragraph.Descendants(wp + "anchor").Single();
            anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
            anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 40 * 12700), new XAttribute("cy", 16 * 12700));
            paragraph.AddFirst(new XElement(w + "pPr", new XElement(w + "spacing",
                new XAttribute(w + "line", "480"), new XAttribute(w + "lineRule", "exact"),
                new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0"))));
            paragraph.Element(w + "r")!.AddBeforeSelf(new XElement(w + "r", new XElement(w + "t", "An earlier label"), new XElement(w + "br")));
            paragraph.Add(new XElement(w + "r", new XElement(w + "t", "Text beside the drawing")));
            XElement section = document.Descendants(w + "sectPr").Single();
            XElement margins = section.Element(w + "pgMar")!;
            string ownerPart = "word/document.xml";
            XElement renderedPart = document.Root!;
            if (owner == "cell")
            {
                var cellMargins = new XElement(w + "tblCellMar", new[] { "top", "left", "bottom", "right" }.Select(edge =>
                    new XElement(w + edge, new XAttribute(w + "w", "0"), new XAttribute(w + "type", "dxa"))));
                paragraph.Remove();
                section.AddBeforeSelf(new XElement(w + "tbl",
                    new XElement(w + "tblPr", new XElement(w + "tblW", new XAttribute(w + "w", "9360"), new XAttribute(w + "type", "dxa")),
                        new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")), cellMargins),
                    new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", "9360"))),
                    new XElement(w + "tr", new XElement(w + "tc", paragraph))));
            }
            else
            {
                bool header = owner == "header";
                string filename = owner + "1.xml";
                ownerPart = "word/" + filename;
                paragraph.Remove();
                renderedPart = new XElement(w + (header ? "hdr" : "ftr"), paragraph);
                section.AddFirst(new XElement(w + (owner + "Reference"), new XAttribute(w + "type", "default"),
                    new XAttribute(r + "id", "rIdStory")));
                margins.SetAttributeValue(w + owner, "240");
                parts["word/_rels/" + filename + ".rels"] = parts["word/_rels/document.xml.rels"];
                var relations = Xml("word/_rels/document.xml.rels").Root!;
                relations.Add(new XElement(relations.Name.Namespace + "Relationship", new XAttribute("Id", "rIdStory"),
                    new XAttribute("Type", r.NamespaceName + "/" + owner), new XAttribute("Target", filename)));
                Publish("word/_rels/document.xml.rels", relations);
                var types = Xml("[Content_Types].xml").Root!;
                types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", "/" + ownerPart),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml." + owner + "+xml")));
                Publish("[Content_Types].xml", types);
                Publish("word/document.xml", document.Root!);
            }
            foreach (var (mode, geometry) in Views())
            {
                PdfPage literal = RenderAt("page", 252, "page", top);
                PdfPage actual = RenderAt("character", 180, "line", 4);
                TestAssert.Equal(literal.Content, actual.Content);
                double[] frame = PaintedFrame(actual);
                TestAssert.True(frame.SequenceEqual(new double[] { 40d, 16d, 252d, 792d - top - 16d }),
                    $"The {owner} line owns the picture frame. Found {string.Join(", ", frame)}.");

                if (owner == "cell")
                {
                    anchor.SetAttributeValue("layoutInCell", "1");
                    XElement wrap = anchor.Element(wp + "wrapNone")!;
                    wrap.Name = wp + "wrapTopAndBottom";
                    var clear = RenderWrappedCell(180, out var clearDiagnostic);
                    TestAssert.Equal(actual.Content, clear.Content);
                    TestAssert.Equal("DOCX_APPROXIMATED_CELL_PICTURE_WRAP", clearDiagnostic.Id);
                    TestAssert.Equal("Approximation", clearDiagnostic.Fallback);
                    var outside = RenderWrappedCell(450, out var outsideDiagnostic);
                    TestAssert.Equal(0, outside.Images.Count);
                    TestAssert.Equal("DOCX_UNSUPPORTED_FLOATING_DRAWING", outsideDiagnostic.Id);

                    // The padding reaches the prior line. Clear it below the
                    // picture's bottom plus distB, while keeping the viewport.
                    var padded = RenderAt("character", 0, "line", 4);
                    XElement spacing = paragraph.Element(w + "pPr")!.Element(w + "spacing")!;
                    spacing.SetAttributeValue(w + "before", "1240");
                    wrap.Name = wp + "wrapNone";
                    var paddedControl = RenderAt("page", 72, "page", 100);
                    TestAssert.Equal(paddedControl.Content, padded.Content);
                    spacing.SetAttributeValue(w + "before", "0");
                    wrap.Name = wp + "wrapTopAndBottom";

                    // This band overlaps a later line, leaving the measured
                    // source line and the picture's viewport in place.
                    var distances = anchor.Attributes().Where(attribute => attribute.Name.LocalName is "distT" or "distB" or "distL" or "distR")
                        .Select(attribute => new XAttribute(attribute)).ToArray();
                    foreach (var distance in distances) anchor.SetAttributeValue(distance.Name, 0);
                    var covered = new XElement(w + "r", new XElement(w + "br"), new XElement(w + "t", "Covered label"));
                    var following = new XElement(w + "r", new XElement(w + "br"), new XElement(w + "t", "Following label"));
                    paragraph.Add(covered, following);
                    var reflowed = RenderAt("character", 0, "line", 28);
                    covered.Remove();
                    following.Remove();
                    var later = new XElement(w + "p", new XElement(paragraph.Element(w + "pPr")!), covered, following);
                    later.Element(w + "pPr")!.Element(w + "spacing")!.SetAttributeValue(w + "before", "400");
                    later.Descendants(w + "br").First().Remove();
                    paragraph.AddAfterSelf(later);
                    wrap.Name = wp + "wrapNone";
                    var clearance = RenderAt("character", 0, "line", 28);
                    TestAssert.Equal(clearance.Content, reflowed.Content);
                    later.Remove();

                    // Clearing the line that owns the picture retains the
                    // viewport from before layout reserved the gap.
                    wrap.Name = wp + "wrapTopAndBottom";
                    var ownLine = RenderAt("character", 0, "line", 0);
                    var runs = paragraph.Elements(w + "r").ToArray();
                    var lineBreak = runs[0].Element(w + "br")!;
                    lineBreak.Remove();
                    foreach (var run in runs.Skip(1)) run.Remove();
                    var moved = new XElement(w + "p", new XElement(paragraph.Element(w + "pPr")!), runs.Skip(1));
                    moved.Element(w + "pPr")!.Element(w + "spacing")!.SetAttributeValue(w + "before", "320");
                    paragraph.AddAfterSelf(moved);
                    wrap.Name = wp + "wrapNone";
                    var retainedViewport = RenderAt("page", 72, "page", 96);
                    TestAssert.Equal(retainedViewport.Content, ownLine.Content);

                    var secondDrawing = new XElement(anchor.Parent!);
                    var secondAnchor = secondDrawing.Element(wp + "anchor")!;
                    secondAnchor.Element(wp + "wrapNone")!.AddAfterSelf(new XElement(wp + "docPr",
                        new XAttribute("id", "2"), new XAttribute("name", "Second picture")));
                    var secondPosition = secondAnchor.Element(wp + "positionV")!;
                    secondPosition.Element(wp + "posOffset")!.SetValue(136 * 12700);
                    anchor.Parent!.AddAfterSelf(secondDrawing);
                    var late = new XElement(later);
                    late.Element(w + "pPr")!.Element(w + "spacing")!.SetAttributeValue(w + "before", "320");
                    moved.AddAfterSelf(late);
                    var twoFixed = RenderAt("page", 72, "page", 96);

                    runs[0].Add(lineBreak);
                    foreach (var run in runs.Skip(1))
                    {
                        run.Remove();
                        paragraph.Add(run);
                    }
                    moved.Remove();
                    var lateRuns = late.Elements(w + "r").ToArray();
                    lateRuns[0].AddFirst(new XElement(w + "br"));
                    foreach (var run in lateRuns) { run.Remove(); paragraph.Add(run); }
                    late.Remove();
                    wrap.Name = wp + "wrapTopAndBottom";
                    secondAnchor.Element(wp + "wrapNone")!.Name = wp + "wrapTopAndBottom";
                    secondAnchor.Element(wp + "positionH")!.SetAttributeValue("relativeFrom", "character");
                    secondAnchor.Element(wp + "positionH")!.Element(wp + "posOffset")!.SetValue(0);
                    secondPosition.SetAttributeValue("relativeFrom", "line");
                    secondPosition.Element(wp + "posOffset")!.SetValue(40 * 12700);
                    TestAssert.Equal(twoFixed.Content, RenderAt("character", 0, "line", 0).Content);
                    foreach (var run in lateRuns) run.Remove();
                    secondDrawing.Remove();
                    wrap.Name = wp + "wrapNone";
                    foreach (var distance in distances) anchor.SetAttributeValue(distance.Name, distance.Value);
                }

                PdfPage RenderWrappedCell(int x, out OoxPdfDiagnostic diagnostic)
                {
                    Position("positionH", "character", x);
                    Publish(ownerPart, renderedPart);
                    var diagnostics = new List<OoxPdfDiagnostic>();
                    PdfPage page = Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
                        mode, geometry, diagnostics.Add).Single();
                    diagnostic = diagnostics.Single();
                    return page;
                }

                PdfPage RenderAt(string horizontal, int x, string vertical, int y)
                {
                    Position("positionH", horizontal, x);
                    Position("positionV", vertical, y);
                    Publish(ownerPart, renderedPart);
                    bool unsupported = false;
                    var page = Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
                        mode, geometry, d => unsupported |= d.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING").Single();
                    TestAssert.True(!unsupported, $"The {owner} drawing has a placed source line.");
                    return page;
                }
            }

            if (owner == "cell")
            {
                AddPrintedCommentAfter(paragraph.Ancestors(w + "tbl").Single(), parts);
                XElement floating = anchor.Parent!;
                floating.Remove();
                paragraph.Elements(w + "r").First().AddFirst(floating);
                foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
                Position("positionH", "character", 0);
                Position("positionV", "line", 0);
                var resolver = new PortableRenderingTests.PinnedResolver();
                PdfPage overlay = PrintedCell();
                double[] originalFrame = PaintedFrame(overlay);
                TestAssert.True(originalFrame[0] is > 0d and < 40d, "The Review lane scales the cell picture.");
                anchor.Element(wp + "wrapNone")!.Name = wp + "wrapTopAndBottom";
                PdfPage wrapped = PrintedCell();
                TestAssert.True(originalFrame.SequenceEqual(PaintedFrame(wrapped)), "The cell gap retains the page's print origin.");
                double originalBaseline = DocxTests.ExtractTextBaselines(overlay.Content)[0];
                double wrappedBaseline = DocxTests.ExtractTextBaselines(wrapped.Content)[0];
                TestAssert.True(wrappedBaseline < originalBaseline && wrappedBaseline < originalFrame[3],
                    $"The first cell baseline must clear the picture. Found {originalBaseline}, {wrappedBaseline} and {originalFrame[3]}.");

                PdfPage PrintedCell()
                {
                    Publish(ownerPart, renderedPart);
                    return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, OoxPdfDocxMarkupMode.AllMarkup,
                        OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup).Single();
                }
            }

            XDocument Xml(string part) => XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts[part]));
            void Publish(string part, XElement root) => parts[part] = TestFixtures.Utf8(root.ToString(SaveOptions.DisableFormatting));
            void Position(string axis, string frame, int points)
            {
                XElement position = anchor.Element(wp + axis)!;
                position.SetAttributeValue("relativeFrom", frame);
                position.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
            }
        }
    }

    public static void DocxFloatingPictureFollowsStandaloneEquationPageAndColumn()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace m = OoxNamespaces.MathNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement source = document.Descendants(w + "p").Single();
        XElement anchor = source.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 24 * 12700), new XAttribute("cy", 16 * 12700));
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        source.Add(new XElement(m + "oMathPara", new XElement(m + "oMath",
            new XElement(m + "f", FractionPart("num", "81"), FractionPart("den", "92")))));
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        var pageOffsets = new Dictionary<(OoxPdfDocxMarkupMode, OoxPdfDocxMarkupGeometryMode), double>();

        foreach (bool columns in new[] { false, true })
        foreach (bool relative in new[] { false, true })
        {
            var variant = new XDocument(document);
            XElement equation = variant.Descendants(w + "p").Single();
            var intro = new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "OPENING OWNER")));
            equation.AddBeforeSelf(intro);
            if (columns)
            {
                intro.Add(new XElement(w + "r", new XElement(w + "br", new XAttribute(w + "type", "column"))));
                variant.Descendants(w + "sectPr").Single().Add(new XElement(w + "cols",
                    new XAttribute(w + "num", 2), new XAttribute(w + "space", 480)));
            }
            else equation.AddFirst(new XElement(w + "pPr", new XElement(w + "pageBreakBefore")));

            int x = columns ? 438 : 156;
            SetPosition(variant, "positionH", relative ? "column" : "page", relative ? 120 : x);
            SetPosition(variant, "positionV", relative ? "paragraph" : "page", relative ? 4 : 40);
            parts["word/document.xml"] = TestFixtures.Utf8(variant.ToString(SaveOptions.DisableFormatting));
            string input = TestFixtures.WriteTempPackage(".docx", parts);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage[] pages = Render(input, resolver, mode, geometry);
                TestAssert.Equal(columns ? 1 : 2, pages.Length);
                var placed = pages[^1];
                double[] frame = PaintedFrame(placed);
                TestAssert.Equal(24d, frame[0]);
                TestAssert.Equal(16d, frame[1]);
                TestAssert.Equal((double)x, frame[2]);
                if (!relative || !columns) TestAssert.Equal(placed.Height - 56d, frame[3]);
                TestAssert.Equal(1, pages.Sum(page => page.Images.Count));
                string text = DocxPageFootnoteNumberingTests.DecodeText(placed);
                TestAssert.Contains("81", text);
                TestAssert.Contains("92", text);
                if (relative)
                {
                    var numerator = DocxCommentsTests.ReadEmbeddedGlyphTextShows(placed, usePageCoordinates: true)
                        .Single(show => show.Text.StartsWith("8", StringComparison.Ordinal));
                    double offset = frame[3] + frame[1] - numerator.Y;
                    if (columns)
                        TestAssert.True(Math.Abs(offset - pageOffsets[(mode, geometry)]) < .001d,
                            "Each paragraph-relative picture retains the same offset from its equation.");
                    else pageOffsets.Add((mode, geometry), offset);
                }
            }
        }

        XElement FractionPart(string part, string text) => new(m + part, new XElement(m + "r", new XElement(m + "t", text)));

        void SetPosition(XDocument variant, string axis, string reference, int offset)
        {
            XElement position = variant.Descendants(wp + axis).Single();
            position.SetAttributeValue("relativeFrom", reference);
            position.ReplaceNodes(new XElement(wp + "posOffset", offset * 12700));
        }
    }

    public static void DocxTopBottomWrappedPictureClearsBodyFlowBands()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement source = document.Descendants(w + "p").Single();
        XElement anchor = source.Descendants(wp + "anchor").Single();
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 270 * 12700), new XAttribute("cy", 56 * 12700));
        foreach (string axis in new[] { "positionH", "positionV" })
        {
            XElement position = anchor.Element(wp + axis)!;
            position.SetAttributeValue("relativeFrom", "page");
            position.ReplaceNodes(new XElement(wp + "posOffset", 36 * 12700));
        }
        XElement wrap = anchor.Element(wp + "wrapSquare")!;
        wrap.RemoveAttributes();
        var space = new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
            new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact"));
        source.AddFirst(new XElement(w + "pPr", space));
        source.Add(new XElement(w + "r", new XElement(w + "t", "THE COVERED LABEL")));
        source.AddAfterSelf(new XElement(w + "p", new XElement(w + "pPr", new XElement(w + "pageBreakBefore")),
            new XElement(w + "r", new XElement(w + "t", "FOLLOWING PAGE"))));
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (bool hasOpeningLine in new[] { false, true })
        {
            if (hasOpeningLine)
            {
                anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.Value = "762000";
                var leadingSpacing = new XElement(space);
                leadingSpacing.SetAttributeValue(w + "before", 0);
                source.AddBeforeSelf(new XElement(w + "p", new XElement(w + "pPr", leadingSpacing),
                    new XElement(w + "r", new XElement(w + "t", "OPENING LINE"))));
            }
            string literal = Write("wrapNone", 1120);
            string overlap = Write("wrapNone", 0);
            string wrapped = Write("wrapTopAndBottom", 0);
            string[] marginAnchors = hasOpeningLine ? [WriteMarginAnchor("topMargin"), WriteMarginAnchor("bottomMargin")] : [];
            foreach (var (mode, geometry) in Views())
            {
                var before = Render(overlap, resolver, mode, geometry);
                var expected = Render(literal, resolver, mode, geometry);
                var actual = Render(wrapped, resolver, mode, geometry);
                TestAssert.Equal(2, actual.Length);
                TestAssert.Equal(expected[0].Content, actual[0].Content);
                TestAssert.True(before[0].Content != actual[0].Content, "An intentional overlay keeps its text origin.");
                TestAssert.True(PaintedFrame(before[0]).SequenceEqual(PaintedFrame(actual[0])), "The picture retains its authored page position.");
                TestAssert.Equal(before[1].Content, actual[1].Content);
                TestAssert.Equal(0, actual[1].Images.Count);
                foreach (string input in marginAnchors)
                {
                    var margin = Render(input, resolver, mode, geometry);
                    TestAssert.Equal(actual.Length, margin.Length);
                    for (int page = 0; page < actual.Length; page++)
                    {
                        TestAssert.Equal(actual[page].Content, margin[page].Content);
                        TestAssert.True(actual[page].Annotations.SequenceEqual(margin[page].Annotations),
                            "Equivalent margin anchors retain the painted link and its owner.");
                    }
                }
            }
        }

        AddPrintedCommentAfter(source, parts);
        anchor.Element(wp + "positionH")!.Element(wp + "posOffset")!.SetValue(22 * 12700);
        anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(153 * 12700);
        anchor.Element(wp + "extent")!.SetAttributeValue("cy", 36 * 12700);
        const OoxPdfDocxMarkupMode review = OoxPdfDocxMarkupMode.AllMarkup;
        const OoxPdfDocxMarkupGeometryMode print = OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
        var scaledOverlap = Render(Write("wrapNone", 0), resolver, review, print);
        var scaledWrap = Render(Write("wrapTopAndBottom", 0), resolver, review, print);
        TestAssert.Equal(2, scaledWrap.Length);
        var imageFrame = PaintedFrame(scaledWrap[0]);
        TestAssert.True(PaintedFrame(scaledOverlap[0]).SequenceEqual(imageFrame), "The Review picture keeps its physical frame.");
        var unwrappedBaselines = DocxTests.ExtractTextBaselines(scaledOverlap[0].Content);
        var wrappedBaselines = DocxTests.ExtractTextBaselines(scaledWrap[0].Content);
        TestAssert.Equal(unwrappedBaselines[0], wrappedBaselines[0]);
        TestAssert.True(unwrappedBaselines[1] > imageFrame[3] && unwrappedBaselines[1] < imageFrame[3] + imageFrame[1],
            "The no-wrap label falls behind the picture.");
        TestAssert.True(Math.Abs(wrappedBaselines[1] - (imageFrame[3] - 19.2d)) < .003,
            "The fixed line resumes at the physical picture's bottom on the scaled Review page.");
        TestAssert.Equal(scaledOverlap[1].Content, scaledWrap[1].Content);
        foreach (string reference in new[] { "topMargin", "bottomMargin" })
        {
            var margin = Render(WriteMarginAnchor(reference), resolver, review, print);
            TestAssert.Equal(scaledWrap.Length, margin.Length);
            TestAssert.Equal(scaledWrap[0].Content, margin[0].Content);
            TestAssert.Equal(scaledWrap[1].Content, margin[1].Content);
        }

        anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(136 * 12700);
        var openingOverlap = Render(Write("wrapNone", 0), resolver, review, print);
        var openingWrap = Render(Write("wrapTopAndBottom", 0), resolver, review, print);
        TestAssert.Equal(2, openingWrap.Length);
        var openingFrame = PaintedFrame(openingWrap[0]);
        TestAssert.True(PaintedFrame(openingOverlap[0]).SequenceEqual(openingFrame), "The opening band keeps its page position.");
        var priorBaselines = DocxTests.ExtractTextBaselines(openingOverlap[0].Content);
        var admittedBaselines = DocxTests.ExtractTextBaselines(openingWrap[0].Content);
        TestAssert.True(priorBaselines[0] > openingFrame[3] && priorBaselines[0] < openingFrame[3] + openingFrame[1],
            "The opening label requires clearance from the picture.");
        TestAssert.True(Math.Abs(admittedBaselines[0] - (openingFrame[3] - 19.2d)) < .003,
            "Moving the first printed line preserves the original page projection.");
        TestAssert.True(Math.Abs((priorBaselines[0] - priorBaselines[1]) - (admittedBaselines[0] - admittedBaselines[1])) < .003,
            "Following lines keep the established printed pitch.");
        TestAssert.Equal(openingOverlap[1].Content, openingWrap[1].Content);

        document.Descendants(w + "sectPr").Single().Add(new XElement(w + "cols",
            new XAttribute(w + "num", 2), new XAttribute(w + "space", 720)));
        source.AddAfterSelf(new XElement(w + "p", new XElement(w + "pPr", new XElement(space)),
            new XElement(w + "r", new XElement(w + "br", new XAttribute(w + "type", "column"))),
            new XElement(w + "r", new XElement(w + "t", "ADJACENT COLUMN LABEL"))));
        anchor.Element(wp + "positionH")!.Element(wp + "posOffset")!.SetValue(36 * 12700);
        anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.SetValue(60 * 12700);
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 220 * 12700), new XAttribute("cy", 56 * 12700));
        var columnLiteral = Render(Write("wrapNone", 1120), resolver,
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var columnWrap = Render(Write("wrapTopAndBottom", 0), resolver,
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        TestAssert.Equal(2, columnWrap.Length);
        TestAssert.Equal(columnLiteral[0].Content, columnWrap[0].Content);
        TestAssert.Equal(columnLiteral[1].Content, columnWrap[1].Content);

        XElement owningLine = source.ElementsBeforeSelf(w + "p").First();
        XElement drawingRun = anchor.Parent!.Parent!;
        drawingRun.Remove();
        owningLine.Element(w + "pPr")!.AddAfterSelf(drawingRun);
        XElement horizontalPosition = anchor.Element(wp + "positionH")!;
        XElement verticalPosition = anchor.Element(wp + "positionV")!;
        verticalPosition.Element(wp + "posOffset")!.SetValue(66 * 12700);
        var pageAnchor = Render(Write("wrapTopAndBottom", 0), resolver,
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        horizontalPosition.SetAttributeValue("relativeFrom", "character");
        horizontalPosition.Element(wp + "posOffset")!.SetValue(0);
        verticalPosition.SetAttributeValue("relativeFrom", "line");
        verticalPosition.Element(wp + "posOffset")!.SetValue(30 * 12700);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var lineAnchor = Render(Write("wrapTopAndBottom", 0), resolver,
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, diagnostics.Add);
        TestAssert.True(diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
            "The measured source line supports the wrapping picture.");
        TestAssert.Equal(pageAnchor.Length, lineAnchor.Length);
        TestAssert.Equal(pageAnchor[0].Content, lineAnchor[0].Content);

        // A wrapping picture can overlap the very line that supplies its position.
        verticalPosition.Element(wp + "posOffset")!.SetValue(0);
        var ownLineOverlay = Render(Write("wrapNone", 0), resolver,
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var ownLineWrap = Render(Write("wrapTopAndBottom", 0), resolver,
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        horizontalPosition.SetAttributeValue("relativeFrom", "page");
        horizontalPosition.Element(wp + "posOffset")!.SetValue(36 * 12700);
        verticalPosition.SetAttributeValue("relativeFrom", "page");
        verticalPosition.Element(wp + "posOffset")!.SetValue(36 * 12700);
        var ownLineControl = Render(Write("wrapTopAndBottom", 0), resolver,
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        TestAssert.Equal(ownLineControl.Length, ownLineWrap.Length);
        TestAssert.True(PaintedFrame(ownLineOverlay[0]).SequenceEqual(PaintedFrame(ownLineWrap[0])),
            "Wrapping the source line keeps the picture's original viewport.");
        TestAssert.True(ownLineOverlay[0].Content != ownLineWrap[0].Content,
            "The source line clears the picture when wrapping is requested.");
        for (int page = 0; page < ownLineControl.Length; page++)
            TestAssert.Equal(ownLineControl[page].Content, ownLineWrap[page].Content);

        string WriteMarginAnchor(string reference)
        {
            XElement position = anchor.Element(wp + "positionV")!;
            XElement offset = position.Element(wp + "posOffset")!;
            string originalOffset = offset.Value;
            position.SetAttributeValue("relativeFrom", reference);
            if (reference == "bottomMargin")
            {
                int height = (int)document.Descendants(w + "pgSz").Single().Attribute(w + "h")!;
                int bottom = (int)document.Descendants(w + "pgMar").Single().Attribute(w + "bottom")!;
                offset.SetValue(long.Parse(originalOffset, CultureInfo.InvariantCulture) - (height - bottom) * 635L);
            }
            string path = Write("wrapTopAndBottom", 0);
            offset.Value = originalOffset;
            position.SetAttributeValue("relativeFrom", "page");
            return path;
        }

        string Write(string wrapMode, int before)
        {
            wrap.Name = wp + wrapMode;
            space.SetAttributeValue(w + "before", before);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }
    }

    public static void DocxVerticalWrapSeparatesSamePageWidowLines()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement opening = document.Descendants(w + "p").Single();
        XElement anchor = opening.Descendants(wp + "anchor").Single();
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 270 * 12700), new XAttribute("cy", 35 * 12700));
        Position("positionH", 36);
        Position("positionV", 85);
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapTopAndBottom"));
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        opening.AddFirst(Spacing());
        opening.Add(new XElement(w + "r", new XElement(w + "t", "ANCHOR")));
        var widow = new XElement(w + "widowControl");
        var prose = new XElement(w + "p", Spacing(widow),
            new XElement(w + "r", new XElement(w + "t", "FIRST"), new XElement(w + "br"),
                new XElement(w + "t", "SECOND"), new XElement(w + "br"),
                new XElement(w + "t", "PENULTIMATE"), new XElement(w + "br"), new XElement(w + "t", "LAST")));
        opening.AddAfterSelf(prose);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage samePage = Paint(240, widowControl: true, mode, geometry).Single();
            PdfPage samePageOff = Paint(240, widowControl: false, mode, geometry).Single();
            TestAssert.Equal(samePageOff.Content, samePage.Content);
            var frame = PaintedFrame(samePage);
            var lines = ReadLines(samePage);
            TestAssert.True(lines.Keys.SequenceEqual(new[] { "ANCHOR", "FIRST", "SECOND", "PENULTIMATE", "LAST" }),
                "All four source lines must paint in order on the same page.");
            TestAssert.True(lines["PENULTIMATE"] > frame[3] + frame[1] && lines["LAST"] < frame[3],
                "The band moves only the intersecting last line when both lines fit on this page.");

            PdfPage[] shortPage = Paint(164, widowControl: true, mode, geometry);
            TestAssert.Equal(2, shortPage.Length);
            TestAssert.True(ReadLines(shortPage[0]).Keys.SequenceEqual(new[] { "ANCHOR", "FIRST", "SECOND" }) &&
                ReadLines(shortPage[1]).Keys.SequenceEqual(new[] { "PENULTIMATE", "LAST" }),
                "A last line rejected below the band must still carry its widow partner to the next physical page.");
            TestAssert.Equal(1, shortPage[0].Images.Count);
            TestAssert.Equal(0, shortPage[1].Images.Count);

            var side = new XElement(anchor);
            side.Element(wp + "wrapTopAndBottom")!.ReplaceWith(new XElement(wp + "wrapSquare", new XAttribute("wrapText", "left")));
            side.Element(wp + "positionH")!.Element(wp + "posOffset")!.Value = "4445000";
            side.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 100 * 12700), new XAttribute("cy", 4 * 12700));
            side.Element(wp + "positionV")!.Element(wp + "posOffset")!.Value = "508000";
            var sideRun = new XElement(w + "r", new XElement(w + "drawing", side));
            opening.Element(w + "r")!.AddAfterSelf(sideRun);
            PdfPage disjoint = Paint(240, widowControl: true, mode, geometry).Single();
            TestAssert.Equal(lines["PENULTIMATE"], ReadLines(disjoint)["PENULTIMATE"]);
            TestAssert.Equal(lines["LAST"], ReadLines(disjoint)["LAST"]);
            side.Element(wp + "positionV")!.Element(wp + "posOffset")!.Value = "990600";
            PdfPage intersects = Paint(240, widowControl: true, mode, geometry).Single();
            TestAssert.True(ReadLines(intersects)["PENULTIMATE"] < frame[3],
                "An intersecting side interval preserves conservative two-line clearance.");
            sideRun.Remove();
        }

        XElement Spacing(params XElement[] properties) => new(w + "pPr", properties,
            new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "exact")));

        void Position(string axis, int points)
        {
            XElement position = anchor.Element(wp + axis)!;
            position.SetAttributeValue("relativeFrom", "page");
            position.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
        }

        PdfPage[] Paint(int height, bool widowControl, OoxPdfDocxMarkupMode mode, OoxPdfDocxMarkupGeometryMode geometry)
        {
            document.Descendants(w + "pgSz").Single().SetAttributeValue(w + "h", height * 20);
            widow.SetAttributeValue(w + "val", widowControl ? 1 : 0);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry);
        }

        static Dictionary<string, double> ReadLines(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Where(show => !string.IsNullOrWhiteSpace(show.Text)).ToDictionary(show => show.Text, show => show.Y);
    }

    public static void DocxParagraphTopBottomPictureClearsItsOwnLabel()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        var owner = document.Descendants(w + "p").Single();
        var anchor = owner.Descendants(wp + "anchor").Single();
        XElement spacing = new(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
            new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact"));
        XElement TextRun(string text) => new(w + "r", new XElement(w + "t", text));
        owner.AddBeforeSelf(new XElement(w + "p", new XElement(w + "pPr", new XElement(spacing)), TextRun("BEFORE LABEL")));
        owner.AddFirst(new XElement(w + "pPr", spacing, new XElement(w + "jc", new XAttribute(w + "val", "center"))));
        owner.Add(TextRun("OWN WRAP LABEL"));
        owner.AddAfterSelf(new XElement(w + "p", new XElement(w + "pPr", new XElement(spacing)), TextRun("AFTER LABEL")));
        anchor.SetAttributeValue("distT", 0);
        anchor.SetAttributeValue("distB", 0);
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 40.5 * 12700), new XAttribute("cy", 29.25 * 12700));
        var horizontal = anchor.Element(wp + "positionH")!;
        horizontal.SetAttributeValue("relativeFrom", "margin");
        horizontal.ReplaceNodes(new XElement(wp + "posOffset", 213.75 * 12700));
        var vertical = anchor.Element(wp + "positionV")!;
        var wrap = anchor.Element(wp + "wrapSquare")!;
        wrap.RemoveAttributes();
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (double offset in new[] { 0d, 2.25d })
        {
            string intentionalOverlay = Write("wrapNone", "paragraph", offset);
            string wrappedOwner = Write("wrapTopAndBottom", "paragraph", offset);
            string fixedWrap = Write("wrapTopAndBottom", "page", 96d + offset);
            foreach (var (mode, geometry) in Views())
            {
                var overlay = Render(intentionalOverlay, resolver, mode, geometry);
                var actual = Render(wrappedOwner, resolver, mode, geometry);
                var expected = Render(fixedWrap, resolver, mode, geometry);
                var paintedFrame = PaintedFrame(actual.Single());
                TestAssert.True(paintedFrame.SequenceEqual(PaintedFrame(overlay.Single())) &&
                    paintedFrame.SequenceEqual(PaintedFrame(expected.Single())), "Only the text moves out of the picture's measured exclusion.");
                TestAssert.Equal(expected[0].Content, actual[0].Content);
                TestAssert.Equal(FindLabel(overlay, "BEFORE LABEL"), FindLabel(actual, "BEFORE LABEL"));
                TestAssert.True(FindLabel(overlay, "OWN WRAP LABEL").Y > paintedFrame[3] &&
                    FindLabel(actual, "OWN WRAP LABEL").Y < paintedFrame[3], "The owner clears the picture when wrapping is requested.");
                TestAssert.True(FindLabel(actual, "AFTER LABEL").Y < FindLabel(actual, "OWN WRAP LABEL").Y,
                    "Following content advances below the cleared owner.");
            }
        }

        foreach (var (mode, geometry) in Views())
        {
            spacing.SetAttributeValue(w + "before", 0);
            var zero = Render(Write("wrapTopAndBottom", "paragraph", 0), resolver, mode, geometry);
            spacing.SetAttributeValue(w + "before", 240);
            var spaced = Render(Write("wrapTopAndBottom", "paragraph", 0), resolver, mode, geometry);
            TestAssert.True(PaintedFrame(zero.Single()).SequenceEqual(PaintedFrame(spaced.Single())),
                "The zero-offset wrapped picture pins to the paragraph top before text spacing.");
            TestAssert.Equal(FindLabel(zero, "BEFORE LABEL"), FindLabel(spaced, "BEFORE LABEL"));
            foreach (string label in new[] { "OWN WRAP LABEL", "AFTER LABEL" })
                TestAssert.True(Math.Abs(FindLabel(zero, label).Y - FindLabel(spaced, label).Y - 12) < .001,
                    "The wrapped owner and its follower retain the full before-space advance.");
        }

        spacing.SetAttributeValue(w + "before", 0);
        const string continuationLabel = "OWN WRAP CONTINUATION";
        owner.Add(new XElement(w + "r", new XElement(w + "br"), new XElement(w + "t", continuationLabel)));
        foreach (var (mode, geometry) in Views())
        {
            var actual = Render(Write("wrapTopAndBottom", "paragraph", 2.25d), resolver, mode, geometry);
            var expected = Render(Write("wrapTopAndBottom", "page", 98.25d), resolver, mode, geometry);
            TestAssert.Equal(expected.Single().Content, actual.Single().Content);
            TestAssert.True(FindLabel(actual, "OWN WRAP LABEL").Y < PaintedFrame(actual.Single())[3] &&
                FindLabel(actual, continuationLabel).Y < FindLabel(actual, "OWN WRAP LABEL").Y,
                "The picture clears both lines of the same owner without changing its measured origin.");
        }

        string Write(string wrapMode, string reference, double offset)
        {
            wrap.Name = wp + wrapMode;
            vertical.SetAttributeValue("relativeFrom", reference);
            vertical.Element(wp + "posOffset")!.SetValue((long)(offset * 12700));
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }
    }

    public static void DocxTerminalSquarePictureUsesMeasuredParagraphContinuation()
    {
        const string uri = "https://example.invalid/terminal-picture";
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relationships.Add(new XElement(relationships.Name.Namespace + "Relationship", new XAttribute("Id", "rIdPictureLink"),
            new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement paragraph = document.Descendants(w + "p").Single();
        XElement anchor = paragraph.Descendants(wp + "anchor").Single();
        XElement drawingRun = paragraph.Element(w + "r")!;
        XElement wrap = anchor.Element(wp + "wrapSquare")!;
        anchor.SetAttributeValue("behindDoc", 1);
        wrap.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", 1),
            new XAttribute("name", "Square picture"), new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdPictureLink"))));
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 380 * 12700), new XAttribute("cy", 100 * 12700));
        anchor.Element(wp + "positionH")!.ReplaceWith(Position("positionH", "margin", 0));
        anchor.Element(wp + "positionV")!.ReplaceWith(Position("positionV", "paragraph", 80));
        XElement size = document.Descendants(w + "pgSz").Single();
        size.ReplaceAttributes(new XAttribute(w + "w", 10000), new XAttribute(w + "h", 10000));
        XElement margins = document.Descendants(w + "pgMar").Single();
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            margins.SetAttributeValue(w + edge, 1200);

        XElement prefixSpacing = new(w + "spacing", new XAttribute(w + "lineRule", "exact"), new XAttribute(w + "line", 6600));
        paragraph.AddBeforeSelf(new XElement(w + "p", new XElement(w + "pPr", prefixSpacing)));
        var textRun = new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", 24))));
        for (int line = 1; line <= 5; line++)
        {
            if (line > 1) textRun.Add(new XElement(w + "br"));
            textRun.Add(new XElement(w + "t", $"Anchor line {line}"));
        }
        drawingRun.AddBeforeSelf(new XElement(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "lineRule", "exact"), new XAttribute(w + "line", 276))), textRun);
        paragraph.AddAfterSelf(new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "After anchor"))));

        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            foreach (int prefix in new[] { 6000, 6600 })
            {
                var split = Paint(prefix);
                TestAssert.Equal(2, split.Length);
                TestAssert.Equal(0, split[0].Images.Count);
                TestAssert.Equal(0, split[0].Annotations.Count);
                TestAssert.Equal("Anchorline1Anchorline2Anchorline3", ReadPageText(split[0]));
                TestAssert.Equal("Anchorline4Anchorline5Afteranchor", ReadPageText(split[1]));
                CheckFrame(split[1], 260);
                var link = split[1].Annotations.Single();
                TestAssert.Equal(uri, link.Uri);
                TestAssert.Equal(new PdfRectangle(60, 260, 380, 100), new PdfRectangle(link.X, link.Y, link.Width, link.Height));
                CheckEditingRange(split, prefix);
                if (prefix == 6600) CheckStoredContainers(split);
                var contour = Paint(prefix, prefix == 6000 ? "wrapTight" : "wrapThrough");
                TestAssert.True(split.Select(page => page.Content).SequenceEqual(contour.Select(page => page.Content)),
                    "A full-frame contour preserves all line and picture owners through the split.");
                TestAssert.Equal(link, contour[1].Annotations.Single());
            }

            var fitting = Paint(1200);
            TestAssert.Equal(1, fitting.Length);
            CheckFrame(fitting[0], 192);

            // Move the paper edge without changing the usable body frame.
            size.SetAttributeValue(w + "h", 11200);
            margins.SetAttributeValue(w + "bottom", 2400);
            var insidePaper = Paint(6000);
            CheckFrame(insidePaper[0], 12);
            TestAssert.Equal(0, insidePaper[1].Images.Count);
            TestAssert.Equal("Anchorline1Anchorline2Anchorline3Anchorline4Anchorline5", ReadPageText(insidePaper[0]));
            TestAssert.Equal("Afteranchor", ReadPageText(insidePaper[1]));
            size.SetAttributeValue(w + "h", 10000);
            margins.SetAttributeValue(w + "bottom", 1200);

            // Its authored 80pt offset leaves too little paper even on a fresh page.
            anchor.Element(wp + "extent")!.SetAttributeValue("cy", 400 * 12700);
            var oversized = Paint(6000);
            TestAssert.Equal(1, oversized[0].Images.Count);
            TestAssert.Equal(0, oversized[1].Images.Count);
            TestAssert.Equal("Anchorline1Anchorline2Anchorline3Anchorline4Anchorline5", ReadPageText(oversized[0]));
            TestAssert.Equal("Afteranchor", ReadPageText(oversized[1]));
            anchor.Element(wp + "extent")!.SetAttributeValue("cy", 100 * 12700);

            // The same anchor at the opening boundary owns the whole paragraph.
            drawingRun.Remove();
            textRun.AddBeforeSelf(drawingRun);
            prefixSpacing.SetAttributeValue(w + "after", 0);
            foreach (int behind in new[] { 0, 1 })
            {
                anchor.SetAttributeValue("behindDoc", behind);
                var recovered = Paint(6600);
                TestAssert.Equal(2, recovered.Length);
                TestAssert.Equal("", ReadPageText(recovered[0]));
                TestAssert.Equal(0, recovered[0].Images.Count);
                TestAssert.Equal(0, recovered[0].Annotations.Count);
                TestAssert.Equal("Anchorline1Anchorline2Anchorline3Anchorline4Anchorline5Afteranchor", ReadPageText(recovered[1]));
                CheckFrame(recovered[1], 260);
                var link = recovered[1].Annotations.Single();
                TestAssert.Equal(uri, link.Uri);
                TestAssert.Equal(new PdfRectangle(60, 260, 380, 100), new PdfRectangle(link.X, link.Y, link.Width, link.Height));
                CheckEditingRange(recovered, 6600);
                if (behind == 1) CheckStoredContainers(recovered);

                var leadingFitting = Paint(1200);
                TestAssert.Equal(1, leadingFitting.Length);
                CheckFrame(leadingFitting[0], 200);
            }
            // Three lines fit the old body slot. The picture alone must not
            // overrule an authored keep on that otherwise fitting paragraph.
            var tail = textRun.Elements().TakeLast(4).ToArray();
            foreach (var child in tail) child.Remove();
            TestAssert.Equal("", ReadPageText(Paint(6600)[0]));
            var keep = new XElement(w + "keepLines");
            paragraph.Element(w + "pPr")!.AddFirst(keep);
            var kept = Paint(6600);
            TestAssert.Equal("Anchorline1Anchorline2Anchorline3", ReadPageText(kept[0]));
            TestAssert.Equal(1, kept[0].Images.Count);
            keep.Remove();
            textRun.Add(tail);
            prefixSpacing.Attribute(w + "after")!.Remove();
            drawingRun.Remove();
            textRun.AddAfterSelf(drawingRun);

            void CheckEditingRange(PdfPage[] expected, int prefix)
            {
                var start = new XElement(w + "proofErr", new XAttribute(w + "type", "spellStart"));
                var end = new XElement(w + "proofErr", new XAttribute(w + "type", "spellEnd"));
                drawingRun.AddBeforeSelf(start);
                drawingRun.AddAfterSelf(end);
                var edited = Paint(prefix);
                start.Remove();
                end.Remove();
                TestAssert.True(expected.Select(page => page.Content).SequenceEqual(edited.Select(page => page.Content)),
                    "An editing range preserves painted owner lines and picture placement on both pages.");
                TestAssert.Equal(expected[1].Annotations.Single(), edited[1].Annotations.Single());
                TestAssert.Equal(0, edited[0].Annotations.Count);

                var storedStart = new XElement(w + "sdt", new XElement(w + "sdtContent", start));
                var storedEnd = new XElement(w + "customXml", new XAttribute(w + "element", "Proofing"), end);
                drawingRun.AddBeforeSelf(storedStart);
                drawingRun.AddAfterSelf(storedEnd);
                var storedRange = Paint(prefix);
                storedStart.Remove();
                storedEnd.Remove();
                TestAssert.True(expected.Select(page => page.Content).SequenceEqual(storedRange.Select(page => page.Content)),
                    "Stored editing boundaries preserve painted owner lines and picture placement on both pages.");
                TestAssert.Equal(expected[1].Annotations.Single(), storedRange[1].Annotations.Single());
                TestAssert.Equal(0, storedRange[0].Annotations.Count);
            }

            void CheckStoredContainers(PdfPage[] expected)
            {
                foreach (var wrapper in new[]
                {
                    new XElement(w + "smartTag", new XElement(w + "smartTagPr")),
                    new XElement(w + "customXml", new XElement(w + "customXmlPr")),
                    new XElement(w + "sdt", new XElement(w + "sdtPr"), new XElement(w + "sdtContent")),
                })
                {
                    CheckOwner(drawingRun, wrapper);
                    if (wrapper.Name != w + "smartTag") CheckOwner(paragraph, wrapper);
                }

                void CheckOwner(XElement owner, XElement wrapper)
                {
                    owner.AddBeforeSelf(wrapper);
                    owner.Remove();
                    (wrapper.Element(w + "sdtContent") ?? wrapper).Add(owner);
                    var edited = Paint(6600);
                    owner.Remove();
                    wrapper.ReplaceWith(owner);
                    TestAssert.True(expected.Select(page => page.Content).SequenceEqual(edited.Select(page => page.Content)),
                        $"A stored {wrapper.Name.LocalName} preserves picture placement and continuation when it wraps {owner.Name.LocalName}.");
                    TestAssert.Equal(expected[1].Annotations.Single(), edited[1].Annotations.Single());
                    TestAssert.Equal(0, edited[0].Annotations.Count);
                }
            }

            PdfPage[] Paint(int prefixHeight, string wrapName = "wrapSquare")
            {
                wrap.Name = wp + wrapName;
                wrap.ReplaceNodes(wrapName == "wrapSquare" ? null : FullImageWrapPolygon());
                prefixSpacing.SetAttributeValue(w + "line", prefixHeight);
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                var diagnostics = new List<OoxPdfDiagnostic>();
                var pages = Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry, diagnostics.Add);
                TestAssert.True(diagnostics.All(item => item.Severity is not (OoxPdfSeverity.Warning or OoxPdfSeverity.Error)),
                    "The matching square picture must keep its supported placement.");
                return pages;
            }
        }

        static string ReadPageText(PdfPage page) =>
            string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).Select(show => show.Text))
                .Replace(" ", "", StringComparison.Ordinal);

        static void CheckFrame(PdfPage page, double bottom)
        {
            var frame = PaintedFrame(page);
            TestAssert.True(frame.SequenceEqual(new double[] { 380, 100, 60, bottom }),
                $"The visible picture must use the paragraph fragment origin. Actual PDF frame: {string.Join(", ", frame)}.");
        }

        XElement Position(string axis, string reference, int offset) =>
            new(wp + axis, new XAttribute("relativeFrom", reference), new XElement(wp + "posOffset", offset * 12700));
    }

    public static void DocxLineRelativeSquarePictureRetainsPaintAndNavigation()
    {
        const string uri = "https://example.invalid/line-relative-square";
        const string witness = "THE WRAP LABEL";
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace wp14 = OoxNamespaces.Office2010WordDrawingNamespace;
        XNamespace mc = OoxNamespaces.MarkupCompatibilityNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relationships.Add(new XElement(relationships.Name.Namespace + "Relationship", new XAttribute("Id", "rIdSquarePictureLink"),
            new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        document.Root!.SetAttributeValue(XNamespace.Xmlns + "wp14", wp14.NamespaceName);
        XElement source = document.Descendants(w + "p").Single();
        XElement anchor = source.Descendants(wp + "anchor").Single();
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 270 * 12700), new XAttribute("cy", 56 * 12700));
        XElement wrap = anchor.Element(wp + "wrapSquare")!;
        wrap.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", 1), new XAttribute("name", "Square picture"),
            new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdSquarePictureLink"))));
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        source.AddFirst(Spacing());
        source.Add(Text("OPENING LABEL"));
        source.AddAfterSelf(new XElement(w + "p", Spacing(), Text(witness)),
            new XElement(w + "p", new XElement(w + "pPr", new XElement(w + "pageBreakBefore")), Text("FOLLOWING PAGE")));
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            Compare(Paint("wrapNone", "line", 220), Paint("wrapSquare", "line", 220));
            var actual = Paint("wrapSquare", "line", 24);
            Compare(Paint("wrapSquare", "page", 60), actual);
            var label = DocxCommentsTests.ReadEmbeddedGlyphTextShows(actual[0], usePageCoordinates: true)
                .Single(show => show.Text == witness);
            var picture = PaintedFrame(actual[0]);
            TestAssert.True(label.X >= picture[2] + picture[0],
                "The next body line must use the existing square-wrap interval.");

            var bothSides = Paint("wrapSquare", "line", 24, wrapSide: "bothSides");
            Compare(bothSides, Paint("wrapSquare", "line", 24, wrapSide: " \tbothSides\r\n "));
            CheckUnsupported(Paint("wrapSquare", "line", 24,
                expectUnsupported: true, wrapSide: "\u00A0bothSides\u00A0"), bothSides.Length);

            var zero = Paint("wrapTopAndBottom", "line", 0);
            // A different fallback ensures that the zero percentage was selected.
            Compare(zero, Paint("wrapTopAndBottom", "line", 24, percentageOffset: "0"));
            CheckUnsupported(Paint("wrapTopAndBottom", "line", 24, percentageOffset: "50000", expectUnsupported: true), zero.Length);

            var characterZero = Paint("wrapNone", "line", 220, horizontal: Position("positionH", "character", 0));
            Compare(characterZero, Paint("wrapNone", "line", 220, horizontal: Position("positionH", "character", 48, "0")));
            CheckUnsupported(Paint("wrapNone", "line", 220, expectUnsupported: true,
                horizontal: Position("positionH", "character", 48, "50000")), characterZero.Length);

            PdfPage[] Paint(string modeName, string relative, int offset, string? percentageOffset = null,
                bool expectUnsupported = false, XElement? horizontal = null, string wrapSide = "right")
            {
                anchor.Element(wp + "positionH")!.ReplaceWith(horizontal ?? Position("positionH", "page", 48));
                anchor.Element(wp + "positionV")!.ReplaceWith(Position("positionV", relative, offset, percentageOffset));
                wrap.Name = wp + modeName;
                wrap.SetAttributeValue("wrapText", modeName == "wrapSquare" ? wrapSide : null);
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                var diagnostics = new List<OoxPdfDiagnostic>();
                var pages = Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry, diagnostics.Add);
                TestAssert.Equal(expectUnsupported, diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING"));
                return pages;
            }
        }

        void CheckUnsupported(PdfPage[] pages, int pageCount)
        {
            TestAssert.Equal(pageCount, pages.Length);
            TestAssert.True(pages.All(page => page.Images.Count == 0 && page.Annotations.All(link => link.Uri != uri)),
                "An unsupported drawing keeps its picture and URI off every page.");
        }

        void Compare(PdfPage[] expected, PdfPage[] actual)
        {
            TestAssert.Equal(2, expected.Length);
            TestAssert.Equal(expected.Length, actual.Length);
            TestAssert.True(PaintedFrame(expected[0]).SequenceEqual(PaintedFrame(actual[0])),
                "The line-relative picture must paint on the same physical page and frame.");
            TestAssert.Equal(expected[0].Annotations.Single(link => link.Uri == uri), actual[0].Annotations.Single(link => link.Uri == uri));
            TestAssert.Equal(expected[0].Content, actual[0].Content);
            TestAssert.Equal(expected[1].Content, actual[1].Content);
            TestAssert.Equal(0, actual[1].Images.Count);
            TestAssert.True(actual[1].Annotations.All(link => link.Uri != uri), "The URI belongs only to the painted page.");
        }

        XElement Position(string axis, string relative, int offset, string? percentageOffset = null)
        {
            var literal = new XElement(wp + "posOffset", offset * 12700);
            var position = new XElement(wp + axis, new XAttribute("relativeFrom", relative));
            if (percentageOffset is null)
                position.Add(literal);
            else
                position.Add(new XElement(mc + "AlternateContent",
                    new XElement(mc + "Choice", new XAttribute("Requires", "wp14"),
                        new XElement(wp14 + (axis == "positionH" ? "pctPosHOffset" : "pctPosVOffset"), percentageOffset)),
                    new XElement(mc + "Fallback", literal)));
            return position;
        }
        XElement Spacing() => new(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", 0),
            new XAttribute(w + "after", 0), new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact")));
        XElement Text(string content) => new(w + "r", new XElement(w + "t", content));
    }

    public static void DocxBodyPictureBandsFollowCellRowPagination()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement body = document.Descendants(w + "body").Single();
        XElement section = body.Element(w + "sectPr")!;
        section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 4400);
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            section.Element(w + "pgMar")!.SetAttributeValue(w + edge, 720);
        var template = new XElement(body.Descendants(wp + "anchor").Single());
        foreach (string distance in new[] { "distT", "distB", "distL", "distR" }) template.SetAttributeValue(distance, 0);
        var resolver = new PortableRenderingTests.PinnedResolver();
        var diagnostics = new List<OoxPdfDiagnostic>();
        var actual = Render(Write(positionedCell: false), resolver, OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, diagnostics.Add);
        var expected = Render(Write(positionedCell: true), resolver, OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        TestAssert.Equal(3, expected.Length);
        TestAssert.Equal(expected.Length, actual.Length);
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"), "Both placed pictures should be supported.");
        for (int page = 0; page < actual.Length; page++) TestAssert.Equal(expected[page].Content, actual[page].Content);
        TestAssert.Equal(0, actual[0].Images.Count);
        TestAssert.Equal(1, actual[1].Images.Count);
        TestAssert.Equal(1, actual[2].Images.Count);

        string Write(bool positionedCell)
        {
            XElement firstCellLine = Paragraph(0, Run("FIRST CELL LINE"));
            XElement cellDrawing = Picture(40, 16, positionedCell ? "page" : "character", positionedCell ? 36 : 0,
                positionedCell ? "page" : "line", positionedCell ? 60 : 0, positionedCell ? "wrapNone" : "wrapTopAndBottom");
            XElement[] following = [cellDrawing, Run("ANCHOR LINE"), Break(), Run("THIRD LINE"), Break(), Run("FOURTH LINE"), Break(), Run("FIFTH LINE")];
            var cell = new XElement(w + "tc", new XElement(w + "tcPr", TableWidth("tcW")), firstCellLine);
            if (positionedCell) cell.Add(Paragraph(320, following));
            else firstCellLine.Add(Break(), following);
            var margins = new XElement(w + "tblCellMar", new[] { "top", "bottom", "left", "right" }.Select(edge =>
                new XElement(w + edge, new XAttribute(w + "w", "0"), new XAttribute(w + "type", "dxa"))));
            var table = new XElement(w + "tbl", new XElement(w + "tblPr", TableWidth("tblW"), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")), margins),
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 9600))),
                new XElement(w + "tr", new XElement(w + "trPr", new XElement(w + "cantSplit")), cell));
            body.ReplaceNodes(Paragraph(0, Run("PAGE PREFIX")), table,
                Paragraph(0, Picture(270, 48, "page", 36, "page", 36, "wrapTopAndBottom"), Run("BODY LABEL")), section);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }

        XElement Paragraph(int before, params XElement[] runs) => new(w + "p", new XElement(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "before", before), new XAttribute(w + "after", 0), new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact"))), runs);
        XElement TableWidth(string localName) => new(w + localName, new XAttribute(w + "w", 9600), new XAttribute(w + "type", "dxa"));
        XElement Run(string text) => new(w + "r", new XElement(w + "t", text));
        XElement Break() => new(w + "r", new XElement(w + "br"));

        XElement Picture(int width, int height, string horizontal, int x, string vertical, int y, string wrap)
        {
            var anchor = new XElement(template);
            anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", width * 12700), new XAttribute("cy", height * 12700));
            anchor.Element(wp + "positionH")!.ReplaceWith(new XElement(wp + "positionH", new XAttribute("relativeFrom", horizontal), new XElement(wp + "posOffset", x * 12700)));
            anchor.Element(wp + "positionV")!.ReplaceWith(new XElement(wp + "positionV", new XAttribute("relativeFrom", vertical), new XElement(wp + "posOffset", y * 12700)));
            var wrapElement = new XElement(wp + wrap);
            anchor.Element(wp + "wrapSquare")!.ReplaceWith(wrapElement);
            wrapElement.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", width), new XAttribute("name", "Wrapped picture")));
            return new XElement(w + "r", new XElement(w + "drawing", anchor));
        }
    }

    public static void DocxDirectLegacyPictureFrameMatchesPageAnchorAndKeepsMark()
    {
        const string frame = """<w:framePr w:hSpace="187" w:wrap="notBeside" w:hAnchor="page" w:vAnchor="page" w:x="906" w:y="262"/>""";
        const string payload = """
            <wp:extent cx="904875" cy="1190625"/>
            <wp:effectExtent l="0" t="0" r="9525" b="9525"/>
            """;
        const string picture = """
            <wp:docPr id="1" name="Seal"/>
            <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
              <pic:pic><pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill></pic:pic>
            </a:graphicData></a:graphic>
            """;
        string inline = $"<wp:inline>{payload}{picture}</wp:inline>";
        string anchor = $"""
            <wp:anchor distT="0" distB="0" distL="0" distR="0" behindDoc="0" relativeHeight="0" layoutInCell="1" allowOverlap="1">
              <wp:positionH relativeFrom="page"><wp:posOffset>575310</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="page"><wp:posOffset>166370</wp:posOffset></wp:positionV>
              {payload}<wp:wrapTopAndBottom/>{picture}
            </wp:anchor>
            """;
        string control = Document(anchor);
        string framed = Document(inline, frame);
        const string keepOff = """<w:keepNext w:val="0"/>""";
        string ordinary = Document(inline);
        const string blank = "<w:p/>";
        string joinedNeighbor = $"<w:p><w:pPr>{frame}</w:pPr></w:p>";
        string joined = Document(inline, frame, joinedNeighbor);
        string unframedJoined = Document(inline, following: blank);
        string mixed = Document(inline, frame, extraRunContent: "<w:t>Picture caption</w:t>");
        string unframedMixed = Document(inline, extraRunContent: "<w:t>Picture caption</w:t>");
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage actual = Render(framed, resolver, mode, geometry).Single();
            PdfPage expected = Render(control, resolver, mode, geometry).Single();
            PdfPage inlinePage = Render(ordinary, resolver, mode, geometry).Single();
            TestAssert.Equal(expected.Content, actual.Content);
            TestAssert.Equal(actual.Content, Render(Document(inline, frame, storeOwner: true), resolver, mode, geometry).Single().Content);
            TestAssert.Equal(actual.Content, Render(Document(inline, frame, storeRun: true), resolver, mode, geometry).Single().Content);
            TestAssert.Equal(actual.Content, Render(Document(inline, keepOff + frame), resolver, mode, geometry).Single().Content);
            foreach (string unsupportedKeep in new[] { "<w:keepNext/>", """<w:keepNext w:val="invalid"/>""", keepOff + keepOff })
            {
                string fallback = Render(Document(inline, unsupportedKeep), resolver, mode, geometry).Single().Content;
                TestAssert.Equal(fallback, Render(Document(inline, unsupportedKeep + frame), resolver, mode, geometry).Single().Content);
            }
            TestAssert.True(PaintedFrame(expected).SequenceEqual(PaintedFrame(actual)),
                "The projected frame paints in the same rectangle as the explicit page anchor.");
            TestAssert.True(!PaintedFrame(inlinePage).SequenceEqual(PaintedFrame(actual)),
                "An ordinary inline image still follows paragraph flow.");
            TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(actual, usePageCoordinates: true)
                .Any(show => show.Text.Trim() == "Following body label"),
                "Moving the picture preserves visible text in the following paragraph.");
            TestAssert.Equal(Render(unframedJoined, resolver, mode, geometry).Single().Content,
                Render(joined, resolver, mode, geometry).Single().Content);
            TestAssert.Equal(Render(unframedJoined, resolver, mode, geometry).Single().Content,
                Render(Document(inline, frame, joinedNeighbor, storeOwner: true), resolver, mode, geometry).Single().Content);
            TestAssert.Equal(Render(unframedJoined, resolver, mode, geometry).Single().Content,
                Render(Document(inline, frame, $"<w:customXml w:element=\"sharedFrame\">{joinedNeighbor}</w:customXml>"),
                    resolver, mode, geometry).Single().Content);
            TestAssert.Equal(Render(unframedMixed, resolver, mode, geometry).Single().Content,
                Render(mixed, resolver, mode, geometry).Single().Content);
            const string secondRun = "<w:r><w:t>Separate caption</w:t></w:r>";
            TestAssert.Equal(Render(Document(inline, storeRun: true, extraParagraphContent: secondRun), resolver, mode, geometry).Single().Content,
                Render(Document(inline, frame, storeRun: true, extraParagraphContent: secondRun), resolver, mode, geometry).Single().Content);
        }

        static string Document(string drawing, string frame = "", string following = "", string extraRunContent = "",
            bool storeOwner = false, bool storeRun = false, string extraParagraphContent = "")
        {
            string content = $"<w:r><w:drawing>{drawing}</w:drawing>{extraRunContent}</w:r>{extraParagraphContent}";
            if (storeRun) content = $"<w:sdt><w:sdtContent>{content}</w:sdtContent></w:sdt>";
            string owner = $"<w:p><w:pPr>{frame}</w:pPr>{content}</w:p>";
            if (storeOwner) owner = $"<w:sdt><w:sdtContent>{owner}</w:sdtContent></w:sdt>";
            return TestFixtures.WriteDocxInlinePng($"""
                {owner}
                {following}
                <w:p><w:r><w:t>Following body label</w:t></w:r></w:p>
                """, TestFixtures.CreateRgbPng(1, 1, [255, 0, 0]));
        }
    }

    public static void DocxLegacyPictureMovesWithItsCaptionAndWrapsFollower()
    {
        const string frame = """<w:framePr w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin"/>""";
        const string exact = """<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>""";
        const string caption = "Picture caption";
        const string follower = "Following body label";
        string[] labels = Enumerable.Range(1, 23).Select(number => $"Filler {number:D2}").ToArray();
        string fitting = Document(18, frame);
        string overflowing = Document(23, frame);
        string proofed = Document(23, frame, proofedCaption: true);
        string stored = Document(23, frame, proofedCaption: true, storePictureAndCaption: true);
        string oversized = Document(23, frame, pictureHeight: 340);
        string oversizedInline = Document(23, "", pictureHeight: 340);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            CheckFrame(Render(fitting, resolver, mode, geometry), lastPrefix: labels[17], expectedPage: 1);
            var overflowingPages = Render(overflowing, resolver, mode, geometry);
            CheckFrame(overflowingPages, lastPrefix: labels[22], expectedPage: 2);
            TestAssert.True(Render(proofed, resolver, mode, geometry).Select(page => page.Content)
                .SequenceEqual(overflowingPages.Select(page => page.Content)),
                "Spelling markers must preserve picture, caption and following text geometry.");
            TestAssert.True(Render(stored, resolver, mode, geometry).Select(page => page.Content)
                .SequenceEqual(overflowingPages.Select(page => page.Content)),
                "A rich-text control retains the order, frame and page of the picture and caption.");
            TestAssert.True(Render(oversized, resolver, mode, geometry).Select(page => page.Content)
                .SequenceEqual(Render(oversizedInline, resolver, mode, geometry).Select(page => page.Content)),
                "A frame that cannot fit on a fresh page retains the original picture and caption flow.");
        }

        string Document(int prefixCount, string properties, int pictureHeight = 80, bool proofedCaption = false,
            bool storePictureAndCaption = false)
        {
            string prefix = string.Concat(labels.Take(prefixCount).Select(label => Paragraph(label, exact)));
            string picture = TestFixtures.DocxInlinePngRun.Replace("cx=\"914400\" cy=\"914400\"",
                FormattableString.Invariant($"cx=\"1016000\" cy=\"{pictureHeight * 12700}\""), StringComparison.Ordinal);
            string beforeCaption = proofedCaption ? """<w:proofErr w:type="spellStart"/>""" : "";
            string afterCaption = proofedCaption ? """<w:proofErr w:type="spellEnd"/>""" : "";
            string content = $"{picture}{beforeCaption}<w:r><w:t>{caption}</w:t></w:r>{afterCaption}";
            if (storePictureAndCaption) content = $"<w:sdt><w:sdtContent>{content}</w:sdtContent></w:sdt>";
            string input = TestFixtures.WriteDocxInlinePng($"""
                {prefix}
                <w:p><w:pPr><w:spacing w:before="0" w:after="0"/>{properties}</w:pPr>{content}</w:p>
                {Paragraph(follower, exact)}
                """, TestFixtures.CreateRgbPng(1, 1, [255, 0, 0]));
            var parts = ReadParts(input);
            string document = System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]);
            parts["word/document.xml"] = TestFixtures.Utf8(document.Replace("""<w:pgSz w:w="12240" w:h="15840"/>""",
                """<w:pgSz w:w="9600" w:h="8000"/><w:pgMar w:top="800" w:bottom="800" w:left="800" w:right="800"/>""",
                StringComparison.Ordinal));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }

        static void CheckFrame(PdfPage[] pages, string lastPrefix, int expectedPage)
        {
            TestAssert.Equal(expectedPage, pages.Length);
            var picturePage = pages[expectedPage - 1];
            double[] picture = PaintedFrame(picturePage);
            TestAssert.True(picture.Take(3).SequenceEqual(new[] { 80d, 80d, 40d }),
                "The picture retains its full extent at the frame's left edge.");
            var captionLine = FindLabel(pages, caption);
            var followerLine = FindLabel(pages, follower);
            TestAssert.Equal(1, FindLabel(pages, lastPrefix).Page);
            TestAssert.True(captionLine.Page == expectedPage && captionLine.X == 40d &&
                picture[3] - captionLine.Y is > 5d and < 15d, "The caption paints below its picture.");
            TestAssert.True(followerLine.Page == expectedPage && followerLine.X == 140d &&
                picture[3] + picture[1] - followerLine.Y is > 5d and < 15d,
                "The next body line paints beside the frame's right edge.");
        }
    }

    public static void DocxGroupedLegacyTextFrameWrapsAtFollowingParagraph()
    {
        const string frame = """
            <w:framePr w:w="3000" w:hSpace="283" w:wrap="around"
                       w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="0"/>
            """;
        const string following = "AnchorFirst this is the ordinary paragraph with room for all words before AnchorLast";
        string prefix = Paragraph("BeforeFrame");
        string group = Paragraph("FrameAlpha", frame) + Paragraph("FrameBeta", frame);
        const string exactLine = """<w:spacing w:after="0" w:line="400" w:lineRule="exact"/>""";
        string filler = string.Concat(Enumerable.Range(1, 8).Select(i => Paragraph($"Filler {i}", exactLine)));
        const string longAlpha = "FrameAlpha frames preserve these separate words across the lines of the tall frame AlphaEnd";
        const string longBeta = "FrameBeta the second group paragraph also needs several more lines before BetaEnd";
        const string compressed = """<w:spacing w:after="0" w:line="20" w:lineRule="exact"/>""";
        const string largeGlyphs = """<w:rPr><w:sz w:val="48"/></w:rPr>""";
        const string table = """
            <w:tbl>
              <w:tblPr><w:tblW w:w="10800" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="5400"/><w:gridCol w:w="5400"/></w:tblGrid>
              <w:tr>
                <w:tc><w:tcPr><w:tcW w:w="5400" w:type="dxa"/></w:tcPr>
                  <w:p><w:r><w:t>Left cell</w:t></w:r></w:p>
                </w:tc>
                <w:tc><w:tcPr><w:tcW w:w="5400" w:type="dxa"/></w:tcPr>
                  <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Right cell</w:t></w:r></w:p>
                </w:tc>
              </w:tr>
            </w:tbl>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] pages = RenderBody(prefix + group + Paragraph(following), 15840, mode, geometry);
            TestAssert.Equal(1, pages.Length);
            CheckAlignedGroup(pages, expectedPage: 1);
            var first = FindLabel(pages, "AnchorFirst");
            var last = FindLabel(pages, "AnchorLast");
            TestAssert.True(first.Y - last.Y > 6d, "The following paragraph must wrap beside the group.");

            var unframed = RenderBody(prefix + Paragraph("FrameAlpha") + Paragraph("FrameBeta") + Paragraph(following),
                15840, mode, geometry);
            TestAssert.Equal(FindLabel(unframed, "AnchorFirst").Y, FindLabel(unframed, "AnchorLast").Y);

            const string explicitAnchor = """w:vAnchor="text" """;
            string defaultAnchor = frame.Replace(explicitAnchor, "", StringComparison.Ordinal);
            foreach (var (firstFrame, secondFrame) in new[] { (defaultAnchor, defaultAnchor), (defaultAnchor, frame), (frame, defaultAnchor) })
            {
                var equivalent = RenderBody(prefix + Paragraph("FrameAlpha", firstFrame) + Paragraph("FrameBeta", secondFrame) +
                    Paragraph(following), 15840, mode, geometry);
                CheckAlignedGroup(equivalent, expectedPage: 1);
                TestAssert.Equal(pages[0].Content, equivalent.Single().Content);
            }
            foreach (string reference in new[] { "page", "margin", "invalid", "" })
            {
                string distinct = frame.Replace(explicitAnchor, $"""w:vAnchor="{reference}" """, StringComparison.Ordinal);
                CheckOrdinaryFallback(Paragraph("FrameAlpha", defaultAnchor) + Paragraph("FrameBeta", distinct) + Paragraph(following),
                    Paragraph("FrameAlpha") + Paragraph("FrameBeta") + Paragraph(following),
                    mode, geometry, "FrameAlpha", "FrameBeta", "AnchorFirst", "AnchorLast");
            }

            var nextPage = RenderBody(prefix + group + Paragraph(following, "<w:pageBreakBefore/>"),
                15840, mode, geometry);
            TestAssert.Equal(2, nextPage.Length);
            TestAssert.Equal(1, FindLabel(nextPage, "BeforeFrame").Page);
            CheckAlignedGroup(nextPage, expectedPage: 2);

            string bottomAnchor = Paragraph("BottomAnchor");
            var shortPage = RenderBody(filler + bottomAnchor, 5200, mode, geometry);
            var nearBottom = FindLabel(shortPage, "BottomAnchor");
            TestAssert.True(nearBottom.Page == 1 && nearBottom.Y < 65d,
                "The short following paragraph must fit near the bottom of the first page.");
            var fallback = RenderBody(filler + Paragraph(longAlpha, frame) + Paragraph(longBeta, frame) + bottomAnchor,
                5200, mode, geometry);
            var unframedBottom = RenderBody(filler + Paragraph(longAlpha) + Paragraph(longBeta) + bottomAnchor,
                5200, mode, geometry);
            TestAssert.Equal(unframedBottom.Length, fallback.Length);
            foreach (string label in new[] { "FrameAlpha", "AlphaEnd", "FrameBeta", "BetaEnd", "BottomAnchor" })
                TestAssert.Equal(FindLabel(unframedBottom, label), FindLabel(fallback, label));

            string shortOwner = Paragraph("ShortOwner");
            CheckOrdinaryFallback(
                Paragraph("LargeGlyphs", frame + compressed, largeGlyphs) + Paragraph("FrameBeta", frame) + shortOwner,
                Paragraph("LargeGlyphs", compressed, largeGlyphs) + Paragraph("FrameBeta") + shortOwner,
                mode, geometry, "LargeGlyphs", "FrameBeta", "ShortOwner");
            var adjacentTable = RenderBody(prefix + Paragraph(longAlpha, frame) + Paragraph(longBeta, frame) + shortOwner + table,
                15840, mode, geometry);
            TestAssert.Equal(1, adjacentTable.Length);
            var tableOwner = FindLabel(adjacentTable, "ShortOwner");
            var firstFrameLabel = FindLabel(adjacentTable, "FrameAlpha");
            var lastFrameLabel = FindLabel(adjacentTable, "BetaEnd");
            var rightCell = FindLabel(adjacentTable, "Right cell");
            TestAssert.True(firstFrameLabel.X - tableOwner.X > 180d && rightCell.Y < lastFrameLabel.Y - 6d,
                "A full-width table clears the admitted frame and keeps its right-cell text visible.");
            CheckOrdinaryFallback(
                Paragraph("FrameAlpha", frame) + Paragraph("FrameBeta", frame.Replace("3000", "2800", StringComparison.Ordinal)) + shortOwner,
                Paragraph("FrameAlpha") + Paragraph("FrameBeta") + shortOwner,
                mode, geometry, "FrameAlpha", "FrameBeta", "ShortOwner");
        }

        void CheckOrdinaryFallback(string framed, string ordinary, OoxPdfDocxMarkupMode mode,
            OoxPdfDocxMarkupGeometryMode geometry, params string[] labels)
        {
            PdfPage[] expected = RenderBody(prefix + ordinary, 15840, mode, geometry);
            PdfPage[] actual = RenderBody(prefix + framed, 15840, mode, geometry);
            TestAssert.Equal(expected.Length, actual.Length);
            for (int page = 0; page < expected.Length; page++)
                TestAssert.Equal(expected[page].Content, actual[page].Content);
            foreach (string label in labels)
                TestAssert.Equal(FindLabel(expected, label), FindLabel(actual, label));
        }

        static void CheckAlignedGroup(PdfPage[] pages, int expectedPage)
        {
            var alpha = FindLabel(pages, "FrameAlpha");
            var beta = FindLabel(pages, "FrameBeta");
            var body = FindLabel(pages, "AnchorFirst");
            TestAssert.Equal(expectedPage, alpha.Page);
            TestAssert.Equal(expectedPage, beta.Page);
            TestAssert.Equal(expectedPage, body.Page);
            TestAssert.True(alpha.X - body.X > 180d && Math.Abs(alpha.X - beta.X) < 1d,
                "Both paragraphs must use the same frame at the right margin.");
            TestAssert.True(Math.Abs(alpha.Y - body.Y) < 2d && alpha.Y - beta.Y > 6d,
                "The first frame line must align with the following body's first baseline, and the second must follow inside the frame.");
        }

        PdfPage[] RenderBody(string body, int height, OoxPdfDocxMarkupMode mode, OoxPdfDocxMarkupGeometryMode geometry) =>
            RenderFrameBody(body, height, resolver, mode, geometry);
    }

    public static void DocxAutomaticMarginFrameKeepsSoftLinesAndSuppressesVanishedLeadingMark()
    {
        const string frame = """
            <w:framePr w:w="2126" w:hSpace="283" w:wrap="around"
                       w:vAnchor="margin" w:hAnchor="margin" w:x="0" w:y="480"/>
            """;
        const string before = "FrameBefore";
        const string following = "FrameBeside";
        const string ink = "FrameInk";
        const string tail = "FrameTail";
        string text = $"""
            <w:p><w:pPr>{frame}</w:pPr>
              <w:r><w:t>{ink}</w:t><w:br/><w:t>{tail}</w:t></w:r>
            </w:p>
            """;
        const string vanish = "<w:vanish/>";
        const string width = "w:w=\"2126\"";
        const string respelledWidth = "w:w=\"02126\"";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var hidden = Render(Mark(vanish));
            var removed = Render("");
            var visible = Render(Mark("""<w:vanish w:val="0"/>"""));
            var ordinary = Render("", text.Replace(frame, "", StringComparison.Ordinal));
            TestAssert.Equal(removed.Single().Content, hidden.Single().Content);
            TestAssert.Equal(hidden.Single().Content, Render(Mark(vanish), storedGroup: true).Single().Content);
            TestAssert.Equal(hidden.Single().Content, Render(Mark(vanish), storedOwner: true).Single().Content);
            const string bookmark = """
                <w:bookmarkStart w:id="1" w:name="BetweenFrameAndOwner"/><w:bookmarkEnd w:id="1"/>
                """;
            TestAssert.Equal(Render(Mark(vanish), divider: bookmark).Single().Content,
                Render(Mark(vanish), storedGroup: true, storedOwner: true, divider: bookmark).Single().Content);
            var (page, x, y) = FindLabel(hidden, ink);
            var (_, afterX, afterY) = FindLabel(hidden, following);
            var (_, visibleX, visibleY) = FindLabel(visible, ink);
            TestAssert.Equal(1, page);
            double tailY = FindLabel(hidden, tail).Y;
            TestAssert.True(Math.Abs(afterX - x - 120.45d) <= .01d && afterY >= tailY - .01d && afterY <= y + .01d,
                "The following paragraph paints beside the measured frame and its two authored lines.");
            TestAssert.True(Math.Abs(visibleX - x) <= .01d && visibleY < y - 6d &&
                FindLabel(visible, tail).Y < visibleY,
                "A visible leading mark retains its vertical advance while both authored lines still paint.");
            TestAssert.Equal(FindLabel(ordinary, before), FindLabel(hidden, before));
            TestAssert.Equal(FindLabel(ordinary, before).X, FindLabel(ordinary, following).X);

            const string line = """<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>""";
            PdfPage[] RenderTopContact(int offset) =>
                RenderFrameBody(Paragraph("Above", line) + Paragraph("Contact", line) +
                    Paragraph(ink, frame.Replace("480", offset.ToString(System.Globalization.CultureInfo.InvariantCulture),
                        StringComparison.Ordinal) + line) +
                    Paragraph("Alongside", line) + Paragraph("Below", line), 15840, resolver, mode, geometry);
            var contact = RenderTopContact(480);
            var gap = RenderTopContact(481);
            var contactLine = FindLabel(contact, "Contact");
            var gapLine = FindLabel(gap, "Contact");
            TestAssert.Equal(FindLabel(gap, "Above"), FindLabel(contact, "Above"));
            TestAssert.Equal(gapLine.X, FindLabel(contact, "Below").X);
            TestAssert.True(Math.Abs(contactLine.X - gapLine.X - 120.45d) <= .01d &&
                contactLine.Y == gapLine.Y && contactLine.Page == gapLine.Page,
                "The line touching the upper edge wraps at the frame's right edge on the same baseline.");
            TestAssert.Equal(FindLabel(contact, "Alongside").X, contactLine.X);

            var respelledText = text.Replace(width, respelledWidth, StringComparison.Ordinal);
            var respelledSecond = Render(Mark(vanish), respelledText);
            var respelledBoth = Render(Mark(vanish).Replace(width, respelledWidth, StringComparison.Ordinal), respelledText);
            TestAssert.Equal(hidden.Single().Content, respelledSecond.Single().Content);
            TestAssert.Equal(hidden.Single().Content, respelledBoth.Single().Content);

            var unequal = Render(Mark(vanish), text.Replace(width, "w:w=\"2127\"", StringComparison.Ordinal));
            TestAssert.Equal(FindLabel(ordinary, following).X, FindLabel(unequal, following).X);
            TestAssert.Equal(1, FindLabel(unequal, ink).Page);
            TestAssert.Equal(1, FindLabel(unequal, tail).Page);

            const string suppressedBorder = """<w:pBdr><w:bottom w:val="nil"/></w:pBdr>""";
            TestAssert.Equal(hidden.Single().Content, Render(Mark(vanish, suppressedBorder)).Single().Content);
            TestAssert.Equal(hidden.Single().Content, Render(Mark(vanish), TextWithBorder(suppressedBorder)).Single().Content);

            foreach (string value in new[] { "single", "futureBorder" })
            {
                string border = $"""<w:pBdr><w:bottom w:val="{value}" w:sz="8" w:color="000000"/></w:pBdr>""";
                var fallback = Render(Mark(vanish), TextWithBorder(border));
                TestAssert.Equal(FindLabel(ordinary, following).X, FindLabel(fallback, following).X);
                TestAssert.Equal(1, FindLabel(fallback, ink).Page);
                TestAssert.Equal(1, FindLabel(fallback, tail).Page);
            }

            string TextWithBorder(string border) => text.Replace(frame, frame + border, StringComparison.Ordinal);
            string Mark(string runProperties, string border = "") =>
                $"<w:p><w:pPr>{frame}{border}<w:rPr>{runProperties}</w:rPr></w:pPr></w:p>";
            PdfPage[] Render(string first, string? content = null, bool storedGroup = false, bool storedOwner = false,
                string divider = "")
            {
                string group = first + (content ?? text);
                string owner = Paragraph(following);
                if (storedGroup) group = $"<w:sdt><w:sdtPr/><w:sdtContent>{group}</w:sdtContent></w:sdt>";
                if (storedOwner) owner = $"""<w:customXml w:element="owner">{owner}</w:customXml>""";
                return RenderFrameBody(Paragraph(before) + group + divider + owner, 15840, resolver, mode, geometry);
            }
        }
    }

    public static void DocxLegacyFrameRunBreaksFollowCompatibilitySetting()
    {
        const string frame = """
            <w:framePr w:w="2000" w:h="480" w:hRule="exact" w:wrap="notBeside"
                       w:vAnchor="text" w:hAnchor="margin" w:x="0"/>
            """;
        const string enabled = "<w:showBreaksInFrames/>";
        const string disabled = "<w:showBreaksInFrames w:val=\"0\"/>";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            foreach (string kind in new[] { "page", "column" })
            {
                string runBreak = $"""<w:r><w:br w:type="{kind}"/></w:r>""";
                var ordinary = Render(FramedParagraph("", ""), null);
                var leading = Render(FramedParagraph(runBreak, ""), null);
                var trailing = Render(FramedParagraph("", runBreak), disabled);
                TestAssert.Equal(ordinary.Single().Content, leading.Single().Content);
                TestAssert.Equal(ordinary.Single().Content, trailing.Single().Content);
                TestAssert.Equal(1, FindLabel(ordinary, "Frame owner").Page);

                var exposesRunBreak = Render(FramedParagraph("", runBreak), enabled);
                TestAssert.Equal(2, exposesRunBreak.Length);
                TestAssert.Equal(2, FindLabel(exposesRunBreak, "Frame owner").Page);
                var ordinaryRunBreak = Render(FramedParagraph("", runBreak).Replace(frame, "", StringComparison.Ordinal), null);
                TestAssert.Equal(2, ordinaryRunBreak.Length);
            }

            var paragraphBreak = Render(FramedParagraph("", "", "<w:pageBreakBefore/>"), null);
            TestAssert.Equal(2, FindLabel(paragraphBreak, "Framed ink").Page);

            const string ordinaryColumnBreak = """<w:p><w:r><w:br w:type="column"/></w:r></w:p>""";
            const string frameColumnBreak = """<w:r><w:br w:type="column"/></w:r>""";
            var diagnostics = new List<OoxPdfDiagnostic>();
            var ordinaryColumns = RenderColumns(FramedParagraph("", ""), null, ordinaryColumnBreak);
            string[] ordinaryWarnings = diagnostics.Select(item => item.Id).ToArray();
            TestAssert.True(!ordinaryWarnings.Contains("DOCX_UNSUPPORTED_MULTI_COLUMN", StringComparer.Ordinal),
                "One active break accounts for the two-column body.");
            var ignoredColumnBreak = RenderColumns(FramedParagraph("", frameColumnBreak), null, ordinaryColumnBreak);
            TestAssert.True(ordinaryColumns.Select(page => page.Content).SequenceEqual(ignoredColumnBreak.Select(page => page.Content)),
                "Ignoring the framed break preserves the ordinary column layout.");
            TestAssert.True(ordinaryWarnings.SequenceEqual(diagnostics.Select(item => item.Id)),
                "The support check counts the same active breaks as body layout.");
            RenderColumns(FramedParagraph("", frameColumnBreak), enabled, "");
            TestAssert.True(!diagnostics.Any(item => item.Id == "DOCX_UNSUPPORTED_MULTI_COLUMN"),
                "The enabled frame break accounts for the two-column body.");
            RenderColumns(FramedParagraph("", frameColumnBreak), null, "");
            TestAssert.True(diagnostics.Any(item => item.Id == "DOCX_UNSUPPORTED_MULTI_COLUMN"),
                "An ignored break cannot stand in for explicit body column flow.");

            PdfPage[] Render(string paragraph, string? compatibility) =>
                RenderFrameBody(Paragraph("Before frame") + paragraph + Paragraph("Frame owner"),
                    15840, resolver, mode, geometry, compatibility);

            PdfPage[] RenderColumns(string paragraph, string? compatibility, string columnBreak)
            {
                diagnostics.Clear();
                return RenderFrameBody(Paragraph("Before frame") + paragraph + Paragraph("Frame owner") +
                    columnBreak + Paragraph("Following text"), 15840, resolver, mode, geometry,
                    compatibility, columns: 2, diagnosticSink: diagnostics.Add);
            }
        }

        static string FramedParagraph(string leading, string trailing, string properties = "") => $"""
            <w:p><w:pPr>{frame}{properties}</w:pPr>{leading}<w:r><w:t>Framed ink</w:t></w:r>{trailing}</w:p>
            """;
    }

    public static void DocxColumnRelativeLegacyFrameKeepsSixLinesTogetherAndWrapsFollower()
    {
        const string spacing = """
            <w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>
            """;
        const string frame = """
            <w:framePr w:w="2000" w:h="1440" w:hRule="exact" w:wrap="around"
                       w:vAnchor="text" w:hAnchor="text" w:y="20"/>
            """;
        const string runProperties = """<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>""";
        const string ignoredBreak = """<w:br w:type="page"/>""";
        const string follower = "AFTER FRAME";
        string[] labels = Enumerable.Range(1, 6).Select(number => $"FRAME {number}").ToArray();
        string[] prefixLabels = Enumerable.Range(1, 23).Select(number => $"FILLER {number:D2}").ToArray();
        string prefix = string.Concat(prefixLabels.Select(label => Paragraph(label, spacing, runProperties)));
        string shortPrefix = string.Concat(prefixLabels.Take(19).Select(label => Paragraph(label, spacing, runProperties)));
        string following = Paragraph(follower, spacing, runProperties);
        var resolver = new PortableRenderingTests.PinnedResolver();

        foreach (var (mode, geometry) in Views())
        {
            var moved = Render(prefix + FramedParagraph(ignoredBreak) + following);
            CheckFrame(moved, columnX: 260d);
            var unbroken = Render(prefix + FramedParagraph("") + following);
            TestAssert.Equal(moved.Single().Content, unbroken.Single().Content);

            var prefixOnly = Render(prefix);
            foreach (string label in prefixLabels)
                TestAssert.Equal(FindLabel(prefixOnly, label), FindLabel(moved, label));

            CheckFrame(Render(shortPrefix + FramedParagraph(ignoredBreak) + following), columnX: 40d);

            PdfPage[] Render(string body) =>
                RenderFrameBody(body, 8000, resolver, mode, geometry, columns: 2, width: 9600, margin: 800, columnGap: 800);
        }

        string FramedParagraph(string leading)
        {
            string runs = string.Join("<w:r><w:br/></w:r>", labels.Select((label, index) =>
                $"<w:r>{runProperties}{(index == 0 ? leading : "")}<w:t>{label}</w:t></w:r>"));
            return $"<w:p><w:pPr>{spacing}{frame}</w:pPr>{runs}</w:p>";
        }

        void CheckFrame(PdfPage[] pages, double columnX)
        {
            TestAssert.Equal(1, pages.Length);
            var first = FindLabel(pages, labels[0]);
            var last = FindLabel(pages, labels[^1]);
            for (int index = 0; index < labels.Length; index++)
            {
                var line = FindLabel(pages, labels[index]);
                TestAssert.True(line.Page == 1 && Math.Abs(line.X - columnX) < .1d &&
                    Math.Abs(first.Y - line.Y - 12d * index) < .1d,
                    $"All six frame lines must share column origin {columnX} and the authored 12pt cadence.");
            }

            var after = FindLabel(pages, follower);
            TestAssert.True(after.Page == 1 && Math.Abs(after.X - columnX - 100d) < .1d &&
                Math.Abs(after.Y - first.Y - 1d) < 1d,
                "The following paragraph must paint beside the first line at the frame's right edge.");

            bool hasCompleteViewport = Regex.Matches(pages[0].Content, @"(?m)^([-0-9.]+) ([-0-9.]+) 100 72 re W n")
                .Any(match =>
                {
                    double left = double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
                    double bottom = double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
                    return Math.Abs(left - columnX) < .1d && last.Y - bottom > 1d && bottom + 72d - first.Y > 1d;
                });
            TestAssert.True(hasCompleteViewport, "The complete frame must paint in its authored 100×72pt viewport.");
        }
    }

    public static void DocxAutoHeightLegacyFrameWrapsFollowerAfterPageBreakBefore()
    {
        const string spacing = """
            <w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>
            """;
        const string frame = """
            <w:framePr w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="text" w:x="0"/>
            """;
        const string runProperties = """<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>""";
        const string previous = "BEFORE THE BREAK", follower = "FRAME FOLLOWER";
        string[] labels = ["FRAME FIRST", "FRAME SECOND", "FRAME THIRD"];
        string runs = string.Join("<w:r><w:br/></w:r>", labels.Select(label => $"<w:r>{runProperties}<w:t>{label}</w:t></w:r>"));
        string framed = $"<w:p><w:pPr>{spacing}{frame}<w:pageBreakBefore/></w:pPr>{runs}</w:p>";
        string following = Paragraph(follower, spacing, runProperties);
        var resolver = new PortableRenderingTests.PinnedResolver();

        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] pages = Render(Paragraph(previous, spacing, runProperties) + framed + following);
            TestAssert.Equal(2, pages.Length);
            TestAssert.Equal(1, FindLabel(pages, previous).Page);
            var first = FindLabel(pages, labels[0]);
            TestAssert.Equal(2, first.Page);
            for (int line = 1; line < labels.Length; line++)
            {
                var placed = FindLabel(pages, labels[line]);
                TestAssert.Equal(first.Page, placed.Page);
                Close(first.X, placed.X);
                Close(first.Y - 12d * line, placed.Y);
            }
            var next = FindLabel(pages, follower);
            TestAssert.Equal(first.Page, next.Page);
            Close(first.X + 100d, next.X);
            Close(first.Y, next.Y);
            PortableRenderingTests.ReadPaintedSourceLabels(pages[1], [.. labels, follower]);

            // A break coalesced at the beginning leaves all lines in ordinary flow.
            PdfPage[] firstPage = Render(framed + following);
            TestAssert.Equal(1, firstPage.Length);
            var ordinaryFrame = FindLabel(firstPage, labels[0]);
            var ordinaryNext = FindLabel(firstPage, follower);
            Close(ordinaryFrame.X, ordinaryNext.X);
            Close(ordinaryFrame.Y - 36d, ordinaryNext.Y);

            PdfPage[] Render(string body) =>
                RenderFrameBody(body, 8000, resolver, mode, geometry, width: 9600, margin: 800);
        }

        static void Close(double expected, double observed) => TestAssert.True(Math.Abs(expected - observed) < .02d,
            $"Expected {expected}pt, observed {observed}pt.");
    }

    public static void DocxLegacyFrameUsesMeasuredWidthWhenOmitted()
    {
        const string frameLabel = "Measured frame";
        const string following = "OwnerStart words fill the first interval and continue through the ordinary paragraph until OwnerEnd";
        const string line = """<w:spacing w:after="0" w:line="240" w:lineRule="exact"/>""";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] Render(string properties) => RenderFrameBody(Paragraph("Previous", line) +
                Paragraph(frameLabel, line + properties) + Paragraph(following, line), 15840, resolver, mode, geometry);
            string Frame(string position, string size = "") =>
                $"""<w:framePr w:wrap="around" w:vAnchor="text" w:hAnchor="margin" {position} {size}/>""";

            var ordinary = Render("");
            foreach (var (position, size) in new[]
            {
                ("""w:x='2200'""", """w:h='720' w:hRule='exact'"""),
                ("""w:xAlign='right'""", ""),
            })
            {
                var pages = Render(Frame(position, size));
                TestAssert.Equal(1, pages.Length);
                var label = FindLabel(pages, frameLabel);
                var owner = FindLabel(pages, "OwnerStart");
                TestAssert.True(label.X - owner.X >= 109d && Math.Abs(label.Y - owner.Y) < 1d,
                    "The measured frame must paint next to its following paragraph on the same baseline.");
                TestAssert.Equal(FindLabel(ordinary, "Previous"), FindLabel(pages, "Previous"));
                TestAssert.Equal(1, FindLabel(pages, "OwnerEnd").Page);
            }

            var explicitZero = Render(Frame("""w:xAlign='right'""", """w:w='0'"""));
            var tooShort = Render(Frame("""w:xAlign='right'""", """w:h='40' w:hRule='exact'"""));
            TestAssert.Equal(ordinary.Single().Content, explicitZero.Single().Content);
            TestAssert.Equal(ordinary.Single().Content, tooShort.Single().Content);
        }
    }

    public static void DocxSingleExactLegacyTextFrameReservesAuthoredWrapHeight()
    {
        const string shading = """<w:shd w:val="clear" w:fill="12BFD8"/>""";
        string prefix = Paragraph("BeforeFrame");
        string body = Paragraph("FrameOwner") + Paragraph("BetweenLines") +
            Paragraph("WrapFirst this is the ordinary paragraph with room for all words before WrapLast");
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] tall = RenderFrameBody(prefix + Frame(1600) + body, 15840, resolver, mode, geometry);
            PdfPage[] shortFit = RenderFrameBody(prefix + Frame(640) + body, 15840, resolver, mode, geometry);
            CheckFrame(tall, 80d);
            CheckFrame(shortFit, 32d);
            TestAssert.True(FindLabel(tall, "WrapFirst").Y - FindLabel(tall, "WrapLast").Y > 6d,
                "The empty part of the authored 80pt frame must still restrict body line width.");
            TestAssert.Equal(FindLabel(shortFit, "WrapFirst").Y, FindLabel(shortFit, "WrapLast").Y);

            PdfPage[] overflow = RenderFrameBody(prefix + Frame(100) + body, 15840, resolver, mode, geometry);
            PdfPage[] ordinary = RenderFrameBody(prefix + Paragraph("FramedInk", shading) + body, 15840, resolver, mode, geometry);
            TestAssert.Equal(ordinary.Single().Content, overflow.Single().Content);
            foreach (string label in new[] { "BeforeFrame", "FramedInk", "FrameOwner", "BetweenLines", "WrapFirst", "WrapLast" })
                TestAssert.Equal(FindLabel(ordinary, label), FindLabel(overflow, label));
        }

        static string Frame(int height) => Paragraph("FramedInk", $"""
            <w:framePr w:w="3000" w:h="{height}" w:hRule="exact" w:hSpace="283" w:wrap="around"
                       w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="0"/>
            {shading}
            """);

        static void CheckFrame(PdfPage[] pages, double height)
        {
            var label = FindLabel(pages, "FramedInk");
            var owner = FindLabel(pages, "FrameOwner");
            TestAssert.True(label.Page == 1 && owner.Page == 1 && label.X - owner.X > 180d &&
                Math.Abs(label.Y - owner.Y) < 2d, "The single frame must align with its following paragraph on the right.");
            string content = pages.Single().Content;
            Match clip = Regex.Matches(content, @"(?m)^(?<rectangle>(?<x>[-\d.]+) [-\d.]+ (?<width>[-\d.]+) (?<height>[-\d.]+)) re W n")
                .Single(match => Math.Abs(Coordinate(match, "x") - label.X) < 1d &&
                    Math.Abs(Coordinate(match, "width") - 150d) < .01d && Math.Abs(Coordinate(match, "height") - height) < .01d);
            string color = $"{PdfDocumentWriter.FormatColor(0x12)} {PdfDocumentWriter.FormatColor(0xBF)} {PdfDocumentWriter.FormatColor(0xD8)} rg";
            Match fill = Regex.Match(content, $"(?m)^{Regex.Escape(color)}\\r?\\n{Regex.Escape(clip.Groups["rectangle"].Value)} re f\\r?$");
            TestAssert.True(fill.Success && fill.Index < clip.Index,
                "The authored shading must fill the full frame rectangle before its text is clipped and painted.");

            static double Coordinate(Match match, string name) =>
                double.Parse(match.Groups[name].Value, CultureInfo.InvariantCulture);
        }
    }

    public static void DocxFixedLegacyFrameKeepsFollowingParagraphPageOwnership()
    {
        const string exactLine = """<w:spacing w:after="0" w:line="400" w:lineRule="exact"/>""";
        const string ownerText = "OwnerStart words fill the first interval and continue through the ordinary paragraph until OwnerEnd";
        const string positionedTable = """
            <w:tbl>
              <w:tblPr>
                <w:tblpPr w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="0" w:tblpY="0"/>
                <w:tblW w:w="10800" w:type="dxa"/><w:tblLayout w:type="fixed"/>
              </w:tblPr>
              <w:tblGrid><w:gridCol w:w="10800"/></w:tblGrid>
              <w:tr><w:tc><w:tcPr><w:tcW w:w="10800" w:type="dxa"/></w:tcPr>
                <w:p><w:r><w:t>PositionedCell</w:t></w:r></w:p>
              </w:tc></w:tr>
            </w:tbl>
            """;
        const string clip = "216 688 180 48 re W n";
        string prefix = Paragraph("BeforeFrame", exactLine);
        string owner = Paragraph(ownerText);
        string pageFrame = Frame("page", 1120);
        string marginFrame = Frame("margin", 400);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] pageRelative = RenderFrameBody(prefix + pageFrame + owner, 15840, resolver, mode, geometry);
            PdfPage[] marginRelative = RenderFrameBody(prefix + marginFrame + owner, 15840, resolver, mode, geometry);
            TestAssert.Equal(pageRelative.Single().Content, marginRelative.Single().Content);
            CheckOwnedFrame(pageRelative, 1);

            var first = FindLabel(pageRelative, "OwnerStart");
            TestAssert.True(first.X < 216d && first.Y > 688d && first.Y < 736d,
                "The owner's first line must start alongside the fixed frame.");
            TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(pageRelative[0], usePageCoordinates: true)
                .Any(show => show.X >= 396d && Math.Abs(show.Y - first.Y) < .01d),
                "The first line must also use the clear interval on the other side of the frame.");

            string nextOwner = Paragraph(ownerText, "<w:pageBreakBefore/>");
            PdfPage[] nextPage = RenderFrameBody(prefix + pageFrame + nextOwner, 15840, resolver, mode, geometry);
            PdfPage[] nextMargin = RenderFrameBody(prefix + marginFrame + nextOwner, 15840, resolver, mode, geometry);
            TestAssert.Equal(2, nextPage.Length);
            TestAssert.Equal(2, nextMargin.Length);
            TestAssert.Equal(nextPage[0].Content, nextMargin[0].Content);
            TestAssert.Equal(nextPage[1].Content, nextMargin[1].Content);
            CheckOwnedFrame(nextPage, 2);
            TestAssert.True(!nextPage[0].Content.Contains(clip, StringComparison.Ordinal),
                "The predecessor's page must not receive the frame viewport.");

            string conflict = Paragraph("ShortOwner", exactLine) + positionedTable;
            PdfPage[] fallback = RenderFrameBody(prefix + marginFrame + conflict, 15840, resolver, mode, geometry);
            PdfPage[] ordinary = RenderFrameBody(prefix + Paragraph("FixedFrameInk") + conflict, 15840, resolver, mode, geometry);
            TestAssert.Equal(ordinary.Single().Content, fallback.Single().Content);
            TestAssert.Equal(1, FindLabel(fallback, "PositionedCell").Page);
        }

        static string Frame(string anchor, int offset) => Paragraph("FixedFrameInk", $"""
            <w:framePr w:w="3600" w:h="960" w:hRule="exact" w:wrap="around"
                       w:vAnchor="{anchor}" w:hAnchor="page" w:xAlign="center" w:y="{offset}"/>
            """);

        static void CheckOwnedFrame(PdfPage[] pages, int page)
        {
            TestAssert.Equal(1, FindLabel(pages, "BeforeFrame").Page);
            TestAssert.Equal(page, FindLabel(pages, "OwnerStart").Page);
            TestAssert.Equal(page, FindLabel(pages, "OwnerEnd").Page);
            var frame = FindLabel(pages, "FixedFrameInk");
            TestAssert.True(frame.Page == page && frame.X >= 216d && frame.X < 396d && frame.Y > 688d && frame.Y < 736d,
                "The frame glyphs must paint inside its fixed viewport on the owner's physical page.");
            TestAssert.True(pages[page - 1].Content.Contains(clip, StringComparison.Ordinal),
                "The frame must retain the authored page-local clip at either physical page owner.");
        }
    }

    public static void DocxPageRelativeGroupedLegacyFrameCanUseTopMargin()
    {
        const string clip = "350 700 133 80 re W n";
        string body = Paragraph("BodyOwner") + Paragraph("BodyAfter");
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] expected = Render(body);
            PdfPage[] locked = Render(Group("1") + body);
            PdfPage page = locked.Single();
            TestAssert.True(page.Content.Contains(clip, StringComparison.Ordinal),
                "The physical frame starts at 12 pt below the page top, above the 36 pt body margin.");
            var first = FindLabel(locked, "TelephoneFirst");
            var last = FindLabel(locked, "FrameLast");
            TestAssert.True(first.X == 350d && last.X == first.X && first.Y > 756d && last.Y < first.Y && last.Y > 700d,
                "Both group labels paint in order in the page-relative viewport.");
            TestAssert.Equal(FindLabel(expected, "BodyOwner"), FindLabel(locked, "BodyOwner"));
            TestAssert.Equal(FindLabel(expected, "BodyAfter"), FindLabel(locked, "BodyAfter"));
            TestAssert.Equal(page.Content, Render(Group(null) + body).Single().Content);
            TestAssert.Equal(page.Content, Render(Group("0") + body).Single().Content);
            TestAssert.Equal(page.Content, Render(Group("1", secondAnchorLock: "true") + body).Single().Content);
            TestAssert.Equal(page.Content, Render(Group("0", secondAnchorLock: "false") + body).Single().Content);

            PdfPage plain = Render(Paragraph("TelephoneFirst") + Paragraph("FrameLast") + body).Single();
            TestAssert.Equal(plain.Content, Render(Group("1", secondAnchorLock: "0") + body).Single().Content);
            TestAssert.Equal(plain.Content, Render(Group("malformed") + body).Single().Content);
            TestAssert.Equal(plain.Content, Render(Group("1", height: 40) + body).Single().Content);
            TestAssert.Equal(plain.Content, Render(Group("1", rule: "auto") + body).Single().Content);
            PdfPage[] largeBearing = Render(Group("1", first: "JordanFirst") + body);
            TestAssert.True(largeBearing.Single().Content.Contains(clip, StringComparison.Ordinal),
                "A left bearing with visible glyph ink and a fitting advance must keep the authored viewport.");
            TestAssert.Equal(first.X, FindLabel(largeBearing, "JordanFirst").X);
            const string outsideInk = "\u0301FrameFirst";
            PdfPage outside = Render(Paragraph(outsideInk) + Paragraph("FrameLast") + body).Single();
            TestAssert.Equal(outside.Content, Render(Group("1", first: outsideInk) + body).Single().Content);

            PdfPage[] Render(string source) => RenderFrameBody(source, 15840, resolver, mode, geometry);
        }

        static string Group(string? anchorLock, int height = 1600, string rule = "exact", string first = "TelephoneFirst",
            string? secondAnchorLock = null)
        {
            return Paragraph(first, FrameProperties(anchorLock)) +
                Paragraph("FrameLast", FrameProperties(secondAnchorLock ?? anchorLock));

            string FrameProperties(string? value)
            {
                string lockAttribute = value is null ? "" : $" w:anchorLock=\"{value}\"";
                return $"""
                    <w:framePr w:w="2660" w:h="{height}" w:hRule="{rule}" w:wrap="around"
                               w:vAnchor="page" w:hAnchor="page" w:x="7000" w:y="240"{lockAttribute}/>
                    """;
            }
        }
    }

    public static void DocxLegacyFrameWrapKeepsLaterFrameWithDisplacedOwner()
    {
        const string leftFrame = """
            <w:framePr w:w="3000" w:h="1600" w:hRule="exact" w:hSpace="283" w:wrap="around"
                       w:vAnchor="text" w:hAnchor="margin" w:xAlign="left" w:y="0"/>
            """;
        const string rightFrame = """
            <w:framePr w:w="2800" w:hSpace="283" w:wrap="around"
                       w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="0"/>
            """;
        string prefix = Paragraph("BeforeBothFrames");
        string firstOwner = Paragraph("FirstOwner this is the ordinary paragraph with room for all words before FirstTail");
        string between = string.Concat(Enumerable.Range(1, 4).Select(i => Paragraph($"Between frames {i}")));
        string later = between + Paragraph("RightAlpha", rightFrame) + Paragraph("RightBeta", rightFrame) +
            Paragraph("SecondOwner");
        const string adjacentFirstText = "AdjacentFirst bright balcony cedar delta early fabric granite harbor island AdjacentTail";
        const string wideRightFrame = """
            <w:framePr w:w="5200" w:hSpace="283" w:wrap="around"
                       w:vAnchor="text" w:hAnchor="margin" w:xAlign="right" w:y="0"/>
            """;
        string adjacentPrefix = prefix + Paragraph("LeftInk", leftFrame) + Paragraph(adjacentFirstText);
        string adjacentOwner = Paragraph("NextOwner");
        string adjacentGroup = Paragraph("WideAlpha", wideRightFrame) + Paragraph("WideBeta", wideRightFrame);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var pages = RenderFrameBody(prefix + Paragraph("LeftInk", leftFrame) + firstOwner + later,
                15840, resolver, mode, geometry);
            var laterOnly = RenderFrameBody(prefix + firstOwner + later, 15840, resolver, mode, geometry);
            var left = FindLabel(pages, "LeftInk");
            var first = FindLabel(pages, "FirstOwner");
            var right = FindLabel(pages, "RightAlpha");
            var second = FindLabel(pages, "SecondOwner");

            TestAssert.True(first.X - left.X > 120d && Math.Abs(first.Y - left.Y) < 2d &&
                first.Y - FindLabel(pages, "FirstTail").Y > 6d,
                "The first frame must add a wrapped line beside its left frame.");
            TestAssert.True(FindLabel(laterOnly, "SecondOwner").Y - second.Y > 6d,
                "The first frame's added body line must displace the second owner on the same page.");
            TestAssert.True(right.X - second.X > 180d && Math.Abs(right.Y - second.Y) < 2d &&
                right.Y - FindLabel(pages, "RightBeta").Y > 6d,
                "Both right-frame labels must paint with the displaced owner.");

            string content = pages.Single().Content;
            TestAssert.True(Regex.IsMatch(content, @"(?m)^[-\d.]+ [-\d.]+ 150 80 re W n") &&
                Regex.IsMatch(content, @"(?m)^[-\d.]+ [-\d.]+ 140 [\d.]+ re W n"),
                "Both the left exact frame and the later measured frame must emit their clips.");
            TestAssert.Equal(1, laterOnly.Length);

            var firstFrameOnly = RenderFrameBody(adjacentPrefix + adjacentOwner, 15840, resolver, mode, geometry);
            var adjacent = RenderFrameBody(adjacentPrefix + adjacentGroup + adjacentOwner, 15840, resolver, mode, geometry);
            TestAssert.Equal(1, adjacent.Length);
            TestAssert.True(FindLabel(firstFrameOnly, "AdjacentFirst").Y - FindLabel(firstFrameOnly, "AdjacentTail").Y > 6d,
                "The earlier owner must already wrap beside the left frame.");
            // The later band initially starts on the last line of the reflowed owner.
            // Its narrower interval must not change any line before its own source.
            foreach (string word in adjacentFirstText.Split(' '))
                TestAssert.Equal(FindLabel(firstFrameOnly, word), FindLabel(adjacent, word));
            var adjacentAnchor = FindLabel(adjacent, "NextOwner");
            var wideAlpha = FindLabel(adjacent, "WideAlpha");
            TestAssert.Equal(FindLabel(firstFrameOnly, "NextOwner"), adjacentAnchor);
            TestAssert.True(wideAlpha.X - adjacentAnchor.X > 80d && Math.Abs(wideAlpha.Y - adjacentAnchor.Y) < 2d &&
                wideAlpha.Y - FindLabel(adjacent, "WideBeta").Y > 6d,
                "The later frame must still paint beside its own paragraph.");
        }
    }

    public static void DocxTopBottomBodyRectangleKeepsItsOwnLineOnTheAdmittedPage()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var fitting = Render(prefixHeight: 12, rectangleHeight: 30);
            AssertRectangle(fitting, expectedPage: 1, expectedTop: 744);

            var ordinary = Render(prefixHeight: 696, rectangleHeight: null);
            TestAssert.Equal(1, ordinary.Length);
            var moved = Render(prefixHeight: 696, rectangleHeight: 30);
            AssertRectangle(moved, expectedPage: 2, expectedTop: 756);
            TestAssert.Equal(FindLabel(ordinary, "Prior label"), FindLabel(moved, "Prior label"));

            foreach (var wrapper in new (string Name, string Start, string End)[]
            {
                ("customXml", """<w:customXml w:uri="urn:public-probe" w:element="rectangle">""", "</w:customXml>"),
                ("smartTag", """<w:smartTag w:uri="urn:public-probe" w:element="rectangle">""", "</w:smartTag>"),
                ("sdt", "<w:sdt><w:sdtPr/><w:sdtContent>", "</w:sdtContent></w:sdt>"),
            })
            {
                var wrapped = Render(prefixHeight: 696, rectangleHeight: 30, drawingRunWrapper: (wrapper.Start, wrapper.End));
                AssertRectangle(wrapped, expectedPage: 2, expectedTop: 756);
                TestAssert.True(moved.Select(page => page.Content).SequenceEqual(wrapped.Select(page => page.Content)),
                    $"The {wrapper.Name} wrapper must preserve the rectangle and the text on both pages.");
            }

            foreach (string transform in new[] { "", """ rot="0" flipH="false" flipV="0" """,
                """ rot="+21600000" """, """ rot="-21600000" """ })
            {
                var identity = Render(prefixHeight: 696, rectangleHeight: 30, transformAttributes: transform);
                AssertRectangle(identity, expectedPage: 2, expectedTop: 756);
                TestAssert.True(moved.Select(page => page.Content).SequenceEqual(identity.Select(page => page.Content)),
                    "The identity transform must preserve the rectangle, text positions and page owners.");
            }
            var quarterTurn = Render(prefixHeight: 696, rectangleHeight: 30, transformAttributes: """ rot="5400000" """);
            TestAssert.Equal(ordinary.Single().Content, quarterTurn.Single().Content);

            const string bidiOff = """<w:bidi w:val="0"/>""";
            var bidiOffOwner = Render(prefixHeight: 696, rectangleHeight: 30, ownerBidi: bidiOff);
            AssertRectangle(bidiOffOwner, expectedPage: 2, expectedTop: 756);
            TestAssert.True(moved.Select(page => page.Content).SequenceEqual(bidiOffOwner.Select(page => page.Content)),
                "Explicitly disabling bidi preserves the wrapped rectangle and the text on both pages.");
            foreach (string ownerBidi in new[] { "<w:bidi/>", """<w:bidi w:val="invalid"/>""" })
            {
                var fallback = Render(prefixHeight: 696, rectangleHeight: 30, ownerBidi: ownerBidi).Single();
                var unpainted = Render(prefixHeight: 696, rectangleHeight: null, ownerBidi: ownerBidi).Single();
                TestAssert.Equal(unpainted.Content, fallback.Content);
            }

            foreach (string transforms in new[]
            {
                """<a:alpha val="100000"/>""",
                """<a:alpha val="50000"/><a:alphaMod val="200000"/>""",
                """<a:shade val="100000"/>""",
                """<a:tint val="100000"/>""",
            })
            {
                var opaque = Render(prefixHeight: 696, rectangleHeight: 30, fillTransforms: transforms);
                AssertRectangle(opaque, expectedPage: 2, expectedTop: 756);
                TestAssert.True(moved.Select(page => page.Content).SequenceEqual(opaque.Select(page => page.Content)),
                    "An unchanged opaque fill must preserve the rectangle and the text on both pages.");
            }

            foreach (string transforms in new[]
            {
                """<a:alpha val="50000"/>""",
                """<a:alpha val="invalid"/>""",
                """<a:shade val="50000"/>""",
                """<a:tint val="50000"/>""",
                """<a:shade val="invalid"/>""",
            })
            {
                var fallback = Render(prefixHeight: 696, rectangleHeight: 30, fillTransforms: transforms);
                TestAssert.Equal(ordinary.Single().Content, fallback.Single().Content);
            }

            var oversized = Render(prefixHeight: 696, rectangleHeight: 714);
            TestAssert.Equal(ordinary.Single().Content, oversized.Single().Content);
            var hidden = Render(prefixHeight: 696, rectangleHeight: 30, hiddenDrawing: true);
            TestAssert.Equal(ordinary.Single().Content, hidden.Single().Content);
            var field = Render(prefixHeight: 696, rectangleHeight: 30, fieldOwned: true);
            TestAssert.Equal(Render(prefixHeight: 696, rectangleHeight: null, fieldOwned: true).Single().Content,
                field.Single().Content);

            PdfPage[] Render(int prefixHeight, int? rectangleHeight, bool hiddenDrawing = false, bool fieldOwned = false,
                string? transformAttributes = null, string? fillTransforms = null, (string Start, string End)? drawingRunWrapper = null,
                string ownerBidi = "")
            {
                string anchor = rectangleHeight is int height ? OwnerRectangle(height, hiddenDrawing) : string.Empty;
                if (rectangleHeight is int transformHeight && transformAttributes is not null)
                {
                    string transform = $"""
                        <a:xfrm{transformAttributes}><a:off x="0" y="0"/><a:ext cx="{144 * 12700}" cy="{transformHeight * 12700}"/></a:xfrm>
                        """;
                    anchor = anchor.Replace("<wps:spPr>", "<wps:spPr>" + transform, StringComparison.Ordinal);
                }
                if (fillTransforms is not null)
                    anchor = anchor.Replace("""<a:srgbClr val="12BFD8"/>""",
                        $"""<a:srgbClr val="12BFD8">{fillTransforms}</a:srgbClr>""", StringComparison.Ordinal);
                if (drawingRunWrapper is { } wrapper)
                    anchor = wrapper.Start + anchor + wrapper.End;
                if (fieldOwned)
                    anchor = $"""
                        <w:r><w:fldChar w:fldCharType="begin"/></w:r>
                        <w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>
                        <w:r><w:fldChar w:fldCharType="separate"/></w:r>{anchor}
                        <w:r><w:fldChar w:fldCharType="end"/></w:r>
                        """;
                string owner = $"<w:p><w:pPr>{ownerBidi}{RectangleOwnerSpacing(12)}</w:pPr>{anchor}<w:r><w:t>Owner label</w:t></w:r></w:p>";
                return RenderFrameBody(Paragraph("Prior label", RectangleOwnerSpacing(prefixHeight)) +
                    owner + Paragraph("Following label", RectangleOwnerSpacing(12)), 15840, resolver, mode, geometry);
            }
        }

        static void AssertRectangle(PdfPage[] pages, int expectedPage, double expectedTop)
        {
            TestAssert.Equal(expectedPage, pages.Length);
            const string rectangle = @"(?m)^36 (?<bottom>[-\d.]+) 144 30 re f\b";
            var matches = pages.SelectMany((page, index) => Regex.Matches(page.Content, rectangle)
                .Select(match => (Page: index + 1, Match: match))).ToArray();
            var paint = matches.Single();
            TestAssert.Equal(expectedPage, paint.Page);
            double bottom = double.Parse(paint.Match.Groups["bottom"].Value, CultureInfo.InvariantCulture);
            TestAssert.Equal(expectedTop - 30, bottom);
            var owner = FindLabel(pages, "Owner label");
            var following = FindLabel(pages, "Following label");
            TestAssert.Equal(expectedPage, owner.Page);
            TestAssert.Equal(expectedPage, following.Page);
            TestAssert.True(bottom > owner.Y && Math.Abs(owner.Y - following.Y - 12) < .001,
                "The owner clears the visible rectangle and its following line retains the exact advance.");
        }
    }

    public static void DocxTopBottomBodyRectangleAtOwnerBottomClearsFollowingParagraph()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var ordinary = Render(null);
            var wrapped = Render(30);
            TestAssert.Equal(2, wrapped.Length);
            TestAssert.Equal(FindLabel(ordinary, "Prior label"), FindLabel(wrapped, "Prior label"));
            TestAssert.Equal(FindLabel(ordinary, "Owner label"), FindLabel(wrapped, "Owner label"));
            TestAssert.True(Regex.IsMatch(wrapped[0].Content, @"(?m)^36 36 144 30 re f\b"),
                "The full authored rectangle paints at the owner line's bottom on page one.");
            TestAssert.Equal(2, FindLabel(wrapped, "Following label").Page);
            TestAssert.Equal(2, FindLabel(wrapped, "Following tail").Page);

            var fitting = Render(6);
            TestAssert.Equal(1, fitting.Length);
            TestAssert.True(Regex.IsMatch(fitting[0].Content, @"(?m)^36 60 144 6 re f\b"), "The shorter rectangle still paints.");
            TestAssert.True(Math.Abs(FindLabel(ordinary, "Following label").Y - FindLabel(fitting, "Following label").Y - 6) < .001, "A fitting follower moves by the rectangle height.");

            TestAssert.Equal(ordinary.Single().Content, Render(31).Single().Content);
            TestAssert.Equal(ordinary.Single().Content, Render(30, offset: 11).Single().Content);

            var margin = Render(6, horizontalReference: "margin", horizontalOffset: 120);
            TestAssert.Equal(1, margin.Length);
            TestAssert.True(Regex.IsMatch(margin[0].Content, @"(?m)^156 60 144 6 re f\b"),
                "A margin-relative rectangle retains its authored horizontal offset and starts at the owner line's bottom.");
            TestAssert.Equal(margin[0].Content,
                Render(6, horizontalReference: "margin", horizontalOffset: 120, blockControl: true).Single().Content);
            TestAssert.Equal(FindLabel(ordinary, "Owner label"), FindLabel(margin, "Owner label"));
            TestAssert.Equal(FindLabel(fitting, "Following label"), FindLabel(margin, "Following label"));
            TestAssert.Equal(ordinary.Single().Content,
                Render(6, offset: 11, horizontalReference: "margin", horizontalOffset: 120).Single().Content);

            var keptControl = Render(null, keep: true);
            var kept = Render(30, keep: true);
            TestAssert.Equal(2, kept.Length);
            TestAssert.Equal(FindLabel(keptControl, "Prior label"), FindLabel(kept, "Prior label"));
            foreach (string label in new[] { "Kept heading", "Owner label", "Following label", "Following tail" })
                TestAssert.Equal(2, FindLabel(kept, label).Page);
            TestAssert.True(Regex.IsMatch(kept[1].Content, @"(?m)^36 702 144 30 re f\b"),
                "Moving the keep chain also moves its full rectangle, below the owner line.");
            TestAssert.Equal(keptControl.Single().Content, Render(690, keep: true).Single().Content);

            var tallControl = Render(null, keep: true, tallFollower: true);
            var rejectedInk = Render(30, keep: true, tallFollower: true);
            TestAssert.True(tallControl.Select(page => page.Content).SequenceEqual(rejectedInk.Select(page => page.Content)),
                "Oversized follower ink rejects the reservation and retains the original paragraph flow.");

            PdfPage[] Render(int? height, int offset = 12, bool keep = false, bool tallFollower = false,
                string horizontalReference = "column", int horizontalOffset = 0, bool blockControl = false)
            {
                string anchor = height is int extent ? OwnerRectangle(extent, false, horizontalReference: horizontalReference,
                    verticalOffset: offset, horizontalOffset: horizontalOffset) : string.Empty;
                string keepProperties = keep ? "<w:keepNext/>" + RectangleOwnerSpacing(12) : RectangleOwnerSpacing(12);
                string owner = $"<w:p><w:pPr>{keepProperties}</w:pPr>{anchor}<w:r><w:t>Owner label</w:t></w:r></w:p>";
                if (blockControl) owner = StoredRectangleOwner(owner);
                string followerStyle = tallFollower ? """<w:rPr><w:sz w:val="72"/></w:rPr>""" : string.Empty;
                string following = $"""
                    <w:p><w:pPr>{RectangleOwnerSpacing(12)}</w:pPr>
                      <w:r>{followerStyle}<w:t>Following label</w:t><w:br/><w:t>Following tail</w:t></w:r>
                    </w:p>
                    """;
                string heading = keep ? Paragraph("Kept heading", keepProperties) : string.Empty;
                return RenderFrameBody(Paragraph("Prior label", RectangleOwnerSpacing(keep ? 666 : 678)) + heading + owner + following,
                    15840, resolver, mode, geometry);
            }
        }
    }

    public static void DocxDropCapUsesItsAuthoredBaselineAndSharesBodyWrap()
    {
        const string frame = """<w:framePr w:dropCap="drop" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="text"/>""";
        const string square = """<wp:wrapSquare wrapText="bothSides"/>""";
        const string first = "First cap line";
        const string second = "Second cap line";
        const string third = "Third cap line";
        const string fourth = "Fourth cap line";
        string pair = OwnerRectangle(24, false, square, width: 120) +
            OwnerRectangle(24, false, square, width: 120, horizontalOffset: 420);
        string tail = string.Join(' ', Enumerable.Range(1, 24).Select(number => $"item{number:D2}"));
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var pages = Render(frame, lowering: -14);
            var page = pages.Single();
            var cap = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
                .Single(show => show.Text == "A");
            TestAssert.Equal(36d, cap.Size);
            var firstLine = FindLabel(pages, first);
            var secondLine = FindLabel(pages, second);
            var thirdLine = FindLabel(pages, third);
            var fourthLine = FindLabel(pages, fourth);
            TestAssert.Equal(12d, FindLabel(pages, "Before cap").Y - firstLine.Y);
            TestAssert.True(Math.Abs(thirdLine.Y - cap.Y - 2.2d) <= .001d,
                "The 36pt cap lowers by the authored seven points inside its frame.");
            var font = cap.Font.Font;
            double width = cap.Size * font.GetAdvanceWidth(font.MapCodePoint('A')) / font.UnitsPerEm;
            TestAssert.True(Math.Abs(firstLine.X - cap.X - width) <= .001d,
                "The first three lines wrap beside the measured cap advance.");
            TestAssert.Equal(firstLine.X, secondLine.X);
            TestAssert.Equal(firstLine.X, thirdLine.X);
            TestAssert.Equal(cap.X, fourthLine.X);
            TestAssert.Equal(2, Regex.Matches(page.Content, @"(?m)^[0-9.-]+ [0-9.-]+ 120 24 re f\b").Count);

            foreach (var (start, end) in new[]
            {
                ("""<w:proofErr w:type="spellStart"/>""", """<w:proofErr w:type="spellEnd"/>"""),
                ("""<w:permStart w:id="901" w:edGrp="everyone"/>""", """<w:permEnd w:id="901"/>"""),
                ("<w:sdt><w:sdtContent>", "</w:sdtContent></w:sdt>"),
                ("""<w:customXml w:element="DropCap"><w:customXmlPr/>""", "</w:customXml>")
            })
            {
                var marked = Render(frame, lowering: -14, start, end).Single();
                TestAssert.Equal(page.Content, marked.Content);
            }

            var overflowing = Render(frame, lowering: -50);
            var ordinary = Render("", lowering: -50);
            TestAssert.Equal(ordinary.Single().Content, overflowing.Single().Content);
            TestAssert.Equal(36d, firstLine.Y - FindLabel(overflowing, first).Y);

            PdfPage[] Render(string frameProperties, int lowering, string start = "", string end = "")
            {
                string carrier = $"""
                    <w:p><w:pPr>{frameProperties}{RectangleOwnerSpacing(36)}</w:pPr>
                      {start}
                      <w:r><w:rPr><w:sz w:val="72"/><w:position w:val="{lowering}"/></w:rPr><w:t>A</w:t></w:r>
                      {end}
                    </w:p>
                    """;
                string prose = $"""
                    <w:p><w:pPr>{RectangleOwnerSpacing(12)}</w:pPr>
                      <w:r><w:t>{first}</w:t><w:br/><w:t>{second}</w:t><w:br/><w:t>{third}</w:t><w:br/><w:t>{fourth}</w:t></w:r>
                    </w:p>{Paragraph("SQUARES", RectangleOwnerSpacing(12))}
                    <w:p><w:pPr>{RectangleOwnerSpacing(12)}</w:pPr>{pair}<w:r><w:t>{tail}</w:t></w:r></w:p>
                    """;
                return RenderFrameBody(Paragraph("Before cap", RectangleOwnerSpacing(12)) + carrier + prose,
                    15840, resolver, mode, geometry);
            }
        }
    }

    public static void DocxOpeningBodyRectanglesWrapTheSameParagraphTogether()
    {
        const string square = """<wp:wrapSquare wrapText="bothSides"/>""";
        const string leftFill = "36 732 120 24 re f";
        const string rightFill = "456 732 120 24 re f";
        const string unsupported = "DOCX_UNSUPPORTED_FLOATING_DRAWING";
        string text = string.Join(' ', Enumerable.Range(1, 24).Select(number => $"item{number:D2}"));
        string left = OwnerRectangle(24, false, square, width: 120);
        string right = OwnerRectangle(24, false, square, width: 120, horizontalOffset: 420);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage placed = Render(left + right);
            TestAssert.Contains(leftFill, placed.Content);
            TestAssert.Contains(rightFill, placed.Content);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != unsupported),
                "Both admitted rectangles have foreground paint.");
            var lines = DocxCommentsTests.ReadEmbeddedGlyphTextShows(placed, usePageCoordinates: true, honorActualText: false)
                .Where(show => !string.IsNullOrWhiteSpace(show.Text)).GroupBy(show => show.Y).ToArray();
            TestAssert.Equal(text, string.Join(' ', lines.Select(line => string.Concat(line.Select(show => show.Text)).Trim())));
            TestAssert.True(lines.Length >= 3, "The paragraph continues below both rectangles.");
            TestAssert.Equal(156d, lines[0].First().X);
            TestAssert.Equal(156d, lines[1].First().X);
            TestAssert.Equal(36d, lines[2].First().X);
            TestAssert.Equal(12d, lines[0].Key - lines[1].Key);
            TestAssert.Equal(placed.Content, Render(left + right, blockControl: true).Content);

            const string bookmarkStart = """<w:bookmarkStart w:id="913" w:name="BetweenOpeningDrawings"/>""";
            const string bookmarkEnd = """<w:bookmarkEnd w:id="913"/>""";
            const string proofStart = """<w:proofErr w:type="spellStart"/>""";
            const string proofEnd = """<w:proofErr w:type="spellEnd"/>""";
            const string permissionStart = """<w:permStart w:id="901" w:edGrp="everyone"/>""";
            const string permissionEnd = """<w:permEnd w:id="901"/>""";
            const string runStart = "<w:r>", runEnd = "</w:r>";
            string packed = left.TrimEnd()[..^runEnd.Length] + right[runStart.Length..];
            const string smartTagStart = """<w:smartTag w:uri="urn:test" w:element="opening"><w:smartTagPr/>""";
            const string smartTagEnd = "</w:smartTag>";
            const string customStart = """<w:customXml w:uri="urn:test" w:element="opening"><w:customXmlPr/>""";
            const string customEnd = "</w:customXml>";
            const string controlStart = "<w:sdt><w:sdtPr/><w:sdtContent>";
            const string controlEnd = "</w:sdtContent></w:sdt>";
            foreach (string equivalent in new[]
            {
                left + bookmarkStart + bookmarkEnd + right,
                left + bookmarkStart + right + bookmarkEnd,
                left + proofStart + right + proofEnd,
                left + permissionStart + right + permissionEnd,
                left + smartTagStart + right + smartTagEnd,
                left + customStart + right + customEnd,
                proofStart + smartTagStart + left + smartTagEnd + proofEnd + right,
                smartTagStart + proofStart + left + proofEnd + smartTagEnd + right,
                smartTagStart + customStart + permissionStart + left + permissionEnd + customEnd + smartTagEnd + right,
                smartTagStart + left + bookmarkStart + proofStart + controlStart + right + controlEnd +
                    proofEnd + bookmarkEnd + smartTagEnd,
                packed
            })
            {
                TestAssert.Equal(placed.Content, Render(equivalent).Content);
                TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != unsupported),
                    "Zero-width boundaries and equivalent run packing preserve both rectangles.");
            }

            var ordinary = Render("");
            var touching = Render(left + OwnerRectangle(24, false, square, width: 420, horizontalOffset: 120));
            TestAssert.Equal(ordinary.Content, touching.Content);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == unsupported),
                "An unusable corridor retains the original unsupported-drawing fallback.");

            var interrupted = Render(left + "<w:r><w:t>Opening text </w:t></w:r>" + right);
            TestAssert.Equal(Render("<w:r><w:t>Opening text </w:t></w:r>").Content, interrupted.Content);
            var wrappedInterruption = Render(left + smartTagStart + "<w:r><w:t>Opening text </w:t></w:r>" + right + smartTagEnd);
            TestAssert.Equal(interrupted.Content, wrappedInterruption.Content);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == unsupported),
                "Text inside the stored wrapper still separates the opening drawings.");

            const string shortText = "<w:r><w:t>Short control</w:t></w:r>";
            var single = Render(left, shortText);
            TestAssert.Contains(leftFill, single.Content);
            string controlWithComment = """
                <w:sdt><w:sdtPr/><w:commentRangeStart w:id="906"/><w:sdtContent>
                """ + left + """
                </w:sdtContent><w:commentRangeEnd w:id="906"/></w:sdt>
                """;
            TestAssert.Equal(single.Content, Render(controlWithComment, shortText).Content);
            TestAssert.Equal(ordinary.Content, Render(controlWithComment + right).Content);
            var unsupportedPeer = Render(left + right.Replace("prst=\"rect\"", "prst=\"ellipse\"", StringComparison.Ordinal), shortText);
            TestAssert.Equal(single.Content, unsupportedPeer.Content);
            var hiddenPeer = Render(left + OwnerRectangle(24, true, square, width: 120, horizontalOffset: 420), shortText);
            TestAssert.Equal(single.Content, hiddenPeer.Content);

            const string tallTail = """
                <w:r><w:t>Small first line</w:t><w:br/><w:t>Small second line</w:t><w:br/></w:r>
                <w:r><w:rPr><w:sz w:val="48"/></w:rPr><w:t>Large tail</w:t></w:r>
                """;
            var withoutTailWrap = Render("", tallTail);
            var rejectedInk = Render(left + right, tallTail);
            TestAssert.Equal(withoutTailWrap.Content, rejectedInk.Content);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == unsupported),
                "A full-width glyph above its allotted slot can intersect the foreground paint.");

            string nextOwner = $"<w:p><w:pPr><w:pageBreakBefore/>{RectangleOwnerSpacing(12)}</w:pPr>{left}{shortText}</w:p>";
            var separateOwners = RenderBody(left + right, tallTail, nextOwner);
            TestAssert.Equal(2, separateOwners.Length);
            TestAssert.True(ReadOrigins(withoutTailWrap).SequenceEqual(ReadOrigins(separateOwners[0])),
                "The first page keeps the fallback glyph geometry when another owner still wraps.");
            TestAssert.DoesNotContain(leftFill, separateOwners[0].Content);
            TestAssert.DoesNotContain(rightFill, separateOwners[0].Content);
            TestAssert.Contains(leftFill, separateOwners[1].Content);

            static IEnumerable<(string Text, double X, double Y, double Size)> ReadOrigins(PdfPage page) =>
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
                    .Select(show => (show.Text, show.X, show.Y, show.Size));

            PdfPage Render(string opening, string? content = null, bool blockControl = false)
                => RenderBody(opening, content ?? $"<w:r><w:t>{text}</w:t></w:r>", blockControl: blockControl).Single();

            PdfPage[] RenderBody(string opening, string content, string after = "", bool blockControl = false)
            {
                diagnostics.Clear();
                string owner = $"<w:p><w:pPr>{RectangleOwnerSpacing(12)}</w:pPr>{opening}{content}</w:p>";
                if (blockControl) owner = StoredRectangleOwner(owner);
                return RenderFrameBody(owner + after, 15840, resolver, mode, geometry, diagnosticSink: diagnostics.Add);
            }
        }
    }

    public static void DocxForegroundBodyRectangleKeepsItsOwnerAndFollowingLine()
    {
        const string fill = "156 708 144 24 re f";
        const string unsupported = "DOCX_UNSUPPORTED_FLOATING_DRAWING";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var ordinary = Render("");
            string anchor = OwnerRectangle(24, false, "<wp:wrapNone/>", verticalOffset: 12, horizontalOffset: 120);
            var placed = Render(anchor);
            string content = placed.Single().Content;
            TestAssert.True(content.IndexOf(fill, StringComparison.Ordinal) > content.LastIndexOf("\nET", StringComparison.Ordinal),
                "The full authored rectangle paints once in the foreground after text.");
            TestAssert.Equal(1, Regex.Matches(content, Regex.Escape(fill)).Count);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != unsupported),
                "A painted foreground rectangle does not report an unsupported drawing.");
            TestAssert.Equal(content, Render(anchor, blockControl: true).Single().Content);
            foreach (string label in new[] { "Earlier line", "Owner label", "Following label" })
                TestAssert.Equal(FindLabel(ordinary, label), FindLabel(placed, label));

            const string proofStart = """<w:proofErr w:type="spellStart"/>""";
            const string proofEnd = """<w:proofErr w:type="spellEnd"/>""";
            TestAssert.Equal(content, Render(proofStart + anchor + proofEnd).Single().Content);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != unsupported),
                "A proofing range preserves the opening rectangle's foreground paint.");

            string joined = anchor.Replace("</w:r>", "<w:t>Owner label</w:t></w:r>", StringComparison.Ordinal);
            TestAssert.Equal(content, Render(proofStart + joined + proofEnd, ownerText: "").Single().Content);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != unsupported),
                "Joining equal-format drawing and text runs preserves their paint.");

            const string precedingText = "<w:r><w:t>Opening text</w:t></w:r>";
            TestAssert.Equal(Render(precedingText).Single().Content, Render(precedingText + anchor).Single().Content);
            TestAssert.Equal(1, diagnostics.Count(diagnostic => diagnostic.Id == unsupported));
            diagnostics.Clear();

            string textBeforeDrawing = anchor.Replace("<w:r>", "<w:r><w:t>Opening text</w:t>", StringComparison.Ordinal);
            TestAssert.Equal(Render(precedingText).Single().Content, Render(textBeforeDrawing).Single().Content);
            TestAssert.Equal(1, diagnostics.Count(diagnostic => diagnostic.Id == unsupported));
            diagnostics.Clear();

            string trailingBreak = anchor.Replace("</w:r>", "<w:br/></w:r>", StringComparison.Ordinal);
            TestAssert.Equal(Render("<w:r><w:br/></w:r>").Single().Content, Render(trailingBreak).Single().Content);
            TestAssert.Equal(1, diagnostics.Count(diagnostic => diagnostic.Id == unsupported));
            diagnostics.Clear();

            var outside = Render(OwnerRectangle(800, false, "<wp:wrapNone/>", verticalOffset: 12, horizontalOffset: 120));
            TestAssert.Equal(ordinary.Single().Content, outside.Single().Content);
            TestAssert.Equal(1, diagnostics.Count(diagnostic => diagnostic.Id == unsupported));

            var fieldControl = Render("", blockControl: true, fieldBeforeOwner: true).Single().Content;
            TestAssert.Equal(fieldControl, Render(anchor, blockControl: true, fieldBeforeOwner: true).Single().Content);

            PdfPage[] Render(string drawing, string ownerText = "<w:r><w:t>Owner label</w:t></w:r>",
                bool blockControl = false, bool fieldBeforeOwner = false)
            {
                string spacing = RectangleOwnerSpacing(12);
                const string fieldStart = """
                    <w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>PAGE</w:instrText></w:r>
                    <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                    """;
                const string fieldEnd = """<w:r><w:fldChar w:fldCharType="end"/></w:r>""";
                string earlier = fieldBeforeOwner
                    ? $"<w:p><w:pPr>{spacing}</w:pPr><w:r><w:t>Earlier line</w:t></w:r>{fieldStart}</w:p>"
                    : Paragraph("Earlier line", spacing);
                string owner = $"<w:p><w:pPr>{spacing}</w:pPr>{drawing}{(fieldBeforeOwner ? fieldEnd : "")}{ownerText}</w:p>";
                if (blockControl) owner = StoredRectangleOwner(owner);
                return RenderFrameBody(earlier + owner + Paragraph("Following label", spacing),
                    15840, resolver, mode, geometry, diagnosticSink: diagnostics.Add);
            }
        }
    }

    public static void DocxUnwrappedBodyRectanglesAlignTheirEffectBounds()
    {
        const string horizontal = """<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>""";
        const string right = """<wp:positionH relativeFrom="margin"><wp:align>right</wp:align></wp:positionH>""";
        string percent = $"""
            <mc:AlternateContent xmlns:mc="{OoxNamespaces.MarkupCompatibilityNamespace}" xmlns:wp14="{OoxNamespaces.Office2010WordDrawingNamespace}">
              <mc:Choice Requires="wp14"><wp:positionH relativeFrom="margin"><wp14:pctPosHOffset>25000</wp14:pctPosHOffset></wp:positionH></mc:Choice>
              <mc:Fallback>{horizontal}</mc:Fallback>
            </mc:AlternateContent>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            string spacing = RectangleOwnerSpacing(12);
            string shape = OwnerRectangle(24, false, "<wp:wrapNone/>")
                .Replace("<wp:wrapNone/>", """<wp:effectExtent l="127000" t="127000" r="127000" b="127000"/><wp:wrapNone/>""",
                    StringComparison.Ordinal);
            string body = $"""
                <w:p><w:pPr>{spacing}</w:pPr>{shape.Replace(horizontal, right, StringComparison.Ordinal)}</w:p>
                <w:p><w:pPr>{spacing}</w:pPr>{shape.Replace(horizontal, percent, StringComparison.Ordinal)}</w:p>
                {Paragraph("Following label", spacing)}
                """;
            var diagnostics = new List<OoxPdfDiagnostic>();
            var pages = RenderFrameBody(body, 15840, resolver, mode, geometry, diagnosticSink: diagnostics.Add);
            var positions = Regex.Matches(pages.Single().Content, @"(?m)^(\d+) [\d.]+ 144 24 re f\r?$")
                .Select(match => match.Groups[1].Value).ToArray();
            TestAssert.True(positions.SequenceEqual(new[] { "422", "181" }),
                "The aligned edge and the percentage position both account for the authored effect extent.");
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "Both placed rectangles have supported anchor positions.");
        }
    }

    public static void DocxUnwrappedBodyRectanglesUseParagraphTopForFacingVerticalAlignment()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            string top = Paint("top", "paragraph");
            TestAssert.Contains("144 24 re f", top);
            TestAssert.Equal(top, Paint("inside", "paragraph"));
            TestAssert.Equal(top, Paint("outside", "paragraph"));
            const string controlStart = "<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>";
            const string controlEnd = "</w:sdtContent></w:sdt>";
            const string metadataStart = """<w:customXml w:element="layout" w:uri="urn:ooxpdf:test">""";
            const string metadataEnd = "</w:customXml>";
            TestAssert.Equal(top, Paint("inside", "paragraph", controlStart, controlEnd));
            TestAssert.Equal(top, Paint("outside", "paragraph", metadataStart, metadataEnd));
            TestAssert.Equal(top, Paint("inside", "paragraph", metadataStart + controlStart, controlEnd + metadataEnd));
            TestAssert.DoesNotContain("144 24 re f", Paint("inside", "margin"));

            string Paint(string alignment, string relativeFrom, string prefix = "", string suffix = "")
            {
                string shape = OwnerRectangle(24, false, "<wp:wrapNone/>")
                    .Replace("""relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset>""",
                        $"""relativeFrom="{relativeFrom}"><wp:align>{alignment}</wp:align>""", StringComparison.Ordinal);
                string body = Paragraph("Before owner", RectangleOwnerSpacing(12)) +
                    $"{prefix}<w:p><w:pPr>{RectangleOwnerSpacing(96)}</w:pPr><w:r><w:t>Owner</w:t></w:r>{shape}</w:p>{suffix}" +
                    Paragraph("After owner", RectangleOwnerSpacing(12));
                return RenderFrameBody(body, 15840, resolver, mode, geometry).Single().Content;
            }
        }
    }

    public static void DocxUnwrappedBodyRectanglesUseFacingPageEdges()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var pages = RenderFrameBody(Page("First owner") + Paragraph("Second sheet", "<w:pageBreakBefore/>") + Page("Second owner"),
                15840, resolver, mode, geometry, diagnosticSink: diagnostics.Add, headerDistance: 654, footerDistance: 824);
            TestAssert.Equal(2, pages.Length);
            TestAssert.Contains("36 751.65 144 24 re f", pages[0].Content);
            TestAssert.Contains("196 20.6 144 24 re f", pages[0].Content);
            TestAssert.Contains("36 20.6 144 24 re f", pages[1].Content);
            TestAssert.Contains("196 751.65 144 24 re f", pages[1].Content);
            TestAssert.Equal(1, FindLabel(pages, "First owner").Page);
            TestAssert.Equal(2, FindLabel(pages, "Second owner").Page);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "Both facing alignments have page-owned paint in each view.");
        }

        static string Page(string label) =>
            $"<w:p><w:r><w:t>{label}</w:t></w:r>{Rectangle("inside", 0)}{Rectangle("outside", 160)}</w:p>";

        static string Rectangle(string alignment, int x) =>
            OwnerRectangle(24, false, "<wp:wrapNone/>", horizontalOffset: x)
                .Replace("""relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset>""",
                    $"""relativeFrom="page"><wp:align>{alignment}</wp:align>""", StringComparison.Ordinal);
    }

    public static void DocxHiddenMarkRectangleKeepsItsFrameWithoutConsumingAFlowLine()
    {
        const string shapePaint = "396 720 100 24 re f";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var ordinary = Paint(carrier: false);
            var (samePage, diagnostics) = Paint();
            TestAssert.Equal(1, samePage.Length);
            TestAssert.Contains(shapePaint, samePage[0].Content);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "The known no-wrap rectangle has obtained its physical paint owner.");
            foreach (string text in new[] { "Earlier line", "Beside first", "Beside last" })
                TestAssert.Equal(FindLabel(ordinary.Pages, text), FindLabel(samePage, text));

            var outgoing = Paint(pageBreak: true);
            TestAssert.Equal(2, outgoing.Pages.Length);
            TestAssert.Contains(shapePaint, outgoing.Pages[0].Content);
            TestAssert.True(!outgoing.Pages[1].Content.Contains(shapePaint, StringComparison.Ordinal),
                "The outgoing drawing does not follow the explicit page break.");
            TestAssert.Equal(2, FindLabel(outgoing.Pages, "Beside first").Page);
            TestAssert.Equal(FindLabel(Paint(carrier: false, pageBreak: true).Pages, "Beside first"),
                FindLabel(outgoing.Pages, "Beside first"));

            const string freshPaint = "396 732 100 24 re f";
            var moved = Paint(keep: true, prefixHeight: 708, rightIndent: 0);
            var unadornedMove = Paint(carrier: false, keep: true, prefixHeight: 708, rightIndent: 0);
            TestAssert.Equal(2, moved.Pages.Length);
            TestAssert.True(!moved.Pages[0].Content.Contains("100 24 re f", StringComparison.Ordinal),
                "The hidden mark has no rectangle on the page the kept text leaves.");
            TestAssert.Contains(freshPaint, moved.Pages[1].Content);
            TestAssert.True(moved.Diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "The rectangle has the kept paragraph's committed fresh-page owner.");
            foreach (string text in new[] { "Earlier line", "Beside first", "Beside last" })
                TestAssert.Equal(FindLabel(unadornedMove.Pages, text), FindLabel(moved.Pages, text));

            var visibleMark = Paint(hiddenMark: false);
            var hiddenRun = Paint(hiddenRun: true);
            TestAssert.True(!visibleMark.Pages[0].Content.Contains(shapePaint, StringComparison.Ordinal) &&
                !hiddenRun.Pages[0].Content.Contains(shapePaint, StringComparison.Ordinal),
                "A visible mark or hidden drawing run cannot enter the hidden-mark rectangle path.");
            TestAssert.True(Math.Abs(FindLabel(samePage, "Beside first").Y -
                FindLabel(visibleMark.Pages, "Beside first").Y - 12d) < .001d,
                "The ordinary carrier still consumes its paragraph slot.");
            TestAssert.Equal(FindLabel(visibleMark.Pages, "Beside first"), FindLabel(hiddenRun.Pages, "Beside first"));

            foreach (var (keep, prefixHeight, rightIndent, markHeight, wideFollower) in new[]
                { (true, 12, 240, 0, false), (true, 696, 0, 12, false), (true, 708, 0, 12, true),
                    (false, 700, 240, 12, false), (false, 12, 0, 12, false) })
            {
                var rejected = Paint(keep: keep, prefixHeight: prefixHeight, rightIndent: rightIndent, markHeight: markHeight,
                    wideFollower: wideFollower);
                var retained = Paint(keep: keep, prefixHeight: prefixHeight, rightIndent: rightIndent,
                    hiddenMark: false, markHeight: markHeight, wideFollower: wideFollower);
                TestAssert.Equal(retained.Pages.Length, rejected.Pages.Length);
                foreach (string text in new[] { "Earlier line", "Beside first", "Beside last" })
                    TestAssert.Equal(FindLabel(retained.Pages, text), FindLabel(rejected.Pages, text));
                TestAssert.True(rejected.Pages.All(page => !page.Content.Contains("100 24 re f", StringComparison.Ordinal)) &&
                    rejected.Diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                    "A kept successor that fits, physical overflow or text in the paint frame retains the ordinary fallback.");
            }

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Paint(bool carrier = true, bool hiddenMark = true,
                bool hiddenRun = false, bool pageBreak = false, bool keep = false, int prefixHeight = 12, int rightIndent = 240,
                int markHeight = 12, bool wideFollower = false)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                string anchor = OwnerRectangle(24, hiddenRun, "<wp:wrapNone/>", width: 100).Replace(
                    """relativeFrom="margin"><wp:posOffset>0""",
                    """relativeFrom="margin"><wp:posOffset>4572000""", StringComparison.Ordinal);
                string hiddenProperties = hiddenMark ? "<w:rPr><w:vanish/></w:rPr>" : string.Empty;
                string owner = carrier
                    ? $"<w:p><w:pPr>{RectangleOwnerSpacing(markHeight)}{hiddenProperties}</w:pPr>{anchor}</w:p>" : string.Empty;
                string following = $"""
                    <w:p><w:pPr>{(pageBreak ? "<w:pageBreakBefore/>" : string.Empty)}{(keep ? "<w:keepLines/>" : string.Empty)}
                      {RectangleOwnerSpacing(12)}<w:ind w:right="{rightIndent * 20}"/></w:pPr>
                      <w:r><w:t>Beside first{(wideFollower ? new string('M', 42) : string.Empty)}</w:t><w:br/><w:t>Beside last</w:t></w:r>
                    </w:p>
                    """;
                return (RenderFrameBody(Paragraph("Earlier line", RectangleOwnerSpacing(prefixHeight)) + owner + following,
                    15840, resolver, mode, geometry, diagnosticSink: diagnostics.Add), diagnostics);
            }
        }
    }

    public static void DocxTerminalColumnRectangleAndTextFitTheSameSheet()
    {
        const string unsupported = "DOCX_UNSUPPORTED_FLOATING_DRAWING";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var fitting = Render(6000, 140, mode, geometry);
            var page = fitting.Pages.Single();
            TestAssert.Contains("176 228 100 24 re f", page.Content);
            TestAssert.True(fitting.Diagnostics.All(item => item.Id != unsupported),
                "The measured column rectangle has committed foreground paint.");
            var outgoing = FindLabel(fitting.Pages, "Previous title");
            var owner = FindLabel(fitting.Pages, "Centered owner");
            var caption = FindLabel(fitting.Pages, "Centered caption");
            var tail = FindLabel(fitting.Pages, "Left column tail");
            TestAssert.Equal((1, 36d), (outgoing.Page, outgoing.X));
            TestAssert.True(owner.Page == 1 && owner.X > 36d && owner.X < 288d &&
                caption.Page == 1 && caption.X > 36d && caption.X < 288d,
                "The owner and caption stay centered in the live left column.");
            TestAssert.Equal((1, 36d), (tail.Page, tail.X));
            TestAssert.Equal(36d, Math.Round(outgoing.Y - owner.Y, 3));
            TestAssert.Equal(12d, Math.Round(owner.Y - caption.Y, 3));
            TestAssert.Equal(12d, Math.Round(caption.Y - tail.Y, 3));

            foreach (var (height, offset) in new[] { (2400, 140), (6000, 153) })
            {
                var rejected = Render(height, offset, mode, geometry);
                var ordinary = Render(height, null, mode, geometry);
                TestAssert.Equal(2, rejected.Pages.Length);
                TestAssert.Equal(2, FindLabel(rejected.Pages, "Left column tail").Page);
                TestAssert.True(ordinary.Pages.Select(page => page.Content).SequenceEqual(rejected.Pages.Select(page => page.Content)),
                    "A shape crossing its column edge or a terminal band that cannot fit keeps the complete fallback.");
                TestAssert.True(rejected.Diagnostics.Any(item => item.Id == unsupported),
                    "A rejected foreground rectangle still reports its fallback.");
            }
        }

        (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(int height, int? offset,
            OoxPdfDocxMarkupMode mode, OoxPdfDocxMarkupGeometryMode geometry)
        {
            string spacing = RectangleOwnerSpacing(12);
            string section = $"""
                <w:sectPr><w:pgSz w:w="12240" w:h="{height}"/>
                  <w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/></w:sectPr>
                """;
            string rectangle = offset is int x ? OwnerRectangle(24, false, width: 100,
                horizontalReference: "column", horizontalOffset: x) : string.Empty;
            string centered = spacing + """<w:jc w:val="center"/>""";
            string body = Paragraph("Previous title", spacing + section) +
                $"<w:p><w:pPr>{centered}</w:pPr>{rectangle}<w:r><w:t>Centered owner</w:t></w:r></w:p>" +
                Paragraph("Centered caption", centered) + Paragraph("Left column tail", spacing);
            var diagnostics = new List<OoxPdfDiagnostic>();
            return (RenderFrameBody(body, height, resolver, mode, geometry, columns: 2, diagnosticSink: diagnostics.Add,
                continuousFinalSection: true), diagnostics);
        }
    }

    public static void DocxHiddenMarkRectangleStaysInOutgoingContinuousColumn()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var admitted = Render(offset: 90);
            TestAssert.Equal(2, admitted.Pages.Length);
            const string rectangle = "126 696 100 24 re f";
            TestAssert.Contains(rectangle, admitted.Pages[0].Content);
            TestAssert.DoesNotContain("100 24 re f", admitted.Pages[1].Content);
            TestAssert.True(admitted.Diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "The full stored rectangle has its left-column source owner.");

            var left = FindLabel(admitted.Pages, "Left top");
            var right = FindLabel(admitted.Pages, "Right top");
            TestAssert.Equal((1, 36d), (left.Page, left.X));
            TestAssert.Equal((1, 315d, left.Y), right);
            TestAssert.Equal((1, 315d, right.Y - 12d), FindLabel(admitted.Pages, "Right next"));
            TestAssert.Equal(2, FindLabel(admitted.Pages, "Following page").Page);

            foreach (var (offset, height) in new[] { (200, 24), (90, 700) })
            {
                var rejected = Render(offset, height);
                TestAssert.Equal(3, rejected.Pages.Length);
                TestAssert.Equal(2, FindLabel(rejected.Pages, "Left top").Page);
                TestAssert.Equal(2, FindLabel(rejected.Pages, "Right top").Page);
                TestAssert.Equal(3, FindLabel(rejected.Pages, "Following page").Page);
                TestAssert.True(rejected.Pages.All(page => !page.Content.Contains($"100 {height} re f", StringComparison.Ordinal)) &&
                    rejected.Diagnostics.Any(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                    "A rectangle crossing its own column or body edge retains the existing fallback.");
            }

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(int offset, int height = 24)
            {
                string spacing = RectangleOwnerSpacing(12);
                string earlier = Paragraph("Earlier line", spacing + Section(continuous: false));
                string anchor = OwnerRectangle(height, false, "<wp:wrapNone/>", width: 100, horizontalReference: "column")
                    .Replace("""relativeFrom="column"><wp:posOffset>0""",
                        $"""relativeFrom="column"><wp:posOffset>{offset * 12700}""", StringComparison.Ordinal);
                string carrier = $"<w:p><w:pPr>{spacing}<w:rPr><w:vanish/></w:rPr></w:pPr>{anchor}</w:p>";
                string right = $"""
                    <w:p><w:pPr>{spacing}</w:pPr><w:r><w:br w:type="column"/></w:r><w:r><w:t>Right top</w:t></w:r></w:p>
                    """;
                string body = earlier + Paragraph("Left top", spacing) + Paragraph("Left next", spacing) + carrier + right +
                    Paragraph("Right next", spacing + Section(continuous: true)) + Paragraph("Following page", spacing);
                var diagnostics = new List<OoxPdfDiagnostic>();
                return (RenderFrameBody(body, 15840, resolver, mode, geometry, diagnosticSink: diagnostics.Add), diagnostics);
            }
        }

        static string Section(bool continuous) => $"""
            <w:sectPr><w:type w:val="{(continuous ? "continuous" : "nextPage")}"/>
              <w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"/>
              {(continuous ? """<w:cols w:num="2" w:space="360"/>""" : string.Empty)}
            </w:sectPr>
            """;
    }

    public static void DocxHiddenCellRectanglesFollowTheirVisibleLinesAcrossRowFragments()
    {
        const string fillSuffix = " 100 24 re f";
        var resolver = new PortableRenderingTests.PinnedResolver();
        string shape = OwnerRectangle(24, false, "<wp:wrapNone/>", width: 100, horizontalReference: "column")
            .Replace("<wp:anchor ", "<wp:anchor layoutInCell=\"1\" ", StringComparison.Ordinal)
            .Replace("""relativeFrom="column"><wp:posOffset>0""",
                """relativeFrom="column"><wp:posOffset>3048000""", StringComparison.Ordinal);
        foreach (var (mode, geometry) in Views())
        {
            var (hidden, diagnostics) = Render("<w:vanish/>");
            var (ordinary, _) = Render(null);
            var (visible, rejected) = Render("""<w:vanish w:val="0"/>""");
            TestAssert.Equal(2, hidden.Length);
            TestAssert.Equal(2, ordinary.Length);
            TestAssert.True(diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "Both admitted cell owners paint their rectangles.");
            TestAssert.True(rejected.Any(d => d.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "An explicit visible paragraph mark keeps the ordinary fallback.");

            var fills = DocxNoteClippingTests.ReadPhysicalPaintFrames(hidden[0], includeVisibleFills: true)
                .Where(frame => frame.Block.EndsWith(fillSuffix, StringComparison.Ordinal)).ToArray();
            TestAssert.True(fills.Length == 2 && fills[0].Block == "276 372 100 24 re f" &&
                fills[1].Block == "276 24 100 24 re f" && fills[1].Clip.Y <= 24d,
                "The second no-wrap rectangle paints below its own row fragment, on the same sheet.");
            TestAssert.True(!hidden[1].Content.Contains(fillSuffix, StringComparison.Ordinal) &&
                visible.All(page => !page.Content.Contains(fillSuffix, StringComparison.Ordinal)),
                "Neither the continuation fragment nor the unqualified visible-mark case repeats the rectangle.");

            PortableRenderingTests.ReadPaintedSourceLabels(hidden[0], Enumerable.Range(1, 59).Select(Label).ToArray());
            PortableRenderingTests.ReadPaintedSourceLabels(hidden[1], Enumerable.Range(60, 5).Select(Label).ToArray());
            foreach (string text in new[] { Label(29), Label(30), Label(59), Label(60), "After row" })
                TestAssert.Equal(FindLabel(ordinary, text), FindLabel(hidden, text));
            TestAssert.Equal(2, FindLabel(visible, Label(59)).Page);
            TestAssert.True(Math.Abs(FindLabel(hidden, Label(30)).Y - FindLabel(visible, Label(30)).Y - 12d) < .001d &&
                FindLabel(hidden, "After row").Y > FindLabel(visible, "After row").Y,
                "The explicitly visible mark still consumes its line and lowers following flow.");

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(string? mark)
            {
                string carrier = mark is null ? string.Empty
                    : $"<w:p><w:pPr>{RectangleOwnerSpacing(12)}<w:rPr>{mark}</w:rPr></w:pPr>{shape}</w:p>";
                string contents = string.Concat(Enumerable.Range(1, 64).Select(n =>
                    (n is 30 or 59 ? carrier : string.Empty) + Paragraph(Label(n), RectangleOwnerSpacing(12))));
                string table = $"""
                    <w:tbl><w:tblPr><w:tblW w:w="10000" w:type="dxa"/><w:tblLayout w:type="fixed"/>
                      <w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
                    </w:tblPr><w:tblGrid><w:gridCol w:w="10000"/></w:tblGrid>
                    <w:tr><w:tc><w:tcPr><w:tcW w:w="10000" w:type="dxa"/></w:tcPr>{contents}</w:tc></w:tr></w:tbl>
                    """;
                var diagnostics = new List<OoxPdfDiagnostic>();
                var pages = RenderFrameBody(Paragraph("Before row", RectangleOwnerSpacing(12)) + table +
                    Paragraph("After row", RectangleOwnerSpacing(12)), 15840, resolver, mode, geometry, diagnosticSink: diagnostics.Add);
                return (pages, diagnostics);
            }
        }

        static string Label(int number) => $"Line {number:00}";
    }

    public static void DocxDirectCellBackgroundRectanglePaintsBehindItsRow()
    {
        const string unsupported = "DOCX_UNSUPPORTED_FLOATING_DRAWING";
        const string fillPattern = @"(?m)^36 [\d.]+ 612 12 re f\b";
        string shape = OwnerRectangle(12, false, "<wp:wrapNone/>", width: 612, horizontalReference: "page")
            .Replace("behindDoc=\"0\"", "behindDoc=\"1\" layoutInCell=\"1\"", StringComparison.Ordinal);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var (baseline, _) = Render("");
            var (background, warnings) = Render(shape);
            var fill = Regex.Match(background.Single().Content, fillPattern);
            TestAssert.True(fill.Success, "The rectangle starts at its measured cell and retains its full page-wide extent.");
            TestAssert.True(fill.Index < background.Single().Content.IndexOf("\nBT", StringComparison.Ordinal),
                "The rectangle paints before the row's foreground text.");
            TestAssert.True(warnings.All(warning => warning.Id != unsupported), "The paintable background is supported.");
            foreach (string label in new[] { "Caption", "Band owner", "Adjacent cell", "Following body" })
                TestAssert.Equal(FindLabel(baseline, label), FindLabel(background, label));

            var (outsideCell, fallback) = Render(shape.Replace("layoutInCell=\"1\"", "layoutInCell=\"0\"", StringComparison.Ordinal));
            TestAssert.Equal(baseline.Single().Content, outsideCell.Single().Content);
            TestAssert.True(fallback.Any(warning => warning.Id == unsupported), "Other reference frames retain fallback.");

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(string drawing)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                string table = $"""
                    <w:tbl><w:tblPr><w:tblW w:w="6400" w:type="dxa"/><w:tblLayout w:type="fixed"/>
                      <w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
                      </w:tblPr><w:tblGrid><w:gridCol w:w="3200"/><w:gridCol w:w="3200"/></w:tblGrid>
                      <w:tr><w:tc><w:p><w:pPr>{RectangleOwnerSpacing(12)}</w:pPr>
                        {drawing}<w:r><w:t>Band owner</w:t></w:r>
                      </w:p></w:tc><w:tc>{Paragraph("Adjacent cell", RectangleOwnerSpacing(12))}</w:tc></w:tr>
                    </w:tbl>
                    """;
                return (RenderFrameBody(Paragraph("Caption", RectangleOwnerSpacing(12)) + table +
                    Paragraph("Following body", RectangleOwnerSpacing(12)), 15840, resolver, mode, geometry,
                    diagnosticSink: diagnostics.Add), diagnostics);
            }
        }
    }

    public static void DocxSideBodyRectangleMovesItsOwnerAndPreservesFollowingWrap()
    {
        const string square = """<wp:wrapSquare wrapText="bothSides"/>""";
        const string tight = """
            <wp:wrapTight wrapText="bothSides"><wp:wrapPolygon edited="0">
              <wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/>
              <wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/>
            </wp:wrapPolygon></wp:wrapTight>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var fitting = Render(prefixHeight: 12, OwnerRectangle(30, false, square));
            AssertSide(fitting, expectedPage: 1, height: 30, expectedTop: 744);

            var ordinary = Render(prefixHeight: 696, "");
            var moved = Render(prefixHeight: 696, OwnerRectangle(30, false, square));
            AssertSide(moved, expectedPage: 2, height: 30, expectedTop: 756);
            TestAssert.Equal(FindLabel(ordinary, "Prior label"), FindLabel(moved, "Prior label"));

            var tightMoved = Render(prefixHeight: 696, OwnerRectangle(30, false, tight));
            AssertSide(tightMoved, expectedPage: 2, height: 30, expectedTop: 756);
            TestAssert.Equal(moved[1].Content, tightMoved[1].Content);

            var tall = Render(prefixHeight: 24, OwnerRectangle(708, false, square));
            AssertSide(tall, expectedPage: 2, height: 708, expectedTop: 756);

            var wrongContour = Render(prefixHeight: 696,
                OwnerRectangle(30, false, tight.Replace("x=\"21600\" y=\"21600\"", "x=\"10800\" y=\"21600\"", StringComparison.Ordinal)));
            TestAssert.Equal(ordinary.Single().Content, wrongContour.Single().Content);
            var noSlot = Render(prefixHeight: 696, OwnerRectangle(30, false, square, width: 530));
            TestAssert.Equal(ordinary.Single().Content, noSlot.Single().Content);

            PdfPage[] Render(int prefixHeight, string anchor)
            {
                string owner = $"<w:p><w:pPr>{RectangleOwnerSpacing(12)}</w:pPr>{anchor}<w:r><w:t>Owner label</w:t></w:r></w:p>";
                return RenderFrameBody(Paragraph("Prior label", RectangleOwnerSpacing(prefixHeight)) +
                    owner + Paragraph("Following label", RectangleOwnerSpacing(12)), 15840, resolver, mode, geometry);
            }
        }

        static void AssertSide(PdfPage[] pages, int expectedPage, int height, int expectedTop)
        {
            TestAssert.Equal(expectedPage, pages.Length);
            TestAssert.Contains($"36 {expectedTop - height} 144 {height} re f", pages[expectedPage - 1].Content);
            var owner = FindLabel(pages, "Owner label");
            var following = FindLabel(pages, "Following label");
            TestAssert.Equal(expectedPage, owner.Page);
            TestAssert.Equal(expectedPage, following.Page);
            TestAssert.True(Math.Abs(owner.X - 180) < .001 && Math.Abs(following.X - 180) < .001 &&
                Math.Abs(owner.Y - following.Y - 12) < .001 && owner.Y < expectedTop && following.Y > expectedTop - height,
                "The owner and the following line keep their ordinary advance beside the admitted rectangle.");
        }
    }

    public static void DocxSquareRectangleBelowItsOwnerWrapsOnlyFollowingLines()
    {
        const string square = """<wp:wrapSquare wrapText="bothSides"/>""";
        const string followingPaint = "36 732 144 12 re f";
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var baseline = Render(null);
            var wrapped = Render(12);
            TestAssert.Equal(2, wrapped.Length);
            TestAssert.Equal(baseline[0].Content, wrapped[0].Content);
            TestAssert.Contains(followingPaint, wrapped[1].Content);
            TestAssert.Equal(FindLabel(baseline, "Owner label"), FindLabel(wrapped, "Owner label"));
            TestAssert.Equal(FindLabel(baseline, "Below label"), FindLabel(wrapped, "Below label"));
            var side = FindLabel(wrapped, "Side label");
            TestAssert.Equal(2, side.Page);
            TestAssert.True(Math.Abs(side.X - 180d) < .001d &&
                side.Y == FindLabel(baseline, "Side label").Y, "The following line moves beside the rectangle on its original baseline.");
            foreach (int rejectedOffset in new[] { 8, 720 })
                TestAssert.True(baseline.Select(page => page.Content).SequenceEqual(Render(rejectedOffset).Select(page => page.Content)),
                    "An overlapping or out-of-frame rectangle leaves the independent wrap and surrounding text intact.");

            PdfPage[] Render(int? offset)
            {
                string text = RectangleOwnerSpacing(12);
                string firstAnchor = OwnerRectangle(12, false, square);
                string laterAnchor = offset is { } value ? OwnerRectangle(12, false, square, verticalOffset: value) : "";
                string first = $"<w:p><w:pPr>{text}</w:pPr>{firstAnchor}<w:r><w:t>Prior label</w:t></w:r></w:p>";
                string later = $"<w:p><w:pPr><w:pageBreakBefore/>{text}</w:pPr>{laterAnchor}<w:r><w:t>Owner label</w:t></w:r></w:p>";
                return RenderFrameBody(first + later + Paragraph("Side label", text) + Paragraph("Below label", text),
                    15840, fonts, mode, geometry);
            }
        }
    }

    private static string RectangleOwnerSpacing(int height) =>
        $"""<w:spacing w:before="0" w:after="0" w:line="{height * 20}" w:lineRule="exact"/>""";

    private static string StoredRectangleOwner(string paragraph) =>
        $"<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>{paragraph}</w:sdtContent></w:sdt>";

    private static string OwnerRectangle(int height, bool hidden, string wrap = "<wp:wrapTopAndBottom/>", int width = 144,
        string horizontalReference = "margin", int verticalOffset = 0, int horizontalOffset = 0) => $"""
        <w:r>{(hidden ? "<w:rPr><w:vanish/></w:rPr>" : string.Empty)}<w:drawing xmlns:wp="{OoxNamespaces.WordprocessingDrawingNamespace}"
                        xmlns:a="{OoxNamespaces.DrawingNamespace}" xmlns:wps="{OoxNamespaces.WordprocessingShapeNamespace}">
          <wp:anchor behindDoc="0" simplePos="0">
            <wp:positionH relativeFrom="{horizontalReference}"><wp:posOffset>{horizontalOffset * 12700}</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="paragraph"><wp:posOffset>{verticalOffset * 12700}</wp:posOffset></wp:positionV>
            <wp:extent cx="{width * 12700}" cy="{height * 12700}"/>{wrap}
            <a:graphic><a:graphicData uri="{OoxNamespaces.WordprocessingShapeNamespace}">
              <wps:wsp><wps:spPr><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="12BFD8"/></a:solidFill>
                <a:ln><a:noFill/></a:ln></wps:spPr><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp>
            </a:graphicData></a:graphic>
          </wp:anchor>
        </w:drawing></w:r>
        """;

    public static void DocxDirectInlineRectanglesKeepTheirSignedExactBodyFrames()
    {
        const string styles = """
            <w:style w:type="character" w:styleId="RaisedBase">
              <w:rPr><w:position w:val="+10"/></w:rPr>
            </w:style>
            <w:style w:type="character" w:styleId="Raised"><w:basedOn w:val="RaisedBase"/></w:style>
            <w:style w:type="character" w:styleId="Lowered">
              <w:rPr><w:position w:val="-30"/></w:rPr>
            </w:style>
            """;
        const string raisedStyle = """<w:rStyle w:val="Raised"/>""";
        const string loweredStyle = """<w:rStyle w:val="Lowered"/>""";
        const string neutral = """<w:position w:val="0"/>""";
        const string fillPattern = @"(?m)^([\d.]+) ([\d.]+) 24 24 re f\r?$";
        const string activeEffects = """<a:effectLst><a:glow rad="12700"><a:srgbClr val="0000FF"/></a:glow></a:effectLst>""";
        const string effectWarning = "DOCX_UNSUPPORTED_INLINE_RECTANGLE_EFFECT";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var pages = Render(Shape(10) + Text("Between") + Shape(-30));
            var page = pages.Single();
            var baseline = FindLabel(pages, "BeforeBoth");
            var between = FindLabel(pages, "Between");
            var after = FindLabel(pages, "AfterBoth");
            TestAssert.Equal(baseline.Y, between.Y);
            TestAssert.Equal(baseline.Y, after.Y);
            TestAssert.Equal(0, page.Images.Count);
            var fills = Regex.Matches(page.Content, fillPattern);
            TestAssert.Equal(2, fills.Count);
            TestAssert.DoesNotContain("24 24 re W n", page.Content);
            TestAssert.True(fills[0].Index > page.Content.LastIndexOf("\nET", StringComparison.Ordinal),
                "Both foreground vectors paint after the following line's text.");
            double Read(int i, int group) => double.Parse(fills[i].Groups[group].Value, CultureInfo.InvariantCulture);
            var raised = (X: Read(0, 1), Y: Read(0, 2));
            var lowered = (X: Read(1, 1), Y: Read(1, 2));
            TestAssert.True(Math.Abs(raised.Y - baseline.Y - 5d) < .001d &&
                Math.Abs(lowered.Y - baseline.Y + 15d) < .001d &&
                Math.Abs(raised.X + 24d - between.X) < .001d && Math.Abs(lowered.X + 24d - after.X) < .001d,
                "The full authored vectors consume their inline widths and retain signed external paint.");

            string secondRectangle = Text("Between") + Shape(-30);
            var explicitVisible = Render(Shape(10, hidden: " false ") + secondRectangle);
            TestAssert.Equal(page.Content, explicitVisible.Single().Content);
            TestAssert.Equal(page.Content, Render(Shape(10) + secondRectangle, stored: true).Single().Content);

            var withoutFirst = Render(secondRectangle);
            var hiddenFirst = Render(Shape(10, hidden: "true") + secondRectangle);
            var remainingFill = Regex.Matches(hiddenFirst.Single().Content, fillPattern).Single();
            TestAssert.Equal(Regex.Matches(withoutFirst.Single().Content, fillPattern).Single().Value,
                remainingFill.Value);
            foreach (string label in new[] { "AfterBoth", "Following" })
                TestAssert.Equal(FindLabel(withoutFirst, label), FindLabel(hiddenFirst, label));

            var diagnostics = new List<OoxPdfDiagnostic>();
            TestAssert.Equal(page.Content, Render(Shape(10, effects: "<a:effectLst/>") + secondRectangle,
                diagnosticSink: diagnostics.Add).Single().Content);
            TestAssert.Equal(0, diagnostics.Count(diagnostic => diagnostic.Id == effectWarning));
            foreach (string effects in new[]
            {
                activeEffects,
                """<a:effectLst unknown="0"/>""",
                "<a:effectLst/><a:effectLst/>"
            })
            {
                diagnostics.Clear();
                var fallback = Render(Shape(10, effects: effects) + secondRectangle, diagnosticSink: diagnostics.Add);
                TestAssert.Equal(remainingFill.Value, Regex.Matches(fallback.Single().Content, fillPattern).Single().Value);
                foreach (string label in new[] { "AfterBoth", "Following" })
                    TestAssert.Equal(FindLabel(withoutFirst, label), FindLabel(fallback, label));
                var warnings = diagnostics.Where(diagnostic => diagnostic.Id == effectWarning).ToArray();
                TestAssert.Equal(effects == activeEffects ? 1 : 0, warnings.Length);
                if (effects == activeEffects)
                {
                    TestAssert.Equal("/word/document.xml", warnings[0].PartName);
                    TestAssert.Equal("Ignored", warnings[0].Fallback);
                    TestAssert.Equal(OoxPdfSeverity.Warning, warnings[0].Severity);
                    diagnostics.Clear();
                    var storedFallback = Render(Shape(10, effects: effects) + secondRectangle,
                        diagnosticSink: diagnostics.Add, stored: true);
                    TestAssert.Equal(fallback.Single().Content, storedFallback.Single().Content);
                    TestAssert.Equal(warnings[0], diagnostics.Single(diagnostic => diagnostic.Id == effectWarning));
                }
            }
            CheckQuietFallback(Shape(10, hidden: "true", effects: activeEffects));
            CheckQuietFallback(Shape(10, format: "<w:vanish/>", effects: activeEffects));
            CheckQuietFallback(Shape(10, rotation: "5400000", effects: activeEffects));
            if (mode == OoxPdfDocxMarkupMode.Final)
                CheckQuietFallback($"""<w:del w:id="1" w:author="Editor">{Shape(10, effects: activeEffects)}</w:del>""");

            var inherited = Render(Shape(10, format: raisedStyle) + Text("Between") + Shape(-30, format: loweredStyle));
            TestAssert.Equal(page.Content, inherited.Single().Content);
            var zero = Render(Shape(10, format: neutral) + Text("Between") + Shape(-30, format: neutral));
            var overridden = Render(Shape(10, format: raisedStyle + neutral) + Text("Between") +
                Shape(-30, format: loweredStyle + neutral));
            TestAssert.Equal(zero.Single().Content, overridden.Single().Content);

            const string bookmark = """
                <w:bookmarkStart w:id="1" w:name="StoredRectangle"/><w:bookmarkEnd w:id="1"/>
                """;
            string simple = $"""
                <w:fldSimple w:instr="REF StoredRectangle" w:fldLock="true">{Shape(10)}</w:fldSimple>
                """;
            string complex = $"""
                <w:r><w:fldChar w:fldCharType="begin" w:fldLock="true"/></w:r>
                <w:r><w:instrText> REF StoredRectangle </w:instrText></w:r>
                <w:r><w:fldChar w:fldCharType="separate"/></w:r>
                {Shape(10)}
                <w:r><w:fldChar w:fldCharType="end"/></w:r>
                """;
            foreach (string result in new[] { Shape(10), complex, simple })
                TestAssert.Equal(page.Content, Render(bookmark + result + Text("Between") + Shape(-30)).Single().Content);

            string rectangles = Shape(10) + Text("Between") + Shape(-30);
            foreach (string bidiOff in new[] { """<w:bidi w:val="0"/>""", """<w:bidi w:val="false"/>""" })
                TestAssert.Equal(page.Content, Render(rectangles, bidiOff).Single().Content);
            foreach (string bidiFallback in new[] { "<w:bidi/>", """<w:bidi w:val="unknown"/>""" })
                TestAssert.DoesNotContain("24 24 re f", Render(rectangles, bidiFallback).Single().Content);

            var rejected = Render(Shape(10, "5400000") + Text("Between") + Shape(-30, "5400000"));
            TestAssert.DoesNotContain("24 24 re f", rejected.Single().Content);
            TestAssert.Equal(FindLabel(rejected, "Following"), FindLabel(pages, "Following"));

            void CheckQuietFallback(string inline)
            {
                diagnostics.Clear();
                var fallback = Render(inline + secondRectangle, diagnosticSink: diagnostics.Add);
                TestAssert.Equal(0, diagnostics.Count(diagnostic => diagnostic.Id == effectWarning));
                TestAssert.Equal(remainingFill.Value, Regex.Matches(fallback.Single().Content, fillPattern).Single().Value);
                TestAssert.Equal(FindLabel(withoutFirst, "Following"), FindLabel(fallback, "Following"));
            }

            PdfPage[] Render(string inline, string direction = "", Action<OoxPdfDiagnostic>? diagnosticSink = null,
                bool stored = false)
            {
                string paragraph = $"<w:p><w:pPr>{direction}{RectangleOwnerSpacing(24)}</w:pPr>" +
                    Text("BeforeBoth") + inline + Text("AfterBoth") + "</w:p>";
                if (stored) paragraph = $"<w:sdt><w:sdtPr/><w:sdtContent>{paragraph}</w:sdtContent></w:sdt>";
                return RenderFrameBody(paragraph + Paragraph("Following", RectangleOwnerSpacing(12)), 15840,
                    resolver, mode, geometry, diagnosticSink: diagnosticSink, runStyles: styles);
            }
        }

        static string Text(string value) => $"<w:r><w:t>{value}</w:t></w:r>";

        static string Shape(int halfPoints, string rotation = "0", string? format = null, string? hidden = null,
            string effects = "")
        {
            format ??= $"""<w:position w:val="{halfPoints}"/>""";
            string hiddenAttribute = hidden is null ? "" : $" hidden=\"{hidden}\"";
            return $"""
                <w:r><w:rPr>{format}</w:rPr>
                  <w:drawing xmlns:wp="{OoxNamespaces.WordprocessingDrawingNamespace}" xmlns:a="{OoxNamespaces.DrawingNamespace}"
                             xmlns:wps="{OoxNamespaces.WordprocessingShapeNamespace}">
                    <wp:inline><wp:extent cx="304800" cy="304800"/><wp:docPr id="{(halfPoints > 0 ? 1 : 2)}" name="Box"{hiddenAttribute}/>
                      <a:graphic><a:graphicData uri="{OoxNamespaces.WordprocessingShapeNamespace}">
                        <wps:wsp><wps:cNvSpPr/><wps:spPr>
                          <a:xfrm rot="{rotation}"><a:off x="0" y="0"/><a:ext cx="304800" cy="304800"/></a:xfrm>
                          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                          <a:solidFill><a:srgbClr val="12BFD8"/></a:solidFill><a:ln><a:noFill/></a:ln>{effects}
                        </wps:spPr><wps:bodyPr><a:noAutofit/></wps:bodyPr></wps:wsp>
                      </a:graphicData></a:graphic></wp:inline>
                  </w:drawing></w:r>
                """;
        }
    }

    public static void DocxOpeningHangingTextboxKeepsItsUnwrappedAnchorAndClearsBodyInk()
    {
        const string ownerLabel = "Opening owner";
        const string firstFollower = "First follower";
        const string secondFollower = "Second follower";
        const string fixedCaption = "Fixed box";
        const string hangingCaption = "Hanging box";
        string spacing = RectangleOwnerSpacing(13);
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            foreach (var (offset, visibleOwner) in new[] { (30, true), (50, true), (30, false) })
            {
                string owner = $"<w:p><w:pPr>{spacing}</w:pPr>" + WrapTextBox(fixedCaption, spacing, 1, 451, "page", 0, "D9E2F3") +
                    WrapTextBox(hangingCaption, spacing, 2, 300, "paragraph", offset, "E2EFD9") +
                    (visibleOwner ? $"<w:r><w:t>{ownerLabel}</w:t></w:r>" : "") + "</w:p>";
                PdfPage page = RenderFrameBody(owner + Paragraph(firstFollower, spacing) + Paragraph(secondFollower, spacing),
                    15840, fonts, mode, geometry, width: 11900, margin: 1440).Single();

                double fixedBottom = TextBoxFillBottom(page, 72, 451, 100);
                double hangingBottom = TextBoxFillBottom(page, 72, 300, 100);
                TestAssert.Equal(page.Height - 100d, fixedBottom);
                TestAssert.Equal(page.Height - 72d - offset - 100d, hangingBottom);
                AssertLabelInsideBox(page, fixedCaption, fixedBottom);
                AssertLabelInsideBox(page, hangingCaption, hangingBottom);

                var first = PortableRenderingTests.ReadPaintedSourceLabel(page, firstFollower);
                var second = PortableRenderingTests.ReadPaintedSourceLabel(page, secondFollower);
                TestAssert.True(first.Concat(second).All(glyph => glyph.Ink.Y + glyph.Ink.Height < hangingBottom),
                    "Both following lines have ink below the opaque hanging box.");
                TestAssert.Equal(13d, Math.Round(first[0].Origin.Y - second[0].Origin.Y, 3));

                if (visibleOwner)
                {
                    var opening = PortableRenderingTests.ReadPaintedSourceLabel(page, ownerLabel);
                    if (offset == 50)
                        TestAssert.True(opening.All(glyph => glyph.Ink.Y > hangingBottom + 100d && glyph.Ink.Y + glyph.Ink.Height < fixedBottom),
                            "The opening line paints inside the fitting gap between the two boxes.");
                    else
                        TestAssert.True(opening.All(glyph => glyph.Ink.Y + glyph.Ink.Height < hangingBottom),
                            "The opening line clears the narrow gap with its following lines.");
                }
                if (offset == 30)
                    TestAssert.True(hangingBottom - first[0].Origin.Y > 13d,
                        "The displaced opening paragraph retains its own line slot, including a glyphless owner.");
            }
        }

        static void AssertLabelInsideBox(PdfPage page, string caption, double bottom) =>
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(page, caption)
                .All(glyph => glyph.Ink.Y > bottom && glyph.Ink.Y + glyph.Ink.Height < bottom + 100d),
                "The caption paints inside its own box.");
    }

    public static void DocxNoWrapTextboxKeepsItsParagraphOriginAcrossFixedTopBottomBand()
    {
        const string prefix = "Earlier line";
        const string owner = "ANCHOR LABEL";
        const string following = "Following line";
        const string caption = "Red marker";
        const int nominalOwnerTop = 72 + 13;
        const int bandTop = 97;
        string spacing = RectangleOwnerSpacing(13);
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage displaced = Paint(bandTop, fixedWrap: true, explicitMarker: false);
            PdfPage explicitPage = Paint(bandTop, fixedWrap: true, explicitMarker: true);
            PdfPage noBand = Paint(bandTop, fixedWrap: false, explicitMarker: false);
            PdfPage fitting = Paint(99, fixedWrap: true, explicitMarker: false);
            double fixedBottom = TextBoxFillBottom(displaced, 72, 451, 100);
            TestAssert.Equal(displaced.Height - bandTop - 100d, fixedBottom);
            TestAssert.Equal(fixedBottom, TextBoxFillBottom(explicitPage, 72, 451, 100));
            TestAssert.Equal(fixedBottom, TextBoxFillBottom(noBand, 72, 451, 100));
            double markerBottom = TextBoxFillBottom(displaced, 372, 72, 14);
            TestAssert.Equal(displaced.Height - nominalOwnerTop - 14d, markerBottom);
            foreach (PdfPage control in new[] { explicitPage, noBand, fitting })
            {
                TestAssert.Equal(markerBottom, TextBoxFillBottom(control, 372, 72, 14));
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(displaced, caption)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(control, caption)),
                    "The marker's text and paint keep the unwrapped owner origin.");
            }
            foreach (string label in new[] { prefix, owner, following })
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(displaced, label)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(explicitPage, label)),
                    "Using an explicit marker page position preserves the body's admitted text geometry.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(displaced, owner)
                .Concat(PortableRenderingTests.ReadPaintedSourceLabel(displaced, following))
                .All(glyph => glyph.Ink.Y + glyph.Ink.Height < fixedBottom),
                "The wrapping band clears the full ink of the owner and its follower.");
            TestAssert.Equal(FindLabel([noBand], owner), FindLabel([fitting], owner));
            TestAssert.True(FindLabel([noBand], owner).Y > displaced.Height - bandTop,
                "The ordinary owner baseline stays above the fixed box with wrapping disabled.");

            PdfPage Paint(int top, bool fixedWrap, bool explicitMarker)
            {
                string initial = $"<w:p><w:pPr>{spacing}</w:pPr>" + WrapTextBox("Fixed box", spacing, 1, 451,
                    "page", top, "D9E2F3", wrap: fixedWrap ? "wrapTopAndBottom" : "wrapNone", horizontalReference: "margin") +
                    $"<w:r><w:t>{prefix}</w:t></w:r></w:p>";
                string marked = $"<w:p><w:pPr>{spacing}</w:pPr><w:r><w:t>{owner}</w:t></w:r>" +
                    WrapTextBox(caption, spacing, 2, 72, explicitMarker ? "page" : "paragraph",
                        explicitMarker ? nominalOwnerTop : 0, "FF0000", "wrapNone", height: 14, horizontalOffset: 300,
                        horizontalReference: "margin") + "</w:p>";
                return RenderFrameBody(initial + marked + Paragraph(following, spacing),
                    15840, fonts, mode, geometry, width: 11900, margin: 1440).Single();
            }
        }
    }

    private static double TextBoxFillBottom(PdfPage page, int x, int width, int height)
    {
        var matches = Regex.Matches(page.Content, $@"(?m)^{x} (?<y>[-\d.]+) {width} {height} re f\b");
        TestAssert.Equal(1, matches.Count);
        return double.Parse(matches[0].Groups["y"].Value, CultureInfo.InvariantCulture);
    }

    private static string WrapTextBox(string caption, string spacing, int id, int width, string verticalReference, int offset,
        string color, string wrap = "wrapTopAndBottom", int height = 100, int horizontalOffset = 0,
        string horizontalReference = "column") => $$"""
            <w:r><w:drawing xmlns:wp="{{OoxNamespaces.WordprocessingDrawingNamespace}}" xmlns:a="{{OoxNamespaces.DrawingNamespace}}"
                            xmlns:wps="{{OoxNamespaces.WordprocessingShapeNamespace}}">
              <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="{{id}}"
                         behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                <wp:positionH relativeFrom="{{horizontalReference}}"><wp:posOffset>{{horizontalOffset * 12700}}</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="{{verticalReference}}"><wp:posOffset>{{offset * 12700}}</wp:posOffset></wp:positionV>
                <wp:extent cx="{{width * 12700}}" cy="{{height * 12700}}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>
                <wp:{{wrap}}/><wp:docPr id="{{id}}" name="{{caption}}"/>
                <a:graphic><a:graphicData uri="{{OoxNamespaces.WordprocessingShapeNamespace}}">
                  <wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="{{color}}"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>
                    <wps:txbx><w:txbxContent>{{Paragraph(caption, spacing)}}</w:txbxContent></wps:txbx>
                    <wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></wps:bodyPr>
                  </wps:wsp>
                </a:graphicData></a:graphic>
              </wp:anchor>
            </w:drawing></w:r>
            """;

    public static void DocxFixedTopBottomBandsFitParagraphSpacingWithItsLine()
    {
        const string label = "Candidate line";
        const string ownerLabel = "Fixed drawing owner";
        var source = ReadParts(CreateDocument());
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;

        foreach (var (mode, geometry) in Views())
        {
            var fitting = Paint(119, before: 0, after: 6);
            var deferred = Paint(117, before: 0, after: 6);
            var noAfter = Paint(117, before: 0, after: 0);
            double fittingLine = FindLabel(fitting, label).Y;
            double deferredLine = FindLabel(deferred, label).Y;
            var fitFrames = Frames(fitting.Single());
            var deferFrames = Frames(deferred.Single());
            TestAssert.Equal(2, fitFrames.Length);
            TestAssert.Equal(2, deferFrames.Length);
            TestAssert.True(fitFrames[1].Bottom + fitFrames[1].Height < fittingLine && fittingLine < fitFrames[0].Bottom,
                "A twelve-point line and its six-point after-space fit between the authored pictures.");
            TestAssert.True(deferredLine < deferFrames[1].Bottom, "The smaller opening does not fit the line and its after-space.");
            TestAssert.Equal(fittingLine, FindLabel(noAfter, label).Y);
            TestAssert.Equal(fitFrames[0], deferFrames[0]);
            TestAssert.True(deferFrames.SequenceEqual(Frames(noAfter.Single())), "Moving text leaves both fixed pictures in place.");
            TestAssert.Equal(18d, Math.Round(deferredLine - FindLabel(deferred, ownerLabel).Y, 3));

            var collapsedBefore = Paint(65, before: 6, after: 6, withPrefix: true);
            var ownBefore = Paint(65, before: 12, after: 6, withPrefix: true);
            TestAssert.True(Frames(collapsedBefore.Single()).SequenceEqual(Frames(ownBefore.Single())),
                "Carrying the paragraph's own before-space leaves the fixed drawing in place.");
            TestAssert.Equal(FindLabel(collapsedBefore, "Prefix"), FindLabel(ownBefore, "Prefix"));
            var beforeLine = FindLabel(collapsedBefore, label).Y;
            TestAssert.True(beforeLine < Frames(collapsedBefore.Single()).Single().Bottom,
                "The paragraph with fully collapsed before-space still clears the drawing.");
            TestAssert.Equal(6d, Math.Round(beforeLine - FindLabel(ownBefore, label).Y, 3));
            TestAssert.Equal(18d, Math.Round(FindLabel(ownBefore, label).Y - FindLabel(ownBefore, ownerLabel).Y, 3));

            PdfPage[] Paint(int lowerTop, int before, int after, bool withPrefix = false)
            {
                var parts = new Dictionary<string, byte[]>(source);
                XElement document = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
                XElement body = document.Descendants(w + "body").Single();
                XElement section = body.Element(w + "sectPr")!;
                section.Element(w + "pgMar")!.SetAttributeValue(w + "top", 720);
                XElement template = body.Descendants(wp + "anchor").Single();
                var owner = Line(ownerLabel, 0, 0);
                if (!withPrefix) owner.Add(Anchor(1, 30, 70));
                owner.Add(Anchor(2, lowerTop, 36));
                body.ReplaceNodes(withPrefix ? Line("Prefix", 0, 6) : null, Line(label, before, after), owner, section);
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                using var input = TestFixtures.CreateZipPackage(parts);
                using var package = OoxPackage.Open(input, default);
                var documentModel = new DocxReader().Read(package, null, default, markupMode: mode);
                return new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(documentModel, null, default)
                    .ToBlockingEnumerable().ToArray();

                XElement Anchor(int id, int top, int height)
                {
                    XElement anchor = new(template);
                    foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
                    anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 144 * 12700), new XAttribute("cy", height * 12700));
                    anchor.Element(wp + "positionH")!.ReplaceWith(Position("positionH", 72));
                    anchor.Element(wp + "positionV")!.ReplaceWith(Position("positionV", top));
                    anchor.Element(wp + "docPr")?.Remove();
                    anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapTopAndBottom"),
                        new XElement(wp + "docPr", new XAttribute("id", id), new XAttribute("name", $"Fixed picture {id}")));
                    return new XElement(w + "r", new XElement(w + "drawing", anchor));
                }
            }
        }

        XElement Position(string name, int points) => new(wp + name,
            new XAttribute("relativeFrom", "page"), new XElement(wp + "posOffset", points * 12700));

        XElement Line(string text, int before, int after) => new(w + "p",
            new XElement(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", before * 20),
                new XAttribute(w + "after", after * 20), new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "exact"))),
            new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", 20))), new XElement(w + "t", text)));

        static (double Height, double Bottom)[] Frames(PdfPage page) => Regex.Matches(page.Content,
                @"[-\d.]+ 0 0 ([-\d.]+) [-\d.]+ ([-\d.]+) cm\s+/\S+ Do")
            .Select(match => (Height: double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture),
                Bottom: double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture)))
            .OrderByDescending(frame => frame.Bottom).ToArray();
    }

    public static void DocxBodyTopBottomRuleRestartsOnlyFollowingBeforeSpacing()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] ordinary = Render(null, before: 12, after: 0);
            double inset = 756d - FindLabel(ordinary, "FirstPreceding").Y;
            double linePitch = FindLabel(ordinary, "FirstFollowing").Y - FindLabel(ordinary, "SecondFollowing").Y;
            foreach (int offset in new[] { 18, 26 })
            {
                PdfPage[] wrapped = Render(offset, before: 12, after: 0);
                TestAssert.Equal(FindLabel(ordinary, "RuleOwner"), FindLabel(wrapped, "RuleOwner"));
                double bottom = RuleBottom(wrapped.Single());
                double baseline = FindLabel(wrapped, "FirstFollowing").Y;
                TestAssert.True(Math.Abs(bottom - baseline - (12d + inset)) < .01d,
                    "The following paragraph starts one fresh before-space below the unchanged rule bottom.");
                TestAssert.True(Math.Abs(baseline - FindLabel(wrapped, "SecondFollowing").Y - linePitch) < .01d, "The later line keeps the ordinary line pitch.");
            }

            PdfPage[] after = Render(18, before: 0, after: 12);
            PdfPage[] ordinaryAfter = Render(null, before: 0, after: 12);
            TestAssert.Equal(RuleBottom(Render(18, before: 12, after: 0).Single()), RuleBottom(after.Single()));
            foreach (string label in new[] { "RuleOwner", "FirstFollowing", "SecondFollowing" })
                TestAssert.Equal(FindLabel(ordinaryAfter, label), FindLabel(after, label));

            PdfPage[] crossesOwner = Render(2, before: 12, after: 0);
            TestAssert.Equal(ordinary.Single().Content, crossesOwner.Single().Content);
            foreach (string effect in new[] { "-6350", "invalid" })
                TestAssert.Equal(ordinary.Single().Content, Render(18, before: 12, after: 0, effect).Single().Content);

            TestAssert.Equal(Render(null, before: 12, after: 0, compressedOwner: true).Single().Content,
                Render(8, before: 12, after: 0, compressedOwner: true).Single().Content);

            string legacy = Paragraph("ExistingFrame", """
                <w:framePr w:w="2000" w:wrap="around" w:vAnchor="text" w:hAnchor="margin" w:xAlign="right"/>
                """) + Paragraph("ExistingFrameOwner");
            PdfPage withLegacy = Render(null, before: 12, after: 0, prefix: legacy).Single();
            TestAssert.Contains(" re W n", withLegacy.Content);
            TestAssert.Equal(withLegacy.Content, Render(18, before: 12, after: 0, prefix: legacy).Single().Content);

            PdfPage[] Render(int? offset, int before, int after, string bottomEffect = "0", bool compressedOwner = false,
                string prefix = "")
            {
                string anchor = offset is { } y ? Rule(y, bottomEffect) : string.Empty;
                return RenderFrameBody(prefix + Paragraph("FirstPreceding", Spacing(0, 0)) +
                    $"<w:p><w:pPr>{Spacing(0, after, compressedOwner)}</w:pPr>{anchor}<w:r><w:t>RuleOwner</w:t></w:r></w:p>" +
                    Paragraph("FirstFollowing", Spacing(before, 0)) + Paragraph("SecondFollowing", Spacing(0, 0)),
                    15840, resolver, mode, geometry);
            }
        }

        static string Spacing(int before, int after, bool compressed = false)
        {
            string line = compressed ? " w:line=\"120\" w:lineRule=\"auto\"" : "";
            return $"""<w:spacing w:before="{before * 20}" w:after="{after * 20}"{line}/>""";
        }

        static double RuleBottom(PdfPage page)
        {
            var match = Regex.Match(page.Content, @"(?m)^72 (?<y>[-\d.]+) 144 0\.5 re f\b");
            TestAssert.True(match.Success, "Expected the full authored rule rectangle.");
            return double.Parse(match.Groups["y"].Value, CultureInfo.InvariantCulture);
        }

        static string Rule(int y, string bottomEffect) => $"""
            <w:r><w:drawing xmlns:wp="{OoxNamespaces.WordprocessingDrawingNamespace}"
                            xmlns:a="{OoxNamespaces.DrawingNamespace}" xmlns:wps="{OoxNamespaces.WordprocessingShapeNamespace}">
              <wp:anchor behindDoc="0" simplePos="0">
                <wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="paragraph"><wp:posOffset>{y * 12700}</wp:posOffset></wp:positionV>
                <wp:extent cx="1828800" cy="6350"/><wp:effectExtent l="0" t="0" r="0" b="{bottomEffect}"/>
                <wp:wrapTopAndBottom/><wp:docPr id="1" name="Rule"/>
                <a:graphic><a:graphicData uri="{OoxNamespaces.WordprocessingShapeNamespace}">
                  <wps:wsp><wps:cNvSpPr/><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:ln><a:noFill/></a:ln>
                  </wps:spPr><wps:bodyPr/></wps:wsp>
                </a:graphicData></a:graphic>
              </wp:anchor>
            </w:drawing></w:r>
            """;
    }

    public static void DocxFixedTextRelativeLegacyFrameReservesAuthoredNotBesideHeight()
    {
        const string spacing = """
            <w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>
            """;
        const string frame = """
            <w:framePr w:w="2000" w:h="480" w:hRule="exact" w:wrap="notBeside" w:vAnchor="text" w:hAnchor="text"/>
            """;
        const string runProperties = """<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>""";
        const string trailingBreak = """<w:r><w:br w:type="page"/></w:r>""";
        const string before = "BEFORE FRAME";
        const string first = "FRAMED ONE";
        const string second = "FRAMED TWO";
        const string after = "AFTER FRAME";
        var resolver = new PortableRenderingTests.PinnedResolver();

        foreach (var (mode, geometry) in Views())
        {
            var single = Render(twoLines: false, trailing: trailingBreak);
            var pair = Render(twoLines: true, trailing: trailingBreak);
            TestAssert.Equal(single.Single().Content, Render(twoLines: false, trailing: "").Single().Content);
            TestAssert.Equal(pair.Single().Content, Render(twoLines: true, trailing: "").Single().Content);

            var firstLine = FindLabel(single, first);
            var following = FindLabel(single, after);
            var prefix = FindLabel(single, before);
            TestAssert.Equal(prefix, FindLabel(pair, before));
            TestAssert.Equal(firstLine, FindLabel(pair, first));
            TestAssert.Equal(following, FindLabel(pair, after));

            var secondLine = FindLabel(pair, second);
            TestAssert.True(firstLine.Page == 1 && following.Page == 1 && secondLine.Page == 1 &&
                Math.Abs(prefix.Y - firstLine.Y - 12d) < .1d &&
                Math.Abs(firstLine.Y - secondLine.Y - 12d) < .1d &&
                Math.Abs(firstLine.Y - following.Y - 24d) < .1d,
                "The follower must clear the full authored height even when the frame has one visible line.");
            TestAssert.True(!DocxCommentsTests.ReadEmbeddedGlyphTextShows(single.Single())
                .Any(show => show.Text.Contains(second, StringComparison.Ordinal)),
                "Only the two-line source should paint the second label.");

            double bottom = ViewportBottom(single.Single());
            TestAssert.Equal(bottom, ViewportBottom(pair.Single()));
            TestAssert.True(following.Y < bottom && secondLine.Y > bottom && firstLine.Y < bottom + 24d,
                "The frame must keep both possible line baselines inside its viewport and the follower outside it.");

            PdfPage[] Render(bool twoLines, string trailing)
            {
                string framed = $"<w:p><w:pPr>{spacing}{frame}</w:pPr>{Run(first)}";
                if (twoLines) framed += $"<w:r><w:br/></w:r>{Run(second)}";
                return RenderFrameBody(Paragraph(before, spacing, runProperties) + framed + trailing + "</w:p>" +
                    Paragraph(after, spacing, runProperties), 8000, resolver, mode, geometry, width: 9600, margin: 800);
            }
        }

        static string Run(string label) => $"<w:r>{runProperties}<w:t>{label}</w:t></w:r>";

        static double ViewportBottom(PdfPage page)
        {
            Match clip = Regex.Match(page.Content, @"(?m)^40 (?<bottom>[-0-9.]+) 100 24 re W n");
            TestAssert.True(clip.Success, "The exact-height frame must publish its authored 100×24pt viewport.");
            return double.Parse(clip.Groups["bottom"].Value, CultureInfo.InvariantCulture);
        }
    }

    public static void DocxLegacyFrameNotBesideClearsFollowingParagraphWithoutMovingFrame()
    {
        const string sideFrame = """
            <w:framePr w:w="3000" w:h="1600" w:hRule="exact" w:hSpace="283" w:wrap="around"
                       w:vAnchor="text" w:hAnchor="margin" w:xAlign="left" w:y="0"/>
            """;
        const string blockingFrame = """
            <w:framePr w:w="2400" w:wrap="notBeside" w:vAnchor="text" w:hAnchor="margin" w:x="2400" w:y="0"/>
            """;
        string autoWithStoredHeight = blockingFrame.Replace("w:w=\"2400\"",
            "w:w=\"2400\" w:h=\"6000\" w:hRule=\"auto\"", StringComparison.Ordinal);
        string defaultWithStoredHeight = autoWithStoredHeight.Replace(" w:hRule=\"auto\"", string.Empty, StringComparison.Ordinal);
        string prefix = Paragraph("BeforeBothFrames") + Paragraph("SideInk", sideFrame) +
            Paragraph("SideOwner this is the ordinary paragraph with room for all words before SideTail") +
            string.Concat(Enumerable.Range(1, 4).Select(i => Paragraph($"Between frames {i}")));
        string following = Paragraph("ClearingOwner");
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var pages = RenderFrameBody(prefix + Paragraph("BlockingInk", blockingFrame) + following,
                15840, resolver, mode, geometry);
            var reference = RenderFrameBody(prefix + following, 15840, resolver, mode, geometry);
            var blocked = FindLabel(pages, "ClearingOwner");
            var anchor = FindLabel(reference, "ClearingOwner");
            var frame = FindLabel(pages, "BlockingInk");
            TestAssert.Equal(1, blocked.Page);
            TestAssert.Equal(1, frame.Page);
            TestAssert.True(Math.Abs(frame.Y - anchor.Y) < 2d && Math.Abs(frame.X - 156d) < 1d,
                "The frame must stay at the original paragraph anchor after its owner clears the wrap.");
            TestAssert.Equal(anchor.X, blocked.X);
            string content = pages.Single().Content;
            Match clip = Regex.Matches(content, @"(?m)^156 (?<bottom>[-\d.]+) 120 [\d.]+ re W n").Single();
            double bottom = double.Parse(clip.Groups["bottom"].Value, CultureInfo.InvariantCulture);
            TestAssert.True(bottom - blocked.Y > 6d,
                "Even the short owner that could fit beside the frame must begin below its clip.");
            var storedAuto = RenderFrameBody(prefix + Paragraph("BlockingInk", autoWithStoredHeight) + following,
                15840, resolver, mode, geometry);
            TestAssert.True(content == storedAuto.Single().Content,
                "A stored height must not change the placement or clip of an explicitly automatic frame.");
            var implicitMinimum = RenderFrameBody(prefix + Paragraph("BlockingInk", defaultWithStoredHeight) + following,
                15840, resolver, mode, geometry);
            TestAssert.True(anchor.X == FindLabel(implicitMinimum, "BlockingInk").X,
                "An omitted rule with a positive height must retain the minimum-height fallback.");
            TestAssert.Equal(FindLabel(reference, "SideOwner"), FindLabel(pages, "SideOwner"));
            TestAssert.Equal(FindLabel(reference, "SideTail"), FindLabel(pages, "SideTail"));
            var side = FindLabel(pages, "SideInk");
            var sideOwner = FindLabel(pages, "SideOwner");
            TestAssert.True(sideOwner.X - side.X > 120d && Math.Abs(sideOwner.Y - side.Y) < 2d,
                "The earlier frame must still paint beside its own paragraph.");
        }
    }

    public static void DocxFixedSquareRectangleRehomesItsOwnerAndPreservesEarlierText()
    {
        const string spacing = """<w:spacing w:before="0" w:after="0" w:line="500" w:lineRule="exact"/>""";
        const string rectangle = "36 35 540 705 re f";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            string prefix = Paragraph("FirstBefore", spacing) + Paragraph("SecondBefore", spacing);
            string following = Following();
            PdfPage[] control = RenderFrameBody(prefix + following, 15840, resolver, mode, geometry);
            PdfPage[] rehomed = RenderFrameBody(prefix + Anchor("rect") + following, 15840, resolver, mode, geometry);
            TestAssert.Equal(3, rehomed.Length);
            foreach (string label in new[] { "FirstBefore", "SecondBefore" })
                TestAssert.Equal(FindLabel(control, label), FindLabel(rehomed, label));
            TestAssert.Equal(3, FindLabel(rehomed, "FirstAfter").Page);
            TestAssert.Equal(3, FindLabel(rehomed, "SecondAfter").Page);
            TestAssert.Contains(rectangle, rehomed[1].Content);
            TestAssert.Equal(1, rehomed.Count(page => page.Content.Contains(rectangle, StringComparison.Ordinal)));

            foreach (string stored in new[]
            {
                Store(Anchor("rect")) + following,
                Anchor("rect") + Store(following),
                Store(Anchor("rect") + following)
            })
            {
                PdfPage[] composed = RenderFrameBody(prefix + stored, 15840, resolver, mode, geometry);
                TestAssert.True(rehomed.Select(page => page.Content).SequenceEqual(composed.Select(page => page.Content)),
                    "Stored content preserves the rectangle and the owners of the three sheets.");
            }

            foreach (string value in new[] { " false ", " 0 " })
            {
                foreach (var (attribute, anchor) in new[]
                {
                    ("simplePos", Anchor("rect", simplePos: value)),
                    ("behindDoc", Anchor("rect", behindDoc: value)),
                    ("hidden", Anchor("rect", hidden: value))
                })
                {
                    var equivalent = RenderFrameBody(prefix + anchor + following, 15840, resolver, mode, geometry);
                    TestAssert.True(rehomed.Select(page => page.Content).SequenceEqual(equivalent.Select(page => page.Content)),
                        $"{attribute}='{value}' must preserve rectangle paint and body ownership on all three pages.");
                }
            }
            var simplePosition = RenderFrameBody(prefix + Anchor("rect", simplePos: "true") + following,
                15840, resolver, mode, geometry);
            TestAssert.DoesNotContain(rectangle, simplePosition.Single().Content);
            foreach (string label in new[] { "FirstBefore", "SecondBefore", "FirstAfter", "SecondAfter" })
                TestAssert.Equal(1, FindLabel(simplePosition, label).Page);

            const string bidiOff = """<w:bidi w:val="0"/>""";
            foreach (var (ownerBidi, followingBidi) in new[] { (bidiOff, ""), ("", bidiOff) })
            {
                var explicitOff = RenderFrameBody(prefix + Anchor("rect", bidi: ownerBidi) + Following(followingBidi),
                    15840, resolver, mode, geometry);
                TestAssert.True(rehomed.Select(page => page.Content).SequenceEqual(explicitOff.Select(page => page.Content)),
                    "Explicitly disabling bidi on the anchor or the following paragraph preserves all three page streams.");
            }
            foreach (string bidi in new[] { "<w:bidi/>", """<w:bidi w:val="invalid"/>""" })
            {
                var ownerFallback = RenderFrameBody(prefix + Anchor("rect", bidi: bidi) + following,
                    15840, resolver, mode, geometry).Single();
                var followingFallback = RenderFrameBody(prefix + Anchor("rect") + Following(bidi),
                    15840, resolver, mode, geometry).Single();
                TestAssert.DoesNotContain(rectangle, ownerFallback.Content);
                TestAssert.DoesNotContain(rectangle, followingFallback.Content);
                var storedFallback = RenderFrameBody(prefix + Anchor("rect") + Store(Following(bidi)),
                    15840, resolver, mode, geometry).Single();
                TestAssert.Equal(followingFallback.Content, storedFallback.Content);
            }

            PdfPage[] first = RenderFrameBody(Anchor("rect") + following, 15840, resolver, mode, geometry);
            TestAssert.Equal(2, first.Length);
            TestAssert.Contains(rectangle, first[0].Content);
            TestAssert.Equal(2, FindLabel(first, "FirstAfter").Page);

            PdfPage fallback = RenderFrameBody(prefix + Anchor("ellipse") + following, 15840, resolver, mode, geometry).Single();
            TestAssert.DoesNotContain(rectangle, fallback.Content);
            PdfPage shortOverlap = RenderFrameBody(prefix + Anchor("rect", height: 100) + following,
                15840, resolver, mode, geometry).Single();
            TestAssert.DoesNotContain("36 640 540 100 re f", shortOverlap.Content);
        }

        static string Store(string content) => $"<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>";

        static string Following(string firstBidi = "") =>
            Paragraph("FirstAfter", firstBidi + spacing) + Paragraph("SecondAfter", spacing);

        static string Anchor(string preset, int height = 705, string bidi = "", string simplePos = "0",
            string behindDoc = "0", string? hidden = null) => $$"""
            <w:p><w:pPr>{{bidi}}{{spacing}}</w:pPr><w:r><w:drawing xmlns:wp="{{OoxNamespaces.WordprocessingDrawingNamespace}}"
                xmlns:a="{{OoxNamespaces.DrawingNamespace}}" xmlns:wps="{{OoxNamespaces.WordprocessingShapeNamespace}}">
              <wp:anchor behindDoc="{{behindDoc}}" simplePos="{{simplePos}}">
                <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="margin"><wp:posOffset>203200</wp:posOffset></wp:positionV>
                <wp:extent cx="6858000" cy="{{height * 12700}}"/><wp:wrapSquare wrapText="bothSides"/>
                <wp:docPr id="1" name="Square wrap rectangle"{{(hidden is null ? "" : $" hidden=\"{hidden}\"")}}/>
                <a:graphic><a:graphicData uri="{{OoxNamespaces.WordprocessingShapeNamespace}}">
                  <wps:wsp><wps:cNvSpPr/><wps:spPr>
                    <a:prstGeom prst="{{preset}}"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="AAAAAA"/></a:solidFill>
                  </wps:spPr><wps:bodyPr/></wps:wsp>
                </a:graphicData></a:graphic>
              </wp:anchor>
            </w:drawing></w:r></w:p>
            """;
    }

    public static void DocxLegacyFramedTableOwnsItsMeasuredGridAndCellClip()
    {
        const string frame = """
            <w:framePr w:wrap="notBeside" w:vAnchor="page" w:hAnchor="page" w:hSpace="180" w:x="1000" w:y="1040"/>
            """;
        const string inheritedHorizontalFrame = """
            <w:framePr w:wrap="notBeside" w:vAnchor="page" w:x="1000" w:y="1040"/>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var ordinary = Render(Table(null, null));
            string framedTable = Table(frame, inheritedHorizontalFrame);
            var framed = Render(framedTable);
            TestAssert.Equal(framed.Single().Content,
                Render($"<w:customXml w:element=\"framedTable\">{framedTable}</w:customXml>").Single().Content);
            double top = 740d;
            var first = FindLabel(framed, "FrameRowFirst");
            var second = FindLabel(framed, "FrameRowSecond");
            var owner = FindLabel(framed, "TableOwner");
            TestAssert.Equal(1, first.Page);
            TestAssert.Equal(1, second.Page);
            TestAssert.Equal(1, owner.Page);
            var clip = Regex.Matches(framed.Single().Content, @"(?m)^50 (?<bottom>[-\d.]+) 120 (?<height>[\d.]+) re W n")
                .Select(match => (Bottom: double.Parse(match.Groups["bottom"].Value, CultureInfo.InvariantCulture),
                    Height: double.Parse(match.Groups["height"].Value, CultureInfo.InvariantCulture)))
                .First(rect => Math.Abs(rect.Bottom + rect.Height - top) < .001d);
            TestAssert.True(first.X >= 50d && first.Y < top && first.Y > second.Y &&
                second.Y > clip.Bottom && owner.Y < clip.Bottom, "Both row labels and their cell clip must move together, with the following owner below.");
            TestAssert.True(Math.Abs(first.Y - second.Y - (FindLabel(ordinary, "FrameRowFirst").Y -
                FindLabel(ordinary, "FrameRowSecond").Y)) < .002d, "A table's measured cell-line pitch survives projection.");

            const string suppressedBorder = """<w:pBdr><w:bottom w:val="nil"/></w:pBdr>""";
            TestAssert.Equal(framed.Single().Content,
                Render(Table(frame, inheritedHorizontalFrame, suppressedBorder)).Single().Content);
            foreach (string value in new[] { "single", "futureBorder" })
            {
                string border = $"""<w:pBdr><w:bottom w:val="{value}" w:sz="8" w:color="000000"/></w:pBdr>""";
                TestAssert.Equal(Render(Table(null, null, border)).Single().Content,
                    Render(Table(frame, inheritedHorizontalFrame, border)).Single().Content);
            }

            string disagreement = inheritedHorizontalFrame.Replace("w:y=\"1040\"", "w:y=\"1060\"", StringComparison.Ordinal);
            TestAssert.Equal(ordinary.Single().Content, Render(Table(frame, disagreement)).Single().Content);
            TestAssert.Equal(ordinary.Single().Content, Render(Table(frame, null)).Single().Content);
            string beyondPaper = frame.Replace("w:x=\"1000\"", "w:x=\"10400\"", StringComparison.Ordinal);
            TestAssert.Equal(ordinary.Single().Content, Render(Table(beyondPaper, beyondPaper)).Single().Content);

            PdfPage[] Render(string table) => RenderFrameBody(table + Paragraph("TableOwner") + Paragraph("TableAfter"),
                15840, resolver, mode, geometry);
        }

        static string Table(string? first, string? second, string secondBorder = "") => $"""
            <w:tbl>
              <w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
              <w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>
                {Paragraph("FrameRowFirst", first ?? string.Empty)}
                {Paragraph("FrameRowSecond", second + secondBorder)}
              </w:tc></w:tr>
            </w:tbl>
            """;
    }

    public static void DocxAutoPageLegacyFrameKeepsItsMarksAcrossAFramedTable()
    {
        const string sealFrame = """
            <w:framePr w:wrap="notBeside" w:vAnchor="page" w:hAnchor="page" w:x="900" w:y="260" w:hSpace="160"/>
            """;
        const string tableFrame = """
            <w:framePr w:wrap="notBeside" w:vAnchor="page" w:hAnchor="page" w:x="900" w:y="2160"/>
            """;
        const string spacing = """<w:spacing w:line="320" w:lineRule="exact" w:after="0"/>""";
        string seal = TestFixtures.DocxInlinePngRun.Replace("<a:graphic>",
            """<wp:effectExtent l="0" t="0" r="6350" b="9525"/><a:graphic>""", StringComparison.Ordinal);
        string before = $"<w:p><w:pPr>{sealFrame}</w:pPr>{seal}</w:p>";
        string table = $"""
            <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
              <w:tr><w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>
                {Paragraph("LeftTableLabel", tableFrame + spacing)}
              </w:tc></w:tr>
            </w:tbl>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var framed = Paint(Group(4000));
            TestAssert.Equal(framed.Single().Content, Paint(Group(4000),
                bodyTable: $"<w:sdt><w:sdtContent>{table}</w:sdtContent></w:sdt>").Single().Content);
            var shorter = Paint(Group(4000, finalMark: false));
            var anchor = FindLabel(framed, "BodyOwner");
            TestAssert.Equal(1, anchor.Page);
            TestAssert.Equal(1, FindLabel(framed, "SmartTagLabel").Page);
            TestAssert.Equal(200d, FindLabel(framed, "SmartTagLabel").X);
            TestAssert.Equal(200d, FindLabel(framed, "SecondFrameLabel").X);
            TestAssert.Equal(FindLabel(shorter, "SmartTagLabel"), FindLabel(framed, "SmartTagLabel"));
            TestAssert.Equal(16d, FrameHeight(framed) - FrameHeight(shorter));
            TestAssert.Equal(FindLabel(shorter, "LeftTableLabel"), FindLabel(framed, "LeftTableLabel"));
            TestAssert.True(PaintedFrame(framed.Single()).SequenceEqual(PaintedFrame(shorter.Single())),
                "The separately authored picture remains at its page frame.");
            TestAssert.True(anchor.Y < FindLabel(framed, "LeftTableLabel").Y,
                "The shared following paragraph stays below the positioned table.");
            var placedMarks = SpaceOrigins(framed);
            TestAssert.True(placedMarks.Contains((117.5d, 706.25d)),
                "The picture paragraph paints its source mark at the bottom right of the page-placed picture effect box.");
            TestAssert.Equal(1, placedMarks.Count(mark => mark.X == 72d));

            var unframed = Paint(Group(null));
            var overflow = Paint(Group(11800));
            TestAssert.Equal(unframed.Single().Content, overflow.Single().Content);
            TestAssert.Equal(FindLabel(framed, "LeftTableLabel"), FindLabel(overflow, "LeftTableLabel"));
            TestAssert.True(!SpaceOrigins(overflow).Contains((117.5d, 706.25d)),
                "Rejecting the automatic frame keeps the picture paragraph mark in ordinary flow.");

            string offPaperPicture = before.Replace("w:x=\"900\"", "w:x=\"11000\"", StringComparison.Ordinal);
            var rejectedMark = Paint(Group(4000), offPaperPicture);
            TestAssert.Equal(FindLabel(framed, "SmartTagLabel"), FindLabel(rejectedMark, "SmartTagLabel"));
            TestAssert.Equal(FindLabel(framed, "LeftTableLabel"), FindLabel(rejectedMark, "LeftTableLabel"));
            TestAssert.Equal(2, SpaceOrigins(rejectedMark).Count(mark => mark.X == 72d));

            PdfPage[] Paint(string body, string? picture = null, string? bodyTable = null) =>
                Render(TestFixtures.WriteDocxInlinePng((picture ?? before) + body + (bodyTable ?? table) +
                    "<w:p/>" + Paragraph("BodyOwner"), TestFixtures.CreateRgbPng(1, 1, [255, 0, 0])), resolver, mode, geometry);
        }

        static string Group(int? x, bool finalMark = true)
        {
            const string metadata = """
                <w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="place">
                  <w:smartTag w:uri="urn:schemas-microsoft-com:office:smarttags" w:element="PlaceName">
                    <w:r><w:t>SmartTagLabel</w:t></w:r>
                  </w:smartTag>
                </w:smartTag>
                """;
            string geometry = $"w:w=\"3000\" w:wrap=\"notBeside\" w:vAnchor=\"page\" w:x=\"{x}\" w:y=\"960\"";
            string first = x is null ? "" : $"<w:framePr {geometry} w:hAnchor=\"page\" w:hSpace=\"180\"/>";
            string continuation = x is null ? "" : $"<w:framePr {geometry}/>";
            return $"<w:p><w:pPr>{first}{spacing}</w:pPr>{metadata}</w:p>" +
                Paragraph("SecondFrameLabel", continuation + spacing) +
                (finalMark ? $"<w:p><w:pPr>{continuation}{spacing}</w:pPr></w:p>" : "");
        }

        static (double X, double Y)[] SpaceOrigins(PdfPage[] pages) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages.Single(), usePageCoordinates: true)
                .Where(show => show.Text == " ").Select(show => (show.X, show.Y)).ToArray();

        static double FrameHeight(PdfPage[] pages)
        {
            Match clip = Regex.Match(pages.Single().Content, @"(?m)^200 [-\d.]+ 150 (?<height>[\d.]+) re W n");
            TestAssert.True(clip.Success, "The central frame must publish its measured viewport at the authored page X.");
            return double.Parse(clip.Groups["height"].Value, CultureInfo.InvariantCulture);
        }
    }

    private static (int Page, double X, double Y) FindLabel(PdfPage[] pages, string label) =>
        pages.SelectMany((page, index) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Where(show => show.Text.Contains(label, StringComparison.Ordinal))
                .Select(show => (Page: index + 1, show.X, show.Y)))
            .Single();

    private static PdfPage[] RenderFrameBody(string body, int height, IFontResolver resolver, OoxPdfDocxMarkupMode mode,
        OoxPdfDocxMarkupGeometryMode geometry, string? compatibility = null, int columns = 1,
        Action<OoxPdfDiagnostic>? diagnosticSink = null, int width = 12240, int margin = 720, int columnGap = 720,
        string? runStyles = null, bool continuousFinalSection = false, int? headerDistance = null, int? footerDistance = null)
    {
        string header = headerDistance is int h ? $" w:header=\"{h}\"" : "";
        string footer = footerDistance is int f ? $" w:footer=\"{f}\"" : "";
        string sectionType = continuousFinalSection ? """<w:type w:val="continuous"/>""" : string.Empty;
        string columnSetup = columns == 1 ? "" : $"""<w:cols w:num="{columns}" w:space="{columnGap}"/>""";
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/document.xml"] = $"""
                <w:document xmlns:w="{OoxNamespaces.WordprocessingNamespace}"><w:body>
                  {body}
                  <w:sectPr>{sectionType}<w:pgSz w:w="{width}" w:h="{height}"/>
                    <w:pgMar w:top="{margin}" w:bottom="{margin}" w:left="{margin}" w:right="{margin}"{header}{footer}/>
                    {columnSetup}
                  </w:sectPr>
                </w:body></w:document>
                """
        };
        if (compatibility is not null)
        {
            parts["word/settings.xml"] = $"""
                <w:settings xmlns:w="{OoxNamespaces.WordprocessingNamespace}"><w:compat>{compatibility}</w:compat></w:settings>
                """;
        }
        if (runStyles is not null)
        {
            parts["word/styles.xml"] = $"""
                <w:styles xmlns:w="{OoxNamespaces.WordprocessingNamespace}">{runStyles}</w:styles>
                """;
        }
        if (compatibility is not null || runStyles is not null)
        {
            const string settings = """<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>""";
            const string styles = """<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>""";
            parts["word/_rels/document.xml.rels"] = $"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  {(compatibility is null ? "" : settings)}
                  {(runStyles is null ? "" : styles)}
                </Relationships>
                """;
        }
        using var input = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(input, default);
        var document = new DocxReader().Read(package, diagnosticSink, default, mode);
        return new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, diagnosticSink, default)
            .ToBlockingEnumerable().ToArray();
    }

    private static string Paragraph(string text, string properties = "", string runProperties = "") =>
        $"""<w:p><w:pPr>{properties}</w:pPr><w:r>{runProperties}<w:t>{text}</w:t></w:r></w:p>""";

    public static void DocxParagraphTextBoxesClearFollowingAndOwnEmptyLinesAtStableAnchors()
    {
        const string spacing = """<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>""";
        const string blankRun = """<w:r><w:t xml:space="preserve"> </w:t></w:r>""";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage baseline = Paint("wrapNone", "wrapNone");
            PdfPage forward = Paint("wrapTopAndBottom", "wrapNone");
            PdfPage wrapped = Paint("wrapTopAndBottom", "wrapTopAndBottom");
            var baselineBoxes = BoxBottoms(baseline);
            var forwardBoxes = BoxBottoms(forward);
            var wrappedBoxes = BoxBottoms(wrapped);
            TestAssert.Equal(baselineBoxes[0], wrappedBoxes[0]);
            TestAssert.True(forwardBoxes[1] < baselineBoxes[1] - 15d,
                "The second box follows its owner after the earlier box clears the following blank and body text.");
            TestAssert.Equal(forwardBoxes[1], wrappedBoxes[1]);
            TestAssert.Equal(FindLabel([baseline], "Visible owner"), FindLabel([wrapped], "Visible owner"));
            double firstBody = FindLabel([wrapped], "First body label").Y;
            double finalBody = FindLabel([wrapped], "Final body label").Y;
            TestAssert.True(firstBody < wrappedBoxes[0] - 18d && finalBody < wrappedBoxes[1] - 18d,
                "Each box clears an empty line and the following body label. The second clears its own mark without moving the box.");
            TestAssert.True(finalBody < FindLabel([forward], "Final body label").Y - 15d,
                "The second box changes its empty owner and following body only when it requests top-and-bottom wrap.");
            double firstTitle = FindLabel([wrapped], "First box label").Y;
            double secondTitle = FindLabel([wrapped], "Second box label").Y;
            TestAssert.True(firstTitle > wrappedBoxes[0] && firstTitle < wrappedBoxes[0] + 26d &&
                secondTitle > wrappedBoxes[1] && secondTitle < wrappedBoxes[1] + 26d,
                "Both visible titles remain inside their own physical boxes.");

            PdfPage visibleOwnerOverlap = Paint("wrapTopAndBottom", "wrapNone", firstOffset: 8);
            TestAssert.Equal(Paint("wrapNone", "wrapNone", firstOffset: 8).Content, visibleOwnerOverlap.Content);
            TestAssert.Equal(Paint("wrapNone", "wrapNone", behind: 0).Content,
                Paint("wrapTopAndBottom", "wrapTopAndBottom", behind: 0).Content);
            TestAssert.Equal(baseline.Content, Paint("wrapSquare", "wrapSquare").Content);

            PdfPage Paint(string firstWrap, string secondWrap, int firstOffset = 22, int behind = 1) =>
                RenderFrameBody($"<w:p><w:pPr>{spacing}</w:pPr>" + Box("First box label", 1, firstOffset, firstWrap, behind) +
                    "<w:r><w:t>Visible owner</w:t></w:r></w:p>" + $"<w:p><w:pPr>{spacing}</w:pPr>{blankRun}</w:p>" +
                    Paragraph("First body label", spacing) +
                    $"<w:p><w:pPr>{spacing}</w:pPr>" + Box("Second box label", 2, 8, secondWrap, behind) + blankRun + "</w:p>" +
                    Paragraph("Final body label", spacing), 15840, resolver, mode, geometry).Single();
        }

        static double[] BoxBottoms(PdfPage page)
        {
            var boxes = Regex.Matches(page.Content, @"(?m)^36 (?<y>[-\d.]+) 540 26 re f\b");
            TestAssert.Equal(2, boxes.Count);
            return boxes.Select(box => double.Parse(box.Groups["y"].Value, CultureInfo.InvariantCulture)).ToArray();
        }

        static string Box(string label, int id, int offset, string wrap, int behind) => $$"""
            <w:r><w:drawing xmlns:wp="{{OoxNamespaces.WordprocessingDrawingNamespace}}" xmlns:a="{{OoxNamespaces.DrawingNamespace}}"
                            xmlns:wps="{{OoxNamespaces.WordprocessingShapeNamespace}}">
              <wp:anchor behindDoc="{{behind}}" simplePos="0">
                <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
                <wp:positionV relativeFrom="paragraph"><wp:posOffset>{{offset * 12700}}</wp:posOffset></wp:positionV>
                <wp:extent cx="6858000" cy="330200"/>
                <wp:{{wrap}}{{(wrap == "wrapSquare" ? " wrapText=\"bothSides\"" : "")}}/>
                <wp:docPr id="{{id}}" name="Section heading"/>
                <a:graphic><a:graphicData uri="{{OoxNamespaces.WordprocessingShapeNamespace}}">
                  <wps:wsp><wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="305080"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>
                    <wps:txbx><w:txbxContent><w:p><w:pPr>{{spacing}}</w:pPr><w:r><w:t>{{label}}</w:t></w:r></w:p></w:txbxContent></wps:txbx>
                    <wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"><a:noAutofit/></wps:bodyPr>
                  </wps:wsp>
                </a:graphicData></a:graphic>
              </wp:anchor>
            </w:drawing></w:r>
            """;
    }

    public static void DocxFittingParagraphSquarePictureClearsFollowingText()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement paragraph = document.Descendants(w + "p").Single();
        XElement anchor = paragraph.Descendants(wp + "anchor").Single();
        XElement drawingRun = paragraph.Element(w + "r")!;
        XElement wrap = anchor.Element(wp + "wrapSquare")!;
        anchor.Element(wp + "positionH")!.ReplaceWith(Position("positionH", "margin", 0));
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 380 * 12700), new XAttribute("cy", 100 * 12700));
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        var size = document.Descendants(w + "pgSz").Single();
        size.ReplaceAttributes(new XAttribute(w + "w", 10000), new XAttribute(w + "h", 10000));
        var margins = document.Descendants(w + "pgMar").Single();
        foreach (string edge in new[] { "top", "right", "bottom", "left" }) margins.SetAttributeValue(w + edge, 1200);
        var lines = new XElement(w + "r");
        for (int line = 1; line <= 5; line++)
        {
            if (line > 1) lines.Add(new XElement(w + "br"));
            lines.Add(new XElement(w + "t", $"Anchor line {line}"));
        }
        paragraph.AddFirst(Spacing());
        paragraph.Add(lines);
        var following = new XElement(w + "p", Spacing(), new XElement(w + "r", new XElement(w + "t", "After anchor")));
        paragraph.AddAfterSelf(following);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        foreach (int behind in new[] { 0, 1 })
        {
            anchor.SetAttributeValue("behindDoc", behind);
            PdfPage fixedFrame = Paint("wrapSquare", "page", 140);
            PdfPage overlay = Paint("wrapNone", "paragraph", 80);
            foreach (bool leading in new[] { true, false })
            {
                drawingRun.Remove();
                if (leading) lines.AddBeforeSelf(drawingRun);
                else lines.AddAfterSelf(drawingRun);
                PdfPage wrapped = Paint("wrapSquare", "paragraph", 80);
                var frame = PaintedFrame(wrapped);
                TestAssert.True(frame.SequenceEqual(new double[] { 380, 100, 60, 260 }),
                    "The picture's viewport stays at the authored paragraph offset.");
                TestAssert.Equal(fixedFrame.Content, wrapped.Content);
                TestAssert.True(FindLabel([wrapped], "After anchor").Y < frame[3] &&
                    FindLabel([overlay], "After anchor").Y > frame[3],
                    "The following line clears the full-width square picture only when wrapping is requested.");
                for (int line = 1; line <= 5; line++)
                    TestAssert.Equal(FindLabel([overlay], $"Anchor line {line}"), FindLabel([wrapped], $"Anchor line {line}"));
            }

            var otherDrawingRun = new XElement(drawingRun);
            XElement other = otherDrawingRun.Descendants(wp + "anchor").Single();
            other.Element(wp + "positionV")!.ReplaceWith(Position("positionV", "page", 60));
            other.Element(wp + "extent")!.SetAttributeValue("cy", 20 * 12700);
            var secondPage = new XElement(w + "p", new XElement(w + "pPr", new XElement(w + "pageBreakBefore")),
                otherDrawingRun, new XElement(w + "r", new XElement(w + "t", "Independent wrap")));
            following.AddAfterSelf(secondPage);
            var both = PaintPages("wrapSquare", "paragraph", 80);
            var fixedBoth = PaintPages("wrapSquare", "page", 140);
            TestAssert.Equal(2, both.Length);
            TestAssert.True(both.Select(page => page.Content).SequenceEqual(fixedBoth.Select(page => page.Content)),
                "A supported fixed wrap on another page does not disable the paragraph picture.");
            TestAssert.True(FindLabel(both, "Independent wrap").Y < PaintedFrame(both[1])[3],
                "The older fixed wrap still clears its own label.");
            secondPage.Remove();

            if (behind == 1)
            {
                TestAssert.Equal(fixedFrame.Content, Paint("wrapTight", "paragraph", 80, FullImageWrapPolygon(close: false)).Content);
                TestAssert.Equal(fixedFrame.Content, Paint("wrapThrough", "paragraph", 80, FullImageWrapPolygon()).Content);
                var inset = FullImageWrapPolygon();
                inset.Elements().ElementAt(2).SetAttributeValue("x", 10800);
                TestAssert.Equal(overlay.Content, Paint("wrapThrough", "paragraph", 80, inset).Content);
                var open = FullImageWrapPolygon();
                open.Elements().Last().SetAttributeValue("x", 21600);
                TestAssert.Equal(overlay.Content, Paint("wrapTight", "paragraph", 80, open).Content);

                // The new band fills the rest of page 1 and moves the second
                // drawing's source. The verified fixed wrap must survive.
                otherDrawingRun.Remove();
                anchor.Element(wp + "extent")!.SetAttributeValue("cy", 300 * 12700);
                TestAssert.Equal(2, FindLabel(PaintPages("wrapSquare", "paragraph", 80), "After anchor").Page);
                following.Add(otherDrawingRun);
                other.Element(wp + "positionV")!.ReplaceWith(Position("positionV", "page", 135));
                PdfPage existing = Paint("wrapNone", "paragraph", 80);
                TestAssert.True(FindLabel([existing], "After anchor").Y < 345d,
                    "The earlier supported wrap clears the label below its own rectangle.");
                TestAssert.Equal(existing.Content, Paint("wrapSquare", "paragraph", 80).Content);
                anchor.Element(wp + "extent")!.SetAttributeValue("cy", 100 * 12700);
                otherDrawingRun.Remove();
            }

            PdfPage Paint(string wrapName, string reference, int offset, XElement? polygon = null) =>
                PaintPages(wrapName, reference, offset, polygon).Single();

            PdfPage[] PaintPages(string wrapName, string reference, int offset, XElement? polygon = null)
            {
                anchor.Element(wp + "positionV")!.ReplaceWith(Position("positionV", reference, offset));
                wrap.Name = wp + wrapName;
                wrap.SetAttributeValue("wrapText", wrapName == "wrapNone" ? null : "bothSides");
                wrap.ReplaceNodes(polygon);
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry);
            }
        }

        XElement Position(string axis, string reference, int offset) =>
            new(wp + axis, new XAttribute("relativeFrom", reference), new XElement(wp + "posOffset", offset * 12700));

        XElement Spacing() => new(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "after", 0),
            new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "auto")));
    }

    private static XElement FullImageWrapPolygon(bool close = true)
    {
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        return new(wp + "wrapPolygon", Point("start", 0, 0), Point("lineTo", 0, 21600),
            Point("lineTo", 21600, 21600), Point("lineTo", 21600, 0), close ? Point("lineTo", 0, 0) : null);

        XElement Point(string name, int x, int y) => new(wp + name, new XAttribute("x", x), new XAttribute("y", y));
    }

    public static void DocxPageOffsetKeepsWrappedBodyPictureOnItsPage()
    {
        // Word 16.112 measured these placements on 792pt paper with a 100pt picture.
        var cases = new (string Wrap, double AuthoredTop, double ExpectedTop)[]
        {
            ("<wp:wrapSquare wrapText=\"bothSides\"/>", 830.8d, 692d),
            ("<wp:wrapTopAndBottom/>", 775.57d, 692d),
            ("<wp:wrapSquare wrapText=\"bothSides\"/>", -34.8d, 0d),
            ("<wp:wrapSquare wrapText=\"bothSides\"/>", 665.18d, 665.18d),
            ("<wp:wrapNone/>", 830.8d, 830.8d)
        };
        byte[] png = TestFixtures.CreateRgbPng(1, 1, [255, 0, 0]);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (wrap, authoredTop, expectedTop) in cases)
        {
            int offset = (int)Math.Round(authoredTop * 12700d);
            string input = TestFixtures.WriteDocxInlinePng($"""
                <w:p><w:r><w:drawing><wp:anchor behindDoc="0" layoutInCell="1" allowOverlap="0">
                  <wp:positionH relativeFrom="page"><wp:posOffset>{360 * 12700}</wp:posOffset></wp:positionH>
                  <wp:positionV relativeFrom="page"><wp:posOffset>{offset}</wp:posOffset></wp:positionV>
                  <wp:extent cx="1270000" cy="1270000"/>{wrap}
                  <wp:docPr id="1" name="Foreground picture"/>
                  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                    <pic:pic><pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill></pic:pic>
                  </a:graphicData></a:graphic>
                </wp:anchor></w:drawing></w:r><w:r><w:t>VISIBLE ANCHOR LABEL</w:t></w:r></w:p>
                """, png);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage page = Render(input, resolver, mode, geometry).Single();
                var frame = PaintedFrame(page);
                TestAssert.True(frame[0] == 100d && frame[1] == 100d && frame[2] == 360d &&
                    Math.Abs(frame[3] - (692d - expectedTop)) < .001d,
                    $"Expected {wrap} at page y={expectedTop} with its full extent. Got {792d - frame[3] - frame[1]}.");
                TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                    .Any(show => show.Text == "VISIBLE ANCHOR LABEL"), "The anchor paragraph's label must survive placement.");
            }
        }
    }

    public static void DocxFloatingWrapClearsTableWhenPictureReachesBottomMargin()
    {
        string[] labels = ["Merged source Alpha.", "Merged source Beta.", "Merged source Gamma.", "Merged source Delta.",
            "Peer source One.", "Peer source Two."];
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] wrapped = Convert(intersectsBody: true, "wrapTopAndBottom");
            PdfPage[] positioned = Convert(intersectsBody: true, "wrapTopAndBottom", pageBreak: true);
            TestAssert.True(wrapped.Length == 2, "The table must leave the page blocked by the foreground picture.");
            TestAssert.Equal(2, positioned.Length);
            TestAssert.Equal(0, TableText(wrapped[0]).Length);
            TestAssert.Equal(0, wrapped[1].Images.Count);
            TestAssert.True(PaintedFrame(positioned[0]).SequenceEqual(PaintedFrame(wrapped[0])),
                "The picture must stay on the page owned by its anchor.");
            var actual = TableText(wrapped[1]);
            var expected = TableText(positioned[1]);
            TestAssert.Equal(labels.Length, actual.Length);
            TestAssert.True(actual.All(show => show.X >= 108d) && actual.SequenceEqual(expected),
                "All table labels must use the destination page's mirrored margin.");

            PdfPage outside = Convert(intersectsBody: false, "wrapTopAndBottom").Single();
            PdfPage outsideControl = Convert(intersectsBody: false, "wrapNone").Single();
            TestAssert.Equal(labels.Length, TableText(outside).Length);
            TestAssert.Equal(outsideControl.Content, outside.Content);

            (string Text, double X)[] TableText(PdfPage page) =>
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                    .Where(show => labels.Contains(show.Text)).Select(show => (show.Text, show.X)).ToArray();

            PdfPage[] Convert(bool intersectsBody, string wrap, bool pageBreak = false)
            {
                string merged = string.Concat(labels.Take(4).Select(label => $"<w:p><w:r><w:t>{label}</w:t></w:r></w:p>"));
                string input = TestFixtures.WriteDocxInlinePng($"""
                    <w:p><w:r><w:drawing><wp:anchor behindDoc="0" layoutInCell="1" allowOverlap="0">
                      <wp:positionH relativeFrom="page"><wp:posOffset>{36 * 12700}</wp:posOffset></wp:positionH>
                      <wp:positionV relativeFrom="page"><wp:posOffset>{(intersectsBody ? 60 : 208) * 12700}</wp:posOffset></wp:positionV>
                      <wp:extent cx="{270 * 12700}" cy="{(intersectsBody ? 155 : 24) * 12700}"/>
                      <wp:{wrap}/><wp:docPr id="1" name="Foreground picture"/>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                        <pic:pic><pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill></pic:pic>
                      </a:graphicData></a:graphic>
                    </wp:anchor></w:drawing></w:r><w:r><w:t>THE OPENING LABEL</w:t></w:r></w:p>
                    {(pageBreak ? """<w:p><w:r><w:br w:type="page"/></w:r></w:p>""" : string.Empty)}
                    <w:tbl>
                      <w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
                      <w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid>
                      <w:tr>
                        <w:trPr><w:trHeight w:val="500" w:hRule="atLeast"/></w:trPr>
                        <w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr>{merged}</w:tc>
                        <w:tc><w:p><w:r><w:t>{labels[4]}</w:t></w:r></w:p></w:tc>
                      </w:tr>
                      <w:tr>
                        <w:trPr><w:trHeight w:val="500" w:hRule="atLeast"/></w:trPr>
                        <w:tc><w:tcPr><w:tcW w:w="3600" w:type="dxa"/><w:vMerge/></w:tcPr><w:p/></w:tc>
                        <w:tc><w:p><w:r><w:t>{labels[5]}</w:t></w:r></w:p></w:tc>
                      </w:tr>
                    </w:tbl>
                    """, TestFixtures.CreateRgbPng(1, 1, [255, 0, 0]));
                var parts = ReadParts(input);
                XNamespace w = OoxNamespaces.WordprocessingNamespace;
                var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
                XElement section = document.Descendants(w + "sectPr").Single();
                section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 4800);
                section.Add(new XElement(w + "pgMar", new XAttribute(w + "top", 720), new XAttribute(w + "bottom", 720),
                    new XAttribute(w + "left", 720), new XAttribute(w + "right", 2160)));
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                parts["word/settings.xml"] = TestFixtures.Utf8($"""<w:settings xmlns:w="{w}"><w:mirrorMargins/></w:settings>""");
                AddPackageElement("word/_rels/document.xml.rels", new XElement("Relationship",
                    new XAttribute("Id", "rIdSettings"), new XAttribute("Target", "settings.xml"),
                    new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings")));
                AddPackageElement("[Content_Types].xml", new XElement("Override", new XAttribute("PartName", "/word/settings.xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml")));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry);

                void AddPackageElement(string name, XElement item)
                {
                    var root = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[name]));
                    item.Name = root.Name.Namespace + item.Name.LocalName;
                    root.Add(item);
                    parts[name] = TestFixtures.Utf8(root.ToString(SaveOptions.DisableFormatting));
                }
            }
        }
    }

    public static void DocxCellPictureBandsFollowRowFragments()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement body = document.Descendants(w + "body").Single();
        XElement section = body.Element(w + "sectPr")!;
        section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 4400);
        string[] edges = ["top", "right", "bottom", "left"];
        foreach (string edge in edges) section.Element(w + "pgMar")!.SetAttributeValue(w + edge, 720);
        var template = new XElement(body.Descendants(wp + "anchor").Single());
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) template.SetAttributeValue(edge, 0);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (bool leading in new[] { false, true })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var actual = Render(Write(leading, positioned: false), resolver, OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, diagnostics.Add);
            var expected = Render(Write(leading, positioned: true), resolver, OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            TestAssert.Equal(2, expected.Length);
            TestAssert.Equal(expected.Length, actual.Length);
            int imagePage = leading ? 1 : 0;
            TestAssert.Equal(1, actual[imagePage].Images.Count);
            TestAssert.Equal(0, actual[1 - imagePage].Images.Count);
            TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "Both anchor locations should keep their placed image.");
            for (int page = 0; page < actual.Length; page++)
                TestAssert.Equal(expected[page].Content, actual[page].Content);
        }

        string Write(bool leading, bool positioned)
        {
            XElement anchor = new(template);
            anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 40 * 12700), new XAttribute("cy", 16 * 12700));
            Position(anchor, "positionH", positioned ? "page" : "character", positioned ? 36 : 0);
            Position(anchor, "positionV", positioned ? "page" : "line", positioned ? 60 : 0);
            var wrap = new XElement(wp + (positioned ? "wrapNone" : "wrapTopAndBottom"));
            anchor.Element(wp + "wrapSquare")!.ReplaceWith(wrap);
            wrap.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", 1), new XAttribute("name", "Fragment picture")));
            var cell = new XElement(w + "tc", new XElement(w + "tcPr", TableWidth("tcW")));
            if (leading) AddWitnesses(cell);
            cell.Add(Paragraph(0, Run("FIRST CELL")),
                Paragraph(positioned ? 320 : 0, new XElement(w + "r", new XElement(w + "drawing", anchor)), Run("ANCHOR LINE")),
                Paragraph(0, Run("AFTER ANCHOR")), Paragraph(0, Run("LAST CELL")));
            if (!leading) AddWitnesses(cell);
            var margins = new XElement(w + "tblCellMar", edges.Select(edge => new XElement(w + edge,
                new XAttribute(w + "w", 0), new XAttribute(w + "type", "dxa"))));
            var table = new XElement(w + "tbl", new XElement(w + "tblPr", TableWidth("tblW"),
                    new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")), margins),
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 9600))),
                new XElement(w + "tr", cell));
            body.ReplaceNodes(table, section);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }

        XElement Paragraph(int before, params XElement[] runs) => new(w + "p", new XElement(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "before", before), new XAttribute(w + "after", 0),
            new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact"))), runs);
        XElement Run(string text) => new(w + "r", new XElement(w + "t", text));
        XElement TableWidth(string localName) => new(w + localName, new XAttribute(w + "w", 9600), new XAttribute(w + "type", "dxa"));
        void Position(XElement anchor, string name, string relative, int offset) =>
            anchor.Element(wp + name)!.ReplaceWith(new XElement(wp + name,
                new XAttribute("relativeFrom", relative), new XElement(wp + "posOffset", offset * 12700)));
        void AddWitnesses(XElement cell)
        {
            for (int line = 1; line <= 6; line++) cell.Add(Paragraph(0, Run($"WITNESS {line}")));
        }
    }

    public static void DocxOversizedPictureLinesPaginateWithWidowControl()
    {
        const double pictureWidth = 200d;
        const double pictureX = 174.83d;
        const double topMargin = 70.85d;
        const double bottomMargin = 56.7d;
        const double tolerance = 0.02d;
        var seed = CreateDocument();
        var parts = ReadParts(seed);
        File.Delete(seed);
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement body = document.Descendants(w + "body").Single();
        XElement section = body.Element(w + "sectPr")!;
        XElement graphic = new(body.Descendants(a + "graphic").Single());
        section.Element(w + "pgSz")!.ReplaceAttributes(new XAttribute(w + "w", 11906), new XAttribute(w + "h", 16838));
        var margins = section.Element(w + "pgMar")!;
        foreach (string edge in new[] { "top", "left", "right" })
            margins.SetAttributeValue(w + edge, 1417);
        margins.SetAttributeValue(w + "bottom", 1134);
        margins.SetAttributeValue(w + "header", 708);
        margins.SetAttributeValue(w + "footer", 708);

        XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        AddPartElement("word/_rels/document.xml.rels", new XElement(rel + "Relationship",
            new XAttribute("Id", "rIdSettings"), new XAttribute("Target", "settings.xml"),
            new XAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings")));
        AddPartElement("[Content_Types].xml", new XElement(ct + "Override", new XAttribute("PartName", "/word/settings.xml"),
            new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml")));
        parts["word/settings.xml"] = TestFixtures.Utf8(new XElement(w + "settings", new XElement(w + "compat",
            new XElement(w + "compatSetting", new XAttribute(w + "name", "compatibilityMode"),
                new XAttribute(w + "uri", "http://schemas.microsoft.com/office/word"), new XAttribute(w + "val", 15))))
            .ToString(SaveOptions.DisableFormatting));

        var noFont = new EmptyProgramResolver();
        IFontResolver[] bothResolvers = [new PortableRenderingTests.PinnedResolver(), noFont];
        foreach (var (leading, suffix, expected, widow) in new (int, int[], int[][], bool)[]
        {
            (600, [400, 400], [[600], [400], [400]], false),
            (600, [400, 400], [[600], [400], [400]], true),
            (600, [400, 400, 50], [[600], [400], [400, 50]], false),
            (600, [400, 400, 50], [[600], [400], [400, 50]], true),
            (600, [200, 200, 200, 200], [[600], [200, 200], [200, 200]], true),
            // A short sole picture keeps its intrinsic block placement when no font is available.
            (8, [], [[8]], true)
        })
        {
            XElement Paragraph(int[] heights, int firstId) => new(w + "p",
                new XElement(w + "pPr", new XElement(w + "widowControl", new XAttribute(w + "val", widow ? 1 : 0)),
                    new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                        new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "auto"))),
                heights.Select((height, index) => new XElement(w + "r", new XElement(w + "drawing",
                    new XElement(wp + "inline",
                        new XElement(wp + "extent", new XAttribute("cx", pictureWidth * 12700), new XAttribute("cy", height * 12700)),
                        new XElement(wp + "docPr", new XAttribute("id", firstId + index), new XAttribute("name", "Row picture")),
                        new XElement(graphic))))));

            XElement[] paragraphs = suffix.Length == 0
                ? [Paragraph([leading], 1)]
                : [Paragraph([leading], 1), Paragraph(suffix, 2)];
            var table = new XElement(w + "tbl",
                new XElement(w + "tblPr", Width("tblW", 9040), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
                new XElement(w + "tblGrid", new[] { 2070, 4900, 2070 }
                    .Select(width => new XElement(w + "gridCol", new XAttribute(w + "w", width)))),
                new XElement(w + "tr", Cell(2070, new XElement(w + "p")),
                    Cell(4900, paragraphs), Cell(2070, new XElement(w + "p"))));
            body.ReplaceNodes(table, section);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            string input = TestFixtures.WriteTempPackage(".docx", parts);
            try
            {
                IFontResolver[] resolvers = suffix.Length == 0 ? [noFont] : bothResolvers;
                foreach (IFontResolver resolver in resolvers)
                foreach (var (mode, geometry) in Views())
                {
                    var diagnostics = new List<OoxPdfDiagnostic>();
                    var pages = Render(input, resolver, mode, geometry, diagnostics.Add);
                    string context = $"{resolver.GetType().Name}, widow={widow}, leading={leading}, suffix={string.Join(",", suffix)}, {mode}/{geometry}";
                    TestAssert.True(pages.Length == expected.Length,
                        $"Picture lines should occupy {expected.Length} physical pages, saw {pages.Length}. {context}");
                    TestAssert.True(diagnostics.Count == 0,
                        $"All pictures should render without warnings. {context}: {string.Join(", ", diagnostics.Select(d => d.Id))}");
                    for (int pageIndex = 0; pageIndex < pages.Length; pageIndex++)
                    {
                        PdfPage page = pages[pageIndex];
                        if (ReferenceEquals(resolver, noFont)) TestAssert.Equal(0, page.Fonts.Count);
                        var operations = page.Images.Select(image => "/" + image.ResourceName + " Do").ToHashSet(StringComparer.Ordinal);
                        var pictures = DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                            .Where(frame => operations.Contains(frame.Block)).ToArray();
                        TestAssert.Equal(expected[pageIndex].Length, pictures.Length);
                        double top = page.Height - topMargin;
                        for (int index = 0; index < pictures.Length; index++)
                        {
                            var (matrix, clip) = (pictures[index].Transform, pictures[index].Clip);
                            double height = expected[pageIndex][index];
                            double bottom = top - height;
                            TestAssert.True(Math.Abs(matrix.M11 - pictureWidth) < tolerance && Math.Abs(matrix.M22 - height) < tolerance &&
                                Math.Abs(matrix.M31 - pictureX) < tolerance && Math.Abs(matrix.M32 - bottom) < tolerance,
                                $"Page {pageIndex + 1} image {index + 1} must paint at its assigned size and position. {context}");
                            TestAssert.True(clip.X <= pictureX + tolerance && clip.Y <= bottom + tolerance &&
                                clip.X + clip.Width >= pictureX + pictureWidth - tolerance && clip.Y + clip.Height >= top - tolerance &&
                                bottom >= bottomMargin - tolerance,
                                $"Page {pageIndex + 1} image {index + 1} must fit inside the physical page and the cell clip. {context}");
                            top = bottom;
                        }
                    }
                }
            }
            finally { File.Delete(input); }
        }

        XElement Width(string name, int width) =>
            new(w + name, new XAttribute(w + "w", width), new XAttribute(w + "type", "dxa"));
        XElement Cell(int width, params XElement[] paragraphs) =>
            new(w + "tc", new XElement(w + "tcPr", Width("tcW", width)), paragraphs);
        void AddPartElement(string name, XElement item)
        {
            var xml = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[name]));
            xml.Add(item);
            parts[name] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
        }
    }

    public static void DocxScaledCellPicturesStayWithTheFirstFragmentWhenTheirLineMoves()
    {
        const string uri = "https://example.invalid/split-cell-picture";
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement body = document.Descendants(w + "body").Single();
        XElement section = body.Element(w + "sectPr")!;
        section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 4400);
        string[] edges = ["top", "bottom", "left", "right"];
        foreach (string edge in edges) section.Element(w + "pgMar")!.SetAttributeValue(w + edge, 720);

        XElement template = body.Descendants(wp + "anchor").Single();
        XElement first = Anchor(id: 1, offset: 0), second = Anchor(id: 2, offset: 40);
        var line = Paragraph(new XElement(w + "r", new XElement(w + "t", "THE PRIOR SOURCE LINE"),
                new XElement(w + "br", new XAttribute(w + "type", "textWrapping"))),
            new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "vanish", new XAttribute(w + "val", false))),
                Inline(20), Inline(24), new XElement(w + "drawing", first), new XElement(w + "drawing", second)),
            Run("THE OPENING LABEL"), Break(), Run("THE COVERED LABEL"), Break(), Run("THE SECOND LABEL"));
        line.Element(w + "pPr")!.Add(new XElement(w + "widowControl", new XAttribute(w + "val", 0)));
        var margins = new XElement(w + "tblCellMar", edges.Select(edge => Width(edge, 0)));
        var table = new XElement(w + "tbl",
            new XElement(w + "tblPr", Width("tblW", 9600), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")), margins),
            new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 6600)),
                new XElement(w + "gridCol", new XAttribute(w + "w", 3000))),
            new XElement(w + "tr", new XElement(w + "trPr", new XElement(w + "tblHeader")),
                new XElement(w + "tc", Paragraph(Run("REPEATED HEADING"))), new XElement(w + "tc", Paragraph(Run("SECOND COLUMN")))),
            new XElement(w + "tr",
                new XElement(w + "tc", new XElement(w + "tcPr", Width("tcW", 6600)), line,
                    Enumerable.Range(1, 6).Select(i => Paragraph(Run($"CONTINUATION WITNESS {i}")))),
                new XElement(w + "tc", new XElement(w + "tcPr", Width("tcW", 3000)),
                    new XElement(w + "p", Run("NEIGHBOR CELL FIRST")), new XElement(w + "p", Run("NEIGHBOR CELL SECOND")))));
        body.ReplaceNodes(table, section);
        AddPrintedCommentAfter(table, parts);
        const string relationshipsPart = "word/_rels/document.xml.rels";
        var relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[relationshipsPart]));
        relationships.Add(new XElement(relationships.Name.Namespace + "Relationship", new XAttribute("Id", "rIdLink"),
            new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        parts[relationshipsPart] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));

        var control = Convert();
        first.Element(wp + "wrapNone")!.Name = wp + "wrapTopAndBottom";
        second.Element(wp + "wrapNone")!.Name = wp + "wrapTopAndBottom";
        var diagnostics = new List<OoxPdfDiagnostic>();
        var wrapped = Convert(diagnostics.Add);
        TestAssert.Equal(4, wrapped.Length);
        TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_COMMENTS") &&
            diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"), "The Review lane keeps both wrapped pictures.");
        var links = wrapped[0].Annotations.Where(link => link.Uri == uri).ToArray();
        TestAssert.Equal(2, links.Length);
        TestAssert.True(links.SequenceEqual(control[0].Annotations.Where(link => link.Uri == uri)),
            "The images keep the original scaled link rectangles.");
        TestAssert.True(links.All(link => link.Width is > 0d and < 40d) &&
            wrapped.Skip(1).All(page => page.Annotations.All(link => link.Uri != uri)), "Both pictures belong to page one.");
        var frames = wrapped[0].Images.Select(image => PaintedFrame(wrapped[0], image)).ToArray();
        TestAssert.Equal(2, frames.Length);
        TestAssert.True(links.All(link => frames.Any(frame => new[] { link.Width, link.Height, link.X, link.Y }
            .Zip(frame, (rectangle, image) => Math.Abs(rectangle - image) < .003).All(near => near))),
            "Each retained link covers a painted picture.");
        var words = wrapped.Select(page => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).Select(show => show.Text))).ToArray();
        TestAssert.True(words.All(page => page.Contains("REPEATED HEADING", StringComparison.Ordinal)) &&
            words[0].Contains("THE PRIOR SOURCE LINE", StringComparison.Ordinal) &&
            words[1].Contains("THE OPENING LABEL", StringComparison.Ordinal) &&
            !words[0].Contains("THE OPENING LABEL", StringComparison.Ordinal), "The anchoring line continues on page two.");
        TestAssert.True(Enumerable.Range(1, 6).All(i => words.Count(page => page.Contains($"CONTINUATION WITNESS {i}", StringComparison.Ordinal)) == 1),
            "The later fragments retain all source witnesses.");

        XElement Anchor(int id, int offset)
        {
            var anchor = new XElement(template);
            foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
            anchor.SetAttributeValue("relativeHeight", id);
            anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 40 * 12700), new XAttribute("cy", 16 * 12700));
            anchor.Element(wp + "positionH")!.ReplaceWith(Position("positionH", "character", 0));
            anchor.Element(wp + "positionV")!.ReplaceWith(Position("positionV", "line", offset));
            anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"),
                new XElement(wp + "docPr", new XAttribute("id", id), new XAttribute("name", "Fragment picture"),
                    new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdLink"))));
            return anchor;
        }

        XElement Inline(int width) => new(w + "drawing", new XElement(wp + "inline",
            new XElement(wp + "extent", new XAttribute("cx", width * 12700), new XAttribute("cy", 12 * 12700)),
            new XElement(wp + "docPr", new XAttribute("id", width), new XAttribute("name", "Inline picture")),
            new XElement(template.Element(a + "graphic")!)));
        XElement Position(string axis, string frame, int offset) =>
            new(wp + axis, new XAttribute("relativeFrom", frame), new XElement(wp + "posOffset", offset * 12700));
        XElement Width(string name, int twips) => new(w + name, new XAttribute(w + "w", twips), new XAttribute(w + "type", "dxa"));
        XElement Paragraph(params XElement[] runs) => new(w + "p", new XElement(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
            new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact"))), runs);
        XElement Run(string value) => new(w + "r", new XElement(w + "t", value));
        XElement Break() => new(w + "r", new XElement(w + "br"));

        PdfPage[] Convert(Action<OoxPdfDiagnostic>? diagnosticSink = null)
        {
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
                OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, diagnosticSink);
        }
    }

    public static void DocxRepeatedHeadingPicturesUseEachAdmittedColumn()
    {
        const string uri = "https://example.invalid/repeated-heading-picture";
        var source = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string relationshipsPart = "word/_rels/document.xml.rels";
        var relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(source[relationshipsPart]));
        relationships.Add(new XElement(relationships.Name.Namespace + "Relationship", new XAttribute("Id", "rIdLink"),
            new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        source[relationshipsPart] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (columns, scaled) in new[] { (false, false), (true, false), (false, true) })
        {
            var expected = Convert(columns, inline: true, scaled: scaled);
            foreach (bool wrapped in new[] { false, true })
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var actual = Convert(columns, inline: false, wrapped, diagnostics.Add, scaled);
                TestAssert.Equal(expected.Length, actual.Length);
                TestAssert.True(actual.Length > 1, "The table must cross physical pages.");
                TestAssert.True(diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                    "Every admitted heading positions its drawing.");
                TestAssert.Equal(wrapped, diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_CELL_PICTURE_WRAP"));
                TestAssert.Equal(scaled, diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_COMMENTS"));
                for (int page = 0; page < actual.Length; page++)
                {
                    var links = actual[page].Annotations.Where(link => link.Uri == uri).OrderBy(link => link.X).ToArray();
                    var control = expected[page].Annotations.Where(link => link.Uri == uri).OrderBy(link => link.X).ToArray();
                    TestAssert.Equal(control.Length, links.Length);
                    TestAssert.True(links.Length != 0, "Every admitted heading retains the linked rectangle.");
                    if (!scaled)
                        TestAssert.True(links.SequenceEqual(control), "The rects match the tab-positioned picture.");
                    else
                        TestAssert.True(links.All(link => link.Width is > 0d and < 20d), "Review scales the retained images.");
                    var paints = actual[page].Images.Select(image => PaintedFrame(actual[page], image)).OrderBy(frame => frame[2]).ToArray();
                    TestAssert.Equal(links.Length, paints.Length);
                    for (int index = 0; index < links.Length; index++)
                    {
                        var link = links[index];
                        TestAssert.True(new[] { link.Width, link.Height, link.X, link.Y }.Zip(paints[index],
                            (rectangle, image) => Math.Abs(rectangle - image) < .003).All(near => near),
                            "Each heading link follows the painted image.");
                    }
                }
                if (columns)
                    TestAssert.Equal(2, actual[0].Annotations.Count(link => link.Uri == uri));
            }
        }

        PdfPage[] Convert(bool columns, bool inline, bool wrapped = false, Action<OoxPdfDiagnostic>? sink = null, bool scaled = false)
        {
            var parts = new Dictionary<string, byte[]>(source);
            var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
            XElement body = document.Descendants(w + "body").Single();
            XElement section = body.Element(w + "sectPr")!;
            section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 4400);
            string[] edges = ["top", "bottom", "left", "right"];
            foreach (string edge in edges) section.Element(w + "pgMar")!.SetAttributeValue(w + edge, 720);
            if (columns) section.Add(new XElement(w + "cols", new XAttribute(w + "num", 2), new XAttribute(w + "space", 480)));
            XElement anchor = body.Descendants(wp + "anchor").Single();
            foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
            anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 20 * 12700), new XAttribute("cy", 12 * 12700));
            anchor.Element(wp + "positionH")!.ReplaceWith(Position("positionH", "character", 100 * 12700));
            anchor.Element(wp + "positionV")!.ReplaceWith(Position("positionV", "line", 91440));
            anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + (wrapped ? "wrapTopAndBottom" : "wrapNone")),
                new XElement(wp + "docPr", new XAttribute("id", 1), new XAttribute("name", "Heading picture"),
                    new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdLink"))));
            XElement picture = inline ? new XElement(wp + "inline", anchor.Element(wp + "extent"), anchor.Element(wp + "docPr"),
                anchor.Element(a + "graphic")) : new XElement(anchor);
            var run = new XElement(w + "r", new XElement(w + "drawing", picture));
            var heading = Paragraph("HEADING");
            if (inline)
            {
                heading.Element(w + "pPr")!.Add(new XElement(w + "tabs", new XElement(w + "tab",
                    new XAttribute(w + "val", "left"), new XAttribute(w + "pos", 2000))));
                heading.Add(new XElement(w + "r", new XElement(w + "tab")), run);
            }
            else heading.Element(w + "pPr")!.AddAfterSelf(run);
            var table = new XElement(w + "tbl",
                new XElement(w + "tblPr", Width("tblW", 3000), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")),
                    new XElement(w + "tblCellMar", edges.Select(edge => Width(edge, 0)))),
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 3000))),
                new XElement(w + "tr", new XElement(w + "trPr", new XElement(w + "tblHeader")), new XElement(w + "tc", heading)),
                new XElement(w + "tr", new XElement(w + "tc", Enumerable.Range(1, 15).Select(line => Paragraph($"BODY {line}")))));
            body.ReplaceNodes(table, section);
            if (scaled) AddPrintedCommentAfter(table, parts);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver,
                scaled ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final,
                scaled ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, sink);
        }

        XElement Position(string axis, string frame, int emu) =>
            new(wp + axis, new XAttribute("relativeFrom", frame), new XElement(wp + "posOffset", emu));
        XElement Width(string name, int twips) => new(w + name, new XAttribute(w + "w", twips), new XAttribute(w + "type", "dxa"));
        XElement Paragraph(string text) => new(w + "p", new XElement(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "before", 0), new XAttribute(w + "after", 0), new XAttribute(w + "line", 480),
            new XAttribute(w + "lineRule", "exact"))), new XElement(w + "r", new XElement(w + "t", text)));
    }

    public static void DocxRepeatedHeadingTextBoxKeepsItsSourcePageField()
    {
        const string spacing = """<w:pPr><w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="exact"/></w:pPr>""";
        string bodyRows = string.Concat(Enumerable.Range(1, 15).Select(line => $"<w:p>{spacing}<w:r><w:t>BODY {line}</w:t></w:r></w:p>"));
        string input = TestFixtures.WriteDocxInlinePng($"""
            <w:p><w:r><w:t>PRECEDING BODY PAGE</w:t><w:br w:type="page"/></w:r></w:p>
            <w:tbl>
              <w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
              <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p>{spacing}
                <w:r><w:drawing><wp:anchor layoutInCell="1" allowOverlap="1">
                  <wp:positionH relativeFrom="character"><wp:posOffset>1270000</wp:posOffset></wp:positionH>
                  <wp:positionV relativeFrom="line"><wp:posOffset>91440</wp:posOffset></wp:positionV>
                  <wp:extent cx="1041400" cy="241300"/><wp:wrapNone/><wp:docPr id="1" name="Heading key"/>
                  <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                    <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                      <wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1041400" cy="241300"/></a:xfrm></wps:spPr>
                      <wps:txbx><w:txbxContent><w:p>
                        <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
                        <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">BOX KEY </w:t></w:r>
                        <w:fldSimple w:instr=" PAGE "><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>99</w:t></w:r></w:fldSimple>
                      </w:p></w:txbxContent></wps:txbx>
                      <wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>
                    </wps:wsp>
                  </a:graphicData></a:graphic>
                </wp:anchor></w:drawing></w:r>
                <w:r><w:t>HEADING</w:t></w:r>
              </w:p></w:tc></w:tr>
              <w:tr><w:tc>{bodyRows}</w:tc></w:tr>
            </w:tbl>
            """, TestFixtures.CreateRgbPng(1, 1, [255, 0, 0]));
        var parts = ReadParts(input);
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement section = document.Descendants(w + "sectPr").Single();
        section.Element(w + "pgSz")!.SetAttributeValue(w + "h", 4400);
        section.Add(new XElement(w + "pgMar", new[] { "top", "bottom", "left", "right" }
            .Select(edge => new XAttribute(w + edge, 720))));
        parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
        string fixture = TestFixtures.WriteTempPackage(".docx", parts);
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var pages = Render(fixture, resolver, mode, geometry, diagnostics.Add);
            TestAssert.Equal(4, pages.Length);
            TestAssert.Equal(0, diagnostics.Count);
            var text = pages.Select(page => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).Select(show => show.Text))).ToArray();
            TestAssert.True(text[0].Contains("PRECEDING BODY PAGE", StringComparison.Ordinal) &&
                !text[0].Contains("BOX KEY", StringComparison.Ordinal), "The prefix page does not own the table heading.");
            TestAssert.True(text.Skip(1).All(page => page.Contains("HEADING", StringComparison.Ordinal) &&
                page.Contains("BOX KEY 2", StringComparison.Ordinal)), "The repeated drawing keeps its measured source PAGE value.");
        }
    }

    public static void DocxStockBodyVmlTextboxKeepsRelativeFrameAndMark()
    {
        const string noteText = "NOTE ALPHA BETA GAMMA DELTA";
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace v = OoxNamespaces.VmlNamespace;
        XNamespace w10 = "urn:schemas-microsoft-com:office:word";
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement preceding = document.Descendants(w + "p").Single();
        preceding.ReplaceNodes(new XElement(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", 0),
            new XAttribute(w + "after", 0), new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "exact"))),
            new XElement(w + "r", new XElement(w + "t", "FIRST"), new XElement(w + "br"),
                new XElement(w + "t", "PENULTIMATE"), new XElement(w + "br"), new XElement(w + "t", "TERMINAL")));
        XElement mark = new(w + "p");
        XElement following = new(w + "p", new XElement(w + "r", new XElement(w + "t", "FOLLOWING")));
        preceding.AddAfterSelf(mark, following);
        XElement pict = XElement.Parse("""
            <w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"
                    xmlns:w10="urn:schemas-microsoft-com:office:word">
              <v:shapetype id="LocalNote" o:spt="202" coordsize="21600,21600" path="m,l,21600r21600,l21600,xe">
                <v:stroke joinstyle="miter"/>
                <v:path gradientshapeok="t" o:connecttype="rect"/>
              </v:shapetype>
              <v:shape type="#LocalNote" style="width:150pt;height:52pt;margin-top:0;margin-left:0;position:absolute;z-index:7" fillcolor="#E8F0FA">
                <v:textbox><w:txbxContent><w:p><w:r><w:t/></w:r></w:p></w:txbxContent></v:textbox>
                <w10:wrap type="topAndBottom"/>
              </v:shape>
            </w:pict>
            """);
        pict.Descendants(w + "t").Single().Value = noteText;
        XElement shape = pict.Element(v + "shape")!;
        XElement box = shape.Element(v + "textbox")!;
        XElement wrap = shape.Element(w10 + "wrap")!;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage empty = Paint(mode, geometry);
            var originalLines = Lines(empty);
            var run = new XElement(w + "r", pict);
            mark.Add(run);
            PdfPage placed = Paint(mode, geometry);
            foreach (var wrapper in new[]
            {
                new XElement(w + "sdt", new XElement(w + "sdtContent")),
                new XElement(w + "customXml", new XAttribute(w + "element", "noteOwner"))
            })
            {
                mark.AddBeforeSelf(wrapper);
                mark.Remove();
                (wrapper.Element(w + "sdtContent") ?? wrapper).Add(mark);
                TestAssert.Equal(placed.Content, Paint(mode, geometry).Content);
                mark.Remove();
                wrapper.ReplaceWith(mark);
                run.ReplaceWith(wrapper);
                XElement payload = wrapper.Element(w + "sdtContent") ?? wrapper;
                payload.Add(run);
                TestAssert.Equal(placed.Content, Paint(mode, geometry).Content);
                XElement extra = new(w + "r", new XElement(w + "t", "MORE TEXT"));
                payload.Add(extra);
                PdfPage mixed = Paint(mode, geometry);
                TestAssert.True(!mixed.Content.Contains("0.91 0.941 0.98 rg", StringComparison.Ordinal) &&
                    Lines(mixed).Any(line => line.Text.Contains("MORE TEXT", StringComparison.Ordinal)),
                    "A second authored run keeps the text and the conservative textbox fallback.");
                extra.Remove();
                run.Remove();
                wrapper.ReplaceWith(run);
            }
            foreach (XElement owner in new[] { run, box })
            {
                var declaration = new XAttribute(XNamespace.Xmlns + "unused", "urn:lokad:unused");
                owner.Add(declaration);
                TestAssert.Equal(placed.Content, Paint(mode, geometry).Content);
                declaration.Remove();
            }
            wrap.SetAttributeValue("anchorx", "text");
            wrap.SetAttributeValue("anchory", "text");
            TestAssert.Equal(placed.Content, Paint(mode, geometry).Content);
            wrap.SetAttributeValue("anchorx", null);
            wrap.SetAttributeValue("anchory", null);
            var paintedFrame = Regex.Match(placed.Content,
                @"0\.91 0\.941 0\.98 rg\s+([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re f");
            TestAssert.True(paintedFrame.Success, "The stock floating note paints its solid rectangular backing.");
            var (x, y, width, height) = (Number(1), Number(2), Number(3), Number(4));
            TestAssert.Equal((72d, 150d, 52d), (x, width, height));
            var lines = Lines(placed);
            TestAssert.Equal(originalLines.Single(line => line.Text == "PENULTIMATE"),
                lines.Single(line => line.Text == "PENULTIMATE"));
            var terminal = lines.Single(line => line.Text == "TERMINAL");
            var next = lines.Single(line => line.Text == "FOLLOWING");
            TestAssert.True(terminal.Y < y && next.Y < terminal.Y &&
                lines.Single(line => line.Text == "PENULTIMATE").Y > y + height,
                "Only the preceding terminal line clears below the box. The next paragraph follows it.");
            TestAssert.True(Math.Abs((terminal.Y - next.Y) -
                (originalLines.Single(line => line.Text == "TERMINAL").Y - originalLines.Single(line => line.Text == "FOLLOWING").Y)) < .001d,
                "The glyphless owner keeps its original line advance below the preceding source line.");
            var note = lines.Where(line => line.X > x).ToArray();
            TestAssert.Equal(noteText, string.Join(" ", note.Select(line => line.Text.Trim())));
            TestAssert.Equal(2, note.Length);
            TestAssert.True(note.All(line => line.Y > y && line.Y < y + height), "Both note lines paint inside their own viewport.");

            var style = shape.Attribute("style")!;
            string stock = style.Value;
            style.Value = stock.Replace("height:52pt", "height:800pt", StringComparison.Ordinal);
            PdfPage rejected = Paint(mode, geometry);
            wrap.SetAttributeValue("anchorx", "page");
            PdfPage unsupported = Paint(mode, geometry);
            TestAssert.Equal(unsupported.Content, rejected.Content);
            TestAssert.Equal(noteText, Lines(rejected).Single(line => line.Text == noteText).Text);
            TestAssert.True(!rejected.Content.Contains("0.91 0.941 0.98 rg", StringComparison.Ordinal),
                "A rejected box keeps its original flattened text without painting an unchecked foreground frame.");
            wrap.SetAttributeValue("anchorx", null);
            style.Value = stock;
            run.Remove();
            pict.Remove();

            double Number(int index) => double.Parse(paintedFrame.Groups[index].Value, CultureInfo.InvariantCulture);
        }

        PdfPage Paint(OoxPdfDocxMarkupMode mode, OoxPdfDocxMarkupGeometryMode geometry)
        {
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry).Single();
        }

        static (string Text, double X, double Y)[] Lines(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Where(show => !string.IsNullOrWhiteSpace(show.Text)).Select(show => (show.Text.Trim(), show.X, show.Y)).ToArray();
    }

    public static void DocxCanonicalVmlInlineArrowPaintsBeforeItsLabel()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace v = OoxNamespaces.VmlNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement paragraph = document.Descendants(w + "p").Single();
        XElement pict = XElement.Parse("""
            <w:pict xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                    xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">
              <v:shapetype id="ArrowLocalType" o:spt="13" coordsize="21600,21600" adj="16200,5400"
                           path="m@0,l@0@1,0@1,0@2@0@2@0,21600,21600,10800xe">
                <v:stroke joinstyle="miter"/>
                <v:formulas>
                  <v:f eqn="val #0"/><v:f eqn="val #1"/><v:f eqn="sum height 0 #1"/>
                  <v:f eqn="sum 10800 0 #1"/><v:f eqn="sum width 0 #0"/>
                  <v:f eqn="prod @4 @3 10800"/><v:f eqn="sum width 0 @5"/>
                </v:formulas>
                <v:path o:connecttype="custom"/>
                <v:handles><v:h position="#0,#1" xrange="0,21600" yrange="0,10800"/></v:handles>
              </v:shapetype>
              <v:shape type="#ArrowLocalType" style="width:120pt;height:40pt" fillcolor="#FFA500"/>
            </w:pict>
            """);
        XElement shape = pict.Element(v + "shape")!;
        XElement type = pict.Element(v + "shapetype")!;
        XElement arrowRun = new(w + "r");
        paragraph.ReplaceNodes(arrowRun, new XElement(w + "r", new XElement(w + "t", "TRIAGE LABEL")));
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage baseline = Paint(expectWarning: false);
            arrowRun.Add(pict);
            PdfPage visible = Paint(expectWarning: false);
            var wrapper = new XElement(w + "smartTag", new XAttribute(w + "uri", "urn:public-probe"),
                new XAttribute(w + "element", "arrow"),
                new XElement(w + "customXml", new XAttribute(w + "uri", "urn:public-probe"),
                    new XAttribute(w + "element", "arrow")));
            arrowRun.AddBeforeSelf(wrapper);
            arrowRun.Remove();
            wrapper.Element(w + "customXml")!.Add(arrowRun);
            TestAssert.Equal(visible.Content, Paint(expectWarning: false).Content);
            arrowRun.Remove();
            wrapper.ReplaceWith(arrowRun);

            var storedParagraph = new XElement(w + "customXml", new XAttribute(w + "element", "arrowParagraph"));
            paragraph.AddBeforeSelf(storedParagraph);
            paragraph.Remove();
            storedParagraph.Add(paragraph);
            TestAssert.Equal(visible.Content, Paint(expectWarning: false).Content);
            paragraph.Remove();
            storedParagraph.ReplaceWith(paragraph);

            XElement formulas = type.Element(v + "formulas")!;
            foreach (XElement owner in new[] { formulas, formulas.Element(v + "f")!, type.Element(v + "handles")! })
            {
                var declaration = new XAttribute(XNamespace.Xmlns + "unused", "urn:lokad:unused");
                owner.Add(declaration);
                TestAssert.Equal(visible.Content, Paint(expectWarning: false).Content);
                declaration.Remove();
            }
            var controlLabel = Label(baseline);
            var label = Label(visible);
            TestAssert.Equal(controlLabel.X + 120d, label.X);
            TestAssert.True(label.Y < controlLabel.Y, "The inline arrow's height contributes to its owning line.");
            TestAssert.Equal(0, visible.Images.Count);
            const string pathPattern = @"(?m)^([\d.]+) ([\d.]+) m\r?\n((?:[\d.]+ [\d.]+ l\r?\n){6})h\r?\n";
            var path = Regex.Match(visible.Content, pathPattern);
            TestAssert.True(path.Success, "The arrow must be a closed seven-vertex vector.");
            var points = Regex.Matches(path.Value, @"([\d.]+) ([\d.]+) [ml]")
                .Select(match => (X: double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture),
                    Y: double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture))).ToArray();
            TestAssert.Equal(label.X, points.Max(point => point.X));
            TestAssert.Equal(120d, points.Max(point => point.X) - points.Min(point => point.X));
            TestAssert.Equal(40d, points.Max(point => point.Y) - points.Min(point => point.Y));
            TestAssert.Equal(3, points.Count(point => point.X == label.X - 30d && point.Y >= label.Y + 10d));
            TestAssert.True(visible.Content.Contains("1 0.647 0 rg", StringComparison.Ordinal) &&
                visible.Content.Contains("0 G", StringComparison.Ordinal) &&
                visible.Content.Contains("0.75 w", StringComparison.Ordinal) &&
                visible.Content.Contains("B*", StringComparison.Ordinal), "The authored fill and default outline must both paint.");

            shape.SetAttributeValue("stroked", "f");
            PdfPage fillOnly = Paint(expectWarning: false);
            TestAssert.Equal(label, Label(fillOnly));
            TestAssert.True(fillOnly.Content.Contains("1 0.647 0 rg", StringComparison.Ordinal) &&
                fillOnly.Content.Contains("f*", StringComparison.Ordinal) && !fillOnly.Content.Contains("B*", StringComparison.Ordinal),
                "Disabling the outline must preserve fill and inline advance.");
            shape.SetAttributeValue("stroked", null);

            type.SetAttributeValue("adj", "15000,5400");
            TestAssert.Equal(baseline.Content, Paint(expectWarning: true).Content);
            type.SetAttributeValue("adj", "16200,5400");
            shape.SetAttributeValue("fillcolor", "window");
            TestAssert.Equal(baseline.Content, Paint(expectWarning: true).Content);
            shape.SetAttributeValue("fillcolor", "#FFA500");
            pict.Remove();

            PdfPage Paint(bool expectWarning)
            {
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                var diagnostics = new List<OoxPdfDiagnostic>();
                PdfPage page = Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry, diagnostics.Add).Single();
                TestAssert.Equal(expectWarning ? 1 : 0, diagnostics.Count(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_VML"));
                return page;
            }
        }

        static (double X, double Y) Label(PdfPage page)
        {
            var text = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Single(show => show.Text == "TRIAGE LABEL");
            return (text.X, text.Y);
        }
    }

    public static void DocxOpeningParagraphSquarePictureWrapsWholeWords()
    {
        const string prefix = "MMMMMMMMMMMMMM";
        const string longWord = "documentation";
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement owner = document.Descendants(w + "p").Single();
        XElement anchor = owner.Descendants(wp + "anchor").Single();
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        XElement horizontal = anchor.Element(wp + "positionH")!;
        horizontal.SetAttributeValue("relativeFrom", "margin");
        horizontal.ReplaceNodes(new XElement(wp + "posOffset", 138 * 12700));
        anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.Value = "0";
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 372 * 12700),
            new XAttribute("cy", 72 * 12700));
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        XElement drawingRun = owner.Element(w + "r")!;
        XElement text = new(w + "t");
        XElement textRun = new(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", 22))), text);
        owner.AddBeforeSelf(new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "Preceding label"))));
        owner.Add(textRun);

        foreach (var (mode, geometry) in Views())
        {
            PdfPage overlay = Paint("wrapNone", longWord);
            PdfPage wrapped = Paint("wrapSquare", longWord);
            PdfPage fitting = Paint("wrapSquare", "yes");
            TestAssert.True(PaintedFrame(overlay).SequenceEqual(PaintedFrame(wrapped)), "The long word keeps the picture frame.");
            TestAssert.True(PaintedFrame(overlay).SequenceEqual(PaintedFrame(fitting)), "The fitting word keeps the picture frame.");
            var before = Shows(overlay);
            var after = Shows(wrapped);
            TestAssert.Equal(("Preceding label", before[0].X, before[0].Y), (after[0].Text, after[0].X, after[0].Y));
            TestAssert.Equal(prefix + " " + longWord, before[1].Text.Trim());
            TestAssert.Equal(prefix, after[1].Text.Trim());
            TestAssert.Equal(longWord, after[2].Text.Trim());
            TestAssert.Equal(3, after.Length);
            TestAssert.Equal(before[1].Y, after[1].Y);
            TestAssert.True(after[2].Y < after[1].Y && after[2].X == after[1].X,
                "A word wider than the final interval must start intact on the next row beside the picture.");
            var shortWord = Shows(fitting).Single(show => show.Text.Trim() == "yes");
            var picture = PaintedFrame(fitting);
            TestAssert.True(shortWord.X >= picture[2] + picture[0] && shortWord.Y == after[1].Y,
                "A word that fits in the final interval can share the owning row.");

            drawingRun.Remove();
            textRun.AddAfterSelf(drawingRun);
            PdfPage laterSquare = Paint("wrapSquare", longWord);
            PdfPage laterOverlay = Paint("wrapNone", longWord);
            TestAssert.Equal(laterOverlay.Content, laterSquare.Content);
            drawingRun.Remove();
            textRun.AddBeforeSelf(drawingRun);

            PdfPage Paint(string wrapKind, string suffix)
            {
                XElement wrap = anchor.Elements().Single(element => element.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal));
                wrap.ReplaceWith(wrapKind == "wrapNone" ? new XElement(wp + wrapKind) :
                    new XElement(wp + wrapKind, new XAttribute("wrapText", "bothSides")));
                text.Value = prefix + " " + suffix;
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(), mode, geometry).Single();
            }
        }

        static (string Text, double X, double Y)[] Shows(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Where(show => !string.IsNullOrWhiteSpace(show.Text))
                .Select(show => (show.Text, show.X, show.Y)).ToArray();
    }

    public static void DocxRectangularSideWrapResumesSourceAtBothBandEdges()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement opening = document.Descendants(w + "p").Single();
        XElement anchor = opening.Descendants(wp + "anchor").Single();
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        var wrap = anchor.Element(wp + "wrapSquare")!;
        wrap.ReplaceAttributes(new XAttribute("wrapText", "right"), new XAttribute("distR", 8 * 12700));
        Position("positionH", 36);
        Position("positionV", 60);
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        opening.AddFirst(Spacing());
        opening.Add(new XElement(w + "r", new XElement(w + "t", "THE OPENING LABEL")));
        opening.AddAfterSelf(new XElement(w + "p", Spacing(),
            new XElement(w + "r", new XElement(w + "t", "THE COVERED LABEL"), new XElement(w + "br"),
                new XElement(w + "t", "THE SECOND LABEL"), new XElement(w + "br"),
                new XElement(w + "t", "THE TRAILING LABEL"))));

        var fit = Origins(200);
        TestAssert.True(fit.SequenceEqual(new (double X, double Y)[]
        {
            (36, 736.8), (244, 712.8), (244, 688.8), (36, 664.8)
        }), "Both lines use the padded edge, and the same paragraph returns to full width below it.");
        var blocked = Origins(530);
        TestAssert.True(blocked.SequenceEqual(new (double X, double Y)[]
        {
            (36, 736.8), (36, 664.8), (36, 640.8), (36, 616.8)
        }), "An indivisible word resumes below an unusable side frame without consuming source.");

        Position("positionH", 190);
        wrap.ReplaceAttributes(new XAttribute("wrapText", "largest"));
        TestAssert.Equal((418d, 712.8d), Origins(228)[1]);
        wrap.SetAttributeValue("distL", 4 * 12700);
        wrap.SetAttributeValue("distR", 12 * 12700);
        TestAssert.Equal((36d, 712.8d), Origins(228)[1]);

        Position("positionH", 192);
        wrap.ReplaceAttributes(new XAttribute("wrapText", "largest"));
        TestAssert.Equal((36d, 712.8d), Origins(228)[1]);

        XElement prose = opening.ElementsAfterSelf(w + "p").Single();
        XElement run = prose.Element(w + "r")!;
        var originalProse = run.Nodes().ToArray();
        Position("positionH", 186);
        wrap.ReplaceAttributes(new XAttribute("wrapText", "bothSides"),
            new XAttribute("distL", 8 * 12700), new XAttribute("distR", 8 * 12700));
        run.ReplaceNodes(new XElement(w + "t", "LEFT WINDOW ALPHA RIGHT WINDOW BETA"), new XElement(w + "br"),
            new XElement(w + "t", "LEFT WINDOW GAMMA RIGHT WINDOW DELTA"), new XElement(w + "br"),
            new XElement(w + "t", "THE TRAILING LABEL"));
        var splitOrigins = AllOrigins(240);
        TestAssert.True(splitOrigins.Contains((36d, 712.8d)) && splitOrigins.Contains((434d, 712.8d)) &&
            splitOrigins.Contains((36d, 688.8d)) && splitOrigins.Contains((434d, 688.8d)) &&
            splitOrigins.Select(origin => origin.Y).Distinct().SequenceEqual(new[] { 736.8d, 712.8d, 688.8d, 664.8d }),
            "The two padded fragments share their physical row. Authored breaks and the trailing line retain their own rows.");
        run.ReplaceNodes(originalProse);

        Position("positionH", 36);
        wrap.ReplaceAttributes(new XAttribute("wrapText", "right"), new XAttribute("distR", 8 * 12700));
        XNamespace a = OoxNamespaces.DrawingNamespace;
        prose.Element(w + "r")!.AddFirst(new XElement(w + "drawing", new XElement(wp + "inline",
            new XElement(wp + "extent", new XAttribute("cx", 24 * 12700), new XAttribute("cy", 12 * 12700)),
            new XElement(wp + "docPr", new XAttribute("id", 2), new XAttribute("name", "Inline witness")),
            new XElement(anchor.Element(a + "graphic")!))));
        var fittingPicture = RenderPicture(200);
        var blockedPicture = RenderPicture(530);
        TestAssert.True(InlineFrame(fittingPicture).SequenceEqual(new[] { 24d, 12d, 244d, 712.8d }),
            "An inline picture uses the same padded side frame as its prose.");
        TestAssert.True(InlineFrame(blockedPicture).SequenceEqual(new[] { 24d, 12d, 36d, 664.8d }),
            "An indivisible picture retains its full rectangle after clearing the side band.");

        Position("positionH", 186);
        wrap.ReplaceAttributes(new XAttribute("wrapText", "bothSides"),
            new XAttribute("distL", 8 * 12700), new XAttribute("distR", 8 * 12700));
        var inline = run.Element(w + "drawing")!;
        run.ReplaceNodes(new XElement(w + "t", "LEFT WINDOW ALPHA"),
            inline, new XElement(w + "t", "RIGHT BETA"), new XElement(w + "br"),
            new XElement(w + "t", "THE TRAILING LABEL"));
        TestAssert.True(InlineFrame(RenderPicture(240)).SequenceEqual(new[] { 24d, 12d, 434d, 712.8d }),
            "The inline picture stays on the owning row in the second interval.");
        var orderedOrigins = AllOrigins(240).ToArray();
        TestAssert.True(orderedOrigins.Contains((458d, 712.8d)) &&
            orderedOrigins.Select(origin => origin.Y).Distinct().SequenceEqual(new[] { 736.8d, 712.8d, 688.8d }),
            "The picture's following text shares its row, and the explicit break consumes one line.");

        XElement Spacing() => new(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", 0),
            new XAttribute(w + "after", 0), new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact")));

        void Position(string axis, int points)
        {
            XElement position = anchor.Element(wp + axis)!;
            position.SetAttributeValue("relativeFrom", "page");
            position.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
        }

        double[] InlineFrame(PdfPage page) => page.Images.Select(image => PaintedFrame(page, image))
            .Single(frame => frame[0] == 24d);

        PdfPage RenderPicture(int pictureWidth)
        {
            anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", pictureWidth * 12700),
                new XAttribute("cy", 48 * 12700));
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
                OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Single();
        }

        (double X, double Y)[] Origins(int pictureWidth) =>
            AllOrigins(pictureWidth).DistinctBy(origin => origin.Y).ToArray();

        IEnumerable<(double X, double Y)> AllOrigins(int pictureWidth)
        {
            var page = RenderPicture(pictureWidth);
            return Regex.Matches(page.Content, @"1 0 0 1 ([\d.]+) ([\d.]+) Tm")
                .Select(match => (X: double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture),
                    Y: double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture)));
        }
    }

    public static void DocxDisjointPicturesKeepEveryClearWrapInterval()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var xml = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement opening = xml.Descendants(w + "p").Single();
        XElement first = opening.Descendants(wp + "anchor").Single();
        XElement second = new(first);
        opening.Add(new XElement(w + "r", new XElement(w + "drawing", second)));
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            xml.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        opening.AddFirst(Spacing());
        opening.Add(Text("THE OPENING LABEL"));
        var prose = new XElement(w + "p", Spacing(), Text("THE COVERED LABEL"), new XElement(w + "r", new XElement(w + "br")),
            Text("THE SECOND LABEL"));
        opening.AddAfterSelf(prose, new XElement(w + "p", Spacing(), Text("THE TRAILING LABEL")));
        SetAnchor(first, 36, 159, 1);
        SetAnchor(second, 416, 160, 2);

        var middle = Origins(RenderPage());
        TestAssert.True(middle.Contains((203d, 712.8d)) && middle.Contains((203d, 688.8d)) &&
            middle.Contains((36d, 664.8d)),
            "The two lines occupy the clear middle interval and the following paragraph keeps its baseline.");

        SetAnchor(first, 186, 28, 1);
        SetAnchor(second, 372, 40, 2);
        prose.ReplaceNodes(Spacing(), Text("LEFT WINDOW ALPHA MIDDLE GREEN BETA RIGHT WINDOW DELTA"));
        var threeIntervals = Origins(RenderPage());
        TestAssert.True(new[] { 36d, 222d, 420d }.All(x => threeIntervals.Contains((x, 712.8d))),
            "Prose uses all three intervals on one physical row.");

        var inline = new XElement(w + "r", new XElement(w + "drawing", new XElement(wp + "inline",
            new XElement(wp + "extent", new XAttribute("cx", 24 * 12700), new XAttribute("cy", 12 * 12700)),
            new XElement(wp + "docPr", new XAttribute("id", 3), new XAttribute("name", "Inline witness")),
            new XElement(first.Element(a + "graphic")!))));
        prose.ReplaceNodes(Spacing(), Text("LEFT WINDOW ALPHA "), inline, Text("MIDDLE GREEN RIGHT WINDOW DELTA"));
        PdfPage page = RenderPage();
        var ordered = Origins(page);
        TestAssert.True(ordered.Contains((246d, 712.8d)) && ordered.Contains((420d, 712.8d)) &&
            ordered.Contains((36d, 688.8d)), "The inline picture and prose share the same row and leave the next row in place.");
        TestAssert.True(page.Images.Select(image => PaintedFrame(page, image))
            .Any(frame => frame.SequenceEqual(new[] { 24d, 12d, 222d, 712.8d })),
            "The indivisible inline picture occupies the middle interval.");

        SetAnchor(first, 86, 30, 1);
        SetAnchor(second, 168, 52, 2);
        prose.ReplaceNodes(Spacing(), Text("ATOMIC\u00A0LABEL FINISH"));
        TestAssert.True(Origins(RenderPage()).Contains((228d, 712.8d)),
            "The nonbreaking words skip both narrower intervals and keep their original row.");
        inline.Descendants(wp + "extent").Single().SetAttributeValue("cx", 96 * 12700);
        prose.ReplaceNodes(Spacing(), inline, Text("ATOMIC\u00A0LABEL FINISH"));
        page = RenderPage();
        TestAssert.True(Origins(page).Contains((324d, 712.8d)) &&
            page.Images.Select(image => PaintedFrame(page, image))
                .Any(frame => frame.SequenceEqual(new[] { 96d, 12d, 228d, 712.8d })),
            "The wide inline picture skips both narrow slots with its dimensions and following words intact.");

        void SetAnchor(XElement node, int x, int width, int id)
        {
            foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) node.SetAttributeValue(edge, 0);
            foreach (var (axis, points) in new[] { ("positionH", x), ("positionV", 60) })
            {
                XElement position = node.Element(wp + axis)!;
                position.SetAttributeValue("relativeFrom", "page");
                position.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
            }
            node.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", width * 12700), new XAttribute("cy", 48 * 12700));
            XElement wrap = node.Element(wp + "wrapSquare")!;
            wrap.ReplaceAttributes(new XAttribute("wrapText", "bothSides"),
                new XAttribute("distL", 8 * 12700), new XAttribute("distR", 8 * 12700));
            XElement? docPr = node.Element(wp + "docPr");
            if (docPr is null) wrap.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", id), new XAttribute("name", "Wrap exclusion")));
            else docPr.SetAttributeValue("id", id);
        }

        XElement Spacing() => new(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "line", 480),
            new XAttribute(w + "lineRule", "exact"), new XAttribute(w + "before", 0), new XAttribute(w + "after", 0)));
        XElement Text(string value) => new(w + "r", new XElement(w + "t",
            new XAttribute(XNamespace.Xml + "space", "preserve"), value));
        PdfPage RenderPage()
        {
            parts["word/document.xml"] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            return Render(TestFixtures.WriteTempPackage(".docx", parts), new PortableRenderingTests.PinnedResolver(),
                OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Single();
        }
        static (double X, double Y)[] Origins(PdfPage page) => Regex.Matches(page.Content, @"1 0 0 1 ([\d.]+) ([\d.]+) Tm")
            .Select(match => (double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture),
                double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture))).ToArray();
    }

    public static void DocxRectangularWrapClearsIntersectingTableGrids()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement opening = document.Descendants(w + "p").Single();
        XElement anchor = opening.Descendants(wp + "anchor").Single();
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 200 * 12700),
            new XAttribute("cy", 56 * 12700));
        XElement horizontalPosition = anchor.Element(wp + "positionH")!;
        horizontalPosition.SetAttributeValue("relativeFrom", "page");
        horizontalPosition.ReplaceNodes(new XElement(wp + "posOffset", 36 * 12700));
        XElement verticalPosition = anchor.Element(wp + "positionV")!;
        verticalPosition.SetAttributeValue("relativeFrom", "page");
        verticalPosition.ReplaceNodes(new XElement(wp + "posOffset", 60 * 12700));
        XElement wrap = anchor.Element(wp + "wrapSquare")!;
        wrap.RemoveAttributes();
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        opening.AddFirst(Spacing());
        opening.Add(new XElement(w + "r", new XElement(w + "t", "THE OPENING LABEL")));
        var preferredWidth = new XElement(w + "tblW", new XAttribute(w + "type", "dxa"));
        var gridWidth = new XElement(w + "gridCol");
        var cellWidth = new XElement(w + "tcW", new XAttribute(w + "type", "dxa"));
        opening.AddAfterSelf(new XElement(w + "tbl",
            new XElement(w + "tblPr", preferredWidth, new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
            new XElement(w + "tblGrid", gridWidth),
            new XElement(w + "tr", new XElement(w + "tc", new XElement(w + "tcPr", cellWidth),
                new XElement(w + "p", Spacing(), new XElement(w + "r", new XElement(w + "t", "THE COVERED LABEL")))))));
        var resolver = new PortableRenderingTests.PinnedResolver();
        SetTableWidth(540);
        PdfPage overlap = Convert(null);
        double[] picture = PaintedFrame(overlap);
        var baseline = DocxTests.ExtractTextBaselines(overlap.Content);
        TestAssert.True(baseline[1] > picture[3] && baseline[1] < picture[3] + picture[1],
            "The no-wrap table label lies inside the picture.");
        foreach (string side in new[] { "bothSides", "left", "right", "largest" })
        {
            PdfPage page = Convert(side);
            var baselines = DocxTests.ExtractTextBaselines(page.Content);
            TestAssert.Equal(baseline[0], baselines[0]);
            TestAssert.True(baselines[1] < picture[3] && PaintedFrame(page).SequenceEqual(picture),
                "The full-width grid clears the exclusion while the picture retains its frame.");
        }

        SetTableWidth(240);
        horizontalPosition.Element(wp + "posOffset")!.SetValue(336 * 12700);
        TestAssert.Equal(Convert(null).Content, Convert("bothSides").Content);

        XElement Spacing() => new(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", 0),
            new XAttribute(w + "after", 0), new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact")));
        void SetTableWidth(int points)
        {
            foreach (var width in new[] { preferredWidth, gridWidth, cellWidth })
                width.SetAttributeValue(w + "w", points * 20);
        }
        PdfPage Convert(string? side)
        {
            wrap.Name = wp + (side is null ? "wrapNone" : "wrapSquare");
            wrap.SetAttributeValue("wrapText", side);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Single();
        }
    }

    public static void DocxBothSidesWrapKeepsOneHyperlinkOffTheFloatingPicture()
    {
        const string textUri = "https://example.invalid/text-span";
        const string pictureUri = "https://example.invalid/wrapped-picture";
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        var relationships = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        AddLink("rBody", textUri);
        AddLink("rPicture", pictureUri);
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));

        XElement opening = document.Descendants(w + "p").Single();
        XElement anchor = opening.Descendants(wp + "anchor").Single();
        foreach (string edge in new[] { "distT", "distB", "distL", "distR" }) anchor.SetAttributeValue(edge, 0);
        XElement wrap = anchor.Element(wp + "wrapSquare")!;
        wrap.ReplaceAttributes(new XAttribute("wrapText", "bothSides"),
            new XAttribute("distL", 8 * 12700), new XAttribute("distR", 8 * 12700));
        wrap.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", 1), new XAttribute("name", "Wrapped picture"),
            new XElement(a + "hlinkClick", new XAttribute(r + "id", "rPicture"))));
        anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 240 * 12700),
            new XAttribute("cy", 48 * 12700));
        Position("positionH", 186);
        Position("positionV", 60);
        foreach (string edge in new[] { "top", "right", "bottom", "left" })
            document.Descendants(w + "pgMar").Single().SetAttributeValue(w + edge, 720);
        opening.AddFirst(Spacing());
        opening.Add(new XElement(w + "r", new XElement(w + "t", "THE OPENING LABEL")));
        var start = new XElement(w + "r", new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"),
            "LEFT WINDOW ALPHA "));
        var link = new XElement(w + "hyperlink", new XAttribute(r + "id", "rBody"),
            start, new XElement(w + "r", new XElement(w + "t", "RIGHT BETA")));
        opening.AddAfterSelf(new XElement(w + "p", Spacing(), link));

        AssertLinkGeometry(includesInlinePicture: false);
        start.AddAfterSelf(new XElement(w + "r", new XElement(w + "drawing", new XElement(wp + "inline",
            new XElement(wp + "extent", new XAttribute("cx", 20 * 12700), new XAttribute("cy", 12 * 12700)),
            new XElement(wp + "docPr", new XAttribute("id", 2), new XAttribute("name", "Linked inline picture")),
            new XElement(anchor.Element(a + "graphic")!)))));
        AssertLinkGeometry(includesInlinePicture: true);

        void AssertLinkGeometry(bool includesInlinePicture)
        {
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            string input = TestFixtures.WriteTempPackage(".docx", parts);
            foreach (var (mode, geometry) in new[]
            {
                (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
                (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
            })
            {
                PdfPage page = Render(input, new PortableRenderingTests.PinnedResolver(), mode, geometry).Single();
                var rectangles = page.Annotations.Where(annotation => annotation.Uri == textUri).OrderBy(annotation => annotation.X).ToArray();
                TestAssert.Equal(2, rectangles.Length);
                var picture = page.Annotations.Single(annotation => annotation.Uri == pictureUri);
                TestAssert.True(rectangles[0].X + rectangles[0].Width < picture.X &&
                    rectangles[1].X > picture.X + picture.Width,
                    "The text link has one region in each interval and leaves the picture's URI region clear.");
                if (includesInlinePicture)
                    TestAssert.True(rectangles[1].X <= 434d && rectangles[1].X + rectangles[1].Width > 454d,
                        "A picture owned by the same link extends the rectangle in its own interval.");
            }
        }

        void Position(string axis, int points)
        {
            XElement position = anchor.Element(wp + axis)!;
            position.SetAttributeValue("relativeFrom", "page");
            position.ReplaceNodes(new XElement(wp + "posOffset", points * 12700));
        }

        void AddLink(string id, string uri) =>
            relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
                new XAttribute("Id", id), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
                new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));

        XElement Spacing() => new(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", 0),
            new XAttribute(w + "after", 0), new XAttribute(w + "line", 480), new XAttribute(w + "lineRule", "exact")));
    }

    public static void DocxFloatingDrawingDistancesFollowTheirWrapOwner()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement wrap = document.Descendants(wp + "wrapSquare").Single();
        wrap.SetAttributeValue("distT", "-1");
        wrap.SetAttributeValue("distB", "0");
        wrap.SetAttributeValue("distL", "152400");
        wrap.SetAttributeValue("distR", "4294967296");
        wrap.AddBeforeSelf(Effects(1, 2, 3, 4));
        foreach (var (name, bottom, left, effects) in new[]
        {
            ("wrapTopAndBottom", "0", "342900", (0d, 0d, 0d, 0d)),
            ("wrapSquare", "0", "152400", (1d, 2d, 3d, 4d)),
            ("wrapTight", "228600", "152400", (0d, 0d, 0d, 0d)),
            ("wrapThrough", "228600", "152400", (0d, 0d, 0d, 0d)),
            ("wrapNone", "228600", "342900", (0d, 0d, 0d, 0d))
        })
        {
            wrap.Name = wp + name;
            wrap.ReplaceNodes(Effects(0, 0, 0, name == "wrapSquare" ? null : 0));
            var drawing = ReadDrawing();
            TestAssert.Equal("114300", drawing.DistanceTopValue);
            TestAssert.Equal(bottom, drawing.DistanceBottomValue);
            TestAssert.Equal(left, drawing.DistanceLeftValue);
            TestAssert.Equal("457200", drawing.DistanceRightValue);
            TestAssert.Equal(effects, drawing.WrapEffectExtentPoints);
        }

        wrap.Name = wp + "wrapTopAndBottom";
        wrap.Parent!.Element(wp + "effectExtent")!.ReplaceWith(Effects(1, 2, 3, 4, physical: true));
        wrap.RemoveNodes();
        TestAssert.Equal((1d, 2d, 3d, 4d), ReadDrawing().WrapEffectExtentPoints);
        foreach (bool physical in new[] { false, true })
        {
            wrap.ReplaceNodes(Effects(-5, 6, 7, 8, physical));
            TestAssert.Equal((-5d, 6d, 7d, 8d), ReadDrawing().WrapEffectExtentPoints);
        }

        wrap.Element(wp + "effectExtent")!.SetAttributeValue("b", "invalid");
        TestAssert.Equal((1d, 2d, 3d, 4d), ReadDrawing().WrapEffectExtentPoints);

        DocxFloatingDrawing ReadDrawing()
        {
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return DocxTests.ReadDocx(TestFixtures.WriteTempPackage(".docx", parts),
                OoxPdfDocxMarkupMode.Final).FloatingDrawings.Single();
        }

        XElement Effects(int left, int top, int right, int? bottom, bool physical = false)
        {
            object Coordinate(int points) => physical ? FormattableString.Invariant($"{points}pt") : (object)(points * 12700);

            return new(wp + "effectExtent", new XAttribute("l", Coordinate(left)), new XAttribute("t", Coordinate(top)),
                new XAttribute("r", Coordinate(right)), bottom is { } value ? new XAttribute("b", Coordinate(value)) : null);
        }
    }

    public static void DocxRightBindingGutterFollowsSection()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement first = document.Descendants(w + "p").Single();
        XElement anchor = first.Descendants(wp + "anchor").Single();
        XElement position = anchor.Element(wp + "positionH")!;
        position.SetAttributeValue("relativeFrom", "margin");
        position.ReplaceNodes(new XElement(wp + "align", "right"));
        anchor.Element(wp + "positionV")!.SetAttributeValue("relativeFrom", "page");
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        var second = new XElement(first);
        first.AddAfterSelf(second);
        XElement finalSection = document.Descendants(w + "sectPr").Single();
        XElement margins = finalSection.Element(w + "pgMar")!;
        margins.SetAttributeValue(w + "gutter", 960);
        var firstSection = new XElement(finalSection);
        firstSection.Add(new XElement(w + "rtlGutter", new XAttribute(w + "val", "0")));
        first.AddFirst(new XElement(w + "pPr", firstSection));
        var resolver = new EmptyProgramResolver();

        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] control = RenderAt(folded: true);
            PdfPage[] authored = RenderAt(folded: false);
            TestAssert.Equal(2, authored.Length);
            TestAssert.Equal(396d, PaintedFrame(authored[0])[2]);
            TestAssert.Equal(348d, PaintedFrame(authored[1])[2]);
            TestAssert.True(control.Select(page => page.Content).SequenceEqual(authored.Select(page => page.Content)),
                "The right binding gutter uses the second section only.");

            PdfPage[] RenderAt(bool folded)
            {
                margins.SetAttributeValue(w + "right", folded ? 2400 : 1440);
                margins.SetAttributeValue(w + "gutter", folded ? 0 : 960);
                finalSection.Element(w + "rtlGutter")?.Remove();
                if (!folded) finalSection.Add(new XElement(w + "rtlGutter"));
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry);
            }
        }
    }

    public static void DocxTopBindingGutterUsesVerticalPageFrame()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        var document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement margins = document.Descendants(w + "pgMar").Single();
        XElement anchor = document.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "positionV")!.SetAttributeValue("relativeFrom", "margin");
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        XElement relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relationships.Add(new XElement(relationships.Name.Namespace + "Relationship",
            new XAttribute("Id", "rIdSettings"), new XAttribute("Type", OoxNamespaces.RelationshipsNamespace.NamespaceName + "/settings"),
            new XAttribute("Target", "settings.xml")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
        var resolver = new EmptyProgramResolver();

        foreach (var (mode, geometry) in Views())
        {
            PdfPage control = Render(Write(2400, 0), resolver, mode, geometry).Single();
            PdfPage gutter = Render(Write(1440, 960, new XElement(w + "gutterAtTop")), resolver, mode, geometry).Single();
            double[] frame = PaintedFrame(gutter);
            TestAssert.Equal(gutter.Height - 120d - 5d - 72d, frame[3]);
            TestAssert.Equal(control.Content, gutter.Content);
        }

        const OoxPdfDocxMarkupMode final = OoxPdfDocxMarkupMode.Final;
        const OoxPdfDocxMarkupGeometryMode preserve = OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout;
        PdfPage ordinary = Render(Write(1440, 960), resolver, final, preserve).Single();
        foreach (string conflict in new[] { "mirrorMargins", "bookFoldPrinting", "bookFoldRevPrinting", "printTwoOnOne" })
        {
            PdfPage page = Render(Write(1440, 960, new XElement(w + "gutterAtTop"), new XElement(w + conflict)),
                resolver, final, preserve).Single();
            TestAssert.Equal(ordinary.Content, page.Content);
        }
        PdfPage disabled = Render(Write(1440, 960, new XElement(w + "gutterAtTop", new XAttribute(w + "val", "0"))),
            resolver, final, preserve).Single();
        TestAssert.Equal(ordinary.Content, disabled.Content);

        string Write(int top, int gutter, params XElement[] settings)
        {
            margins.SetAttributeValue(w + "top", top);
            margins.SetAttributeValue(w + "gutter", gutter);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            parts["word/settings.xml"] = TestFixtures.Utf8(new XElement(w + "settings", settings).ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }
    }

    public static void DocxFloatingPicturesUseSimplePagePosition()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XDocument document = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement anchor = document.Descendants(wp + "anchor").Single();
        var point = new XElement(wp + "simplePos");
        anchor.AddFirst(point);
        var resolver = new EmptyProgramResolver();

        foreach (var (mode, geometry) in Views())
        foreach (var (x, y) in new[] { (0, 0), (96, 72) })
        {
            PdfPage control = RenderAt("0", 800, 0, x, y);
            PdfPage simple = RenderAt("true", x, y, 800, 700);
            PdfPage incomplete = RenderAt("1", 800, null, x, y);
            TestAssert.Equal(control.Content, simple.Content);
            TestAssert.Equal(control.Content, incomplete.Content);
            double[] actual = PaintedFrame(simple);
            TestAssert.True(actual.SequenceEqual([144d, 72d, x, simple.Height - y - 72d]),
                "Complete simple coordinates are measured from the page's top left.");

            PdfPage RenderAt(string flag, int simpleX, int? simpleY, int offsetX, int offsetY)
            {
                anchor.SetAttributeValue("simplePos", flag);
                point.SetAttributeValue("x", simpleX * 12700);
                point.SetAttributeValue("y", simpleY * 12700);
                SetPageOffset("positionH", offsetX);
                SetPageOffset("positionV", offsetY);
                parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry).Single();
            }
        }

        void SetPageOffset(string name, int offset)
        {
            XElement position = anchor.Element(wp + name)!;
            position.SetAttributeValue("relativeFrom", "page");
            position.ReplaceNodes(new XElement(wp + "posOffset", offset * 12700));
        }
    }

    public static void DocxOpeningSquareFooterPictureWrapsBothSidesOnOneBaseline()
    {
        const string first = "Owner label", sequel = "First interval has words and second interval has more",
            tail = "Right label", body = "Body label";
        const double distance = 9d;
        const string tooWide = sequel + " with more words now";
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        XNamespace package = OoxNamespaces.PackageRelationshipsNamespace;
        var donor = ReadParts(CreateDocument());
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage plain = Paint(sequel, square: false), wrapped = Paint(sequel, square: true);
            double[] frame = PaintedFrame(wrapped);
            TestAssert.True(frame.SequenceEqual(PaintedFrame(plain)), "Square wrapping preserves the bottom-anchored picture frame.");

            var owner = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, first);
            TestAssert.True(owner.All(glyph => glyph.Ink.X + glyph.Ink.Width < frame[2] - distance), "The entire first label paints on the left.");
            var fragments = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, sequel);
            TestAssert.True(fragments.Any(glyph => glyph.Ink.X + glyph.Ink.Width < frame[2] - distance) &&
                fragments.Any(glyph => glyph.Ink.X > frame[2] + frame[0] + distance) &&
                fragments.All(glyph => glyph.Ink.X + glyph.Ink.Width < frame[2] - distance ||
                    glyph.Ink.X > frame[2] + frame[0] + distance), "Both intervals paint the full second label without covering the picture.");
            TestAssert.Equal(PortableRenderingTests.ReadPaintedSourceLabel(plain, first)[0].Origin.Y, owner[0].Origin.Y);
            TestAssert.Equal(PortableRenderingTests.ReadPaintedSourceLabel(plain, sequel)[0].Origin.Y,
                fragments.Select(glyph => glyph.Origin.Y).Distinct().Single());
            foreach (string label in new[] { body, tail })
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(plain, label)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(wrapped, label)), "Unaffected rows retain their paint.");
            PdfPage widePlain = Paint(tooWide, square: false), wideWrapped = Paint(tooWide, square: true);
            TestAssert.True(PaintedFrame(widePlain).SequenceEqual(PaintedFrame(wideWrapped)), "A skipped row cannot shift the shared picture frame.");
            TestAssert.True(owner.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(wideWrapped, first)),
                "The independently fitting owner retains its wrapped placement.");
            foreach (string label in new[] { tooWide, body, tail })
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(widePlain, label)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(wideWrapped, label)),
                    "A row needing additional lines retains its prior paint, and its neighbors retain their geometry.");

            PdfPage Paint(string second, bool square)
            {
                var parts = new Dictionary<string, byte[]>(donor);
                XElement document = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
                XElement owner = document.Descendants(w + "p").Single();
                owner.ReplaceWith(Line(body, "left"));
                XElement label = Line(first, "center");
                owner.AddFirst(label.Element(w + "pPr")!);
                owner.Add(label.Element(w + "r")!);
                XElement anchor = owner.Descendants(wp + "anchor").Single();
                anchor.SetAttributeValue("distT", 0);
                anchor.SetAttributeValue("distB", 0);
                anchor.SetAttributeValue("distL", distance * 12700);
                anchor.SetAttributeValue("distR", distance * 12700);
                anchor.Element(wp + "extent")!.SetAttributeValue("cy", 29 * 12700);
                anchor.Element(wp + "positionH")!.ReplaceWith(new XElement(wp + "positionH",
                    new XAttribute("relativeFrom", "margin"), new XElement(wp + "posOffset", 162 * 12700)));
                if (!square) anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));

                document.Descendants(w + "sectPr").Single().AddFirst(new XElement(w + "footerReference",
                    new XAttribute(w + "type", "default"), new XAttribute(r + "id", "rIdFooter")));
                parts["word/_rels/footer.xml.rels"] = parts["word/_rels/document.xml.rels"];
                Write("word/_rels/document.xml.rels", new XElement(package + "Relationships",
                    new XElement(package + "Relationship", new XAttribute("Id", "rIdFooter"),
                        new XAttribute("Type", r.NamespaceName + "/footer"), new XAttribute("Target", "footer.xml"))));
                XElement types = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
                types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", "/word/footer.xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")));
                Write("[Content_Types].xml", types);
                Write("word/document.xml", document);
                Write("word/footer.xml", new XElement(w + "ftr", document.Attributes(), owner, Line(second, "center"), Line(tail, "right")));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry).Single();

                void Write(string name, XElement xml) => parts[name] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            }
        }

        XElement Line(string text, string alignment) => new(w + "p",
            new XElement(w + "pPr", new XElement(w + "jc", new XAttribute(w + "val", alignment)),
                new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 240),
                    new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "auto"))),
            new XElement(w + "r", new XElement(w + "rPr",
                new XElement(w + "rFonts", new XAttribute(w + "ascii", "DejaVu Sans"), new XAttribute(w + "hAnsi", "DejaVu Sans")),
                new XElement(w + "sz", new XAttribute(w + "val", 20))), new XElement(w + "t", text)));
    }

    public static void DocxOpeningStaticTopBottomPictureReservesItsMeasuredFrame()
    {
        const double reserve = 5d + 36d + 4d; // paragraph offset, image height, distance below
        const string first = "Picture owner", second = "Following story label", body = "Body label";
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        var donor = ReadParts(CreateDocument());
        var resolver = new PortableRenderingTests.PinnedResolver();

        foreach (var (mode, geometry) in Views())
        foreach (bool header in new[] { true, false })
        {
            PdfPage plain = Paint(wrap: false), wrapped = Paint(wrap: true);
            TestAssert.Equal(wrapped.Content, Paint(wrap: true, imageMediaType: "IMAGE/PNG").Content);
            double[] plainImage = PaintedFrame(plain), wrappedImage = PaintedFrame(wrapped);
            TestAssert.True(plainImage.Take(3).SequenceEqual(wrappedImage.Take(3)), "The picture extent and horizontal position are unchanged.");
            TestAssert.Equal(header ? 0d : reserve, Math.Round(wrappedImage[3] - plainImage[3], 3));
            foreach (string label in new[] { first, second })
            {
                var oldGlyphs = PortableRenderingTests.ReadPaintedSourceLabel(plain, label);
                var newGlyphs = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, label);
                TestAssert.Equal(oldGlyphs.Count, newGlyphs.Count);
                for (int i = 0; i < oldGlyphs.Count; i++)
                {
                    TestAssert.Equal(oldGlyphs[i].Origin.X, newGlyphs[i].Origin.X);
                    TestAssert.Equal(header ? -reserve : 0d, Math.Round(newGlyphs[i].Origin.Y - oldGlyphs[i].Origin.Y, 3));
                }
                TestAssert.True(newGlyphs.Max(glyph => glyph.Ink.Y + glyph.Ink.Height) < wrappedImage[3] - 4d,
                    "The picture and its authored distance clear both static labels.");
            }
            double bodyShift = PortableRenderingTests.ReadPaintedSourceLabel(wrapped, body)[0].Origin.Y -
                PortableRenderingTests.ReadPaintedSourceLabel(plain, body)[0].Origin.Y;
            TestAssert.Equal(header ? -reserve : 0d, Math.Round(bodyShift, 3));
            TestAssert.Equal(Paint(wrap: false, pageRelative: true).Content, Paint(wrap: true, pageRelative: true).Content);

            PdfPage Paint(bool wrap, bool pageRelative = false, string imageMediaType = "image/png")
            {
                var parts = new Dictionary<string, byte[]>(donor);
                XElement document = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
                XElement owner = document.Descendants(w + "p").Single();
                owner.ReplaceWith(Line(body));
                XElement firstLabel = Line(first);
                owner.AddFirst(firstLabel.Element(w + "pPr")!);
                owner.Add(firstLabel.Element(w + "r")!);
                XElement anchor = owner.Descendants(wp + "anchor").Single();
                anchor.SetAttributeValue("distT", 0);
                anchor.SetAttributeValue("distB", 4 * 12700);
                anchor.Element(wp + "extent")!.SetAttributeValue("cy", 36 * 12700);
                anchor.Element(wp + "positionH")!.ReplaceWith(new XElement(wp + "positionH",
                    new XAttribute("relativeFrom", "margin"), new XElement(wp + "posOffset", 150 * 12700)));
                if (pageRelative)
                    anchor.Element(wp + "positionV")!.SetAttributeValue("relativeFrom", "page");
                anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + (wrap ? "wrapTopAndBottom" : "wrapNone")));

                string kind = header ? "header" : "footer";
                XElement section = document.Descendants(w + "sectPr").Single();
                section.AddFirst(new XElement(w + (kind + "Reference"), new XAttribute(w + "type", "default"),
                    new XAttribute(r + "id", "rIdStory")));
                XElement margins = section.Element(w + "pgMar")!;
                margins.SetAttributeValue(w + "top", 400);
                margins.SetAttributeValue(w + "bottom", 400);
                XNamespace package = OoxNamespaces.PackageRelationshipsNamespace;
                parts["word/_rels/" + kind + ".xml.rels"] = parts["word/_rels/document.xml.rels"];
                Write("word/_rels/document.xml.rels", new XElement(package + "Relationships",
                    new XElement(package + "Relationship", new XAttribute("Id", "rIdStory"),
                        new XAttribute("Type", r.NamespaceName + "/" + kind), new XAttribute("Target", kind + ".xml"))));
                XElement types = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
                types.Elements(types.Name.Namespace + "Default").Single(type => (string?)type.Attribute("Extension") == "png")
                    .SetAttributeValue("ContentType", imageMediaType);
                types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", "/word/" + kind + ".xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml." + kind + "+xml")));
                Write("[Content_Types].xml", types);
                Write("word/document.xml", document);
                Write("word/" + kind + ".xml", new XElement(w + (header ? "hdr" : "ftr"), document.Attributes(), owner, Line(second)));
                return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, mode, geometry).Single();

                void Write(string name, XElement xml) => parts[name] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            }
        }

        XElement Line(string label) => new(w + "p",
            new XElement(w + "pPr", new XElement(w + "jc", new XAttribute(w + "val", "center")),
                new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                    new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "auto"))),
            new XElement(w + "r", new XElement(w + "rPr",
                new XElement(w + "rFonts", new XAttribute(w + "ascii", "DejaVu Sans"), new XAttribute(w + "hAnsi", "DejaVu Sans")),
                new XElement(w + "sz", new XAttribute(w + "val", 20))), new XElement(w + "t", label)));
    }

    public static void DocxFittingSquareCellRectangleSharesItsRowWithVisibleText()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var ordinary = Render(null);
            var wrapped = Render(120);
            TestAssert.Equal(1, wrapped.Length);
            TestAssert.Equal(FindLabel(ordinary, "Left label"), FindLabel(wrapped, "Left label"));
            var owner = FindLabel(wrapped, "Anchor paragraph");
            var tail = FindLabel(wrapped, "tail label");
            var shape = Regex.Match(wrapped[0].Content, @"(?m)^(?<x>[.0-9]+) (?<y>[.0-9]+) 106 120 re f\b");
            TestAssert.True(shape.Success, "The complete square-wrapped cell rectangle must paint.");
            double left = double.Parse(shape.Groups["x"].Value, CultureInfo.InvariantCulture);
            double bottom = double.Parse(shape.Groups["y"].Value, CultureInfo.InvariantCulture);
            TestAssert.True(Math.Abs(owner.X - left - 106) < .001 && Math.Abs(tail.X - owner.X) < .001 &&
                Math.Abs(owner.Y - tail.Y - 12) < .001,
                "The full owner wraps beside the rectangle on its two original-pitch baselines.");
            TestAssert.True(FindLabel(wrapped, "After table").Y < bottom, "The rectangle contributes its height to the row.");
            TestAssert.Equal(wrapped.Single().Content, Render(120, storedControl: true).Single().Content);
            TestAssert.Equal(Render(null, storedControl: true, precedingRun: true).Single().Content,
                Render(120, storedControl: true, precedingRun: true).Single().Content);

            var titleControl = Render(null, title: true);
            var oversized = Render(792, title: true);
            TestAssert.Equal(3, oversized.Length);
            TestAssert.Equal(FindLabel(titleControl, "Before table"), FindLabel(oversized, "Before table"));
            TestAssert.Equal(2, FindLabel(oversized, "Left label").Page);
            var oversizedOwner = FindLabel(oversized, "Anchor paragraph with tail label");
            TestAssert.Equal(2, oversizedOwner.Page);
            TestAssert.Equal(FindLabel(titleControl, "Anchor paragraph with tail label").X, oversizedOwner.X);
            TestAssert.Equal(3, FindLabel(oversized, "After table").Page);
            TestAssert.True(Regex.IsMatch(oversized[1].Content, @"(?m)^262\.75 -36 106 792 re f\b"),
                "The full authored rectangle keeps its original extent through the paper edge.");
            TestAssert.True(Regex.IsMatch(oversized[1].Content, @"(?m)^262\.75 0 226\.75 756 re W n\b"),
                "The shape uses the owning cell clip intersected with the physical sheet.");
            TestAssert.Equal(titleControl.Single().Content, Render(730, title: true).Single().Content);

            var bottomAlignedControl = Render(null, title: true, bottomAlignLeft: true);
            var bottomAlignedSibling = Render(792, title: true, bottomAlignLeft: true);
            TestAssert.Equal(1, bottomAlignedSibling.Length);
            TestAssert.Equal(bottomAlignedControl.Single().Content, bottomAlignedSibling[0].Content);

            var alreadyFresh = Render(792);
            TestAssert.Equal(2, alreadyFresh.Length);
            TestAssert.Equal(1, FindLabel(alreadyFresh, "Left label").Page);
            TestAssert.Equal(2, FindLabel(alreadyFresh, "After table").Page);

            // Two crossing plans target the same preliminary page. The second
            // cannot confirm after the first advances, so retain the fitting plan alone.
            var rejectedCrossing = Render(120, following: [792, 792]);
            var fittingOnly = Render(120, following: [null, null]);
            TestAssert.Equal(fittingOnly.Single().Content, rejectedCrossing.Single().Content);
            TestAssert.True(rejectedCrossing[0].Content.Contains(shape.Value, StringComparison.Ordinal),
                "A rejected oversized placement must preserve an earlier fitting rectangle.");

            // The shape fits initially, but the measured side lines do not fit its height.
            TestAssert.Equal(ordinary.Single().Content, Render(18).Single().Content);
            TestAssert.Equal(ordinary.Single().Content, Render(120, width: 227).Single().Content);
            TestAssert.Equal(ordinary.Single().Content, Render(120, competing: true).Single().Content);

            PdfPage[] Render(int? height, int width = 106, bool competing = false, bool title = false,
                int?[]? following = null, bool bottomAlignLeft = false, bool storedControl = false, bool precedingRun = false)
            {
                var body = RenderTable(height, "Left label", "Anchor paragraph with tail label", width, competing, bottomAlignLeft,
                    storedControl, precedingRun);
                if (title) body = Paragraph("Before table", RectangleOwnerSpacing(12)) + body;
                if (following is not null)
                {
                    for (int i = 0; i < following.Length; i++)
                    {
                        body += Paragraph($"Caption {i}", RectangleOwnerSpacing(12)) +
                            RenderTable(following[i], $"Other left {i}", $"Other anchor label {i}");
                    }
                }
                return RenderFrameBody(body + Paragraph("After table", RectangleOwnerSpacing(12)), 15840, resolver, mode, geometry);
            }

            string RenderTable(int? height, string leftLabel, string anchorLabel, int width = 106,
                bool competing = false, bool bottomAlignLeft = false, bool storedControl = false, bool precedingRun = false)
            {
                const string square = """<wp:wrapSquare wrapText="bothSides"/>""";
                string leftAlignment = bottomAlignLeft ? """<w:vAlign w:val="bottom"/>""" : string.Empty;
                string rectangle = height is not int extent ? string.Empty : OwnerRectangle(extent, false, square, width, "column")
                    .Replace("<wp:anchor ", "<wp:anchor layoutInCell=\"1\" ", StringComparison.Ordinal)
                    .Replace("<w:drawing ", """
                        <mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                          xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                          <mc:Choice Requires="wps"><w:drawing
                        """ + " ", StringComparison.Ordinal)
                    .Replace("</w:drawing>", "</w:drawing></mc:Choice><mc:Fallback/></mc:AlternateContent>", StringComparison.Ordinal);
                if (competing) rectangle += rectangle;
                if (precedingRun) rectangle = "<w:r><w:t>Opening text</w:t></w:r>" + rectangle;
                if (storedControl) rectangle = "<w:sdt><w:sdtContent>" + rectangle + "</w:sdtContent></w:sdt>";
                return $"""
                    <w:tbl><w:tblPr><w:tblW w:w="9070" w:type="dxa"/><w:tblLayout w:type="fixed"/>
                      <w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
                      </w:tblPr><w:tblGrid><w:gridCol w:w="4535"/><w:gridCol w:w="4535"/></w:tblGrid>
                      <w:tr><w:tc><w:tcPr><w:tcW w:w="4535" w:type="dxa"/>{leftAlignment}</w:tcPr>
                          {Paragraph(leftLabel, RectangleOwnerSpacing(12))}</w:tc>
                        <w:tc><w:tcPr><w:tcW w:w="4535" w:type="dxa"/><w:vAlign w:val="bottom"/></w:tcPr>
                          <w:p><w:pPr>{RectangleOwnerSpacing(12)}</w:pPr>{rectangle}<w:r><w:t>{anchorLabel}</w:t></w:r></w:p>
                        </w:tc></w:tr></w:tbl>
                    """;
            }
        }
    }

    public static void DocxRightSquareExtendsItsRowWithoutMovingClearText()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (mode, geometry) in Views())
        {
            var ordinary = Render();
            var wrapped = Render(48);
            foreach (string label in new[] { "First cell line", "Square owner", "Third cell line" })
                TestAssert.Equal(FindLabel(ordinary, label), FindLabel(wrapped, label));

            var fill = Regex.Match(wrapped.Single().Content, @"(?m)^528 ([.0-9]+) 48 48 re f\b");
            TestAssert.True(fill.Success, "The square must fill the right side of the measured row.");
            double bottom = double.Parse(fill.Groups[1].Value, CultureInfo.InvariantCulture);
            TestAssert.True(Math.Abs(FindLabel(ordinary, "After table").Y - FindLabel(wrapped, "After table").Y - 12) < .001,
                "The square extends the row by the difference in occupied height.");
            TestAssert.True(FindLabel(wrapped, "Third cell line").Y > bottom && FindLabel(wrapped, "After table").Y < bottom,
                "The third line remains beside the square and the following paragraph clears the row.");

            TestAssert.Equal(ordinary.Single().Content, Render(24).Single().Content);
            TestAssert.Equal(ordinary.Single().Content, Render(48, squareWidth: 492).Single().Content);
            TestAssert.Equal(Render(grid: 10400).Single().Content, Render(48, grid: 10400).Single().Content);
            foreach (string boundary in new[] { "paragraph", "cell", "row", "table" })
            {
                TestAssert.Equal(wrapped.Single().Content, Render(48, storedBoundary: boundary).Single().Content);
                TestAssert.Equal(ordinary.Single().Content, Render(48, squareWidth: 492, storedBoundary: boundary).Single().Content);
            }

            const string permissionStart = """<w:permStart w:id="901" w:edGrp="everyone"/>""";
            const string permissionEnd = """<w:permEnd w:id="901"/>""";
            TestAssert.Equal(wrapped.Single().Content,
                Render(48, beforeRectangle: permissionStart, afterRectangle: permissionEnd).Single().Content);
            TestAssert.Equal(wrapped.Single().Content,
                Render(48, beforeRectangle: permissionStart, afterRectangle: permissionEnd, joinOwnerText: true).Single().Content);
            const string commentStart = """<w:commentRangeStart w:id="901"/>""";
            const string commentEnd = """<w:commentRangeEnd w:id="901"/>""";
            TestAssert.Equal(Render(beforeRectangle: commentStart, afterRectangle: commentEnd).Single().Content,
                Render(48, beforeRectangle: commentStart, afterRectangle: commentEnd).Single().Content);

            PdfPage[] Render(int? height = null, int grid = 10800, int squareWidth = 48,
                string beforeRectangle = "", string afterRectangle = "", bool joinOwnerText = false, string? storedBoundary = null)
            {
                string spacing = RectangleOwnerSpacing(12);
                string rectangle = height is not int extent ? string.Empty :
                    OwnerRectangle(extent, false, """<wp:wrapSquare wrapText="bothSides"/>""", squareWidth)
                        .Replace("<wp:anchor ", "<wp:anchor layoutInCell=\"1\" ", StringComparison.Ordinal)
                        .Replace("""<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset>""",
                            """<wp:positionH relativeFrom="margin"><wp:align>right</wp:align>""", StringComparison.Ordinal)
                        .Replace("""<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset>""",
                            """<wp:positionV relativeFrom="margin"><wp:align>bottom</wp:align>""", StringComparison.Ordinal);
                const string label = "<w:t>Square owner</w:t>";
                string ownerText = $"<w:r>{label}</w:r>";
                if (joinOwnerText)
                {
                    rectangle = rectangle.Replace("</w:r>", $"{label}</w:r>", StringComparison.Ordinal);
                    ownerText = "";
                }
                string owner = $"<w:p><w:pPr>{spacing}</w:pPr>{beforeRectangle}{rectangle}{afterRectangle}{ownerText}</w:p>";
                string cell = $"""
                    <w:tc><w:tcPr><w:tcW w:w="{grid}" w:type="dxa"/></w:tcPr>
                      {Paragraph("First cell line", spacing)}
                      {Wrap("paragraph", owner)}
                      {Paragraph("Third cell line", spacing)}
                    </w:tc>
                    """;
                string row = $"<w:tr>{Wrap("cell", cell)}</w:tr>";
                string table = $"""
                    <w:tbl><w:tblPr><w:tblW w:w="{grid}" w:type="dxa"/><w:tblLayout w:type="fixed"/>
                      <w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
                      </w:tblPr><w:tblGrid><w:gridCol w:w="{grid}"/></w:tblGrid>
                      {Wrap("row", row)}
                    </w:tbl>
                    """;
                string body = Wrap("table", table) + Paragraph("After table", spacing);
                return RenderFrameBody(body, 15840, resolver, mode, geometry);

                string Wrap(string boundary, string content) => boundary == storedBoundary ? StoredRectangleOwner(content) : content;
            }
        }
    }

    public static void DocxStaticCellColumnPictureUsesItsMeasuredCellOrigin()
    {
        const int offset = 180, cellLeft = 72 + 156;
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        var donor = ReadParts(CreateDocument());
        XElement document = XElement.Parse(System.Text.Encoding.UTF8.GetString(donor["word/document.xml"]));
        XElement owner = document.Descendants(w + "p").Single();
        owner.ReplaceWith(Paragraph("Body label"));
        XElement anchor = owner.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        var position = anchor.Element(wp + "positionH")!;
        var verticalPosition = anchor.Element(wp + "positionV")!;
        var header = new XElement(w + "hdr", document.Attributes(),
            new XElement(w + "tbl",
                new XElement(w + "tblPr", Width("tblW", 9360),
                    new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")),
                    new XElement(w + "tblCellMar", new[] { "top", "left", "bottom", "right" }.Select(edge => Width(edge, 0)))),
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 3120)),
                    new XElement(w + "gridCol", new XAttribute(w + "w", 6240))),
                new XElement(w + "tr", Cell(3120, Paragraph("Left cell label")), Cell(6240, owner))));
        document.Descendants(w + "sectPr").Single().AddFirst(new XElement(w + "headerReference",
            new XAttribute(w + "type", "default"), new XAttribute(r + "id", "rIdHeader1")));
        XElement row = header.Descendants(w + "tr").Single();
        XElement pictureCellProperties = row.Elements(w + "tc").Last().Element(w + "tcPr")!;
        var resolver = new PortableRenderingTests.PinnedResolver();

        foreach (var (mode, geometry) in Views())
        {
            PdfPage actual = Paint("column", offset, true);
            TestAssert.Equal((double)(cellLeft + offset), PaintedFrame(actual)[2]);
            TestAssert.Equal(Paint("page", cellLeft + offset, true).Content, actual.Content);
            TestAssert.Equal(72d + offset, PaintedFrame(Paint("column", offset, false))[2]);
            _ = PortableRenderingTests.ReadPaintedSourceLabels(actual, ["Left cell label", "Body label"]);

            CheckAlignment(minimumHeightTwips: 960, pictureFits: false);
            CheckAlignment(minimumHeightTwips: 2400, pictureFits: true);
            TestAssert.True(PaintedFrame(Paint("column", offset, true, 2400, "top", "page"))
                .SequenceEqual(PaintedFrame(Paint("column", offset, true, 2400, "bottom", "page"))),
                "A paper-relative anchor ignores cell alignment.");

            void CheckAlignment(int minimumHeightTwips, bool pictureFits)
            {
                PdfPage top = Paint("column", offset, true, minimumHeightTwips, "top");
                PdfPage bottom = Paint("column", offset, true, minimumHeightTwips, "bottom");
                PdfPage center = Paint("column", offset, true, minimumHeightTwips, "center");
                var topFrame = PaintedFrame(top);
                // The visible left-cell line supplies the physical row clip
                // independently of the picture's computed anchor.
                double rowBottom = DocxNoteClippingTests.ReadPhysicalPaintFrames(top)
                    .Where(paint => paint.Clip.X == 72d && paint.Clip.Width == 156d)
                    .Select(paint => paint.Clip.Y).Distinct().Single();
                TestAssert.Equal(pictureFits, topFrame[3] > rowBottom);
                double expectedBottom = Math.Min(topFrame[3], rowBottom);
                TestAssert.Equal(Math.Round(expectedBottom, 3), Math.Round(PaintedFrame(bottom)[3], 3));
                TestAssert.Equal(Math.Round((expectedBottom + topFrame[3]) / 2d, 3), Math.Round(PaintedFrame(center)[3], 3));
                foreach (PdfPage page in new[] { bottom, center })
                {
                    TestAssert.True(topFrame.Take(3).SequenceEqual(PaintedFrame(page).Take(3)),
                        "Cell alignment retains the horizontal position and authored picture size.");
                    foreach (string label in new[] { "Left cell label", "Body label" })
                        TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(top, label)
                            .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(page, label)),
                            "Picture alignment leaves table and body text in place.");
                }
            }

            PdfPage Paint(string reference, int x, bool inCell, int? minimumHeightTwips = null,
                string? alignment = null, string verticalReference = "paragraph")
            {
                position.SetAttributeValue("relativeFrom", reference);
                position.ReplaceNodes(new XElement(wp + "posOffset", x * 12700));
                verticalPosition.SetAttributeValue("relativeFrom", verticalReference);
                anchor.SetAttributeValue("layoutInCell", inCell ? 1 : 0);
                row.Element(w + "trPr")?.Remove();
                if (minimumHeightTwips is int minimum)
                    row.AddFirst(new XElement(w + "trPr", new XElement(w + "trHeight",
                        new XAttribute(w + "val", minimum), new XAttribute(w + "hRule", "atLeast"))));
                pictureCellProperties.Element(w + "vAlign")?.Remove();
                if (alignment is not null)
                    pictureCellProperties.Add(new XElement(w + "vAlign", new XAttribute(w + "val", alignment)));
                string input = TestFixtures.WriteDocxHeaderImage(document.ToString(SaveOptions.DisableFormatting),
                    header.ToString(SaveOptions.DisableFormatting), donor["word/media/image1.png"]);
                return Render(input, resolver, mode, geometry).Single();
            }
        }

        XElement Paragraph(string text) => new(w + "p", new XElement(w + "r", new XElement(w + "t", text)));
        XElement Width(string name, int twips) => new(w + name, new XAttribute(w + "w", twips), new XAttribute(w + "type", "dxa"));
        XElement Cell(int twips, XElement paragraph) => new(w + "tc", new XElement(w + "tcPr", Width("tcW", twips)), paragraph);
    }

    public static void DocxHeaderMarginPictureUsesDisplacedBodyEdges()
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        var donor = ReadParts(CreateDocument());
        XElement document = XElement.Parse(System.Text.Encoding.UTF8.GetString(donor["word/document.xml"]));
        XElement headerParagraph = document.Descendants(w + "p").Single();
        headerParagraph.ReplaceWith(Line("Body"));
        headerParagraph.AddFirst(Line("Header").Element(w + "pPr")!);
        headerParagraph.Add(Line("Header").Element(w + "r")!);
        XElement anchor = headerParagraph.Descendants(wp + "anchor").Single();
        anchor.SetAttributeValue("behindDoc", "1");
        anchor.Element(wp + "wrapSquare")!.ReplaceWith(new XElement(wp + "wrapNone"));
        anchor.Element(wp + "positionH")!.ReplaceWith(new XElement(wp + "positionH",
            new XAttribute("relativeFrom", "page"), new XElement(wp + "posOffset", 300 * 12700)));
        var header = new XElement(w + "hdr", document.Attributes(), headerParagraph);
        var footer = new XElement(w + "ftr", Line("FOOTER", 4560));
        XElement section = document.Descendants(w + "sectPr").Single();
        XElement margins = section.Element(w + "pgMar")!;
        margins.SetAttributeValue(w + "top", 400);
        margins.SetAttributeValue(w + "bottom", 400);
        section.AddFirst(new XElement(w + "headerReference", new XAttribute(w + "type", "default"),
            new XAttribute(r + "id", "rIdHeader1")));
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var view in Views())
        {
            // At 36 pt from its edge, each 12 pt static line displaces the
            // nominal body boundary by 28 pt. Letter's extent stays 792 pt.
            PdfPage centerPlain = Paint(view, "margin", "center", 0, 0);
            PdfPage centerHeader = Paint(view, "margin", "center", 36, 0);
            PdfPage centerBoth = Paint(view, "margin", "center", 36, 36);
            PdfPage bottomBoth = Paint(view, "margin", "bottom", 36, 36, 60);
            PdfPage paperBoth = Paint(view, "page", "bottom", 36, 36, 60);
            PdfPage paperPlain = Paint(view, "page", "bottom", 0, 0, 60);
            PdfPage fixedBottom = Paint(view, "margin", "bottom", 36, 36, 60, fixedBottom: true);
            TestAssert.Equal(391d, PaintedFrame(centerPlain)[3]);
            TestAssert.Equal(377d, PaintedFrame(centerHeader)[3]);
            TestAssert.Equal(391d, PaintedFrame(centerBoth)[3]);
            TestAssert.True(PaintedFrame(bottomBoth).SequenceEqual(new double[] { 40, 60, 300, 48 }),
                "The bottom-aligned image clears the displaced footer without resizing.");
            TestAssert.True(PaintedFrame(paperBoth).SequenceEqual(new double[] { 40, 60, 300, 0 }),
                "Page alignment stays attached to the physical paper edge.");
            TestAssert.True(PaintedFrame(paperPlain).SequenceEqual(PaintedFrame(paperBoth)),
                "Static story height does not affect a page-relative anchor.");
            TestAssert.True(PaintedFrame(fixedBottom).SequenceEqual(new double[] { 40, 60, 300, 20 }),
                "The signed fixed bottom margin keeps its original anchor edge.");
            TestAssert.Equal(TextPaint(paperBoth), TextPaint(bottomBoth));
        }

        static string TextPaint(PdfPage page) => string.Join("\n",
            Regex.Matches(page.Content, @"\bBT\b[\s\S]*?\bET\b").Select(match => match.Value));

        XElement Line(string label, int left = 0) => new(w + "p",
            new XElement(w + "pPr",
                new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                    new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "exact")),
                new XElement(w + "ind", new XAttribute(w + "left", left))),
            new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", 20))),
                new XElement(w + "t", label)));

        PdfPage Paint((OoxPdfDocxMarkupMode Mode, OoxPdfDocxMarkupGeometryMode Geometry) view, string relative, string align, int headerDistance, int footerDistance, int height = 10, bool fixedBottom = false)
        {
            margins.SetAttributeValue(w + "bottom", fixedBottom ? -400 : 400);
            margins.SetAttributeValue(w + "header", headerDistance * 20);
            margins.SetAttributeValue(w + "footer", footerDistance * 20);
            anchor.Element(wp + "extent")!.ReplaceAttributes(new XAttribute("cx", 40 * 12700), new XAttribute("cy", height * 12700));
            anchor.Element(wp + "positionV")!.ReplaceWith(new XElement(wp + "positionV",
                new XAttribute("relativeFrom", relative), new XElement(wp + "align", align)));
            section.Elements(w + "footerReference").Remove();
            if (footerDistance != 0)
                section.AddFirst(new XElement(w + "footerReference", new XAttribute(w + "type", "default"),
                    new XAttribute(r + "id", "rIdFooter1")));
            var parts = ReadParts(TestFixtures.WriteDocxHeaderImage(document.ToString(SaveOptions.DisableFormatting),
                header.ToString(SaveOptions.DisableFormatting), donor["word/media/image1.png"]));
            if (footerDistance != 0)
            {
                XElement relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
                relationships.Add(new XElement(relationships.Name.Namespace + "Relationship",
                    new XAttribute("Id", "rIdFooter1"), new XAttribute("Type", r.NamespaceName + "/footer"),
                    new XAttribute("Target", "footer1.xml")));
                parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
                parts["word/footer1.xml"] = TestFixtures.Utf8(footer.ToString(SaveOptions.DisableFormatting));
                XElement types = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
                types.Add(new XElement(types.Name.Namespace + "Override", new XAttribute("PartName", "/word/footer1.xml"),
                    new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")));
                parts["[Content_Types].xml"] = TestFixtures.Utf8(types.ToString(SaveOptions.DisableFormatting));
            }
            return Render(TestFixtures.WriteTempPackage(".docx", parts), resolver, view.Mode, view.Geometry).Single();
        }
    }

    public static void DocxGlyphlessTablePicturesSurviveNestedCellsAndHeaders()
    {
        byte[] png = TestFixtures.CreateRgbPng(1, 1, [0, 255, 0]);
        string nested = TestFixtures.WriteDocxInlinePng($"""
            <w:tbl>
              <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
              <w:tr><w:tc>
                <w:tbl>
                  <w:tblGrid><w:gridCol w:w="2880"/></w:tblGrid>
                  <w:tr><w:tc><w:p>{TestFixtures.DocxInlinePngRun}</w:p></w:tc></w:tr>
                </w:tbl>
                <w:p/>
              </w:tc></w:tr>
            </w:tbl>
            """, png);
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        XElement source = XElement.Parse(System.Text.Encoding.UTF8.GetString(ReadParts(nested)["word/document.xml"]));
        XElement body = source.Element(w + "body")!;
        XElement table = body.Element(w + "tbl")!;
        var header = new XElement(w + "hdr", source.Attributes(), table.Descendants(w + "tbl").Single());
        table.ReplaceWith(new XElement(w + "p"));
        XElement section = body.Element(w + "sectPr")!;
        section.AddFirst(new XElement(w + "headerReference",
            new XAttribute(w + "type", "default"), new XAttribute(r + "id", "rIdHeader1")));
        section.Add(new XElement(w + "pgMar", new XAttribute(w + "top", "2880"), new XAttribute(w + "header", "360")));
        string staticCell = TestFixtures.WriteDocxHeaderImage(source.ToString(SaveOptions.DisableFormatting),
            header.ToString(SaveOptions.DisableFormatting), png);

        foreach (var (mode, geometry) in Views())
        foreach (var (input, expectedClips) in new[] { (nested, 2), (staticCell, 1) })
        {
            PdfPage page = Render(input, new EmptyProgramResolver(), mode, geometry).Single();
            TestAssert.Equal(0, page.Fonts.Count);
            double[] frame = PaintedFrame(page);
            TestAssert.Equal(72d, frame[0]);
            TestAssert.Equal(72d, frame[1]);
            MatchCollection clips = Regex.Matches(page.Content,
                @"([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re W n");
            TestAssert.Equal(expectedClips, clips.Count);
            foreach (Match clip in clips)
            {
                double x = Coordinate(1), y = Coordinate(2);
                TestAssert.True(frame[2] >= x - .001d && frame[3] >= y - .001d &&
                    frame[2] + frame[0] <= x + Coordinate(3) + .001d &&
                    frame[3] + frame[1] <= y + Coordinate(4) + .001d,
                    "Every containing cell clip must retain the full picture.");

                double Coordinate(int index) => double.Parse(clip.Groups[index].Value, CultureInfo.InvariantCulture);
            }
        }
    }

    public static void DocxGlyphlessMergedPictureAppearsOnceAcrossPages()
    {
        const string uri = "https://example.invalid/merged-picture";
        byte[] png = TestFixtures.CreateRgbPng(1, 1, [0, 255, 0]);
        string plain = WriteTable(merge: false);
        string merged = WriteTable(merge: true);
        string samePage = WriteTable(merge: true, pageHeight: 6300);
        string tooTall = WriteTable(merge: true, pictureHeight: 1397000);
        string fitted = WriteTable(merge: true, columnWidth: 840);
        string pageClipped = WriteTable(merge: true, pageWidth: 1800);

        var resolver = new EmptyProgramResolver();
        foreach (var (mode, geometry) in Views())
        {
            PdfPage[] control = Render(plain, resolver, mode, geometry);
            PdfPage[] pages = Render(merged, resolver, mode, geometry);
            TestAssert.Equal(3, control.Length);
            TestAssert.Equal(3, pages.Length);
            TestAssert.True(pages.All(page => page.Fonts.Count == 0), "The picture-only table needs no font program.");
            TestAssert.True(PaintedFrame(control[0]).SequenceEqual(PaintedFrame(pages[0])),
                "The merged restart paints the whole source picture in the same frame as the ordinary cell.");
            TestAssert.Equal(1, pages[0].Images.Count);
            TestAssert.True(pages.Skip(1).All(page => page.Images.Count == 0),
                "Following pages keep the merge continuation without replaying the source picture.");

            PdfLinkAnnotation controlLink = AssertLinkMatchesPicture(control[0]);
            TestAssert.Equal(controlLink, AssertLinkMatchesPicture(pages[0]));
            TestAssert.True(pages.Skip(1).All(page => page.Annotations.Count == 0),
                "Continuations do not create additional source links.");
            AssertLinkMatchesPicture(Render(samePage, resolver, mode, geometry).Single());
            var fittedLink = AssertLinkMatchesPicture(Render(fitted, resolver, mode, geometry)[0]);
            TestAssert.True(fittedLink.Width < controlLink.Width, "The link follows the complete fitted picture.");

            PdfPage[] cropped = Render(pageClipped, resolver, mode, geometry);
            double[] croppedFrame = PaintedFrame(cropped[0]);
            TestAssert.True(croppedFrame[2] < cropped[0].Width && croppedFrame[2] + croppedFrame[0] > cropped[0].Width,
                "The paper edge must cross the painted picture.");
            TestAssert.True(cropped.All(page => page.Annotations.Count == 0),
                "A partially visible picture has no complete link rectangle.");
            PdfPage[] oversized = Render(tooTall, resolver, mode, geometry);
            PaintedFrame(oversized[0]);
            TestAssert.True(oversized.All(page => page.Annotations.Count == 0),
                "An oversized source without complete frame ownership remains unlinked.");
        }

        static PdfLinkAnnotation AssertLinkMatchesPicture(PdfPage page)
        {
            double[] image = PaintedFrame(page);
            PdfLinkAnnotation link = page.Annotations.Single();
            TestAssert.Equal(uri, link.Uri);
            TestAssert.True(new[] { link.Width, link.Height, link.X, link.Y }.Zip(image)
                .All(pair => Math.Abs(pair.First - pair.Second) < .002d),
                "The authored URI covers the physical outline of the painted source image.");
            return link;
        }

        string WriteTable(bool merge, int pageHeight = 3160, int pictureHeight = 457200, int columnWidth = 2400, int pageWidth = 12240)
        {
            string picture = TestFixtures.DocxInlinePngRun.Replace(
                "cy=\"914400\"", FormattableString.Invariant($"cy=\"{pictureHeight}\""), StringComparison.Ordinal);
            string rows = string.Concat(Enumerable.Range(0, 3).Select(index => $$"""
                <w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="1600" w:hRule="exact"/></w:trPr>
                  <w:tc><w:tcPr><w:tcW w:type="dxa" w:w="{{columnWidth}}"/>{{(merge ? index == 0 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>" : "")}}</w:tcPr>
                    <w:p>{{(index == 0 ? picture : "")}}</w:p>
                  </w:tc>
                </w:tr>
                """));
            var parts = ReadParts(TestFixtures.WriteDocxInlinePng($"""
                <w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="{columnWidth}"/><w:tblLayout w:type="fixed"/></w:tblPr>
                  <w:tblGrid><w:gridCol w:w="{columnWidth}"/></w:tblGrid>{rows}
                </w:tbl>
                """, png));
            XNamespace w = OoxNamespaces.WordprocessingNamespace;
            XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
            XElement document = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
            document.Descendants(wp + "extent").Single().AddAfterSelf(
                new XElement(wp + "docPr", new XAttribute("id", 1), new XAttribute("name", "Linked picture"),
                    new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdPictureLink"))));
            XElement section = document.Descendants(w + "sectPr").Single();
            XElement size = section.Element(w + "pgSz")!;
            size.SetAttributeValue(w + "h", pageHeight);
            size.SetAttributeValue(w + "w", pageWidth);
            section.Add(new XElement(w + "pgMar", new XAttribute(w + "top", 480), new XAttribute(w + "bottom", 480),
                new XAttribute(w + "left", 720), new XAttribute(w + "right", 720)));
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            const string relationshipPart = "word/_rels/document.xml.rels";
            XElement relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[relationshipPart]));
            relationships.Add(new XElement(relationships.Name.Namespace + "Relationship",
                new XAttribute("Id", "rIdPictureLink"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
                new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
            parts[relationshipPart] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }
    }

    public static void DocxGlyphlessInlineBoxPicturesSurviveWithoutFontPrograms()
    {
        byte[] png = TestFixtures.CreateRgbPng(1, 1, [0, 255, 0]);
        string box = PictureBoxParagraph(floating: false, height: 90);
        string body = TestFixtures.WriteDocxInlinePng(box, png);
        string cell = TestFixtures.WriteDocxInlinePng($"""
            <w:tbl>
              <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
              <w:tr><w:tc>{box}</w:tc></w:tr>
            </w:tbl>
            """, png);
        foreach (var (mode, geometry) in Views())
        foreach (string input in new[] { body, cell })
        {
            ReadGreenPictureFrame(Render(input, new EmptyProgramResolver(), mode, geometry).Single());
        }
    }

    public static void DocxGlyphlessFloatingBoxPicturesKeepTheirViewport()
    {
        byte[] png = TestFixtures.CreateRgbPng(1, 1, [0, 255, 0]);
        var controls = new[] { 96, 24 }.Select(height =>
            (Input: TestFixtures.WriteDocxInlinePng(PictureBoxParagraph(floating: true, height), png), Height: height)).ToArray();
        foreach (var (mode, geometry) in Views())
        foreach (var (input, height) in controls)
        {
            PdfPage page = Render(input, new EmptyProgramResolver(), mode, geometry).Single();
            double[] frame = ReadGreenPictureFrame(page);
            TestAssert.Equal(145d, frame[2]);
            TestAssert.Equal(page.Height - 217d, frame[3]);
            string imagePaint = "/" + page.Images.Single().ResourceName + " Do";
            var paint = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).Single(item => item.Block == imagePaint);
            TestAssert.Equal(new PdfRectangle(145d, page.Height - 143d - height, 94d, height - 2d), paint.Clip);
        }
    }

    public static void DocxGlyphlessInlinePicturesAndBoxesFollowSourceOrder()
    {
        var parts = ReadParts(TestFixtures.WriteDocxInlinePng(PictureBoxParagraph(floating: false, height: 90),
            TestFixtures.CreateRgbPng(1, 1, [0, 255, 0])));
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        const string documentPart = "word/document.xml";
        AddBluePicturePart(parts);
        XElement seed = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[documentPart]));
        var cases = new[]
        {
            (true, 0, 96, 0, false), (false, 0, 96, 0, false),
            (true, 4000, 96, 0, false), (false, 4000, 96, 0, false),
            (true, 2800, 96, 0, true),
            (true, 3600, 216, 0, true), (false, 3600, 216, 0, true),
            (true, 3600, 162, 720, true), (false, 3600, 162, 720, true)
        };
        foreach (var (boxFirst, width, boxWidth, firstLineIndent, wraps) in cases)
        {
            var document = new XElement(seed);
            var host = document.Element(w + "body")!.Element(w + "p")!;
            var box = host.Element(w + "r")!;
            box.Descendants(wp + "extent").First().SetAttributeValue("cx", boxWidth * 12700);
            if (firstLineIndent != 0)
                host.AddFirst(new XElement(w + "pPr", new XElement(w + "ind", new XAttribute(w + "firstLine", firstLineIndent))));
            var picture = new XElement(box.Descendants(w + "txbxContent").Single().Element(w + "p")!.Element(w + "r")!);
            picture.Descendants(a + "blip").Single().SetAttributeValue(r + "embed", "rIdBlue");
            if (boxFirst) box.AddAfterSelf(picture);
            else box.AddBeforeSelf(picture);
            if (width != 0)
                host.ReplaceWith(new XElement(w + "tbl",
                    new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", width))),
                    new XElement(w + "tr", new XElement(w + "tc", host))));
            parts[documentPart] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            string input = TestFixtures.WriteTempPackage(".docx", parts);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage page = Render(input, new EmptyProgramResolver(), mode, geometry).Single();
                TestAssert.Equal(0, page.Fonts.Count);
                var frames = new Dictionary<int, double[]>();
                foreach (PdfImageResource image in page.Images)
                {
                    frames.Add(ReadPictureGreenChannel(image), PaintedFrame(page, image));
                }
                double[] boxed = frames[255], direct = frames[0];
                TestAssert.Equal(72d, boxed[0]);
                TestAssert.Equal(72d, direct[0]);
                if (wraps)
                {
                    double[] first = boxFirst ? boxed : direct, next = boxFirst ? direct : boxed;
                    TestAssert.True(first[3] >= next[3] + next[1],
                        "The later picture wraps below the source-first item in the current line frame.");
                }
                else
                {
                    TestAssert.True(Math.Abs(boxed[3] - direct[3]) < 72d, "Both pictures fit the same line.");
                    TestAssert.True(boxFirst ? boxed[2] + boxed[0] <= direct[2] : direct[2] + direct[0] <= boxed[2],
                        "The pictured objects follow the authored run order.");
                }
            }
        }
    }

    public static void DocxGlyphlessTextBoxChildPicturesUseTheAvailableLine()
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        const string documentPart = "word/document.xml";
        byte[] png = TestFixtures.CreateRgbPng(1, 1, [0, 255, 0]);
        foreach (var (floating, width, blueFirst) in new[] { (true, 180, false), (true, 180, true), (false, 180, false), (true, 110, false) })
        {
            var parts = ReadParts(TestFixtures.WriteDocxInlinePng(PictureBoxParagraph(floating, height: 78), png));
            var document = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[documentPart]));
            document.Descendants(wp + "extent").First().SetAttributeValue("cx", width * 12700);
            var green = document.Descendants(w + "txbxContent").Single().Element(w + "p")!.Element(w + "r")!;
            var blue = new XElement(green);
            blue.Descendants(a + "blip").Single().SetAttributeValue(r + "embed", "rIdBlue");
            if (blueFirst) green.AddBeforeSelf(blue);
            else green.AddAfterSelf(blue);
            AddBluePicturePart(parts, document);
            parts[documentPart] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            string input = TestFixtures.WriteTempPackage(".docx", parts);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage page = Render(input, new EmptyProgramResolver(), mode, geometry).Single();
                TestAssert.Equal(0, page.Fonts.Count);
                var paints = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).ToArray();
                var images = page.Images.ToDictionary(ReadPictureGreenChannel, image =>
                    paints.Single(paint => paint.Block == "/" + image.ResourceName + " Do"));
                var first = images[blueFirst ? 0 : 255];
                var second = images[blueFirst ? 255 : 0];
                TestAssert.True(PictureFitsViewport(first), "The first 72pt picture retains its full paint.");
                TestAssert.Equal(width == 180 ? 2 : 1, page.Annotations.Count);
                AssertPictureLink(page, blueFirst ? "blue" : "green", first);
                if (width == 180)
                {
                    TestAssert.True(PictureFitsViewport(second), "The second 72pt picture fits inside the same viewport.");
                    TestAssert.Equal(first.Transform.M32, second.Transform.M32);
                    TestAssert.Equal(first.Transform.M31 + 72f, second.Transform.M31);
                    AssertPictureLink(page, blueFirst ? "green" : "blue", second);
                }
                else
                {
                    TestAssert.True(second.Transform.M32 + 72f <= first.Transform.M32 && !PictureFitsViewport(second),
                        "The narrow viewport wraps and clips the second picture.");
                }
            }
        }

    }

    public static void DocxGlyphlessCellPicturesUseTheCellWidthWithTextSizing()
    {
        foreach (string textSizing in new[] { "", "<w:noWrap/>", "<w:tcFitText/>" })
        foreach (string hidden in new[] { "", "<w:r><w:rPr><w:vanish/></w:rPr><w:t>Hidden annotation source</w:t></w:r>" })
        {
            string input = WriteLinkedCellPictures(textSizing, hidden);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage page = Render(input, new EmptyProgramResolver(), mode, geometry).Single();
                TestAssert.Equal(0, page.Fonts.Count);
                AssertStackedCellPictureLinks(page);
            }
        }
    }

    public static void DocxCellTextSizingPreservesPicturesAndCaption()
    {
        const string caption = "<w:r><w:t>Visible label</w:t></w:r>";
        foreach (string layout in new[] { "fixed", "autofit" })
        {
            string ordinary = WriteLinkedCellPictures("", caption, layout);
            string[] sources =
            [
                WriteLinkedCellPictures("<w:noWrap/>", caption, layout),
                WriteLinkedCellPictures("<w:tcFitText/>", caption, layout)
            ];
            foreach (var (mode, geometry) in Views())
            {
                var resolver = new EmptyProgramResolver();
                PdfPage baseline = Render(ordinary, resolver, mode, geometry).Single();
                foreach (string source in sources)
                {
                    PdfPage flagged = Render(source, resolver, mode, geometry).Single();
                    AssertStackedCellPictureLinks(flagged);
                    string text = new(FallbackFontMetricsTests.ReadGlyphs(flagged.Content)
                        .Where(glyph => glyph.Code != ' ').Select(glyph => (char)glyph.Code).ToArray());
                    TestAssert.Equal("Visiblelabel", text);
                    TestAssert.Equal(baseline.Content, flagged.Content);
                }
            }
        }
    }

    public static void DocxGlyphlessAutofitHonorsFixedNoWrapWidthFloors()
    {
        const int greenWidth = 120;
        foreach (var (noWrap, blueWidth, columnWidth) in new[] { (true, 40, 130), (false, 40, 90), (true, 82, 90) })
        {
            string green = TestFixtures.DocxInlinePngRun.Replace("cx=\"914400\"", "cx=\"1524000\"", StringComparison.Ordinal);
            string blue = TestFixtures.DocxInlinePngRun.Replace("rIdImage1", "rIdBlue", StringComparison.Ordinal)
                .Replace("cx=\"914400\"", FormattableString.Invariant($"cx=\"{blueWidth * 12700}\""), StringComparison.Ordinal);
            string textSizing = noWrap ? "<w:noWrap/>" : "";
            string input = WriteLinkedCellPictureDocument($"""
                <w:tbl>
                  <w:tblPr><w:tblW w:w="3600" w:type="dxa"/><w:tblLayout w:type="autofit"/></w:tblPr>
                  <w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="2600"/></w:tblGrid>
                  <w:tr>
                    <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/>{textSizing}</w:tcPr><w:p>{green}</w:p></w:tc>
                    <w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr><w:p>{blue}</w:p></w:tc>
                  </w:tr>
                </w:tbl>
                """);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage page = Render(input, new EmptyProgramResolver(), mode, geometry).Single();
                TestAssert.Equal(0, page.Fonts.Count);
                var paints = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).ToArray();
                var images = page.Images.ToDictionary(ReadPictureGreenChannel, image =>
                    paints.Single(paint => paint.Block == "/" + image.ResourceName + " Do"));
                var left = images[255];
                var right = images[0];
                TestAssert.True(Math.Abs(right.Transform.M31 - left.Transform.M31 - columnWidth) < .002d,
                    "Only the fixed noWrap cell with a peer that can shrink receives its 130pt width.");
                TestAssert.Equal(2, page.Annotations.Count);
                TestAssert.True(PictureFitsViewport(right, blueWidth), "The peer keeps its full picture.");
                AssertPictureLink(page, "blue", right);
                if (columnWidth == 130)
                {
                    TestAssert.True(PictureFitsViewport(left, greenWidth), "The authored width restores the full wide picture.");
                    AssertPictureLink(page, "green", left);
                }
                else
                {
                    TestAssert.True(!PictureFitsViewport(left, greenWidth), "The proportional control clips the wide picture.");
                    var link = page.Annotations.Single(annotation => annotation.Uri == "https://example.invalid/green");
                    TestAssert.True(link.Width > 80d && link.Width < 90d, "The clipped picture retains its visible click area.");
                }
            }
        }
    }

    private static string WriteLinkedCellPictures(string textSizing, string trailingRun, string layout = "fixed")
    {
        string picture = TestFixtures.DocxInlinePngRun;
        string blue = picture.Replace("rIdImage1", "rIdBlue", StringComparison.Ordinal);
        string table = $"""
            <w:tbl>
              <w:tblPr><w:tblW w:w="2200" w:type="dxa"/><w:tblLayout w:type="{layout}"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="2200"/></w:tblGrid>
              <w:tr><w:tc><w:tcPr><w:tcW w:w="2200" w:type="dxa"/>{textSizing}</w:tcPr>
                <w:p>{picture}{blue}{trailingRun}</w:p></w:tc></w:tr>
            </w:tbl>
            """;
        return WriteLinkedCellPictureDocument(table);
    }

    private static string WriteLinkedCellPictureDocument(string body)
    {
        const string documentPart = "word/document.xml";
        byte[] green = TestFixtures.CreateRgbPng(1, 1, [0, 255, 0]);
        string seed = TestFixtures.WriteDocxInlinePng(body, green);
        try
        {
            var parts = ReadParts(seed);
            var document = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[documentPart]));
            AddBluePicturePart(parts, document);
            parts[documentPart] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            return TestFixtures.WriteTempPackage(".docx", parts);
        }
        finally { File.Delete(seed); }
    }

    private static void AssertStackedCellPictureLinks(PdfPage page)
    {
        var paints = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).ToArray();
        var images = page.Images.ToDictionary(ReadPictureGreenChannel, image =>
            paints.Single(paint => paint.Block == "/" + image.ResourceName + " Do"));
        var first = images[255];
        var second = images[0];
        TestAssert.True(PictureFitsViewport(first) && PictureFitsViewport(second),
            "The automatic row retains the full paint of both 72pt pictures.");
        TestAssert.True(second.Transform.M32 + 72f <= first.Transform.M32,
            "The source-second picture wraps within the physical cell width.");
        TestAssert.Equal(2, page.Annotations.Count);
        AssertPictureLink(page, "green", first);
        AssertPictureLink(page, "blue", second);
    }

    private static bool PictureFitsViewport(DocxNoteClippingTests.PhysicalPaintFrame paint, float width = 72f) =>
        paint.Transform.M11 == width && paint.Transform.M22 == 72f &&
        paint.Transform.M31 >= paint.Clip.X && paint.Transform.M32 >= paint.Clip.Y &&
        paint.Transform.M31 + width <= paint.Clip.X + paint.Clip.Width &&
        paint.Transform.M32 + 72f <= paint.Clip.Y + paint.Clip.Height;

    private static void AssertPictureLink(PdfPage page, string color, DocxNoteClippingTests.PhysicalPaintFrame paint)
    {
        var link = page.Annotations.Single(annotation => annotation.Uri == "https://example.invalid/" + color);
        TestAssert.True(Math.Abs(link.X - paint.Transform.M31) < .001d &&
            Math.Abs(link.Y - paint.Transform.M32) < .001d &&
            Math.Abs(link.Width - paint.Transform.M11) < .001d && Math.Abs(link.Height - paint.Transform.M22) < .001d,
            "Each click target follows its own picture's complete paint frame.");
    }

    private static void AddBluePicturePart(Dictionary<string, byte[]> parts, XElement? document = null)
    {
        const string relationshipsPart = "word/_rels/document.xml.rels";
        XNamespace rel = OoxNamespaces.PackageRelationshipsNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        XElement relationships = XElement.Parse(System.Text.Encoding.UTF8.GetString(parts[relationshipsPart]));
        relationships.Add(new XElement(rel + "Relationship",
            new XAttribute("Id", "rIdBlue"), new XAttribute("Type", r.NamespaceName + "/image"),
            new XAttribute("Target", "media/blue.png")));
        if (document is not null)
        {
            XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
            XNamespace a = OoxNamespaces.DrawingNamespace;
            foreach ((string embed, string color, int index) in new[] { ("rIdImage1", "green", 10), ("rIdBlue", "blue", 11) })
            {
                string linkId = "rIdClick" + color;
                XElement blip = document.Descendants(a + "blip").Single(element => (string?)element.Attribute(r + "embed") == embed);
                XElement inline = blip.Ancestors(wp + "inline").First();
                inline.Element(wp + "extent")!.AddAfterSelf(new XElement(wp + "docPr",
                    new XAttribute("id", index), new XAttribute("name", color),
                    new XElement(a + "hlinkClick", new XAttribute(r + "id", linkId))));
                relationships.Add(new XElement(rel + "Relationship", new XAttribute("Id", linkId),
                    new XAttribute("Type", r.NamespaceName + "/hyperlink"),
                    new XAttribute("Target", "https://example.invalid/" + color), new XAttribute("TargetMode", "External")));
            }
        }
        parts[relationshipsPart] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
        parts["word/media/blue.png"] = TestFixtures.CreateRgbPng(1, 1, [0, 0, 255]);
    }

    private static int ReadPictureGreenChannel(PdfImageResource image)
    {
        using var compressed = new MemoryStream(image.Image.Bytes);
        using var rgb = new ZLibStream(compressed, CompressionMode.Decompress);
        TestAssert.Equal(0, rgb.ReadByte());
        int green = rgb.ReadByte(), blue = rgb.ReadByte();
        TestAssert.True((green, blue) is (255, 0) or (0, 255), "Each authored picture color is distinct.");
        TestAssert.Equal(-1, rgb.ReadByte());
        return green;
    }

    private static string PictureBoxParagraph(bool floating, int height)
    {
        string placement = floating ? "anchor" : "inline";
        string attributes = floating ? """ simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" """ : "";
        string position = floating ? """
            <wp:simplePos x="0" y="0"/>
            <wp:positionH relativeFrom="page"><wp:posOffset>1828800</wp:posOffset></wp:positionH>
            <wp:positionV relativeFrom="page"><wp:posOffset>1828800</wp:posOffset></wp:positionV>
            """ : "";
        return $"""
            <w:p><w:r><w:drawing><wp:{placement}{attributes}>
              {position}<wp:extent cx="1219200" cy="{height * 12700}"/>
              {(floating ? "<wp:wrapNone/>" : "")}<wp:docPr id="1" name="Picture box"/>
              <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                <wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
                  <wps:txbx><w:txbxContent><w:p>{TestFixtures.DocxInlinePngRun}</w:p></w:txbxContent></wps:txbx>
                  <wps:bodyPr lIns="12700" tIns="12700" rIns="12700" bIns="12700"/>
                </wps:wsp>
              </a:graphicData></a:graphic>
            </wp:{placement}></w:drawing></w:r></w:p>
            """;
    }

    private static double[] ReadGreenPictureFrame(PdfPage page)
    {
        TestAssert.Equal(0, page.Fonts.Count);
        double[] frame = PaintedFrame(page);
        TestAssert.Equal(72d, frame[0]);
        TestAssert.Equal(72d, frame[1]);
        using var compressed = new MemoryStream(page.Images.Single().Image.Bytes);
        using var rgb = new ZLibStream(compressed, CompressionMode.Decompress);
        TestAssert.Equal(0, rgb.ReadByte());
        TestAssert.Equal(255, rgb.ReadByte());
        TestAssert.Equal(0, rgb.ReadByte());
        TestAssert.Equal(-1, rgb.ReadByte());
        return frame;
    }

    public static void DocxGlyphlessAnchorsFollowBlankSlotsAndPageBreaks()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XDocument xml = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement anchor = xml.Descendants(w + "p").First();
        XElement Blank() => new(w + "p", new XElement(w + "pPr", new XElement(w + "spacing",
            new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0"), new XAttribute(w + "line", "400"), new XAttribute(w + "lineRule", "exact"))));
        anchor.AddBeforeSelf(Blank(), new XElement(w + "p", new XElement(w + "r", new XElement(w + "br", new XAttribute(w + "type", "page")))), Blank(), Blank());
        parts["word/document.xml"] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
        string input = TestFixtures.WriteTempPackage(".docx", parts);
        PdfPage[] pages = Render(input, new EmptyProgramResolver(), OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        TestAssert.Equal(2, pages.Length);
        TestAssert.Equal(0, pages[0].Images.Count);
        double[] frame = PaintedFrame(pages[1]);
        TestAssert.True(Math.Abs(pages[1].Height - frame[3] - frame[1] - 117d) < .001d, "Two authored20pt blank slots move the paragraph anchor40pt on its own page.");
        TestAssert.True(pages.All(p => p.Fonts.Count == 0), "Empty slots do not import a font program.");
    }

    public static void DocxFloatingImagesFollowTheirEmittedFlowBlocks()
    {
        var parts = ReadParts(CreateDocument());
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        string original = System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]);
        foreach (string source in new[] { "page-break-before", "content-control", "run-break" })
        {
            XDocument xml = XDocument.Parse(original);
            XElement anchor = xml.Descendants(w + "p").Single();
            XElement authoredBreak = new(w + "br", new XAttribute(w + "type", "page"));
            if (source == "run-break")
            {
                anchor.Element(w + "r")!.AddFirst(new XElement(w + "t", "First page"), authoredBreak);
            }
            else
            {
                anchor.AddBeforeSelf(new XElement(w + "p", new XElement(w + "r", new XElement(w + "t", "First page"))));
                if (source == "page-break-before")
                {
                    anchor.AddFirst(new XElement(w + "pPr", new XElement(w + "pageBreakBefore")));
                }
                else
                {
                    anchor.AddBeforeSelf(new XElement(w + "p", new XElement(w + "r", authoredBreak)));
                    var control = new XElement(w + "sdt", new XElement(w + "sdtPr"),
                        new XElement(w + "sdtContent", new XElement(anchor)));
                    anchor.ReplaceWith(control);
                }
            }

            parts["word/document.xml"] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            string input = TestFixtures.WriteTempPackage(".docx", parts);
            foreach (var (mode, geometry) in Views())
            {
                PdfPage[] pages = Render(input, new PortableRenderingTests.PinnedResolver(), mode, geometry);
                TestAssert.True(pages.Length == 2 && pages[0].Images.Count == 0 && pages[1].Images.Count == 1,
                    source + " must keep the picture on the second page with the owning paragraph.");
                double[] frame = PaintedFrame(pages[1]);
                TestAssert.Equal((144d, 72d), (frame[0], frame[1]));
            }
        }
    }

    public static void DocxFloatingPictureLinksFollowPaintedViewports()
    {
        const string uri = "https://example.invalid/floating-picture";
        var parts = ReadParts(CreateDocument());
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XDocument rels = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        rels.Root!.Add(new XElement(rels.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rIdPictureLink"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
            new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(rels.ToString(SaveOptions.DisableFormatting));
        XDocument xml = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement anchor = xml.Descendants(wp + "anchor").Single();
        anchor.Element(wp + "wrapSquare")!.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", "1"), new XAttribute("name", "Linked picture"),
            new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdPictureLink"))));
        XElement horizontal = new(wp + "posOffset", "914400");
        anchor.Element(wp + "positionH")!.ReplaceWith(new XElement(wp + "positionH", new XAttribute("relativeFrom", "page"), horizontal));
        anchor.Element(wp + "positionV")!.ReplaceWith(new XElement(wp + "positionV",
            new XAttribute("relativeFrom", "page"), new XElement(wp + "posOffset", "914400")));
        XElement transform = new(a + "xfrm", new XElement(a + "ext", new XAttribute("cx", "1828800"), new XAttribute("cy", "914400")));
        anchor.Descendants(pic + "pic").Single().Add(new XElement(pic + "spPr", transform));
        foreach (var (rotation, offset, missing, expected) in new (int, int, bool, PdfRectangle?)[]
        {
            (0, 914400, false, new PdfRectangle(72d, 648d, 144d, 72d)),
            (90, 914400, false, new PdfRectangle(108d, 612d, 72d, 144d)),
            (30, 914400, false, null),
            (0, 6985000, false, null),
            (0, 914400, true, null)
        })
        {
            horizontal.Value = offset.ToString(CultureInfo.InvariantCulture);
            transform.SetAttributeValue("rot", rotation * 60000);
            parts["word/document.xml"] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            if (missing) parts.Remove("word/media/image1.png");

            PdfPage page = Render(TestFixtures.WriteTempPackage(".docx", parts), new EmptyProgramResolver(),
                OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Single();
            TestAssert.Equal(missing ? 0 : 1, page.Images.Count);
            if (expected is { } frame)
            {
                var link = page.Annotations.Single();
                TestAssert.Equal(uri, link.Uri);
                TestAssert.Equal(frame, new PdfRectangle(link.X, link.Y, link.Width, link.Height));
            }
            else
            {
                TestAssert.True(page.Annotations.Count == 0, "A URI requires successful paint and a complete rectangular viewport.");
            }
        }
    }

    public static void DocxRotatedInlinePictureLinksFollowPaintedViewports()
    {
        const string uri = "https://example.invalid/inline-picture";
        var parts = ReadParts(CreateDocument());
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace pic = "http://schemas.openxmlformats.org/drawingml/2006/picture";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XDocument relationships = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/_rels/document.xml.rels"]));
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "rIdPictureLink"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
            new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        parts["word/_rels/document.xml.rels"] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));
        XDocument source = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts["word/document.xml"]));
        XElement graphic = source.Descendants(a + "graphic").Single();
        var resolver = new PortableRenderingTests.PinnedResolver();

        foreach (var (rotation, cell, exactHeight, merged, expected) in new[]
        {
            (0, false, 0, false, true),
            (90, false, 0, false, true),
            (180, false, 0, false, true),
            (90, true, 0, false, true),
            (180, true, 0, false, true),
            (90, false, 420, false, false),
            (90, true, 780, false, false),
            (90, true, 0, true, false),
            (30, false, 0, false, false)
        })
        {
            const string width = "304800"; // 24 pt
            const string height = "228600"; // 18 pt
            bool clipped = exactHeight > 0;
            bool exactLine = clipped && !cell;
            var transform = new XElement(a + "xfrm", new XAttribute("rot", rotation * 60000),
                new XElement(a + "off", new XAttribute("x", "0"), new XAttribute("y", "0")),
                new XElement(a + "ext", new XAttribute("cx", width), new XAttribute("cy", height)));
            var inline = new XElement(wp + "inline",
                new XElement(wp + "extent", new XAttribute("cx", width), new XAttribute("cy", height)),
                new XElement(wp + "docPr", new XAttribute("id", "1"), new XAttribute("name", "Linked inline picture"),
                    new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdPictureLink"))),
                new XElement(graphic));
            inline.Descendants(pic + "pic").Single().Add(new XElement(pic + "spPr", transform));
            var paragraph = new XElement(w + "p",
                new XElement(w + "pPr", new XElement(w + "spacing",
                    new XAttribute(w + "line", exactLine ? exactHeight : 960),
                    new XAttribute(w + "lineRule", exactLine ? "exact" : "atLeast"))),
                new XElement(w + "r", new XElement(w + "drawing", inline)),
                new XElement(w + "r", new XElement(w + "t", "Inline picture")));
            var document = new XDocument(source);
            XElement body = document.Descendants(w + "body").Single();
            if (cell)
            {
                var row = new XElement(w + "tr",
                    clipped ? new XElement(w + "trPr", new XElement(w + "trHeight",
                        new XAttribute(w + "val", exactHeight), new XAttribute(w + "hRule", "exact"))) : null,
                    new XElement(w + "tc", merged ? new XElement(w + "tcPr",
                        new XElement(w + "vMerge", new XAttribute(w + "val", "restart"))) : null, paragraph));
                var table = new XElement(w + "tbl",
                    new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", "7200"))), row);
                if (merged)
                    table.Add(new XElement(w + "tr", new XElement(w + "tc",
                        new XElement(w + "tcPr", new XElement(w + "vMerge")), new XElement(w + "p"))));
                body.Element(w + "p")!.ReplaceWith(table);
            }
            else
                body.Element(w + "p")!.ReplaceWith(paragraph);
            parts["word/document.xml"] = TestFixtures.Utf8(document.ToString(SaveOptions.DisableFormatting));
            PdfPage page = Render(TestFixtures.WriteTempPackage(".docx", parts), resolver,
                OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Single();
            string context = $"rotation={rotation}, cell={cell}, exactHeight={exactHeight}, merged={merged}";
            TestAssert.True(page.Images.Count == 1, "The fixture paints one image: " + context);
            string imagePaint = "/" + page.Images.Single().ResourceName + " Do";
            var links = page.Annotations.Where(link => link.Uri == uri).ToArray();
            if (rotation == 30)
            {
                TestAssert.Contains(imagePaint, page.Content);
                TestAssert.Equal(0, links.Length);
                continue;
            }

            var paint = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).Single(frame => frame.Block == imagePaint);
            var matrix = paint.Transform;
            var frame = new PdfRectangle(
                matrix.M31 + Math.Min(0f, matrix.M11) + Math.Min(0f, matrix.M21),
                matrix.M32 + Math.Min(0f, matrix.M12) + Math.Min(0f, matrix.M22),
                Math.Abs(matrix.M11) + Math.Abs(matrix.M21), Math.Abs(matrix.M12) + Math.Abs(matrix.M22));
            TestAssert.True(rotation switch
            {
                90 => matrix.M12 < -23d && matrix.M21 > 17d,
                180 => matrix.M11 < -23d && matrix.M22 < -17d,
                _ => matrix.M11 > 23d && matrix.M22 > 17d
            }, "The picture paints with the authored orientation: " + context);
            bool containsFrame = paint.Clip.X <= frame.X + .002d && paint.Clip.Y <= frame.Y + .002d &&
                paint.Clip.X + paint.Clip.Width >= frame.X + frame.Width - .002d &&
                paint.Clip.Y + paint.Clip.Height >= frame.Y + frame.Height - .002d;
            TestAssert.True(containsFrame != clipped, "The PDF clip distinguishes fitting and clipped pictures: " + context);
            if (clipped)
                TestAssert.True(paint.Clip.Height > 0d && paint.Clip.Width > 0d, "The clipped control retains partial paint.");
            TestAssert.True(links.Length == (expected ? 1 : 0), "The inline picture has the expected URI count: " + context);
            if (expected)
            {
                var link = links[0];
                TestAssert.True(Math.Abs(link.X - frame.X) < .002d && Math.Abs(link.Y - frame.Y) < .002d &&
                    Math.Abs(link.Width - frame.Width) < .002d && Math.Abs(link.Height - frame.Height) < .002d,
                    "The link rectangle matches the emitted rotation: " + context);
            }
        }
    }

    public static void DocxGlyphlessPictureFilePublishesAndRefundsWithoutFonts()
    {
        string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        using var budget = new TestMemoryBudget();
        try
        {
            File.WriteAllBytes(output, [1, 2, 3]);
            OoxPdfConverter.Convert(CreateDocument(), output, new OoxPdfOptions { FontResolver = new EmptyProgramResolver(), MemoryBudget = budget });
            string pdf = File.ReadAllText(output, System.Text.Encoding.ASCII);
            TestAssert.Contains("/Subtype /Image", pdf);
            TestAssert.True(Regex.IsMatch(pdf, @"/[A-Za-z0-9]+ Do\b"), "The published PDF paints an XObject.");
            TestAssert.DoesNotContain("/FontFile", pdf);
            TestAssert.Equal(0L, budget.Reserved);
            TestAssert.True(budget.Peak > 0, "The caller funds the conversion's existing resource owners.");
            TestAssert.Equal(0, budget.CallerDisposals);
        }
        finally { File.Delete(output); }
    }

    public static void DocxGlyphlessPictureLateCancellationPreservesPublication()
    {
        string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        byte[] original = [1, 2, 3];
        using var cancellation = new CancellationTokenSource();
        using var budget = new TestMemoryBudget();
        bool completedRendering = false;
        try
        {
            File.WriteAllBytes(output, original);
            TestAssert.Throws<OperationCanceledException>(() => OoxPdfConverter.Convert(CreateDocument(), output,
                new OoxPdfOptions { FontResolver = new EmptyProgramResolver(), MemoryBudget = budget, ReportResourceUsage = true,
                    DiagnosticSink = diagnostic => { if (diagnostic.Id == "CONVERSION_RESOURCE_SUMMARY") { completedRendering = true; cancellation.Cancel(); } } }, cancellation.Token));
            TestAssert.True(completedRendering, "Cancellation occurs after the fontless image page is rendered.");
            TestAssert.True(original.AsSpan().SequenceEqual(File.ReadAllBytes(output)), "Late cancellation preserves the published destination.");
            TestAssert.Equal(0L, budget.Reserved);
            TestAssert.Equal(0, budget.CallerDisposals);
        }
        finally { File.Delete(output); }
    }

    internal static string CreateDocument()
    {
        return TestFixtures.WriteTempPackage(".docx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """),
            ["word/_rels/document.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdImage1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/>
                </Relationships>
                """),
            ["word/document.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                            xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                            xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                            xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    <w:p>
                      <w:r>
                        <w:drawing>
                          <wp:anchor distT="114300" distB="228600" distL="342900" distR="457200"
                                     simplePos="0" relativeHeight="251658240" behindDoc="0"
                                     locked="1" layoutInCell="1" allowOverlap="0">
                            <wp:extent cx="1828800" cy="914400"/>
                            <wp:positionH relativeFrom="column"><wp:align>center</wp:align></wp:positionH>
                            <wp:positionV relativeFrom="paragraph"><wp:posOffset>63500</wp:posOffset></wp:positionV>
                            <wp:wrapSquare wrapText="bothSides"/>
                            <a:graphic>
                              <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                                <pic:pic><pic:blipFill><a:blip r:embed="rIdImage1"/></pic:blipFill></pic:pic>
                              </a:graphicData>
                            </a:graphic>
                          </wp:anchor>
                        </w:drawing>
                      </w:r>
                    </w:p>
                    <w:sectPr>
                      <w:pgSz w:w="12240" w:h="15840"/>
                      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
                    </w:sectPr>
                  </w:body>
                </w:document>
                """),
            ["word/media/image1.png"] = TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255])
        });
    }

    private static (OoxPdfDocxMarkupMode, OoxPdfDocxMarkupGeometryMode)[] Views() =>
    [
        (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
        (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
        (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
    ];

    private static PdfPage[] Render(string input, IFontResolver resolver, OoxPdfDocxMarkupMode mode,
        OoxPdfDocxMarkupGeometryMode geometry, Action<OoxPdfDiagnostic>? diagnosticSink = null)
    {
        using var stream = File.OpenRead(input);
        using var package = OoxPackage.Open(stream, default);
        var document = new DocxReader().Read(package, diagnosticSink, default, markupMode: mode);
        return new DocxRenderer(resolver, mode, geometry).RenderPagesAsync(document, diagnosticSink, default).ToBlockingEnumerable().ToArray();
    }

    private static double[] PaintedFrame(PdfPage page) => PaintedFrame(page, page.Images.Single());

    private static double[] PaintedFrame(PdfPage page, PdfImageResource image)
    {
        var draw = Regex.Match(page.Content, @"([-\d.]+) 0 0 ([-\d.]+) ([-\d.]+) ([-\d.]+) cm\s+/" + Regex.Escape(image.ResourceName) + @" Do");
        TestAssert.True(draw.Success, "The picture resource must be painted.");
        return Enumerable.Range(1, 4).Select(i => double.Parse(draw.Groups[i].Value, CultureInfo.InvariantCulture)).ToArray();
    }

    private static Dictionary<string, byte[]> ReadParts(string input)
    {
        using var stream = File.OpenRead(input);
        using var archive = new ZipArchive(stream, ZipArchiveMode.Read);
        return archive.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var source = entry.Open(); using var output = new MemoryStream(); source.CopyTo(output); return output.ToArray();
        });
    }

    internal sealed class EmptyProgramResolver : IFontResolver
    {
        private static readonly MemoryFontProgramSource Source = new("glyphless-empty-font", ReadOnlyMemory<byte>.Empty);
        public FontFaceResolution Resolve(FontRequest request) =>
            new(request.FamilyName, "Helvetica", new FontStyleKey(request.Bold, request.Italic), Source, IsFallback: true);
    }
}
