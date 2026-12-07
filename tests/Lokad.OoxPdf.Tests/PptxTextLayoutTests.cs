using System.Globalization;
using System.IO.Compression;
using System.Numerics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxTextLayoutTests
{
    public static void PptxHorizontalClipPreservesVerticalOverflowInShapesAndCells()
    {
        foreach (bool tableCell in new[] { false, true })
        foreach (string wrap in new[] { "none", "square" })
        foreach (var (horizontal, expectsClip) in new (string?, bool)[]
        {
            (null, false), ("overflow", false), ("clip", true), (" &#x9;clip&#xD;&#xA; ", true)
        })
        {
            string attribute = horizontal is null ? "" : $"horzOverflow=\"{horizontal}\"";
            string body = $$"""
                <a:txBody><a:bodyPr {{attribute}} vertOverflow="overflow" wrap="{{wrap}}" lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Portable"/></a:rPr><a:t>ABCDEFGH</a:t></a:r></a:p></a:txBody>
                """;
            string frame = tableCell
                ? $$"""
                    <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
                    <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="508000" cy="304800"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                    <a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="508000"/></a:tblGrid><a:tr h="304800"><a:tc>{{body}}<a:tcPr marL="0" marR="0" marT="0" marB="0"/></a:tc></a:tr></a:tbl>
                    </a:graphicData></a:graphic></p:graphicFrame>
                    """
                : $$"""
                    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Text"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="508000" cy="304800"/></a:xfrm></p:spPr>
                    {{body.Replace("a:txBody", "p:txBody", StringComparison.Ordinal)}}</p:sp>
                    """;
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><p:cSld><p:spTree>{{frame}}</p:spTree></p:cSld></p:sld>
                    """
            });
            OoxPackage package = OoxPackage.Open(input, default);
            PptxDocument document = new PptxReader().Read(package, default);
            PdfPage page = new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
            bool hasHorizontalClip = page.Content.Contains("72 0 40 540 re W* n", StringComparison.Ordinal);
            if (tableCell)
            {
                TestAssert.True(Regex.Matches(page.Content, @"(?m)^72 [-\d.]+ 40 ([-\d.]+) re W\* n\r?$")
                    .Any(match => double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) is > 0d and < 540d),
                    "Table cells retain their mandatory local clip in every overflow mode.");
            }
            else
            {
                TestAssert.Equal(expectsClip, hasHorizontalClip);
            }
            TestAssert.True(DocxTests.CountPdfTextShows(page.Content) > 0, "Horizontal clipping must retain the visible text.");
        }
    }

    public static void PptxTableCellHorizontalOverflowOpensOnlyTheAuthoredCellClip()
    {
        const string localClip = "60 240 40 100 re W* n";
        const string horizontalSlideClip = "0 240 720 100 re W* n";
        string defaultClip = Render(null, "overflow");
        TestAssert.True(defaultClip.Contains(localClip, StringComparison.Ordinal), "Default overflow clips to the cell.");
        TestAssert.Equal(defaultClip, Render("clip", "overflow"));

        string overflow = Render("overflow", "clip");
        TestAssert.True(overflow.Contains(horizontalSlideClip, StringComparison.Ordinal), "Explicit overflow keeps the cell Y clip and extends X to the slide.");
        TestAssert.Equal(defaultClip, overflow.Replace(horizontalSlideClip, localClip, StringComparison.Ordinal));
        TestAssert.Equal(overflow, Render(" &#x9;overflow&#xD;&#xA; ", "clip"));
        TestAssert.True(overflow.Contains("100 240 40 100 re W* n", StringComparison.Ordinal),
            "The sibling glyph keeps its own cell clip.");
        TestAssert.Equal(defaultClip, Render("future", "clip"));
        TestAssert.Equal(Render(null, "clip", wrap: "none"), Render("overflow", "clip", wrap: "none"));

        string wrappedClip = Render(null, "clip", "ONE TWO", 1800);
        string wrappedOverflow = Render("overflow", "clip", "ONE TWO", 1800);
        TestAssert.Equal(wrappedClip, wrappedOverflow.Replace(horizontalSlideClip, localClip, StringComparison.Ordinal));
        var wrappedBaselines = Regex.Matches(wrappedOverflow, @"(?m)^1 0 0 1 60 ([\d.]+) Tm\r?$")
            .Select(match => match.Groups[1].Value).Distinct();
        TestAssert.Equal(2, wrappedBaselines.Count());

        static string Render(string? cellOverflow, string bodyOverflow, string text = "M", int size = 6000, string wrap = "square")
        {
            string attribute = cellOverflow is null ? "" : $"horzOverflow=\"{cellOverflow}\"";
            string first = Cell(text, size, attribute);
            string second = Cell("M", 6000, "");
            using var input = TestFixtures.CreateZipPackage(PptxTests.BasicSlidePackageEntries($$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree>
                        <p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="Table"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
                          <p:xfrm><a:off x="762000" y="2540000"/><a:ext cx="1016000" cy="1270000"/></p:xfrm>
                          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                            <a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="508000"/><a:gridCol w="508000"/></a:tblGrid>
                              <a:tr h="1270000">{{first}}{{second}}</a:tr>
                            </a:tbl>
                          </a:graphicData></a:graphic>
                        </p:graphicFrame>
                      </p:spTree></p:cSld>
                    </p:sld>
                    """));
            OoxPackage package = OoxPackage.Open(input, default);
            PptxDocument document = new PptxReader().Read(package, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single().Content;

            string Cell(string text, int size, string cellAttribute) => $$"""
                <a:tc><a:txBody><a:bodyPr horzOverflow="{{bodyOverflow}}" wrap="{{wrap}}"/><a:lstStyle/>
                  <a:p><a:r><a:rPr sz="{{size}}"><a:latin typeface="Portable"/></a:rPr><a:t>{{text}}</a:t></a:r></a:p></a:txBody>
                  <a:tcPr {{cellAttribute}} marL="0" marR="0" marT="0" marB="0"/>
                </a:tc>
                """;
        }
    }

    public static void PptxVerticalShapeClipUsesWritingFrameAxes()
    {
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (string orientation in new[] { "vert", "vert270" })
        foreach (int shapeRotation in new[] { 0, 5400000, 10800000, 16200000 })
        foreach (var (flipHorizontal, flipVertical) in new[] { (0, 0), (1, 0), (0, 1), (1, 1) })
        {
            Vector2[]? overflowOrigins = null;
            foreach (var (clipWidth, clipHeight) in new[] { (false, false), (true, false), (false, true), (true, true) })
            {
                string horizontal = clipWidth ? "clip" : "overflow";
                string vertical = clipHeight ? "clip" : "overflow";
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                    ["_rels/.rels"] = PptxTests.PackageRelationship(),
                    ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                    ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                    ["ppt/slides/slide1.xml"] = $$"""
                        <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                          <p:cSld><p:spTree><p:sp>
                            <p:spPr><a:xfrm rot="{{shapeRotation}}" flipH="{{flipHorizontal}}" flipV="{{flipVertical}}"><a:off x="914400" y="1905000"/><a:ext cx="1676400" cy="965200"/></a:xfrm><a:prstGeom prst="ellipse"/><a:noFill/></p:spPr>
                            <p:txBody><a:bodyPr vert="{{orientation}}" horzOverflow="{{horizontal}}" vertOverflow="{{vertical}}"
                                lIns="63500" rIns="38100" tIns="25400" bIns="63500"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                              <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Portable"/></a:rPr><a:t>BOX</a:t></a:r></a:p></p:txBody>
                          </p:sp></p:spTree></p:cSld>
                        </p:sld>
                        """
                });
                using var package = OoxPackage.Open(input, default);
                PdfPage page = new PptxRenderer(fonts).RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
                    .ToBlockingEnumerable().Single();
                var painted = PortableRenderingTests.ReadPaintedSourceLabel(page, "BOX");
                overflowOrigins ??= painted.Select(glyph => glyph.Origin).ToArray();
                TestAssert.True(painted.Select((glyph, i) => Vector2.Distance(glyph.Origin, overflowOrigins[i])).All(distance => distance < .002f),
                    $"A fitting label keeps its painted origins for {orientation}, {shapeRotation}, flips {flipHorizontal}/{flipVertical}, {horizontal}/{vertical}.");

                var paintFrame = DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                    .Single(frame => frame.Block.StartsWith("BT", StringComparison.Ordinal));
                bool swapped = shapeRotation % 10800000 == 0;
                TestAssert.Equal(swapped ? clipHeight : clipWidth, paintFrame.Clip.Width < page.Width - .01d);
                TestAssert.Equal(swapped ? clipWidth : clipHeight, paintFrame.Clip.Height < page.Height - .01d);
            }
        }
    }

    public static void PptxSyntheticTextBoxHonorsVerticalAnchor()
    {
        double top = PaintedBaseline("t");
        double center = PaintedBaseline("ctr");
        double bottom = PaintedBaseline("b");

        TestAssert.True(top - bottom > 100d, "Top and bottom anchors use opposite ends of the 144pt frame.");
        TestAssert.True(Math.Abs(center - (top + bottom) / 2d) < .01d,
            "The centered label paints halfway between the top and bottom baselines.");

        static double PaintedBaseline(string anchor)
        {
            const string label = "Anchor";
            const string frame = """<a:off x="0" y="914400"/><a:ext cx="1828800" cy="1828800"/>""";
            PdfPage page = PaintSlideClipCase(label, 1800, frame,
                $"""<a:bodyPr tIns="0" bIns="0" anchor="{anchor}"/>""", textBox: true);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, label);
            var origin = glyphs[0].Origin;
            TestAssert.True(Math.Abs(origin.X - 7.2d) < .01d && glyphs.All(glyph => Math.Abs(glyph.Origin.Y - origin.Y) < .01d),
                "The complete label retains its horizontal inset and one painted baseline.");
            return origin.Y;
        }
    }

    public static void PptxSyntheticTextBoxVerticalAnchorUsesWrappedHeight()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr tIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha Beta Gamma Delta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.True(lines.Length >= 3, "Expected the narrow center-anchored text frame to wrap.");
        TestAssert.True(lines[0].BaselineY > 475d, "Expected vertical centering to account for wrapped line count instead of one logical paragraph line.");
    }

    public static void PptxSyntheticTextBoxVerticalAnchorUsesResolvedCharacterSpacing()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr tIns="0" bIns="0" anchor="ctr"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800" spc="2000"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha Beta Gamma Delta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        PptxTextFrameModelSnapshot frame = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();
        PptxTextLineLayoutSnapshot[] lines = layout
            .Frames
            .SelectMany(renderedFrame => renderedFrame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.True(lines.Length >= 4, "Expected resolved character spacing to increase wrapping before vertical centering.");
        TestAssert.True(frame.VerticalOffset < 40d, "Expected center anchoring to use the resolved character-spaced wrapped height.");
    }

    public static void PptxSyntheticTextBoxMiddleAnchorUsesVisibleRunFontSizes()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="4144300"/><a:ext cx="1634286" cy="699793"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr anchor="ctr"/><a:lstStyle/>
                      <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1400"><a:latin typeface="Arial"/></a:rPr><a:t>       Data</a:t></a:r></a:p>
                      <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="900"><a:latin typeface="Arial"/></a:rPr><a:t>ERP/WMS/OMS/CRM</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.True(Math.Abs(lines[0].MaxFontSize - 14d) < 0.01d, "Expected the first line height to come from its visible 14pt run, not an unrelated 18pt fallback.");
        TestAssert.True(Math.Abs(lines[1].MaxFontSize - 9d) < 0.01d, "Expected the second line height to come from its visible 9pt run, not an unrelated 18pt fallback.");
        TestAssert.True(Math.Abs(lines[0].Advance - 16.8d) < 0.01d, "Expected default line advance to use the visible run font size.");
        TestAssert.True(Math.Abs(lines[1].Advance - 10.8d) < 0.01d, "Expected default line advance to use the visible run font size.");
    }

    public static void PptxStackedVerticalAutoFitPaintsCompleteLabelAtAuthoredSize()
    {
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="365760"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr vert="mongolianVert" wrap="square" tIns="0" bIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Portable"/></a:rPr><a:t>VERTICAL STACKED TEXT</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        var fonts = new PortableRenderingTests.PinnedResolver();
        var layout = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: new PresentationFontResolver(fonts));
        var lines = layout.Frames.SelectMany(frame => frame.Paragraphs).SelectMany(paragraph => paragraph.Lines).ToArray();
        TestAssert.True(lines.Length > 1, "Stacked vertical text uses multiple layout chunks.");
        TestAssert.True(lines.All(line => Math.Abs(line.MaxFontSize - 24d) < .01d), "Autofit keeps the authored 24pt size in layout.");

        PdfPage page = new PptxRenderer(fonts).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        var label = PortableRenderingTests.ReadPaintedSourceLabel(page, "VERTICAL STACKED TEXT");
        TestAssert.True(label.All(glyph => Math.Abs(glyph.Size - 24d) < .01d), "The complete label paints at the authored size.");
    }

    public static void PptxSyntheticHorizontalShapeAutoFitPreservesFontSizeWhenHeightOverflows()
    {
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-spautofit-headline-wrap-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(4, lines.Length);
        TestAssert.True(lines.All(line => Math.Abs(line.MaxFontSize - 18d) < 0.01d), "Horizontal spAutoFit should preserve Office's run font size when only vertical text height overflows.");
        TestAssert.True(lines.All(line => Math.Abs(line.Advance - 21.6d) < 0.01d), "Horizontal spAutoFit should keep the normal 1.2 line advance instead of shrinking text.");

        string[] renderedLines = lines
            .Select(line => string.Concat(line.Spans.Select(span => span.Text)))
            .ToArray();

        TestAssert.Equal("Operational planning is decisions and execution. ", renderedLines[0]);
        TestAssert.Equal("Execute better, and you have a better operating ", renderedLines[1]);
        TestAssert.Equal("model. Make decisions better and you have a ", renderedLines[2]);
        TestAssert.Equal("better company.", renderedLines[3]);
    }

    public static void PptxTextOfficeTrailingEmphasisRunOwnsLineEndGlyphOperation()
    {
        var resolver = new WindowsFontResolver();
        FontFaceResolution face = resolver.Resolve(new FontRequest("Cambria Math"));
        if (face.IsFallback || !string.Equals(face.ResolvedFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase))
        {
            TestAssert.Skip("The original Office wrapping requires Cambria Math; portable trailing-emphasis ownership is checked separately.");
        }
        var inspectionFonts = new PresentationFontResolver(resolver);
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-trailing-emphasis-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: inspectionFonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("Quality decisions depend on careful operational planning", string.Concat(lines[0].Spans.Select(span => span.Text)));
        TestAssert.Equal("and reliable daily execution.", string.Concat(lines[1].Spans.Select(span => span.Text)));
        TestAssert.Equal("planning", lines[0].Spans[^1].Text);
        double trailingSeparatorAdvance = lines[0].EndX - (lines[0].Spans[^1].X + lines[0].Spans[^1].Width);
        TestAssert.True(
            trailingSeparatorAdvance > 0d && trailingSeparatorAdvance < 4d,
            "Expected the emphasized trailing visible run to be followed only by the hidden line-ending separator advance.");

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
        TestAssert.Equal(3, glyphRuns.Length);
        TestAssert.Equal("Quality decisions depend on careful operational ", glyphRuns[0].Text);
        TestAssert.Equal("planning", glyphRuns[1].Text);
        TestAssert.Equal("and reliable daily execution.", glyphRuns[2].Text);
        TestAssert.Equal(0, glyphRuns[1].LineIndex);
        TestAssert.Equal(1, glyphRuns[2].LineIndex);
        TestAssert.True(
            Math.Abs(glyphRuns[1].X - (glyphRuns[0].X + glyphRuns[0].Width)) < 0.01d,
            "Expected the emphasized glyph operation to start at the preceding run advance while remaining a separate text operation.");
    }

    public static void PptxPortableTrailingEmphasisKeepsItsLineEndGlyphOperation()
    {
        foreach (IFontResolver resolver in new IFontResolver[] { new PortableRenderingTests.PinnedResolver(), new TestFaceFontResolver() })
        {
            var inspectionFonts = new PresentationFontResolver(resolver);
            string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = """
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:sp><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1587500" cy="1016000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                        <p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="square"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                          <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr><a:t xml:space="preserve">Alpha beta </a:t></a:r>
                            <a:r><a:rPr sz="1200" b="1"><a:latin typeface="Cambria Math"/></a:rPr><a:t>planning</a:t></a:r>
                            <a:r><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr><a:t xml:space="preserve"> gamma delta epsilon zeta.</a:t></a:r>
                          </a:p></p:txBody></p:sp></p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using var stream = File.OpenRead(input);
            using var package = OoxPackage.Open(stream, default);
            var document = new PptxReader().Read(package, default);
            var lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: inspectionFonts)
                .Frames.SelectMany(f => f.Paragraphs).SelectMany(p => p.Lines).ToArray();
            TestAssert.True(lines.Length > 1, "Exercise automatic wrapping with both explicit faces.");
            TestAssert.Equal("Alpha beta planning", string.Concat(lines[0].Spans.Select(s => s.Text)));
            var glyphs = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
            var planning = glyphs.Single(g => g.Text == "planning");
            TestAssert.Equal(0, planning.LineIndex);
            TestAssert.True(glyphs.Any(g => g.LineIndex > 0 && g.Text.StartsWith("gamma", StringComparison.Ordinal)), "Continuation starts on the next line.");
            var preceding = glyphs.Single(g => g.Text == "Alpha beta ");
            TestAssert.True(Math.Abs(planning.X - preceding.X - preceding.Width) < .01d,
                "The emphasized glyph operation starts at its preceding advance and stays separate.");
            TestAssert.Equal("Alphabetaplanninggammadeltaepsilonzeta.",
                string.Concat(glyphs.Select(g => g.Text)).Replace(" ", "", StringComparison.Ordinal));
        }
    }

    public static void PptxPortableManualBreakKeepsUnicodeAndCoalescedGlyphContent()
    {
        var inspectionFonts = new PresentationFontResolver(new PortableRenderingTests.PinnedResolver());
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3810000" cy="1016000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="square"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:pPr><a:defRPr sz="900" i="1"><a:latin typeface="Cambria"/></a:defRPr></a:pPr>
                        <a:r><a:rPr sz="900" i="1"><a:latin typeface="Cambria"/></a:rPr><a:t>“A 10% better forecast&#xA;wouldn’t even register.”</a:t></a:r>
                      </a:p></p:txBody></p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using var stream = File.OpenRead(input);
        using var package = OoxPackage.Open(stream, default);
        var document = new PptxReader().Read(package, default);
        var lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: inspectionFonts)
            .Frames.SelectMany(f => f.Paragraphs).SelectMany(p => p.Lines).ToArray();
        TestAssert.Equal(2, lines.Length);
        var glyphs = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
        TestAssert.Equal(2, glyphs.Length);
        TestAssert.Equal("“A 10% better forecast", glyphs[0].Text);
        TestAssert.Equal("wouldn’t even register.”", glyphs[1].Text);
        TestAssert.Equal(0, glyphs[0].LineIndex);
        TestAssert.Equal(1, glyphs[1].LineIndex);
    }

    public static void PptxTextManualBreakSameStyleLineCoalesces()
    {
        var resolver = new WindowsFontResolver();
        FontFaceResolution face = resolver.Resolve(new FontRequest("Cambria", Italic: true));
        if (face.IsFallback || !face.Style.Italic || !string.Equals(face.ResolvedFamily, "Cambria", StringComparison.OrdinalIgnoreCase))
        {
            TestAssert.Skip("The original narrow Office wrapping requires Cambria Italic; portable authored-break coalescing is checked separately.");
        }
        var inspectionFonts = new PresentationFontResolver(resolver);
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="2724150" y="3657600"/><a:ext cx="1498600" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr wrap="square" vertOverflow="overflow"><a:noAutofit/></a:bodyPr>
                      <a:lstStyle/>
                      <a:p><a:pPr><a:defRPr sz="900" i="1"><a:latin typeface="Cambria"/></a:defRPr></a:pPr><a:r><a:rPr sz="900" i="1"><a:latin typeface="Cambria"/></a:rPr><a:t>“A 10% better forecast&#xA;wouldn’t even register.”</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: inspectionFonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("“A 10% better forecast", string.Concat(lines[0].Spans.Select(span => span.Text)));
        TestAssert.Equal("wouldn’t even register.”", string.Concat(lines[1].Spans.Select(span => span.Text)));

        PptxTextGlyphRunSnapshot[] secondLineRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts)
            .Where(run => run.LineIndex == 1)
            .ToArray();

        TestAssert.Equal(1, secondLineRuns.Length);
        TestAssert.Equal("wouldn’t even register.”", secondLineRuns[0].Text);
    }

    public static void PptxSyntheticTextBoxHonorsNormAutofitFontScale()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr><a:normAutofit fontScale="80000"/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="3000"><a:latin typeface="Arial"/></a:rPr><a:t>Scaled</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/F1 24 Tf", pdf);
    }

    public static void PptxSyntheticTextBoxHonorsNormAutofitLineSpacingReduction()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"><a:normAutofit lnSpcReduction="25000"/></a:bodyPr><a:lstStyle/>
                      <a:p><a:pPr><a:lnSpc><a:spcPct val="120000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="3000"/><a:t>First</a:t></a:r><a:br/><a:r><a:rPr sz="3000"/><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        IReadOnlyList<PptxTextLineLayoutSnapshot> lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Count);
        TestAssert.True(lines.All(line => Math.Abs(line.Advance - 32.4d) < 0.01d), "Expected normAutofit line spacing reduction to scale explicit percentage line spacing over the normal line box.");
        TestAssert.True(Math.Abs((lines[0].BaselineY - lines[1].BaselineY) - 32.4d) < 0.01d, "Expected reduced line spacing to drive manual-break baseline steps.");
    }

    public static void PptxSyntheticTextBoxInheritsParagraphIndentFromListStyle()
    {
        using var input = PptxTests.CreateSingleTextShapePackage(
            """<a:pPr algn="l"/><a:r><a:rPr sz="1200"/><a:t>Indented</a:t></a:r>""",
            """<a:lstStyle><a:lvl1pPr marL="91440" indent="45720"/></a:lstStyle>""");
        using var package = OoxPackage.Open(input, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot line = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single();
        PptxTextFrameModelSnapshot model = PptxRenderer.InspectTextFrameModels(document, package, 0).Single();

        TestAssert.True(
            Math.Abs(line.Spans[0].X - 82.8d) < 0.01d,
            "Expected inherited marL plus first-line indent to move the emitted text span from the text body origin. Actual span: " + line.Spans[0].X.ToString("0.###", CultureInfo.InvariantCulture) +
            "; line start: " + line.StartX.ToString("0.###", CultureInfo.InvariantCulture) +
            "; cascade sources: " + model.Paragraphs[0].ResolvedCascadeSourceCount.ToString(CultureInfo.InvariantCulture) +
            "; margin: " + model.Paragraphs[0].MarginLeft.ToString("0.###", CultureInfo.InvariantCulture) +
            "; hanging: " + model.Paragraphs[0].HangingIndent.ToString("0.###", CultureInfo.InvariantCulture));
    }

    public static void PptxSyntheticEllipseTextUsesPresetTextRectangle()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="1828800"/></a:xfrm><a:prstGeom prst="ellipse"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="none" anchor="ctr"/>
                      <a:lstStyle/>
                      <a:p><a:pPr algn="l"/><a:r><a:rPr sz="1800"/><a:t>7</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        // Bind the semantic geometry assertions to a fixed embeddable test face.
        var fonts = new PresentationFontResolver(new TestFaceFontResolver());

        PptxTextLineLayoutSnapshot line = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: fonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single();

        double expectedTextX = 72d + 144d * 0.1464466094067262d;
        TestAssert.True(
            Math.Abs(line.StartX - expectedTextX) < 0.01d,
            "Expected ellipse text to start inside the preset geometry text rectangle. Actual start: " + line.StartX.ToString("0.###", CultureInfo.InvariantCulture) +
            "; expected: " + expectedTextX.ToString("0.###", CultureInfo.InvariantCulture));

        IReadOnlyList<PptxTextGlyphRunSnapshot> glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: fonts);
        TestAssert.Equal(1, glyphRuns.Count);
        TestAssert.True(
            Math.Abs(glyphRuns[0].X - expectedTextX) < 0.01d,
            "Expected clipped ellipse text to keep emitting a glyph run at the preset text-rectangle origin.");
    }

    public static void PptxSyntheticRectAndEllipseTextUseOfficeBaselineFloor()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:sp>
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody>
                        <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="none"/>
                        <a:lstStyle/>
                        <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Rect</a:t></a:r></a:p>
                      </p:txBody>
                    </p:sp>
                    <p:sp>
                      <p:spPr><a:xfrm><a:off x="3657600" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="ellipse"/></p:spPr>
                      <p:txBody>
                        <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="none"/>
                        <a:lstStyle/>
                        <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Ellipse</a:t></a:r></a:p>
                      </p:txBody>
                    </p:sp>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .OrderBy(line => line.StartX)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        PptxTextBaselineMetricSnapshot rectMetric = lines[0].BaselineMetric;
        PptxTextBaselineMetricSnapshot ellipseMetric = lines[1].BaselineMetric;
        TestAssert.True(
            Math.Abs(rectMetric.Ratio - 0.974d) < 0.001d,
            "Expected rectangular text frame to use the Office baseline floor. Actual ratio: " + rectMetric.Ratio.ToString("0.###", CultureInfo.InvariantCulture));
        TestAssert.True(
            Math.Abs(ellipseMetric.Ratio - 0.974d) < 0.001d,
            "Expected ellipse preset text frame to use the Office baseline floor (small-label-origin Office probe 2026-09-06). Actual ratio: " + ellipseMetric.Ratio.ToString("0.###", CultureInfo.InvariantCulture));
    }

    public static void PptxSyntheticRectTextKeepsCalibriMetricBelowOfficeBaselineFloor()
    {
        string calibri = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "calibri.ttf");
        if (!File.Exists(calibri))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(calibri))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="none"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Calibri"/></a:rPr><a:t>Calibri</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextBaselineMetricSnapshot metric = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single()
            .BaselineMetric;

        TestAssert.True(
            metric.Ratio > 0.94d && metric.Ratio < 0.974d,
            "Expected Calibri rectangular text to keep its resolved font metric instead of the Office fallback floor. Actual ratio: " + metric.Ratio.ToString("0.###", CultureInfo.InvariantCulture));
    }

    public static void PptxSyntheticRectTextUsesOfficeBaselineFloorForSmallDescenderFonts()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="none"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Cambria"/></a:rPr><a:t>Cambria</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextBaselineMetricSnapshot metric = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single()
            .BaselineMetric;

        TestAssert.True(
            Math.Abs(metric.Ratio - 0.974d) < 0.001d,
            "Expected rectangular text whose resolved font has a small Windows descender to use Office's fallback baseline floor. Actual ratio: " + metric.Ratio.ToString("0.###", CultureInfo.InvariantCulture));
    }

    public static void PptxSyntheticRectTextUsesOfficeBaselineFloorForSmallMetricFonts()
    {
        string cambriaMath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambriaMath))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambriaMath))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="none"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Cambria Math"/></a:rPr><a:t>Math</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextBaselineMetricSnapshot metric = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single()
            .BaselineMetric;

        TestAssert.True(
            Math.Abs(metric.Ratio - 0.974d) < 0.001d,
            "Expected rectangular text whose resolved font metrics meet the baseline-floor thresholds to use Office's fallback baseline floor. Actual ratio: " + metric.Ratio.ToString("0.###", CultureInfo.InvariantCulture));
    }

    public static void PptxSyntheticTextBoxFlowsAcrossColumns()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr numCol="3" spcCol="144000" lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>One two</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Three four</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Five six</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Seven eight</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();
        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0).ToArray();

        TestAssert.True(lines.Any(line => Math.Abs(line.StartX - 72d) < 0.01d), "Expected first-column text.");
        TestAssert.True(lines.Any(line => Math.Abs(line.StartX - 219.78d) < 0.01d), "Expected second-column text. Starts: " + string.Join(", ", lines.Select(line => line.StartX.ToString("0.###", CultureInfo.InvariantCulture))));
        TestAssert.True(glyphRuns.All(run => run.FrameColumnCount == 3), "Expected glyph-run inspection to preserve text-frame column count.");
        TestAssert.True(glyphRuns.All(run => Math.Abs(run.FrameColumnSpacing - 144000d / 12700d) < 0.01d), "Expected glyph-run inspection to preserve text-frame column spacing.");
    }

    public static void PptxRightToLeftTextColumnsKeepEachLabelVisible()
    {
        string[] labels = ["Alpha", "Bravo", "Charlie"];
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var (direction, positions) in new (string, double[])[]
        {
            ("", [72d, 150d, 228d]),
            ("rtlCol=\"1\"", [228d, 150d, 72d]),
            ("rtlCol=\"false\"", [72d, 150d, 228d])
        })
        {
            string paragraphs = string.Concat(labels.Select(label =>
                $"""<a:p><a:r><a:rPr sz="1200"><a:latin typeface="Portable"/></a:rPr><a:t>{label}</a:t></a:r></a:p>"""));
            string slide = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2895600" cy="266700"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody><a:bodyPr {{direction}} numCol="3" spcCol="76200" lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="clip" horzOverflow="clip"><a:noAutofit/></a:bodyPr>
                      <a:lstStyle/>{{paragraphs}}
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """;
            using var input = TestFixtures.CreateZipPackage(PptxTests.BasicSlidePackageEntries(slide));
            using var package = OoxPackage.Open(input, default);
            PptxDocument document = new PptxReader().Read(package, default);
            PdfPage page = new PptxRenderer(fonts).RenderPagesAsync(document, package, null, default)
                .ToBlockingEnumerable().Single();
            var paintedLabels = PortableRenderingTests.ReadPaintedSourceLabels(page, labels);
            for (int i = 0; i < labels.Length; i++)
            {
                var glyphs = paintedLabels[i];
                TestAssert.True(Math.Abs(glyphs[0].Origin.X - positions[i]) < .02d,
                    $"{direction} {labels[i]} must paint at {positions[i]}pt, got {glyphs[0].Origin.X}pt.");
            }
        }
    }

    public static void PptxOverflowTextColumnsBalanceInReadingOrder()
    {
        string[] labels = ["P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8"];
        string paragraphs = string.Concat(labels.Select(label =>
            $"""<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Portable"/></a:rPr><a:t>{label}</a:t></a:r></a:p>"""));
        foreach (int columns in new[] { 2, 3 })
        foreach (int spacing in new[] { 0, 18 })
        {
            double pitch = (300d + spacing) / columns;
            foreach (bool rtl in new[] { false, true })
            {
                string slide = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:sp>
                        <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3810000" cy="1397000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                        <p:txBody><a:bodyPr rtlCol="{{(rtl ? 1 : 0)}}" numCol="{{columns}}" spcCol="{{spacing * 12700}}"
                           lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>{{paragraphs}}</p:txBody>
                      </p:sp></p:spTree></p:cSld>
                    </p:sld>
                    """;
                using var input = TestFixtures.CreateZipPackage(PptxTests.BasicSlidePackageEntries(slide));
                PdfPage page = PptxTests.RenderSingleSlidePage(input, new PortableRenderingTests.PinnedResolver());
                var painted = PortableRenderingTests.ReadPaintedSourceLabels(page, labels);
                for (int i = 0; i < labels.Length; i++)
                {
                    TestAssert.Equal(labels[i].Length, painted[i].Count);
                    int column = i < 5 ? 0 : 1;
                    double x = 72d + (rtl ? columns - 1 - column : column) * pitch;
                    TestAssert.True(Math.Abs(painted[i][0].Origin.X - x) < .02d,
                        $"{labels[i]} keeps column {column} in {(rtl ? "RTL" : "LTR")} flow.");
                }
                TestAssert.Equal(painted[0][0].Origin.Y, painted[5][0].Origin.Y);
            }
        }
    }

    public static void PptxSyntheticNoAutoFitTextOverflowColumnsBalanceOverloadedLastColumn()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        string text = string.Join(
            " ",
            Enumerable.Repeat(
                "Operational planning aligns demand commitments, replenishment timing, pricing, staffing, and supplier constraints across the same weekly review cycle with finance governance checkpoints.",
                10));
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $"""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="457200" y="914400"/><a:ext cx="6858000" cy="3657600"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr numCol="3" spcCol="144000" lIns="91440" rIns="91440" tIns="45720" bIns="45720" vertOverflow="overflow"><a:noAutofit/></a:bodyPr>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr><a:t>{text}</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string[][] columns = ReadOverflowColumnLines(input);
        int[] columnCounts = columns.Select(column => column.Length).ToArray();
        TestAssert.True(columnCounts.SequenceEqual([24, 24, 22]), "Expected Office-like overflow column balance. Counts: " + string.Join(", ", columnCounts));
        TestAssert.Equal(text, string.Join(' ', columns.SelectMany(column => column)));
    }

    public static void PptxSyntheticNoAutoFitTextOverflowColumnsBalanceEvenContinuedParagraph()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        var paragraph = new StringBuilder();
        for (int i = 1; i <= 66; i++)
        {
            paragraph.Append(CultureInfo.InvariantCulture, $"""<a:r><a:rPr sz="1200"><a:latin typeface="Cambria Math"/></a:rPr><a:t>Line {i:00}</a:t></a:r>""");
            if (i != 66)
            {
                paragraph.Append("<a:br/>");
            }
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $"""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="457200" y="914400"/><a:ext cx="6858000" cy="4267200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr numCol="3" spcCol="144000" lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"><a:noAutofit/></a:bodyPr>
                      <a:lstStyle/>
                      <a:p>{paragraph}</a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string[][] columns = ReadOverflowColumnLines(input);
        int[] columnCounts = columns.Select(column => column.Length).ToArray();
        TestAssert.True(columnCounts.SequenceEqual([22, 23, 21]), "Expected the continued paragraph to move one line from the final column into the penultimate column. Counts: " + string.Join(", ", columnCounts));
        (int First, int Count)[] expectedColumns = [(1, 22), (23, 23), (46, 21)];
        for (int column = 0; column < expectedColumns.Length; column++)
        {
            var (first, count) = expectedColumns[column];
            var expectedLines = Enumerable.Range(first, count)
                .Select(number => "Line " + number.ToString("00", CultureInfo.InvariantCulture));
            TestAssert.Equal(string.Join("\n", expectedLines), string.Join("\n", columns[column]));
        }
    }

    private static string[][] ReadOverflowColumnLines(string input)
    {
        using FileStream stream = File.OpenRead(input);
        using OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        return PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames.Single().Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .GroupBy(line => Math.Round(line.StartX, 2))
            .OrderBy(group => group.Key)
            .Select(group => group.Select(line => string.Concat(line.Spans.Select(span => span.Text)).Trim()).ToArray())
            .ToArray();
    }

    public static void PptxSyntheticTextBoxOverflowColumnsReserveNormalLineAdvance()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="350520"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr numCol="2" spcCol="0" lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"><a:noAutofit/></a:bodyPr>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Bravo</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.True(Math.Abs(lines[0].StartX - 72d) < 0.01d, "Expected the first line in the first overflow column.");
        TestAssert.True(
            Math.Abs(lines[1].StartX - 216d) < 0.01d,
            "Expected overflow column fit to reserve default normal line advance, not only font size. Starts: " +
            string.Join(", ", lines.Select(line => line.StartX.ToString("0.###", CultureInfo.InvariantCulture))));
    }

    public static void PptxSyntheticTextBoxOverflowColumnsUseSlideClip()
    {
        const string label = "One two three four five six seven eight nine ten eleven twelve thirteen fourteen fifteen sixteen";
        PdfPage page = PaintSlideClipCase(label, 1800,
            """<a:off x="914400" y="914400"/><a:ext cx="5486400" cy="685800"/>""",
            """<a:bodyPr numCol="3" spcCol="144000" lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"/>""");
        AssertSlideClipPaintsLabel(page, label);
    }

    public static void PptxSyntheticTextManualBreaksStayInActiveOverflowColumn()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr numCol="2" spcCol="0" lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>First column line</a:t></a:r><a:br/><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Second first column</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Second column first</a:t></a:r><a:br/><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Second column second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] secondParagraphLines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .Select((paragraph, index) => new { paragraph, index })
            .Where(item => item.index == 1)
            .Select(item => item.paragraph)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, secondParagraphLines.Length);
        TestAssert.True(
            secondParagraphLines.All(line => Math.Abs(line.StartX - 216d) < 0.01d),
            "Expected manual-break lines to align against the active second column, not the full text frame. Starts: " +
            string.Join(", ", secondParagraphLines.Select(line => line.StartX.ToString("0.###", CultureInfo.InvariantCulture))));
    }

    public static void PptxSyntheticTextBoxSplitsOverwideFirstSegmentAcrossColumns()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="685800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr numCol="3" spcCol="144000" lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"/>
                      <a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>AAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAA</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.True(lines.Any(line => Math.Abs(line.StartX - 72d) < 0.01d), "Expected overwide first segment in first column.");
        TestAssert.True(lines.Any(line => Math.Abs(line.StartX - 219.78d) < 0.01d), "Expected overwide first segment to flow into second column. Starts: " + string.Join(", ", lines.Select(line => line.StartX.ToString("0.###", CultureInfo.InvariantCulture))));
        TestAssert.True(lines.Any(line => Math.Abs(line.StartX - 367.56d) < 0.01d), "Expected overwide first segment to flow into third column. Starts: " + string.Join(", ", lines.Select(line => line.StartX.ToString("0.###", CultureInfo.InvariantCulture))));
        TestAssert.True(lines.All(line => line.NaturalEndX <= line.EndX + 0.01d), "Expected split lines to stay inside their column widths.");
    }

    public static void PptxColumnChunksKeepUnbrokenTextWithinTheirEdges()
    {
        OpenTypeFont font = TestFontBuilder.LoadTestFont();
        foreach (int columns in new[] { 2, 3 })
        foreach (double size in new[] { 12d, 18d })
        foreach (double spacing in new[] { -0.1d, 0d, 0.2d })
        {
            double fourGlyphs = font.GetAdvanceWidth(font.MapCodePoint('A')) * size / font.UnitsPerEm * 4d + spacing * 3d;
            int[] lineLengths = RenderColumnChunkGlyphCounts(columns, fourGlyphs - 0.5d, size, spacing, wrap: true);
            TestAssert.Equal(3, lineLengths[0]);
            TestAssert.Equal(48, lineLengths.Sum());
            TestAssert.True(lineLengths.All(count => count <= 3), "Emergency column wrapping must retain every glyph inside the measured edge.");
        }
    }

    public static void PptxColumnChunksPreserveUnqualifiedAndNoWrapBehavior()
    {
        OpenTypeFont font = TestFontBuilder.LoadTestFont();
        double width = font.GetAdvanceWidth(font.MapCodePoint('A')) * 12d / font.UnitsPerEm * 4d - 0.5d;
        int[] single = RenderColumnChunkGlyphCounts(1, width, 12d, 0d, wrap: true);
        TestAssert.Equal(4, single[0]);
        TestAssert.Equal(48, single.Sum());
        int[] fourColumns = RenderColumnChunkGlyphCounts(4, width, 12d, 0d, wrap: true);
        TestAssert.Equal(4, fourColumns[0]);
        TestAssert.Equal(48, fourColumns.Sum());
        int[] unwrapped = RenderColumnChunkGlyphCounts(3, width, 12d, 0d, wrap: false);
        TestAssert.Equal(1, unwrapped.Length);
        TestAssert.Equal(48, unwrapped[0]);
    }

    public static void PptxColumnChunksMatchOfficeUnspacedPublicBoundary()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        string input = TestFixtures.PublicCasePath("pptx-ladder-04-typography-unspaced-column-tc-probe.pptx");
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames.SelectMany(frame => frame.Paragraphs).SelectMany(paragraph => paragraph.Lines).ToArray();
        TestAssert.Equal("ALPHAALPHAALPHAAL", string.Concat(lines[0].Spans.Select(span => span.Text)));
        using ZipArchive archive = ZipFile.OpenRead(input);
        using Stream xml = archive.GetEntry("ppt/slides/slide1.xml")!.Open();
        XDocument slide = XDocument.Load(xml);
        string source = string.Concat(slide.Descendants(XName.Get("t", "http://schemas.openxmlformats.org/drawingml/2006/main")).Select(t => t.Value));
        TestAssert.Equal(source, string.Concat(lines.SelectMany(line => line.Spans).Select(span => span.Text)));
    }

    private static int[] RenderColumnChunkGlyphCounts(int columns, double columnWidth, double size, double spacing, bool wrap)
    {
        string pdf = Encoding.Latin1.GetString(RenderColumnChunkPdf(columns, columnWidth, size, spacing, wrap));
        return Regex.Matches(pdf, @"\[(?<payload>[^\]]+)\] TJ")
            .Select(match => Regex.Matches(match.Groups["payload"].Value, "<0001>").Count).Where(count => count != 0).ToArray();
    }

    private static byte[] RenderColumnChunkPdf(int columns, double columnWidth, double size, double spacing, bool wrap)
    {
        double frameWidth = columnWidth * columns + 8.5d * (columns - 1);
        string slide = $$"""
            <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:cSld><p:spTree><p:sp>
                <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="{{Math.Round(frameWidth * 12700d).ToString(CultureInfo.InvariantCulture)}}" cy="3810000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                <p:txBody><a:bodyPr numCol="{{columns}}" spcCol="107950" lIns="0" rIns="0" tIns="0" bIns="0" wrap="{{(wrap ? "square" : "none")}}"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                  <a:p><a:r><a:rPr sz="{{Math.Round(size * 100d).ToString(CultureInfo.InvariantCulture)}}" spc="{{Math.Round(spacing * 100d).ToString(CultureInfo.InvariantCulture)}}"><a:latin typeface="TestFont"/></a:rPr><a:t>{{new string('A', 48)}}</a:t></a:r></a:p>
                </p:txBody>
              </p:sp></p:spTree></p:cSld>
            </p:sld>
            """;
        using MemoryStream input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = slide
        });
        using var output = new MemoryStream();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, FontResolver = new ColumnChunkFontResolver() });
        return output.ToArray();
    }

    private sealed class ColumnChunkFontResolver : IFontResolver
    {
        private readonly MemoryFontProgramSource program = new("column-chunk-test", TestFontBuilder.CreateTestFont());

        public FontFaceResolution Resolve(FontRequest request) => new(request.FamilyName, "TestFont",
            new FontStyleKey(false, false, 400, 0, false), program, IsFallback: false);
    }

    public static void PptxSyntheticNoAutoFitTextOverwideFirstSegmentUsesOfficeWrapFitTolerance()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="817304" y="914400"/><a:ext cx="10626315" cy="650875"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr anchor="ctr" lIns="91440" rIns="91440" tIns="45720" bIns="45720"><a:noAutofit/></a:bodyPr>
                      <a:lstStyle/>
                      <a:p><a:pPr><a:lnSpc><a:spcPct val="90000"/></a:lnSpc></a:pPr><a:r><a:rPr sz="1800"><a:latin typeface="Cambria Math"/></a:rPr><a:t>XXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXXX</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        int[] lineTextLengths = lines
            .Select(line => line.Spans.Sum(span => span.Text.Length))
            .ToArray();
        TestAssert.True(lineTextLengths.All(length => length == 80),
            "Expected Office-fit tolerance to keep the dense overwide no-autofit run at two 80-character lines. Lengths: " +
            string.Join(", ", lineTextLengths.Select(length => length.ToString(CultureInfo.InvariantCulture))));
    }

    // Office drops the 48pt line whose baseline sits outside the 36pt clip
    // rectangle: no text operation is emitted for out-of-frame clip lines.
    public static void PptxSyntheticTextBoxClipDropsLineWithBaselineOutsideClip()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="clip"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="4800"/><a:t>UnbreakableOverflowingText</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Equal(0, PptxTests.CountTextMatrices(pdf));
    }

    public static void PptxEllipseMicroLabelKeepsOfficePositionedLine()
    {
        // F01: an ellipse micro-box under vertOverflow clip keeps the line whose
        // baseline sits inside shape bounds (Office Y=359.11) even though preset
        // inscription shrinks the flow rect past it. The vertical clip spans shape
        // bounds; horizontal placement keeps the inscribed rect (Office X=186.38).
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.PublicCasePath("pptx-ladder-04-typography-small-label-origin-probe.pptx");
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx });
        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Equal(1, PptxTests.CountTextMatrices(pdf));
        TestAssert.True(pdf.Contains("/FontFile2", StringComparison.Ordinal), "Kept line must embed its font.");
    }

    public static void PptxSyntheticTextBoxEllipsisAddsMarkerAtLastVisibleLine()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:nvSpPr><p:cNvPr id="2" name="Text Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="228600"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="ellipsis"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Visible line</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Clipped line</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            string[] glyphRunTexts = PptxRenderer.InspectTextGlyphRuns(document, package, 0)
                .Select(run => run.Text)
                .ToArray();

            TestAssert.True(
                glyphRunTexts.Contains("Visible line", StringComparer.Ordinal),
                "Expected vertOverflow=\"ellipsis\" to keep text whose baseline remains inside the text rectangle.");
            TestAssert.True(
                !glyphRunTexts.Contains("Clipped line", StringComparer.Ordinal),
                "Expected vertOverflow=\"ellipsis\" to drop text whose glyph outline does not intersect the text rectangle.");
            TestAssert.True(
                glyphRunTexts.Contains("…", StringComparer.Ordinal),
                "Expected vertOverflow=\"ellipsis\" to render an Office-style ellipsis marker after the last visible line.");
        }

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 450 216 18 re W* n", pdf);
        TestAssert.True(
            diagnostics.All(diagnostic => diagnostic.Id != "PPTX_UNSUPPORTED_TEXT_OVERFLOW"),
            "Expected shape text ellipsis overflow to be handled by the shared text-frame renderer.");
    }

    // Office drops out-of-frame lines under vertOverflow clip: the live
    // anchor-overflow reference emits 5 text operations with no Clip two,
    // whose baseline sits outside the text rectangle even though its glyph
    // outline intersects it.
    // Office drops ellipsis lines whose baseline sits outside the text rectangle
    // and appends the marker inline after the last kept line: the ellipsis reference
    // emits Visible plus U+2026 on one baseline with no second line.
    public static void PptxSyntheticEllipsisDropsBaselineOutsideLineAndMarksInline()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:nvSpPr><p:cNvPr id="2" name="Text Box"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="ellipsis"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Visible line</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Hidden line</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            string[] glyphRunTexts = PptxRenderer.InspectTextGlyphRuns(document, package, 0)
                .Select(run => run.Text)
                .ToArray();

            TestAssert.Equal(2, glyphRunTexts.Length);
            TestAssert.True(
                glyphRunTexts.Contains("Visible line", StringComparer.Ordinal),
                "Expected vertOverflow=\"ellipsis\" to keep text whose baseline remains inside the text rectangle.");
            TestAssert.True(
                !glyphRunTexts.Contains("Hidden line", StringComparer.Ordinal),
                "Expected vertOverflow=\"ellipsis\" to drop text whose baseline sits outside the text rectangle instead of emitting a clipped sliver.");
            TestAssert.True(
                glyphRunTexts.Contains("…", StringComparer.Ordinal),
                "Expected vertOverflow=\"ellipsis\" to render an Office-style ellipsis marker after the last visible line.");
        }

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 432 216 36 re W* n", pdf);
        TestAssert.True(
            diagnostics.All(diagnostic => diagnostic.Id != "PPTX_UNSUPPORTED_TEXT_OVERFLOW"),
            "Expected shape text ellipsis overflow to be handled by the shared text-frame renderer.");    }

    public static void PptxShortOrdinaryShapeOverflowUsesWholeLineBudget()
    {
        foreach (string anchor in new[] { "t", "ctr", "b" })
        {
            PptxTextGlyphRunSnapshot[] overflow = Read(anchor, "overflow", 584200);
            PptxTextGlyphRunSnapshot[] ellipsis = Read(anchor, "ellipsis", 584200, verifyVisiblePaint: anchor != "t");
            TestAssert.Equal("First|Second|Third|Fourth|Fifth", string.Join('|', overflow.Select(run => run.Text)));
            TestAssert.Equal("First|Second|…", string.Join('|', ellipsis.Select(run => run.Text)));
            TestAssert.True(ellipsis.Select(run => run.BaselineY).SequenceEqual(overflow.Take(3).Select(run => run.BaselineY)),
                "The source prefix and standalone marker keep their anchored line positions.");
            TestAssert.Equal(overflow[2].X, ellipsis[2].X);
            if (anchor != "b") continue;

            foreach (var groupOffset in new[] { (0, 0), (76200, 127000) })
            {
                var grouped = Read(anchor, "ellipsis", 584200, verifyVisiblePaint: true, groupOffset: groupOffset);
                TestAssert.True(grouped.Select(run => (run.Text, run.X, run.BaselineY))
                    .SequenceEqual(ellipsis.Select(run => (run.Text, run.X, run.BaselineY))),
                    "Unit-scale group translation preserves the source prefix and standalone marker in page coordinates.");
            }
        }
        TestAssert.Equal("First", string.Join('|', Read("t", "clip", 546100).Select(run => run.Text)));
        TestAssert.Equal("First", string.Join('|', Read("t", "clip", 548640).Select(run => run.Text)));
        TestAssert.Equal("First|Second", string.Join('|', Read("t", "clip", 558800).Select(run => run.Text)));
        TestAssert.Equal("First|…", string.Join('|', Read("t", "ellipsis", 546100).Select(run => run.Text)));
        TestAssert.Equal("First|…", string.Join('|', Read("t", "ellipsis", 548640).Select(run => run.Text)));
        TestAssert.Equal("First|Second|…", string.Join('|', Read("t", "ellipsis", 558800).Select(run => run.Text)));

        static PptxTextGlyphRunSnapshot[] Read(string anchor, string overflow, int height, bool verifyVisiblePaint = false,
            (int X, int Y)? groupOffset = null)
        {
            const int frameX = 152400;
            const int frameY = 1905000;
            const int frameWidth = 2794000;
            int localX = frameX - (groupOffset?.X ?? 0);
            int localY = frameY - (groupOffset?.Y ?? 0);
            string paras = string.Concat(new[] { "First", "Second", "Third", "Fourth", "Fifth" }.Select(text =>
                $"""<a:p><a:pPr algn="l"><a:buNone/></a:pPr><a:r><a:rPr sz="1800"><a:latin typeface="Portable"/></a:rPr><a:t>{text}</a:t></a:r></a:p>"""));
            string artwork = $$"""
                <p:sp>
                  <p:nvSpPr><p:cNvPr id="2" name="Rectangle"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="{{localX}}" y="{{localY}}"/><a:ext cx="{{frameWidth}}" cy="{{height}}"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  <p:txBody><a:bodyPr anchor="{{anchor}}" vertOverflow="{{overflow}}" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>
                    {{paras}}
                  </p:txBody>
                </p:sp>
                """;
            if (groupOffset.HasValue)
            {
                artwork = $$"""
                    <p:grpSp>
                      <p:nvGrpSpPr><p:cNvPr id="3" name="Text group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                      <p:grpSpPr><a:xfrm>
                        <a:off x="{{frameX}}" y="{{frameY}}"/><a:ext cx="{{frameWidth}}" cy="{{height}}"/>
                        <a:chOff x="{{localX}}" y="{{localY}}"/><a:chExt cx="{{frameWidth}}" cy="{{height}}"/>
                      </a:xfrm></p:grpSpPr>
                      {{artwork}}
                    </p:grpSp>
                    """;
            }
            using var input = TestFixtures.CreateZipPackage(PptxTests.BasicSlidePackageEntries($$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>{{artwork}}</p:spTree></p:cSld>
                </p:sld>
                """));
            using var package = OoxPackage.Open(input, default);
            PptxDocument document = new PptxReader().Read(package, default);
            var resolver = new PortableRenderingTests.PinnedResolver();
            if (verifyVisiblePaint)
            {
                PdfPage page = new PptxRenderer(resolver).RenderPagesAsync(document, package, null, default)
                    .ToBlockingEnumerable().Single();
                TestAssert.Contains(FormattableString.Invariant($"12 0 220 {document.SlideHeightPoints} re W* n"), page.Content);
                TestAssert.DoesNotContain("12 344 220 46 re W* n", page.Content);
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).ToArray();
                TestAssert.Equal("First|Second", string.Join('|', shows.Take(2).Select(show => show.Text)));
                TestAssert.True(shows[0].Y > document.SlideHeightPoints - 150d,
                    "The output PDF paints the first line above the local shape clip.");
            }
            return PptxRenderer.InspectTextGlyphRuns(document, package, 0,
                inspectionFonts: new PresentationFontResolver(resolver)).ToArray();
        }
    }

    public static void PptxTextFrameVerticalClipDropsLinesWithBaselineOutsideClip()
    {
        string input = TestFixtures.PublicCasePath("pptx-ladder-03-text-anchor-overflow.pptx");
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        string[] glyphRunTexts = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: new PresentationFontResolver(new PortableRenderingTests.PinnedResolver()))
            .Select(run => run.Text)
            .ToArray();

        TestAssert.True(
            glyphRunTexts.Contains("Clip one", StringComparer.Ordinal),
            "Expected first clipped line to remain visible.");
        TestAssert.True(
            !glyphRunTexts.Contains("Clip two", StringComparer.Ordinal),
            "Expected vertOverflow=\"clip\" to drop the line whose baseline sits outside the text rectangle, matching the 5-operation Office reference.");
        TestAssert.True(
            glyphRunTexts.Contains("Flow one", StringComparer.Ordinal),
            "Expected overflow-enabled companion frame to keep its first line.");
        TestAssert.True(
            glyphRunTexts.Contains("Flow two", StringComparer.Ordinal),
            "Expected overflow-enabled companion frame to keep its second line.");
    }

    public static void PptxSlideShapeDistributeAndJustifyUseBottomImportPlacement()
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace p = OoxNamespaces.PresentationNamespace;
        var parts = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-03-text-anchor-overflow.pptx"),
            "08B06557C34FA2DD9F5BEA15DF1BBA2389276617E1D5CA64F865BE0FBDBC5A7A");
        foreach (int height in new[] { 1371600, 228600 })
        {
            PdfPage bottom = Render("b", height);
            PdfPage top = Render("t", height);
            TestAssert.True(bottom.Content != top.Content, "The control must distinguish bottom paint from top paint.");
            TestAssert.Equal(bottom.Content, Render("just", height).Content);
            TestAssert.Equal(bottom.Content, Render("dist", height).Content);
            TestAssert.Equal(bottom.Content, Render(" \tdist\n ", height).Content);
            TestAssert.Equal(top.Content, Render("future", height).Content);
            TestAssert.Equal(top.Content, Render("\u00A0dist", height).Content);
            TestAssert.Equal(top.Content, Render("j ust", height).Content);
        }

        PdfPage Render(string anchor, int height)
        {
            PptxInheritanceFixture.Edit(parts, "ppt/slides/slide1.xml", xml =>
            {
                XElement shape = xml.Descendants(p + "sp").Single(item =>
                    (string?)item.Element(p + "nvSpPr")?.Element(p + "cNvPr")?.Attribute("name") == "Bottom Anchor");
                shape.Element(p + "txBody")!.Element(a + "bodyPr")!.SetAttributeValue("anchor", anchor);
                shape.Element(p + "spPr")!.Element(a + "xfrm")!.Element(a + "ext")!.SetAttributeValue("cy", height);
            });
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            PptxDocument document = new PptxReader().Read(package, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxCustomTextRectangleOwnsVerticalClip()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        const string clip = "72 216 216 36 re W* n";
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var parts = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-03-text-anchor-overflow.pptx"),
            "08B06557C34FA2DD9F5BEA15DF1BBA2389276617E1D5CA64F865BE0FBDBC5A7A");
        var renderer = new PptxRenderer(new PortableRenderingTests.PinnedResolver());
        PdfPage original = Render();
        PptxInheritanceFixture.Edit(parts, slidePart, xml =>
        {
            XElement shapeProperties = xml.Descendants(p + "sp")
                .Single(shape => (string?)shape.Element(p + "nvSpPr")?.Element(p + "cNvPr")?.Attribute("name") == "Clip Overflow")
                .Element(p + "spPr")!;
            shapeProperties.Element(a + "xfrm")!.Element(a + "ext")!.SetAttributeValue("cy", 914400);
            shapeProperties.Element(a + "prstGeom")!.ReplaceWith(XElement.Parse("""
                <a:custGeom xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <a:rect l="0" t="0" r="2743200" b="457200"/>
                  <a:pathLst><a:path w="914400" h="304800">
                    <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
                    <a:lnTo><a:pt x="914400" y="0"/></a:lnTo>
                    <a:lnTo><a:pt x="914400" y="304800"/></a:lnTo>
                    <a:lnTo><a:pt x="0" y="304800"/></a:lnTo>
                    <a:close/>
                  </a:path></a:pathLst>
                </a:custGeom>
                """));
        });
        PdfPage custom = Render();
        TestAssert.Contains(clip, original.Content);
        TestAssert.Contains(clip, custom.Content);
        TestAssert.Equal(DocxTests.CountPdfTextShows(original.Content), DocxTests.CountPdfTextShows(custom.Content));
        foreach (string label in new[] { "Clip one", "Flow one", "Flow two" })
        {
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(original, label)
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(custom, label)),
                "The equivalent text frame retains the visible ink of " + label);
        }

        PptxInheritanceFixture.Edit(parts, slidePart, xml =>
        {
            XElement bounds = xml.Descendants(a + "custGeom").Single().Element(a + "rect")!;
            bounds.SetAttributeValue("l", "0pt");
            bounds.SetAttributeValue("t", "0pt");
            bounds.SetAttributeValue("r", "216pt");
            bounds.SetAttributeValue("b", "36pt");
        });
        TestAssert.Equal(custom.Content, Render().Content);

        // The text rectangle uses the shape height, independent of the path viewport.
        PptxInheritanceFixture.Edit(parts, slidePart, xml =>
            xml.Descendants(a + "custGeom").Single().Element(a + "rect")!.SetAttributeValue("b", "hd2"));
        TestAssert.Equal(custom.Content, Render().Content);

        PptxInheritanceFixture.Edit(parts, slidePart, xml =>
        {
            XElement geometry = xml.Descendants(a + "custGeom").Single();
            XElement bounds = geometry.Element(a + "rect")!;
            bounds.AddBeforeSelf(new XElement(a + "gdLst",
                new XElement(a + "gd", new XAttribute("name", "textBottom"), new XAttribute("fmla", "+/ h 0 2"))));
            bounds.SetAttributeValue("b", "textBottom");
        });
        TestAssert.Equal(custom.Content, Render().Content);

        foreach (string edge in new[] { "0pt", "h" })
        {
            PptxInheritanceFixture.Edit(parts, slidePart, xml =>
                xml.Descendants(a + "custGeom").Single().Element(a + "rect")!.SetAttributeValue("b", edge));
            PortableRenderingTests.ReadPaintedSourceLabel(Render(), "Clip two");
        }

        PptxInheritanceFixture.Edit(parts, slidePart, xml =>
        {
            XElement bounds = xml.Descendants(a + "custGeom").Single().Element(a + "rect")!;
            bounds.SetAttributeValue("l", "unknownTextLeft");
            bounds.SetAttributeValue("b", "textBottom");
        });
        PortableRenderingTests.ReadPaintedSourceLabel(Render(), "Clip two");

        PdfPage Render()
        {
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            PptxDocument document = new PptxReader().Read(package, default);
            return renderer.RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxSyntheticTextBoxAllowsVerticalOverflowByDefault()
    {
        const string label = "Overflow";
        PdfPage page = PaintSlideClipCase(label, 4800,
            """<a:off x="914400" y="914400"/><a:ext cx="914400" cy="457200"/>""",
            """<a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/>""");
        AssertSlideClipPaintsLabel(page, label);
    }

    public static void PptxSyntheticTextBoxOverflowKeepsOffSlidePdfStructure()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="-2286000"/><a:ext cx="3657600" cy="6400800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Overflow structure above slide</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        IReadOnlyList<PptxTextGlyphRunSnapshot> glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0);

        TestAssert.True(
            glyphRuns.Any(run => run.BaselineY > document.SlideHeightPoints),
            "Expected overflow text to keep PDF text structure outside the slide clip instead of being pre-culled by the renderer.");
    }

    public static void PptxSyntheticNoAutoFitTextBoxUsesSlideWidthTextClip()
    {
        const string label = "No autofit text wraps with Office slide clip.";
        PdfPage page = PaintSlideClipCase(label, 2400, AutofitTextBoxFrame,
            """<a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"><a:noAutofit/></a:bodyPr>""",
            textBox: true);
        AssertSlideClipPaintsLabel(page, label);

        // Retain the background's identical clip in the negative controls.
        const string slideClip = "0 0 720 540 re W* n";
        int endOfBackground = page.Content.IndexOf("\nQ", StringComparison.Ordinal);
        TestAssert.True(endOfBackground >= 0, "The background has its own graphics state.");
        string background = page.Content[..(endOfBackground + 2)];
        TestAssert.Contains(slideClip, background);
        var missingText = TestAssert.Throws<InvalidOperationException>(() =>
            AssertSlideClipPaintsLabel(page with { Content = background }, label));
        TestAssert.Contains("Each complete source label paints once", missingText.Message);

        string textPaint = page.Content[(endOfBackground + 2)..];
        TestAssert.Contains(slideClip, textPaint);
        foreach (string replacement in new[] { "0 0 719 540 re W* n", "" })
        {
            var wrongClip = TestAssert.Throws<InvalidOperationException>(() => AssertSlideClipPaintsLabel(
                page with { Content = background + textPaint.Replace(slideClip, replacement, StringComparison.Ordinal) },
                label));
            TestAssert.Contains("Source text must use the required clip", wrongClip.Message);
        }
    }

    public static void PptxSyntheticShapeAutoFitTextBoxUsesSlideWidthTextClip()
    {
        const string label = "Shape autofit text wraps with Office slide clip.";
        PdfPage page = PaintSlideClipCase(label, 2400, AutofitTextBoxFrame,
            """<a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" vertOverflow="overflow"><a:spAutoFit/></a:bodyPr>""",
            textBox: true);
        AssertSlideClipPaintsLabel(page, label);
    }

    public static void PptxSyntheticPlainShapeTextUsesSlideWidthTextClip()
    {
        const string label = "Plain shape text uses Office slide clip.";
        PdfPage page = PaintSlideClipCase(label, 1800,
            """<a:off x="0" y="304800"/><a:ext cx="2550000" cy="276000"/>""",
            """<a:bodyPr rtlCol="0" anchor="ctr"/>""");
        AssertSlideClipPaintsLabel(page, label);
    }

    private const string AutofitTextBoxFrame = """<a:off x="914400" y="914400"/><a:ext cx="1828800" cy="457200"/>""";

    private static PdfPage PaintSlideClipCase(string label, int fontSize, string bounds, string bodyProperties, bool textBox = false)
    {
        string nonVisualProperties = textBox ? """<p:cNvSpPr txBox="1"/>""" : "<p:cNvSpPr/>";
        using MemoryStream input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:nvSpPr><p:cNvPr id="2" name="Text"/>{{nonVisualProperties}}<p:nvPr/></p:nvSpPr>
                    <p:spPr><a:xfrm>{{bounds}}</a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      {{bodyProperties}}<a:lstStyle/>
                      <a:p><a:r><a:rPr sz="{{fontSize}}"><a:latin typeface="Portable"/></a:rPr><a:t>{{label}}</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using OoxPackage package = OoxPackage.Open(input, default);
        PptxDocument document = new PptxReader().Read(package, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, package, null, default)
            .ToBlockingEnumerable().Single();
    }

    private static void AssertSlideClipPaintsLabel(PdfPage page, string label)
    {
        // Give inspection a wider initial clip so the intrinsic page bounds
        // cannot stand in for the explicit clip on the text paint operations.
        var inspectionPage = new PdfPage(page.Width + 1d, page.Height + 1d, page.Content, page.Fonts, page.Images, page.ExtGStates);
        PortableRenderingTests.ReadPaintedSourceLabel(inspectionPage, label,
            requiredClip: new PdfRectangle(0d, 0d, page.Width, page.Height));
    }

    public static void PptxAlignmentValuesKeepDistinctOfficeTextDistributionModes()
    {
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-alignment-values-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFlowSnapshot flow = PptxRenderer.InspectTextFlow(document, package, 0);
        string[] alignments = flow.Frames
            .SelectMany(frame => frame.Paragraphs)
            .Select(paragraph => paragraph.Alignment)
            .ToArray();

        string alignmentList = string.Join("|", alignments);
        TestAssert.Contains("Justify", alignmentList);
        TestAssert.Contains("Distributed", alignmentList);
        TestAssert.Contains("JustLow", alignmentList);
        TestAssert.Contains("ThaiDistributed", alignmentList);

        PptxTextFrameModelSnapshot[] models = PptxRenderer.InspectTextFrameModels(document, package, 0).ToArray();
        string alignmentValueList = string.Join("|", models
            .SelectMany(frame => frame.Paragraphs)
            .Select(paragraph => paragraph.AlignmentValue ?? string.Empty));
        TestAssert.Contains("just", alignmentValueList);
        TestAssert.Contains("dist", alignmentValueList);
        TestAssert.Contains("justLow", alignmentValueList);
        TestAssert.Contains("thaiDist", alignmentValueList);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        PptxTextLineLayoutSnapshot distributed = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .First(line => line.Alignment == "Distributed");

        TestAssert.True(distributed.Spans.Count > 10, "Expected distributed alignment to own per-glyph positioned spans.");
        TestAssert.True(distributed.Spans.All(span => span.Text.Length <= 2), "Expected distributed alignment to avoid word-level spans that hide letter spacing.");
        TestAssert.True(distributed.Spans.Last().X - distributed.StartX > distributed.Advance * 0.75d, "Expected distributed alignment to stretch glyph positions across the text frame.");
    }

    public static void PptxHighlightedTextRunDoesNotApplyImplicitTracking()
    {
        var inspectionFonts = new PresentationFontResolver(new PortableRenderingTests.PinnedResolver());
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-spautofit-tracking-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFlowSnapshot flow = PptxRenderer.InspectTextFlow(document, package, 0, inspectionFonts: inspectionFonts);
        PptxTextFlowRunSnapshot[] runs = flow.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Runs)
            .Where(run => run.SourceText.Length != 0)
            .ToArray();

        PptxTextFlowRunSnapshot highlighted = runs.First(run => run.SourceText == "AI");
        PptxTextFlowRunSnapshot following = runs.First(run => run.SourceText.StartsWith(" boundary", StringComparison.Ordinal));

        TestAssert.True(Math.Abs(highlighted.FontSize - 12d) < 0.01d, "Expected the probe highlight run to stay at 12pt.");
        TestAssert.True(highlighted.Segments.All(segment => Math.Abs(segment.FontScale - 1d) < 0.01d), "Expected highlight tracking to avoid fake font scaling.");

        TestAssert.True(following.FontSize > 0d, "Expected the following run to remain present in text flow.");

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
        PptxTextGlyphRunSnapshot[] trackedRuns = glyphRuns
            .Where(run => Math.Abs(run.PdfCharacterSpacing + 0.036d) < 0.001d)
            .ToArray();

        TestAssert.Equal(2, trackedRuns.Length);
        TestAssert.True(
            trackedRuns.Any(run => run.HighlightColor is not null),
            "Expected Office's PDF character-spacing state to start at the highlighted run.");
        TestAssert.True(
            trackedRuns.Any(run => run.HighlightColor is null),
            "Expected the same-paragraph continuation after the highlight to keep Office's PDF character-spacing state.");
        TestAssert.True(
            trackedRuns.All(run => Math.Abs(run.LayoutCharacterSpacing) < 0.001d),
            "Expected highlight continuation character spacing to be an emission-only PDF text state.");
    }

    public static void PptxSingleParagraphHighlightDoesNotStartContinuationTextState()
    {
        var inspectionFonts = new PresentationFontResolver(new PortableRenderingTests.PinnedResolver());
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-highlight-single.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();

        TestAssert.True(
            glyphRuns.Any(run => run.HighlightColor is not null),
            "Expected the probe to contain a highlighted glyph run.");
        TestAssert.True(
            glyphRuns.All(run => Math.Abs(run.PdfCharacterSpacing) < 0.001d),
            "Expected a first-paragraph highlight to leave Office's PDF character-spacing state at zero.");
    }

    public static void PptxTextGlyphRunInspectionReportsInterGlyphAdjustmentAggregates()
    {
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-spautofit-tracking-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot glyphRun = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: new PresentationFontResolver(new PortableRenderingTests.PinnedResolver()))
            .First(run => run.Glyphs.Count > 2);
        double[] adjustments = glyphRun.Glyphs.Skip(1).Select(glyph => glyph.AdjustmentBefore).ToArray();

        TestAssert.Equal(adjustments.Length, glyphRun.InterGlyphAdjustmentCount);
        TestAssert.True(Math.Abs(adjustments.Sum() - glyphRun.InterGlyphAdjustmentSum) < 0.0001d, "Expected glyph-run aggregate sum to match exposed atom adjustments.");
        TestAssert.True(Math.Abs(adjustments.Min() - glyphRun.InterGlyphAdjustmentMin) < 0.0001d, "Expected glyph-run aggregate minimum to match exposed atom adjustments.");
        TestAssert.True(Math.Abs(adjustments.Max() - glyphRun.InterGlyphAdjustmentMax) < 0.0001d, "Expected glyph-run aggregate maximum to match exposed atom adjustments.");
        TestAssert.True(Math.Abs(adjustments.Average() - glyphRun.InterGlyphAdjustmentAverage) < 0.0001d, "Expected glyph-run aggregate average to match exposed atom adjustments.");
    }

    public static void PptxHighlightedContinuationEmitsOfficeCharacterSpacingTextStateAcrossAutofitWrap()
    {
        var resolver = new WindowsFontResolver();
        FontFaceResolution face = resolver.Resolve(new FontRequest("Cambria Math"));
        if (face.IsFallback || !string.Equals(face.ResolvedFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase))
        {
            TestAssert.Skip("The original exact wrapped-run count requires Cambria Math; portable continuation spacing is checked separately.");
        }
        var inspectionFonts = new PresentationFontResolver(resolver);
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-spautofit-tracking-narrow-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
        PptxTextGlyphRunSnapshot[] trackedRuns = glyphRuns
            .Where(run => Math.Abs(run.PdfCharacterSpacing + 0.036d) < 0.001d)
            .ToArray();

        TestAssert.Equal(3, trackedRuns.Length);
        TestAssert.True(
            trackedRuns.Any(run => run.HighlightColor is not null),
            "Expected the highlighted autofit run to receive Office's PDF character-spacing state.");
        TestAssert.True(
            trackedRuns.Any(run => run.HighlightColor is null),
            "Expected same-paragraph autofit continuation text to keep the same PDF character-spacing state.");
        TestAssert.True(
            trackedRuns.All(run => Math.Abs(run.LayoutCharacterSpacing) < 0.001d),
            "Expected the Office character-spacing state to be an emission-only decomposition, not layout tracking.");
    }

    public static void PptxHighlightedTextStateContinuesAcrossFollowingParagraph()
    {
        var inspectionFonts = new PresentationFontResolver(new PortableRenderingTests.PinnedResolver());
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-slide3-narrow-cambria-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
        PptxTextGlyphRunSnapshot[] trackedRuns = glyphRuns
            .Where(run => Math.Abs(run.PdfCharacterSpacing + 0.036d) < 0.001d)
            .ToArray();

        TestAssert.Equal(7, trackedRuns.Length);
        TestAssert.True(
            trackedRuns.Any(run => run.HighlightColor is not null),
            "Expected the highlighted run to start Office's PDF character-spacing state.");
        TestAssert.True(
            trackedRuns.Any(run => run.ParagraphIndex == 2),
            "Expected the following paragraph in the same frame to keep Office's PDF character-spacing state.");
        TestAssert.True(
            trackedRuns.All(run => Math.Abs(run.LayoutCharacterSpacing) < 0.001d),
            "Expected paragraph-spanning highlight continuation spacing to be an emission-only PDF text state.");
    }

    public static void PptxNumberedAutofitFramesEmitOfficeCharacterSpacingTextState()
    {
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-spautofit-numbered-tc-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: new PresentationFontResolver(new PortableRenderingTests.PinnedResolver())).ToArray();
        AssertNumberedFrameCharacterSpacing(glyphRuns);
        TestAssert.True(
            glyphRuns.Where(run => Math.Abs(run.PdfCharacterSpacing) > 0.001d).All(run => Math.Abs(run.LayoutCharacterSpacing) < 0.001d),
            "Expected numbered autofit character spacing to be an emission-only PDF text state.");
        TestAssert.True(
            glyphRuns.Any(run => run.ParagraphBulletKind == "AutoNumber"),
            "Expected the probe to expose auto-numbered paragraph metadata to the emission layer.");
    }

    public static void PptxNumberedNoAutofitFramesEmitOfficeCharacterSpacingTextState()
    {
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-noautofit-numbered-tc-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: new PresentationFontResolver(new PortableRenderingTests.PinnedResolver())).ToArray();
        AssertNumberedFrameCharacterSpacing(glyphRuns);
        TestAssert.True(
            glyphRuns.Where(run => Math.Abs(run.PdfCharacterSpacing) > 0.001d).All(run => Math.Abs(run.LayoutCharacterSpacing) < 0.001d),
            "Expected numbered noAutofit character spacing to be an emission-only PDF text state.");
        TestAssert.True(
            glyphRuns.Any(run => run.ParagraphBulletKind == "AutoNumber") &&
            glyphRuns.Any(run => run.FrameAutofitMode == "noAutofit"),
            "Expected the probe to expose noAutofit auto-numbered paragraph metadata to the emission layer.");
    }

    private static void AssertNumberedFrameCharacterSpacing(PptxTextGlyphRunSnapshot[] glyphRuns)
    {
        // These Aptos fixtures can wrap differently when the host substitutes a font.
        // Check every emitted run in each frame instead of assuming a fixed line count.
        IGrouping<int, PptxTextGlyphRunSnapshot>[] frames = glyphRuns.GroupBy(run => run.FrameIndex).OrderBy(frame => frame.Key).ToArray();
        TestAssert.Equal(3, frames.Length);
        double[] expectedSpacing = [0d, -0.048d, -0.024d];
        int[] expectedParagraphCounts = [2, 4, 4];
        for (int index = 0; index < frames.Length; index++)
        {
            TestAssert.Equal(index, frames[index].Key);
            TestAssert.Equal(expectedParagraphCounts[index], frames[index].Select(run => run.ParagraphIndex).Distinct().Count());
            TestAssert.True(
                frames[index].All(run => Math.Abs(run.PdfCharacterSpacing - expectedSpacing[index]) < 0.001d),
                $"Expected every glyph run in frame {index} to use PDF character spacing {expectedSpacing[index]}.");
        }
    }

    public static void PptxNumberedAutofitRunSplitUsesContinuationCharacterSpacingTextState()
    {
        var resolver = new WindowsFontResolver();
        FontFaceResolution face = resolver.Resolve(new FontRequest("Aptos"));
        if (face.IsFallback || !string.Equals(face.ResolvedFamily, "Aptos", StringComparison.OrdinalIgnoreCase))
        {
            TestAssert.Skip("The original exact numbered-run count requires Aptos; portable numbering continuation spacing is checked separately.");
        }
        var inspectionFonts = new PresentationFontResolver(resolver);
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-spautofit-numbered-run-split-tc-probe.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
        Dictionary<double, int> buckets = glyphRuns
            .GroupBy(run => Math.Round(run.PdfCharacterSpacing, 3))
            .ToDictionary(group => group.Key, group => group.Count());

        TestAssert.Equal(17, buckets[-0.024d]);
        TestAssert.True(
            glyphRuns.All(run => Math.Abs(run.LayoutCharacterSpacing) < 0.001d),
            "Expected the run-split numbered autofit probe to keep OOXML layout tracking at zero.");
        TestAssert.True(
            glyphRuns.Any(run => run.ParagraphAutoNumberStartAt == 2) &&
            glyphRuns.Any(run => run.ParagraphBulletKind == "None"),
            "Expected the dense numbered-autofit branch to be driven by explicit numbering followed by body continuations.");
    }

    public static void PptxPortableHighlightContinuationKeepsSpacingAcrossWrappedLines()
    {
        foreach (IFontResolver resolver in new IFontResolver[] { new PortableRenderingTests.PinnedResolver(), new TestFaceFontResolver() })
        {
            var inspectionFonts = new PresentationFontResolver(resolver);
            string input = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "pptx-ladder-04-typography-spautofit-tracking-narrow-probe.pptx"));
            using var stream = File.OpenRead(input);
            using var package = OoxPackage.Open(stream, default);
            var document = new PptxReader().Read(package, default);
            var glyphs = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
            int firstHighlight = Array.FindIndex(glyphs, g => g.HighlightColor is not null);
            TestAssert.True(firstHighlight > 0, "Exercise an autofit highlight following ordinary paragraphs.");
            var continuation = glyphs.Skip(firstHighlight).ToArray();
            TestAssert.True(continuation.Any(g => g.HighlightColor is null), "Ordinary text continues after the highlighted run.");
            TestAssert.True(continuation.Select(g => g.LineIndex).Distinct().Count() > 1, "Exercise continuation across an automatic wrap.");
            TestAssert.True(glyphs.Take(firstHighlight).All(g => Math.Abs(g.PdfCharacterSpacing) < 0.001d), "Earlier paragraphs retain zero PDF spacing.");
            TestAssert.True(continuation.All(g => Math.Abs(g.PdfCharacterSpacing + 0.036d) < 0.001d), "Every highlighted and ordinary continuation keeps the validated PDF spacing.");
            TestAssert.True(glyphs.All(g => Math.Abs(g.LayoutCharacterSpacing) < 0.001d), "PDF spacing remains separate from authored layout tracking.");
            TestAssert.Equal("AIboundarykeepsneighboringwordsstable.", string.Concat(continuation.Select(g => g.Text)).Replace(" ", ""));
        }
    }

    public static void PptxPortableNumberedRunSplitKeepsContinuationSpacing()
    {
        foreach (IFontResolver resolver in new IFontResolver[] { new PortableRenderingTests.PinnedResolver(), new TestFaceFontResolver() })
        {
            var inspectionFonts = new PresentationFontResolver(resolver);
            string input = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "pptx-ladder-04-typography-spautofit-numbered-run-split-tc-probe.pptx"));
            using var stream = File.OpenRead(input);
            using var package = OoxPackage.Open(stream, default);
            var document = new PptxReader().Read(package, default);
            var glyphs = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
            TestAssert.True(glyphs.Length > 0, "Inspect the numbered and ordinary continuation content.");
            TestAssert.True(glyphs.Any(g => g.ParagraphAutoNumberStartAt == 2) && glyphs.Any(g => g.ParagraphBulletKind == "None"), "Exercise explicit numbering followed by ordinary body continuations.");
            TestAssert.True(glyphs.All(g => Math.Abs(g.PdfCharacterSpacing + 0.024d) < 0.001d), "Every wrapped run keeps the validated dense-numbering PDF spacing.");
            TestAssert.True(glyphs.All(g => Math.Abs(g.LayoutCharacterSpacing) < 0.001d), "Numbered PDF spacing does not change authored layout tracking.");
            TestAssert.Equal(4, glyphs.Select(g => g.ParagraphIndex).Distinct().Count());
        }
    }

    public static void PptxTextLeadingSpaceAfterStyleBoundaryUsesHiddenAdvance()
    {
        var inspectionFonts = new PresentationFontResolver(new PortableRenderingTests.PinnedResolver());
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/>
                      <a:lstStyle/>
                      <a:p>
                        <a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha</a:t></a:r>
                        <a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t xml:space="preserve"> beta</a:t></a:r>
                      </a:p>
                      <a:p>
                        <a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t xml:space="preserve">Alpha </a:t></a:r>
                        <a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>beta</a:t></a:r>
                      </a:p>
                      <a:p>
                        <a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha</a:t></a:r>
                        <a:r><a:rPr sz="1800" b="1"><a:latin typeface="Arial"/></a:rPr><a:t xml:space="preserve"> beta</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFlowRunSnapshot[] flowRuns = PptxRenderer.InspectTextFlow(document, package, 0, inspectionFonts: inspectionFonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Runs)
            .ToArray();

        PptxTextFlowRunSnapshot sameStyleLeadingSpace = flowRuns.First(run => run.SourceText == " beta" && Math.Abs(run.FontSize - 18d) < 0.01d);
        TestAssert.Equal(" beta", string.Concat(sameStyleLeadingSpace.Segments.Where(segment => segment.Draw).Select(segment => segment.Text)));
        TestAssert.True(!sameStyleLeadingSpace.Segments.Any(segment => segment.Kind == "HiddenAdvance"), "Expected same-style split runs to avoid hidden leading-space advance.");

        PptxTextFlowRunSnapshot styleBoundaryLeadingSpace = flowRuns.Last(run => run.SourceText == " beta");
        TestAssert.True(styleBoundaryLeadingSpace.Segments.Any(segment => segment.Kind == "HiddenAdvance" && segment.AdvanceText == " "), "Expected style-boundary leading space to become measured hidden advance.");
        TestAssert.True(styleBoundaryLeadingSpace.Segments.Any(segment => segment.Kind == "Text" && segment.Text == "beta"), "Expected style-boundary visible text to start after the hidden leading space.");

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
        TestAssert.True(
            glyphRuns.Any(run => run.ParagraphIndex == 0 && run.Text == "Alpha beta"),
            "Expected same-style authored runs to merge into one Office-compatible PDF text operation.");
        PptxTextGlyphRunSnapshot boldBeta = glyphRuns.Single(run => run.ParagraphIndex == 2 && run.Text == "beta");
        PptxTextGlyphRunSnapshot precedingAlpha = glyphRuns.Single(run => run.ParagraphIndex == 2 && run.Text == "Alpha");
        TestAssert.True(boldBeta.X > precedingAlpha.X + precedingAlpha.Width, "Expected style-boundary glyph run to start after the hidden leading-space advance.");
        TestAssert.True(!glyphRuns.Any(run => run.ParagraphIndex == 2 && run.Text == " beta"), "Expected emitted glyph runs to omit the style-boundary leading space.");
    }

    public static void PptxTypographyTextHyphenBoundariesRemainSeparateSpans()
    {
        string input = Path.GetFullPath(Path.Combine(
            AppContext.BaseDirectory,
            "..",
            "..",
            "..",
            "Cases",
            "pptx-ladder-04-typography-punctuation-boundaries.pptx"));
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        string[] firstLineTexts = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .First()
            .Spans
            .Select(span => span.Text)
            .Take(3)
            .ToArray();

        TestAssert.Equal("SKU", firstLineTexts[0]);
        TestAssert.Equal("-", firstLineTexts[1]);
        TestAssert.True(firstLineTexts[2].StartsWith("123", StringComparison.Ordinal), "Expected text after the hyphen to remain a separate positioned span for Office-style PDF text operations.");
    }

    public static void PptxTypographyTextEmDashBoundariesRemainSeparateSpans()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld>
                    <p:spTree>
                      <p:sp>
                        <p:nvSpPr><p:cNvPr id="2" name="TextBox"/><p:nvPr/></p:nvSpPr>
                        <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm></p:spPr>
                        <p:txBody>
                          <a:bodyPr/>
                          <a:lstStyle/>
                          <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Plan &#x2014; execute</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp>
                    </p:spTree>
                  </p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        string[] firstLineTexts = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .First()
            .Spans
            .Select(span => span.Text)
            .Take(3)
            .ToArray();

        TestAssert.Equal("Plan ", firstLineTexts[0]);
        TestAssert.Equal("\u2014", firstLineTexts[1]);
        TestAssert.Equal("execute", firstLineTexts[2]);
    }

    public static void PptxSyntheticStyledTextProducesStyleOperators()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var (bold, italic) in new[] { (false, false), (true, false), (false, true), (true, true) })
        {
            string boldAttribute = bold ? " b=\"1\"" : "";
            string italicAttribute = italic ? " i=\"1\"" : "";
            using var input = PptxTests.CreateSingleTextShapePackage($"""
                <a:pPr algn="ctr"/>
                <a:r><a:rPr sz="2400"{boldAttribute}{italicAttribute} u="sng">
                  <a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:latin typeface="DejaVu Sans"/>
                </a:rPr><a:t>Styled text</a:t></a:r>
                """);
            using var package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            var page = new PptxRenderer(resolver)
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "Styled text");

            string[] operations = page.Content.Split('\n', StringSplitOptions.TrimEntries | StringSplitOptions.RemoveEmptyEntries);
            TestAssert.Equal(1, operations.Count(op => op == "BT"));
            int textEnd = Array.IndexOf(operations, "ET");
            string[] text = operations[(Array.IndexOf(operations, "BT") + 1)..textEnd];
            TestAssert.True(text.Contains("0 0 1 rg"), "The source label uses the authored blue fill.");
            TestAssert.Equal(bold, text.Contains("2 Tr"));
            TestAssert.Equal(bold, text.Contains("0 0 1 RG"));
            string[] matrix = text.Single(op => op.EndsWith(" Tm", StringComparison.Ordinal)).Split(' ');
            TestAssert.Equal(italic ? "0.213" : "0", matrix[2]);

            int underlineEnd = Array.IndexOf(operations, "f*", textEnd + 1);
            TestAssert.True(underlineEnd > textEnd + 1, "The source label has a painted underline.");
            string[] underline = operations[(textEnd + 1)..underlineEnd];
            TestAssert.Equal("0 0 1 rg", underline[0]);
            string[] start = underline.Single(op => op.EndsWith(" m", StringComparison.Ordinal)).Split(' ');
            var face = page.Fonts.Single().Font.Font;
            double expectedTop = Number(matrix[5]) + face.Post.UnderlinePosition * 24d / face.UnitsPerEm;
            TestAssert.True(Math.Abs(Number(start[0]) - glyphs[0].Origin.X) < .002d &&
                Math.Abs(Number(start[1]) - expectedTop) < .002d,
                "The blue underline starts at the first glyph and follows its baseline.");
            double right = underline.Where(op => op.EndsWith(" l", StringComparison.Ordinal))
                .Max(op => Number(op.Split(' ')[0]));
            TestAssert.True(right > glyphs[^1].Origin.X, "The underline reaches the final glyph.");
        }

        static double Number(string value) => double.Parse(value, CultureInfo.InvariantCulture);
    }

    public static void PptxMongolianVerticalEmitsClockwiseRowMatrices()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="2794000" y="762000"/><a:ext cx="6647974" cy="276999"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr vert="mongolianVert" lIns="0" tIns="0" rIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr lang="en-US" sz="2400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>AB</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Equal(2, pdf.AsSpan().Count("0 -1 1 0 "));
        TestAssert.Equal(0, pdf.AsSpan().Count(" cm"));
        TestAssert.Contains("0 -1 1 0 226.15 480 Tm", pdf);
        TestAssert.Contains("0 -1 1 0 254.95 480 Tm", pdf);
    }

    public static void PptxVerticalAnchorLadderIsLinear()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        // One-line vertical runs stack 28.8pt per line at 24pt; an 87.24pt-wide shape with
        // 14.4pt side insets leaves a 58.44pt stacking box, so middle and bottom anchors sit
        // exactly half and full slack past top: (58.44 - 28.8) / 2 = 14.82pt per step. The sign
        // is negative in layout Tm-Y: the content is smaller than the box, so the positive
        // offset starts lines later in flow (smaller Tm-Y, mirrored to larger device-X).
        double topY = RenderVerticalAnchorProbe(null);
        double middleY = RenderVerticalAnchorProbe("ctr");
        double bottomY = RenderVerticalAnchorProbe("b");
        TestAssert.True(Math.Abs((middleY - topY) + 14.82d) < 0.05d, "Expected the middle anchor one half-slack past top.");
        TestAssert.True(Math.Abs((bottomY - middleY) + 14.82d) < 0.05d, "Expected the bottom anchor one full slack past top.");

        static double RenderVerticalAnchorProbe(string? anchor)
        {
            string anchorAttribute = anchor is null ? string.Empty : " anchor=\"" + anchor + "\"";
            string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = """
                    <?xml version="1.0" encoding="UTF-8"?>
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:sp>
                        <p:spPr><a:xfrm><a:off x="3311604" y="1219200"/><a:ext cx="1107996" cy="707886"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                        <p:txBody>
                          <a:bodyPr vert="vert" lIns="182880" tIns="45720" rIns="182880" bIns="45720"__ANCHOR__ rtlCol="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>
                          <a:p><a:r><a:rPr lang="en-US" sz="2400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>A</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp></p:spTree></p:cSld>
                    </p:sld>
                    """.Replace("__ANCHOR__", anchorAttribute)
            });
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

            OoxPdfConverter.Convert(input, output);

            string pdf = File.ReadAllText(output, Encoding.ASCII);
            MatchCollection matrices = Regex.Matches(pdf, @"1 0 0 1 [0-9.]+ ([0-9.]+) Tm");
            TestAssert.Equal(1, matrices.Count);
            return double.Parse(matrices[0].Groups[1].Value, CultureInfo.InvariantCulture);
        }
    }
    // RV03: split words break at word boundaries, not run seams.
    public static void FragmentedWordBreaksAtWordBoundary()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1574800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>alpha base</a:t></a:r><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>line beta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        string[] lines = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Select(line => string.Concat(line.Spans.Select(span => span.Text)))
            .ToArray();
        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("alpha ", lines[0]);
        TestAssert.Equal("baseline beta", lines[1]);
    }

    public static void PptxVerticalAutoFitOverflowKeepsWrappedFullSizeText()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="2794000" y="762000"/><a:ext cx="6647974" cy="276999"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr vert="vert" lIns="0" tIns="0" rIns="0" bIns="0"><a:spAutoFit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr lang="en-US" sz="2400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Vertical Text</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        // Eight strict-greedy runs at full size; legacy shrinks to one 3.96pt run.
        TestAssert.Equal(8, pdf.AsSpan().Count(" TJ"));
        TestAssert.Contains(" 24 Tf", pdf);
    }

    public static void PptxMissingKerningUsesIndependentOfficeThresholdBelowAndAtEquality()
    {
        // Independent Office pairs agree for omitted/explicit-12pt thresholds
        // at 10/12/18pt across Cambria Math, Calibri, Arial and Times New Roman.
        // Synthetic pair data witnesses the threshold without installed fonts.
        foreach (string wrap in new[] { "none", "square" })
        foreach (int size in new[] { 10, 12, 18, 24 })
        {
            byte[] absent = RenderNoWrapKerningPdf(NoWrapKerningParagraph(null, fontSize: size), $"wrap=\"{wrap}\"");
            byte[] explicitThreshold = RenderNoWrapKerningPdf(NoWrapKerningParagraph("1200", fontSize: size), $"wrap=\"{wrap}\"");
            byte[] disabled = RenderNoWrapKerningPdf(NoWrapKerningParagraph("10000", fontSize: size), $"wrap=\"{wrap}\"");
            TestAssert.True(absent.SequenceEqual(explicitThreshold),
                $"Omitted kerning agrees with the independent Office threshold: size={size}, wrap={wrap}.");
            TestAssert.True(size < 12 ? absent.SequenceEqual(disabled) : !absent.SequenceEqual(disabled),
                "The source threshold is inactive below 12pt and active at equality.");
        }
    }

    public static void PptxNoWrapZeroKerningKeepsNominalGlyphAdvances()
    {
        byte[] zero = RenderNoWrapKerningPdf(NoWrapKerningParagraph("0"));
        byte[] disabled = RenderNoWrapKerningPdf(NoWrapKerningParagraph("10000"));
        byte[] absent = RenderNoWrapKerningPdf(NoWrapKerningParagraph(null));
        byte[] active = RenderNoWrapKerningPdf(NoWrapKerningParagraph("1"));
        TestAssert.True(zero.SequenceEqual(disabled),
            "Admitted explicit zero retains nominal advances and matches disabled kerning.");
        TestAssert.True(absent.SequenceEqual(active),
            "Office's omitted 12pt threshold is active for this 24pt source.");
        TestAssert.True(!zero.SequenceEqual(active), "Positive active kerning must remain distinct.");
        string zeroArray = Regex.Matches(Encoding.ASCII.GetString(zero), @"\[[^\]\r\n]*\] TJ").Single().Value;
        string activeArray = Regex.Matches(Encoding.ASCII.GetString(active), @"\[[^\]\r\n]*\] TJ").Single().Value;
        TestAssert.True(!Regex.IsMatch(zeroArray, @">\s+[-0-9.]"), "Nominal glyphs must emit without pair adjustments.");
        TestAssert.Contains(" 50 ", activeArray); // Synthetic AB GPOS is -50 units at 1000 units/em.
    }

    public static void PptxNoWrapZeroKerningHonorsCascadeAndParagraphAdmission()
    {
        byte[] zero = RenderNoWrapKerningPdf(NoWrapKerningParagraph("0"));
        byte[] active = RenderNoWrapKerningPdf(NoWrapKerningParagraph("1"));
        TestAssert.True(zero.SequenceEqual(RenderNoWrapKerningPdf(NoWrapKerningParagraph(null, "0"))),
            "Inherited paragraph zero must use the same admission as direct zero.");
        TestAssert.True(active.SequenceEqual(RenderNoWrapKerningPdf(NoWrapKerningParagraph("1", "0"))),
            "Direct positive threshold must override inherited zero.");
        TestAssert.True(zero.SequenceEqual(RenderNoWrapKerningPdf(NoWrapKerningParagraph("0", "1"))),
            "Direct zero must override an inherited active threshold.");
        byte[] mixedZero = RenderNoWrapKerningPdf(NoWrapKerningParagraph("0", alignment: "ctr") + NoWrapKerningParagraph("0"));
        byte[] mixedExpected = RenderNoWrapKerningPdf(NoWrapKerningParagraph("1", alignment: "ctr") + NoWrapKerningParagraph("10000"));
        TestAssert.True(mixedZero.SequenceEqual(mixedExpected),
            "A centered paragraph must retain active fallback while the following left paragraph admits zero independently.");
    }

    public static void PptxNoWrapZeroKerningRetainsExcludedFrameFallbacks()
    {
        foreach ((string body, string autofit, string shape, string alignment, string bullet) in new[]
        {
            ("wrap=\"square\"", "<a:noAutofit/>", "", "l", ""),
            ("wrap=\"other\"", "<a:noAutofit/>", "", "l", ""),
            ("", "<a:noAutofit/>", "", "l", ""),
            ("wrap=\"none\"", "", "", "l", ""),
            ("wrap=\"none\"", "<a:spAutoFit/>", "", "l", ""),
            ("wrap=\"none\"", "<a:normAutofit fontScale=\"80000\"/>", "", "l", ""),
            ("wrap=\"none\" numCol=\"2\"", "<a:noAutofit/>", "", "l", ""),
            ("wrap=\"none\" vert=\"vert270\"", "<a:noAutofit/>", "", "l", ""),
            ("wrap=\"none\"", "<a:noAutofit/>", "rot=\"900000\"", "l", ""),
            ("wrap=\"none\"", "<a:noAutofit/>", "flipH=\"1\"", "l", ""),
            ("wrap=\"none\"", "<a:noAutofit/>", "", "ctr", ""),
            ("wrap=\"none\"", "<a:noAutofit/>", "", "r", ""),
            ("wrap=\"none\"", "<a:noAutofit/>", "", "just", ""),
            ("wrap=\"none\"", "<a:noAutofit/>", "", "l", "<a:buChar char=\"•\"/>")
        })
        {
            byte[] zero = RenderNoWrapKerningPdf(NoWrapKerningParagraph("0", alignment: alignment, bullet: bullet), body, autofit, shape);
            byte[] active = RenderNoWrapKerningPdf(NoWrapKerningParagraph("1", alignment: alignment, bullet: bullet), body, autofit, shape);
            TestAssert.True(zero.SequenceEqual(active), $"Excluded frame must preserve active zero fallback: {body}/{autofit}/{shape}/{alignment}/{bullet}.");
        }

        foreach (string shape in new[] { "rot=\"10800000\" flipH=\"1\"", "flipH=\"1\" flipV=\"1\"" })
        {
            byte[] zero = RenderNoWrapKerningPdf(NoWrapKerningParagraph("0"), shape: shape);
            byte[] disabled = RenderNoWrapKerningPdf(NoWrapKerningParagraph("10000"), shape: shape);
            TestAssert.True(zero.SequenceEqual(disabled), $"The previously admitted frame must keep its zero-kerning rule: {shape}.");
        }
    }

    private static string NoWrapKerningParagraph(string? direct, string? inherited = null, string alignment = "l", string bullet = "", int fontSize = 24)
    {
        string kern = direct is null ? "" : $" kern=\"{direct}\"";
        string defaults = inherited is null ? "" : $"<a:defRPr kern=\"{inherited}\"/>";
        return $"<a:p><a:pPr algn=\"{alignment}\">{bullet}{defaults}</a:pPr><a:r><a:rPr sz=\"{fontSize * 100}\"{kern}><a:latin typeface=\"TestFont\"/></a:rPr><a:t>ABAB</a:t></a:r></a:p>";
    }

    private static byte[] RenderNoWrapKerningPdf(string paragraphs, string body = "wrap=\"none\"", string autofit = "<a:noAutofit/>", string shape = "")
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm {{shape}}><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody><a:bodyPr {{body}} lIns="0" rIns="0" tIns="0" bIns="0">{{autofit}}</a:bodyPr><a:lstStyle/>{{paragraphs}}</p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N") + ".pdf");
        try
        {
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { FontResolver = new NoWrapKerningFontResolver() });
            return File.ReadAllBytes(output);
        }
        finally { File.Delete(input); File.Delete(output); }
    }

    private sealed class NoWrapKerningFontResolver : IFontResolver
    {
        private readonly MemoryFontProgramSource source = new("nowrap-kern-test", TestFontBuilder.CreateTestFont());
        public FontFaceResolution Resolve(FontRequest request) => new(request.FamilyName, "TestFont",
            new FontStyleKey(false, false, 400, 0, false), source, IsFallback: false);
    }
}
