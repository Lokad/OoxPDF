using System.Globalization;
using System.Numerics;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxChartTextHyperlinksTests
{
    public static void PptxAutomaticChartTitlePlacementKeepsWholeLinkedLine()
    {
        var font = TestFontBuilder.LoadTestFont();
        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            foreach (int size in new[] { 18, 48, 72 })
            {
                (List<PdfPage> pages, _) = RenderChartTitlePage(
                    $"""<a:r><a:rPr sz="{size * 100}"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Title</a:t></a:r>""",
                    """
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/title" TargetMode="External"/>
                    </Relationships>
                    """, fontResolver: resolver);
                PdfLinkAnnotation link = pages.Single().Annotations.Single();
                double expectedHeight = resolver is MissingTestFontResolver
                    ? size * (PdfFallbackFont.AscentEm + PdfFallbackFont.DescentEm)
                    : size * (font.Os2.WindowsAscender + font.Os2.WindowsDescender) / (double)font.UnitsPerEm;
                TestAssert.True(Math.Abs(link.Height - expectedHeight) < 0.01d,
                    $"The complete {size}pt title line must survive the frame clip ({link.Height}pt).");
                TestAssert.True(link.Y + link.Height <= 468.001d, "The title must stay within its source frame.");
            }
        }
    }

    public static void PptxAuthoredChartTitleSurvivesAutomaticTitleDeletion()
    {
        foreach (IFontResolver? resolver in new IFontResolver?[] { null, new MissingTestFontResolver() })
        {
            string? baseline = null;
            foreach (bool? autoTitleDeleted in new bool?[] { null, false, true })
            {
                (List<PdfPage> pages, _) = RenderChartTitlePage(
                    """<a:r><a:rPr><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Authored heading</a:t></a:r>""",
                    """
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/authored-heading" TargetMode="External"/>
                    </Relationships>
                    """, fontResolver: resolver, autoTitleDeleted: autoTitleDeleted);
                PdfPage page = pages.Single();
                TestAssert.Equal("https://example.invalid/authored-heading", page.Annotations.Single().Uri);
                string content = page.Content;
                baseline ??= content;
                TestAssert.Equal(baseline, content);
            }
        }
    }

    public static void PptxChartTitleExternalHyperlinkEmitsUriAnnotation()
    {
        foreach (IFontResolver? resolver in new IFontResolver?[] { null, new MissingTestFontResolver() })
        {
            (List<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderChartTitlePage(
                """<a:r><a:rPr><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Visit site</a:t></a:r>""",
                """
                    <?xml version="1.0" encoding="UTF-8"?>
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/chart-title" TargetMode="External"/>
                    </Relationships>
                    """, fontResolver: resolver);

            PdfLinkAnnotation annotation = pages.Single().Annotations.Single();
            TestAssert.Equal("https://example.invalid/chart-title", annotation.Uri);
            TestAssert.True(annotation.Width > 0d && annotation.Height > 0d, "Chart title links need a non-degenerate box.");
            TestAssert.True(annotation.Width < 288d, "Chart title links must cover the run span, not the whole frame.");
            TestAssert.True(annotation.X >= 72d && annotation.X + annotation.Width <= 360d, "Chart title links must sit inside the chart frame horizontally.");
            TestAssert.True(annotation.Y > 360d && annotation.Y + annotation.Height <= 540d, "Chart title links must sit in the title zone above the plot area.");
            TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A resolvable chart title hyperlink should not emit hyperlink diagnostics.");
        }
    }

    public static void PptxChartAndAxisTitleInheritOwnedParagraphClicks()
    {
        const string titleText = "Chart heading";
        const string axisText = "Axis caption";
        const string titleUri = "https://example.invalid/title";
        const string axisUri = "https://example.invalid/axis";
        const string relationships = $$"""
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rIdTitle" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{{titleUri}}" TargetMode="External"/>
              <Relationship Id="rIdAxis" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{{axisUri}}" TargetMode="External"/>
            </Relationships>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        var direct = Render(("rIdTitle", null), ("rIdAxis", null));
        var inherited = Render((null, "rIdTitle"), (null, "rIdAxis"));
        TestAssert.Equal(direct.Page.Content, inherited.Page.Content);
        TestAssert.Equal(0, direct.Diagnostics.Count);
        TestAssert.Equal(0, inherited.Diagnostics.Count);
        TestAssert.Equal(2, inherited.Page.Annotations.Count);
        TestAssert.True(direct.Page.Annotations.SequenceEqual(inherited.Page.Annotations),
            "The same chart-owned click covers the same run in either source location.");

        var inheritedTitle = inherited.Page.Annotations.Single(link => link.Uri == titleUri);
        var inheritedAxis = inherited.Page.Annotations.Single(link => link.Uri == axisUri);
        CheckGeometry(inherited.Page, inheritedTitle, titleText, "CT");
        CheckGeometry(inherited.Page, inheritedAxis, axisText, "CAT");

        var priority = Render(("rIdTitle", "rIdAxis"), ("rIdMissing", "rIdAxis"));
        TestAssert.Equal(inherited.Page.Content, priority.Page.Content);
        TestAssert.Equal(inheritedTitle, priority.Page.Annotations.Single());
        TestAssert.Equal("PPTX_UNSUPPORTED_HYPERLINK", priority.Diagnostics.Single().Id);

        const string lastSlide = "ppaction://hlinkshowjump?jump=lastslide";
        const string lastViewed = "ppaction://hlinkshowjump?jump=lastslideviewed";
        var directJump = Render((lastSlide, null), ("rIdAxis", null));
        var inheritedJump = Render((null, lastSlide), ("rIdAxis", null));
        TestAssert.Equal(0, directJump.Diagnostics.Count);
        TestAssert.Equal(0, inheritedJump.Diagnostics.Count);
        TestAssert.Equal(2, inheritedJump.Page.Annotations.Count);
        TestAssert.True(directJump.Page.Annotations.SequenceEqual(inheritedJump.Page.Annotations),
            "The fixed jump covers the same run in either source location.");
        var jump = inheritedJump.Page.Annotations.Single(link => link.Destination.HasValue);
        TestAssert.Equal(0, jump.Destination!.Value.PageIndex);
        CheckGeometry(inheritedJump.Page, jump, titleText, "CT");
        TestAssert.Equal(inheritedAxis, inheritedJump.Page.Annotations.Single(link => link.Uri == axisUri));
        byte[] directPdf = WritePdf(directJump.Page);
        TestAssert.Contains("/Dest [", Encoding.Latin1.GetString(directPdf));
        TestAssert.True(directPdf.AsSpan().SequenceEqual(WritePdf(inheritedJump.Page)),
            "The fixed jump and native title paint are identical in the exported PDFs.");

        var dynamicPriority = Render((lastViewed, lastSlide), ("rIdAxis", null));
        TestAssert.Equal(directJump.Page.Content, dynamicPriority.Page.Content);
        TestAssert.Equal(inheritedAxis, dynamicPriority.Page.Annotations.Single());
        TestAssert.Equal("PPTX_UNSUPPORTED_HYPERLINK_ACTION", dynamicPriority.Diagnostics.Single().Id);

        (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(
            (string? Direct, string? Paragraph) title, (string? Direct, string? Paragraph) axis)
        {
            XNamespace c = OoxNamespaces.ChartNamespace;
            XNamespace a = OoxNamespaces.DrawingNamespace;
            var chart = XElement.Parse(AxisTitleChart("l", Runs(axisText, axis)));
            var chartTitle = new XElement(chart.Descendants(c + "title").Single());
            chartTitle.Descendants(a + "p").Single().ReplaceWith(XElement.Parse($"""
                <a:p xmlns:a="{a}" xmlns:r="{OoxNamespaces.RelationshipsNamespace}">{Runs(titleText, title)}</a:p>
                """));
            chart.Element(c + "chart")!.AddFirst(chartTitle);
            var (pages, diagnostics) = RenderChartTitlePage("", relationships, chart.ToString(), resolver);
            return (pages.Single(), diagnostics);
        }

        static string Runs(string text, (string? Direct, string? Paragraph) click) => $"""
            <a:pPr><a:defRPr sz="1200">{Click(click.Paragraph)}</a:defRPr></a:pPr>
            <a:r><a:rPr sz="1200"><a:latin typeface="DejaVu Sans"/>{Click(click.Direct)}</a:rPr><a:t>{text}</a:t></a:r>
            """;

        static string Click(string? link) => link switch
        {
            null => "",
            _ when link.StartsWith("ppaction://", StringComparison.Ordinal) => $"""<a:hlinkClick action="{link}"/>""",
            _ => $"""<a:hlinkClick r:id="{link}"/>"""
        };

        static byte[] WritePdf(PdfPage page)
        {
            using var output = new MemoryStream();
            PdfDocumentWriter.WriteStagedAsync(output, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([page]),
                new OoxConversionLimits(), diagnosticSink: null, cancellationToken: default,
                temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
            return output.ToArray();
        }

        static void CheckGeometry(PdfPage page, PdfLinkAnnotation link, string text, string fontPrefix)
        {
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, text, fontPrefix: fontPrefix);
            TestAssert.True(link.Width > 0d && link.Height > 0d && glyphs.All(glyph =>
            {
                double x = glyph.Ink.X + glyph.Ink.Width / 2d;
                double y = glyph.Ink.Y + glyph.Ink.Height / 2d;
                return x >= link.X - .01d && x <= link.X + link.Width + .01d &&
                       y >= link.Y - .01d && y <= link.Y + link.Height + .01d;
            }), "Every visible title glyph belongs to the chart-owned link rectangle.");
        }
    }

    public static void PptxChartTitleLinksCoverVisibleFallbackGlyphInk()
    {
        const string scriptF = "\U0001D4BB";
        const string uri = "https://example.invalid/fallback-title";
        const string relationships = """
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/fallback-title" TargetMode="External"/>
            </Relationships>
            """;
        foreach (string label in new[] { scriptF, "A" + scriptF + "B" })
        {
            PdfPage page = RenderChartTitlePage($"""
                <a:r><a:rPr sz="3600"><a:latin typeface="DejaVu Sans"/><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>{label}</a:t></a:r>
                <a:r><a:rPr sz="3600"><a:latin typeface="DejaVu Sans"/></a:rPr><a:t>Z</a:t></a:r>
                """, relationships, fontResolver: new TitleFallbackResolver()).Pages.Single();
            var linked = PortableRenderingTests.ReadPaintedSourceLabel(page, label, fontPrefix: "CT");
            var fallback = linked[label.Length == scriptF.Length ? 0 : 1];
            var neighbor = PortableRenderingTests.ReadPaintedSourceLabel(page, "Z", fontPrefix: "CT").Single();
            TestAssert.True(fallback.Origin.Y - fallback.Ink.Y > .25d * fallback.Size,
                "The fallback glyph paints below the primary font's link bounds.");
            PdfLinkAnnotation link = page.Annotations.Single();
            TestAssert.Equal(uri, link.Uri);
            foreach (var glyph in linked)
            {
                double center = glyph.Ink.X + glyph.Ink.Width / 2d;
                TestAssert.True(center >= link.X - .01d && center <= link.X + link.Width + .01d &&
                    glyph.Ink.Y >= link.Y - .01d && glyph.Ink.Y + glyph.Ink.Height <= link.Y + link.Height + .01d,
                    $"The linked glyph at {center:F2} extends from {glyph.Ink.Y:F2} to {glyph.Ink.Y + glyph.Ink.Height:F2}pt. " +
                    $"Link box: [{link.X:F2}, {link.Y:F2}, {link.Width:F2}, {link.Height:F2}].");
            }
            TestAssert.True(link.X + link.Width <= neighbor.Origin.X + .01d,
                "The following unlinked run keeps its own paint and stays outside the link.");
        }
    }

    private sealed class TitleFallbackResolver : IFontResolver, IFontCatalog
    {
        private readonly FontFaceResolution primary = new PortableRenderingTests.PinnedResolver().Resolve(new("DejaVu Sans", false, false));
        private readonly FontFaceResolution fallback = new PortableRenderingTests.PinnedResolver(mathFont: true)
            .Resolve(new("DejaVu Math TeX Gyre", false, false)) with { Style = new() };

        public FontFaceResolution Resolve(FontRequest request) =>
            request.FamilyName == fallback.ResolvedFamily ? fallback : primary;

        public IReadOnlyList<FontFaceResolution> GetDiscoveredFonts() => [fallback];
    }

    public static void PptxChartTitleHyperlinkActionIsDiagnosed()
    {
        (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderChartTitlePage(
            """<a:r><a:rPr><a:hlinkClick action="ppaction://hlinksldjump()"/></a:rPr><a:t>Jump</a:t></a:r>""",
            null);

        TestAssert.Equal(0, pages.Single().Annotations.Count);
        TestAssert.Equal(1, diagnostics.Count(d => d.Id == "PPTX_UNSUPPORTED_HYPERLINK_ACTION"));
    }

    public static void PptxChartTitleMissingRelationshipIsDiagnosed()
    {
        (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderChartTitlePage(
            """<a:r><a:rPr><a:hlinkClick r:id="rIdMissing"/></a:rPr><a:t>Broken</a:t></a:r>""",
            null);

        TestAssert.Equal(0, pages.Single().Annotations.Count);
        TestAssert.Equal(1, diagnostics.Count(d => d.Id == "PPTX_UNSUPPORTED_HYPERLINK"));
    }

    public static void PptxChartTitleWithoutHyperlinkStaysQuiet()
    {
        (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderChartTitlePage(
            """<a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Plain title</a:t></a:r>""",
            null);

        TestAssert.Equal(0, pages.Single().Annotations.Count);
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A plain chart title should not emit hyperlink diagnostics.");
    }

    public static void PptxChartAxisTitleExternalHyperlinkEmitsUriAnnotation()
    {
        const string caption = "Y axis";
        foreach (IFontResolver resolver in new IFontResolver[] { new PortableRenderingTests.PinnedResolver(), new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderChartTitlePage(
                "", AxisTitleRelationships, AxisTitleChart("l", $"""
                    <a:r><a:rPr><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>{caption}</a:t></a:r>
                    """), fontResolver: resolver);

            PdfPage page = pages.Single();
            PdfLinkAnnotation annotation = page.Annotations.Single();
            TestAssert.Equal("https://example.invalid/chart-axis", annotation.Uri);
            TestAssert.True(annotation.Width > 0d && annotation.Height > 0d, "Chart axis title links need a non-degenerate box.");
            TestAssert.True(annotation.X >= 60d && annotation.X + annotation.Width <= 216d, "Chart axis title links must sit in the left title zone.");
            TestAssert.True(annotation.Y >= 252d && annotation.Y + annotation.Height <= 468d, "Chart axis title links must sit inside the chart frame vertically.");
            TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A resolvable chart axis title hyperlink should not emit hyperlink diagnostics.");

            if (resolver is MissingTestFontResolver)
            {
                var frame = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).Single(frame =>
                    new string(FallbackFontMetricsTests.ReadGlyphs(frame.Block).Select(glyph => (char)glyph.Code).ToArray()) == caption);
                TestAssert.True(frame.VisibleTextPaint is true, "The standard-font title has a visible paint operation.");
                foreach (var glyph in FallbackFontMetricsTests.ReadGlyphs(frame.Block).Where(glyph => glyph.Code != ' '))
                {
                    var origin = Vector2.Transform(new((float)glyph.X, (float)glyph.Y), frame.Transform);
                    TestAssert.True(Covers(origin.X, origin.Y), "The link covers each rotated standard-font glyph origin.");
                }
            }
            else
            {
                var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, caption, fontPrefix: "CAT");
                // The link uses the allocated advance. Ink may overhang it slightly.
                TestAssert.True(glyphs.All(glyph => Covers(glyph.Ink.X, glyph.Ink.Y + glyph.Ink.Height / 2d) &&
                    Covers(glyph.Ink.X + glyph.Ink.Width, glyph.Ink.Y + glyph.Ink.Height / 2d)),
                    "The link covers the cross-axis ink span at each rotated glyph center.");
            }

            bool Covers(double x, double y) =>
                x >= annotation.X - .01d && x <= annotation.X + annotation.Width + .01d &&
                y >= annotation.Y - .01d && y <= annotation.Y + annotation.Height + .01d;
        }
    }

    public static void PptxDefaultAxisTitlesReportMissingGlyphsAcrossPlacementPaths()
    {
        const string missing = "\U0003FFFD";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (string side in new[] { "l", "b" })
        foreach (bool multiline in new[] { false, true })
        foreach (bool substitutes in new[] { false, true })
        {
            string runs = $"""
                <a:r><a:rPr sz="1200" b="0"/><a:t>Y{(substitutes ? missing : "?")} axis</a:t></a:r>
                """;
            if (multiline)
                runs += """<a:br/><a:r><a:rPr sz="1200" b="0"/><a:t>Second</a:t></a:r>""";
            var (pages, diagnostics) = RenderChartTitlePage("", null, AxisTitleChart(side, runs), resolver);
            var warnings = diagnostics.Where(diagnostic => diagnostic.Id == "FONT_MISSING_GLYPHS").ToArray();
            TestAssert.Equal(substitutes ? 1 : 0, warnings.Length);
            if (substitutes)
                TestAssert.True(warnings[0].Message.Contains("U+3FFFD", StringComparison.Ordinal),
                    "The warning identifies the unsupported code point in the caption.");
            PdfPage page = pages.Single();
            TestAssert.Equal(6, PortableRenderingTests.ReadPaintedSourceLabel(page, "Y? axis", fontPrefix: "CAT").Count);
            if (multiline)
                TestAssert.Equal(6, PortableRenderingTests.ReadPaintedSourceLabel(page, "Second", fontPrefix: "CAT").Count);
        }
    }

    public static void PptxRotatedAxisTitleRunsSharePaintAndNavigationFrame()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (string side in new[] { "l", "r" })
        {
            PdfPage single = RenderChartTitlePage("", null, AxisTitleChart(side, """
                <a:r><a:rPr sz="1800" b="0"/><a:t>Value Axis</a:t></a:r>
                """), resolver).Pages.Single();
            PdfPage split = RenderChartTitlePage("", AxisTitleRelationships, AxisTitleChart(side, """
                <a:r><a:rPr sz="1800" b="0"/><a:t>Value </a:t></a:r>
                <a:r><a:rPr sz="1800" b="0"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Axis</a:t></a:r>
                """), resolver).Pages.Single();

            var expected = PortableRenderingTests.ReadPaintedSourceLabel(single, "Value Axis", fontPrefix: "CAT");
            var actual = PortableRenderingTests.ReadPaintedSourceLabel(split, "Value Axis", fontPrefix: "CAT");
            TestAssert.Equal(9, actual.Count);
            foreach (var (before, after) in expected.Zip(actual))
            {
                TestAssert.True(Math.Abs(before.Origin.X - after.Origin.X) < .002d &&
                    Math.Abs(before.Origin.Y - after.Origin.Y) < .08d,
                    $"Splitting the title preserves each glyph's position along the {side} axis.");
            }

            PdfLinkAnnotation link = split.Annotations.Single();
            TestAssert.Equal("https://example.invalid/chart-axis", link.Uri);
            TestAssert.True(actual.Skip(5).All(glyph => glyph.Ink.X >= link.X - .01d &&
                glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .01d && glyph.Ink.Y >= link.Y - .01d &&
                glyph.Ink.Y + glyph.Ink.Height <= link.Y + link.Height + .01d), "The annotation covers the rotated second run.");
            TestAssert.True(actual.Take(5).All(glyph => glyph.Ink.Y + glyph.Ink.Height < link.Y),
                "The link excludes the first run.");
        }
    }

    public static void PptxDefaultAxisTitlesKeepAuthoredLinesInTheirBands()
    {
        const string first = "Northwestern Region";
        const string second = "International Sales";
        string firstRun = $"""<a:r><a:rPr sz="1800" b="0"/><a:t>{first}</a:t></a:r>""";
        string secondRun = $"""
            <a:r><a:rPr sz="1800" b="0"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>{second}</a:t></a:r>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (string side in new[] { "l", "r", "t", "b" })
        {
            PdfPage page = Render(side, "<a:br/>");
            var leading = PortableRenderingTests.ReadPaintedSourceLabel(page, first, fontPrefix: "CAT");
            var trailing = PortableRenderingTests.ReadPaintedSourceLabel(page, second, fontPrefix: "CAT");
            PdfLinkAnnotation link = page.Annotations.Single();
            TestAssert.Equal("https://example.invalid/chart-axis", link.Uri);
            TestAssert.True(trailing.All(glyph => glyph.Ink.X >= link.X - .02d &&
                glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .02d &&
                glyph.Ink.Y >= link.Y - .02d && glyph.Ink.Y + glyph.Ink.Height <= link.Y + link.Height + .02d),
                "The link follows the second line's visible ink.");
            if (side is "l" or "r")
                TestAssert.True(leading.Max(glyph => glyph.Ink.X + glyph.Ink.Width) < trailing.Min(glyph => glyph.Ink.X),
                    "The rotated lines occupy separate cross-axis positions.");
            else
                TestAssert.True(trailing.Max(glyph => glyph.Ink.Y + glyph.Ink.Height) < leading.Min(glyph => glyph.Ink.Y),
                    "The horizontal lines occupy separate baselines.");

            if (side == "r")
            {
                var tick = PortableRenderingTests.ReadPaintedSourceLabel(page, "5", fontPrefix: "CVA").Single();
                TestAssert.True(tick.Ink.X + tick.Ink.Width < leading.Min(glyph => glyph.Ink.X),
                    "The value ticks stay on the plot side of the caption.");
                PdfPage paragraphs = Render(side, "</a:p><a:p>");
                TestAssert.Equal(page.Content, paragraphs.Content);
                TestAssert.Equal(link, paragraphs.Annotations.Single());

                PdfPage composed = Render(side, "<a:br/>", compose: true);
                var main = PortableRenderingTests.ReadPaintedSourceLabel(composed, "Budget and Actual", fontPrefix: "CT");
                var topFirst = PortableRenderingTests.ReadPaintedSourceLabel(composed, "Quarterly Comparison", fontPrefix: "CAT");
                var topSecond = PortableRenderingTests.ReadPaintedSourceLabel(composed, "For Sales Owners", fontPrefix: "CAT");
                var right = PortableRenderingTests.ReadPaintedSourceLabel(composed, first, fontPrefix: "CAT");
                PortableRenderingTests.ReadPaintedSourceLabel(composed, second, fontPrefix: "CAT");
                TestAssert.True(main.Min(glyph => glyph.Ink.Y) > topFirst.Max(glyph => glyph.Ink.Y + glyph.Ink.Height),
                    "The main title has its own header above the top-axis caption.");
                TestAssert.True(topSecond.Max(glyph => glyph.Ink.X + glyph.Ink.Width) < right.Min(glyph => glyph.Ink.X),
                    "The top and right captions keep separate ink while sharing the chart.");
            }
        }

        PdfPage Render(string side, string boundary, bool compose = false)
        {
            string source = AxisTitleChart(side, firstRun + boundary + secondRun).Replace(
                """<c:majorUnit val="5"/><c:tickLblPos val="none"/>""",
                """<c:majorUnit val="5"/><c:tickLblPos val="nextTo"/>""", StringComparison.Ordinal);
            if (compose)
            {
                source = source.Replace("<c:chart>", "<c:chart>" + Title("Budget and Actual"), StringComparison.Ordinal)
                    .Replace("""<c:axPos val="b"/><c:crossAx val="20"/><c:tickLblPos val="none"/>""",
                        """<c:axPos val="t"/><c:crossAx val="20"/><c:tickLblPos val="none"/>""" +
                        Title("Quarterly Comparison", "For Sales Owners"), StringComparison.Ordinal);
            }
            return RenderChartTitlePage("", AxisTitleRelationships, source, resolver).Pages.Single();
        }

        static string Title(params string[] lines) =>
            "<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>" +
            string.Join("<a:br/>", lines.Select(text => $"""<a:r><a:rPr sz="1400" b="0"/><a:t>{text}</a:t></a:r>""")) +
            "</a:p></c:rich></c:tx><c:overlay val=\"0\"/></c:title>";
    }

    public static void PptxDefaultBarTopAxisTitleUsesMeasuredInkBand()
    {
        const string first = "Above";
        const string linked = "average";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (int size in new[] { 1200, 3200 })
        {
            string chart = AxisTitleChart("t", $"""
                <a:r><a:rPr sz="1200" b="0"/><a:t xml:space="preserve">{first} </a:t></a:r>
                <a:r><a:rPr sz="{size}" b="0"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>{linked}</a:t></a:r>
                """).Replace("<c:barDir val=\"col\"/>", "<c:barDir val=\"bar\"/>", StringComparison.Ordinal)
                .Replace("<c:axPos val=\"b\"/><c:crossAx val=\"20\"/>",
                    "<c:axPos val=\"l\"/><c:crossAx val=\"20\"/>", StringComparison.Ordinal)
                .Replace("</c:plotArea>", """<c:spPr><a:solidFill><a:srgbClr val="25A997"/></a:solidFill></c:spPr></c:plotArea>""",
                    StringComparison.Ordinal);
            PdfPage page = RenderChartTitlePage("", AxisTitleRelationships, chart, resolver).Pages.Single();
            var firstInk = PortableRenderingTests.ReadPaintedSourceLabel(page, first, fontPrefix: "CAT");
            var linkedInk = PortableRenderingTests.ReadPaintedSourceLabel(page, linked, fontPrefix: "CAT");
            TestAssert.Equal(firstInk[0].Origin.Y, linkedInk[0].Origin.Y);
            var paintPaths = new List<string>();
            RgbColor[] colors = PptxChartPaletteTests.ReadColoredPaints(page.Content, paintPaths.Add).ToArray();
            string plot = colors.Zip(paintPaths).Single(paint => paint.First == new RgbColor(0x25, 0xA9, 0x97)).Second;
            TestAssert.True(plot.EndsWith(" re f", StringComparison.Ordinal), "The authored plot fill paints a rectangle.");
            string[] rectangle = plot.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            double plotTop = double.Parse(rectangle[1], CultureInfo.InvariantCulture) +
                double.Parse(rectangle[3], CultureInfo.InvariantCulture);
            // The chart fixture's authored top offset is 914400 EMU (72pt).
            double chartTop = page.Height - 72d;
            TestAssert.True(firstInk.Concat(linkedInk).All(glyph => glyph.Ink.Y > plotTop &&
                glyph.Ink.Y + glyph.Ink.Height <= chartTop + .02d),
                "All caption ink stays in the band between the plot and chart top.");
            var link = page.Annotations.Single();
            TestAssert.Equal("https://example.invalid/chart-axis", link.Uri);
            TestAssert.True(linkedInk.All(glyph => glyph.Ink.X >= link.X - .02d &&
                glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .02d && glyph.Ink.Y >= link.Y - .02d &&
                glyph.Ink.Y + glyph.Ink.Height <= link.Y + link.Height + .02d),
                "The link contains all matching axis-title ink.");
            TestAssert.True(firstInk.All(glyph => glyph.Ink.X + glyph.Ink.Width < link.X),
                "The unlinked first run retains its own space.");
        }
    }

    public static void PptxManualAxisTitleKeepsAuthoredLinesAndLinkedInk()
    {
        const string north = "<a:r><a:rPr sz=\"1800\" b=\"0\"/><a:t>North</a:t></a:r>";
        const string sales = """
            <a:fld id="{77777777-7777-7777-7777-777777777777}" type="datetime">
              <a:rPr sz="1800" b="0"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Sales</a:t>
            </a:fld>
            """;
        const string layout = """
            <c:layout><c:manualLayout><c:x val="0.36"/><c:y val="0.12"/>
              <c:wMode val="factor"/><c:hMode val="factor"/><c:w val="0.25"/><c:h val="0.3"/>
            </c:manualLayout></c:layout>
            """;
        var resolver = new PortableRenderingTests.PinnedResolver();
        PdfPage inlineBreak = Render("<a:br/>");
        var first = PortableRenderingTests.ReadPaintedSourceLabel(inlineBreak, "North", fontPrefix: "CAT");
        var second = PortableRenderingTests.ReadPaintedSourceLabel(inlineBreak, "Sales", fontPrefix: "CAT");
        TestAssert.True(first[0].Origin.Y > second[0].Origin.Y + 10d, "Each authored line keeps its own baseline in the manual box.");
        PdfLinkAnnotation link = inlineBreak.Annotations.Single();
        TestAssert.Equal("https://example.invalid/chart-axis", link.Uri);
        TestAssert.True(link.Y <= second[0].Origin.Y && link.Y + link.Height < first[0].Origin.Y,
            "The cached field link follows the second line.");

        PdfPage paragraphBreak = Render("</a:p><a:p>");
        TestAssert.Equal(inlineBreak.Content, paragraphBreak.Content);
        TestAssert.Equal(link, paragraphBreak.Annotations.Single());

        PdfPage Render(string boundary) =>
            RenderChartTitlePage("", AxisTitleRelationships, AxisTitleChart("l", north + boundary + sales, layout), resolver).Pages.Single();
    }

    public static void PptxOutOfRangeAxisTitleLayoutRetainsAutomaticInk()
    {
        var template = PptxInheritanceFixture.ReadParts(
            TestFixtures.PublicCasePath("pptx-ladder-11-chart-default-axis-titles-probe.pptx"),
            "22B11FC593FA6FAE8DC2D33A0CA4112C45420716BF4AE7BD9142498D1C27BF41");
        var resolver = new PortableRenderingTests.PinnedResolver();
        var (automatic, automaticDiagnostics) = Render();
        var expected = PortableRenderingTests.ReadPaintedSourceLabel(automatic, "Category Axis", fontPrefix: "CAT");
        PortableRenderingTests.ReadPaintedSourceLabel(automatic, "Value Axis", fontPrefix: "CAT");
        TestAssert.Equal(0, automaticDiagnostics.Count);

        (string Field, string Value)[] invalidCases =
        [
            ("w", "-0.25"), ("w", "1.25"),
            ("h", "-0.25"), ("h", "1.25"),
            ("x", "-0.25"), ("x", "1.25"),
            ("y", "-1.25"), ("y", "1.25")
        ];
        foreach (var (field, value) in invalidCases)
        {
            var (page, diagnostics) = Render(field, value);
            TestAssert.Equal(automatic.Content, page.Content);
            TestAssert.Equal(0, diagnostics.Count);
        }

        VerifyManualPosition(Render("x", "0.125"));
        VerifyManualPosition(Render("x", "-0.25", xMode: "factor"));
        VerifyManualPosition(Render("x", "-0.25", xMode: null));
        VerifyManualPosition(Render("x", "-0.25", xMode: "unknown"));

        void VerifyManualPosition((PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) result)
        {
            var ink = PortableRenderingTests.ReadPaintedSourceLabel(result.Page, "Category Axis", fontPrefix: "CAT");
            TestAssert.True(Vector2.Distance(expected[0].Origin, ink[0].Origin) > 1f,
                "The retained manual layout still moves the title.");
            TestAssert.Equal(0, result.Diagnostics.Count);
        }

        (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(string? field = null, string? value = null,
            string? xMode = "edge")
        {
            var parts = new Dictionary<string, byte[]>(template, StringComparer.Ordinal);
            if (field is not null)
            {
                PptxInheritanceFixture.Edit(parts, "ppt/charts/chart1.xml", xml =>
                {
                    XNamespace c = OoxNamespaces.ChartNamespace;
                    XElement title = xml.Descendants(c + "catAx").Single().Element(c + "title")!;
                    var layout = new XElement(c + "manualLayout",
                        xMode is null ? null : new XElement(c + "xMode", new XAttribute("val", xMode)),
                        new XElement(c + "yMode", new XAttribute("val", "factor")),
                        new XElement(c + "wMode", new XAttribute("val", "edge")),
                        new XElement(c + "hMode", new XAttribute("val", "edge")),
                        new XElement(c + "x", new XAttribute("val", "0.125")),
                        new XElement(c + "y", new XAttribute("val", "0.125")),
                        new XElement(c + "w", new XAttribute("val", "0.625")),
                        new XElement(c + "h", new XAttribute("val", "0.625")));
                    layout.Element(c + field)!.SetAttributeValue("val", value);
                    title.Element(c + "tx")!.AddAfterSelf(new XElement(c + "layout", layout));
                });
            }

            var diagnostics = new List<OoxPdfDiagnostic>();
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            PdfPage page = new PptxRenderer(resolver).RenderPagesAsync(
                new PptxReader().Read(package, default), package, diagnostics.Add, default).ToBlockingEnumerable().Single();
            return (page, diagnostics);
        }
    }

    public static void PptxManualChartTitlesFitTheirTextInsideTheChart()
    {
        const string id = "PPTX_CHART_TITLE_TEXT_CLIPPED";
        const string caption = "Manual caption";
        XNamespace c = OoxNamespaces.ChartNamespace;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (bool axis in new[] { false, true })
        {
            string fontPrefix = axis ? "CAT" : "CT";
            var anchor = Render(axis, "", "0.18", "100000");
            var shortBox = Render(axis, """<c:w val="0.015"/><c:h val="0.02"/>""", "0.18", "100000");
            var tallBox = Render(axis, """<c:w val="0.7"/><c:h val="0.52"/>""", "0.18", "100000");
            var fittingEllipsis = Render(axis, "", "0.18", "100000", ellipsis: true);
            PortableRenderingTests.ReadPaintedSourceLabel(anchor.Pages.Single(), caption, fontPrefix: fontPrefix);
            TestAssert.Equal(anchor.Pages.Single().Content, shortBox.Pages.Single().Content);
            TestAssert.Equal(anchor.Pages.Single().Content, tallBox.Pages.Single().Content);
            TestAssert.Equal(anchor.Pages.Single().Content, fittingEllipsis.Pages.Single().Content);
            TestAssert.True(anchor.Diagnostics.Concat(shortBox.Diagnostics).Concat(tallBox.Diagnostics).Concat(fittingEllipsis.Diagnostics)
                .All(item => item.Id is not (id or "PPTX_UNSUPPORTED_TEXT_OVERFLOW")),
                "The declared extents do not clip title ink.");

            var clipped = Render(axis, "", "0.965", "100000");
            var warning = clipped.Diagnostics.Single(item => item.Id == id);
            TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
            TestAssert.Equal("/ppt/charts/chart1.xml", warning.PartName);
            TestAssert.Equal(1, warning.SlideIndex);
            TestAssert.Equal(axis ? "axis title" : "chart title", warning.Feature);
            var clipping = TestAssert.Throws<InvalidOperationException>(() =>
                PortableRenderingTests.ReadPaintedSourceLabel(clipped.Pages.Single(), caption, fontPrefix: fontPrefix));
            TestAssert.Contains("Every source glyph must remain inside the paper and effective clips", clipping.Message);

            var clippedEllipsis = Render(axis, "", "0.965", "100000", ellipsis: true);
            TestAssert.Equal(clipped.Pages.Single().Content, clippedEllipsis.Pages.Single().Content);
            var ellipsisWarning = clippedEllipsis.Diagnostics.Single(item => item.Id is id or "PPTX_UNSUPPORTED_TEXT_OVERFLOW");
            TestAssert.Equal(id, ellipsisWarning.Id);
            TestAssert.Contains("requested ellipsis marker", ellipsisWarning.Message);

            var transparent = Render(axis, "", "0.965", "0", ellipsis: true);
            TestAssert.True(transparent.Diagnostics.All(item => item.Id is not (id or "PPTX_UNSUPPORTED_TEXT_OVERFLOW")),
                "An intentionally transparent title has no visible ink to clip.");
        }

        (IReadOnlyList<PdfPage> Pages, IReadOnlyList<OoxPdfDiagnostic> Diagnostics) Render(
            bool axis, string extents, string y, string alpha, bool ellipsis = false)
        {
            string layout = $$"""
                <c:layout><c:manualLayout><c:x val="0.15"/><c:y val="{{y}}"/>{{extents}}
                </c:manualLayout></c:layout>
                """;
            string run = $$"""
                <a:r><a:rPr sz="1400" b="0"><a:solidFill><a:srgbClr val="000000"><a:alpha val="{{alpha}}"/></a:srgbClr></a:solidFill></a:rPr>
                  <a:t>{{caption}}</a:t></a:r>
                """;
            var chart = XElement.Parse(AxisTitleChart("l", run, layout));
            XElement title = chart.Descendants(c + "title").Single();
            if (ellipsis)
                RequestChartTitleEllipsis(title);
            if (!axis)
            {
                title.Remove();
                chart.Element(c + "chart")!.AddFirst(title);
            }

            return RenderChartTitlePage("", null, chart.ToString(), resolver);
        }
    }

    public static void PptxRotatedAxisTitleEllipsisReportsObservedInkClipping()
    {
        const string id = "PPTX_UNSUPPORTED_TEXT_OVERFLOW";
        const string shortCaption = "Northern Sales";
        string longCaption = string.Join(" ", Enumerable.Repeat(shortCaption, 9));
        var resolver = new PortableRenderingTests.PinnedResolver();
        var fitted = Render(shortCaption);
        PortableRenderingTests.ReadPaintedSourceLabel(fitted.Pages.Single(), shortCaption, fontPrefix: "CAT");
        TestAssert.True(fitted.Diagnostics.All(item => item.Id != id), "Fitting rotated ink needs no ellipsis warning.");

        var clipped = Render(longCaption);
        var error = TestAssert.Throws<InvalidOperationException>(() =>
            PortableRenderingTests.ReadPaintedSourceLabel(clipped.Pages.Single(), longCaption, fontPrefix: "CAT"));
        TestAssert.Contains("Every source glyph must remain inside the paper and effective clips", error.Message);
        var warning = clipped.Diagnostics.Single(item => item.Id == id);
        TestAssert.Equal("/ppt/charts/chart1.xml", warning.PartName);
        TestAssert.Equal("axis title", warning.Feature);
        TestAssert.Contains("requested ellipsis marker", warning.Message);

        (IReadOnlyList<PdfPage> Pages, IReadOnlyList<OoxPdfDiagnostic> Diagnostics) Render(string text)
        {
            var chart = XElement.Parse(AxisTitleChart("l", $"""<a:r><a:rPr sz="1800"/><a:t>{text}</a:t></a:r>"""));
            RequestChartTitleEllipsis(chart.Descendants(OoxNamespaces.ChartNamespace + "title").Single());
            return RenderChartTitlePage("", null, chart.ToString(), resolver);
        }
    }

    private static void RequestChartTitleEllipsis(XElement title)
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        title.Add(new XElement(OoxNamespaces.ChartNamespace + "txPr",
            new XElement(a + "bodyPr", new XAttribute("vertOverflow", "ellipsis")), new XElement(a + "p")));
    }

    private const string AxisTitleRelationships = """
        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
          <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/chart-axis" TargetMode="External"/>
        </Relationships>
        """;

    private static string AxisTitleChart(string side, string runs, string layout = "") => $$"""
        <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
          <c:chart>
            <c:plotArea>
              <c:barChart>
                <c:barDir val="col"/>
                <c:grouping val="clustered"/>
                <c:ser>
                  <c:idx val="0"/><c:order val="0"/>
                  <c:tx><c:strLit><c:pt idx="0"><c:v>Series</c:v></c:pt></c:strLit></c:tx>
                  <c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>
                  <c:val><c:numLit><c:pt idx="0"><c:v>4</c:v></c:pt></c:numLit></c:val>
                </c:ser>
                <c:axId val="10"/><c:axId val="20"/>
              </c:barChart>
              <c:catAx><c:axId val="10"/><c:axPos val="b"/><c:crossAx val="20"/><c:tickLblPos val="none"/></c:catAx>
              <c:valAx><c:axId val="20"/><c:axPos val="{{side}}"/><c:scaling><c:min val="0"/><c:max val="5"/></c:scaling>
                <c:crossAx val="10"/><c:majorUnit val="5"/><c:tickLblPos val="none"/>
                <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>{{runs}}</a:p></c:rich></c:tx>{{layout}}<c:overlay val="0"/></c:title>
              </c:valAx>
            </c:plotArea>
          </c:chart>
        </c:chartSpace>
        """;

    public static void PptxChartDataLabelCustomTextHyperlinkEmitsUriAnnotation()
    {
        foreach (IFontResolver? resolver in new IFontResolver?[] { null, new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderChartTitlePage(
                "",
                """
                    <?xml version="1.0" encoding="UTF-8"?>
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/chart-label" TargetMode="External"/>
                    </Relationships>
                    """,
                """
                    <?xml version="1.0" encoding="UTF-8"?>
                    <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                      <c:chart>
                        <c:plotArea>
                          <c:barChart>
                            <c:barDir val="col"/>
                            <c:grouping val="clustered"/>
                            <c:ser>
                              <c:idx val="0"/><c:order val="0"/>
                              <c:tx><c:strLit><c:pt idx="0"><c:v>Series</c:v></c:pt></c:strLit></c:tx>
                              <c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>
                              <c:val><c:numLit><c:pt idx="0"><c:v>4</c:v></c:pt></c:numLit></c:val>
                            </c:ser>
                            <c:dLbls><c:dLbl><c:idx val="0"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Point link</a:t></a:r></a:p></c:rich></c:tx></c:dLbl></c:dLbls>
                            <c:axId val="10"/><c:axId val="20"/>
                          </c:barChart>
                          <c:catAx><c:axId val="10"/><c:axPos val="b"/><c:crossAx val="20"/><c:tickLblPos val="none"/></c:catAx>
                          <c:valAx><c:axId val="20"/><c:axPos val="l"/><c:scaling><c:min val="0"/><c:max val="5"/></c:scaling><c:crossAx val="10"/><c:majorUnit val="5"/><c:tickLblPos val="none"/></c:valAx>
                        </c:plotArea>
                      </c:chart>
                    </c:chartSpace>
                    """, fontResolver: resolver);

            PdfLinkAnnotation annotation = pages.Single().Annotations.Single();
            TestAssert.Equal("https://example.invalid/chart-label", annotation.Uri);
            TestAssert.True(annotation.Width > 0d && annotation.Height > 0d, "Chart data label links need a non-degenerate box.");
            TestAssert.True(annotation.Width < 288d, "Chart data label links must cover the run span, not the whole frame.");
            TestAssert.True(annotation.X >= 72d && annotation.X + annotation.Width <= 360d, "Chart data label links must sit inside the chart frame horizontally.");
            TestAssert.True(annotation.Y >= 252d && annotation.Y + annotation.Height <= 468d, "Chart data label links must sit inside the chart frame vertically.");
            TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A resolvable chart data label hyperlink should not emit hyperlink diagnostics.");
        }
    }

    internal static (List<PdfPage> Pages, List<OoxPdfDiagnostic> Diagnostics) RenderChartTitlePage(string titleRunXml,
        string? chartRelsXml, string? chartXmlOverride = null, IFontResolver? fontResolver = null,
        bool? autoTitleDeleted = null, string? chartStyleXml = null)
    {
        string contentTypes = PptxTests.BasicContentTypes().Replace(
            "</Types>",
            """
              <Override PartName="/ppt/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>
            </Types>
            """);
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = contentTypes,
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/_rels/slide1.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
                </Relationships>
                """,
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:nvGraphicFramePr><p:cNvPr id="2" name="Chart"/><p:nvPr/></p:nvGraphicFramePr>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="2743200"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """,
            ["ppt/charts/chart1.xml"] = chartXmlOverride ?? $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <c:chart>
                    <c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>{{titleRunXml}}</a:p></c:rich></c:tx></c:title>
                    {{(autoTitleDeleted is bool deleted ? $"<c:autoTitleDeleted val=\"{(deleted ? 1 : 0)}\"/>" : "")}}
                    <c:plotArea>
                      <c:barChart>
                        <c:barDir val="col"/>
                        <c:grouping val="clustered"/>
                        <c:ser>
                          <c:idx val="0"/><c:order val="0"/>
                          <c:tx><c:strLit><c:pt idx="0"><c:v>Series</c:v></c:pt></c:strLit></c:tx>
                          <c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt></c:strLit></c:cat>
                          <c:val><c:numLit><c:pt idx="0"><c:v>4</c:v></c:pt></c:numLit></c:val>
                        </c:ser>
                        <c:axId val="10"/><c:axId val="20"/>
                      </c:barChart>
                      <c:catAx><c:axId val="10"/><c:axPos val="b"/><c:crossAx val="20"/><c:tickLblPos val="none"/></c:catAx>
                      <c:valAx><c:axId val="20"/><c:axPos val="l"/><c:scaling><c:min val="0"/><c:max val="5"/></c:scaling><c:crossAx val="10"/><c:majorUnit val="5"/><c:tickLblPos val="none"/></c:valAx>
                    </c:plotArea>
                  </c:chart>
                </c:chartSpace>
                """
        };
        if (chartRelsXml is not null)
        {
            parts["ppt/charts/_rels/chart1.xml.rels"] = chartRelsXml;
        }
        if (chartStyleXml is not null)
        {
            parts["ppt/charts/style1.xml"] = chartStyleXml;
        }

        using MemoryStream stream = TestFixtures.CreateZipPackage(parts);
        using OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        var diagnostics = new List<OoxPdfDiagnostic>();
        List<PdfPage> pages = new PptxRenderer(fontResolver).RenderPagesAsync(document, package, diagnostics.Add, CancellationToken.None).ToBlockingEnumerable().ToList();
        if (fontResolver is MissingTestFontResolver)
            TestAssert.True(pages[0].FallbackFonts.Count > 0 && pages[0].Fonts.Count == 0, "The missing-font control must use standard PDF fonts.");
        return (pages, diagnostics);
    }
}
