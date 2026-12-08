using System.Globalization;
using System.IO.Compression;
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

internal static class PptxTextSpacingTests
{
    private const string TabStops = """<a:tabLst><a:tab pos="1828800"/></a:tabLst>""";
    private const string ExplicitTabStop = "<a:pPr>" + TabStops + "</a:pPr>";
    private const string TabbedText = "A\tB";
    private const string TabFieldUri = "https://example.invalid/tab-field";

    public static void PptxSyntheticTextBoxHonorsTabCharacters()
    {
        var page = RenderTabProbe(ExplicitTabStop + TabProbeRun(TabbedText));
        AssertTabPosition(page, 216d);
        string physicalStop = ExplicitTabStop.Replace("1828800", "144pt", StringComparison.Ordinal);
        TestAssert.Equal(page.Content, RenderTabProbe(physicalStop + TabProbeRun(TabbedText)).Content);

        // A matrix at the tab stop can belong to another glyph.
        var decoy = RenderTabProbe(TabProbeRun("A"), leftEmu: 2743200);
        var decoyGlyph = PortableRenderingTests.ReadPaintedSourceLabel(decoy, "A").Single();
        TestAssert.True(Math.Abs(decoyGlyph.Origin.X - 216d) < .002d, "The decoy occupies the expected B position.");
        TestAssert.Throws<InvalidOperationException>(() => AssertTabPosition(decoy, 216d));
    }

    public static void PptxSyntheticTextBoxUsesDefaultTabStops()
    {
        var page = RenderTabProbe(TabProbeRun(TabbedText));
        AssertTabPosition(page, 144d);
    }

    public static void PptxAuthoredDefaultTabSizeResolvesAcrossTheParagraphCascade()
    {
        const string inherited = """<a:lstStyle><a:lvl1pPr defTabSz="304800"/></a:lstStyle>""";
        const string direct = """<a:pPr defTabSz="304800"/>""";
        AssertTabPosition(RenderTabProbe(direct + TabProbeRun(TabbedText)), 96d);
        AssertTabPosition(RenderTabProbe("<a:pPr/>" + TabProbeRun(TabbedText), listStyle: inherited), 96d);
        AssertTabPosition(RenderTabProbe("""<a:pPr defTabSz="508000"/>""" + TabProbeRun(TabbedText), listStyle: inherited), 112d);
        var adjacent = PortableRenderingTests.ReadPaintedSourceLabel(RenderTabProbe(TabProbeRun("AB")), "AB");
        foreach (string zero in new[] { "0", "0pt" })
        {
            var zeroTab = RenderTabProbe($"<a:pPr defTabSz='{zero}'/>" + TabProbeRun(TabbedText), listStyle: inherited);
            TestAssert.True(adjacent.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(zeroTab, "AB")),
                "An authored zero default leaves both glyphs at their adjacent positions.");
        }
        AssertTabPosition(RenderTabProbe("""<a:pPr defTabSz="0.00001pt"/>""" + TabProbeRun(TabbedText)), 144d);
        string physicalInherited = inherited.Replace("304800", "24pt", StringComparison.Ordinal);
        AssertTabPosition(RenderTabProbe("<a:pPr/>" + TabProbeRun(TabbedText), listStyle: physicalInherited), 96d);

        const string withExplicit = """<a:pPr defTabSz="304800"><a:tabLst><a:tab pos="381000" algn="l"/></a:tabLst></a:pPr>""";
        string tabbed = TabProbeRun("A\tB\tC");
        var page = RenderTabProbe(withExplicit + tabbed);
        string physical = withExplicit.Replace("304800", "24pt", StringComparison.Ordinal)
            .Replace("381000", "30pt", StringComparison.Ordinal);
        TestAssert.Equal(page.Content, RenderTabProbe(physical + tabbed).Content);
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "ABC");
        TestAssert.Equal(3, glyphs.Count);
        TestAssert.True(Math.Abs(glyphs[1].Origin.X - 102d) < .002d && Math.Abs(glyphs[2].Origin.X - 120d) < .002d,
            "The explicit first stop takes precedence and subsequent tabs use the authored grid.");
    }

    public static void PptxRightTabFitsSplitFieldAndLinkAtTheFrameEdge()
    {
        const string stops = """<a:tabLst><a:tab pos="812800" algn="r"/></a:tabLst>""";
        string paddedStops = stops.Replace("algn=\"r\"", "algn=\" &#x9;r&#xA; \"", StringComparison.Ordinal);
        foreach (bool inherited in new[] { false, true })
        {
            var page = RenderSplitTabField(stops, 812800, "B", "C", inherited);
            var padded = RenderSplitTabField(paddedStops, 812800, "B", "C", inherited);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "ABCD");
            var link = page.Annotations.Single();

            TestAssert.Equal(page.Content, padded.Content);
            TestAssert.Equal(link, padded.Annotations.Single());
            TestAssert.Equal(TabFieldUri, link.Uri);
            TestAssert.True(glyphs[1].Origin.X > glyphs[0].Origin.X && glyphs[2].Origin.X > glyphs[1].Origin.X &&
                Math.Abs(glyphs[2].Origin.Y - glyphs[0].Origin.Y) < .002d,
                "The entire split field fits on the first baseline.");
            TestAssert.True(Math.Abs(link.X + link.Width - 136d) < .002d &&
                glyphs[2].Ink.X >= link.X - .002d && glyphs[2].Ink.X + glyphs[2].Ink.Width <= 136d,
                "The linked run and its ink fit against the authored right tab.");
            TestAssert.True(Math.Abs(glyphs[3].Origin.X - glyphs[0].Origin.X) < .002d && glyphs[3].Origin.Y < glyphs[0].Origin.Y,
                "The manual break ends the tab field and resets the line origin.");
        }
    }

    public static void PptxCenterTabFitsAllSplitFieldGlyphsInsideTheClip()
    {
        const double center = 184d;
        const double rightEdge = 216d;
        var page = Render("ctr");
        var padded = Render(" &#x9;ctr&#xA; ");
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "ABBBBBD");
        var link = page.Annotations.Single();

        TestAssert.Equal(page.Content, padded.Content);
        TestAssert.Equal(link, padded.Annotations.Single());
        TestAssert.Equal(7, glyphs.Count);
        TestAssert.Equal(TabFieldUri, link.Uri);
        TestAssert.True(Math.Abs((glyphs[1].Origin.X + link.X + link.Width) / 2d - center) < .002d,
            "The center stop aligns the advance of the complete field, including the linked run.");
        TestAssert.True(glyphs.Skip(1).Take(5).All(glyph =>
            Math.Abs(glyph.Origin.Y - glyphs[0].Origin.Y) < .002d &&
            glyph.Ink.X >= 72d && glyph.Ink.X + glyph.Ink.Width <= rightEdge),
            "All five field glyphs paint wholly inside the original frame on the first baseline.");
        TestAssert.True(glyphs[3].Ink.X >= link.X - .002d &&
            glyphs[5].Ink.X + glyphs[5].Ink.Width <= link.X + link.Width + .002d &&
            Math.Abs(glyphs[6].Origin.X - glyphs[0].Origin.X) < .002d &&
            glyphs[6].Origin.Y < glyphs[0].Origin.Y,
            "The link covers its own ink and the manual break terminates the measured field.");

        var left = Render("l");
        var malformed = Render("&#xA0;ctr&#xA0;");
        TestAssert.Equal(left.Content, malformed.Content);
        TestAssert.True(left.Annotations.SequenceEqual(malformed.Annotations),
            "Non-XML whitespace keeps the fallback tab and its link rectangle.");

        static PdfPage Render(string alignment) => RenderSplitTabField(
            $"""<a:tabLst><a:tab pos="1422400" algn="{alignment}"/></a:tabLst>""",
            1828800, "BB", "BBB", inherited: false, noWrap: true);
    }

    private static PdfPage RenderSplitTabField(string stops, int widthEmu, string first, string linked,
        bool inherited, bool noWrap = false)
    {
        string paragraphProperties = inherited ? "<a:pPr/>" : $"<a:pPr>{stops}</a:pPr>";
        string style = inherited ? $"<a:lstStyle><a:lvl1pPr>{stops}</a:lvl1pPr></a:lstStyle>" : "<a:lstStyle/>";
        string wrap = noWrap ? " wrap=\"none\"" : "";
        string slide = $$"""
            <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                   xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                   xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:cSld><p:spTree><p:sp>
                <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="{{widthEmu}}" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                <p:txBody>
                  <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" horzOverflow="clip"{{wrap}}><a:noAutofit/></a:bodyPr>
                  {{style}}
                  <a:p>{{paragraphProperties}}{{TabProbeRun("A\t")}}{{TabProbeRun(first)}}
                    <a:r><a:rPr sz="1400"><a:latin typeface="DejaVu Sans"/><a:hlinkClick r:id="tabLink"/></a:rPr><a:t>{{linked}}</a:t></a:r>
                    <a:br/>{{TabProbeRun("D")}}
                  </a:p>
                </p:txBody>
              </p:sp></p:spTree></p:cSld>
            </p:sld>
            """;
        var entries = PptxTests.BasicSlidePackageEntries(slide);
        entries["ppt/slides/_rels/slide1.xml.rels"] = $$"""
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              <Relationship Id="tabLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{{TabFieldUri}}" TargetMode="External"/>
            </Relationships>
            """;
        using var input = TestFixtures.CreateZipPackage(entries);
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
    }

    public static void PptxAuthoredOuterParagraphSpacingMatchesLiteralInsets()
    {
        const string label = "EDGE LABEL";
        const string uri = "https://example.invalid/edge-spacing";
        foreach (var (anchor, y) in new[] { ("t", -20), ("ctr", 104), ("b", 235) })
        {
            PdfPage authored = Render(anchor, y, "1", 0, 0);
            PdfPage literal = Render(anchor, y, null, 24, 12);
            var actual = PortableRenderingTests.ReadPaintedSourceLabel(authored, label);
            var expected = PortableRenderingTests.ReadPaintedSourceLabel(literal, label);
            TestAssert.True(expected.SequenceEqual(actual), $"Outer spacing uses the literal inset's ink placement for anchor {anchor}.");
            if (anchor == "ctr")
            {
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(literal, "INNER").SequenceEqual(
                    PortableRenderingTests.ReadPaintedSourceLabel(authored, "INNER")), "Spacing between paragraphs stays in the centered block.");
            }
            PdfLinkAnnotation link = authored.Annotations.Single();
            PdfLinkAnnotation expectedLink = literal.Annotations.Single();
            TestAssert.Equal(uri, link.Uri);
            double literalLinkBottom = Math.Max(link.Y, literal.Height - y - 104 + 12);
            double literalLinkTop = Math.Min(link.Y + link.Height, literal.Height - y - 24);
            TestAssert.True(Math.Abs(link.X - expectedLink.X) < .002d && Math.Abs(link.Width - expectedLink.Width) < .002d &&
                Math.Abs(literalLinkBottom - expectedLink.Y) < .002d && Math.Abs(literalLinkTop - expectedLink.Y - expectedLink.Height) < .002d,
                $"The spaced label's link follows its ink and the literal inset's clip for anchor {anchor}.");
            TestAssert.True(actual.All(glyph => glyph.Ink.X >= link.X - .002d && glyph.Ink.Y >= link.Y - .002d &&
                glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .002d &&
                glyph.Ink.Y + glyph.Ink.Height <= link.Y + link.Height + .002d),
                $"The authored frame preserves full linked ink for anchor {anchor}.");
        }

        PdfPage defaultTop = Render("t", -20, null, 0, 0);
        PdfPage disabledTop = Render("t", -20, "0", 0, 0);
        TestAssert.Equal(defaultTop.Content, disabledTop.Content);
        TestAssert.Equal(0, disabledTop.Annotations.Count);

        static PdfPage Render(string anchor, int y, string? flag, int top, int bottom)
        {
            string setting = flag is null ? "" : $"spcFirstLastPara=\"{flag}\"";
            string secondParagraph = anchor != "ctr" ? "" : """
                <a:p><a:pPr><a:spcBef><a:spcPts val="400"/></a:spcBef><a:spcAft><a:spcPts val="1200"/></a:spcAft></a:pPr>
                  <a:r><a:rPr sz="1200"><a:latin typeface="DejaVu Sans"/></a:rPr><a:t>INNER</a:t></a:r>
                </a:p>
                """;
            var entries = PptxTests.BasicSlidePackageEntries($$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="{{y * 12700}}"/><a:ext cx="2286000" cy="1320800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr anchor="{{anchor}}" lIns="0" rIns="0" tIns="{{top * 12700}}" bIns="{{bottom * 12700}}" {{setting}} wrap="none" vertOverflow="clip"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:pPr><a:spcBef><a:spcPts val="2400"/></a:spcBef><a:spcAft><a:spcPts val="1200"/></a:spcAft></a:pPr>
                        <a:r><a:rPr sz="1200"><a:latin typeface="DejaVu Sans"/><a:hlinkClick r:id="edge"/></a:rPr><a:t>{{label}}</a:t></a:r>
                      </a:p>{{secondParagraph}}
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """);
            entries["ppt/slides/_rels/slide1.xml.rels"] = $$"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="edge" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{{uri}}" TargetMode="External"/>
                </Relationships>
                """;
            using var input = TestFixtures.CreateZipPackage(entries);
            using var package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxSyntheticTextBoxIgnoresStandaloneTabElements() => AssertStandaloneTabPaint("");

    public static void PptxSyntheticTextBoxIgnoresStandaloneExplicitTabStops() => AssertStandaloneTabPaint(ExplicitTabStop);

    private static void AssertStandaloneTabPaint(string paragraphProperties)
    {
        string before = paragraphProperties + TabProbeRun("A");
        string after = TabProbeRun("B");
        var expected = PortableRenderingTests.ReadPaintedSourceLabel(RenderTabProbe(before + after), "AB");
        var actual = PortableRenderingTests.ReadPaintedSourceLabel(RenderTabProbe(before + "<a:tab/>" + after), "AB");

        TestAssert.Equal(2, expected.Count);
        TestAssert.Equal(2, actual.Count);
        TestAssert.True(actual[1].Origin.X > actual[0].Origin.X &&
            actual[0].Origin == expected[0].Origin && actual[1].Origin == expected[1].Origin,
            "A standalone tab leaves both glyphs at their no-tab origins.");
    }

    public static void PptxTextModelInheritsListStyleTabStops()
    {
        using var input = PptxTests.CreateSingleTextShapePackage("<a:pPr/>" + TabProbeRun(TabbedText),
            "<a:lstStyle><a:lvl1pPr>" + TabStops + "</a:lvl1pPr></a:lstStyle>");
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        var paragraph = PptxRenderer.InspectTextFrameModels(document, package, 0).Single().Paragraphs.Single();

        TestAssert.Equal(1, paragraph.TabStops.Count);
        TestAssert.Equal(144d, paragraph.TabStops[0]);
    }

    private static void AssertTabPosition(PdfPage page, double expectedX)
    {
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "AB");
        TestAssert.Equal(2, glyphs.Count);
        TestAssert.True(Math.Abs(glyphs[0].Origin.X - 72d) < .002d &&
            Math.Abs(glyphs[1].Origin.X - expectedX) < .002d &&
            Math.Abs(glyphs[0].Origin.Y - glyphs[1].Origin.Y) < .002d,
            $"A and B paint on one baseline, with B at X={expectedX}pt.");
    }

    private static PdfPage RenderTabProbe(string paragraph, int leftEmu = 914400, string listStyle = "<a:lstStyle/>")
    {
        using var input = PptxTests.CreateSingleTextShapePackage(paragraph, listStyle, leftEmu);
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
    }

    private static string TabProbeRun(string text) =>
        $"""<a:r><a:rPr sz="1800"><a:latin typeface="DejaVu Sans"/></a:rPr><a:t>{text}</a:t></a:r>""";

    public static void PptxSyntheticTextBoxTreatsNarrowNoBreakSpaceAsHiddenAdvance()
    {
        using var input = PptxTests.CreateSingleTextShapePackage(
            """<a:r><a:rPr sz="2600"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha&#x202F;beta</a:t></a:r>""");
        using var package = OoxPackage.Open(input, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot line = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single();

        TestAssert.True(line.Spans.Any(span => span.Text == "Alpha"), "Expected narrow no-break space to split the preceding word span.");
        TestAssert.True(line.Spans.Any(span => span.Text == "beta"), "Expected narrow no-break space to split the following word span.");
        TestAssert.True(line.Spans.All(span => !span.Text.Contains('\u202F', StringComparison.Ordinal)), "Expected narrow no-break space to stay out of emitted text spans.");
        TestAssert.True(line.Spans.Zip(line.Spans.Skip(1), (left, right) => right.X - (left.X + left.Width)).Any(gap => gap > 0d), "Expected narrow no-break space to contribute hidden advance between words.");
        PptxTextFlowSegmentSnapshot hiddenAdvance = PptxRenderer.InspectTextFlow(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Runs)
            .SelectMany(run => run.Segments)
            .Single(segment => segment.Kind == "NoBreakHiddenAdvance");
        TestAssert.Equal("\u202F", hiddenAdvance.AdvanceText);
    }

    public static void PptxSyntheticTextBoxNoBreakSpaceKeepsWrappedClusterTogether()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3175000" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2600"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha beta gamma +2&#x202F;points omega</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        // The pinned Unicode face includes the narrow no-break space in this fixture.
        var fonts = new PresentationFontResolver(new PortableRenderingTests.PinnedResolver());

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: fonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Where(line => line.Spans.Count > 0)
            .ToArray();

        int tokenLine = Array.FindIndex(lines, line => line.Spans.Any(span => span.Text == "+2"));
        int followingLine = Array.FindIndex(lines, line => line.Spans.Any(span => span.Text == "points"));

        TestAssert.True(tokenLine >= 0, "Expected the no-break cluster's leading token to be present.");
        TestAssert.Equal(tokenLine, followingLine);
        TestAssert.True(!lines.Take(tokenLine).Any(line => line.Spans.Any(span => span.Text == "+2")), "Expected the leading token to move with the following no-break word.");
        TestAssert.True(lines[tokenLine].Spans.All(span => !span.Text.Contains('\u202F', StringComparison.Ordinal)), "Expected no-break space to remain a hidden advance after wrapping.");
    }

    public static void PptxWrappedNoBreakClusterKeepsInkAndLinkInNextColumn()
    {
        // With the pinned font, 310pt fits the prefix through the space.
        // At 297pt the token fits but its no-break space overflows.
        var cases = new[]
        {
            (Columns: 2, ColumnWidth: 310, Overflow: "clip", ManualBreak: false, Linked: false, Space: "&#x202F;"),
            (Columns: 2, ColumnWidth: 310, Overflow: "clip", ManualBreak: false, Linked: true, Space: "&#x202F;"),
            (Columns: 2, ColumnWidth: 310, Overflow: "clip", ManualBreak: true, Linked: false, Space: "&#x202F;"),
            (Columns: 2, ColumnWidth: 310, Overflow: "overflow", ManualBreak: false, Linked: false, Space: "&#x202F;"),
            (Columns: 1, ColumnWidth: 310, Overflow: "clip", ManualBreak: false, Linked: false, Space: "&#x202F;"),
            (Columns: 2, ColumnWidth: 310, Overflow: "clip", ManualBreak: false, Linked: false, Space: "&#xA0;"),
            (Columns: 2, ColumnWidth: 297, Overflow: "clip", ManualBreak: false, Linked: false, Space: "&#x202F;"),
            (Columns: 2, ColumnWidth: 297, Overflow: "clip", ManualBreak: false, Linked: true, Space: "&#xA0;"),
        };

        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var (columns, columnWidth, overflow, manualBreak, linked, space) in cases)
        {
            string runs = manualBreak ? NoBreakRun("Alpha beta gamma ") + "<a:br/>" + NoBreakRun($"+2{space}points omega")
                : linked ? NoBreakRun("Alpha beta gamma ") + NoBreakRun("+2", """<a:hlinkClick r:id="points"/>""") + NoBreakRun($"{space}points omega")
                : NoBreakRun($"Alpha beta gamma +2{space}points omega");
            var page = RenderNoBreakTextBox(runs, columns, columnWidth, overflow, fonts);
            var token = PortableRenderingTests.ReadPaintedSourceLabel(page, "+2");
            var word = PortableRenderingTests.ReadPaintedSourceLabel(page, "points");
            var prefix = PortableRenderingTests.ReadPaintedSourceLabel(page, "Alpha beta gamma");
            double columnX = 72 + (columns - 1) * (columnWidth + NoBreakColumnGap);
            TestAssert.True(token[0].Origin.X >= columnX - .002 && token[0].Origin.X < columnX + 12 &&
                word[0].Origin.X > token[^1].Origin.X && Math.Abs(word[0].Origin.Y - token[0].Origin.Y) < .002,
                $"The wrapped cluster paints on its next line for {columnWidth}pt and {space}.");
            TestAssert.True(prefix.All(glyph => columns == 2 ? glyph.Origin.X < columnX : glyph.Origin.Y > token[0].Origin.Y),
                $"The preceding words stay on their source line for {columnWidth}pt and {space}.");
            TestAssert.Equal(linked ? 1 : 0, page.Annotations.Count);
            if (linked)
            {
                var link = page.Annotations.Single();
                TestAssert.Equal(NoBreakLinkUri, link.Uri);
                TestAssert.True(link.X >= columnX - .002 && token.All(glyph =>
                    glyph.Ink.X >= link.X - .002 && glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .002),
                    "The moved token's link covers its horizontal ink in the destination column.");
            }
        }
    }

    public static void PptxWrappedNoBreakPhrasePreservesMeasuredAdvances()
    {
        var fonts = new PortableRenderingTests.PinnedResolver();
        string linkedToken = NoBreakRun("+2", """<a:hlinkClick r:id="points"/>""");
        string prefix = NoBreakRun("Alpha beta ");
        // The first line fits through "points". At the narrower width the
        // following word can require a third line and trigger column balancing.
        string phrase = prefix + linkedToken + NoBreakRun("&#xA0;po") + NoBreakRun("ints&#x202F;total omega");
        foreach (int width in new[] { 286, 310 })
        {
            var chain = RenderNoBreakTextBox(phrase, 2, width, "clip", fonts);
            var alpha = PortableRenderingTests.ReadPaintedSourceLabel(chain, "Alpha beta");
            var token = PortableRenderingTests.ReadPaintedSourceLabel(chain, "+2");
            var points = PortableRenderingTests.ReadPaintedSourceLabel(chain, "points");
            var total = PortableRenderingTests.ReadPaintedSourceLabel(chain, "total");
            PortableRenderingTests.ReadPaintedSourceLabel(chain, "omega");
            double secondColumnX = 72 + width + NoBreakColumnGap;
            bool inSecondColumn = token[0].Origin.X >= secondColumnX - .002;
            TestAssert.True(alpha[^1].Origin.X < secondColumnX &&
                (inSecondColumn || alpha[0].Origin.Y > token[0].Origin.Y) &&
                points[0].Origin.X > token[^1].Origin.X && total[0].Origin.X > points[^1].Origin.X &&
                Math.Abs(token[0].Origin.Y - points[0].Origin.Y) < .002 &&
                Math.Abs(token[0].Origin.Y - total[0].Origin.Y) < .002,
                $"The phrase must paint together on the following line at {width}pt. Origins: {token[0].Origin}, {points[0].Origin}, {total[0].Origin}.");
            TestAssert.True(width != 310 || inSecondColumn, "The two-line witness must move to the next column.");
            var link = chain.Annotations.Single();
            TestAssert.Equal(NoBreakLinkUri, link.Uri);
            TestAssert.True(token.All(glyph => glyph.Ink.X >= link.X - .002 &&
                glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .002),
                "The destination link must cover its painted token.");
        }

        prefix = NoBreakRun("Alpha beta gamma ");
        string firstSpace = NoBreakRun("&#xA0;", size: 3000);
        string secondSpace = NoBreakRun("&#x202F;");
        double wrappedSingle = SpaceAdvance(297, firstSpace, wraps: true);
        double wrappedPair = SpaceAdvance(297, firstSpace + secondSpace, wraps: true);
        double unwrappedSingle = SpaceAdvance(450, firstSpace, wraps: false);
        double unwrappedPair = SpaceAdvance(450, firstSpace + secondSpace, wraps: false);
        TestAssert.True(unwrappedPair > unwrappedSingle + 2d,
            "Adding the narrow space increases the independently measured advance.");
        TestAssert.True(Math.Abs(wrappedSingle - unwrappedSingle) < .002 &&
            Math.Abs(wrappedPair - unwrappedPair) < .002,
            "Column moves preserve both advances in their authored run styles.");

        double SpaceAdvance(int width, string spaces, bool wraps)
        {
            // The control starts the token at the line origin so both
            // placements have the same preceding kerning context.
            string runs = (wraps ? prefix : string.Empty) + NoBreakRun("+2") + spaces + NoBreakRun("points omega");
            var page = RenderNoBreakTextBox(runs,
                2, width, "clip", fonts);
            var left = PortableRenderingTests.ReadPaintedSourceLabel(page, "+2");
            var right = PortableRenderingTests.ReadPaintedSourceLabel(page, "points");
            double secondColumnX = 72 + width + NoBreakColumnGap;
            TestAssert.True((left[0].Origin.X >= secondColumnX - .002) == wraps &&
                (right[0].Origin.X >= secondColumnX - .002) == wraps &&
                Math.Abs(left[0].Origin.Y - right[0].Origin.Y) < .002,
                $"Both words stay on the expected line at {width}pt.");
            return right[0].Origin.X - left[0].Origin.X;
        }
    }

    private const int NoBreakColumnGap = 20;
    private const string NoBreakLinkUri = "https://example.org/points";

    private static string NoBreakRun(string text, string properties = "", int size = 2600) =>
        $"<a:r><a:rPr sz=\"{size}\"><a:latin typeface=\"DejaVu Sans\"/>{properties}</a:rPr><a:t>{text}</a:t></a:r>";

    private static PdfPage RenderNoBreakTextBox(string runs, int columns, int columnWidth, string overflow, IFontResolver fonts)
    {
        int width = columns * columnWidth + (columns - 1) * NoBreakColumnGap;
        var entries = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="{{width * 12700}}" cy="482600"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody><a:bodyPr numCol="{{columns}}" spcCol="{{NoBreakColumnGap * 12700}}" horzOverflow="{{overflow}}" vertOverflow="overflow"
                        lIns="0" rIns="0" tIns="0" bIns="0"><a:noAutofit/></a:bodyPr><a:lstStyle/><a:p>{{runs}}</a:p></p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """,
            ["ppt/slides/_rels/slide1.xml.rels"] = $$"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="points" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{{NoBreakLinkUri}}" TargetMode="External"/>
                </Relationships>
                """,
        };
        using var input = TestFixtures.CreateZipPackage(entries);
        using var package = OoxPackage.Open(input, default);
        return new PptxRenderer(fonts).RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
            .ToBlockingEnumerable().Single();
    }

    public static void PptxSyntheticTextBoxTreatsNoBreakSpaceAsHiddenRegularSpaceAdvance()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2600"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha&#xA0;beta</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot line = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single();

        PptxTextSpanLayoutSnapshot alpha = line.Spans.Single(span => span.Text == "Alpha");
        PptxTextSpanLayoutSnapshot beta = line.Spans.Single(span => span.Text == "beta");
        double hiddenAdvance = beta.X - (alpha.X + alpha.Width);

        TestAssert.True(line.Spans.All(span => !span.Text.Contains('\u00A0', StringComparison.Ordinal)), "Expected no-break space to stay out of emitted text spans.");
        TestAssert.True(hiddenAdvance > 5d, "Expected no-break space to advance like a regular hidden space, not a narrow spacer.");
    }

    public static void PptxSyntheticTextBoxNoBreakSpaceKeepsBoundaryKerning()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
            TestAssert.Skip("The independent Office no-break-space advances require installed Arial.");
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
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400" kern="1200"><a:latin typeface="Arial"/></a:rPr><a:t>A&#xA0;B</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot line = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .Single();

        PptxTextSpanLayoutSnapshot first = line.Spans.Single(span => span.Text == "A");
        PptxTextSpanLayoutSnapshot second = line.Spans.Single(span => span.Text == "B");
        double totalAdvance = second.X - first.X;

        TestAssert.True(totalAdvance > 21d, $"Expected no-break space to keep a visible regular-space class advance, got {totalAdvance}.");
        TestAssert.True(totalAdvance < 22d, $"Expected no-break space to preserve Office's kerning from the preceding glyph, got {totalAdvance}.");
        TestAssert.True(second.GlyphSpan.LeadingAdjustment < -0.1d, "Expected the visible glyph span after hidden no-break space to own its leading boundary kerning.");
    }

    public static void PptxSyntheticTextBoxOffsetsLargeTextByFontSize()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="7315200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="6600"/><a:t>Large heading</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        PptxTests.AssertContainsTextMatrixAtX(pdf, 79.2d);
    }

    public static void PptxSyntheticTextBoxRendersBulletCharacters()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr><a:buChar char="&#x2022;"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Bullet item</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("2022", pdf);
    }

    public static void PptxTextBoxListDefaultsPreservePaintedBulletsAndWrap()
    {
        var fonts = new PortableRenderingTests.PinnedResolver();
        PdfPage direct = Render(string.Empty, BulletProperties("pPr"), fonts);
        PdfPage defaults = Render(BulletProperties("defPPr"), string.Empty, fonts);
        PdfPage levelOverride = Render("<a:defPPr><a:buNone/></a:defPPr>" + BulletProperties("lvl1pPr"), string.Empty, fonts);

        TestAssert.Equal(direct.Content, defaults.Content);
        TestAssert.Equal(direct.Content, levelOverride.Content);
        var ink = PortableRenderingTests.ReadPaintedSourceLabels(defaults, ["• Short item", "• Long bullet item", "text start"]);
        TestAssert.Equal(10, ink[0].Count);
        TestAssert.Equal(15, ink[1].Count);
        TestAssert.True(ink[1][0].Origin.Y > ink[2][0].Origin.Y, "The second bullet retains its continuation line.");

        static string BulletProperties(string element) => $"""
            <a:{element} marL="457200" indent="-228600"><a:buFont typeface="DejaVu Sans"/><a:buChar char="&#x2022;"/></a:{element}>
            """;

        static PdfPage Render(string listStyle, string paragraphProperties, IFontResolver fonts)
        {
            using var input = TestFixtures.CreateZipPackage(PptxTests.BasicSlidePackageEntries($$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="2743200"/></a:xfrm>
                      <a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln>
                    </p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/>
                      <a:lstStyle>{{listStyle}}</a:lstStyle>
                      <a:p>{{paragraphProperties}}<a:r><a:rPr sz="1800"><a:latin typeface="DejaVu Sans"/></a:rPr><a:t>Short item</a:t></a:r></a:p>
                      <a:p>{{paragraphProperties}}<a:r><a:rPr sz="1800"><a:latin typeface="DejaVu Sans"/></a:rPr><a:t>Long bullet item should wrap with the continuation aligned under the text start</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """));
            return PptxTests.RenderSingleSlidePage(input, fonts);
        }
    }

    public static void PptxSyntheticTextBoxInheritsListStyleBulletCharacters()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/>
                      <a:lstStyle><a:lvl1pPr><a:buChar char="&#x2022;"/></a:lvl1pPr></a:lstStyle>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>Inherited item</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextParagraphModelSnapshot paragraph = PptxRenderer.InspectTextFrameModels(document, package, 0)
            .Single()
            .Paragraphs
            .Single();
        TestAssert.Equal("Character", paragraph.BulletKind);
        TestAssert.Equal("\u2022", paragraph.BulletCharacter);
        TestAssert.Equal("\u2022", paragraph.BulletResolvedCharacter);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        IReadOnlyList<string> spanTexts = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .SelectMany(line => line.Spans)
            .Select(span => span.Text)
            .ToArray();

        TestAssert.Contains("\u2022", string.Concat(spanTexts));
    }

    public static void PptxSyntheticTextBoxInheritsListStyleBulletThroughDirectParagraphIndent()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/>
                      <a:lstStyle><a:lvl1pPr marL="457200" indent="-228600"><a:buChar char="&#x2022;"/></a:lvl1pPr></a:lstStyle>
                      <a:p><a:pPr marL="914400" indent="-228600"/><a:r><a:rPr sz="1800"/><a:t>Indented inherited item</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextParagraphModelSnapshot paragraph = PptxRenderer.InspectTextFrameModels(document, package, 0)
            .Single()
            .Paragraphs
            .Single();
        TestAssert.Equal("Character", paragraph.BulletKind);
        TestAssert.Equal("\u2022", paragraph.BulletResolvedCharacter);
        TestAssert.Equal(72d, paragraph.MarginLeft);
        TestAssert.Equal(-18d, paragraph.HangingIndent);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        IReadOnlyList<string> spanTexts = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(layoutParagraph => layoutParagraph.Lines)
            .SelectMany(line => line.Spans)
            .Select(span => span.Text)
            .ToArray();

        TestAssert.Contains("\u2022", string.Concat(spanTexts));
    }

    public static void PptxSyntheticTextBoxDirectBulletOverridesInheritedNone()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/>
                      <a:lstStyle><a:lvl1pPr><a:buNone/></a:lvl1pPr></a:lstStyle>
                      <a:p><a:pPr marL="571500" indent="-571500"><a:buFont typeface="Arial"/><a:buChar char="&#x2022;"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Direct bullet item</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextParagraphModelSnapshot paragraph = PptxRenderer.InspectTextFrameModels(document, package, 0)
            .Single()
            .Paragraphs
            .Single();
        TestAssert.Equal("Character", paragraph.BulletKind);
        TestAssert.Equal("\u2022", paragraph.BulletResolvedCharacter);
        TestAssert.Equal("Arial", paragraph.BulletFontTypeface);
        TestAssert.Equal(45d, paragraph.MarginLeft);
        TestAssert.Equal(-45d, paragraph.HangingIndent);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        IReadOnlyList<string> spanTexts = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .SelectMany(line => line.Spans)
            .Select(span => span.Text)
            .ToArray();

        TestAssert.Contains("\u2022", string.Concat(spanTexts));
    }

    public static void PptxSyntheticDefaultAutofitBulletUsesOfficeWrapTolerance()
    {
        const double emusPerPoint = 12700d;
        const double overflowBeyondTextBox = 2.4d;
        const double coordinateTolerance = 0.01d;
        const double bulletWrapToleranceAt24Pt = 4.8d;

        string WritePackage(long widthEmu) => TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="{{widthEmu}}" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/>
                      <a:lstStyle/>
                      <a:p>
                        <a:pPr marL="571500" indent="-571500"><a:buFont typeface="Arial"/><a:buChar char="&#x2022;"/></a:pPr>
                        <a:r><a:rPr sz="2400"><a:latin typeface="Cambria Math"/></a:rPr><a:t>Public bullet text keeps the final marker</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        string wideInput = WritePackage(12000000);
        using FileStream wideStream = File.OpenRead(wideInput);
        OoxPackage widePackage = OoxPackage.Open(wideStream, CancellationToken.None);
        PptxDocument wideDocument = new PptxReader().Read(widePackage, CancellationToken.None);
        PptxTextFrameModelSnapshot wideFrame = PptxRenderer.InspectTextFrameModels(wideDocument, widePackage, 0).Single();
        PptxTextLineLayoutSnapshot wideLine = PptxRenderer.InspectTextLayout(wideDocument, widePackage, 0)
            .Frames
            .Single()
            .Paragraphs
            .Single()
            .Lines
            .Single();

        double targetTextWidth = wideLine.NaturalEndX - wideFrame.TextX - overflowBeyondTextBox;
        long narrowWidthEmu = (long)Math.Round((targetTextWidth + wideFrame.InsetLeft + wideFrame.InsetRight) * emusPerPoint);
        string narrowInput = WritePackage(narrowWidthEmu);
        using FileStream narrowStream = File.OpenRead(narrowInput);
        OoxPackage narrowPackage = OoxPackage.Open(narrowStream, CancellationToken.None);
        PptxDocument narrowDocument = new PptxReader().Read(narrowPackage, CancellationToken.None);
        PptxTextFrameModelSnapshot narrowFrame = PptxRenderer.InspectTextFrameModels(narrowDocument, narrowPackage, 0).Single();
        PptxTextLineLayoutSnapshot[] narrowLines = PptxRenderer.InspectTextLayout(narrowDocument, narrowPackage, 0)
            .Frames
            .Single()
            .Paragraphs
            .Single()
            .Lines
            .ToArray();

        TestAssert.Equal(1, narrowLines.Length);
        string renderedText = string.Concat(narrowLines[0].Spans.Select(span => span.Text));
        TestAssert.Contains("final marker", renderedText);
        double actualOverflow = narrowLines[0].NaturalEndX - (narrowFrame.TextX + narrowFrame.TextWidth);
        TestAssert.True(
            actualOverflow > coordinateTolerance && actualOverflow < bulletWrapToleranceAt24Pt,
            $"Expected bullet wrap to accept a small Office-style overrun. Overflow: {actualOverflow.ToString("0.###", CultureInfo.InvariantCulture)}.");
    }

    public static void PptxSyntheticTextBoxMapsSymbolFontBulletCharacters()
    {
        string wingdings = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "wingding.ttf");
        if (!File.Exists(wingdings))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(wingdings))");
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:pPr>
                          <a:buFont typeface="Wingdings" charset="2"/>
                          <a:buChar char="&#xA7;"/>
                        </a:pPr>
                        <a:r><a:rPr sz="1800"/><a:t>Symbol item</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextParagraphModelSnapshot paragraph = PptxRenderer.InspectTextFrameModels(document, package, 0)
            .Single()
            .Paragraphs
            .Single();
        TestAssert.Equal("Character", paragraph.BulletKind);
        TestAssert.Equal("\u00A7", paragraph.BulletCharacter);
        TestAssert.Equal("\uF0A7", paragraph.BulletResolvedCharacter);
        TestAssert.Equal("Wingdings", paragraph.BulletFontTypeface);
        TestAssert.Equal("2", paragraph.BulletFontCharset);
        TestAssert.Equal("Wingdings", paragraph.BulletResolvedFontTypeface);
        TestAssert.Equal("Direct", paragraph.BulletFontTypefaceSource);

        PptxTextLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0);
        PptxTextSpanLayoutSnapshot bullet = layout.Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .SelectMany(line => line.Spans)
            .Single(span => span.Text == "\uF0A7");

        TestAssert.Equal("\uF0A7", bullet.Text);
        TestAssert.Equal("Wingdings", bullet.GlyphSpan.Typeface);
    }

    public static void PptxSyntheticTextBoxRendersAutoNumberedBullets()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr><a:buAutoNum type="arabicPeriod" startAt="1"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>First item</a:t></a:r></a:p>
                      <a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Second item</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            IReadOnlyList<PptxTextParagraphModelSnapshot> paragraphs = PptxRenderer.InspectTextFrameModels(document, package, 0)
                .Single()
                .Paragraphs;

            TestAssert.Equal("AutoNumber", paragraphs[0].BulletKind);
            TestAssert.Equal("arabicPeriod", paragraphs[0].BulletAutoNumberType);
            TestAssert.Equal("1", paragraphs[0].BulletAutoNumberStartAtValue);
            TestAssert.Equal("AutoNumber", paragraphs[1].BulletKind);
            TestAssert.Equal("arabicPeriod", paragraphs[1].BulletAutoNumberType);
            TestAssert.Equal(null, paragraphs[1].BulletAutoNumberStartAtValue);
        }

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0031", pdf);
        TestAssert.Contains("0032", pdf);
    }

    public static void PptxSyntheticTextBoxRestartsAutoNumberingAfterPlainParagraph()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="2743200"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Alpha</a:t></a:r></a:p>
                      <a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Beta</a:t></a:r></a:p>
                      <a:p><a:pPr/><a:r><a:rPr sz="1800"/><a:t>Plain separator</a:t></a:r></a:p>
                      <a:p><a:pPr><a:buAutoNum type="arabicPeriod"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Gamma</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            PptxTextFrameLayoutSnapshot layout = PptxRenderer.InspectTextLayout(document, package, 0).Frames.Single();
            string[] bulletTexts = layout.Paragraphs
                .SelectMany(paragraph => paragraph.Lines)
                .SelectMany(line => line.Spans)
                .Select(span => span.Text)
                .Where(text => text is "1." or "2.")
                .ToArray();

            TestAssert.Equal("1.|2.|1.", string.Join("|", bulletTexts));
        }

        OoxPdfConverter.Convert(input, output);
    }

    public static void PptxSyntheticTextBoxRendersRomanAutoNumberedBullets()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr><a:buAutoNum type="romanLcPeriod" startAt="4"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>One</a:t></a:r></a:p>
                      <a:p><a:pPr><a:buAutoNum type="romanLcPeriod"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Two</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0076", pdf);
        TestAssert.Contains("002E", pdf);
    }

    public static void PptxSyntheticTextBoxHonorsBulletHangingIndent()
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
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr marL="914400" indent="-914400"><a:buChar char="&#x2022;"/></a:pPr><a:r><a:rPr sz="1800"/><a:t>Indented item</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        PptxTests.AssertContainsTextMatrixAtX(pdf, 79.2d);
        PptxTests.AssertContainsTextMatrixAtX(pdf, 151.2d);
    }

    public static void PptxSyntheticTextBoxHonorsBulletColorAndSize()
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
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr><a:buClr><a:srgbClr val="FF0000"/></a:buClr><a:buSzPts val="3000"/><a:buChar char="&#x2022;"/></a:pPr><a:r><a:rPr sz="2400"><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Styled bullet</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            PptxTextParagraphModelSnapshot paragraph = PptxRenderer.InspectTextFrameModels(document, package, 0)
                .Single()
                .Paragraphs
                .Single();

            TestAssert.Equal("FF0000", paragraph.BulletColor);
            TestAssert.Equal("Points", paragraph.BulletSizeKind);
            TestAssert.Equal("3000", paragraph.BulletSizeValue);
        }

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/F1 30 Tf", pdf);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("/F1 24 Tf", pdf);
        TestAssert.Contains("0 g", pdf);
    }

    public static void PptxSyntheticTextBoxUsesPerRunFontResources()
    {
        string fonts = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        if (!File.Exists(Path.Combine(fonts, "arial.ttf")) ||
            !File.Exists(Path.Combine(fonts, "times.ttf")))
        {
            TestAssert.Skip("Environmental precondition not met: missing Arial or Times.");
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Arial</a:t></a:r>
                        <a:r><a:rPr sz="1800"><a:latin typeface="Times New Roman"/></a:rPr><a:t>Times</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/F1 18 Tf", pdf);
        TestAssert.Contains("/F2 18 Tf", pdf);
    }

    public static void PptxSyntheticTextBoxUsesEaFontWhenLatinMissing()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:ea typeface="Courier New"/></a:rPr><a:t>East Asian fallback</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextSpanLayoutSnapshot span = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames.SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .SelectMany(line => line.Spans)
            .Single(candidate => candidate.Text.StartsWith("East", StringComparison.Ordinal));

        TestAssert.Equal("Courier New", span.GlyphSpan.Typeface ?? string.Empty);
    }

    public static void PptxSyntheticTextBoxSplitsMissingGlyphsToFallbackFont()
    {
        string fonts = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        if (!File.Exists(Path.Combine(fonts, "arial.ttf")) ||
            !File.Exists(Path.Combine(fonts, "simsun.ttc")))
        {
            TestAssert.Skip("Environmental precondition not met: missing Arial or SimSun.");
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>A&#x4E2D;B</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        IReadOnlyList<PptxTextGlyphRunSnapshot> glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0);

        string expected = "A" + char.ConvertFromUtf32(0x4E2D) + "B";
        TestAssert.Equal(expected, string.Concat(glyphRuns.Select(run => run.Text)));
        TestAssert.True(
            glyphRuns.SelectMany(run => run.Glyphs).Select(glyph => glyph.ResourceName).Distinct(StringComparer.OrdinalIgnoreCase).Count() >= 2,
            "Expected a missing Arial glyph to emit through a separate fallback PDF font resource.");
        PptxTextGlyphRunAtomSnapshot fallbackGlyph = glyphRuns.SelectMany(run => run.Glyphs).Single(glyph => glyph.CodePoint == 0x4E2D);
        TestAssert.True(!string.Equals("Arial", fallbackGlyph.Typeface, StringComparison.OrdinalIgnoreCase), "Expected the CJK glyph to carry its fallback typeface.");
        TestAssert.Equal("Fallback", fallbackGlyph.TypefaceResolutionSource);
        TestAssert.True(
            glyphRuns.SelectMany(run => run.Glyphs).Where(glyph => glyph.CodePoint != 0x4E2D).All(glyph => glyph.TypefaceResolutionSource == "Primary"),
            "Expected glyph inspection to distinguish requested-font glyphs from fallback-font glyphs.");

        PptxTextGlyphLayoutSnapshot fallbackLayoutGlyph = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames.SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .SelectMany(line => line.Spans)
            .SelectMany(span => span.GlyphSpan.Glyphs)
            .Single(glyph => glyph.CodePoint == 0x4E2D);
        TestAssert.Equal("Fallback", fallbackLayoutGlyph.TypefaceResolutionSource);
    }

    public static void PptxSyntheticTextBoxUsesDistinctFontResourcesForStyles()
    {
        string fonts = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts");
        if (!File.Exists(Path.Combine(fonts, "arial.ttf")) ||
            !File.Exists(Path.Combine(fonts, "arialbd.ttf")))
        {
            TestAssert.Skip("Environmental precondition not met: missing Arial or Arial Bold.");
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Regular</a:t></a:r>
                        <a:r><a:rPr sz="2400" b="1"><a:latin typeface="Arial"/></a:rPr><a:t>Bold</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(pdf.Split("/FontFile2", StringSplitOptions.None).Length - 1 >= 2, "Regular and bold Arial should embed distinct font files.");
    }

    public static void PptxSyntheticTextBoxUsesOfficeSyntheticBoldStroke()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400" b="1"><a:latin typeface="Cambria Math"/></a:rPr><a:t>Synthetic bold</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0.686 w", pdf);
        TestAssert.Contains("2 Tr", pdf);
        TestAssert.True(Regex.Matches(pdf, @"1 0 0 1 [0-9.]+ [0-9.]+ Tm").Count == 1, "Synthetic bold should use fill-and-stroke text rather than duplicate offset glyph draws.");
    }

    public static void PptxSyntheticBoldCambriaCenteredTextUsesOfficeTightenedAdvance()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        string input = TestFixtures.PublicCasePath("pptx-ladder-04-centered-bold-cambria-width.pptx");
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0).ToArray();
        PptxTextGlyphRunSnapshot bold = glyphRuns.Single(run => run.FrameIndex == 0);
        PptxTextGlyphRunSnapshot regular = glyphRuns.Single(run => run.FrameIndex == 1);

        TestAssert.True(
            bold.X > regular.X + 1.5d,
            $"Expected synthetic bold centered text to use Office's tighter synthetic-bold advance. Bold X={bold.X:0.###}, regular X={regular.X:0.###}.");
        TestAssert.True(
            bold.Width < regular.Width - 3d,
            $"Expected synthetic bold layout width to be narrower than regular Cambria Math for Office-like centered placement. Bold width={bold.Width:0.###}, regular width={regular.Width:0.###}.");
    }

    public static void PptxHighlightedSyntheticBoldItalicMathParagraphUsesOfficeCharacterSpacing()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        string highlighted = PptxTests.RenderSyntheticMathSpacingProbe(highlightMiddleRun: true);
        string unhighlighted = PptxTests.RenderSyntheticMathSpacingProbe(highlightMiddleRun: false);

        TestAssert.Contains("0.309 Tc", highlighted);
        TestAssert.DoesNotContain("0.309 Tc", unhighlighted);
    }

    public static void PptxSyntheticTextBoxUsesKerningWhenAvailable()
    {
        string times = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "times.ttf");
        if (!File.Exists(times))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(times))");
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
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="4000"><a:latin typeface="Times New Roman"/></a:rPr><a:t>To</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains(" TJ", pdf);
    }

    public static void PptxHighlightedHeadlineTextWrapsBeforeFinalWord()
    {
        var resolver = new WindowsFontResolver();
        FontFaceResolution face = resolver.Resolve(new FontRequest("Cambria Math"));
        if (face.IsFallback || !string.Equals(face.ResolvedFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase))
        {
            TestAssert.Skip("The original exact Office headline wrap requires Cambria Math; portable highlight content and geometry are checked separately.");
        }
        var inspectionFonts = new PresentationFontResolver(resolver);
        string input = TestFixtures.PublicCasePath("pptx-ladder-04-highlighted-headline-runs.pptx");
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: inspectionFonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();
        string[] texts = lines.Select(line => string.Concat(line.Spans.Select(span => span.Text))).ToArray();

        TestAssert.True(
            texts.Length == 2,
            $"Expected Office-compatible two-line wrap before the final word. Lines: {string.Join(" | ", texts)}. Widths: {string.Join(" | ", lines.Select(line => (line.EndX - line.StartX).ToString("0.###", CultureInfo.InvariantCulture)))}.");
        TestAssert.Equal("Public headline uses highlighted terms and normal ", texts[0]);
        TestAssert.Equal("text", texts[1]);

        IReadOnlyList<PptxTextGlyphRunSnapshot> glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts);
        string[] glyphRunTexts = glyphRuns.Select(run => run.Text).ToArray();
        TestAssert.Equal(7, glyphRunTexts.Length);
        TestAssert.Equal("Public headline uses ", glyphRunTexts[0]);
        TestAssert.Equal("highlighted", glyphRunTexts[1]);
        TestAssert.Equal(" ", glyphRunTexts[2]);
        TestAssert.Equal("terms and ", glyphRunTexts[3]);
        TestAssert.Equal("normal", glyphRunTexts[4]);
        TestAssert.Equal(" ", glyphRunTexts[5]);
        TestAssert.Equal("text", glyphRunTexts[6]);
        int[] glyphRunLineIndexes = glyphRuns.Select(run => run.LineIndex).ToArray();
        TestAssert.True(
            glyphRunLineIndexes.SequenceEqual(new[] { 0, 0, 0, 0, 0, 0, 1 }),
            "Expected glyph-run line indexes to follow the two wrapped layout lines. Actual: " + string.Join(",", glyphRunLineIndexes));
        TestAssert.True(
            glyphRuns.All(run => run.SpanIndex >= 0 && run.SpanIndex < lines[run.LineIndex].Spans.Count),
            "Expected glyph-run inspection to preserve each source span ordinal inside its wrapped line.");
        TestAssert.True(
            glyphRuns.All(run => run.LineSpanCount == lines[run.LineIndex].Spans.Count),
            "Expected glyph-run inspection to expose the source span count for each wrapped line before PDF text emission.");
        TestAssert.True(
            glyphRuns.Take(6).All(run => Math.Abs(run.LineTopY - glyphRuns[0].LineTopY) < 0.01d),
            "Expected all first-line glyph runs to preserve the same line top.");
        TestAssert.True(
            Math.Abs(glyphRuns[6].LineTopY - glyphRuns[0].LineTopY) > 0.01d,
            "Expected the wrapped glyph run to preserve a distinct second-line top.");

        PptxTextGlyphRunSnapshot highlighted = glyphRuns.Single(run => run.Text == "highlighted");
        TestAssert.True(
            highlighted.HighlightColor is { } highlight && highlight.Equals(new RgbColor(255, 255, 0)),
            "Expected glyph-run inspection to expose the source highlight color.");
        TestAssert.True(
            highlighted.HighlightX is not null && highlighted.HighlightY is not null,
            "Expected highlighted glyph runs to expose rectangle origin.");
        TestAssert.True(
            highlighted.HighlightWidth is not null && highlighted.HighlightHeight is not null,
            "Expected highlighted glyph runs to expose rectangle size.");
        double actualHighlightWidth = highlighted.HighlightWidth.GetValueOrDefault();
        double actualHighlightHeight = highlighted.HighlightHeight.GetValueOrDefault();
        TestAssert.True(Math.Abs(actualHighlightWidth - highlighted.Width) < 0.01d, "Expected highlight geometry to be owned by the positioned glyph span width.");
        TestAssert.True(actualHighlightHeight > highlighted.LayoutFontSize * 0.5d, "Expected highlight geometry to use a line-height-sized rectangle.");
    }

    public static void PptxPortableHeadlineHighlightKeepsContentAndSpanGeometry()
    {
        foreach (IFontResolver resolver in new IFontResolver[] { new PortableRenderingTests.PinnedResolver(), new TestFaceFontResolver() })
        {
            var inspectionFonts = new PresentationFontResolver(resolver);
            string input = TestFixtures.PublicCasePath("pptx-ladder-04-highlighted-headline-runs.pptx");
            using var stream = File.OpenRead(input);
            using var package = OoxPackage.Open(stream, default);
            var document = new PptxReader().Read(package, default);
            var lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: inspectionFonts)
                .Frames.SelectMany(f => f.Paragraphs).SelectMany(p => p.Lines).ToArray();
            var glyphs = PptxRenderer.InspectTextGlyphRuns(document, package, 0, inspectionFonts: inspectionFonts).ToArray();
            TestAssert.True(lines.Length > 0 && glyphs.Length > 0, "Inspect visible content with each explicit font source.");
            TestAssert.Equal("Publicheadlineuseshighlightedtermsandnormaltext", string.Concat(glyphs.Select(g => g.Text)).Replace(" ", ""));
            TestAssert.True(glyphs.All(g => g.LineIndex >= 0 && g.LineIndex < lines.Length &&
                g.SpanIndex >= 0 && g.SpanIndex < lines[g.LineIndex].Spans.Count && g.LineSpanCount == lines[g.LineIndex].Spans.Count), "Glyph inspection retains layout line/span ownership.");
            var highlighted = glyphs.Single(g => g.Text == "highlighted");
            TestAssert.Equal("noAutofit", highlighted.FrameAutofitMode);
            TestAssert.True(highlighted.HighlightColor is { } color && color.Equals(new RgbColor(255, 255, 0)), "Retain the authored yellow highlight.");
            TestAssert.True(highlighted.HighlightX is { } x && double.IsFinite(x) && highlighted.HighlightY is { } y && double.IsFinite(y), "Highlight rectangle origins remain finite.");
            TestAssert.True(highlighted.HighlightWidth is { } width && Math.Abs(width - highlighted.Width) < 0.01d, "The positioned span owns highlight width.");
            TestAssert.True(highlighted.HighlightHeight is { } height && height > highlighted.LayoutFontSize * 0.5d, "Highlight height follows the selected line metrics.");
            TestAssert.True(glyphs.All(g => Math.Abs(g.PdfCharacterSpacing) < 0.001d), "Authored noAutofit highlights keep zero PDF character spacing.");
        }
    }

    public static void PptxSyntheticCenteredLogoBoxWrapsDefaultTypefaceText()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
                </Relationships>
                """,
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/theme/theme1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Aptos">
                  <a:themeElements>
                    <a:clrScheme name="Aptos">
                      <a:dk1><a:srgbClr val="000000"/></a:dk1>
                      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                    </a:clrScheme>
                    <a:fontScheme name="Aptos"><a:majorFont><a:latin typeface="Aptos Display"/></a:majorFont><a:minorFont><a:latin typeface="Aptos"/></a:minorFont></a:fontScheme>
                  </a:themeElements>
                </a:theme>
                """,
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr>
                      <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3350712" cy="1847589"/></a:xfrm>
                      <a:prstGeom prst="rect"/>
                      <a:noFill/>
                      <a:ln><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln>
                    </p:spPr>
                    <p:style><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></p:style>
                    <p:txBody>
                      <a:bodyPr rtlCol="0" anchor="ctr"/><a:lstStyle/>
                      <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="4000"/><a:t>Customer Logo</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        // Pin advances so wrapping/anchoring assertions are independent of installed fonts.
        var fonts = new PresentationFontResolver(new TestFaceFontResolver());

        PptxTextLineLayoutSnapshot[] lines = PptxRenderer.InspectTextLayout(document, package, 0, inspectionFonts: fonts)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .ToArray();
        string[] texts = lines.Select(line => string.Concat(line.Spans.Select(span => span.Text)).Trim()).ToArray();

        TestAssert.Equal(2, texts.Length);
        TestAssert.Equal("Customer", texts[0]);
        TestAssert.Equal("Logo", texts[1]);
    }

    public static void PptxSyntheticTextBoxHonorsKerningThreshold()
    {
        string times = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "times.ttf");
        if (!File.Exists(times))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(times))");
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
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800" kern="3600"><a:latin typeface="Times New Roman"/></a:rPr><a:t>To</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(times)), "To".Select(c => (int)c), CancellationToken.None);
        string expected = "[<" + embedded.EncodeGlyphHex("T") + "><" + embedded.EncodeGlyphHex("o") + ">] TJ";
        TestAssert.Contains(expected, pdf);
    }

    public static void PptxSyntheticTextBoxEmitsCharacterSpacingAsTextState()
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
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="3600" spc="3000"><a:latin typeface="Arial"/></a:rPr><a:t>AB</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains(" TJ", pdf);
        TestAssert.Contains("30 Tc", pdf);

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextGlyphRunSnapshot glyphRun = PptxRenderer.InspectTextGlyphRuns(document, package, 0).Single();
        TestAssert.Equal(30d, glyphRun.LayoutCharacterSpacing);
        TestAssert.Equal(30d, glyphRun.PdfCharacterSpacing);
    }

    public static void PptxSyntheticTextBoxResetsCharacterSpacingTextState()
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
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="3600" spc="3000"><a:latin typeface="Arial"/></a:rPr><a:t>AB</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                    <p:sp>
                      <p:spPr><a:xfrm><a:off x="914400" y="1828800"/><a:ext cx="3657600" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="3600"><a:latin typeface="Arial"/></a:rPr><a:t>CD</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        int explicitSpacing = pdf.IndexOf("30 Tc", StringComparison.Ordinal);
        int resetSpacing = pdf.IndexOf("0 Tc", explicitSpacing + 1, StringComparison.Ordinal);
        TestAssert.True(explicitSpacing >= 0 && resetSpacing > explicitSpacing, "Expected text operations to reset inherited PDF character spacing.");
    }

    public static void PptxSyntheticTextBoxRendersSmallCapsAsScaledUppercaseRuns()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400" cap="small"><a:latin typeface="Arial"/></a:rPr><a:t>Abc DEF</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("24 Tf", pdf);
        TestAssert.Contains("19.2 Tf", pdf);
        TestAssert.True(pdf.AsSpan().Count(" TJ") >= 3, "Expected small-caps text to split into full-size and scaled positioned text runs.");
    }

    public static void PptxSyntheticTextBoxRendersBaselineShiftWithOfficeScale()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Base</a:t></a:r><a:r><a:rPr sz="2400" baseline="30000"><a:latin typeface="Arial"/></a:rPr><a:t>2</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("24 Tf", pdf);
        TestAssert.Contains("15.96 Tf", pdf);
    }

    public static void PptxSyntheticTextBoxKeepsFontSizeForSmallBaselineShift()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400"><a:latin typeface="Arial"/></a:rPr><a:t>Base</a:t></a:r><a:r><a:rPr sz="2400" baseline="10000"><a:latin typeface="Arial"/></a:rPr><a:t>nudge</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextSpanLayoutSnapshot[] spans = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames
            .SelectMany(frame => frame.Paragraphs)
            .SelectMany(paragraph => paragraph.Lines)
            .SelectMany(line => line.Spans)
            .ToArray();

        TestAssert.True(Math.Abs(spans[0].FontSize - 24d) < 0.001d, $"Expected base span to remain 24pt, got {spans[0].FontSize.ToString("0.###", CultureInfo.InvariantCulture)}.");
        TestAssert.True(Math.Abs(spans[1].FontSize - 24d) < 0.001d, $"Expected small baseline-shift span to remain 24pt, got {spans[1].FontSize.ToString("0.###", CultureInfo.InvariantCulture)}.");
    }

    public static void PptxSyntheticTextBoxCentersMixedRunsTogether()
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
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Left </a:t></a:r><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Right</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        PptxTests.AssertContainsTextMatrixAtX(pdf, 177.478d);
    }

    public static void PptxSyntheticTextBoxCenteredWrappedLineAlignsIgnoringTrailingSpace()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1524000" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" wrap="square"/><a:lstStyle/>
                      <a:p><a:pPr algn="ctr"/><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha beta gamma</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextLineLayoutSnapshot firstLine = PptxRenderer.InspectTextLayout(document, package, 0)
            .Frames.Single()
            .Paragraphs.Single()
            .Lines.First();

        PptxTextAtomLayoutSnapshot trailingSpace = firstLine.Spans
            .SelectMany(span => span.Atoms)
            .Last(atom => atom.Kind == "Space");
        double visibleEndX = firstLine.Spans
            .SelectMany(span => span.Atoms)
            .Where(atom => atom.Draw && atom.Kind != "Space")
            .Max(atom => atom.X + atom.Width);
        double textX = 72d;
        double textWidth = 120d;

        TestAssert.True(firstLine.EndX > visibleEndX + trailingSpace.Width - 0.01d, "Expected the first wrapped line to preserve the emitted line-end space.");
        TestAssert.True(
            Math.Abs((firstLine.StartX - textX) - (textX + textWidth - visibleEndX)) < 0.01d,
            "Expected centered wrapped-line alignment to ignore the trailing space while preserving it for text emission.");
    }

    public static void PptxSyntheticTextBoxWrapsAcrossMixedRuns()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha beta </a:t></a:r><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>gamma</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        PptxTests.AssertContainsTextMatrixAtX(pdf, 79.2d);
        TestAssert.True(Regex.Matches(pdf, @"1 0 0 1 79\.2 [0-9.]+ Tm").Count >= 2, "Expected wrapped mixed runs to emit at least two text lines.");
    }

    public static void PptxSyntheticTextBoxUsesListStyleDefaults()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle><a:lvl1pPr><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:defRPr sz="3600" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:defRPr></a:lvl1pPr></a:lstStyle>
                      <a:p><a:r><a:rPr/><a:t>Default</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr/><a:t>Next</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/F1 36 Tf", pdf);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("1 0 0 1 79.2 429.336 Tm", pdf);
        TestAssert.Contains("1 0 0 1 79.2 386.136 Tm", pdf);
    }

    public static void PptxSyntheticTextBoxUsesShapeFontRefColor()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:style><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></p:style>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Styled color</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            PptxTextRunModelSnapshot run = PptxRenderer.InspectTextFrameModels(document, package, 0)
                .SelectMany(frame => frame.Paragraphs)
                .SelectMany(paragraph => paragraph.Runs)
                .Single(textRun => textRun.Text == "Styled color");
            TestAssert.Equal("ShapeFontRef", run.ColorSource);
        }

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 g", pdf);
    }

    public static void PptxSyntheticShapeFontRefColorOverridesDefaultTextStyle()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
                </Relationships>
                """,
            ["ppt/presentation.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:sldSz cx="9144000" cy="6858000"/>
                  <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
                  <p:defaultTextStyle><a:lvl1pPr><a:defRPr><a:solidFill><a:schemeClr val="dk1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:defaultTextStyle>
                </p:presentation>
                """,
            ["ppt/theme/theme1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Theme">
                  <a:themeElements>
                    <a:clrScheme name="Theme">
                      <a:dk1><a:srgbClr val="000000"/></a:dk1>
                      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                    </a:clrScheme>
                    <a:fontScheme name="Theme"><a:majorFont><a:latin typeface="Arial"/></a:majorFont><a:minorFont><a:latin typeface="Arial"/></a:minorFont></a:fontScheme>
                  </a:themeElements>
                </a:theme>
                """,
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="808080"/></a:solidFill></p:spPr>
                    <p:style><a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></p:style>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1400"><a:latin typeface="Arial"/></a:rPr><a:t>Font ref</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            PptxTextRunModelSnapshot run = PptxRenderer.InspectTextFrameModels(document, package, 0)
                .SelectMany(frame => frame.Paragraphs)
                .SelectMany(paragraph => paragraph.Runs)
                .Single(textRun => textRun.Text == "Font ref");
            TestAssert.Equal("ShapeFontRef", run.ColorSource);
        }

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 g", pdf);
    }

    public static void PptxSyntheticExplicitRunColorOverridesShapeFontRefColor()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:style><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></p:style>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Explicit color</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            PptxTextRunModelSnapshot run = PptxRenderer.InspectTextFrameModels(document, package, 0)
                .SelectMany(frame => frame.Paragraphs)
                .SelectMany(paragraph => paragraph.Runs)
                .Single(textRun => textRun.Text == "Explicit color");
            TestAssert.Equal("RunSolidFill", run.ColorSource);
        }

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        int redTextColor = pdf.IndexOf("1 0 0 rg", StringComparison.Ordinal);
        TestAssert.True(redTextColor >= 0, "Expected explicit run color in the PDF text stream.");
        TestAssert.True(pdf.IndexOf("1 g", redTextColor, StringComparison.Ordinal) < 0, "Explicit run color should override shape fontRef color after the page background has been painted.");
    }

    public static void PptxSyntheticTextBoxRendersTextHighlight()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:highlight><a:srgbClr val="800080"/></a:highlight><a:latin typeface="Arial"/></a:rPr><a:t>Marked</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0.502 0 0.502 rg", pdf);
        TestAssert.Contains(" re f*", pdf);
    }

    public static void PptxSyntheticTextBoxRendersStrikethrough()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="2400" strike="sngStrike"><a:solidFill><a:srgbClr val="0000FF"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>Strike</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 0 1 rg", pdf);
        TestAssert.Contains(" re f", pdf);

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextGlyphRunSnapshot glyphRun = PptxRenderer.InspectTextGlyphRuns(document, package, 0).Single(run => run.Text == "Strike");
        TestAssert.True(glyphRun.StrikeWidth is not null && glyphRun.StrikeHeight is not null, "Expected glyph-run inspection to expose strike geometry.");
        TestAssert.True(Math.Abs(glyphRun.StrikeWidth.GetValueOrDefault() - glyphRun.Width) < 0.01d, "Expected strike geometry to be owned by the emitted glyph-run width.");
    }

    public static void PptxDoubleStrikePaintsBothRulesWithoutMovingGlyphs()
    {
        const string label = "Alpha bravo";
        foreach (int size in new[] { 1800, 6600 })
        {
            PdfPage singlePage = Render("sngStrike", size);
            PdfPage doublePage = Render("dblStrike", size);
            PdfPage paragraphDefault = Render("dblStrike", size, useParagraphDefault: true);
            PdfPage plainPage = Render("noStrike", size);
            var single = ReadRules(singlePage).Single();
            var pair = ReadRules(doublePage);
            TestAssert.Equal(2, pair.Length);
            TestAssert.Equal(0, ReadRules(plainPage).Length);
            TestAssert.Equal(doublePage.Content, paragraphDefault.Content);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(singlePage, label);
            TestAssert.True(glyphs.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(doublePage, label)),
                "The second rule preserves every glyph origin and ink box.");
            TestAssert.True(glyphs.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(plainPage, label)),
                "Removing strike rules preserves the glyphs.");

            double thickness = single.Top - single.Bottom;
            TestAssert.True(thickness > 0d, "The single rule has visible thickness.");
            TestAssert.True(pair.All(rule => rule.Left == single.Left && rule.Right == single.Right &&
                Math.Abs(rule.Top - rule.Bottom - thickness) < .003), "Both rules retain the single rule's width and thickness.");
            TestAssert.True(Math.Abs(pair[0].Top - single.Top + thickness) < .003 &&
                Math.Abs(pair[1].Top - single.Top - thickness) < .003,
                "Each strike band is one thickness from the single-strike position.");
        }

        static (double Left, double Right, double Bottom, double Top)[] ReadRules(PdfPage page)
        {
            const string number = @"[-\d.]+";
            string path = $@"(?m)^({number}) ({number}) m\s+{number} {number} l\s+({number}) {number} l\s+{number} ({number}) l\s+{number} {number} l\s+{number} {number} l\s+h\s+f\*";
            return Regex.Matches(page.Content, path)
                .Select(match => (Read(match, 1), Read(match, 3), Read(match, 4), Read(match, 2))).ToArray();

            static double Read(Match match, int group) =>
                double.Parse(match.Groups[group].Value, CultureInfo.InvariantCulture);
        }

        static PdfPage Render(string strike, int size, bool useParagraphDefault = false)
        {
            string paragraph = useParagraphDefault ? $"<a:pPr><a:defRPr strike=\"{strike}\"/></a:pPr>" : "";
            string runStrike = useParagraphDefault ? "" : $" strike=\"{strike}\"";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:sp>
                        <p:spPr><a:xfrm><a:off x="1524000" y="1524000"/><a:ext cx="7620000" cy="3048000"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
                        <p:txBody><a:bodyPr anchor="t" lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                          <a:p>{{paragraph}}<a:r><a:rPr sz="{{size}}"{{runStrike}}><a:latin typeface="Arial"/></a:rPr><a:t>{{label}}</a:t></a:r></a:p>
                        </p:txBody>
                      </p:sp></p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
                .ToBlockingEnumerable().Single();
        }
    }

    public static void PptxWrapChunksTheOverwideWordAfterAnOrdinarySpace()
    {
        PdfPage automatic = Render(122, wrap: "square");
        PdfPage authoredOff = Render(122, wrap: "square", latinLineBreak: "0");
        PdfPage explicitBreak = Render(122, wrap: "square", hardBreak: true);
        PdfPage wide = Render(400, wrap: "square");
        PdfPage noWrap = Render(400, wrap: "none");

        TestAssert.Equal(explicitBreak.Content, automatic.Content);
        TestAssert.Equal(automatic.Content, authoredOff.Content);
        TestAssert.Equal(wide.Content, noWrap.Content);
        var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(automatic).ToArray();
        TestAssert.Equal("abantidisestablishmentarian",
            string.Concat(shows.Select(show => show.Text)).Replace(" ", string.Empty, StringComparison.Ordinal));
        TestAssert.True(shows.Length > 2, "The overwide word should paint in multiple chunks after the first short line.");

        int rightEdgeX = (int)automatic.Width - 122 - 8;
        PdfPage edgeOmittedWarp = Render(122, wrap: "square", x: rightEdgeX);
        PdfPage edgeExplicitBreak = Render(122, wrap: "square", hardBreak: true, x: rightEdgeX);
        PdfPage edgeNoWarp = Render(122, wrap: "square", x: rightEdgeX, textWarp: "textNoShape");
        TestAssert.Equal(edgeExplicitBreak.Content, edgeOmittedWarp.Content);
        TestAssert.Equal(edgeOmittedWarp.Content, edgeNoWarp.Content);
        PortableRenderingTests.ReadPaintedSourceLabel(edgeNoWarp, "abantidisestablishmentarian");

        PdfPage edgeActiveWarp = Render(122, wrap: "square", x: rightEdgeX, textWarp: "textArchUp");
        var unchunked = DocxCommentsTests.ReadEmbeddedGlyphTextShows(edgeActiveWarp)
            .Single(show => show.Text == "antidisestablishmentarian");
        TestAssert.True(unchunked.X + unchunked.Font.MeasureTextPoints(unchunked.Text, unchunked.Size) > edgeActiveWarp.Width,
            "An active warp preset retains the unchunked fallback at the slide edge.");

        static PdfPage Render(int width, string wrap, bool hardBreak = false, string? latinLineBreak = null,
            int x = 10, string? textWarp = null)
        {
            const string Word = "antidisestablishmentarian";
            string runProperties = """<a:rPr lang="en-US" sz="2400" kern="0"><a:latin typeface="Arial"/></a:rPr>""";
            string runs = hardBreak
                ? $"<a:r>{runProperties}<a:t xml:space=\"preserve\">ab </a:t></a:r><a:br/><a:r>{runProperties}<a:t>{Word}</a:t></a:r>"
                : $"<a:r>{runProperties}<a:t>ab {Word}</a:t></a:r>";
            string paragraphFlag = latinLineBreak is null ? "" : $" latinLnBrk=\"{latinLineBreak}\"";
            string warp = textWarp is null ? "" : $"""<a:prstTxWarp prst="{textWarp}"/>""";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:sp>
                        <p:spPr><a:xfrm><a:off x="{{x * 12700}}" y="127000"/><a:ext cx="{{width * 12700}}" cy="609600"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
                        <p:txBody><a:bodyPr anchor="t" wrap="{{wrap}}" lIns="0" rIns="0" tIns="0" bIns="0">{{warp}}<a:noAutofit/></a:bodyPr><a:lstStyle/>
                          <a:p><a:pPr algn="l"{{paragraphFlag}}><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:buNone/></a:pPr>{{runs}}</a:p>
                        </p:txBody>
                      </p:sp></p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
                .ToBlockingEnumerable().Single();
        }
    }

    public static void PptxSyntheticTextBoxHonorsParagraphSpacing()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p>
                        <a:pPr><a:spcBef><a:spcPts val="1200"/></a:spcBef><a:lnSpc><a:spcPct val="100000"/></a:lnSpc></a:pPr>
                        <a:r><a:rPr sz="1800"/><a:t>Spaced</a:t></a:r>
                      </a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 1 79.2 446.868 Tm", pdf);
    }

    public static void PptxSyntheticTextBoxHonorsPercentParagraphSpacing()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle/>
                      <a:p><a:pPr><a:spcAft><a:spcPct val="50000"/></a:spcAft></a:pPr><a:r><a:rPr sz="2400"/><a:t>First</a:t></a:r></a:p>
                      <a:p><a:r><a:rPr sz="2400"/><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(pdf.Contains(" TJ", StringComparison.Ordinal) || pdf.Contains("> Tj", StringComparison.Ordinal), "Expected body text to be drawn as PDF text.");
    }

    public static void PptxSyntheticTextBoxSkipsEmptyParagraphs()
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
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1828800"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    <p:txBody>
                      <a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>First</a:t></a:r></a:p>
                      <a:p><a:endParaRPr lang="en-US"/></a:p>
                      <a:p><a:r><a:rPr sz="1800"/><a:t>Second</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        PptxTests.AssertContainsTextMatrixAtX(pdf, 79.2d);
        TestAssert.True(Regex.Matches(pdf, @"1 0 0 1 79\.2 [0-9.]+ Tm").Count >= 2, "Expected empty paragraphs to preserve later paragraph placement.");
    }
}
