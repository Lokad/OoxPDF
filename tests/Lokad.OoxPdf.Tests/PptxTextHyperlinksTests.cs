using System.Text;
using System.Text.RegularExpressions;
using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxTextHyperlinksTests
{
    public static void PptxFallbackTextKeepsMeasuredAdvances()
    {
        foreach (string text in new[] { "Link", "A😀B" })
        {
            string input = WriteRunLinkPackage(
                $"""<a:p><a:r><a:rPr sz="1800"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>{text}</a:t></a:r></a:p>""",
                """<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/advances" TargetMode="External"/>""");
            (List<PdfPage> pages, _) = RenderSlidePages(input, new MissingTestFontResolver());
            PdfPage page = pages.Single();
            Match[] shows = Regex.Matches(page.Content, @"1 0 0 1 ([-0-9.]+) [-0-9.]+ Tm\s+<([0-9A-F]{2})> Tj").ToArray();
            Rune[] runes = text.EnumerateRunes().ToArray();
            TestAssert.Equal(runes.Length, shows.Length);
            double firstX = double.Parse(shows[0].Groups[1].Value, CultureInfo.InvariantCulture);
            // Primary Helvetica AFM widths: Link, or A/question/B. A surrogate
            // source character owns one emitted question-mark advance.
            int[] advances = text == "Link" ? [556, 222, 556, 500] : [667, 556, 667];
            int units = 0;
            for (int i = 0; i < runes.Length; i++)
            {
                double x = double.Parse(shows[i].Groups[1].Value, CultureInfo.InvariantCulture);
                TestAssert.True(Math.Abs(x - firstX - units * 18d / 1000d) < 0.001d,
                    "Fallback glyphs must retain their measured advances instead of overlapping.");
                units += advances[i];
            }
            TestAssert.True(Math.Abs(page.Annotations.Single().Width - units * 18d / 1000d) < 0.001d,
                "The link must cover the same fallback advance as the painted text.");
        }
    }

    public static void PptxFallbackRunHyperlinksFollowClippedText()
    {
        string paragraph = """<a:p><a:r><a:rPr sz="1800"><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>X</a:t></a:r></a:p>""";
        string input = WriteRunLinkPackage(string.Concat(Enumerable.Repeat(paragraph, 6)),
            """<Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/clipped" TargetMode="External"/>""",
            """<a:bodyPr vertOverflow="clip" lIns="0" rIns="0" tIns="0" bIns="0"/>""");
        (List<PdfPage> pages, _) = RenderSlidePages(input, new MissingTestFontResolver());
        PdfPage page = pages.Single();
        int painted = Regex.Matches(page.Content, @"<58>\s+Tj").Count;
        TestAssert.True(painted > 0 && painted < 6, "The control must paint some rows and omit clipped rows.");
        TestAssert.Equal(painted, page.Annotations.Count);
        TestAssert.True(page.Annotations.All(link => link.Uri == "https://example.invalid/clipped"),
            "Only emitted fallback rows should keep their source link.");
    }

    public static void PptxRunExternalHyperlinkEmitsUriAnnotation()
    {
        string input = WriteRunLinkPackage(
            paragraphXml: """<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdRunLink"/></a:rPr><a:t>Link</a:t></a:r></a:p>""",
            slideRelsXml: """<Relationship Id="rIdRunLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/run" TargetMode="External"/>""");

        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            (List<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderSlidePages(input, resolver);

            PdfLinkAnnotation annotation = pages.Single().Annotations.Single();
            TestAssert.Equal("https://example.invalid/run", annotation.Uri);
            TestAssert.True(annotation.Width > 0d, "Run hyperlink annotations should cover the linked text width.");
            TestAssert.True(Math.Abs((resolver is TestFaceFontResolver ? 19.8d : 16.65d) - annotation.Height) < 1e-6d, $"Run hyperlink height should follow the emitted font ascent/descent box, got {annotation.Height}.");
            TestAssert.True(annotation.X >= 72d && annotation.X + annotation.Width <= 72d + 432d, "Run hyperlink X extent should stay inside the shape bounds.");
            TestAssert.True(annotation.Y >= 396d && annotation.Y + annotation.Height <= 396d + 72d, "Run hyperlink Y extent should stay inside the shape bounds.");
            TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A resolvable run hyperlink should not emit hyperlink diagnostics.");
        }
    }

    public static void PptxSlideShapeListDefaultsPreserveHyperlinkPaintAndPrecedence()
    {
        const string listUri = "https://example.invalid/list";
        const string paragraphUri = "https://example.invalid/paragraph";
        const string runUri = "https://example.invalid/run";
        string listClick = Click("rIdList");
        string paragraphClick = Click("rIdParagraph");
        string runClick = Click("rIdRun");
        string relationships = Relationship("rIdList", listUri) + Relationship("rIdParagraph", paragraphUri) +
            Relationship("rIdRun", runUri);
        var fonts = new TestFaceFontResolver();

        PdfPage paragraph = Render(paragraphClick: listClick);
        PdfPage list = Render(listClick: listClick);
        TestAssert.Equal(paragraph.Content, list.Content);
        TestAssert.Equal(paragraph.Annotations.Single(), list.Annotations.Single());
        TestAssert.Equal(listUri, list.Annotations.Single().Uri);
        TestAssert.Contains("1 0 0 rg", list.Content);
        PdfPage nested = Render(listClick: listClick, nestedGroups: true);
        TestAssert.Equal(list.Content, nested.Content);
        TestAssert.Equal(list.Annotations.Single(), nested.Annotations.Single());

        PdfPage theme = Render(listClick: Click("rIdList", textPaint: false));
        TestAssert.Equal(Render(paragraphClick: Click("rIdList", textPaint: false)).Content, theme.Content);
        TestAssert.True(theme.Content != list.Content, "The selected click chooses either theme or authored text paint.");
        TestAssert.Equal(list.Annotations.Single(), theme.Annotations.Single());

        PdfPage wrongLevel = Render(listClick: listClick, listLevel: "lvl2pPr");
        TestAssert.Equal(Render().Content, wrongLevel.Content);
        TestAssert.Equal(0, wrongLevel.Annotations.Count);

        PdfPage localParagraph = Render(listClick: listClick, paragraphClick: paragraphClick);
        PdfPage directRun = Render(listClick: listClick, paragraphClick: paragraphClick, runClick: runClick);
        TestAssert.Equal(paragraph.Content, localParagraph.Content);
        TestAssert.Equal(paragraph.Content, directRun.Content);
        TestAssert.Equal(paragraphUri, localParagraph.Annotations.Single().Uri);
        TestAssert.Equal(runUri, directRun.Annotations.Single().Uri);

        PdfPage Render(string listClick = "", string paragraphClick = "", string runClick = "",
            string listLevel = "lvl1pPr", bool nestedGroups = false)
        {
            var parts = RunLinkPackageParts($"""
                <a:p><a:pPr><a:defRPr>{paragraphClick}</a:defRPr></a:pPr>
                <a:r><a:rPr sz="1800"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill><a:latin typeface="Link Sans"/>{runClick}</a:rPr><a:t>Link</a:t></a:r></a:p>
                """, relationships, "<a:bodyPr/>");
            const string slidePart = "ppt/slides/slide1.xml";
            parts[slidePart] = parts[slidePart]
                .Replace("<p:sld ", """
                    <p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" mc:Ignorable="ahyp"
                    """ + " ", StringComparison.Ordinal)
                .Replace("<a:lstStyle/>", $"""
                    <a:lstStyle><a:{listLevel}><a:defRPr>{listClick}</a:defRPr></a:{listLevel}></a:lstStyle>
                    """, StringComparison.Ordinal);
            if (nestedGroups)
            {
                parts[slidePart] = parts[slidePart]
                    .Replace("<p:spTree>", "<p:spTree>" + Group(3) + Group(4), StringComparison.Ordinal)
                    .Replace("</p:spTree>", "</p:grpSp></p:grpSp></p:spTree>", StringComparison.Ordinal);
            }
            const string presentationRels = "ppt/_rels/presentation.xml.rels";
            parts[presentationRels] = parts[presentationRels].Replace("</Relationships>", """
                <Relationship Id="theme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>
                """, StringComparison.Ordinal);
            parts["[Content_Types].xml"] = parts["[Content_Types].xml"].Replace("</Types>", """
                <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>
                """, StringComparison.Ordinal);
            parts["ppt/theme/theme1.xml"] = """
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Link">
                  <a:themeElements><a:clrScheme name="Link"><a:hlink><a:srgbClr val="FFFFFF"/></a:hlink></a:clrScheme></a:themeElements>
                </a:theme>
                """;
            string input = TestFixtures.WriteTempPackage(".pptx", parts);
            var (pages, diagnostics) = RenderSlidePages(input, fonts);
            TestAssert.Equal(0, diagnostics.Count);
            return pages.Single();
        }

        static string Group(int id) => $"""
            <p:grpSp><p:nvGrpSpPr><p:cNvPr id="{id}" name="Group {id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
            """;

        static string Click(string id, bool textPaint = true)
        {
            return textPaint ? $$"""
                <a:hlinkClick r:id="{{id}}"><a:extLst><a:ext uri="{A12FA001-AC4F-418D-AE19-62706E023703}"><ahyp:hlinkClr val="tx"/></a:ext></a:extLst></a:hlinkClick>
                """ : $"""<a:hlinkClick r:id="{id}"/>""";
        }

        static string Relationship(string id, string uri) => $"""
            <Relationship Id="{id}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{uri}" TargetMode="External"/>
            """;
    }

    public static void PptxCrossedHorizontalInsetsKeepMidpointAndLink()
    {
        foreach ((int left, int right, int midpoint) in new[] { (150, 150, 110), (200, 50, 185) })
        {
            PdfPage crossed = RenderLinkedInsetShape(left, right);
            PdfPage zeroWidth = RenderLinkedInsetShape(midpoint, 220 - midpoint);
            TestAssert.Equal(zeroWidth.Content, crossed.Content);
            TestAssert.True(zeroWidth.Annotations.SequenceEqual(crossed.Annotations),
                "A crossed interval and its equivalent zero-width interval share visible text and navigation.");

            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(crossed, "Ax");
            TestAssert.Equal(2, glyphs.Count);
            TestAssert.True(glyphs.All(glyph => Math.Abs(glyph.Origin.X - (12d + midpoint)) < .002d),
                "Both lines begin at the independently measured midpoint.");
            TestAssert.True(Math.Abs(glyphs[0].Origin.Y - glyphs[1].Origin.Y) > 20d,
                "Collapsing the interval retains both wrapped lines.");
            TestAssert.Equal(2, crossed.Annotations.Count);
            TestAssert.True(crossed.Annotations.All(link => link.Uri == "https://example.invalid/inset" &&
                Math.Abs(link.X - (12d + midpoint)) < .002d),
                "The run links follow their painted lines.");
        }

        PdfPage fitting = RenderLinkedInsetShape(20, 50);
        var fittingGlyphs = PortableRenderingTests.ReadPaintedSourceLabel(fitting, "Ax");
        TestAssert.Equal(2, fittingGlyphs.Count);
        TestAssert.Equal(32f, fittingGlyphs[0].Origin.X);
        TestAssert.Equal(fittingGlyphs[0].Origin.Y, fittingGlyphs[1].Origin.Y);
        TestAssert.Equal("https://example.invalid/inset", fitting.Annotations.Single().Uri);
    }

    public static void PptxCrossedVerticalInsetsKeepCenteredTextAndLink()
    {
        foreach ((int top, int bottom, int midpoint) in new[] { (90, 90, 60), (150, 30, 120) })
        {
            PdfPage crossed = RenderLinkedInsetShape(0, 0, top, bottom, centerVertically: true);
            PdfPage zeroHeight = RenderLinkedInsetShape(0, 0, midpoint, 120 - midpoint, centerVertically: true);
            TestAssert.Equal(zeroHeight.Content, crossed.Content);
            TestAssert.Equal(zeroHeight.Annotations.Single(), crossed.Annotations.Single());
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(crossed, "Ax");
            TestAssert.Equal(2, glyphs.Count);
            TestAssert.Equal(12f, glyphs[0].Origin.X);
            TestAssert.Equal(glyphs[0].Origin.Y, glyphs[1].Origin.Y);
            TestAssert.Equal("https://example.invalid/inset", crossed.Annotations.Single().Uri);
        }

        PdfPage collapsed = RenderLinkedInsetShape(0, 0, 90, 90, centerVertically: true);
        PdfPage fitting = RenderLinkedInsetShape(0, 0, 49.2d, 49.2d, centerVertically: true);
        var collapsedGlyphs = PortableRenderingTests.ReadPaintedSourceLabel(collapsed, "Ax");
        var fittingGlyphs = PortableRenderingTests.ReadPaintedSourceLabel(fitting, "Ax");
        TestAssert.True(Math.Abs(fittingGlyphs[0].Origin.Y - collapsedGlyphs[0].Origin.Y - .5d) < .002d,
            "The collapsed interval keeps the existing one-point layout floor and its half-point centered offset.");
    }

    private static PdfPage RenderLinkedInsetShape(int left, int right, double top = 0d, double bottom = 0d, bool centerVertically = false)
    {
        var parts = RunLinkPackageParts("""
            <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Ax</a:t></a:r></a:p>
            """, """
            <Relationship Id="rIdLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/inset" TargetMode="External"/>
            """, $"""<a:bodyPr lIns="{left * 12700}" rIns="{right * 12700}" tIns="{Math.Round(top * 12700)}" bIns="{Math.Round(bottom * 12700)}" anchor="{(centerVertically ? "ctr" : "t")}"/>""");
        const string slidePart = "ppt/slides/slide1.xml";
        var slide = XDocument.Parse(parts[slidePart]);
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement offset = slide.Descendants(a + "off").Single();
        offset.SetAttributeValue("x", 152400);
        offset.SetAttributeValue("y", 152400);
        XElement extents = slide.Descendants(a + "ext").Single();
        extents.SetAttributeValue("cx", 2794000);
        extents.SetAttributeValue("cy", 1524000);
        parts[slidePart] = slide.ToString();
        string input = TestFixtures.WriteTempPackage(".pptx", parts);
        var (pages, diagnostics) = RenderSlidePages(input, new PortableRenderingTests.PinnedResolver());
        TestAssert.Equal(0, diagnostics.Count);
        return pages.Single();
    }

    public static void PptxRunHyperlinkBoundaryKeepsAdjacentLinksSeparate()
    {
        string input = WriteRunLinkPackage(
            paragraphXml: """<a:p>""" +
                """<a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdLink1"/></a:rPr><a:t>A </a:t></a:r>""" +
                """<a:r><a:rPr sz="1800" u="sng"><a:latin typeface="Link Sans"/></a:rPr><a:t>B</a:t></a:r>""" +
                """<a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdLink2"/></a:rPr><a:t>C</a:t></a:r></a:p>""",
            slideRelsXml: """<Relationship Id="rIdLink1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/first" TargetMode="External"/>""" +
                """<Relationship Id="rIdLink2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/second" TargetMode="External"/>""");

        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, _) = RenderSlidePages(input, resolver);

            PdfLinkAnnotation[] annotations = pages.Single().Annotations.ToArray();
            TestAssert.Equal(2, annotations.Length);
            TestAssert.Equal("https://example.invalid/first", annotations[0].Uri);
            TestAssert.Equal("https://example.invalid/second", annotations[1].Uri);
            TestAssert.True(annotations[1].X > annotations[0].X, "Adjacent link annotations should follow text order.");
        }
    }

    public static void PptxRunInternalSlideHyperlinkEmitsDestination()
    {
        string input = PptxHyperlinksTests.WriteInternalSlideLinkPackage("""
            <p:sp>
              <p:nvSpPr><p:cNvPr id="2" name="RunJump"/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>
                <a:prstGeom prst="rect"/>
                <a:solidFill><a:srgbClr val="DDDDDD"/></a:solidFill>
              </p:spPr>
              <p:txBody><a:bodyPr/><a:lstStyle/>
                <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdLink"/></a:rPr><a:t>Jump</a:t></a:r></a:p>
              </p:txBody>
            </p:sp>
            """);

        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderSlidePages(input, resolver);

            TestAssert.Equal(2, pages.Count);
            if (resolver is TestFaceFontResolver)
                TestAssert.True(pages[0].Fonts.Count > 0, "The embedded-font control must embed its linked text font.");
            PdfLinkAnnotation annotation = pages[0].Annotations.Single();
            TestAssert.True(annotation.Uri is null, "An internal run hyperlink should not carry a URI target.");
            TestAssert.True(annotation.Destination is { PageIndex: 1 }, "An internal run hyperlink should target the second page.");
            TestAssert.Equal(0, pages[1].Annotations.Count);
            TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A resolvable internal run hyperlink should not emit hyperlink diagnostics.");
        }
    }

    public static void PptxRunHyperlinkMissingRelationshipEmitsSingleDiagnostic()
    {
        string input = WriteRunLinkPackage(
            paragraphXml: """<a:p>""" +
                """<a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdMissing"/></a:rPr><a:t>A </a:t></a:r>""" +
                """<a:r><a:rPr sz="1800" u="sng"><a:latin typeface="Link Sans"/></a:rPr><a:t>B</a:t></a:r>""" +
                """<a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdMissing"/></a:rPr><a:t>C</a:t></a:r></a:p>""",
            slideRelsXml: string.Empty);

        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderSlidePages(input, resolver);

            TestAssert.Equal(1, pages.Count);
            TestAssert.Equal(0, pages.Single().Annotations.Count);
            TestAssert.Equal(1, diagnostics.Count(d => d.Id == "PPTX_UNSUPPORTED_HYPERLINK"));
        }
    }

    public static void PptxTableCellRunHyperlinkEmitsUriAnnotation()
    {
        string input = PptxFrameHyperlinksTests.WriteLinkedCellTable(linkFrame: false);

        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderSlidePages(input, resolver);

            PdfLinkAnnotation annotation = pages.Single().Annotations.Single();
            TestAssert.Equal("https://example.invalid/cell", annotation.Uri);
            TestAssert.True(annotation.Width > 0d, "Table-cell hyperlink annotations should cover the linked text width.");
            TestAssert.True(Math.Abs((resolver is TestFaceFontResolver ? 19.8d : 16.65d) - annotation.Height) < 1e-6d, $"Table-cell hyperlink height should follow the emitted font ascent/descent box, got {annotation.Height}.");
            TestAssert.True(annotation.X >= 72d && annotation.X + annotation.Width <= 72d + 144d, "Table-cell hyperlink X extent should stay inside the table frame.");
            TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A resolvable table-cell hyperlink should not emit hyperlink diagnostics.");
        }
    }

    public static void PptxRunHyperlinkActionWithoutTargetEmitsDiagnostic()
    {
        string input = WriteRunLinkPackage(
            paragraphXml: """<a:p><a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick action="ppaction://hlinkshowjump"/></a:rPr><a:t>Action</a:t></a:r></a:p>""",
            slideRelsXml: string.Empty);

        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderSlidePages(input, resolver);

            TestAssert.Equal(0, pages.Single().Annotations.Count);
            TestAssert.True(diagnostics.Any(d => d.Id == "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "An action-only run hyperlink should emit the unsupported-action diagnostic.");
        }
    }

    public static void PptxRotatedRunHyperlinkUsesTransformedBox()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/_rels/slide1.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdRunLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/rotated" TargetMode="External"/>
                </Relationships>
                """,
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:sp>
                    <p:nvSpPr><p:cNvPr id="2" name="RotatedLink"/><p:nvPr/></p:nvSpPr>
                    <p:spPr>
                      <a:xfrm rot="5400000"><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                      <a:prstGeom prst="rect"/>
                      <a:solidFill><a:srgbClr val="DDDDDD"/></a:solidFill>
                    </p:spPr>
                    <p:txBody><a:bodyPr/><a:lstStyle/>
                      <a:p><a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdRunLink"/></a:rPr><a:t>Link</a:t></a:r></a:p>
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        });

        foreach (IFontResolver resolver in new IFontResolver[] { new TestFaceFontResolver(), new MissingTestFontResolver() })
        {
            (IReadOnlyList<PdfPage> pages, _) = RenderSlidePages(input, resolver);

            PdfLinkAnnotation annotation = pages.Single().Annotations.Single();
            TestAssert.Equal("https://example.invalid/rotated", annotation.Uri);
            TestAssert.True(annotation.Height > annotation.Width, "A 90-degree rotated run link should cover a tall box, not the unrotated wide box.");
            TestAssert.True(annotation.X >= 0d && annotation.X + annotation.Width <= 720d, "Rotated run links should stay on the slide.");
            TestAssert.True(annotation.Y >= 0d && annotation.Y + annotation.Height <= 540d, "Rotated run links should stay on the slide.");
        }
    }
    private static string WriteRunLinkPackage(string paragraphXml, string slideRelsXml, string bodyProperties = "<a:bodyPr/>")
    {
        return TestFixtures.WriteTempPackage(".pptx", RunLinkPackageParts(paragraphXml, slideRelsXml, bodyProperties));
    }

    private static Dictionary<string, string> RunLinkPackageParts(string paragraphXml, string slideRelsXml, string bodyProperties)
    {
        return new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/_rels/slide1.xml.rels"] = $"""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  {slideRelsXml}
                </Relationships>
                """,
            ["ppt/slides/slide1.xml"] = $"""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:sp>
                    <p:nvSpPr><p:cNvPr id="2" name="RunLink"/><p:nvPr/></p:nvSpPr>
                    <p:spPr>
                      <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="914400"/></a:xfrm>
                      <a:prstGeom prst="rect"/>
                      <a:solidFill><a:srgbClr val="DDDDDD"/></a:solidFill>
                    </p:spPr>
                    <p:txBody>{bodyProperties}<a:lstStyle/>
                      {paragraphXml}
                    </p:txBody>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """
        };
    }

    private static (List<PdfPage> Pages, List<OoxPdfDiagnostic> Diagnostics) RenderSlidePages(string input, IFontResolver fontResolver)
    {
        var (pages, diagnostics) = PptxHyperlinksTests.RenderSlidePages(input, fontResolver);
        if (fontResolver is MissingTestFontResolver)
            TestAssert.True(pages[0].FallbackFonts.Count > 0 && pages[0].Fonts.Count == 0, "The missing-font control must use standard PDF fonts.");
        return (pages, diagnostics);
    }
}
