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

internal static class PptxTablesTests
{
    public static void PptxSyntheticTableKeepsAveragePdfSpacingResidualInPositioningArray()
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
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="1828800"/></a:tblGrid>
                        <a:tr h="914400"><a:tc>
                          <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"><a:latin typeface="Calibri"/></a:rPr><a:t>$120K</a:t></a:r></a:p></a:txBody>
                          <a:tcPr/>
                        </a:tc></a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextGlyphRunSnapshot glyphRun = PptxRenderer.InspectTextGlyphRuns(document, package, 0).Single();
        TestAssert.True(glyphRun.TableRowIndex == 0, "Expected the inspected run to come from the table cell.");
        TestAssert.True(Math.Abs(glyphRun.PdfCharacterSpacing) < 0.001d, $"Expected table text to keep residual PDF spacing in TJ positioning instead of promoting it to Tc, got {glyphRun.PdfCharacterSpacing.ToString("0.###", CultureInfo.InvariantCulture)}.");

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 Tc", pdf);
        TestAssert.Contains(" TJ", pdf);
    }

    public static void PptxSyntheticTableRendersGridAndText()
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
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></p:xfrm>
                      <a:graphic>
                        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                          <a:tbl>
                            <a:tblGrid><a:gridCol w="1828800"/><a:gridCol w="1828800"/></a:tblGrid>
                            <a:tr h="914400">
                              <a:tc>
                                <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>One</a:t></a:r></a:p></a:txBody>
                                <a:tcPr>
                                  <a:solidFill><a:srgbClr val="D9EAD3"/></a:solidFill>
                                  <a:lnL><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnL>
                                  <a:lnR><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnR>
                                  <a:lnT><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnT>
                                  <a:lnB><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnB>
                                </a:tcPr>
                              </a:tc>
                              <a:tc>
                                <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Two</a:t></a:r></a:p></a:txBody>
                                <a:tcPr/>
                              </a:tc>
                            </a:tr>
                            <a:tr h="914400">
                              <a:tc>
                                <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Three</a:t></a:r></a:p></a:txBody>
                                <a:tcPr/>
                              </a:tc>
                              <a:tc>
                                <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Four</a:t></a:r></a:p></a:txBody>
                                <a:tcPr><a:solidFill><a:srgbClr val="FCE5CD"/></a:solidFill></a:tcPr>
                              </a:tc>
                            </a:tr>
                          </a:tbl>
                        </a:graphicData>
                      </a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { FontResolver = new PortableRenderingTests.PinnedResolver() });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0.851 0.918 0.827 rg", pdf);
        TestAssert.Contains("72 396 144 72 re f*", pdf);
        TestAssert.Contains("0 G", pdf);
        TestAssert.Contains("/Subtype /Type0", pdf);
        TestAssert.Contains(" TJ", pdf);
    }

    public static void PptxSyntheticTableExpandsSlackRowsFromCellText()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = RenderWrappedHeaderTable(2286000, diagnostics.Add);
        var (headerY, headerHeight) = ReadRowSlackHeaderFill(page);
        TestAssert.True(headerY < 448d, $"Expected expanded first row to move the lower edge below 448pt, got {headerY}pt.");
        TestAssert.True(headerHeight > 20d, $"Expected expanded first row to exceed 20pt, got {headerHeight}pt.");
        TestAssert.DoesNotContain("72 457.412 144 10.588 re f", page.Content);

        AssertRowSlackText(page, WrappedHeaderText, headerY, 468d);
        double middleRowBottom = (headerY + 288d) / 2d;
        AssertRowSlackText(page, "Second", middleRowBottom, headerY);
        AssertRowSlackText(page, "Third", 288d, middleRowBottom);
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "PPTX_TABLE_CELL_TEXT_CLIPPED"),
            "The expanded row keeps its full label and must not report an omission.");
    }

    public static void PptxSyntheticTableKeepsDeclaredRowsUnderLargeFrameSlack()
    {
        // Office keeps declared row heights when the frame carries large slack
        // (probed at 1.2x-3x frame-to-declared ratios); rows must not stretch to fill
        // the frame. Single row declared at 72pt inside a 144pt frame stays 72pt.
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
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                        <a:tbl>
                          <a:tblGrid><a:gridCol w="1828800"/><a:gridCol w="1828800"/></a:tblGrid>
                          <a:tr h="914400">
                            <a:tc>
                              <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>One</a:t></a:r></a:p></a:txBody>
                              <a:tcPr><a:solidFill><a:srgbClr val="D9EAD3"/></a:solidFill></a:tcPr>
                            </a:tc>
                            <a:tc>
                              <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Two</a:t></a:r></a:p></a:txBody>
                              <a:tcPr><a:solidFill><a:srgbClr val="D9EAD3"/></a:solidFill></a:tcPr>
                            </a:tc>
                          </a:tr>
                        </a:tbl>
                      </a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        OoxPdfConverter.Convert(input, output);
        string pdf = File.ReadAllText(output, Encoding.ASCII);
        Match declaredFill = Regex.Matches(pdf, "([0-9.]+) ([0-9.]+) ([0-9.]+) ([0-9.]+) re f").Cast<Match>().FirstOrDefault(match => double.Parse(match.Groups[3].Value, System.Globalization.CultureInfo.InvariantCulture) > 100d && double.Parse(match.Groups[4].Value, System.Globalization.CultureInfo.InvariantCulture) >= 70d && double.Parse(match.Groups[4].Value, System.Globalization.CultureInfo.InvariantCulture) <= 74d) ?? Match.Empty;
        TestAssert.True(declaredFill.Success, "Expected a cell fill rect at declared 72pt row height under 2x frame slack.");
    }

    public static void PptxSyntheticTableFitsWrappedRowsWithoutFrameSlack()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = RenderWrappedHeaderTable(2095500, diagnostics.Add);
        var (headerY, headerHeight) = ReadRowSlackHeaderFill(page);
        TestAssert.True(headerHeight > 45d, $"The wrapped first row must grow, got {headerHeight}pt.");
        AssertRowSlackText(page, WrappedHeaderText, headerY, 468d);
        AssertRowSlackText(page, "Second", headerY - 80d, headerY);
        AssertRowSlackText(page, "Third", headerY - 160d, headerY - 80d);
        TestAssert.True(diagnostics.All(diagnostic => diagnostic.Id != "PPTX_TABLE_CELL_TEXT_CLIPPED"),
            "Complete cell text must not report clipping.");

        diagnostics.Clear();
        _ = RenderRowSlackTable(127000, [(127000, "Outside", 1800)], diagnostics.Add, tableTop: 6858000);
        var warning = diagnostics.Single(diagnostic => diagnostic.Id == "PPTX_TABLE_CELL_TEXT_CLIPPED");
        TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
        TestAssert.Equal(1, warning.SlideIndex);
        TestAssert.Contains("slide1.xml", warning.PartName ?? string.Empty);
    }

    public static void PptxSyntheticTableKeepsDeclaredRowsForSmallPositiveUniqueSlack()
    {
        PdfPage page = RenderRowSlackTable(1929136, [(914400, "First", 1200), (965200, "Second", 1200)]);
        var (headerY, headerHeight) = ReadRowSlackHeaderFill(page);
        TestAssert.True(Math.Abs(headerY - 396d) < 0.01d, $"Expected the first-row lower edge at 396pt, got {headerY}pt.");
        TestAssert.True(Math.Abs(headerHeight - 72d) < 0.01d, $"Expected the first-row height at 72pt, got {headerHeight}pt.");
        TestAssert.DoesNotContain("72 394.", page.Content);

        AssertRowSlackText(page, "First", 396d, 468d);
        AssertRowSlackText(page, "Second", 320d, 396d);
    }

    public static void PptxSyntheticTableKeepsDeclaredRowsForModerateSlack()
    {
        PdfPage page = RenderRowSlackTable(1955800, [(914400, "First", 1200), (914400, "Second", 1200)]);
        var (headerY, headerHeight) = ReadRowSlackHeaderFill(page);
        TestAssert.True(headerY > 394d, $"Expected the first-row lower edge above 394pt, got {headerY}pt.");
        TestAssert.True(headerHeight < 74d, $"Expected the first-row height below 74pt, got {headerHeight}pt.");
        TestAssert.DoesNotContain("72 390.", page.Content);

        AssertRowSlackText(page, "First", 396d, 468d);
        AssertRowSlackText(page, "Second", 324d, 396d);

        PdfPage blankSecond = RenderRowSlackTable(1955800, [(914400, "First", 1200), (914400, "", 1200)]);
        TestAssert.Equal((headerY, headerHeight), ReadRowSlackHeaderFill(blankSecond));
        AssertRowSlackText(blankSecond, "First", 396d, 468d);
        var missing = TestAssert.Throws<InvalidOperationException>(() => AssertRowSlackText(blankSecond, "Second", 324d, 396d));
        TestAssert.Contains("Each complete source label paints once: Second", missing.Message);
    }

    public static void PptxMergedTableCountsGrowthAlreadyOwnedBySpannedRows()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        string first = MergedRowTestCell(["Merged first", "Merged middle", "Merged closing"], 18, "rowSpan=\"2\"");
        string peer = MergedRowTestCell(["Peer first", "Peer middle", "Peer ending"], 18);
        string second = MergedRowTestRow(20, MergedRowTestCell([], 10, "vMerge=\"1\""), MergedRowTestCell(["Middle row"], 10));
        string third = MergedRowTestRow(20, MergedRowTestCell(["Tail row label"], 10), MergedRowTestCell(["Closing owner"], 10));
        PdfPage measured = RenderMergedRowTestTable(440, 60, MergedRowTestRow(20, first, peer) + second + third, diagnostics.Add);
        PdfPage authored = RenderMergedRowTestTable(440, 101, MergedRowTestRow(61, first, peer) + second + third, null);

        TestAssert.Equal(authored.Content, measured.Content);
        PortableRenderingTests.ReadPaintedSourceLabel(measured, "Tail row label");
        PortableRenderingTests.ReadPaintedSourceLabel(measured, "Closing owner");
        TestAssert.True(diagnostics.All(item => item.Id != "PPTX_TABLE_CELL_TEXT_CLIPPED"), "Both tail cells fit within the slide.");
    }

    public static void PptxMergedTableShrinkKeepsTheWholeMeasuredSpan()
    {
        string first = MergedRowTestRow(50,
            MergedRowTestCell(["Merged first", "Merged middle", "Merged closing", "Fourth merge"], 18, "rowSpan=\"2\""),
            MergedRowTestCell(["Peer first"], 18));
        string second = MergedRowTestRow(30, MergedRowTestCell([], 10, "vMerge=\"1\""), MergedRowTestCell(["Middle row"], 10));
        string third = MergedRowTestRow(20, MergedRowTestCell(["Budget first", "Budget closing"], 18), MergedRowTestCell(["Closing owner"], 10));
        string fourth = MergedRowTestRow(40, MergedRowTestCell(["Last budget"], 10), MergedRowTestCell([], 10));
        PdfPage page = RenderMergedRowTestTable(72, 150, first + second + third + fourth, null);

        foreach (string label in new[] { "Fourth merge", "Budget closing", "Last budget" })
        {
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, label);
            TestAssert.True(glyphs.All(glyph => glyph.Ink.Y >= page.Height - 222d),
                "The entire label belongs inside the authored table frame: " + label);
        }
    }

    public static void PptxHorizontalTableCellColumnsShareFullWidthAndRowGrowth()
    {
        const string firstLabel = "Cell start";
        const string secondLabel = "Cell end";
        const string nextLabel = "Next row";
        string before = MergedRowTestRow(24, MergedRowTestCell(["Header"], 18), MergedRowTestCell([], 18));
        string after = MergedRowTestRow(24, MergedRowTestCell([nextLabel], 18), MergedRowTestCell([], 18));
        string cell = MergedRowTestCell([firstLabel, secondLabel], 18);
        PdfPage control = Render(cell);

        foreach (string columns in new[] { "1", "2", "0", "-1" })
        {
            string authored = cell.Replace("""<a:bodyPr wrap="square"/>""",
                $"""<a:bodyPr wrap="square" numCol="{columns}" spcCol="152400"/>""", StringComparison.Ordinal);
            PdfPage page = Render(authored);
            TestAssert.Equal(control.Content, page.Content);
            var first = PortableRenderingTests.ReadPaintedSourceLabel(page, firstLabel);
            var second = PortableRenderingTests.ReadPaintedSourceLabel(page, secondLabel);
            var next = PortableRenderingTests.ReadPaintedSourceLabel(page, nextLabel);
            TestAssert.Equal(firstLabel.Count(c => c != ' '), first.Count);
            TestAssert.Equal(secondLabel.Count(c => c != ' '), second.Count);
            TestAssert.Equal(first[0].Origin.X, second[0].Origin.X);
            TestAssert.Equal(first[0].Origin.X, next[0].Origin.X);
            TestAssert.True(first[0].Origin.Y - second[0].Origin.Y >= 18d && second[0].Origin.Y - next[0].Origin.Y >= 18d,
                "The full-width cell grows for both source lines before the next row paints.");
        }

        PdfPage Render(string sourceCell) => RenderMergedRowTestTable(72, 72,
            before + MergedRowTestRow(24, sourceCell, MergedRowTestCell([], 18)) + after, null);
    }

    public static void PptxHorizontalTableCellFontSizeOwnsRowGrowthAndPaint()
    {
        string cell = MergedRowTestCell(["First label", "Second label", "Last label"], 20);
        const string body = """<a:bodyPr wrap="square"/>""";
        const string scaledBody = """<a:bodyPr wrap="square"><a:normAutofit fontScale="50000"/></a:bodyPr>""";
        PdfPage control = Render(cell);
        PdfPage withScale = Render(cell.Replace(body, scaledBody, StringComparison.Ordinal));
        TestAssert.Equal(control.Content, withScale.Content);

        var first = PortableRenderingTests.ReadPaintedSourceLabel(withScale, "First label");
        var last = PortableRenderingTests.ReadPaintedSourceLabel(withScale, "Last label");
        var following = PortableRenderingTests.ReadPaintedSourceLabel(withScale, "Following row");
        TestAssert.True(first[0].Origin.Y - last[0].Origin.Y >= 40d &&
            last[0].Origin.Y - following[0].Origin.Y >= 20d,
            "The authored font height contributes to row growth before the next row paints.");

        PdfPage Render(string sourceCell) => RenderMergedRowTestTable(72, 48,
            MergedRowTestRow(24, sourceCell, MergedRowTestCell([], 20)) +
            MergedRowTestRow(24, MergedRowTestCell(["Following row"], 20), MergedRowTestCell([], 20)), null);
    }

    public static void PptxTableCellWritingDirectionOwnsVisibleLabel()
    {
        PdfPage cellDirections = RenderMergedRowTestTable(72, 410,
            MergedRowTestRow(205,
                MergedRowTestCell(["Downward"], 12, cellDirection: "vert"),
                MergedRowTestCell(["Upward"], 12, cellDirection: "vert270")) +
            MergedRowTestRow(205,
                MergedRowTestCell(["Horizontal"], 12, cellDirection: "vert270", bodyDirection: "horz"),
                MergedRowTestCell(["Other mode"], 12, cellDirection: "eaVert")), null);
        PdfPage bodyDirections = RenderMergedRowTestTable(72, 410,
            MergedRowTestRow(205,
                MergedRowTestCell(["Downward"], 12, bodyDirection: "vert"),
                MergedRowTestCell(["Upward"], 12, bodyDirection: "vert270")) +
            MergedRowTestRow(205,
                MergedRowTestCell(["Horizontal"], 12, bodyDirection: "horz"),
                MergedRowTestCell(["Other mode"], 12)), null);
        TestAssert.Equal(bodyDirections.Content, cellDirections.Content);
        PdfPage paddedDirections = RenderMergedRowTestTable(72, 410,
            MergedRowTestRow(205,
                MergedRowTestCell(["Downward"], 12, cellDirection: " &#x9;vert "),
                MergedRowTestCell(["Upward"], 12, cellDirection: " &#x9;vert270&#xD; ")) +
            MergedRowTestRow(205,
                MergedRowTestCell(["Horizontal"], 12, cellDirection: "vert270", bodyDirection: " horz "),
                MergedRowTestCell(["Other mode"], 12, cellDirection: " eaVert ")), null);
        TestAssert.Equal(bodyDirections.Content, paddedDirections.Content);

        var down = PortableRenderingTests.ReadPaintedSourceLabel(cellDirections, "Downward");
        var up = PortableRenderingTests.ReadPaintedSourceLabel(cellDirections, "Upward");
        var horizontal = PortableRenderingTests.ReadPaintedSourceLabel(cellDirections, "Horizontal");
        TestAssert.True(down[^1].Origin.Y < down[0].Origin.Y && Math.Abs(down[^1].Origin.X - down[0].Origin.X) < .01d,
            "The complete vert label must paint downward on a single vertical line.");
        TestAssert.True(up[^1].Origin.Y > up[0].Origin.Y && Math.Abs(up[^1].Origin.X - up[0].Origin.X) < .01d,
            "The complete vert270 label must paint upward on a single vertical line.");
        TestAssert.True(horizontal[^1].Origin.X > horizontal[0].Origin.X &&
            Math.Abs(horizontal[^1].Origin.Y - horizontal[0].Origin.Y) < .01d,
            "An explicit horizontal body direction must retain the horizontal label.");

        const string uri = "https://example.invalid/vertical-cell";
        PdfPage compact = RenderMergedRowTestTable(72, 48,
            MergedRowTestRow(24,
                CompactVerticalCell("vert", "v1", "v2"),
                CompactVerticalCell("vert270", "u1", "u2")) +
            MergedRowTestRow(24, MergedRowTestCell(["Below"], 12), MergedRowTestCell([], 12)),
            null, cellLink: uri);
        AssertCompactCell("v1", "v2", x: 72d, downward: true);
        AssertCompactCell("u1", "u2", x: 277d, downward: false);
        TestAssert.Equal(5, PortableRenderingTests.ReadPaintedSourceLabel(compact, "Below").Count);

        static string CompactVerticalCell(string direction, string first, string second)
        {
            const string properties = """<a:rPr sz="1200"><a:latin typeface="DejaVu Sans"/><a:hlinkClick r:id="rIdCellLink"/></a:rPr>""";
            return $$"""
                <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>
                  <a:pPr><a:lnSpc><a:spcPts val="2400"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>
                  <a:r>{{properties}}<a:t>{{first}}</a:t></a:r><a:br/><a:r>{{properties}}<a:t>{{second}}</a:t></a:r>
                </a:p></a:txBody><a:tcPr marL="0" marR="0" marT="0" marB="0" anchor="t" vert="{{direction}}"/></a:tc>
                """;
        }

        void AssertCompactCell(string first, string second, double x, bool downward)
        {
            var clip = new PdfRectangle(x, compact.Height - 96d, 205d, 24d);
            var lines = PortableRenderingTests.ReadPaintedSourceLabels(compact, [first, second], requiredClip: clip);
            double direction = downward ? -1d : 1d;
            TestAssert.True(direction * (lines[0][1].Origin.Y - lines[0][0].Origin.Y) > 0d &&
                direction * (lines[1][0].Origin.X - lines[0][0].Origin.X) > 0d,
                "Each vertical line and its following lane follow the authored writing direction.");
            foreach (var glyph in lines.SelectMany(line => line))
            {
                TestAssert.True(compact.Annotations.Any(link => link.Uri == uri &&
                    link.X >= clip.X - .01d && link.X + link.Width <= clip.X + clip.Width + .01d &&
                    link.Y >= clip.Y - .01d && link.Y + link.Height <= clip.Y + clip.Height + .01d &&
                    glyph.Ink.X >= link.X - .01d && glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .01d &&
                    glyph.Ink.Y >= link.Y - .01d && glyph.Ink.Y + glyph.Ink.Height <= link.Y + link.Height + .01d),
                    "The link stays inside the same physical cell and covers the visible glyph.");
            }
        }
    }

    private static string MergedRowTestRow(int height, string left, string right) =>
        FormattableString.Invariant($"""<a:tr h="{height * 12700}">{left}{right}</a:tr>""");

    private static string MergedRowTestCell(string[] labels, int size, string merge = "",
        string? cellDirection = null, string? bodyDirection = null)
    {
        string paragraphs = labels.Length == 0 ? "<a:p/>" : string.Concat(labels.Select(text => FormattableString.Invariant($$"""
            <a:p><a:pPr><a:lnSpc><a:spcPts val="{{(size + 1) * 100}}"/></a:lnSpc>
            <a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>
            <a:r><a:rPr sz="{{size * 100}}"><a:latin typeface="DejaVu Sans"/></a:rPr><a:t>{{text}}</a:t></a:r></a:p>
            """)));
        string cellMode = cellDirection is null ? "" : $" vert=\"{cellDirection}\"";
        string bodyMode = bodyDirection is null ? "" : $" vert=\"{bodyDirection}\"";
        return $$"""<a:tc {{merge}}><a:txBody><a:bodyPr wrap="square"{{bodyMode}}/><a:lstStyle/>{{paragraphs}}</a:txBody><a:tcPr marL="76200" marR="76200" marT="25400" marB="25400" anchor="t"{{cellMode}}/></a:tc>""";
    }

    private static PdfPage RenderMergedRowTestTable(int top, int height, string rows, Action<OoxPdfDiagnostic>? sink,
        string? cellLink = null)
    {
        string slide = FormattableString.Invariant($$"""
            <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
              <p:cSld><p:spTree><p:graphicFrame><p:xfrm>
                <a:off x="914400" y="{{top * 12700}}"/><a:ext cx="5207000" cy="{{height * 12700}}"/>
              </p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                <a:tblGrid><a:gridCol w="2603500"/><a:gridCol w="2603500"/></a:tblGrid>{{rows}}
              </a:tbl></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld>
            </p:sld>
            """);
        var parts = PptxTests.BasicSlidePackageEntries(slide);
        if (cellLink is not null)
        {
            parts["ppt/slides/_rels/slide1.xml.rels"] = $$"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdCellLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="{{cellLink}}" TargetMode="External"/>
                </Relationships>
                """;
        }
        using var input = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(input, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, default), package, sink, default)
            .ToBlockingEnumerable().Single();
    }

    private const string WrappedHeaderText = "Alpha Beta Gamma Delta Epsilon Zeta";

    private static PdfPage RenderWrappedHeaderTable(int frameHeight, Action<OoxPdfDiagnostic> diagnosticSink) =>
        RenderRowSlackTable(frameHeight, [(127000, WrappedHeaderText, 1800), (1016000, "Second", null), (1016000, "Third", null)], diagnosticSink);

    private static PdfPage RenderRowSlackTable(int frameHeight, (int Height, string Text, int? Size)[] rows,
        Action<OoxPdfDiagnostic>? diagnosticSink = null, int tableTop = 914400)
    {
        var tableRows = new StringBuilder();
        for (int index = 0; index < rows.Length; index++)
        {
            var (height, text, size) = rows[index];
            string runProperties = size is int declaredSize ? FormattableString.Invariant($"""<a:rPr sz="{declaredSize}"/>""") : "";
            string run = text.Length == 0 ? "" : $"<a:r>{runProperties}<a:t>{text}</a:t></a:r>";
            string properties = index == 0 ? """<a:tcPr><a:solidFill><a:srgbClr val="D9EAD3"/></a:solidFill></a:tcPr>""" : "<a:tcPr/>";
            tableRows.Append(FormattableString.Invariant($"""
                <a:tr h="{height}"><a:tc>
                  <a:txBody><a:bodyPr/><a:lstStyle/><a:p>{run}</a:p></a:txBody>
                  {properties}
                </a:tc></a:tr>
                """));
        }

        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = FormattableString.Invariant($$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:graphicFrame>
                    <p:xfrm><a:off x="914400" y="{{tableTop}}"/><a:ext cx="1828800" cy="{{frameHeight}}"/></p:xfrm>
                    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                      <a:tblGrid><a:gridCol w="1828800"/></a:tblGrid>
                      {{tableRows}}
                    </a:tbl></a:graphicData></a:graphic>
                  </p:graphicFrame></p:spTree></p:cSld>
                </p:sld>
                """)
        });
        using var package = OoxPackage.Open(input, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, default), package, diagnosticSink, default)
            .ToBlockingEnumerable().Single();
    }

    private static (double Y, double Height) ReadRowSlackHeaderFill(PdfPage page)
    {
        Match fill = Regex.Match(page.Content, @"(?m)^72 (?<y>[\d.]+) 144 (?<height>[\d.]+) re f\*?\r?$");
        TestAssert.True(fill.Success, "The first table row must paint its fill.");
        return (double.Parse(fill.Groups["y"].Value, CultureInfo.InvariantCulture),
            double.Parse(fill.Groups["height"].Value, CultureInfo.InvariantCulture));
    }

    private static void AssertRowSlackText(PdfPage page, string label, double bottom, double top)
    {
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, label);
        TestAssert.True(glyphs.All(glyph => glyph.Ink.X >= 72d && glyph.Ink.X + glyph.Ink.Width <= 216d &&
            glyph.Ink.Y >= bottom && glyph.Ink.Y + glyph.Ink.Height <= top),
            "The complete label must paint inside its own row: " + label);
    }

    public static void PptxSyntheticTableKeepsOverflowingContentMinimumRowsUnscaled()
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
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="508000"/></p:xfrm>
                      <a:graphic>
                        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                          <a:tbl>
                            <a:tblGrid><a:gridCol w="914400"/></a:tblGrid>
                            <a:tr h="63500">
                              <a:tc>
                                <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Alpha Beta Gamma Delta</a:t></a:r></a:p></a:txBody>
                                <a:tcPr/>
                              </a:tc>
                            </a:tr>
                            <a:tr h="63500">
                              <a:tc>
                                <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>Epsilon Zeta Eta Theta</a:t></a:r></a:p></a:txBody>
                                <a:tcPr/>
                              </a:tc>
                            </a:tr>
                          </a:tbl>
                        </a:graphicData>
                      </a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxTextFrameModelSnapshot[] tableFrames = PptxRenderer.InspectTableTextFrameModels(document, package, 0).ToArray();

        TestAssert.Equal(2, tableFrames.Length);
        double totalRenderedRows = tableFrames.Sum(frame => frame.FrameHeight);
        TestAssert.True(totalRenderedRows > 40.01d, $"Expected overflowing content-minimum rows to exceed the 40pt graphicFrame instead of being scaled down, got {totalRenderedRows.ToString("0.###", CultureInfo.InvariantCulture)}pt.");
        TestAssert.True(tableFrames.All(frame => frame.FrameHeight > 20d), "Expected each row to preserve its content minimum rather than the declared 20pt row height.");
    }

    public static void PptxWordArtTableCellsKeepOneAuthoredRowAndUprightGlyphOrder()
    {
        foreach (var (orientation, sign) in new[] { ("wordArtVert", 1), ("wordArtVertRtl", -1) })
        {
            var (omittedWarp, omittedFrame) = Render(orientation, rowHeight: 24);
            var (page, frame) = Render(orientation, rowHeight: 24, warpPreset: "textNoShape");
            TestAssert.Equal(24d, frame.FrameHeight);
            TestAssert.Equal(omittedFrame.FrameHeight, frame.FrameHeight);
            TestAssert.Equal("TableCellProperties", frame.OrientationSource);
            TestAssert.Equal(omittedWarp.Content, page.Content);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "v1v2");
            TestAssert.True(glyphs.All(glyph => Math.Abs(glyph.Origin.Y - glyphs[0].Origin.Y) < .001),
                "All four glyphs paint on the same row baseline.");
            TestAssert.True(Math.Abs(glyphs[2].Origin.X - glyphs[0].Origin.X - sign * 48) < .001,
                "The repeated v verifies two authored slot advances in the selected direction.");
            TestAssert.True(glyphs.Zip(glyphs.Skip(1)).All(pair => sign * (pair.Second.Origin.X - pair.First.Origin.X) > 0),
                "The glyphs preserve source order across the break.");
        }

        var (taller, _) = Render("wordArtVert", rowHeight: 48);
        var (ordinary, _) = Render(null, rowHeight: 48);
        TestAssert.Equal(ordinary.Content, taller.Content);

        foreach (var (orientation, sign) in new[] { ("eaVert", -1), ("mongolianVert", 1) })
        {
            var (page, frame) = Render(orientation, rowHeight: 24);
            TestAssert.Equal(24d, frame.FrameHeight);
            TestAssert.Equal("TableCellProperties", frame.OrientationSource);
            var cell = new PdfRectangle(72d, page.Height - 96d, 120d, 24d);
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "v1v2", requiredClip: cell);
            TestAssert.Equal(4, glyphs.Count);
            for (int i = 0; i < glyphs.Count; i++)
            {
                double laneLeft = sign > 0 ? cell.X + i * 24d : cell.X + cell.Width - (i + 1) * 24d;
                var ink = glyphs[i].Ink;
                TestAssert.True(ink.X >= laneLeft - .01d && ink.X + ink.Width <= laneLeft + 24d + .01d,
                    $"Glyph {i} paints inside its own physical lane in {orientation}.");
            }
            TestAssert.True(Math.Abs(glyphs[2].Origin.X - glyphs[0].Origin.X - sign * 48d) < .001d,
                "Both lines begin two slot advances apart in the selected writing direction.");

            var axes = new List<(char Glyph, Matrix3x2 Matrix)>();
            foreach (var paint in DocxNoteClippingTests.ReadPhysicalPaintFrames(page))
            foreach (var _ in DocxCommentsTests.ReadEmbeddedGlyphTextShows(
                new PdfPage(page.Width, page.Height, paint.Block, page.Fonts),
                usePageCoordinates: false, includeTextTransforms: true, honorActualText: false,
                glyphPaint: glyph =>
                {
                    axes.Add(((char)glyph.Unicode, glyph.Matrix * paint.Transform));
                    return 0d; // Only the axes are inspected here, independently of glyph advances.
                }))
            {
            }
            TestAssert.Equal("v1v2", new string(axes.Select(item => item.Glyph).ToArray()));
            foreach (var (glyph, matrix) in axes)
            {
                bool letter = glyph == 'v';
                TestAssert.True(Math.Abs(matrix.M11 - (letter ? 0d : 1d)) < .001d &&
                    Math.Abs(matrix.M12 - (letter ? -1d : 0d)) < .001d &&
                    Math.Abs(matrix.M21 - (letter ? 1d : 0d)) < .001d &&
                    Math.Abs(matrix.M22 - (letter ? 0d : 1d)) < .001d,
                    "Letters turn clockwise while digits keep their upright paint axes.");
            }

            var (tallerMixed, tallerFrame) = Render(orientation, rowHeight: 48);
            TestAssert.Equal(48d, tallerFrame.FrameHeight);
            TestAssert.Equal(ordinary.Content, tallerMixed.Content);
        }

        var (activeWarp, activeFrame) = Render("wordArtVert", rowHeight: 24, warpPreset: "textArchUp");
        var (ordinaryAt24, ordinaryAt24Frame) = Render(null, rowHeight: 24);
        TestAssert.Equal(ordinaryAt24Frame.FrameHeight, activeFrame.FrameHeight);
        TestAssert.Equal(ordinaryAt24.Content, activeWarp.Content);

        var (compressed, compressedFrame) = Render("wordArtVert", rowHeight: 6, pitch: 6, first: "I", second: "I");
        var (compressedFallback, fallbackFrame) = Render(null, rowHeight: 6, pitch: 6, first: "I", second: "I");
        TestAssert.Equal(fallbackFrame.FrameHeight, compressedFrame.FrameHeight);
        TestAssert.Equal(compressedFallback.Content, compressed.Content);
        var (compressedNoWarp, compressedNoWarpFrame) = Render("wordArtVert", rowHeight: 6, pitch: 6,
            first: "I", second: "I", warpPreset: "textNoShape");
        TestAssert.Equal(compressedFrame.FrameHeight, compressedNoWarpFrame.FrameHeight);
        TestAssert.Equal(compressed.Content, compressedNoWarp.Content);

        static (PdfPage Page, PptxTextFrameModelSnapshot Frame) Render(
            string? orientation, int rowHeight, int pitch = 24, string first = "v1", string second = "v2", string? warpPreset = null)
        {
            string orientationAttribute = orientation is null ? string.Empty : $"vert=\"{orientation}\"";
            string bodyProperties = warpPreset is null ? "<a:bodyPr/>" :
                $"""<a:bodyPr><a:prstTxWarp prst="{warpPreset}"/></a:bodyPr>""";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree>
                        <p:graphicFrame>
                          <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1524000" cy="{{rowHeight * 12700}}"/></p:xfrm>
                          <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                            <a:tbl><a:tblGrid><a:gridCol w="1524000"/></a:tblGrid>
                              <a:tr h="{{rowHeight * 12700}}"><a:tc>
                                <a:txBody>{{bodyProperties}}<a:lstStyle/><a:p>
                                  <a:pPr><a:lnSpc><a:spcPts val="{{pitch * 100}}"/></a:lnSpc></a:pPr>
                                  <a:r><a:rPr sz="2000"><a:latin typeface="Arial"/></a:rPr><a:t>{{first}}</a:t></a:r>
                                  <a:br/>
                                  <a:r><a:rPr sz="2000"><a:latin typeface="Arial"/></a:rPr><a:t>{{second}}</a:t></a:r>
                                </a:p></a:txBody>
                                <a:tcPr marL="0" marR="0" marT="0" marB="0" {{orientationAttribute}}/>
                              </a:tc></a:tr>
                            </a:tbl>
                          </a:graphicData></a:graphic>
                        </p:graphicFrame>
                      </p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            var fonts = new PortableRenderingTests.PinnedResolver();
            var frame = PptxRenderer.InspectTableTextFrameModels(document, package, 0,
                inspectionFonts: new PresentationFontResolver(fonts)).Single();
            var page = new PptxRenderer(fonts).RenderPagesAsync(document, package, null, default)
                .ToBlockingEnumerable().Single();
            return (page, frame);
        }
    }


    public static void PptxSyntheticTableTextFrameModelPreservesCellPropertySources()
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
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="914400"/></p:xfrm>
                      <a:graphic>
                        <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                          <a:tbl>
                            <a:tblGrid><a:gridCol w="1828800"/><a:gridCol w="1828800"/></a:tblGrid>
                            <a:tr h="914400">
                              <a:tc>
                                <a:txBody><a:bodyPr lIns="254000" rIns="38100" tIns="45720" bIns="127000"/><a:lstStyle/><a:p><a:r><a:t>Explicit</a:t></a:r></a:p></a:txBody>
                                <a:tcPr marL="182880" marR="invalid" marB="0" anchor="ctr"/>
                              </a:tc>
                              <a:tc>
                                <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Default</a:t></a:r></a:p></a:txBody>
                                <a:tcPr/>
                              </a:tc>
                            </a:tr>
                          </a:tbl>
                        </a:graphicData>
                      </a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextFrameModelSnapshot[] tableFrames = PptxRenderer.InspectTableTextFrameModels(document, package, 0).ToArray();
        TestAssert.Equal(2, tableFrames.Length);
        PptxTextFrameModelSnapshot explicitCell = tableFrames.Single(frame => frame.Paragraphs.Any(paragraph => paragraph.Runs.Any(run => run.Text == "Explicit")));
        PptxTextFrameModelSnapshot defaultCell = tableFrames.Single(frame => frame.Paragraphs.Any(paragraph => paragraph.Runs.Any(run => run.Text == "Default")));
        TestAssert.Equal("TableCellProperties", explicitCell.InsetLeftSource);
        TestAssert.Equal("182880", explicitCell.InsetLeftValue ?? string.Empty);
        TestAssert.Equal(14.4d, explicitCell.InsetLeft);
        TestAssert.Equal("TableCellProperties", explicitCell.InsetRightSource);
        TestAssert.Equal("invalid", explicitCell.InsetRightValue);
        TestAssert.Equal(3d, explicitCell.InsetRight);
        TestAssert.Equal("DirectBodyPr", explicitCell.InsetTopSource);
        TestAssert.Equal("45720", explicitCell.InsetTopValue ?? string.Empty);
        TestAssert.Equal("TableCellProperties", explicitCell.InsetBottomSource);
        TestAssert.Equal("0", explicitCell.InsetBottomValue);
        TestAssert.Equal(0d, explicitCell.InsetBottom);
        TestAssert.Equal("TableCellProperties", explicitCell.VerticalAnchorSource);
        TestAssert.Equal("ctr", explicitCell.VerticalAnchorValue ?? string.Empty);
        TestAssert.True(Math.Abs((explicitCell.TableDeclaredRowHeight ?? 0d) - 72d) < 0.001d, $"Expected table frame inspection to preserve the 72pt declared row height, got {(explicitCell.TableDeclaredRowHeight ?? 0d).ToString("0.###", CultureInfo.InvariantCulture)}pt.");
        TestAssert.True(Math.Abs((explicitCell.TableDeclaredHeight ?? 0d) - 72d) < 0.001d, $"Expected table frame inspection to preserve the 72pt declared table height, got {(explicitCell.TableDeclaredHeight ?? 0d).ToString("0.###", CultureInfo.InvariantCulture)}pt.");
        TestAssert.True(Math.Abs((explicitCell.TableHeightSlackFactor ?? 0d) - 1d) < 0.001d, $"Expected no table-height slack in the one-row fixture, got {(explicitCell.TableHeightSlackFactor ?? 0d).ToString("0.###", CultureInfo.InvariantCulture)}.");
        TestAssert.True(Math.Abs(explicitCell.TextWrapWidth - explicitCell.TextWidth) < 0.001d, $"Expected explicit table-cell wrap width to match the inset text width, got wrap={explicitCell.TextWrapWidth.ToString("0.###", CultureInfo.InvariantCulture)} width={explicitCell.TextWidth.ToString("0.###", CultureInfo.InvariantCulture)}.");
        TestAssert.Equal("DefaultValue", defaultCell.VerticalAnchorSource);
        TestAssert.Equal("t", defaultCell.VerticalAnchorValue ?? string.Empty);
        TestAssert.True(Math.Abs((defaultCell.TableDeclaredRowSpanHeight ?? 0d) - 72d) < 0.001d, $"Expected table frame inspection to preserve the 72pt declared row-span height, got {(defaultCell.TableDeclaredRowSpanHeight ?? 0d).ToString("0.###", CultureInfo.InvariantCulture)}pt.");
        TestAssert.True(Math.Abs(defaultCell.TextWrapWidth - defaultCell.TextWidth) < 0.001d, $"Expected default table-cell wrap width to match the inset text width, got wrap={defaultCell.TextWrapWidth.ToString("0.###", CultureInfo.InvariantCulture)} width={defaultCell.TextWidth.ToString("0.###", CultureInfo.InvariantCulture)}.");
    }

    public static void PptxTableStyleIdPreservesPaintWithXmlWhitespace()
    {
        XNamespace drawing = OoxNamespaces.DrawingNamespace;
        var source = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-10-composite-table-port.pptx"),
            "03AB111D34D4D96BA6975E864A8EE756FDB89E2AF4AA7155180B85E0DEB83ACB");
        var (canonical, canonicalDiagnostics) = Render(string.Empty);
        var (padded, paddedDiagnostics) = Render(" \t\n");
        var (unsupported, unsupportedDiagnostics) = Render("\u00A0");

        TestAssert.Equal(0, canonicalDiagnostics.Count);
        TestAssert.Equal(0, paddedDiagnostics.Count);
        TestAssert.Equal("PPTX_UNSUPPORTED_TABLE_STYLE", unsupportedDiagnostics.Single().Id);
        TestAssert.Equal(canonical.Content, padded.Content);

        const string headerFill = @"(?m)^0\.082 0\.376 0\.51 rg\r?\n72 360 144 72 re f\*\r?$";
        const string headerRule = @"(?m)^3 w\r?\n72 360 m 648 360 l S\r?$";
        TestAssert.True(Regex.IsMatch(padded.Content, headerFill), "The first header cell keeps its authored style fill and frame.");
        TestAssert.True(Regex.IsMatch(padded.Content, headerRule), "The header rule keeps its styled width and span.");
        TestAssert.True(!Regex.IsMatch(unsupported.Content, headerFill), "Non-XML whitespace keeps the unsupported style fallback.");

        string[] labels = DocxCommentsTests.ReadEmbeddedGlyphTextShows(padded).Select(show => show.Text).ToArray();
        TestAssert.Equal(17, labels.Length);
        TestAssert.Equal("Quarterly Results", labels[0]);
        TestAssert.Equal("Quarter", labels[1]);
        TestAssert.Equal("$44K", labels[^1]);
        TestAssert.True(labels.SequenceEqual(DocxCommentsTests.ReadEmbeddedGlyphTextShows(unsupported).Select(show => show.Text)),
            "The style fallback preserves the title and all cell text.");

        (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(string padding)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            PptxInheritanceFixture.Edit(parts, "ppt/slides/slide1.xml", slide =>
            {
                XElement styleId = slide.Descendants(drawing + "tableStyleId").Single();
                styleId.Value = padding + styleId.Value + padding;
            });
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, diagnostics.Add, default)
                .ToBlockingEnumerable().Single();
            return (page, diagnostics);
        }
    }

    public static void PptxTableCellListDefaultPrecedesTableStylePaintAndBold()
    {
        XNamespace drawing = OoxNamespaces.DrawingNamespace;
        XNamespace presentation = OoxNamespaces.PresentationNamespace;
        var source = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-10-rich-text-cell.pptx"),
            "57D354D12421B7F546170D98194159BB118C8C89BB3CDF782EA2FD8EACE9E64B");

        PdfPage direct = Render("direct");
        PdfPage paragraph = Render("paragraph");
        PdfPage list = Render("lvl1pPr");
        PdfPage unstyled = Render("none");
        PdfPage wrongLevel = Render("lvl2pPr");

        TestAssert.Equal(direct.Content, paragraph.Content);
        TestAssert.Equal(direct.Content, list.Content);
        TestAssert.Equal(unstyled.Content, wrongLevel.Content);
        var plain = PortableRenderingTests.ReadPaintedSourceLabel(list, "Plain");
        var defaultPlain = PortableRenderingTests.ReadPaintedSourceLabel(unstyled, "Plain");
        TestAssert.Equal(5, plain.Count);
        TestAssert.True(!plain.SequenceEqual(defaultPlain), "The selected default clears bold; the wrong level keeps the table's bold.");
        const string darkPaint = @"(?m)^0\.118 g\r?$";
        TestAssert.Equal(Regex.Matches(unstyled.Content, darkPaint).Count + 1,
            Regex.Matches(list.Content, darkPaint).Count);
        var sibling = PortableRenderingTests.ReadPaintedSourceLabel(list, "Neighbor");
        TestAssert.True(sibling.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(wrongLevel, "Neighbor")),
            "A shape's own list style continues to place its text.");

        PdfPage Render(string owner)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            PptxInheritanceFixture.Edit(parts, "ppt/slides/slide1.xml", slide =>
            {
                XElement cellText = slide.Descendants(drawing + "tc").First().Element(drawing + "txBody")!;
                XElement p = cellText.Element(drawing + "p")!;
                XElement run = p.Element(drawing + "r")!.Element(drawing + "rPr")!;
                XElement fill = run.Element(drawing + "solidFill")!;
                fill.Remove();
                if (owner == "direct")
                {
                    run.SetAttributeValue("b", "0");
                    run.AddFirst(fill);
                }
                else if (owner != "none")
                {
                    var defaults = new XElement(drawing + "defRPr", new XAttribute("b", "0"), fill);
                    if (owner == "paragraph")
                        p.AddFirst(new XElement(drawing + "pPr", defaults));
                    else
                        cellText.Element(drawing + "lstStyle")!.Add(new XElement(drawing + owner, defaults));
                }
                slide.Descendants(presentation + "spTree").Single().Add(XElement.Parse("""
                    <p:sp xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:spPr><a:xfrm><a:off x="914400" y="457200"/><a:ext cx="1828800" cy="457200"/></a:xfrm><a:prstGeom prst="rect"/><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>
                      <p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr><a:defRPr b="0"><a:solidFill><a:srgbClr val="21664A"/></a:solidFill></a:defRPr></a:lvl1pPr></a:lstStyle>
                        <a:p><a:r><a:rPr sz="1600"><a:latin typeface="Arial"/></a:rPr><a:t>Neighbor</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                    """));
            });
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
                .ToBlockingEnumerable().Single();
        }
    }

    public static void PptxStyledTableKeepsUnaffectedGridSegmentsWithOneDirectEdge()
    {
        const string direct = """<a:lnR w="38100"><a:solidFill><a:srgbClr val="C9D201"/></a:solidFill></a:lnR>""";
        const string noFill = "<a:lnB><a:noFill/></a:lnB>";
        const string unresolved = "<a:lnB/>";
        const string opposing = """<a:lnL w="12700"><a:solidFill><a:srgbClr val="C9D302"/></a:solidFill></a:lnL>""";
        PdfPage baseline = Render("");
        PdfPage directPage = Render(direct);
        PdfPage noFillPage = Render(noFill);
        PdfPage unresolvedPage = Render(unresolved);
        PdfPage conflict = Render(direct, opposing);

        var baselineEdges = ReadEdges(baseline);
        TestAssert.Equal(24, baselineEdges.Count);
        TestAssert.True(baselineEdges.SetEquals(ReadEdges(directPage)), "A replacement rule owns only its existing segment.");
        TestAssert.Contains("3 w", directPage.Content);
        baselineEdges.Remove((180d, 396d));
        TestAssert.True(baselineEdges.SetEquals(ReadEdges(noFillPage)), "A no-fill side clears only its interior segment.");
        TestAssert.Equal(0, ReadEdges(unresolvedPage).Count);
        TestAssert.True(ReadEdges(conflict).SetEquals([(216d, 414d)]), "Conflicting sides retain the explicit-only path.");
        TestAssert.Contains("1.5 w", conflict.Content);

        var labels = DocxCommentsTests.ReadEmbeddedGlyphTextShows(baseline).Select(show => (show.Text, show.X, show.Y)).ToArray();
        TestAssert.Equal(9, labels.Length);
        foreach (PdfPage page in new[] { directPage, noFillPage, conflict })
        {
            TestAssert.True(labels.SequenceEqual(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page)
                .Select(show => (show.Text, show.X, show.Y))), "The border override preserves all cell text positions.");
        }

        static HashSet<(double X, double Y)> ReadEdges(PdfPage page)
        {
            const string number = @"[-\d.]+";
            var strokes = Regex.Matches(page.Content, $@"(?m)^({number}) ({number}) m ({number}) ({number}) l S\r?$")
                .Select(m => (X1: Read(1, m), Y1: Read(2, m), X2: Read(3, m), Y2: Read(4, m))).ToArray();
            var covered = new HashSet<(double, double)>();
            for (int boundary = 0; boundary <= 3; boundary++)
            for (int cell = 0; cell < 3; cell++)
            {
                double x = 72d + boundary * 72d;
                double y = 468d - cell * 36d - 18d;
                if (strokes.Any(s => s.X1 == x && s.X2 == x && y >= Math.Min(s.Y1, s.Y2) && y <= Math.Max(s.Y1, s.Y2)))
                    covered.Add((x, y));

                x = 72d + cell * 72d + 36d;
                y = 468d - boundary * 36d;
                if (strokes.Any(s => s.Y1 == y && s.Y2 == y && x >= Math.Min(s.X1, s.X2) && x <= Math.Max(s.X1, s.X2)))
                    covered.Add((x, y));
            }
            return covered;

            static double Read(int group, Match match) => double.Parse(match.Groups[group].Value, CultureInfo.InvariantCulture);
        }

        static PdfPage Render(string mainBorder, string neighborBorder = "")
        {
            var rows = new StringBuilder();
            for (int row = 0; row < 3; row++)
            {
                rows.Append("<a:tr h=\"457200\">");
                for (int column = 0; column < 3; column++)
                {
                    string border = (row, column) switch { (1, 1) => mainBorder, (1, 2) => neighborBorder, _ => "" };
                    rows.Append($"""<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1200"/><a:t>{row + 1},{column + 1}</a:t></a:r></a:p></a:txBody><a:tcPr>{border}</a:tcPr></a:tc>""");
                }
                rows.Append("</a:tr>");
            }
            using var input = TestFixtures.CreateZipPackage(PptxTests.BasicSlidePackageEntries($$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree><p:graphicFrame>
                        <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1371600"/></p:xfrm>
                        <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                          <a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr>
                            <a:tblGrid><a:gridCol w="914400"/><a:gridCol w="914400"/><a:gridCol w="914400"/></a:tblGrid>{{rows}}</a:tbl>
                        </a:graphicData></a:graphic>
                      </p:graphicFrame></p:spTree></p:cSld>
                    </p:sld>
                    """));
            using var package = OoxPackage.Open(input, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
                .ToBlockingEnumerable().Single();
        }
    }

    public static void PptxSyntheticUnsupportedTableStyleEmitsDiagnosticUntilCascadeExists()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8(PptxTests.BasicContentTypes()),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                        <a:tbl>
                          <a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{11111111-1111-1111-1111-111111111111}</a:tableStyleId></a:tblPr>
                          <a:tblGrid><a:gridCol w="1828800"/></a:tblGrid>
                          <a:tr h="914400">
                            <a:tc>
                              <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Unsupported style</a:t></a:r></a:p></a:txBody>
                              <a:tcPr><a:solidFill><a:srgbClr val="D9EAD3"/></a:solidFill></a:tcPr>
                            </a:tc>
                          </a:tr>
                        </a:tbl>
                      </a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """)
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0.851 0.918 0.827 rg", pdf);
        TestAssert.True(diagnostics.Any(d =>
            d.Id == "PPTX_UNSUPPORTED_TABLE_STYLE" &&
            d.PartName == "/ppt/slides/slide1.xml" &&
            d.Feature == "table style" &&
            d.Fallback == "DefaultStyle"),
            "Unknown table styles should stay diagnostic-covered until the Office table-style cascade exists.");
    }

    public static void PptxSyntheticTableStyleMediumStyle2Accent6RendersFills()
    {
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8(PptxTests.BasicContentTypes().Replace(
                "</Types>",
                "  <Override PartName=\"/ppt/theme/theme1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.theme+xml\"/>\r\n</Types>",
                StringComparison.Ordinal)),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
                  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
                </Relationships>
                """),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/theme/theme1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="TableTheme">
                  <a:themeElements>
                    <a:clrScheme name="TableTheme">
                      <a:dk1><a:srgbClr val="000000"/></a:dk1>
                      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                      <a:accent6><a:srgbClr val="336699"/></a:accent6>
                    </a:clrScheme>
                    <a:fontScheme name="TableTheme"><a:majorFont/><a:minorFont/></a:fontScheme>
                  </a:themeElements>
                </a:theme>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="2743200" cy="1828800"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                        <a:tbl>
                          <a:tblPr firstRow="1" firstCol="1" lastRow="1" lastCol="1" bandRow="1"><a:tableStyleId>{93296810-A885-4BE3-A3E7-6D5BEEA58F35}</a:tableStyleId></a:tblPr>
                          <a:tblGrid><a:gridCol w="914400"/><a:gridCol w="914400"/><a:gridCol w="914400"/></a:tblGrid>
                          <a:tr h="609600">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>H1</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>H2</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>H3</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                          <a:tr h="609600">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>A</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>B</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>C</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                          <a:tr h="609600">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>G</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>H</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>I</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                          <a:tr h="609600">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>D</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>E</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>F</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                        </a:tbl>
                      </a:graphicData></a:graphic>
                    </p:graphicFrame>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="4114800" y="914400"/><a:ext cx="1828800" cy="1828800"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                        <a:tbl>
                          <a:tblPr firstRow="1"><a:bandCol/><a:tableStyleId>{68D230F3-CF80-4859-8CE7-A43EE81993B5}</a:tableStyleId></a:tblPr>
                          <a:tblGrid><a:gridCol w="914400"/><a:gridCol w="914400"/></a:tblGrid>
                          <a:tr h="914400">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>L1</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>L2</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                          <a:tr h="914400">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>L3</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>L4</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                        </a:tbl>
                      </a:graphicData></a:graphic>
                    </p:graphicFrame>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="6400800" y="914400"/><a:ext cx="1371600" cy="1828800"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">
                        <a:tbl>
                          <a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{AF606853-7671-496A-8E4F-DF71F8EC918B}</a:tableStyleId></a:tblPr>
                          <a:tblGrid><a:gridCol w="1371600"/></a:tblGrid>
                          <a:tr h="914400">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>D1</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                          <a:tr h="914400">
                            <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>D2</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          </a:tr>
                        </a:tbl>
                      </a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """)
        });
        using var package = OoxPackage.Open(input, default);
        PdfPage page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
            .ToBlockingEnumerable().Single();

        AssertCellFills(page.Content, new RgbColor(51, 102, 153),
        [
            "72 420 72 48 re f*", "144 420 72 48 re f*", "216 420 72 48 re f*",
            "72 372 72 48 re f*", "216 372 72 48 re f*",
            "72 324 72 48 re f*", "216 324 72 48 re f*",
            "72 276 72 48 re f*", "144 276 72 48 re f*", "216 276 72 48 re f*",
            "324 396 72 72 re f*", "396 396 72 72 re f*", "324 324 72 72 re f*"
        ]);
        AssertCellFills(page.Content, new RgbColor(205, 211, 222), ["144 372 72 48 re f*"]);
        AssertCellFills(page.Content, new RgbColor(232, 234, 239), ["144 324 72 48 re f*"]);
        AssertCellFills(page.Content, new RgbColor(39, 80, 121), ["504 324 108 72 re f*"]);

        PdfExtGStateResource translucent = page.ExtGStates.Single(state => state.FillAlpha == 0.4d && state.StrokeAlpha == 1d);
        string content = page.Content.Replace("\r\n", "\n", StringComparison.Ordinal);
        TestAssert.Contains($"q\n/{translucent.ResourceName} gs\n0.2 0.4 0.6 rg\n324 324 72 72 re f*\nQ", content);
        var textPaint = ReadCellTextPaint(page);
        TestAssert.Equal("A B C D D1 D2 E F G H H1 H2 H3 I L1 L2 L3 L4",
            string.Join(" ", textPaint.Keys.Order(StringComparer.Ordinal)));
        TestAssert.Equal("1 g", textPaint["D1"]);
        TestAssert.Equal("1 g", textPaint["D2"]);
    }

    public static void PptxSyntheticTableStyleDarkStyle1Accent6RendersWhiteBodyText()
    {
        PdfPage page = RenderDarkStyleAccent6Table("""firstRow="1" bandRow="1" """,
            ["HDR"], ["BOD1"], ["BOD2"], ["BOD3"]);
        var textPaint = ReadCellTextPaint(page);
        TestAssert.Equal(4, textPaint.Count);
        foreach (string label in new[] { "HDR", "BOD1", "BOD2", "BOD3" })
            TestAssert.Equal("1 g", textPaint[label]);
    }

    public static void PptxSyntheticTableStyleDarkStyle1Accent6RendersLinearColumnShades()
    {
        PdfPage page = RenderDarkStyleAccent6Table("""firstCol="1" lastCol="1" """,
            ["T1", "T2", "T3"], ["T4", "T5", "T6"]);
        var shade = new RgbColor(39, 80, 121);
        string[] outerCells = ["72 420 72 48 re f*", "216 420 72 48 re f*", "72 372 72 48 re f*", "216 372 72 48 re f*"];
        AssertCellFills(page.Content, shade, outerCells);

        // Exchange the first row's middle and right colors while keeping the
        // number of rectangles in each color exactly the same.
        string separator = Environment.NewLine;
        string medium = "0.2 0.4 0.6 rg" + separator;
        string dark = "0.153 0.314 0.475 rg" + separator;
        string middleCell = "144 420 72 48 re f*";
        string rightCell = outerCells[1];
        TestAssert.Contains(medium + middleCell, page.Content);
        TestAssert.Contains(dark + rightCell, page.Content);
        string swapped = page.Content.Replace(medium + middleCell, dark + middleCell, StringComparison.Ordinal)
            .Replace(dark + rightCell, medium + rightCell, StringComparison.Ordinal);
        TestAssert.Throws<InvalidOperationException>(() => AssertCellFills(swapped, shade, outerCells));
    }

    public static void PptxSyntheticTableStyleDarkStyle1Accent6RendersShadedLastRow()
    {
        PdfPage page = RenderDarkStyleAccent6Table("""lastRow="1" """,
            ["U1", "U2"], ["U3", "U4"], ["L1", "L2"]);
        AssertCellFills(page.Content, new RgbColor(30, 65, 100), ["72 324 72 48 re f*", "144 324 72 48 re f*"]);
    }

    private static void AssertCellFills(string content, RgbColor color, string[] expected)
    {
        var paths = new List<string>();
        RgbColor[] colors = PptxChartPaletteTests.ReadColoredPaints(content, paths.Add).ToArray();
        var actual = paths.Where((path, index) => colors[index] == color &&
            path.EndsWith(" re f*", StringComparison.Ordinal)).Order(StringComparer.Ordinal);
        TestAssert.Equal(string.Join(", ", expected.Order(StringComparer.Ordinal)), string.Join(", ", actual));
    }

    private static Dictionary<string, string> ReadCellTextPaint(PdfPage page) =>
        Regex.Matches(page.Content, @"(?ms)^BT\r?\n(?<fill>[^\r\n]+)\r?\n.*?^ET\r?$")
            .ToDictionary(block => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(
                new PdfPage(page.Width, page.Height, block.Value, page.Fonts)).Select(show => show.Text)),
                block => block.Groups["fill"].Value, StringComparer.Ordinal);

    private static PdfPage RenderDarkStyleAccent6Table(string tableFlags, params string[][] rows)
    {
        int columns = rows[0].Length;
        int columnWidth = columns == 1 ? 1371600 : 914400;
        const int rowHeight = 609600;
        string gridColumn = FormattableString.Invariant($"""<a:gridCol w="{columnWidth}"/>""");
        string grid = string.Concat(Enumerable.Repeat(gridColumn, columns));
        var tableRows = new StringBuilder();
        foreach (string[] row in rows)
        {
            tableRows.Append(FormattableString.Invariant($"""<a:tr h="{rowHeight}">"""));
            foreach (string label in row)
            {
                tableRows.Append($"""
                    <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>{label}</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                    """);
            }
            tableRows.Append("</a:tr>");
        }

        var entries = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes().Replace("</Types>",
                """<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>""",
                StringComparison.Ordinal),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship().Replace("</Relationships>", """
                <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>
                """, StringComparison.Ordinal),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/theme/theme1.xml"] = """
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="TableTheme">
                  <a:themeElements>
                    <a:clrScheme name="TableTheme">
                      <a:dk1><a:srgbClr val="000000"/></a:dk1>
                      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                      <a:accent6><a:srgbClr val="336699"/></a:accent6>
                    </a:clrScheme>
                    <a:fontScheme name="TableTheme"><a:majorFont/><a:minorFont/></a:fontScheme>
                  </a:themeElements>
                </a:theme>
                """,
            ["ppt/slides/slide1.xml"] = FormattableString.Invariant($$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree><p:graphicFrame>
                    <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="{{columnWidth * columns}}" cy="{{rowHeight * rows.Length}}"/></p:xfrm>
                    <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                      <a:tblPr {{tableFlags}}><a:tableStyleId>{AF606853-7671-496A-8E4F-DF71F8EC918B}</a:tableStyleId></a:tblPr>
                      <a:tblGrid>{{grid}}</a:tblGrid>
                      {{tableRows}}
                    </a:tbl></a:graphicData></a:graphic>
                  </p:graphicFrame></p:spTree></p:cSld>
                </p:sld>
                """)
        };

        using var input = TestFixtures.CreateZipPackage(entries);
        using var package = OoxPackage.Open(input, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
            .ToBlockingEnumerable().Single();
    }

    public static void PptxSyntheticTableWrapsCellTextToColumnWidth()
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
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="914400"/></a:tblGrid>
                        <a:tr h="914400">
                          <a:tc>
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Alpha Beta Gamma</a:t></a:r></a:p></a:txBody>
                            <a:tcPr/>
                          </a:tc>
                        </a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        int lineStarts = Regex.Matches(pdf, $@"1 0 0 1 {Regex.Escape(PptxTests.FormatPdfNumber(79.2d))} [0-9.]+ Tm").Count;
        TestAssert.True(lineStarts >= 2, "Expected narrow table-cell text to wrap onto multiple lines at the cell text inset.");
        TestAssert.Contains("72 396 72 72 re W* n", pdf);
        TestAssert.DoesNotContain("79.2 396 57.6 72 re W* n", pdf);
    }

    public static void PptxSyntheticTableKeepsSlide6HeaderOnOneLine()
    {
        PdfPage page = RenderCambriaMathTable("""
            <?xml version="1.0" encoding="UTF-8"?>
            <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:cSld><p:spTree>
                <p:graphicFrame>
                  <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="2453469" cy="700198"/></p:xfrm>
                  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                    <a:tblGrid><a:gridCol w="2453469"/></a:tblGrid>
                    <a:tr h="700198">
                      <a:tc>
                        <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="1200" b="1"><a:latin typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/><a:ea typeface="Cambria Math" panose="02040503050406030204" pitchFamily="18" charset="0"/></a:rPr><a:t>Recurring decision Lokad automates</a:t></a:r></a:p></a:txBody>
                        <a:tcPr marL="46789" marR="46789" marT="23394" marB="23394" anchor="ctr"/>
                      </a:tc>
                    </a:tr>
                  </a:tbl></a:graphicData></a:graphic>
                </p:graphicFrame>
              </p:spTree></p:cSld>
            </p:sld>
            """);

        var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false, honorActualText: false).ToArray();
        TestAssert.Equal(1, shows.Select(show => show.Y).Distinct().Count());
        TestAssert.Equal("Recurring decision Lokad automates", string.Concat(shows.Select(show => show.Text)));
        TestAssert.True(shows.Any(show => show.X == 75.684d),
            "The centered table header should measure and render at the table-cell inset.");
    }

    public static void PptxSyntheticCenteredTableCellUsesOfficeWrapSlack()
    {
        PdfPage page = RenderCambriaMathTable("""
            <?xml version="1.0" encoding="UTF-8"?>
            <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:cSld><p:spTree>
                <p:graphicFrame>
                  <p:xfrm><a:off x="4572000" y="914400"/><a:ext cx="1585000" cy="609600"/></p:xfrm>
                  <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                    <a:tblGrid><a:gridCol w="1585000"/></a:tblGrid>
                    <a:tr h="609600">
                      <a:tc>
                        <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr algn="ctr"><a:buNone/></a:pPr><a:r><a:rPr lang="en-US" sz="1200"><a:latin typeface="Cambria Math"/><a:ea typeface="Cambria Math"/></a:rPr><a:t>Forecasting, Allocation, Planning</a:t></a:r></a:p></a:txBody>
                        <a:tcPr marL="36000" marR="36000" marT="18000" marB="18000" anchor="ctr"/>
                      </a:tc>
                    </a:tr>
                  </a:tbl></a:graphicData></a:graphic>
                </p:graphicFrame>
              </p:spTree></p:cSld>
            </p:sld>
            """);

        string[] lines = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false, honorActualText: false)
            .GroupBy(show => show.Y)
            .OrderByDescending(line => line.Key)
            .Select(line => string.Concat(line.OrderBy(show => show.X).Select(show => show.Text)).TrimEnd())
            .ToArray();
        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal("Forecasting, Allocation,", lines[0]);
        TestAssert.Equal("Planning", lines[1]);
    }

    private static PdfPage RenderCambriaMathTable(string slide)
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = slide
        });
        using var package = OoxPackage.Open(input, default);
        using var resolver = new WindowsFontResolver();
        return new PptxRenderer(resolver)
            .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
            .ToBlockingEnumerable().Single();
    }

    public static void PptxSyntheticTableDistributesSmallPositiveSlackToShortestRows()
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
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="4521200"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="1828800"/></a:tblGrid>
                        <a:tr h="508000">
                          <a:tc>
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>
                            <a:tcPr><a:solidFill><a:srgbClr val="D9EAD3"/></a:solidFill></a:tcPr>
                          </a:tc>
                        </a:tr>
                        <a:tr h="508000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr>
                        <a:tr h="609600"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr>
                        <a:tr h="889000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr>
                        <a:tr h="762000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr>
                        <a:tr h="1168400"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc></a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 425 144 43 re f", pdf);
        TestAssert.DoesNotContain("72 427.314 144 40.686 re f", pdf);
    }

    public static void PptxTableCellLayoutReusesSourceAndTrimsOnlyLeadingEmptyParagraphs()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement emptyParagraph = new(a + "p", new XElement(a + "endParaRPr", new XAttribute("sz", "1200")));
        XElement emptyRunParagraph = new(emptyParagraph);
        emptyRunParagraph.AddFirst(new XElement(a + "r", new XElement(a + "t")));
        var empty = new XElement(a + "txBody", new XElement(a + "bodyPr"), emptyParagraph, emptyParagraph);
        var ordinary = new XElement(a + "txBody", new XElement(a + "bodyPr"),
            new XElement(a + "p", new XElement(a + "r", new XElement(a + "t", "Ordinary text"))), emptyParagraph);
        foreach (XElement source in new[] { ordinary, empty })
        {
            PptxSceneTableCell cell = ReadCell(source);
            TestAssert.True(ReferenceEquals(source, cell.TextBody) && source.Parent?.Name == a + "tc",
                "Ordinary and entirely empty cells should keep their attached source body.");
            TestAssert.Equal(0, cell.LeadingParagraphsToSkip);
        }

        foreach (XElement content in new[]
        {
            new XElement(a + "r", new XElement(a + "t", "Retained text")),
            new XElement(a + "r", new XElement(a + "t", " ")),
            new XElement(a + "fld", new XAttribute("type", "slidenum"), new XElement(a + "t", "3")),
            new XElement(a + "br")
        })
        {
            var first = new XElement(emptyParagraph);
            var second = new XElement(emptyRunParagraph);
            var retained = new XElement(a + "p", content);
            var trailing = new XElement(emptyParagraph);
            var source = new XElement(a + "txBody", new XElement(a + "bodyPr"), first, second, retained, trailing);

            PptxSceneTableCell cell = ReadCell(source);
            TestAssert.Equal(2, cell.LeadingParagraphsToSkip);
            TestAssert.True(ReferenceEquals(source, cell.TextBody) && source.Parent?.Name == a + "tc" &&
                source.Elements(a + "p").SequenceEqual(new[] { first, second, retained, trailing }),
                $"The layout of the {content.Name.LocalName} run must retain its source owner and every authored paragraph.");
        }

        PptxSceneTableCell ReadCell(XElement body) => PptxSceneBuilder.ReadTableCell(
            new XElement(a + "tc", body), PptxTheme.Empty, PptxColorMap.Default, default, 0, 0, 1, 1);
    }

    public static void PptxSyntheticTableIgnoresLeadingEmptyCellParagraph()
    {
        string cambria = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "cambria.ttc");
        if (!File.Exists(cambria))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(cambria))");
        }

        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1585169" cy="481032"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="1585169"/></a:tblGrid>
                        <a:tr h="481032">
                          <a:tc>
                            <a:txBody>
                              <a:bodyPr/><a:lstStyle/>
                              <a:p><a:pPr algn="ctr"/><a:endParaRPr lang="en-US" sz="1200" b="0"><a:latin typeface="Cambria Math"/><a:ea typeface="Cambria Math"/></a:endParaRPr></a:p>
                              <a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1200" b="0"><a:latin typeface="Cambria Math"/><a:ea typeface="Cambria Math"/></a:rPr><a:t>Long-term Scheduling, Production</a:t></a:r></a:p>
                            </a:txBody>
                            <a:tcPr marL="35667" marR="35667" marT="17833" marB="17833" anchor="ctr"/>
                          </a:tc>
                        </a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        };
        byte[] baseline = Render();

        string pdf = Encoding.ASCII.GetString(baseline);
        string[] baselines = Regex.Matches(pdf, @"1 0 0 1 [0-9.]+ (?<y>[0-9.]+) Tm")
            .Select(match => match.Groups["y"].Value)
            .Distinct(StringComparer.Ordinal)
            .ToArray();
        TestAssert.Equal(2, baselines.Length);

        const string slide = "ppt/slides/slide1.xml";
        const string endMark = "<a:endParaRPr ";
        const string emptyRun = """<a:r><a:rPr sz="1200"/><a:t/></a:r>""";
        parts[slide] = parts[slide].Replace(endMark, emptyRun + endMark, StringComparison.Ordinal);
        TestAssert.True(baseline.AsSpan().SequenceEqual(Render()),
            "An empty ordinary run in a leading blank paragraph must preserve the cell's visible text and geometry.");

        byte[] Render()
        {
            using var input = TestFixtures.CreateZipPackage(parts);
            using var output = new MemoryStream();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx });
            return output.ToArray();
        }
    }

    public static void PptxPaddedTableAnchorKeepsTheBottomLabel()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        var parts = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-10-vertical-align.pptx"),
            "ED243F0108902496C8EAB5AD4C8DD9A6A2C4DA05A31E05A45AAC99F1FE2554DF");
        var resolver = new PortableRenderingTests.PinnedResolver();
        PdfPage control = Render();
        XNamespace a = OoxNamespaces.DrawingNamespace;
        PptxInheritanceFixture.Edit(parts, slidePart, source =>
            source.Descendants(a + "tcPr").Single(properties => (string?)properties.Attribute("anchor") == "b")
                .SetAttributeValue("anchor", " \tb\r\n"));
        PdfPage actual = Render();
        TestAssert.Equal(control.Content, actual.Content);
        TestAssert.Equal(3, PortableRenderingTests.ReadPaintedSourceLabel(actual, "Bot").Count);

        PdfPage Render()
        {
            using var input = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(input, resolver);
        }
    }

    public static void PptxSyntheticTableCentersTextByContentHeight()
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
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="0"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="1828800"/></a:tblGrid>
                        <a:tr h="914400">
                          <a:tc>
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Centered</a:t></a:r></a:p></a:txBody>
                            <a:tcPr anchor="ctr" marL="0" marR="0" marT="0" marB="0"/>
                          </a:tc>
                        </a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        string[] matrices = Regex.Matches(pdf, @"1 0 0 1 [0-9.]+ [0-9.]+ Tm")
            .Select(match => match.Value)
            .ToArray();
        TestAssert.True(Regex.IsMatch(pdf, @"1 0 0 1 72 499\.667 Tm"), $"Centered table-cell text should account for its line height before vertical anchoring. Matrices: {string.Join(" | ", matrices)}");
    }

    public static void PptxSyntheticTableStyleBoldContributesToCenteredTextHeight()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        using MemoryStream stream = PptxTests.CreateThemedSlidePackage(
            theme: """
                <?xml version="1.0" encoding="UTF-8"?>
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="TableTheme">
                  <a:themeElements>
                    <a:clrScheme name="TableTheme">
                      <a:dk1><a:srgbClr val="000000"/></a:dk1>
                      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
                      <a:accent6><a:srgbClr val="336699"/></a:accent6>
                    </a:clrScheme>
                    <a:fontScheme name="TableTheme"><a:majorFont/><a:minorFont/></a:fontScheme>
                  </a:themeElements>
                </a:theme>
                """,
            slide: """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="0"/><a:ext cx="1066800" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblPr firstRow="1"><a:tableStyleId>{93296810-A885-4BE3-A3E7-6D5BEEA58F35}</a:tableStyleId></a:tblPr>
                        <a:tblGrid><a:gridCol w="533400"/><a:gridCol w="533400"/></a:tblGrid>
                        <a:tr h="914400">
                          <a:tc>
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1200"><a:latin typeface="Arial"/></a:rPr><a:t>Next up</a:t></a:r></a:p></a:txBody>
                            <a:tcPr anchor="ctr" marL="0" marR="0" marT="0" marB="0"/>
                          </a:tc>
                          <a:tc>
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1200" b="0"><a:latin typeface="Arial"/></a:rPr><a:t>Next up</a:t></a:r></a:p></a:txBody>
                            <a:tcPr anchor="ctr" marL="0" marR="0" marT="0" marB="0"/>
                          </a:tc>
                        </a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """);
        using OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);

        PptxTextGlyphRunSnapshot[] glyphRuns = PptxRenderer.InspectTextGlyphRuns(document, package, 0)
            .Where(run => run.Text.Contains("Next", StringComparison.Ordinal) || run.Text.Contains("up", StringComparison.Ordinal))
            .ToArray();
        PptxTextGlyphRunSnapshot[] styleBoldRuns = glyphRuns.Where(run => run.X < 100d).ToArray();
        PptxTextGlyphRunSnapshot[] directNonBoldRuns = glyphRuns.Where(run => run.X > 100d).ToArray();
        string diagnostics = string.Join(" | ", glyphRuns.Select(run => $"{run.Text}@{run.X:0.###},{run.BaselineY:0.###},w{run.Width:0.###},line{run.LineIndex}"));

        TestAssert.True(styleBoldRuns.Select(run => run.LineIndex).Distinct().Count() == 2, "Expected inherited table-style bold to affect wrapping. Runs: " + diagnostics);
        TestAssert.True(directNonBoldRuns.Select(run => run.LineIndex).Distinct().Count() == 1, "Expected explicit b=\"0\" to keep the comparison cell on one line. Runs: " + diagnostics);
        TestAssert.True(styleBoldRuns.Max(run => run.BaselineY) > directNonBoldRuns.Max(run => run.BaselineY) + 2d, "Expected table-style bold to feed the centered text-height estimate. Runs: " + diagnostics);
    }

    public static void PptxSyntheticTableMergedCellsSuppressInteriorGrid()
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
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="3657600" cy="1828800"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="1828800"/><a:gridCol w="1828800"/></a:tblGrid>
                        <a:tr h="914400">
                          <a:tc gridSpan="2">
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Wide</a:t></a:r></a:p></a:txBody>
                            <a:tcPr><a:solidFill><a:srgbClr val="D9EAD3"/></a:solidFill></a:tcPr>
                          </a:tc>
                          <a:tc hMerge="1"><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr/></a:tc>
                        </a:tr>
                        <a:tr h="914400">
                          <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Left</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                          <a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1400"/><a:t>Right</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc>
                        </a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 396 288 72 re f", pdf);
        TestAssert.Contains("216 396.5 m 216 324 l S", pdf);
        TestAssert.DoesNotContain("216 468.5 m 216 396.5 l S", pdf);
    }

    public static void PptxSyntheticExplicitTableBordersClampAtOuterEdges()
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
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="914400"/><a:gridCol w="914400"/></a:tblGrid>
                        <a:tr h="914400">
                          <a:tc>
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>
                            <a:tcPr>
                              <a:lnL><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnL>
                              <a:lnB><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnB>
                            </a:tcPr>
                          </a:tc>
                          <a:tc>
                            <a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody>
                            <a:tcPr>
                              <a:lnB><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:lnB>
                            </a:tcPr>
                          </a:tc>
                        </a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 396 m 216 396 l S", pdf);
        TestAssert.Contains("72 396 m 72 468 l S", pdf);
        TestAssert.DoesNotContain("71.5 396 m 216.5 396 l S", pdf);
        TestAssert.DoesNotContain("72 395.5 m 72 468.5 l S", pdf);
    }
}
