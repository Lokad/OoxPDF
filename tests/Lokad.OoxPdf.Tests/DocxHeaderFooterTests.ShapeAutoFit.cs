using System.Globalization;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxHeaderFooterTests
{
    public static void DocxFixedCellTextBoxesPaintAtTheirOwnColumnOffsets()
    {
        var left = new DocxParagraphDrawingOwner();
        var right = new DocxParagraphDrawingOwner();
        var page = new DocxParagraphDrawingOwner();
        var table = new DocxTable("fixed", [150d, 150d, 150d],
            [new DocxTableRow([Cell("LEFTANCHOR", left), Cell("RIGHTANCHOR", right), Cell("PAGEANCHOR", page)], null)])
        {
            PreferredWidthPoints = 450d,
            PreferredWidthValue = "9000",
            PreferredWidthType = "dxa"
        };
        var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]) with
        {
            PageWidthPoints = 612d,
            FloatingDrawings = [Box("LEFTBOX", left, "column", 6), Box("RIGHTBOX", right, "column", 6), Box("PAGEBOX", page, "page", 430)]
        };

        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            var rendered = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            var labels = PortableRenderingTests.ReadPaintedSourceLabels(rendered,
                ["LEFTANCHOR", "RIGHTANCHOR", "LEFTBOX", "RIGHTBOX", "PAGEBOX"]);
            Close(labels[0][0].Origin.X + 6d, labels[2][0].Origin.X);
            Close(labels[1][0].Origin.X + 6d, labels[3][0].Origin.X);
            Close(150d, labels[3][0].Origin.X - labels[2][0].Origin.X);
            Close(labels[2][0].Origin.Y, labels[3][0].Origin.Y);
            Close(430d, labels[4][0].Origin.X);
        }

        static DocxTableCell Cell(string text, DocxParagraphDrawingOwner owner) => new(
            [DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d) with { DrawingOwners = [owner] }],
            null, null, null, null, [], DocxTableCellMargins.Empty with { LeftPoints = 8d, RightPoints = 8d });

        static DocxFloatingDrawing Box(string text, DocxParagraphDrawingOwner owner, string reference, int offset) =>
            DocxTests.CreateFloatingTextBoxDrawing([new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d))]) with
            {
                ParagraphOwner = owner,
                HasFixedTextBoxFlowClip = true,
                HorizontalRelativeFromValue = reference,
                HorizontalOffsetValue = (offset * 12700).ToString(CultureInfo.InvariantCulture),
                VerticalRelativeFromValue = "paragraph",
                VerticalOffsetValue = "203200",
                TextBoxInsetLeftValue = "0",
                TextBoxInsetRightValue = "0"
            };

        static void Close(double expected, double observed) => TestAssert.True(Math.Abs(expected - observed) < .004d,
            $"Expected {expected}pt, observed {observed}pt.");
    }

    public static void DocxParagraphRelativeNoWrapTextBoxUsesMeasuredBeforeSpacing()
    {
        const string owner = "Owner label", box = "Box label", body = "Body label";
        const int before = 25, offset = 100;
        foreach (bool header in new[] { false, true })
        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            PdfPage zero = Paint(0, "paragraph", offset);
            PdfPage spaced = Paint(before, "paragraph", offset);
            PdfPage pageReference = Paint(before, "page", (header ? 36 : 90) + offset);
            AssertSamePaint(zero, spaced, box);
            AssertSamePaint(pageReference, spaced, box);
            AssertSamePaint(pageReference, spaced, owner);
            AssertSamePaint(pageReference, spaced, body);
            TestAssert.Equal((double)before, Math.Round(Y(zero, owner) - Y(spaced, owner), 3));
            TestAssert.Equal(header ? 0d : before, Math.Round(Y(zero, body) - Y(spaced, body), 3));

            // A line-relative ruler continues to use the line after spacing.
            PdfPage lineZero = Paint(0, "line", offset);
            PdfPage lineBefore = Paint(before, "line", offset);
            TestAssert.Equal((double)before, Math.Round(Y(lineZero, box) - Y(lineBefore, box), 3));

            PdfPage Paint(int openingSpace, string verticalReference, int y)
            {
                string anchor = $$"""
                    <w:r><w:drawing>
                      <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1"
                          behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                        <wp:simplePos x="0" y="0"/>
                        <wp:positionH relativeFrom="margin"><wp:posOffset>1905000</wp:posOffset></wp:positionH>
                        <wp:positionV relativeFrom="{{verticalReference}}"><wp:posOffset>{{y * 12700}}</wp:posOffset></wp:positionV>
                        <wp:extent cx="1270000" cy="381000"/><wp:wrapNone/><wp:docPr id="1" name="Text box"/>
                        <a:graphic><a:graphicData uri="{{WordprocessingShapeNamespace}}"><wps:wsp>
                          <wps:cNvSpPr txBox="1"/><wps:spPr>
                            <a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="381000"/></a:xfrm>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>
                          </wps:spPr>
                          <wps:txbx><w:txbxContent>{{Paragraph(box)}}</w:txbxContent></wps:txbx>
                          <wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="t"><a:noAutofit/></wps:bodyPr>
                        </wps:wsp></a:graphicData></a:graphic>
                      </wp:anchor>
                    </w:drawing></w:r>
                    """;
                string owningParagraph = Paragraph(owner, openingSpace * 20, anchor);
                string namespaces = $"""xmlns:w="{WordprocessingNamespace}" xmlns:r="{RelationshipsNamespace}" xmlns:wp="{WordprocessingDrawingNamespace}" xmlns:a="{DrawingNamespace}" xmlns:wps="{WordprocessingShapeNamespace}" """;
                string headerReference = header ? """<w:headerReference w:type="default" r:id="header"/>""" : "";
                var parts = new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = $$"""
                        <w:document {{namespaces}}><w:body>{{(header ? "" : owningParagraph)}}{{Paragraph(body)}}
                          <w:sectPr>{{headerReference}}
                            <w:pgSz w:w="12240" w:h="15840"/>
                            <w:pgMar w:top="1800" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>
                          </w:sectPr>
                        </w:body></w:document>
                        """
                };
                if (header)
                {
                    const string headerType = """<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>""";
                    parts["[Content_Types].xml"] = parts["[Content_Types].xml"].Replace("</Types>", headerType + "</Types>", StringComparison.Ordinal);
                    parts["word/_rels/document.xml.rels"] = $"""
                        <Relationships xmlns="{PackageRelationshipsNamespace}">
                          <Relationship Id="header" Type="{RelationshipsNamespace}/header" Target="header1.xml"/>
                        </Relationships>
                        """;
                    parts["word/header1.xml"] = $"<w:hdr {namespaces}>{owningParagraph}</w:hdr>";
                }
                using var input = TestFixtures.CreateZipPackage(parts);
                return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().Single();
            }
        }

        static string Paragraph(string label, int beforeTwips = 0, string anchor = "") => $"""
            <w:p><w:pPr><w:spacing w:before="{beforeTwips}" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>
              {anchor}<w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/>
                <w:sz w:val="20"/></w:rPr><w:t>{label}</w:t></w:r>
            </w:p>
            """;

        static double Y(PdfPage page, string label) => PortableRenderingTests.ReadPaintedSourceLabel(page, label)[0].Origin.Y;
        static void AssertSamePaint(PdfPage expected, PdfPage actual, string label) =>
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(expected, label)
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(actual, label)),
                "The ruler control retains all glyph origins and ink for " + label);
    }

    public static void DocxFloatingHeaderTextBoxShapeAutoFitGrowsMeasuredClip()
    {
        const string noFit = "noAutofit", shapeFit = "spAutoFit";
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage fixedBox = Render(noFit);
        PdfPage fittedBox = Render(shapeFit);
        var fixedGlyphs = DocxCommentsTests.ReadEmbeddedGlyphTextShows(fixedBox, usePageCoordinates: true).ToArray();
        var fittedGlyphs = DocxCommentsTests.ReadEmbeddedGlyphTextShows(fittedBox, usePageCoordinates: true).ToArray();
        TestAssert.True(fixedGlyphs.Select(g => (g.Text, g.X, g.Y, g.Size))
                .SequenceEqual(fittedGlyphs.Select(g => (g.Text, g.X, g.Y, g.Size))),
            "Shape growth keeps the header box text and body paragraph positions.");
        TestAssert.True(fittedGlyphs.Any(g => g.Text.Trim() == "BODYCONTROL"), "The body control remains in the output.");

        PdfRectangle fixedClip = ReadBoxClip(fixedBox);
        PdfRectangle fittedClip = ReadBoxClip(fittedBox);
        TestAssert.Equal(fixedClip.X, fittedClip.X);
        TestAssert.Equal(fixedClip.Width, fittedClip.Width);
        TestAssert.True(Math.Abs(fixedClip.Y + fixedClip.Height - fittedClip.Y - fittedClip.Height) < 0.001d &&
            fittedClip.Height > fixedClip.Height, "Shape AutoFit grows the clip below the same top edge.");
        var third = fittedGlyphs.Single(g => g.Text.Trim() == "HEADERTHIRD");
        var inkFont = third.Font.Font;
        double scale = third.Size / inkFont.UnitsPerEm;
        foreach (char character in third.Text.Trim().Where(c => !char.IsWhiteSpace(c)))
        {
            TestAssert.True(inkFont.TryGetGlyphBounds(inkFont.MapCodePoint(character), out var bounds),
                "Every character of the third line has a measured outline.");
            TestAssert.True(third.Y + bounds.YMax * scale < fixedClip.Y &&
                third.Y + bounds.YMin * scale >= fittedClip.Y &&
                third.Y + bounds.YMax * scale <= fittedClip.Y + fittedClip.Height,
                "The third line's ink is outside the saved clip and inside the grown clip.");
        }
        TestAssert.Equal(Render(noFit, height: 100).Content, Render(shapeFit, height: 100).Content);
        TestAssert.Equal(Render(noFit, wrap: "wrapTopAndBottom").Content,
            Render(shapeFit, wrap: "wrapTopAndBottom").Content);
        TestAssert.Equal(Render(noFit, textWrap: "none").Content, Render(shapeFit, textWrap: "none").Content);

        PdfPage omittedAfter = Render(shapeFit, after: null, omitTerminalAfter: true);
        PdfPage explicitZero = Render(shapeFit, omitTerminalAfter: true);
        PdfPage inheritedAfter = Render(shapeFit, after: null, inheritedAfter: 120, omitTerminalAfter: true);
        TestAssert.Equal(explicitZero.Content, omittedAfter.Content);
        double[] omittedBaselines = HeaderBaselines(omittedAfter);
        double[] inheritedBaselines = HeaderBaselines(inheritedAfter);
        TestAssert.Equal(omittedBaselines[0], inheritedBaselines[0]);
        TestAssert.True(Math.Abs(omittedBaselines[0] - omittedBaselines[1] - 20d) < .001d &&
            Math.Abs(inheritedBaselines[0] - inheritedBaselines[1] - 26d) < .001d,
            "An absent after side gives the exact 20-point paragraph pitch. The inherited 6 points retain their gap.");
        TestAssert.Equal(8d, ReadBoxClip(omittedAfter).Height - fittedClip.Height);

        PdfPage Render(string fit, int height = 30, string wrap = "wrapNone", string? textWrap = null,
            int? after = 0, int? inheritedAfter = null, bool omitTerminalAfter = false)
        {
            string contentTypes = TestFixtures.DocxContentTypes.Replace("</Types>",
                "<Override PartName=\"/word/header1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/></Types>",
                StringComparison.Ordinal);
            const string stylesType = "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>";
            string stylesRelationship = inheritedAfter is null ? string.Empty :
                $"<Relationship Id=\"rIdStyles\" Type=\"{RelationshipsNamespace}/styles\" Target=\"styles.xml\"/>";
            if (inheritedAfter is not null)
                contentTypes = contentTypes.Replace("</Types>", stylesType + "</Types>", StringComparison.Ordinal);
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = contentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = $$"""
                    <Relationships xmlns="{{PackageRelationshipsNamespace}}">
                      <Relationship Id="rIdHeader" Type="{{RelationshipsNamespace}}/header" Target="header1.xml"/>
                      {{stylesRelationship}}
                    </Relationships>
                    """,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{WordprocessingNamespace}}" xmlns:r="{{RelationshipsNamespace}}"><w:body>
                      <w:p><w:r><w:t>BODYCONTROL</w:t></w:r></w:p><w:sectPr>
                        <w:headerReference w:type="default" r:id="rIdHeader"/>
                        <w:pgSz w:w="12240" w:h="15840"/>
                        <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="200" w:footer="720"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """,
                ["word/header1.xml"] = $$"""
                    <w:hdr xmlns:w="{{WordprocessingNamespace}}" xmlns:wp="{{WordprocessingDrawingNamespace}}"
                        xmlns:a="{{DrawingNamespace}}" xmlns:wps="{{WordprocessingShapeNamespace}}">
                      <w:p><w:r><w:drawing>
                        <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1"
                            behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                          <wp:simplePos x="0" y="0"/>
                          <wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>
                          <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
                          <wp:extent cx="2540000" cy="{{height * 12700}}"/><wp:{{wrap}}/><wp:docPr id="1" name="Text box"/>
                          <a:graphic><a:graphicData uri="{{WordprocessingShapeNamespace}}"><wps:wsp>
                            <wps:cNvSpPr txBox="1"/><wps:spPr>
                              <a:xfrm><a:off x="0" y="0"/><a:ext cx="2540000" cy="{{height * 12700}}"/></a:xfrm>
                              <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                            </wps:spPr>
                            <wps:txbx><w:txbxContent>{{Paragraph("HEADERFIRST", after)}}{{Paragraph("HEADERSECOND", after)}}{{Paragraph("HEADERTHIRD", omitTerminalAfter ? null : after)}}</w:txbxContent></wps:txbx>
                            <wps:bodyPr lIns="0" tIns="25400" rIns="0" bIns="38100"{{TextWrapAttribute(textWrap)}}><a:{{fit}}/></wps:bodyPr>
                          </wps:wsp></a:graphicData></a:graphic>
                        </wp:anchor>
                      </w:drawing></w:r></w:p>
                    </w:hdr>
                    """
            };
            if (inheritedAfter is not null)
                parts["word/styles.xml"] = $$"""
                    <w:styles xmlns:w="{{WordprocessingNamespace}}">
                      <w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="{{inheritedAfter}}"/></w:pPr></w:pPrDefault></w:docDefaults>
                    </w:styles>
                    """;
            using var input = TestFixtures.CreateZipPackage(parts);
            DocxDocument doc = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
            return renderer.RenderPagesAsync(doc, null, default).ToBlockingEnumerable().Single();
        }

        static string TextWrapAttribute(string? wrap) => wrap is null ? string.Empty : $" wrap=\"{wrap}\"";

        static string Paragraph(string text, int? after)
        {
            string afterAttribute = after is null ? string.Empty : $" w:after=\"{after}\"";
            return $"<w:p><w:pPr><w:spacing w:before=\"0\" w:line=\"400\" w:lineRule=\"exact\"{afterAttribute}/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        }

        static double[] HeaderBaselines(PdfPage page) => PortableRenderingTests.ReadPaintedSourceLabels(
                page, ["HEADERFIRST", "HEADERSECOND", "HEADERTHIRD"])
            .Select(label => (double)label[0].Origin.Y).ToArray();

        static PdfRectangle ReadBoxClip(PdfPage page) => DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
            .Select(frame => frame.Clip).Where(clip => Math.Abs(clip.Width - 200d) < 0.001d).Distinct().Single();
    }

    public static void DocxFloatingBodyTextBoxShapeAutoFitKeepsBodyLabelUncovered()
    {
        const string boxLabel = "BOXCONTROL", bodyLabel = "BODYCONTROL";
        DocxParagraphElement Paragraph(string label) => new(DocxTests.CreateDocxLayoutParagraph(label, 10d, 20d));
        var drawing = DocxTests.CreateFloatingTextBoxDrawing([Paragraph(boxLabel)]) with
        {
            HorizontalOffsetValue = "127000",
            VerticalRelativeFromValue = "paragraph",
            VerticalOffsetValue = "0",
            TextBoxBackingFill = (new(255, 255, 255), 1d),
            TextBoxInsetLeftValue = "0",
            TextBoxInsetRightValue = "0"
        };

        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            PdfPage fixedBox = Render(false, 108);
            PdfPage fittedBox = Render(true, 108);
            PdfRectangle fixedFill = ReadBoxBacking(fixedBox);
            PdfRectangle fittedFill = ReadBoxBacking(fittedBox);
            TestAssert.Equal(fixedFill.X, fittedFill.X);
            TestAssert.Equal(fixedFill.Width, fittedFill.Width);
            TestAssert.True(Math.Abs(fixedFill.Y + fixedFill.Height - fittedFill.Y - fittedFill.Height) < .002d,
                "The saved and fitted frames share their top edge.");
            TestAssert.Equal(fittedFill, ReadBoxBacking(Render(true, 8)));

            string[] labels = [boxLabel, bodyLabel];
            var fixedInk = PortableRenderingTests.ReadPaintedSourceLabels(fixedBox, labels);
            var fittedInk = PortableRenderingTests.ReadPaintedSourceLabels(fittedBox, labels);
            TestAssert.True(fixedInk[0].SequenceEqual(fittedInk[0]) && fixedInk[1].SequenceEqual(fittedInk[1]),
                "Resizing the frame preserves both labels and their placement.");
            foreach (var glyph in fittedInk[1])
            {
                var ink = glyph.Ink;
                TestAssert.True(ink.X >= fixedFill.X && ink.X + ink.Width <= fixedFill.X + fixedFill.Width &&
                    ink.Y >= fixedFill.Y && ink.Y + ink.Height < fittedFill.Y,
                    "The shorter opaque backing clears the body label that the saved backing covers.");
            }

            PdfPage Render(bool shapeAutoFit, int height)
            {
                var document = DocxTests.CreateLayoutTestDocument(
                    [Paragraph("Anchor"), Paragraph("Intermediate text"), Paragraph(bodyLabel)]) with
                {
                    FloatingDrawings = [drawing with
                    {
                        ExtentCyValue = (height * 12700).ToString(CultureInfo.InvariantCulture),
                        UsesTextBoxShapeAutoFit = shapeAutoFit
                    }]
                };
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxSquareCellTextBoxShapeAutoFitKeepsLowerCellLabelUncovered()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            PdfPage fixedBox = Render("noAutofit", horizontalOffset: 122, horizontalReference: "page");
            PdfPage fittedBox = Render("spAutoFit");
            PdfRectangle fixedFill = ReadBoxBacking(fixedBox);
            PdfRectangle fittedFill = ReadBoxBacking(fittedBox);
            TestAssert.Equal(122d, fittedFill.X); // (612pt paper − 400pt table) / 2 + 16pt cell padding.
            PdfRectangle offsetFill = ReadBoxBacking(Render("spAutoFit", horizontalOffset: 12));
            TestAssert.Equal(fittedFill with { X = 134d }, offsetFill);
            TestAssert.Equal(84d, ReadBoxBacking(Render("spAutoFit", horizontalOffset: 12, layoutInCell: false)).X);
            TestAssert.Equal(272d, ReadBoxBacking(Render("spAutoFit", horizontalOffset: 200)).X);
            TestAssert.Equal(fixedFill.X, fittedFill.X);
            TestAssert.Equal(fixedFill.Width, fittedFill.Width);
            TestAssert.True(Math.Abs(fixedFill.Y + fixedFill.Height - fittedFill.Y - fittedFill.Height) < .002d &&
                fixedFill.Height - fittedFill.Height > 50d,
                "The square cell box takes the measured height below the same top at the same width.");

            string[] labels = ["LOWERLABEL", "BOXCONTROL", "ANCHORLABEL", "UPPERLABEL", "MIDDLELABEL", "AFTERTABLE"];
            var fixedGlyphs = PortableRenderingTests.ReadPaintedSourceLabels(fixedBox, labels);
            var fittedGlyphs = PortableRenderingTests.ReadPaintedSourceLabels(fittedBox, labels);
            for (int i = 0; i < labels.Length; i++)
                TestAssert.True(fixedGlyphs[i].SequenceEqual(fittedGlyphs[i]),
                    "Fitting the box leaves every label's complete glyph ink in its original position.");
            foreach (var glyph in fittedGlyphs[0])
            {
                var ink = glyph.Ink;
                TestAssert.True(ink.X >= fixedFill.X && ink.X + ink.Width <= fixedFill.X + fixedFill.Width &&
                    ink.Y > fixedFill.Y && ink.Y + ink.Height < fittedFill.Y,
                    "The resized opaque backing clears the glyph ink that the fixed backing covers.");
            }

            var wrappedBox = Render("spAutoFit", boxWidth: 120, boxText: "BOXCONTROL SECONDLINE");
            var wrappedFixed = Render("noAutofit", horizontalOffset: 122, horizontalReference: "page",
                boxWidth: 120, boxText: "BOXCONTROL SECONDLINE");
            PdfRectangle wrappedFill = ReadBoxBacking(wrappedBox);
            PdfRectangle wrappedFixedFill = ReadBoxBacking(wrappedFixed);
            TestAssert.Equal(fittedFill.Height + 20d, wrappedFill.Height);
            TestAssert.Equal(wrappedFixedFill.X, wrappedFill.X);
            TestAssert.Equal(wrappedFixedFill.Width, wrappedFill.Width);
            TestAssert.True(Math.Abs(wrappedFixedFill.Y + wrappedFixedFill.Height - wrappedFill.Y - wrappedFill.Height) < .002d,
                "The wrapped box keeps the fixed-height box's top edge.");
            var wrappedLabels = PortableRenderingTests.ReadPaintedSourceLabels(wrappedBox, ["BOXCONTROL", "SECONDLINE", "LOWERLABEL"]);
            TestAssert.True(wrappedLabels[0][0].Ink.Y > wrappedLabels[1][0].Ink.Y &&
                wrappedLabels[1].All(glyph => glyph.Ink.Y > wrappedFill.Y) &&
                wrappedLabels[2].All(glyph => glyph.Ink.Y + glyph.Ink.Height < wrappedFill.Y),
                "Both wrapped lines fit the backing and the lower cell label remains clear.");
            TestAssert.Equal(Render("noAutofit", textWrap: "none").Content,
                Render("spAutoFit", textWrap: "none").Content);

            PdfRectangle drawingOnlyTop = ReadBoxBacking(Render("spAutoFit", anchorOnly: true, cellAlignment: "top"));
            PdfRectangle drawingOnlyCentered = ReadBoxBacking(Render("spAutoFit", anchorOnly: true, cellAlignment: "center"));
            TestAssert.Equal(drawingOnlyTop, drawingOnlyCentered);
            PdfRectangle topText = ReadBoxBacking(Render("spAutoFit", cellAlignment: "top"));
            PdfRectangle centeredText = ReadBoxBacking(Render("spAutoFit", cellAlignment: "center"));
            TestAssert.True(centeredText.Y < topText.Y - 1d,
                "A floating box with inline cell content keeps the centered paragraph origin.");
            PdfRectangle centeredOutsideCell = ReadBoxBacking(Render("spAutoFit", anchorOnly: true,
                cellAlignment: "center", layoutInCell: false));
            TestAssert.True(centeredOutsideCell.Y < drawingOnlyCentered.Y - 1d,
                "The cell-owned fallback does not move a box outside that ownership rule.");

            var merged = RenderMerged(12);
            var greaterDistance = RenderMerged(18);
            var mergedBox = ReadBoxBacking(merged);
            TestAssert.Equal(mergedBox, ReadBoxBacking(greaterDistance));
            var belowMerge = PortableRenderingTests.ReadPaintedSourceLabels(merged, ["BELOWMERGE"])[0];
            var belowGreaterDistance = PortableRenderingTests.ReadPaintedSourceLabels(greaterDistance, ["BELOWMERGE"])[0];
            TestAssert.True(belowMerge.All(glyph => glyph.Ink.Y + glyph.Ink.Height <= mergedBox.Y - 12d),
                "The complete merged span reserves the fitted box and its bottom wrap distance before the next row.");
            TestAssert.True(Math.Abs(belowMerge[0].Origin.Y - belowGreaterDistance[0].Origin.Y - 6d) < .002d,
                "Only the following row moves when the bottom wrap distance increases.");
            TestAssert.Equal(RenderMerged(12, inCell: false).Content, RenderMerged(18, inCell: false).Content);
            TestAssert.Equal(RenderMerged(12, fixedTerminal: true).Content, RenderMerged(18, fixedTerminal: true).Content);
            TestAssert.Equal(RenderMerged(590).Content, RenderMerged(596).Content);

            PdfPage RenderMerged(int bottomDistance, bool inCell = true, bool fixedTerminal = false) =>
                Render("spAutoFit", layoutInCell: inCell, anchorOnly: true, boxWidth: 120, boxText: "BOXCONTROL SECONDLINE",
                    merged: true, bottomDistance: bottomDistance, fixedTerminal: fixedTerminal);

            PdfPage Render(string fit, string textWrap = "square", int horizontalOffset = 0,
                bool layoutInCell = true, string horizontalReference = "column", bool anchorOnly = false,
                string? cellAlignment = null, int boxWidth = 200, string boxText = "BOXCONTROL",
                bool merged = false, int bottomDistance = 0, bool fixedTerminal = false)
            {
                string minimumHeight = cellAlignment is null ? "" : """<w:trPr><w:trHeight w:val="3200" w:hRule="atLeast"/></w:trPr>""";
                string verticalAlignment = cellAlignment is null ? "" : $"<w:vAlign w:val=\"{cellAlignment}\"/>";
                string terminalHeight = fixedTerminal ? """<w:trPr><w:trHeight w:val="400" w:hRule="exact"/></w:trPr>""" : "";
                string mergedRows = merged ? $"""
                    <w:tr>{terminalHeight}<w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc></w:tr>
                    <w:tr><w:tc>{Paragraph("BELOWMERGE")}</w:tc></w:tr>
                    """ : "";
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="{{WordprocessingNamespace}}" xmlns:wp="{{WordprocessingDrawingNamespace}}"
                            xmlns:a="{{DrawingNamespace}}" xmlns:wps="{{WordprocessingShapeNamespace}}">
                          <w:body>
                            <w:tbl>
                              <w:tblPr><w:tblW w:w="8000" w:type="dxa"/><w:jc w:val="center"/><w:tblLayout w:type="fixed"/></w:tblPr>
                              <w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid>
                              <w:tr>{{minimumHeight}}<w:tc><w:tcPr><w:tcW w:w="8000" w:type="dxa"/>
                                <w:tcMar><w:left w:w="320" w:type="dxa"/></w:tcMar>
                                {{verticalAlignment}}{{(merged ? """<w:vMerge w:val="restart"/>""" : "")}}
                              </w:tcPr>
                                <w:p><w:r><w:drawing>
                                  <wp:anchor distT="0" distB="{{bottomDistance * 12700}}" distL="0" distR="0" simplePos="0" relativeHeight="1"
                                      behindDoc="0" locked="0" layoutInCell="{{(layoutInCell ? 1 : 0)}}" allowOverlap="1">
                                    <wp:simplePos x="0" y="0"/>
                                    <wp:positionH relativeFrom="{{horizontalReference}}"><wp:posOffset>{{horizontalOffset * 12700}}</wp:posOffset></wp:positionH>
                                    <wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>
                                    <wp:extent cx="{{boxWidth * 12700}}" cy="1397000"/><wp:wrapSquare wrapText="bothSides"/>
                                    <wp:docPr id="1" name="Square cell box"/>
                                    <a:graphic><a:graphicData uri="{{WordprocessingShapeNamespace}}"><wps:wsp>
                                      <wps:cNvSpPr txBox="1"/><wps:spPr>
                                        <a:xfrm><a:off x="0" y="0"/><a:ext cx="{{boxWidth * 12700}}" cy="1397000"/></a:xfrm>
                                        <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                                        <a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln><a:noFill/></a:ln>
                                      </wps:spPr>
                                      <wps:txbx><w:txbxContent>{{Paragraph(boxText)}}</w:txbxContent></wps:txbx>
                                      <wps:bodyPr wrap="{{textWrap}}" lIns="63500" tIns="38100" rIns="63500" bIns="38100"><a:{{fit}}/></wps:bodyPr>
                                    </wps:wsp></a:graphicData></a:graphic>
                                  </wp:anchor>
                                </w:drawing>{{(anchorOnly ? "" : "<w:t>ANCHORLABEL</w:t>")}}</w:r></w:p>
                                {{(anchorOnly ? "" : Paragraph("UPPERLABEL") + Paragraph("MIDDLELABEL") + Paragraph("LOWERLABEL"))}}
                              </w:tc></w:tr>
                              {{mergedRows}}
                            </w:tbl>
                            {{Paragraph("AFTERTABLE")}}
                            <w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
                              <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
                            </w:sectPr>
                          </w:body>
                        </w:document>
                        """
                });
                DocxDocument doc = DocxTests.ReadDocx(input, mode);
                return renderer.RenderPagesAsync(doc, null, default).ToBlockingEnumerable().Single();
            }
        }

        static string Paragraph(string text) =>
            $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

    }

    static PdfRectangle ReadBoxBacking(PdfPage page)
    {
        string fillOperator = "1 g" + Environment.NewLine;
        var fill = DocxNoteClippingTests.ReadPhysicalPaintFrames(page, includeVisibleFills: true)
            .Single(frame => frame.Block.EndsWith(" re f", StringComparison.Ordinal) &&
                page.Content.AsSpan(0, frame.ContentOffset).EndsWith(fillOperator, StringComparison.Ordinal));
        double[] values = fill.Block.Split(' ').Take(4)
            .Select(value => double.Parse(value, CultureInfo.InvariantCulture)).ToArray();
        return new PdfRectangle(values[0], values[1], values[2], values[3]);
    }
}
