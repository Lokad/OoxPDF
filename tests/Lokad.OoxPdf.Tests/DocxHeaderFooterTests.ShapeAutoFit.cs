using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxHeaderFooterTests
{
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

        PdfPage Render(string fit, int height = 30, string wrap = "wrapNone", string? textWrap = null)
        {
            string contentTypes = TestFixtures.DocxContentTypes.Replace("</Types>",
                "<Override PartName=\"/word/header1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/></Types>",
                StringComparison.Ordinal);
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = contentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = $$"""
                    <Relationships xmlns="{{PackageRelationshipsNamespace}}">
                      <Relationship Id="rIdHeader" Type="{{RelationshipsNamespace}}/header" Target="header1.xml"/>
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
                            <wps:txbx><w:txbxContent>{{Paragraph("HEADERFIRST")}}{{Paragraph("HEADERSECOND")}}{{Paragraph("HEADERTHIRD")}}</w:txbxContent></wps:txbx>
                            <wps:bodyPr lIns="0" tIns="25400" rIns="0" bIns="38100"{{TextWrapAttribute(textWrap)}}><a:{{fit}}/></wps:bodyPr>
                          </wps:wsp></a:graphicData></a:graphic>
                        </wp:anchor>
                      </w:drawing></w:r></w:p>
                    </w:hdr>
                    """
            });
            DocxDocument doc = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
            return renderer.RenderPagesAsync(doc, null, default).ToBlockingEnumerable().Single();
        }

        static string TextWrapAttribute(string? wrap) => wrap is null ? string.Empty : $" wrap=\"{wrap}\"";

        static string Paragraph(string text) =>
            $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";

        static PdfRectangle ReadBoxClip(PdfPage page) => DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
            .Select(frame => frame.Clip).Where(clip => Math.Abs(clip.Width - 200d) < 0.001d).Distinct().Single();
    }
}
