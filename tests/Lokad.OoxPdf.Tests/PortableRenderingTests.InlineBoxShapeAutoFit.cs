using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class PortableRenderingTests
{
    public static void DocxInlineTextBoxShapeAutoFitRestoresPageOwnership()
    {
        const string shapeFit = "spAutoFit", noFit = "noAutofit";
        const string beforeOne = "BEFOREONE", beforeTwo = "BEFORETWO", beforeThree = "BEFORETHREE";
        const string boxOne = "INSIDEONE", boxTwo = "INSIDETWO", boxThree = "INSIDETHREE", after = "FOLLOWINGPAGE";
        const int staleHeight = 130, boxWidth = 160;
        var renderer = new DocxRenderer(new PinnedResolver(), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);

        var fixedPages = Render(noFit, staleHeight);
        TestAssert.Equal(3, fixedPages.Length);
        TestAssert.True(ReadLabels(fixedPages[0]).SequenceEqual([beforeOne, beforeTwo, beforeThree]),
            "The saved frame leaves only the preceding prose on page one.");
        TestAssert.True(ReadLabels(fixedPages[1]).SequenceEqual([boxOne, boxTwo, boxThree]),
            "The saved frame moves the complete box to page two.");
        TestAssert.True(ReadLabels(fixedPages[2]).SequenceEqual([after]), "The explicit page break starts page three.");
        TestAssert.Equal((double)staleHeight, ReadBoxClip(fixedPages[1]).Height);

        var fitted = Render(shapeFit, staleHeight);
        TestAssert.Equal(2, fitted.Length);
        TestAssert.True(ReadLabels(fitted[0]).SequenceEqual([beforeOne, beforeTwo, beforeThree, boxOne, boxTwo, boxThree]),
            "The fitted frame keeps every box line after the preceding prose on page one.");
        TestAssert.True(ReadLabels(fitted[1]).SequenceEqual([after]), "The explicit page break starts page two.");
        var clip = ReadBoxClip(fitted[0]);
        TestAssert.True(clip.Height > 40d && clip.Height < 70d,
            "The text box clip fits three measured lines and their insets.");
        var savedFitted = Render(shapeFit, 53);
        TestAssert.True(fitted.Select(page => page.Content).SequenceEqual(savedFitted.Select(page => page.Content)),
            "Both saved heights produce the same fitted paint and pagination.");
        var noWrap = Render(shapeFit, staleHeight, "none");
        TestAssert.True(fixedPages.Select(page => page.Content).SequenceEqual(noWrap.Select(page => page.Content)),
            "Explicit horizontal no-wrap keeps the saved-height fallback.");

        PdfPage[] Render(string fit, int height, string wrap = "square")
        {
            string extents = $"cx=\"{boxWidth * 12700}\" cy=\"{height * 12700}\"";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{WordprocessingNamespace}}" xmlns:wp="{{WordprocessingDrawingNamespace}}"
                        xmlns:a="{{DrawingNamespace}}" xmlns:wps="{{WordprocessingShapeNamespace}}">
                      <w:body>
                        {{Paragraph(beforeOne, 30)}}{{Paragraph(beforeTwo, 30)}}{{Paragraph(beforeThree, 30)}}
                        <w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:drawing>
                          <wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent {{extents}}/>
                            <wp:docPr id="1" name="Fitted text box"/>
                            <a:graphic><a:graphicData uri="{{WordprocessingShapeNamespace}}"><wps:wsp>
                              <wps:cNvSpPr txBox="1"/>
                              <wps:spPr>
                                <a:xfrm><a:off x="0" y="0"/><a:ext {{extents}}/></a:xfrm>
                                <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
                                <a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill><a:ln><a:noFill/></a:ln>
                              </wps:spPr>
                              <wps:txbx><w:txbxContent>
                                {{Paragraph(boxOne, 16)}}{{Paragraph(boxTwo, 16)}}{{Paragraph(boxThree, 16)}}
                              </w:txbxContent></wps:txbx>
                              <wps:bodyPr vert="horz" anchor="ctr" wrap="{{wrap}}" lIns="0" tIns="25400" rIns="0" bIns="38100">
                                <a:{{fit}}/>
                              </wps:bodyPr>
                            </wps:wsp></a:graphicData></a:graphic>
                          </wp:inline>
                        </w:drawing></w:r></w:p>
                        <w:p/>
                        <w:p><w:r><w:br w:type="page"/></w:r></w:p>
                        {{Paragraph(after, 16)}}
                        <w:sectPr><w:pgSz w:w="4800" w:h="4800"/>
                          <w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0"/>
                        </w:sectPr>
                      </w:body>
                    </w:document>
                    """
            });
            DocxDocument document = DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final);
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        }

        static string Paragraph(string text, int pitch)
        {
            return $"<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"{pitch * 20}\" w:lineRule=\"exact\"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>";
        }

        static string[] ReadLabels(PdfPage page) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page)
            .Select(show => show.Text.Trim()).Where(text => text.Length != 0).ToArray();

        static PdfRectangle ReadBoxClip(PdfPage page) => DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
            .Where(frame => frame.VisibleTextPaint is true && Math.Abs(frame.Clip.Width - boxWidth) < .001d)
            .Select(frame => frame.Clip).Distinct().Single();
    }
}
