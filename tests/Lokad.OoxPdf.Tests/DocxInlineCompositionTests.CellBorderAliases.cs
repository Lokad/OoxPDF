using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxLogicalCellBordersOverrideInheritedSidesWithoutChangingNeighborPaint()
    {
        const string fixture = "CompositionProbes/parallel-cell-bordered";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage[] physical = Render(logical: false);
        PdfPage[] logical = Render(logical: true);
        PdfPage[] both = Render(logical: false, alsoDeclareLogical: true);
        TestAssert.True(physical.Select(page => page.Content).SequenceEqual(logical.Select(page => page.Content)),
            "Direct start and end paint the same sides as left and right through every row fragment.");
        TestAssert.True(physical.Select(page => page.Content).SequenceEqual(both.Select(page => page.Content)),
            "An additional logical declaration retains the existing physical spelling precedence within one layer.");

        string ink = string.Concat(physical.Select(page => page.Content));
        TestAssert.Contains("0 0 1 rg", ink);
        TestAssert.Contains("0 1 0 rg", ink);
        TestAssert.DoesNotContain("1 0 0 rg", ink);
        string prose = string.Concat(physical.Select(DocxPageFootnoteNumberingTests.DecodeText));
        TestAssert.Contains("Left ordinary introduction", prose);
        TestAssert.Contains("Right ordinary introduction", prose);

        PdfPage[] Render(bool logical, bool alsoDeclareLogical = false)
        {
            var document = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                table.Element(w + "tblPr")!.Add(new XElement(w + "tblBorders", Border("left"), Border("right")));
                var cells = table.Element(w + "tr")!.Elements(w + "tc").ToArray();
                SetSide(cells[0], "left", "start", "0000FF");
                SetSide(cells[1], "right", "end", "00FF00");

                XElement Border(string edge) => new(w + edge, new XAttribute(w + "val", "single"),
                    new XAttribute(w + "sz", 24), new XAttribute(w + "color", "FF0000"));

                void SetSide(XElement cell, string physicalEdge, string logicalEdge, string color)
                {
                    var side = cell.Element(w + "tcPr")!.Element(w + "tcBorders")!.Element(w + physicalEdge)!;
                    side.SetAttributeValue(w + "color", color);
                    if (logical) side.Name = w + logicalEdge;
                    if (alsoDeclareLogical) side.AddAfterSelf(Border(logicalEdge));
                }
            });
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        }
    }
}
