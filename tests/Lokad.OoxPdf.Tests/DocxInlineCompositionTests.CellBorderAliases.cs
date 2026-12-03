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
        PdfPage[] both = Render(logical: true, alsoDeclarePhysical: true);
        TestAssert.True(physical.Select(page => page.Content).SequenceEqual(logical.Select(page => page.Content)),
            "Direct start and end paint the same sides as left and right through every row fragment.");
        TestAssert.True(logical.Select(page => page.Content).SequenceEqual(both.Select(page => page.Content)),
            "Direct logical edges take precedence over their legacy siblings in the same cell.");

        string ink = string.Concat(physical.Select(page => page.Content));
        TestAssert.Contains("0 0 1 rg", ink);
        TestAssert.Contains("0 1 0 rg", ink);
        TestAssert.DoesNotContain("1 0 0 rg", ink);
        string prose = string.Concat(physical.Select(DocxPageFootnoteNumberingTests.DecodeText));
        TestAssert.Contains("Left ordinary introduction", prose);
        TestAssert.Contains("Right ordinary introduction", prose);

        PdfPage[] Render(bool logical, bool alsoDeclarePhysical = false)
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
                    if (alsoDeclarePhysical) side.AddBeforeSelf(Border(physicalEdge));
                }
            });
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        }
    }

    public static void DocxLogicalTableAndRowBordersIgnoreLegacySiblings()
    {
        const string fixture = "TableGridOrigins/table-start-border-margin0";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage control = Render(withAliases: false);
        PdfPage candidate = Render(withAliases: true);
        // The first row uses the blue and green table edges. The second uses its
        // red and magenta exceptions while the table's other borders stay in force.
        foreach (string paint in new[] { "0 0 1 rg", "0 1 0 rg", "1 0 0 rg", "1 0 1 rg" })
            TestAssert.Contains(paint, control.Content);
        string visible = SectionCounterPageText(control);
        TestAssert.Contains("Beforepublicmathtable.", visible);
        TestAssert.Contains("x+2y", visible);
        TestAssert.Contains("Afterpublicmathtable.", visible);
        TestAssert.Equal(control.Content, candidate.Content);

        PdfPage Render(bool withAliases)
        {
            var document = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                var borders = table.Element(w + "tblPr")!.Element(w + "tblBorders")!;
                var start = borders.Element(w + "left")!;
                start.Name = w + "start";
                start.SetAttributeValue(w + "color", "0000FF");
                start.Remove();
                borders.Element(w + "top")!.AddAfterSelf(start);
                var end = borders.Element(w + "right")!;
                end.Name = w + "end";
                end.SetAttributeValue(w + "color", "00FF00");
                var exceptions = new XElement(w + "tblBorders", Exception(start, "FF0000"), Exception(end, "FF00FF"));
                table.Elements(w + "tr").Last().AddFirst(new XElement(w + "tblPrEx", exceptions));
                if (withAliases)
                {
                    AddLegacySiblings(borders);
                    AddLegacySiblings(exceptions);
                }

                XElement Exception(XElement border, string color)
                {
                    var copy = new XElement(border);
                    copy.SetAttributeValue(w + "color", color);
                    return copy;
                }

                void AddLegacySiblings(XElement owner)
                {
                    owner.Element(w + "start")!.AddBeforeSelf(new XElement(w + "left", new XAttribute(w + "val", "nil")));
                    owner.Element(w + "end")!.AddBeforeSelf(new XElement(w + "right", new XAttribute(w + "val", "nil")));
                }
            });
            return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
        }
    }
}
