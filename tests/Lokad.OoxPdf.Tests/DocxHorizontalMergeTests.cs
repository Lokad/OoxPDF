using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxHorizontalMergeTests
{
    public static void DocxLegacyHorizontalMergeKeepsCompleteGridSpanOwnership()
    {
        const string fixture = "AdjacentTables/autofit-merged-long";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        const OoxPdfDocxMarkupGeometryMode geometry = OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout;
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
        var baseline = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false);
        var ordinary = ReadLegacy();
        TestAssert.Equal(2, baseline.Tables.Single().Rows[0].Cells.Single().GridSpan);
        TestAssert.Equal(2, ordinary.Tables.Single().Rows[0].Cells.Single().GridSpan);

        double[] Widths(DocxDocument source) => new DocxLayoutEngine(geometry)
            .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default)
            .Pages.Single().Items.OfType<DocxTableRowLayout>().First().Table.ResolvedColumnWidths.ToArray();
        PdfPage Paint(DocxDocument source) => renderer.RenderPagesAsync(source, null, default)
            .ToBlockingEnumerable().Single();
        TestAssert.True(Widths(baseline).SequenceEqual(Widths(ordinary)), "Both encodings must measure the same grid.");
        TestAssert.Equal(Paint(baseline).Content, Paint(ordinary).Content);

        const string continuationLabel = "Visible continuation";
        var withContent = ReadLegacy((_, cell, word) => cell.Element(word + "p")!.Add(
            new XElement(word + "r", new XElement(word + "t", continuationLabel))));
        var continuation = withContent.Tables.Single().Rows[0].Cells[1];
        TestAssert.Equal(continuationLabel, continuation.Paragraphs.Single().Runs.Single().Text);

        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Element(word + "tcPr")!.RemoveNodes()));
        AssertRetainsBothCells(ReadLegacy((_, cell, word) =>
            cell.Element(word + "tcPr")!.Add(new XElement(word + "vMerge", new XAttribute(word + "val", "restart")))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Element(word + "tcPr")!.AddFirst(new XElement(word + "gridSpan", new XAttribute(word + "val", 1)))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Parent!.Element(word + "trPr")!.Add(new XElement(word + "ins",
                new XAttribute(word + "id", 1), new XAttribute(word + "author", "Reviewer")))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Parent!.Parent!.Element(word + "tblGrid")!.Elements(word + "gridCol").Last().RemoveAttributes()));

        static void AssertRetainsBothCells(DocxDocument source)
        {
            TestAssert.Equal(2, source.Tables.Single().Rows[0].Cells.Count);
        }

        DocxDocument ReadLegacy(Action<XElement, XElement, XNamespace>? change = null) =>
            DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, (source, word, _) =>
            {
                XElement first = source.Descendants(word + "tc").First();
                first.Element(word + "tcPr")!.Element(word + "gridSpan")!.ReplaceWith(
                    new XElement(word + "hMerge", new XAttribute(word + "val", "restart")));
                var next = new XElement(word + "tc",
                    new XElement(word + "tcPr", new XElement(word + "hMerge")),
                    new XElement(word + "p"));
                first.AddAfterSelf(next);
                change?.Invoke(first, next, word);
            });
    }
}
