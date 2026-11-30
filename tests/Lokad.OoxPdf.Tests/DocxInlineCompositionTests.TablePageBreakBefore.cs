using System.Xml.Linq;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxOpeningTableCellPageBreakStartsPhysicalPage()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (beforeTable, beforeRow, columnCount, expectedPages) in new[]
        {
            (true, false, 1, 2),
            (false, false, 1, 1),
            (true, true, 1, 2),
            (true, true, 2, 2),
        })
        {
            var document = ReadMutation("PortableFonts/math-composition-unnumbered-normal", mode, false, false, (xml, w, _) =>
            {
                var body = xml.Root!.Element(w + "body")!;
                var section = new XElement(w + "sectPr",
                    new XElement(w + "pgSz", new XAttribute(w + "w", 12240), new XAttribute(w + "h", 15840)),
                    new XElement(w + "pgMar", new XAttribute(w + "left", 1440), new XAttribute(w + "right", 1440)),
                    new XElement(w + "cols", new XAttribute(w + "num", columnCount)));
                var table = new XElement(w + "tbl",
                    new XElement(w + "tblPr", new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
                    new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 1800)),
                        new XElement(w + "gridCol", new XAttribute(w + "w", 1800))),
                    new XElement(w + "tr", new XElement(w + "trPr", new XElement(w + "tblHeader")),
                        Cell("Heading", !beforeRow), Cell("Code", false)),
                    new XElement(w + "tr", Cell("Selected", beforeRow), Cell("Amount", false)));
                body.ReplaceNodes(beforeTable ? Paragraph("Introduction") : null, table, Paragraph("Conclusion"), section);

                XElement Paragraph(string text, bool pageBreak = false) => new(w + "p",
                    pageBreak ? new XElement(w + "pPr", new XElement(w + "pageBreakBefore")) : null,
                    new XElement(w + "r", new XElement(w + "t", text)));
                XElement Cell(string text, bool pageBreak) => new(w + "tc", Paragraph(text, pageBreak));
            });
            var geometry = CachedMathGeometry(mode);
            DocxLayout layout = new DocxLayoutEngine(geometry).Create(document, new DocxTests.FamilyWidthTextMeasurer(), default);

            TestAssert.Equal(expectedPages, layout.Pages.Count);
            var lastPage = layout.Pages[^1];
            TestAssert.True(lastPage.Items.OfType<DocxTableRowLayout>().Select(row => row.RowIndex).SequenceEqual([0, 1]),
                "The moved row and its table heading must occupy the destination page in source order.");
            TestAssert.Contains("Selected", lastPage.Items.OfType<DocxTableRowLayout>().Last().Cells[0].TextLines[0].Text);
            TestAssert.True(lastPage.Items.OfType<DocxTextLineLayout>().Any(line => line.Text == "Conclusion"),
                "Table pagination must leave following body content on the destination page.");
            if (expectedPages == 2)
            {
                var firstPage = layout.Pages[0];
                TestAssert.True(firstPage.Items.OfType<DocxTextLineLayout>().Any(line => line.Text == "Introduction"),
                    "The break must preserve preceding body content.");
                TestAssert.Equal(beforeRow ? 1 : 0, firstPage.Items.OfType<DocxTableRowLayout>().Count());
            }
        }
    }
}
