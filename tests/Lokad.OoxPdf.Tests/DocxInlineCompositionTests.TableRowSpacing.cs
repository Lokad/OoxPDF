using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxTableRowSpacingKeepsTheComposedCellGapAndItsNeighbors()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var spaced = Render(Read((table, _, w) =>
                AddSpacing(table.Element(w + "tblPr")!, w, "dxa", 240)));
            var unspaced = Render(Read());
            TestAssert.True(spaced[0].Content != unspaced[0].Content,
                "The control gap must change the painted cell geometry.");

            var exceptions = Read((_, rows, w) =>
            {
                foreach (var row in rows) AddRowSpacing(row, w, "tblPrEx", "dxa", 240);
            });
            AssertMathContentControlPages(spaced, Render(exceptions));

            var rowProperties = Read((_, rows, w) =>
            {
                foreach (var row in rows) AddRowSpacing(row, w, "trPr", "dxa", 240);
            });
            AssertMathContentControlPages(spaced, Render(rowProperties));

            var overrides = Read((table, rows, w) =>
            {
                AddSpacing(table.Element(w + "tblPr")!, w, "dxa", 240);
                AddRowSpacing(rows[0], w, "tblPrEx", "dxa", 120);
                AddRowSpacing(rows[0], w, "trPr", "auto", 240);
            });
            DocxTable overrideTable = overrides.Tables.Single();
            TestAssert.Equal((double?)0d, overrideTable.ResolveCellSpacing(overrideTable.Rows[0]));
            TestAssert.Equal((double?)12d, overrideTable.ResolveCellSpacing(overrideTable.Rows[1]));
            var explicitZero = Read((table, rows, w) =>
            {
                AddSpacing(table.Element(w + "tblPr")!, w, "dxa", 240);
                AddRowSpacing(rows[0], w, "trPr", "dxa", 0);
            });
            PdfPage[] zeroPages = Render(explicitZero);
            AssertMathContentControlPages(zeroPages, Render(overrides));
            foreach (string? type in new[] { "dxa", null })
            {
                var omitted = Read((table, rows, w) =>
                {
                    AddSpacing(table.Element(w + "tblPr")!, w, "dxa", 240);
                    AddRowSpacing(rows[0], w, "trPr", type, null);
                });
                AssertMathContentControlPages(zeroPages, Render(omitted));
            }

            DocxDocument Read(Action<XElement, XElement[], XNamespace>? change = null) =>
                ReadMutation("Composition/composed-static-cell-report", mode, false, false, (xml, w, _) =>
                {
                    var table = xml.Descendants(w + "tbl").Single();
                    var rows = table.Elements(w + "tr").ToArray();
                    TestAssert.Equal(2, rows.Length);
                    TestAssert.Equal(2, rows[0].Elements(w + "tc").Count());
                    change?.Invoke(table, rows, w);
                });

            PdfPage[] Render(DocxDocument source) =>
                renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
        }

        static void AddRowSpacing(XElement row, XNamespace w, string owner, string? type, int? value)
        {
            var properties = row.Element(w + owner);
            if (properties is null)
            {
                properties = new XElement(w + owner);
                if (owner == "trPr" && row.Element(w + "tblPrEx") is { } exceptions)
                    exceptions.AddAfterSelf(properties);
                else
                    row.AddFirst(properties);
            }
            AddSpacing(properties, w, type, value);
        }

        static void AddSpacing(XElement properties, XNamespace w, string? type, int? value) =>
            properties.Add(new XElement(w + "tblCellSpacing",
                type is null ? null : new XAttribute(w + "type", type),
                value is { } width ? new XAttribute(w + "w", width) : null));
    }
}
