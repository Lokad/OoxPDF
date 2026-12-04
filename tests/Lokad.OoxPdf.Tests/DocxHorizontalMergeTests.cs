using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxHorizontalMergeTests
{
    public static void DocxLegacyHorizontalMergeKeepsCompleteGridSpanOwnership()
    {
        CheckLegacyHorizontalMerge(OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        CheckLegacyHorizontalMerge(OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
    }

    private static void CheckLegacyHorizontalMerge(OoxPdfDocxMarkupMode mode, OoxPdfDocxMarkupGeometryMode geometry)
    {
        const string fixture = "AdjacentTables/autofit-merged-long";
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
        string baselinePaint = Paint(baseline).Content;
        TestAssert.Equal(baselinePaint, Paint(ordinary).Content);

        var saved = ReadLegacy((_, cell, word) => cell.Element(word + "p")!.Add(
            new[] { "rsidR", "rsidRDefault", "rsidRPr", "rsidP", "rsidDel" }
                .Select(name => new XAttribute(word + name, "1234aBcD"))));
        TestAssert.Equal(2, saved.Tables.Single().Rows[0].Cells.Single().GridSpan);
        TestAssert.Equal(baselinePaint, Paint(saved).Content);
        AssertRetainsBothCells(ReadLegacy((_, cell, word) => cell.Element(word + "p")!.SetAttributeValue(word + "rsidR", "wrong")));
        AssertRetainsBothCells(ReadLegacy((_, cell, word) => cell.Element(word + "p")!.SetAttributeValue(word + "unknown", "1234ABCD")));

        Func<XElement, XElement, XNamespace, XElement>[] attributeTargets =
        [
            (head, _, word) => head.Element(word + "tcPr")!,
            (head, _, word) => head.Element(word + "tcPr")!.Element(word + "hMerge")!,
            (_, cell, _) => cell,
            (_, cell, word) => cell.Element(word + "tcPr")!,
            (_, cell, word) => cell.Element(word + "tcPr")!.Element(word + "hMerge")!,
            (_, cell, word) => cell.Element(word + "p")!
        ];
        foreach (var select in attributeTargets)
        {
            var namespaced = ReadLegacy((head, cell, word) =>
                select(head, cell, word).SetAttributeValue(XNamespace.Xmlns + "unused", "urn:ooxpdf:unused"));
            TestAssert.Equal(2, namespaced.Tables.Single().Rows[0].Cells.Single().GridSpan);
            TestAssert.Equal(baselinePaint, Paint(namespaced).Content);
            AssertRetainsBothCells(ReadLegacy((head, cell, word) =>
                select(head, cell, word).SetAttributeValue(word + "unknown", "authored")));
        }

        var zero = ReadLegacy((head, _, word) =>
            head.Parent!.Element(word + "trPr")!.AddFirst(GridAfter(word, "0")));
        TestAssert.Equal(2, zero.Tables.Single().Rows[0].Cells.Single().GridSpan);
        TestAssert.Equal(baselinePaint, Paint(zero).Content);
        foreach (string? value in new[] { "1", "invalid", null })
            AssertRetainsBothCells(ReadLegacy((head, _, word) =>
                head.Parent!.Element(word + "trPr")!.AddFirst(GridAfter(word, value))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Parent!.Element(word + "trPr")!.AddFirst(GridAfter(word, "0"), GridAfter(word, "0"))));

        foreach (var (hasAutofit, indentType, width) in new (bool, string?, string?)[]
                 { (false, null, null), (true, null, null), (false, "pct", "2500"), (false, "auto", "0"), (true, "pct", "2500") })
        {
            var neutral = ReadLegacy((head, _, word) => head.Parent!.AddFirst(new XElement(word + "tblPrEx",
                indentType is null ? null : TableIndent(word, indentType, width!),
                hasAutofit ? TableLayout(word, "autofit") : null)));
            TestAssert.Equal(2, neutral.Tables.Single().Rows[0].Cells.Single().GridSpan);
            TestAssert.Equal(baselinePaint, Paint(neutral).Content);
        }
        foreach (var (indentType, width) in new[] { ("dxa", "720"), ("pct", "invalid"), ("auto", "50%") })
            AssertRetainsBothCells(ReadLegacy((head, _, word) =>
                head.Parent!.AddFirst(new XElement(word + "tblPrEx", TableIndent(word, indentType, width)))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) => head.Parent!.AddFirst(new XElement(word + "tblPrEx",
            TableIndent(word, "pct", "2500"), TableIndent(word, "auto", "0")))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Parent!.AddFirst(new XElement(word + "tblPrEx", TableLayout(word, "fixed")))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Parent!.AddFirst(new XElement(word + "tblPrEx", TableLayout(word, "autofit"),
                new XElement(word + "tblW", new XAttribute(word + "type", "dxa"), new XAttribute(word + "w", "4800"))))));
        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
            head.Parent!.AddFirst(new XElement(word + "tblPrEx"), new XElement(word + "tblPrEx"))));

        const string continuationLabel = "Visible continuation";
        var withContent = ReadLegacy((_, cell, word) => cell.Element(word + "p")!.Add(
            new XElement(word + "r", new XElement(word + "t", continuationLabel))));
        var continuation = withContent.Tables.Single().Rows[0].Cells[1];
        TestAssert.Equal(continuationLabel, continuation.Paragraphs.Single().Runs.Single().Text);

        var plainNeighbor = ReadWithNeighbor(span: null);
        var explicitNeighbor = ReadWithNeighbor(span: "1");
        var invalidNeighbor = ReadWithNeighbor(span: "invalid");
        TestAssert.True(explicitNeighbor.Tables.Single().Rows[0].Cells.Select(cell => cell.GridSpan).SequenceEqual([2, 1]),
            "An explicit default span leaves its neighbor's horizontal merge intact.");
        TestAssert.Equal(Paint(plainNeighbor).Content, Paint(explicitNeighbor).Content);
        TestAssert.Equal(3, invalidNeighbor.Tables.Single().Rows[0].Cells.Count);

        var joinedControl = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false,
            (source, word, _) => SplitTable(source.Descendants(word + "tbl").Single(), word));
        var joinedLegacy = ReadLegacy((head, _, word) =>
        {
            head.Parent!.AddFirst(new XElement(word + "tblPrEx", TableLayout(word, "autofit")));
            SplitTable(head.Parent!.Parent!, word);
        });
        TestAssert.Equal(2, joinedLegacy.Tables.Single().Rows.Count);
        TestAssert.Equal(2, joinedLegacy.Tables.Single().Rows[0].Cells.Single().GridSpan);
        TestAssert.True(Widths(joinedControl).SequenceEqual(Widths(joinedLegacy)), "Joined encodings must measure the same grid.");
        TestAssert.Equal(Paint(joinedControl).Content, Paint(joinedLegacy).Content);

        AssertRetainsBothCells(ReadLegacy((head, _, word) =>
        {
            XElement table = head.Parent!.Parent!;
            SplitTable(table, word);
            table.Element(word + "tblGrid")!.Elements(word + "gridCol").Last().Remove();
        }));
        var joinedWithContent = ReadLegacy((head, cell, word) =>
        {
            cell.Element(word + "p")!.Add(new XElement(word + "r", new XElement(word + "t", continuationLabel)));
            SplitTable(head.Parent!.Parent!, word);
        });
        TestAssert.Equal(continuationLabel, joinedWithContent.Tables.Single().Rows[0].Cells[1].Paragraphs.Single().Runs.Single().Text);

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

        static XElement GridAfter(XNamespace word, string? value) =>
            new(word + "gridAfter", value is null ? null : new XAttribute(word + "val", value));

        static XElement TableLayout(XNamespace word, string value) =>
            new(word + "tblLayout", new XAttribute(word + "type", value));

        static XElement TableIndent(XNamespace word, string type, string width) =>
            new(word + "tblInd", new XAttribute(word + "type", type), new XAttribute(word + "w", width));

        static void SplitTable(XElement table, XNamespace word)
        {
            var laterRow = table.Elements(word + "tr").Last();
            laterRow.Remove();
            table.AddAfterSelf(new XElement(word + "tbl", new XElement(table.Element(word + "tblPr")!),
                new XElement(table.Element(word + "tblGrid")!), laterRow));
        }

        DocxDocument ReadWithNeighbor(string? span) => ReadLegacy((head, _, word) =>
        {
            var table = head.Parent!.Parent!;
            table.Element(word + "tblGrid")!.Add(new XElement(word + "gridCol", new XAttribute(word + "w", "1920")));
            foreach (var row in table.Elements(word + "tr"))
            {
                bool first = ReferenceEquals(row, head.Parent);
                var properties = new XElement(word + "tcPr");
                if (first && span is not null)
                    properties.Add(new XElement(word + "gridSpan", new XAttribute(word + "val", span)));
                row.Add(new XElement(word + "tc", properties,
                    new XElement(word + "p", new XElement(word + "r", new XElement(word + "t", first ? "NeighborOne" : "NeighborTwo")))));
            }
        });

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
