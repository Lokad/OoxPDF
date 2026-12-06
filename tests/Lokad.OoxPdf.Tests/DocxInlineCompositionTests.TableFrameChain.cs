using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxAdjacentTablesUseFirstVisibleRowFixedLayout()
    {
        const string observed = "Observed series compares regional receipts and expected weekly demand. " +
            "The next table preserves its complete nested illustration. Final packing sentry remains visible.";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var direct = Read();
            var selected = Read(moveLayout: true);
            var expected = Render(direct);
            var page = Render(selected);
            TestAssert.Equal(2, RootTables(direct).Length);
            var selectedTables = RootTables(selected);
            TestAssert.Equal(2, selectedTables.Length);
            TestAssert.Equal("fixed", selectedTables[1].LayoutValue);
            AssertMathContentControlPages([expected], [page]);
            TestAssert.Equal(1, page.Images.Count);
            TestAssert.Equal(4, PortableRenderingTests.ReadPaintedSourceLabel(page, "x+2y", mathOnly: true).Count);
            PortableRenderingTests.ReadPaintedSourceLabels(page, ["Observed series", "Following tables."]);

            var directMatch = Read(firstFixed: true);
            var selectedMatch = Read(firstFixed: true, moveLayout: true);
            TestAssert.Equal(3, RootTables(directMatch).Single().Rows.Count);
            TestAssert.Equal(3, RootTables(selectedMatch).Single().Rows.Count);
            AssertMathContentControlPages([Render(directMatch)], [Render(selectedMatch)]);

            var fixedControl = ReadLateAutofitControl(lateAutofit: false);
            var lateAutofit = ReadLateAutofitControl(lateAutofit: true);
            TestAssert.Equal(3, RootTables(fixedControl).Single().Rows.Count);
            TestAssert.Equal(3, RootTables(lateAutofit).Single().Rows.Count);
            PdfPage fixedPage = Render(fixedControl);
            PdfPage lateAutofitPage = Render(lateAutofit);
            AssertMathContentControlPages([fixedPage], [lateAutofitPage]);
            TestAssert.Equal(1, lateAutofitPage.Images.Count);
            PortableRenderingTests.ReadPaintedSourceLabels(lateAutofitPage, [observed, "Calculation summary", "Following tables."]);
            TestAssert.Equal(4, PortableRenderingTests.ReadPaintedSourceLabel(lateAutofitPage, "x+2y", mathOnly: true).Count);

            var withDeletedFirst = Read(moveLayout: true, leadingDeletedRow: true);
            if (mode == OoxPdfDocxMarkupMode.Final)
            {
                TestAssert.Equal(2, RootTables(withDeletedFirst).Length);
                AssertMathContentControlPages([expected], [Render(withDeletedFirst)]);
            }
            else
            {
                TestAssert.Equal(4, RootTables(withDeletedFirst).Single().Rows.Count);
            }

            DocxDocument Read(bool firstFixed = false, bool moveLayout = false, bool leadingDeletedRow = false) =>
                ReadMutation("CompositionProbes/table-frame-chain-direct", mode, false, false, (xml, w, _) =>
                {
                    var tables = xml.Root!.Element(w + "body")!.Elements(w + "tbl").ToArray();
                    var layout = tables[1].Element(w + "tblPr")!.Element(w + "tblLayout")!;
                    if (firstFixed) tables[0].Element(w + "tblPr")!.Add(new XElement(layout));
                    var row = tables[1].Element(w + "tr")!;
                    if (moveLayout)
                    {
                        layout.Remove();
                        AddTableRowException(row, w, layout);
                    }
                    if (leadingDeletedRow)
                    {
                        row.AddBeforeSelf(new XElement(w + "tr",
                            new XElement(w + "trPr", new XElement(w + "del", new XAttribute(w + "id", "301"),
                                new XAttribute(w + "author", "Public review"))),
                            new XElement(w + "tc", new XElement(w + "p"))));
                    }
                });

            PdfPage Render(DocxDocument source) =>
                renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();

            DocxDocument ReadLateAutofitControl(bool lateAutofit) =>
                ReadMutation("AdjacentTables/boundary-frame-both-fixed", mode, false, false, (xml, w, _) =>
                {
                    var row = xml.Root!.Element(w + "body")!.Elements(w + "tbl").First().Elements(w + "tr").ElementAt(1);
                    var cell = row.Elements(w + "tc").First();
                    cell.AddFirst(new XElement(w + "tcPr", new XElement(w + "noWrap")));
                    cell.Descendants(w + "t").Single().Value = observed;
                    if (lateAutofit)
                        AddTableRowException(row, w, new XElement(w + "tblLayout", new XAttribute(w + "type", "autofit")));
                });
        }

        static DocxTable[] RootTables(DocxDocument source) =>
            source.BodyElements.OfType<DocxTableElement>().Select(item => item.Table).ToArray();
    }

    public static void DocxEmptyTablePositionPreservesAdjacentTablePaint()
    {
        const string fixture = "AdjacentTables/boundary-frame-both-fixed";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var control = ReadMutation(fixture, mode, false, false);
            TestAssert.Equal(3, control.BodyElements.OfType<DocxTableElement>().Single().Table.Rows.Count);
            PdfPage expected = renderer.RenderPagesAsync(control, null, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(1, expected.Images.Count);
            TestAssert.True(expected.Annotations.Any(annotation => annotation.Destination.HasValue),
                "The linked content in the nested table has a destination on the rendered page.");
            TestAssert.Equal(4, PortableRenderingTests.ReadPaintedSourceLabel(expected, "x+2y", mathOnly: true).Count);
            PortableRenderingTests.ReadPaintedSourceLabels(expected, ["Observed series", "Calculation summary", "Following tables."]);

            var firstEmpty = AddTablePosition(0, _ => null);
            var secondNamespaceOnly = AddTablePosition(1, _ => new XAttribute(XNamespace.Xmlns + "unused", "urn:public:unused"));
            foreach (var candidate in new[] { firstEmpty, secondNamespaceOnly })
            {
                TestAssert.Equal(3, candidate.BodyElements.OfType<DocxTableElement>().Single().Table.Rows.Count);
                PdfPage actual = renderer.RenderPagesAsync(candidate, null, default).ToBlockingEnumerable().Single();
                AssertMathContentControlPages([expected], [actual]);
            }

            var unknownPosition = AddTablePosition(1, w => new XElement(w + "unrecognizedPosition"));
            TestAssert.Equal(2, unknownPosition.BodyElements.OfType<DocxTableElement>().Count());

            DocxDocument AddTablePosition(int tableIndex, Func<XNamespace, XObject?> content) =>
                ReadMutation(fixture, mode, false, false, (source, w, _) =>
                {
                    var table = source.Root!.Element(w + "body")!.Elements(w + "tbl").ElementAt(tableIndex);
                    table.Element(w + "tblPr")!.AddFirst(new XElement(w + "tblpPr", content(w)));
                });
        }
    }

    public static void DocxEffectiveBodyFloatingTablePositionsReportFlowFallbackOnce()
    {
        const string fixture = "AdjacentTables/boundary-frame-both-fixed";
        const string warning = "DOCX_FLOATING_TABLE_FLOW_FALLBACK";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var live = Read((w, tables) =>
            {
                AddPosition(w, tables[0], ("horzAnchor", "margin"), ("vertAnchor", "text"), ("tblpX", "0"), ("tblpY", "0"));
                AddPosition(w, tables[1], ("tblpY", "1"));
            });
            var diagnostic = live.Single();
            TestAssert.Equal(OoxPdfSeverity.Warning, diagnostic.Severity);
            TestAssert.Equal("/word/document.xml", diagnostic.PartName);
            TestAssert.Equal("Document flow", diagnostic.Fallback);
            TestAssert.True(diagnostic.PageIndex is null, "A body source warning has no resolved physical page.");

            foreach ((string, string)[] ignored in new (string, string)[][]
            {
                [],
                [("horzAnchor", "text"), ("vertAnchor", "margin")],
                [("tblpX", "+0"), ("tblpY", "0"), ("vertAnchor", "page")],
                [("tblpXSpec", "left"), ("tblpYSpec", "top")],
                [("tblpY", "250"), ("tblpYSpec", "inline")],
                [("tblpY", "bad")],
            })
                TestAssert.Equal(0, Read((w, tables) => AddPosition(w, tables[0], ignored)).Length);

            TestAssert.Equal(1, Read((w, tables) => AddPosition(w, tables[0],
                ("tblpY", "1"), ("vertAnchor", "text"), ("tblpYSpec", "top"))).Length);
            TestAssert.Equal(1, Read((w, tables) => AddPosition(w, tables[0],
                ("tblpX", "1"), ("tblpY", "1"), ("tblpXSpec", "left"), ("tblpYSpec", "top"))).Length);
            TestAssert.Equal(0, Read((w, tables) => tables[0].Element(w + "tblPr")!.Add(
                new XElement(w + "tblPrChange", new XAttribute(w + "id", "31"), new XAttribute(w + "author", "Reviewer"),
                    new XElement(w + "tblPr", new XElement(w + "tblpPr", new XAttribute(w + "tblpY", "1")))))).Length);
            TestAssert.Equal(0, Read((w, tables) => AddPosition(w,
                tables[1].Descendants(w + "tbl").Single(), ("tblpY", "1"))).Length);
            TestAssert.Equal(0, Read((w, tables) => AddPosition(w, tables.Single(), ("tblpY", "1")),
                "TableGridOrigins/Containers/floating-table-ordered", includeNestedTables: true).Length);
            TestAssert.Equal(mode == OoxPdfDocxMarkupMode.Final ? 0 : 1, Read((w, tables) =>
            {
                var table = tables[0];
                AddPosition(w, table, ("tblpY", "1"));
                table.ReplaceWith(new XElement(w + "del", new XAttribute(w + "id", "31"),
                    new XAttribute(w + "author", "Reviewer"), new XElement(table)));
            }).Length);

            OoxPdfDiagnostic[] Read(Action<XNamespace, XElement[]> change, string path = fixture, bool includeNestedTables = false)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var document = ReadMutation(path, mode, false, false, (source, w, _) =>
                {
                    var body = source.Root!.Element(w + "body")!;
                    change(w, (includeNestedTables ? body.Descendants(w + "tbl") : body.Elements(w + "tbl")).ToArray());
                });
                var renderer = MathContentControlRenderer(mode);
                foreach (var _ in renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable()) { }
                return diagnostics.Where(diagnostic => diagnostic.Id == warning).ToArray();
            }
        }

        static void AddPosition(XNamespace w, XElement table, params (string Name, string Value)[] attributes) =>
            table.Element(w + "tblPr")!.AddFirst(new XElement(w + "tblpPr",
                attributes.Select(attribute => new XAttribute(w + attribute.Name, attribute.Value))));
    }

    public static void DocxPagePositionedBodyTablesKeepContentAndFlow()
    {
        const string caption = "Positioned table";
        const string bodyLabel = "Following flow";
        const string warning = "DOCX_FLOATING_TABLE_FLOW_FALLBACK";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var control = Render(null, 0);
            var beside = Render(9600, 3000);
            var atTop = Render(5400, 600);
            var intersecting = Render(5600, 3400);
            var bodyOrigin = PortableRenderingTests.ReadPaintedSourceLabel(control.Page, bodyLabel)[0].Origin;
            var besideOrigin = PortableRenderingTests.ReadPaintedSourceLabel(beside.Page, caption)[0].Origin;
            var topOrigin = PortableRenderingTests.ReadPaintedSourceLabel(atTop.Page, caption)[0].Origin;
            var atTopBody = PortableRenderingTests.ReadPaintedSourceLabel(atTop.Page, bodyLabel)[0].Origin;
            var fallbackOrigin = PortableRenderingTests.ReadPaintedSourceLabel(intersecting.Page, caption)[0].Origin;
            PortableRenderingTests.ReadPaintedSourceLabel(intersecting.Page, bodyLabel);

            TestAssert.Equal(bodyOrigin, PortableRenderingTests.ReadPaintedSourceLabel(beside.Page, bodyLabel)[0].Origin);
            TestAssert.True(besideOrigin.X is >= 479 and <= 486 && besideOrigin.Y is > 620 and < 650,
                $"The side table should paint at its page-relative origin, got {besideOrigin}.");
            TestAssert.True(topOrigin.X is >= 269 and <= 276 && topOrigin.Y > atTopBody.Y + 50f,
                $"The top table should paint above the body, got {topOrigin} and {atTopBody}.");
            TestAssert.True(atTopBody.Y <= bodyOrigin.Y, $"Top clearance should not advance flow above {bodyOrigin}.");
            TestAssert.True(fallbackOrigin.X < 100f, $"An intersecting table should remain in body flow, got {fallbackOrigin}.");
            TestAssert.Equal(0, beside.Warnings);
            TestAssert.Equal(0, atTop.Warnings);
            TestAssert.Equal(1, intersecting.Warnings);

            (PdfPage Page, int Warnings) Render(int? tableX, int tableY)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var document = ReadMutation("AdjacentTables/boundary-frame-both-fixed", mode, false, false, (source, w, _) =>
                {
                    XElement Element(string name, params object[] content) => new(w + name, content);
                    XAttribute Attr(string name, object value) => new(w + name, value);
                    XElement Paragraph(string value) => Element("p", Element("r", Element("t", value)));

                    var body = source.Root!.Element(w + "body")!;
                    body.RemoveNodes();
                    body.Add(Element("p"));
                    if (tableX is int x)
                        body.Add(Element("tbl",
                            Element("tblPr",
                                Element("tblpPr", Attr("horzAnchor", "page"), Attr("vertAnchor", "page"),
                                    Attr("tblpX", x), Attr("tblpY", tableY), Attr("leftFromText", 180)),
                                Element("tblW", Attr("w", 1800), Attr("type", "dxa")),
                                Element("tblLayout", Attr("type", "fixed"))),
                            Element("tblGrid", Element("gridCol", Attr("w", 1800))),
                            Element("tr", Element("trPr", Element("trHeight", Attr("val", 2100), Attr("hRule", "atLeast"))),
                                Element("tc", Paragraph(caption)))));
                    body.Add(Paragraph(bodyLabel), Element("sectPr",
                        Element("pgSz", Attr("w", 12000), Attr("h", 16000)),
                        Element("pgMar", Attr("top", 2400), Attr("right", 3200), Attr("bottom", 1400), Attr("left", 1600))));
                });
                PdfPage page = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
                return (page, diagnostics.Count(diagnostic => diagnostic.Id == warning));
            }
        }
    }

    public static void DocxInlineCompositionTableFrameChainMatchesIndependentWordGapsAndFollowingFlow()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent mixed-font table-frame controls use installed Windows fonts.");
        using var gold = JsonDocument.Parse(File.ReadAllText(NestedMathCasePath("table-frame-chain-office.json")));
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string id = row.GetProperty("Id").GetString()!;
            string path = NestedMathCasePath(id + ".docx");
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))));
            var mode = row.GetProperty("Mode").GetString() == "final-preserve" ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            var source = DocxTests.ReadDocx(path, mode);
            var renderer = new DocxRenderer(null, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var layout = renderer.InspectLayout(source);
            TestAssert.Equal(row.GetProperty("Pages").GetInt32(), layout.Pages.Count);
            var tables = layout.Pages[0].TableRows;
            // The source fragments have two rows and one row; logical grouping
            // changes their table indices, not this measured source boundary.
            TestAssert.Equal(3, tables.Count);
            var preceding = tables[1];
            var next = tables[2];
            double gap = preceding.Y - next.Y - next.Height;
            TestAssert.True(Math.Abs(gap - row.GetProperty("TableGap").GetDouble()) < .5d,
                $"Authored rows keep Word's shared body frame and intervening paragraph: {id}/{mode}/gap={gap}.");
            var page = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
            var following = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Single(show => show.Text == "Following tables.");
            TestAssert.True(Math.Abs(following.Y - row.GetProperty("FollowingY").GetDouble()) < .5d,
                $"Following prose retains the same qualified printed origin: {id}/{mode}/Y={following.Y}.");
        }
    }

    public static void DocxInlineCompositionTableFrameChainPreservesOneOriginAcrossMetricTransitions()
    {
        foreach (double? headingSize in new double?[] { null, 9d, 18d, 24d })
        foreach (var sizes in new[] { (First: 9d, Second: 24d), (First: 17d, Second: 12d) })
        foreach (double scale in new[] { .5d, .75d, .9d })
        foreach (bool separator in new[] { false, true })
        {
            DocxParagraph Prose(string text, double size) => DocxTests.CreateDocxLayoutParagraph(text, size, size)
                with { LineSpacingPoints = null };
            DocxTable Table(string text, double size) => new(null, [468d], [new DocxTableRow(
                [new DocxTableCell([Prose(text, size)], null, null, null, null, [], DocxTableCellMargins.Empty)], null)]);
            var first = Table("First cell", sizes.First); var second = Table("Second cell", sizes.Second);
            var tail = Prose("Following body", 11d);
            var elements = new List<DocxBodyElement>();
            DocxParagraph? heading = headingSize is { } headingPoints ? Prose("Heading", headingPoints) : null;
            if (heading is not null)
            {
                elements.Add(new DocxParagraphElement(heading));
                elements.Add(new DocxParagraphElement(Prose("Body introduction", 11d)));
            }
            elements.Add(new DocxTableElement(first));
            if (separator) elements.Add(new DocxParagraphElement(Prose("Between tables", 11d)));
            elements.Add(new DocxTableElement(second)); elements.Add(new DocxParagraphElement(tail));
            var source = DocxTests.CreateLayoutTestDocument(elements) with
            { PageWidthPoints = 612d, PageHeightPoints = 792d, MarginLeftPoints = 72d, MarginRightPoints = 72d,
                MarginTopPoints = 72d, MarginBottomPoints = 72d };
            var natural = new DocxTests.FamilyWidthTextMeasurer();
            var final = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(source, natural, default).Pages.Single();
            var review = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, wordCompatiblePrintScale: scale)
                .Create(source, new DocxRenderer.ScaledDocxTextMeasurer(natural, scale, scale), default,
                    unscaledTextMeasurer: natural).Pages.Single();
            var before = final.Items.OfType<DocxTableRowLayout>().ToArray();
            var after = review.Items.OfType<DocxTableRowLayout>().ToArray();
            TestAssert.Equal(2, before.Length); TestAssert.Equal(2, after.Length);
            double beforeGap = before[0].Y - before[1].Y - before[1].Height;
            double afterGap = after[0].Y - after[1].Y - after[1].Height;
            TestAssert.True(Math.Abs(afterGap - beforeGap * scale) < .000001d,
                $"A table does not reset its body's font origin: heading={headingSize}/cells={sizes}/scale={scale}/separator={separator}.");
            double Origin(DocxLayoutPage page, DocxTableRowLayout row) => heading is null ? row.Y + row.Height :
                page.Items.OfType<DocxTextLineLayout>().Single(line => ReferenceEquals(line.SourceParagraph, heading)).BaselineY;
            double Following(DocxLayoutPage page) => page.Items.OfType<DocxTextLineLayout>()
                .Single(line => ReferenceEquals(line.SourceParagraph, tail)).BaselineY;
            double expected = (Origin(final, before[0]) - Following(final)) * scale;
            double actual = Origin(review, after[0]) - Following(review);
            TestAssert.True(Math.Abs(expected - actual) < .000001d,
                $"The following paragraph consumes the same physical frame: expected={expected}/actual={actual}/heading={headingSize}/cells={sizes}/scale={scale}/separator={separator}; " +
                $"before={string.Join(';', before.Select(row => $"{row.Height}:{row.Cells[0].Width}:{row.Cells[0].TextLines.Count}"))}; " +
                $"after={string.Join(';', after.Select(row => $"{row.Height}:{row.Cells[0].Width}:{row.Cells[0].TextLines.Count}"))}.");
        }
    }
}
