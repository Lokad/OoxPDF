using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static class DocxRepeatedTableHeaderTests
{
    public static void DocxRepeatedTableHeadingsDoNotClipCompleteFittingRows()
    {
        const string heading = "HeadingWitness003.";
        const string tail = "FigureTailWitness.";
        const string figureUri = "https://example.invalid/composed-picture/document/1";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var fonts = new PortableRenderingTests.PinnedResolver(mathFont: true);
            (int Page, int HeadingCount, double TailY, PdfLinkAnnotation PictureLink) Render(
                bool repeat = true, int rowHeight = 140, int pageHeight = 220, bool forcePage = false,
                string heightRule = "exact")
            {
                var input = DocxInlineCompositionTests.ReadMutation("Composition/composed-picture-navigation-report",
                    mode, false, false, (source, w, _) =>
                    {
                        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
                        var body = source.Root!.Element(w + "body")!;
                        var picture = body.Descendants(w + "r").First(run => (string?)run.Element(w + "drawing")?
                            .Element(wp + "inline")?.Element(wp + "docPr")?.Attribute("id") == "1");
                        var settings = body.Element(w + "sectPr")!;
                        settings.Elements().Where(e => e.Name != w + "pgSz" && e.Name != w + "pgMar").Remove();
                        settings.Element(w + "pgSz")!.SetAttributeValue(w + "h", pageHeight * 20);
                        foreach (string side in new[] { "top", "bottom", "left", "right" })
                            settings.Element(w + "pgMar")!.SetAttributeValue(w + side, "720");

                        XElement Paragraph(string text) => new(w + "p", new XElement(w + "r", new XElement(w + "t", text)));
                        XElement Row(int height, XElement content, bool header = false, bool bottom = false) => new(w + "tr",
                            new XElement(w + "trPr", new XElement(w + "cantSplit"),
                                new XElement(w + "trHeight", new XAttribute(w + "val", height * 20),
                                    new XAttribute(w + "hRule", bottom ? heightRule : "exact")),
                                header ? new XElement(w + "tblHeader") : null),
                            new XElement(w + "tc", new XElement(w + "tcPr",
                                new XElement(w + "tcW", new XAttribute(w + "w", "5800"), new XAttribute(w + "type", "dxa")),
                                bottom ? new XElement(w + "vAlign", new XAttribute(w + "val", "bottom")) : null),
                                content));

                        var pictureParagraph = new XElement(w + "p",
                            forcePage ? new XElement(w + "pPr", new XElement(w + "pageBreakBefore")) : null,
                            new XElement(picture));
                        var tailRow = Row(rowHeight, pictureParagraph, bottom: true);
                        tailRow.Element(w + "tc")!.Add(Paragraph(tail));
                        var table = new XElement(w + "tbl",
                            new XElement(w + "tblPr",
                                new XElement(w + "tblW", new XAttribute(w + "w", "5800"), new XAttribute(w + "type", "dxa")),
                                new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
                            new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", "5800"))),
                            Row(60, Paragraph(heading), header: repeat), Row(42, Paragraph("PrecedingRegisterItem.")), tailRow);
                        body.ReplaceNodes(Paragraph("A public manufacturing figure register."), table, settings);
                    });
                var pages = new DocxRenderer(fonts, mode, geometry)
                    .RenderPagesAsync(input, null, default).ToBlockingEnumerable().ToArray();
                var matching = pages.Select((page, index) => (page, index)).Where(x => x.page.Images.Count != 0).ToArray();
                TestAssert.True(matching.Length == 1, $"The {rowHeight}pt {heightRule} row on {pageHeight}pt paper owns one picture page.");
                var (page, index) = matching[0];
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).ToArray();
                var link = page.Annotations.SingleOrDefault(annotation => annotation.Uri == figureUri);
                if (rowHeight <= pageHeight - 72)
                    TestAssert.Equal(figureUri, link.Uri);
                return (index + 1, shows.Count(show => show.Text.Contains(heading, StringComparison.Ordinal)),
                    shows.SingleOrDefault(show => show.Text.Contains(tail, StringComparison.Ordinal)).Y, link);
            }

            var withoutRepeat = Render(repeat: false);
            TestAssert.Equal(2, withoutRepeat.Page);
            TestAssert.True(withoutRepeat.TailY >= 36d, "The complete control row fits the fresh physical page.");
            foreach (var actual in new[] { Render(), Render(forcePage: true), Render(heightRule: "atLeast") })
            {
                TestAssert.Equal(withoutRepeat.Page, actual.Page);
                TestAssert.True(actual.TailY >= 36d,
                    "The optional repeat must leave the complete cantSplit row and its tail inside the fresh page.");
                TestAssert.Equal(0, actual.HeadingCount);
                TestAssert.Equal(withoutRepeat.PictureLink, actual.PictureLink);
            }
            var fitting = Render(rowHeight: 76);
            TestAssert.Equal(2, fitting.Page);
            TestAssert.Equal(1, fitting.HeadingCount);
            TestAssert.True(fitting.TailY >= 36d, "A fitting repeat and complete row still share the page.");
            var explicitBreak = Render(pageHeight: 340, forcePage: true);
            TestAssert.Equal(2, explicitBreak.Page);
            TestAssert.Equal(1, explicitBreak.HeadingCount);
            TestAssert.True(explicitBreak.TailY >= 36d, "An authored page break retains a fitting repeated heading.");
            TestAssert.Equal(1, Render(rowHeight: 160).HeadingCount);
        }
    }

    public static void DocxTableHeaderGroupsAreAdmittedWithTheirKeptHeading()
    {
        foreach (var mode in Modes)
        foreach (int headers in new[] { 2, 3 })
        foreach (double height in new[] { 20d, 30d })
        foreach (bool keep in new[] { false, true })
        foreach (bool boundary in new[] { false, true })
        {
            var source = HeaderGroupDocument(headers, height, boundary, keep, heading: true);
            var layout = Layout(source, mode);
            int sourcePage = boundary ? 2 : 1;
            var tablePages = layout.Pages.Select((page, index) => (page, number: index + 1))
                .Where(pair => pair.page.Items.OfType<DocxTableRowLayout>().Any(row => row.IsHeader)).ToArray();
            TestAssert.Equal(sourcePage, tablePages[0].number);
            foreach (var (page, number) in tablePages)
            {
                var rows = page.Items.OfType<DocxTableRowLayout>().ToArray();
                TestAssert.Equal(headers, rows.Count(row => row.IsHeader));
                TestAssert.True(rows.Take(headers).Select(row => row.RowIndex).SequenceEqual(Enumerable.Range(0, headers)),
                    "Every admitted table page starts with the complete ordered header group.");
                TestAssert.True(rows.Where(row => row.IsHeader).All(row => Text(row) == "H" + row.RowIndex + "=" + sourcePage),
                    "Repeated fields retain the page where the complete source group was admitted.");
            }
            int headingPage = layout.Pages.Select((page, index) => (page, number: index + 1))
                .Single(pair => pair.page.Items.OfType<DocxTextLineLayout>().Any(line => line.Text == "Kept heading")).number;
            TestAssert.Equal(boundary && keep ? 2 : 1, headingPage);
        }
    }

    public static void DocxTableHeaderGroupCountersBindAfterCompleteAdmission()
    {
        foreach (var mode in Modes)
        foreach (int headers in new[] { 2, 3 })
        foreach (int precedingPages in new[] { 0, 8 })
        {
            var source = HeaderGroupDocument(headers, 20d, boundary: true, keep: false, heading: false, precedingPages);
            var layout = Layout(source, mode);
            int sourcePage = precedingPages + 2;
            foreach (var (page, index) in layout.Pages.Select((page, index) => (page, index)))
            foreach (var row in page.Items.OfType<DocxTableRowLayout>().Where(row => DocxTests.GetCellText(row.Cells[0].Cell) != "Filler"))
                TestAssert.Equal(row.IsHeader ? "H" + row.RowIndex + "=" + sourcePage : "B=" + (index + 1), Text(row));
            using var canceled = new CancellationTokenSource(); canceled.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => new DocxLayoutEngine(mode).Create(source, new Measurer(), canceled.Token));
        }
    }

    private static DocxDocument HeaderGroupDocument(int headers, double headerHeight, bool boundary,
        bool keep, bool heading, int precedingPages = 0)
    {
        var rows = new List<DocxTableRow>();
        for (int index = 0; index < headers + 8; index++)
        {
            var paragraph = DocxTests.CreateDocxLayoutParagraph(index < headers ? "H" + index + "={PAGE}" : "B={PAGE}", 10d, 10d);
            rows.Add(new([Cell(paragraph)], index < headers ? headerHeight : 40d)
                { IsHeader = index < headers, CantSplit = true, HeightRuleValue = "exact" });
        }
        var table = new DocxTable("fixed", [80d], rows);
        var blocks = new List<DocxBodyElement>();
        for (int index = 0; index < precedingPages; index++)
        {
            blocks.Add(new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d)));
            blocks.Add(new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null));
        }
        if (boundary)
        {
            var filler = new DocxTable("fixed", [80d], [new DocxTableRow(
                [Cell(DocxTests.CreateDocxLayoutParagraph("Filler", 10d, 10d))], 190d - headers * headerHeight)
                { HeightRuleValue = "exact", CantSplit = true }]);
            blocks.Add(new DocxTableElement(filler));
        }
        if (heading) blocks.Add(new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Kept heading", 10d, 10d) with
            { KeepRules = DocxParagraphKeepRules.Empty with { KeepNext = keep } }));
        blocks.Add(new DocxTableElement(table));
        return DocxTests.CreateLayoutTestDocument(blocks);
    }

    public static void DocxRepeatedTableHeadersAndContinuationPiecesClearWrapTogether()
    {
        DocxTable complete = Table(2);
        var paragraph = DocxTests.CreateDocxLayoutParagraph(
            string.Join(" ", Enumerable.Range(1, 120).Select(index => "W" + index)), 10d, 10d);
        var split = complete with { Rows = [.. complete.Rows.Take(2), new DocxTableRow([Cell(paragraph)], null)] };
        foreach (var mode in Modes)
        foreach (var table in new[] { complete, split })
        {
            var source = Document(table, 0);
            var baseline = Layout(source, mode);
            var page = baseline.Pages[1];
            var nextRows = Rows(page);
            TestAssert.True(nextRows.Length >= 3 && nextRows[0].IsHeader && nextRows[1].IsHeader &&
                !nextRows[2].IsHeader, "The baseline continuation should repeat both headings above its body piece.");
            double groupHeight = nextRows.Take(3).Sum(row => row.Height);
            double pageTop = page.Height - page.MarginTop;
            bool isSplit = ReferenceEquals(table, split);

            foreach (bool vertical in new[] { false, true })
            foreach (bool groupFits in new[] { false, true })
            {
                if (groupFits && isSplit && pageTop - groupHeight - page.MarginBottom < 2d) continue;
                double lowerEdge = groupFits ? pageTop - 1d : page.MarginBottom + groupHeight - 1d;
                var column = new DocxColumnWrapBands();
                if (vertical) column.Vertical = [new(pageTop, lowerEdge)];
                else column.Side = [new(pageTop, lowerEdge, page.MarginLeft,
                    page.Width - page.MarginRight, DocxSideWrapSide.Both)];
                var bands = new Dictionary<int, DocxPageWrapBands>
                {
                    [1] = new(page.ColumnFrames, [column], null, null)
                };
                var placed = new DocxLayoutEngine(mode, wordCompatiblePrintScale: 1d, knownPageCount: 20)
                    .Create(source, new Measurer(), default, floatingWrapBandsByPage: bands);
                var group = Rows(placed.Pages[groupFits ? 1 : 2]);
                if (!groupFits) TestAssert.True(Rows(placed.Pages[1]).Length == 0,
                    "A blocked column or page must not paint an orphaned repeat.");
                TestAssert.Equal(nextRows[2].FragmentIndex, group[2].FragmentIndex);
                TestAssert.Equal(nextRows[2].RowIndex, group[2].RowIndex);
                TestAssert.Equal("H0=1", Text(group[0]));
                TestAssert.Equal("H1=1", Text(group[1]));
                TestAssert.Equal(groupFits ? lowerEdge : pageTop, group[0].Y + group[0].Height);
                TestAssert.Equal(group[0].Y, group[1].Y + group[1].Height);
                TestAssert.Equal(group[1].Y, group[2].Y + group[2].Height);
                if (isSplit)
                {
                    var fragments = placed.Pages.SelectMany(Rows).Where(row => !row.IsHeader).ToArray();
                    var original = baseline.Pages.SelectMany(Rows).Where(row => !row.IsHeader).ToArray();
                    TestAssert.True(original.Select(Text).SequenceEqual(fragments.Select(Text)),
                        "A deferred fragment must keep its source text and order.");
                }
                else TestAssert.Equal(groupFits ? "B=2" : "B=3", Text(group[2]));
            }
        }

        static DocxTableRowLayout[] Rows(DocxLayoutPage page) => page.Items.OfType<DocxTableRowLayout>().ToArray();
    }

    public static void DocxRepeatedTableHeaderFieldsRetainSourcePagesAndBodyPlacement()
    {
        foreach (var mode in Modes)
        foreach (int precedingPages in new[] { 0, 8 })
        foreach (int headerCount in new[] { 1, 2 })
        {
            var table = Table(headerCount);
            var layout = Layout(Document(table, precedingPages), mode);
            var pages = layout.Pages.Select((page, index) => (page, number: index + 1))
                .Where(pair => pair.page.Items.OfType<DocxTableRowLayout>().Any()).ToArray();
            TestAssert.True(pages.Length > 1, "The source table must cross a page boundary.");
            foreach (var (page, number) in pages)
            foreach (var row in page.Items.OfType<DocxTableRowLayout>())
            {
                string text = Text(row);
                if (row.IsHeader)
                {
                    string expected = "H" + row.RowIndex + "=" + pages[0].number.ToString(CultureInfo.InvariantCulture);
                    TestAssert.Equal(expected, text);
                    TestAssert.True(row.Cells[0].TextLines.All(line =>
                        ReferenceEquals(line.SourceParagraph, table.Rows[row.RowIndex].Cells[0].Paragraphs[0])),
                        "Repeated content retains the original paragraph owner.");
                }
                else TestAssert.Equal("B=" + number.ToString(CultureInfo.InvariantCulture), text);
            }
        }
    }

    public static void DocxRepeatedTableHeaderFieldsBindAfterPageAdmission()
    {
        foreach (var mode in Modes)
        {
            var table = Table(1);
            // A single paragraph's large line pitch does not establish its
            // occupied trailing frame. Use an explicit fixed row as the filler.
            var before = new DocxTable("fixed", [80d], [new DocxTableRow(
                [Cell(DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d))], 175d)
                { HeightRuleValue = "exact", HeightValue = "3500", CantSplit = true }]);
            var source = DocxTests.CreateLayoutTestDocument(
                [new DocxTableElement(before), new DocxTableElement(table)]);
            var layout = Layout(source, mode);
            TestAssert.Equal(175d, layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single().Height);
            var headers = layout.Pages.SelectMany(p => p.Items.OfType<DocxTableRowLayout>().Where(r => r.IsHeader)).ToArray();
            TestAssert.True(headers.Length > 1, "The deferred table still repeats its source header.");
            TestAssert.True(headers.All(r => Text(r) == "H0=2"),
                "Bind the admitted source page, not the rejected first-page proposal.");
        }
    }

    public static void DocxRepeatedTableHeaderFieldsKeepMeasuredWidthAcrossDigitBoundary()
    {
        foreach (var mode in Modes)
        foreach (string layoutKind in new[] { "fixed", "autofit" })
        {
            var table = Table(1, narrow: true) with { LayoutValue = layoutKind };
            var layout = Layout(Document(table, 8), mode);
            var headers = layout.Pages.SelectMany(p => p.Items.OfType<DocxTableRowLayout>().Where(r => r.IsHeader)).ToArray();
            TestAssert.True(headers.Length > 1, "Exercise a repeated source row after page9.");
            TestAssert.True(headers.All(r => Text(r) == "H9"), "The source value remains a single digit.");
            foreach (var header in headers.Skip(1))
            {
                TestAssert.Equal(headers[0].Height, header.Height);
                TestAssert.Equal(headers[0].Cells[0].Width, header.Cells[0].Width);
                TestAssert.Equal(headers[0].Cells[0].TextLines.Count, header.Cells[0].TextLines.Count);
            }
        }
    }

    public static void DocxRepeatedTableHeaderFieldsSurviveSplitRowsAndKeepPhysicalImages()
    {
        foreach (var mode in Modes)
        {
            var table = Table(1);
            var header = table.Rows[0];
            var paragraph = header.Cells[0].Paragraphs[0];
            var image = new DocxInlineImage(8d, 8d, "image/png", null, "header.png") { SourceRunIndex = 0 };
            paragraph = paragraph with { Images = [image] };
            header = header with { Cells = [header.Cells[0] with { Paragraphs = [paragraph] }] };
            var body = DocxTests.CreateDocxLayoutParagraph(string.Join(" ", Enumerable.Repeat("word", 120)), 10d, 10d);
            var row = new DocxTableRow([Cell(body)], null);
            table = table with { Rows = [header, row] };
            var layout = Layout(Document(table, 0), mode);
            int repeated = 0;
            foreach (var (page, index) in layout.Pages.Select((p, i) => (p, i)))
            foreach (var placed in page.Items.OfType<DocxTableRowLayout>().Where(r => r.IsHeader))
            {
                repeated++;
                TestAssert.Equal("H0=1", Text(placed));
                TestAssert.Equal(index, placed.Cells[0].InlineImages.Single().PageIndex);
            }
            TestAssert.True(repeated > 1 && layout.Pages.SelectMany(p => p.Items.OfType<DocxTableRowLayout>())
                .Any(r => !r.IsHeader && r.FragmentCount > 1), "Exercise actual body-row continuations.");
        }
    }

    public static void DocxRepeatedTableHeaderNestedFieldsKeepPhysicalImagePages()
    {
        foreach (var mode in Modes)
        {
            var paragraph = DocxTests.CreateDocxLayoutParagraph("Nested={PAGE}", 10d, 10d) with
            { Images = [new DocxInlineImage(8d, 8d, "image/png", null, "nested.png") { SourceRunIndex = 0 }] };
            var nested = new DocxTable("fixed", [80d], [new DocxTableRow([Cell(paragraph)], 20d)]);
            var table = Table(1);
            var headerCell = table.Rows[0].Cells[0] with { Paragraphs = [], BodyElements = [new DocxTableElement(nested)] };
            table = table with { Rows = [table.Rows[0] with { Cells = [headerCell] }, .. table.Rows.Skip(1)] };
            var layout = Layout(Document(table, 0), mode);
            int count = 0;
            foreach (var (page, index) in layout.Pages.Select((p, i) => (p, i)))
            foreach (var header in page.Items.OfType<DocxTableRowLayout>().Where(r => r.IsHeader))
            {
                var row = header.Cells[0].NestedRows.Single();
                TestAssert.Equal("Nested=1", Text(row));
                TestAssert.Equal(index, row.Cells[0].InlineImages.Single().PageIndex);
                count++;
            }
            TestAssert.True(count > 1, "Nested source content must repeat on a later physical page.");
        }
    }

    public static void DocxSplitTableRowKeepsTheCompletePictureClickTarget() =>
        AssertSplitTableRowKeepsPictureClickTarget(childRowCount: 0);

    public static void DocxSplitTableRowKeepsPictureClickTargetInCompleteChildRows()
    {
        AssertSplitTableRowKeepsPictureClickTarget(childRowCount: 1);
        AssertSplitTableRowKeepsPictureClickTarget(childRowCount: 13, checkZeroMinimum: true);
    }

    private static void AssertSplitTableRowKeepsPictureClickTarget(int childRowCount, bool checkZeroMinimum = false)
    {
        const string uri = "https://example.invalid/public-picture";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var geometry in Modes)
        {
            var mode = geometry == OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            DocxDocument Read(bool zeroMinimum = false) =>
                DocxInlineCompositionTests.ReadMutation("InlineBoxMath/inline-picture-link-properties-cell",
                    mode, false, false, (xml, w, _) =>
                {
                    var body = xml.Root!.Element(w + "body")!;
                    var section = body.Element(w + "sectPr")!;
                    var size = section.Element(w + "pgSz")!;
                    size.SetAttributeValue(w + "w", "4800");
                    size.SetAttributeValue(w + "h", "3320");
                    foreach (string edge in new[] { "top", "bottom", "left", "right" })
                        section.Element(w + "pgMar")!.SetAttributeValue(w + edge, "360");
                    var drawing = body.Descendants(w + "drawing")
                        .Single(node => node.Descendants(DrawingNamespace + "hlinkClick").Any());
                    foreach (var extent in new[] { drawing.Descendants(WordprocessingDrawingNamespace + "extent").Single(),
                        drawing.Descendants(DrawingNamespace + "ext").Single() })
                    {
                        extent.SetAttributeValue("cx", "952500");
                        extent.SetAttributeValue("cy", "762000");
                    }
                    var picture = Paragraph(new XElement(drawing));
                    var content = childRowCount == 0 ? picture : TableWithRows(
                        Enumerable.Range(0, childRowCount).Select(index => new XElement(w + "tr", new XElement(w + "tc",
                            index == childRowCount / 2 ? picture : Paragraph(new XElement(w + "t", "Equipment line"))))));
                    var table = TableWithRows([
                        new XElement(w + "tr", new XElement(w + "trPr", new XElement(w + "tblHeader")),
                            new XElement(w + "tc", Paragraph(new XElement(w + "t", "Repeated heading")))),
                        new XElement(w + "tr",
                            zeroMinimum ? new XElement(w + "trPr", new XElement(w + "trHeight",
                                new XAttribute(w + "val", "0"), new XAttribute(w + "hRule", "atLeast"))) : null,
                            new XElement(w + "tc",
                                Labels("Body alpha", "Body bravo", "Body charlie"), content,
                                Labels("Body delta", "Body echo", "Body foxtrot", "Body golf")))]);
                    body.ReplaceNodes(Labels("Opening narrative", "Context ahead"), table, Labels("Ending narrative"), section);

                    XElement TableWithRows(IEnumerable<XElement> rows) => new(w + "tbl",
                        new XElement(w + "tblPr", new XElement(w + "tblW", new XAttribute(w + "w", "4000"), new XAttribute(w + "type", "dxa")),
                            new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed"))),
                        new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", "4000"))), rows);
                    IEnumerable<XElement> Labels(params string[] labels) => labels.Select(label => Paragraph(new XElement(w + "t", label)));
                    XElement Paragraph(XElement content) => new(w + "p",
                        new XElement(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0"))),
                        new XElement(w + "r", content));
                });
            var renderer = new DocxRenderer(resolver, mode, geometry);
            var pages = renderer.RenderPagesAsync(Read(), null, default).ToBlockingEnumerable().ToArray();
            TestAssert.True(pages.Length > 1, "The linked picture belongs to a paginated table.");
            var owner = pages.Skip(1).Single(page => page.Images.Count != 0);
            string imagePaint = "/" + owner.Images.Single().ResourceName + " Do";
            var paint = DocxNoteClippingTests.ReadPhysicalPaintFrames(owner).Single(frame => frame.Block == imagePaint);
            TestAssert.Equal(1, pages.Sum(page => page.Annotations.Count(annotation => annotation.Uri == uri)));
            var link = owner.Annotations.Single(annotation => annotation.Uri == uri);
            TestAssert.True(Math.Abs(link.X - paint.Transform.M31) < .002d && Math.Abs(link.Y - paint.Transform.M32) < .002d &&
                Math.Abs(link.Width - paint.Transform.M11) < .002d && Math.Abs(link.Height - paint.Transform.M22) < .002d,
                "The annotation matches the emitted image on its continuation page.");
            if (checkZeroMinimum)
            {
                var minimum = renderer.RenderPagesAsync(Read(zeroMinimum: true), null, default).ToBlockingEnumerable().ToArray();
                TestAssert.Equal(pages.Length, minimum.Length);
                for (int index = 0; index < pages.Length; index++)
                    TestAssert.True(pages[index].Content == minimum[index].Content &&
                        pages[index].Annotations.SequenceEqual(minimum[index].Annotations),
                        "A zero row minimum preserves page content and the complete picture link.");
            }
        }
    }

    public static void DocxSplitTableRowKeepsCompleteMathAndFollowingProse() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: false);

    public static void DocxSplitTableRowKeepsCompleteNestedTableAndFollowingProse() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true);

    public static void DocxNestedTextRowFollowsItsOwnCantSplit()
    {
        string[] labels = ["Comment line one", "Comment line two", "Comment line three", "Metadata one", "Metadata two"];
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        foreach (int prefix in new[] { 300, 330 })
        foreach (bool cantSplit in new[] { false, true })
        {
            var source = DocxInlineCompositionTests.ReadMutation("docx-omml-table-inline-fraction", OoxPdfDocxMarkupMode.Final,
                false, false, (xml, w, _) =>
                {
                    XAttribute Number(string name, int value) => new(w + name, value);
                    XElement Spacing(int line, string rule) => new(w + "spacing", Number("before", 0), Number("after", 0),
                        Number("line", line), new XAttribute(w + "lineRule", rule));
                    XElement Paragraph(string[] lines, bool trailingBreak)
                    {
                        var run = new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", Number("val", 24))));
                        foreach (string line in lines)
                        {
                            if (run.Elements(w + "t").Any()) run.Add(new XElement(w + "br"));
                            run.Add(new XElement(w + "t", line));
                        }
                        if (trailingBreak) run.Add(new XElement(w + "br"));
                        return new(w + "p", new XElement(w + "pPr", Spacing(240, "auto")), run);
                    }
                    XElement Table(bool keep, params XElement[] children) => new(w + "tbl",
                        new XElement(w + "tblPr", new XElement(w + "tblW", Number("w", 7600), new XAttribute(w + "type", "dxa"))),
                        new XElement(w + "tblGrid", new XElement(w + "gridCol", Number("w", 7600))),
                        new XElement(w + "tr", keep ? new XElement(w + "trPr", new XElement(w + "cantSplit")) : null,
                            new XElement(w + "tc", new XElement(w + "tcPr", new XElement(w + "hideMark")), children)));
                    var body = xml.Root!.Element(w + "body")!;
                    body.ReplaceNodes(new XElement(w + "p", new XElement(w + "pPr", Spacing(prefix * 20, "exact"))),
                        Table(false, Table(cantSplit, Paragraph(labels[..3], false), Paragraph([labels[3]], true),
                            Paragraph([labels[4]], true)), new XElement(w + "p")), Paragraph(["After table"], false),
                        new XElement(w + "sectPr", new XElement(w + "pgSz", Number("w", 10000), Number("h", 10000)),
                            new XElement(w + "pgMar", Number("left", 1200), Number("right", 1200), Number("top", 1200), Number("bottom", 1200))));
                });
            var pages = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            string[] text = pages.Select(DocxPageFootnoteNumberingTests.DecodeText).ToArray();
            int labelsOnFirstPage = cantSplit ? 0 : prefix == 300 ? 4 : 3;
            for (int labelIndex = 0; labelIndex < labels.Length; labelIndex++)
            {
                int page = labelIndex < labelsOnFirstPage ? 0 : 1;
                TestAssert.Contains(labels[labelIndex], text[page]);
                TestAssert.True(!text[1 - page].Contains(labels[labelIndex], StringComparison.Ordinal),
                    "Each line belongs only to its admitted page.");
            }
            TestAssert.Contains("After table", text[1]);
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[1], usePageCoordinates: true);
            double lastCellLine = shows.Single(show => show.Text.Trim() == labels[^1]).Y;
            double followingLine = shows.Single(show => show.Text.Trim() == "After table").Y;
            TestAssert.True(lastCellLine - followingLine is > 12d and < 16d,
                "A hidden cell-end mark adds no extra line after the last soft break.");
        }
    }

    public static void DocxSplitTableRowKeepsRowsOfOversizedChildTable() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12);

    public static void DocxSplitTableRowKeepsRowsOfBorderedChildTable() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true);

    public static void DocxSplitTableRowKeepsRowsOfChildTableWithHeadings()
    {
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childHeadings: true);
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true, childHeadings: true);
    }

    public static void DocxSplitTableRowKeepsParagraphsWithinCompleteChildRows() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true, containedKeep: true);

    public static void DocxSplitTableRowKeepsFittingChildRowGroupsTogether() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true, childRowKeeps: 1);

    public static void DocxSplitTableRowContinuesOversizedChildKeepsBetweenCompleteMerges() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true, childRowKeeps: 7);

    public static void DocxSplitTableRowKeepsTerminalChildRowWithFollowingParagraph() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true, terminalChildKeep: true);

    public static void DocxSplitTableRowContinuesOverheightChildMerge() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true,
            containedKeep: true, overheightChildMerge: true);

    public static void DocxSplitTableRowKeepsAdjacentParagraphsAroundChildTable() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true,
            containedKeep: true, overheightChildMerge: true, directParagraphKeeps: true);

    public static void DocxSplitTableRowKeepsParagraphWithChildTableStart() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true,
            containedKeep: true, overheightChildMerge: true, keepLeadingChild: true);

    public static void DocxSplitTableRowKeepsBothEndsOfOverheightChildMerge() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true,
            containedKeep: true, terminalChildKeep: true, overheightChildMerge: true, keepLeadingChild: true);

    public static void DocxSplitTableRowContinuesWhenTerminalChildKeepCannotFit() =>
        AssertTableRowKeepsCompleteMathAndFollowingProse(nested: true, additionalChildRows: 12, childGrid: true,
            containedKeep: true, terminalChildKeep: true, overheightChildMerge: true, keepLeadingChild: true, longSuccessor: true);

    private static void AssertTableRowKeepsCompleteMathAndFollowingProse(bool nested, int additionalChildRows = 0,
        bool childGrid = false, bool childHeadings = false, bool containedKeep = false, int childRowKeeps = 0,
        bool terminalChildKeep = false, bool overheightChildMerge = false, bool directParagraphKeeps = false,
        bool keepLeadingChild = false, bool longSuccessor = false)
    {
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var geometry in Modes)
        foreach (string kind in new[] { "display", "inline" })
        {
            var mode = geometry == OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup;
            var source = DocxInlineCompositionTests.ReadMutation("docx-omml-table-" + kind + "-fraction",
                mode, false, false, (xml, w, _) =>
                {
                    var body = xml.Root!.Element(w + "body")!;
                    var section = body.Descendants(w + "sectPr").Last();
                    var size = section.Element(w + "pgSz")!;
                    size.SetAttributeValue(w + "w", "7200");
                    size.SetAttributeValue(w + "h", "3640");
                    foreach (string edge in new[] { "top", "bottom", "left", "right" })
                        section.Element(w + "pgMar")!.SetAttributeValue(w + edge, "360");
                    var table = body.Element(w + "tbl")!;
                    var row = table.Element(w + "tr")!;
                    var cell = row.Element(w + "tc")!;
                    var formula = cell.Element(w + "p")!;
                    formula.AddBeforeSelf(Enumerable.Range(1, 8).Select(i => Paragraph("Report line " + i.ToString("D2", CultureInfo.InvariantCulture))));
                    formula.AddAfterSelf(Enumerable.Range(9, 8).Select(i => Paragraph("Report line " + i.ToString("D2", CultureInfo.InvariantCulture))));
                    if (nested)
                    {
                        var properties = new XElement(table.Element(w + "tblPr")!);
                        properties.Element(w + "tblW")!.SetAttributeValue(w + "w", "4800");
                        if (childGrid)
                        {
                            properties.Element(w + "tblBorders")?.Remove();
                            properties.Add(new XElement(w + "tblBorders",
                                new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(edge =>
                                    new XElement(w + edge, new XAttribute(w + "val", "single"), new XAttribute(w + "sz", "12")))));
                        }
                        var caption = new XElement(w + "tr", new XElement(w + "tc", Paragraph("Nested caption")));
                        if (childHeadings)
                            caption.AddFirst(new XElement(w + "trPr", new XElement(w + "tblHeader")));
                        XElement? details = childHeadings && childGrid ? new XElement(w + "tr",
                            new XElement(w + "trPr", new XElement(w + "tblHeader")),
                            new XElement(w + "tc", Paragraph("Nested details"))) : null;
                        int beforeCount = additionalChildRows / 3;
                        var grid = new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", "4800")));
                        var childTable = new XElement(w + "tbl", properties, grid,
                            caption, details,
                            Enumerable.Range(1, beforeCount).Select(ChildRow),
                            new XElement(w + "tr", new XElement(w + "tc", new XElement(formula))),
                            Enumerable.Range(beforeCount + 1, additionalChildRows - beforeCount).Select(ChildRow));
                        if (terminalChildKeep)
                            childTable.Elements(w + "tr").Last().Descendants(w + "pPr").Single().Add(new XElement(w + "keepNext"));
                        if (childRowKeeps > 0 || overheightChildMerge)
                        {
                            grid.Element(w + "gridCol")!.SetAttributeValue(w + "w", "3600");
                            grid.Add(new XElement(w + "gridCol", new XAttribute(w + "w", "1200")));
                            var rows = childTable.Elements(w + "tr").ToArray();
                            int firstMerged = beforeCount;
                            int lastMerged = firstMerged + 2;
                            foreach (var kept in rows.Skip(lastMerged).Take(childRowKeeps))
                                kept.Descendants(w + "pPr").Single().Add(new XElement(w + "keepNext"));
                            for (int index = 0; index < rows.Length; index++)
                            {
                                var props = new XElement(w + "tcPr", new XElement(w + "tcW",
                                    new XAttribute(w + "w", "1200"), new XAttribute(w + "type", "dxa")));
                                if (index >= firstMerged && (index <= lastMerged || overheightChildMerge))
                                    props.Add(new XElement(w + "vMerge", index == firstMerged ? new XAttribute(w + "val", "restart") : null));
                                rows[index].Add(new XElement(w + "tc", props, index == firstMerged ? Paragraph("Group total") : new XElement(w + "p")));
                            }
                        }
                        formula.ReplaceWith(childTable);

                        XElement ChildRow(int number)
                        {
                            var paragraph = Paragraph("Nested row " + number.ToString("D2", CultureInfo.InvariantCulture));
                            var childCell = new XElement(w + "tc", paragraph);
                            if (containedKeep && number == 5)
                            {
                                paragraph.Element(w + "pPr")!.Add(new XElement(w + "keepNext"));
                                childCell.Add(Paragraph("Kept detail"));
                            }
                            return new XElement(w + "tr", childCell);
                        }
                    }
                    row.AddBeforeSelf(new XElement(w + "tr", new XElement(w + "trPr", new XElement(w + "tblHeader")),
                        new XElement(w + "tc", Paragraph("Repeated heading"))));
                    body.ReplaceNodes(Paragraph("Opening report"), table, Paragraph("Closing report"), section);

                    XElement Paragraph(string text)
                    {
                        bool keep = directParagraphKeeps && text is ("Report line 06" or "Report line 14") ||
                            keepLeadingChild && text == "Report line 08";
                        if (longSuccessor && text == "Report line 09")
                            text += " " + string.Join(" ", Enumerable.Range(1, 20).Select(number =>
                                "Clause" + number.ToString("D2", CultureInfo.InvariantCulture) + " describes a measured operating condition."));
                        return new XElement(w + "p",
                            new XElement(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", "0"), new XAttribute(w + "after", "0")),
                                keep ? new XElement(w + "keepNext") : null),
                            new XElement(w + "r", new XElement(w + "t", text)));
                    }
                });
            var renderer = new DocxRenderer(resolver, mode, geometry);
            var pages = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            var text = pages.Select(page => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true).Where(show => show.Y >= 0d && show.Y <= page.Height).Select(show => show.Text))).ToArray();
            TestAssert.True(additionalChildRows == 0 ? pages.Length is 2 or 3 : pages.Length > 2,
                "The short table continues across the available pages.");
            TestAssert.Contains("Report line 01", text[0]);
            TestAssert.Contains("Repeated heading", text[1]);
            TestAssert.Contains("Closing report", text[^1]);
            for (int line = 1; line <= 16; line++)
            {
                string label = "Report line " + line.ToString("D2", CultureInfo.InvariantCulture);
                TestAssert.Equal(1, text.Sum(page => page.AsSpan().Count(label)));
            }
            if (directParagraphKeeps)
            {
                TestAssert.Contains("Report line 07", text.Single(page => page.Contains("Report line 06", StringComparison.Ordinal)));
                TestAssert.Contains("Report line 15", text.Single(page => page.Contains("Report line 14", StringComparison.Ordinal)));
            }
            if (keepLeadingChild)
            {
                string owner = text.Single(page => page.Contains("Report line 08", StringComparison.Ordinal));
                TestAssert.Contains("Nested caption", owner);
                TestAssert.True(!owner.Contains("Report line 09", StringComparison.Ordinal),
                    "The keep selects the child start before the next direct paragraph.");
            }
            if (longSuccessor)
            {
                string printed = string.Concat(text);
                int previous = printed.IndexOf("Report line 09", StringComparison.Ordinal);
                for (int number = 1; number <= 20; number++)
                {
                    string marker = "Clause" + number.ToString("D2", CultureInfo.InvariantCulture);
                    TestAssert.Equal(1, printed.AsSpan().Count(marker));
                    int position = printed.IndexOf(marker, StringComparison.Ordinal);
                    TestAssert.True(position > previous, "The wrapped successor retains its source order.");
                    previous = position;
                }
                TestAssert.True(previous < printed.IndexOf("Report line 10", StringComparison.Ordinal),
                    "The next paragraph follows the wrapped successor.");
            }
            var math = pages.Select(page => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true, honorActualText: false,
                fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Where(show => show.Y >= 0d && show.Y <= page.Height).Select(show => show.Text))).ToArray();
            string glyphs = math.Single(line => line.Length != 0);
            TestAssert.Equal("x+2y", glyphs.Normalize(System.Text.NormalizationForm.FormKC));
            if (nested)
            {
                TestAssert.Equal(1, text.Sum(page => page.AsSpan().Count("Nested caption")));
                if (terminalChildKeep && !longSuccessor)
                    TestAssert.Contains("Report line 09", text.Single(page => page.Contains("Nested row 12", StringComparison.Ordinal)));
                if (overheightChildMerge)
                {
                    TestAssert.Equal(1, text.Sum(page => page.AsSpan().Count("Group total")));
                    int restart = Array.FindIndex(text, page => page.Contains("Group total", StringComparison.Ordinal));
                    TestAssert.Contains("Nested row 04", text[restart]);
                    TestAssert.True(text.Skip(restart + 1).Any(page => page.Contains("Nested row 12", StringComparison.Ordinal)),
                        "The merged cell continues while its neighbor rows retain their text.");
                }
                if (childHeadings && childGrid)
                    TestAssert.Equal(1, text.Sum(page => page.AsSpan().Count("Nested details")));
                if (containedKeep)
                {
                    TestAssert.Equal(1, text.Sum(page => page.AsSpan().Count("Kept detail")));
                    TestAssert.Contains("Nested row 05", text.Single(page => page.Contains("Kept detail", StringComparison.Ordinal)));
                }
                if (childRowKeeps > 0)
                {
                    TestAssert.Equal(1, text.Sum(page => page.AsSpan().Count("Group total")));
                    int groupPage = Array.IndexOf(math, glyphs);
                    string group = text[groupPage];
                    foreach (string label in new[] { "Group total", "Nested row 04", "Nested row 05" })
                        TestAssert.Contains(label, group);
                    if (childRowKeeps == 1) TestAssert.Contains("Nested row 06", group);
                    else TestAssert.True(text.Skip(groupPage + 1).Any(page => page.Contains("Nested row 12", StringComparison.Ordinal)),
                        "The oversized keep continues on a later page with its remaining rows.");
                }
                if (additionalChildRows == 0)
                    TestAssert.Contains("Nested caption", text[Array.IndexOf(math, glyphs)]);
                for (int line = 1; line <= additionalChildRows; line++)
                {
                    string label = "Nested row " + line.ToString("D2", CultureInfo.InvariantCulture);
                    TestAssert.Equal(1, text.Sum(page => page.AsSpan().Count(label)));
                }
            }
        }
    }

    private static readonly OoxPdfDocxMarkupGeometryMode[] Modes =
    [OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup];

    private sealed class Measurer : IDocxTextMeasurer, IDocxStaticTextMetricsProvider
    {
        public double MeasureText(DocxTextRun? run, string text, double size) => text.Length * 5d;
        public double MeasureWindowsAscender(DocxTextRun? run, double size) => 8d;
        public double MeasureWindowsDescender(DocxTextRun? run, double size) => 2d;
    }

    private static DocxLayout Layout(DocxDocument document, OoxPdfDocxMarkupGeometryMode mode) =>
        // Keep admission geometry fixed across modes in these semantic tests.
        // Independent source/PDF controls exercise the actual public print scale.
        new DocxLayoutEngine(mode, wordCompatiblePrintScale: 1d, knownPageCount: 20).Create(document, new Measurer(), default);

    private static DocxTableCell Cell(DocxParagraph paragraph) =>
        new([paragraph], null, null, null, null, [],
            DocxTableCellMargins.Empty with { LeftPoints = 0d, RightPoints = 0d, TopPoints = 0d, BottomPoints = 0d });

    private static DocxTable Table(int headers, bool narrow = false)
    {
        var rows = new List<DocxTableRow>();
        for (int i = 0; i < headers + 8; i++)
        {
            var paragraph = DocxTests.CreateDocxLayoutParagraph(i < headers
                ? narrow ? "H{PAGE}" : "H" + i + "={PAGE}" : narrow ? "B" : "B={PAGE}", 10d, 10d);
            rows.Add(new([Cell(paragraph)], i < headers ? null : 40d) { IsHeader = i < headers, CantSplit = true });
        }
        return new("fixed", [narrow ? 11d : 80d], rows);
    }

    private static DocxDocument Document(DocxTable table, int precedingPages)
    {
        var blocks = new List<DocxBodyElement>();
        for (int i = 0; i < precedingPages; i++)
        {
            blocks.Add(new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d)));
            blocks.Add(new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null));
        }
        blocks.Add(new DocxTableElement(table));
        return DocxTests.CreateLayoutTestDocument(blocks);
    }

    private static string Text(DocxTableRowLayout row) => string.Concat(row.Cells[0].TextLines.Select(line => line.Text));
}
