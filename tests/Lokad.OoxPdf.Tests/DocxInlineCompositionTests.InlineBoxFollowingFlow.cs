using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxInlineBoxFollowingFlowMatchesIndependentWord()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent following-flow origins use installed Windows fonts.");
        CheckInlineBoxReference("inline-box-following-flow-office.json", InlineBoxChecks.FollowingOrigins);
    }

    public static void DocxInlineBoxOccupiedFramesOwnZeroSpacingAdmissionInBodyAndCells()
    {
        var box = new DocxInlineTextBox("1371600", "457200")
        { BodyElements = [new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Inside", 10d, 12d))] };
        var owner = new DocxParagraph([], [], null, DocxTextAlignment.Left, null, 0d, 0d, 1d,
            null, DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, null) { InlineTextBoxes = [box] };
        var following = DocxTests.CreateDocxLayoutParagraph("Following", 12d, 12d);
        var paragraphs = new[] { owner, owner with { }, following };
        foreach (bool cell in new[] { false, true })
        {
            var table = new DocxTable(null, [200d], [new DocxTableRow([
                new DocxTableCell(paragraphs, null, null, null, null, [], DocxTableCellMargins.Empty)], null)]);
            DocxDocument document = new(300d, cell ? 166d : 156d, 36d, 36d, 36d, 36d, DocxPageSettings.Empty, [], [], [],
                cell ? [new DocxTableElement(table)] : paragraphs.Select(paragraph => (DocxBodyElement)new DocxParagraphElement(paragraph)).ToArray());
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default);
            TestAssert.Equal(1, layout.Pages.Count);
            var row = layout.Pages[0].Items.OfType<DocxTableRowLayout>().SingleOrDefault();
            var boxes = cell ? row!.Cells.Single().InlineTextBoxes : layout.Pages[0].Items.OfType<DocxInlineTextBoxLayout>().ToArray();
            TestAssert.Equal(2, boxes.Count);
            TestAssert.True(Math.Abs(boxes[0].BoxTop - boxes[0].BoxHeight - boxes[1].BoxTop) < .001d,
                "Zero paragraph spacing joins complete box frames without an extra gap.");
            if (cell)
            {
                var placed = row!.Cells.Single();
                var line = placed.TextLines.Single(text => text.Text.Trim() == "Following");
                TestAssert.True(DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top) &&
                    Math.Abs(top - (boxes[1].BoxTop - boxes[1].BoxHeight)) < .001d && bottom >= placed.Y - .001d,
                    "The following line starts below the complete boxes and fits the measured row.");
                var tight = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                    .Create(document with { PageHeightPoints = 156d }, new DocxTests.FamilyWidthTextMeasurer(), default);
                TestAssert.Equal(2, tight.Pages.Count);
                var first = tight.Pages[0].Items.OfType<DocxTableRowLayout>().Single().Cells.Single();
                var next = tight.Pages[1].Items.OfType<DocxTableRowLayout>().Single().Cells.Single();
                TestAssert.Equal(2, first.InlineTextBoxes.Count);
                TestAssert.Equal(0, next.InlineTextBoxes.Count);
                TestAssert.Equal("Following", next.TextLines.Single().Text.Trim());
            }
        }
    }

    public static void DocxSplitCellsKeepStandaloneBoxesWithAdjacentParagraphs()
    {
        var box = new DocxInlineTextBox("1041400", "457200")
        {
            BodyElements = [new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Inside", 10d, 12d))]
        };
        var keepNext = DocxParagraphKeepRules.Empty with { KeepNext = true };
        foreach (bool keepBefore in new[] { true, false })
        {
            var witnesses = Enumerable.Range(1, 10)
                .Select(index => DocxTests.CreateDocxLayoutParagraph($"ROW {index}", 12d, 24d)).ToList();
            var drawing = DocxTests.CreateDocxLayoutParagraph("", 12d, 24d, keepRules: keepBefore ? null : keepNext)
                with { Runs = [], InlineTextBoxes = [box] };
            const string label = "Kept with box";
            var text = DocxTests.CreateDocxLayoutParagraph(label, 12d, 24d, keepRules: keepBefore ? keepNext : null);
            witnesses.AddRange(keepBefore ? [text, drawing] : [drawing, text]);
            var cell = new DocxTableCell(witnesses, null, null, null, null, [], DocxTableCellMargins.Empty);
            var table = new DocxTable(null, [330d], [new DocxTableRow([cell], null)]);
            var source = new DocxDocument(612d, 220d, 36d, 36d, 36d, 36d, DocxPageSettings.Empty, [], [], [], [new DocxTableElement(table)]);
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default);

            var fragments = layout.Pages.Select(page => page.Items.OfType<DocxTableRowLayout>().Single().Cells.Single()).ToArray();
            TestAssert.Equal(3, fragments.Length);
            foreach (var early in fragments.Take(2))
            {
                TestAssert.Equal(0, early.InlineTextBoxes.Count);
                TestAssert.True(early.TextLines.All(line => line.Text.Trim() != label),
                    "The text in the keep group does not paint on a preceding page.");
            }
            var placed = fragments[2].InlineTextBoxes.Single();
            var kept = fragments[2].TextLines.Single(line => line.Text.Trim() == label);
            TestAssert.True(DocxInlineLineGeometry.TryGetOccupiedBounds(kept, out double bottom, out double top),
                "The kept text has a measured line frame.");
            TestAssert.True(keepBefore ? placed.BoxTop <= bottom + .001d : top <= placed.BoxTop - placed.BoxHeight + .001d,
                "The source-owned text and box share a page without overlapping.");
        }
    }

    public static void DocxSplitCellsDeferWholeDrawingWhileSiblingAdvances()
    {
        var box = new DocxInlineTextBox("1041400", "457200")
        {
            BodyElements = new[] { "BOX KEY", "MIDDLE", "BOX TAIL" }
                .Select(text => (DocxBodyElement)new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)))
                .ToArray()
        };
        var owner = DocxTests.CreateDocxLayoutParagraph("", 12d, 24d) with { Runs = [], InlineTextBoxes = [box] };
        var witnesses = Enumerable.Range(1, 11)
            .Select(index => DocxTests.CreateDocxLayoutParagraph($"ROW {index}", 12d, 18d)).ToArray();
        var row = new DocxTableRow([
            new DocxTableCell(witnesses, null, null, null, null, [], DocxTableCellMargins.Empty),
            new DocxTableCell([owner], null, null, null, null, [], DocxTableCellMargins.Empty),
        ], null);
        DocxBodyElement[] body = [
            ..Enumerable.Range(1, 5).Select(index => new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph($"BEFORE {index}", 12d, 24d))),
            new DocxTableElement(new DocxTable(null, [330d, 170d], [row])),
            new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("AFTER", 12d, 24d)),
        ];
        var source = new DocxDocument(612d, 220d, 36d, 36d, 36d, 36d, DocxPageSettings.Empty, [], [], [], body);
        var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default);

        var fragments = layout.Pages.Select(page => page.Items.OfType<DocxTableRowLayout>().Single()).ToArray();
        TestAssert.Equal(3, fragments.Length);
        TestAssert.Equal("ROW 1", fragments[0].Cells[0].TextLines.Single().Text.Trim());
        TestAssert.Equal(0, fragments[0].Cells[1].InlineTextBoxes.Count);
        var admitted = fragments[1].Cells[1];
        var placed = admitted.InlineTextBoxes.Single();
        TestAssert.True(placed.BoxTop <= admitted.Y + admitted.Height + .001d && placed.BoxTop - placed.BoxHeight >= admitted.Y - .001d,
            "The continuing cell owns the complete box frame.");
        TestAssert.Equal(0, fragments[2].Cells[1].InlineTextBoxes.Count);
    }

    public static void DocxOversizedCellTextBoxPreservesWholeChildLines()
    {
        string[] labels = Enumerable.Range(1, 15).Select(index => $"Child {index}").ToArray();
        var source = ReadMutation("InlineBoxMath/inline-box-boxed-text-valid", OoxPdfDocxMarkupMode.Final, false, false, (xml, w, _) =>
        {
            var content = xml.Descendants(w + "txbxContent").Single();
            var box = new XElement(content.Ancestors(w + "drawing").First());
            box.Descendants(OoxNamespaces.DrawingNamespace + "ln").Remove();
            foreach (var extent in box.Descendants().Where(node => node.Name.LocalName is "extent" or "ext"))
                if (extent.Attribute("cy") is not null)
                {
                    extent.SetAttributeValue("cy", 180 * 12700);
                    extent.SetAttributeValue("cx", 82 * 12700);
                }
            foreach (var properties in box.Descendants().Where(node => node.Name.LocalName == "bodyPr"))
                foreach (string inset in new[] { "lIns", "rIns", "tIns", "bIns" }) properties.SetAttributeValue(inset, 0);
            box.Descendants(w + "txbxContent").Single().ReplaceNodes(labels.Select(label =>
                new XElement(w + "p",
                    new XElement(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "line", 240),
                        new XAttribute(w + "lineRule", "exact"), new XAttribute(w + "before", 0), new XAttribute(w + "after", 0))),
                    new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", 20))),
                        new XElement(w + "t", label)))));
            string[] edges = ["top", "bottom", "left", "right"];
            var table = new XElement(w + "tbl",
                new XElement(w + "tblPr", new XElement(w + "tblCellMar", edges.Select(edge => new XElement(w + edge,
                    new XAttribute(w + "w", 0), new XAttribute(w + "type", "dxa"))))),
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 3400))),
                new XElement(w + "tr", new XElement(w + "tc", new XElement(w + "p", new XElement(w + "r", box)))));
            xml.Descendants(w + "body").Single().ReplaceNodes(table, new XElement(w + "sectPr",
                new XElement(w + "pgSz", new XAttribute(w + "w", 12240), new XAttribute(w + "h", 4400)),
                new XElement(w + "pgMar", edges.Select(edge => new XAttribute(w + edge, 720)))));
        });
        var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
        TestAssert.Equal(2, pages.Length);
        for (int page = 0; page < pages.Length; page++)
        {
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[page], usePageCoordinates: true);
            var expected = page == 0 ? labels.Take(12) : labels.Skip(12);
            TestAssert.Equal(string.Join("|", expected), string.Join("|", shows.Select(show => show.Text.Trim()).Where(text => text.Length != 0)));
        }
    }

    public static void DocxOversizedCellTextBoxKeepsPictureWithItsChildLine()
    {
        string path = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "InlineBoxMath", "oversized-cell-box-picture.docx");
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
                .RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(3, pages.Length);
            var paints = pages.SelectMany((page, index) => DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Where(frame => page.Images.Any(image => frame.Block == $"/{image.ResourceName} Do"))
                .Select(frame => (Page: index, Frame: frame))).ToArray();
            TestAssert.Equal(1, paints.Length);
            var (owner, paint) = paints.Single();
            var m = paint.Transform;
            TestAssert.True(m.M31 >= paint.Clip.X - .01d && m.M31 + m.M11 <= paint.Clip.X + paint.Clip.Width + .01d &&
                m.M32 >= paint.Clip.Y - .01d && m.M32 + m.M22 <= paint.Clip.Y + paint.Clip.Height + .01d,
                "The image's entire painted rectangle belongs to one source-window clip.");
            var labels = pages.SelectMany((page, index) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Where(show => show.Text.Trim() == "MIDDLE").Select(_ => index));
            TestAssert.True(labels.SequenceEqual([owner]), "The picture's companion word appears once on the same page.");
        }
    }

    public static void DocxOversizedCellTextBoxKeepsNestedTableInOneWindow()
    {
        string path = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "InlineBoxMath", "oversized-cell-box-table.docx");
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
                .RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(3, pages.Length);
            int tablePage = Enumerable.Range(0, pages.Length).Single(index =>
                ReadVisibleFilledRectangles(pages[index]).Any(fill => Math.Abs(fill.Width - 72d) < .01d));
            var words = pages.SelectMany((page, index) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Select(show => show.Text.Trim()).Where(text => text.Contains("NESTED", StringComparison.Ordinal) ||
                                                              text.Contains("TOKEN", StringComparison.Ordinal))
                .Select(text => (Page: index, Text: text))).ToArray();
            TestAssert.Equal("NESTED TOKEN", string.Join(" ", words.Select(label => label.Text)));
            TestAssert.True(words.All(label => label.Page == tablePage),
                "The entire painted table fill and both words belong to one page.");
        }
    }

    public static void DocxOversizedCellTextBoxContinuesNestedRows()
    {
        CheckOversizedCellTextBoxRows(separated: false, mergeRows: 0);
        CheckOversizedCellTextBoxRows(separated: true, mergeRows: 0);
    }

    public static void DocxOversizedCellTextBoxContinuesOverheightMerge()
    {
        CheckOversizedCellTextBoxRows(separated: false, mergeRows: 18);
        CheckOversizedCellTextBoxRows(separated: false, mergeRows: 3);
    }

    private static void CheckOversizedCellTextBoxRows(bool separated, int mergeRows)
    {
        string prefix = mergeRows == 0 ? "BOXROW" : "NROW";
        string[] labels = Enumerable.Range(1, 18).Select(number => $"{prefix}{number:00}").ToArray();
        string[] expectedPaint = mergeRows == 0 ? ["BOX KEY", .. labels, "BOX TAIL"]
            : ["BOX KEY", labels[0], "ID", .. labels.Skip(1), "BOX TAIL"];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var source = ReadMutation("InlineBoxMath/oversized-cell-box-table", mode, false, false, (xml, w, _) =>
            {
                var content = xml.Descendants(w + "txbxContent").Single();
                var drawing = content.Ancestors(w + "drawing").First();
                foreach (var extent in drawing.Descendants().Where(node => node.Name.LocalName is "extent" or "ext"))
                    if (extent.Attribute("cy") is not null) extent.SetAttributeValue("cy", 400 * 12700);

                var table = content.Element(w + "tbl")!;
                var row = table.Element(w + "tr")!;
                row.Remove();
                var borders = new XElement(w + "tblBorders", new[] { "top", "left", "bottom", "right", "insideH" }.Select(edge =>
                    new XElement(w + edge, new XAttribute(w + "val", "single"), new XAttribute(w + "sz", 16),
                        new XAttribute(w + "color", "D01030"))));
                table.Element(w + "tblPr")!.Element(w + "tblW")!.AddAfterSelf(borders);
                if (mergeRows != 0)
                {
                    var grid = table.Element(w + "tblGrid")!;
                    grid.Element(w + "gridCol")!.SetAttributeValue(w + "w", 1040);
                    grid.Add(new XElement(w + "gridCol", new XAttribute(w + "w", 400)));
                }
                var spacer = new XElement(content.Elements(w + "p").First());
                spacer.Descendants(w + "t").Single().Value = " ";
                int rowNumber = 0;
                foreach (string[] chunk in labels.Chunk(separated ? 6 : labels.Length))
                {
                    if (chunk[0] != labels[0]) table.AddBeforeSelf(new XElement(spacer));
                    var child = new XElement(table);
                    foreach (string label in chunk)
                    {
                        rowNumber++;
                        var copy = new XElement(row);
                        copy.Descendants(w + "t").Single().Value = label;
                        if (mergeRows != 0)
                        {
                            var firstCell = copy.Element(w + "tc")!;
                            firstCell.Element(w + "tcPr")!.Element(w + "tcW")!.SetAttributeValue(w + "w", 1040);
                            var mergeCell = new XElement(firstCell);
                            var properties = mergeCell.Element(w + "tcPr")!;
                            properties.Element(w + "tcW")!.SetAttributeValue(w + "w", 400);
                            properties.Element(w + "shd")!.SetAttributeValue(w + "fill", "EDA4CF");
                            if (rowNumber <= mergeRows)
                                properties.Add(new XElement(w + "vMerge", rowNumber == 1 ? new XAttribute(w + "val", "restart") : null));
                            if (rowNumber == 1) mergeCell.Descendants(w + "t").Single().Value = "ID";
                            else mergeCell.Element(w + "p")!.Elements(w + "r").Remove();
                            copy.Add(mergeCell);
                        }
                        child.Add(copy);
                    }
                    table.AddBeforeSelf(child);
                }
                table.Remove();
            });
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            var pages = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            var painted = pages.Select((page, index) => (Page: index, Labels: DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true).Select(show => show.Text.Trim()).Where(text => expectedPaint.Contains(text)).ToArray())).ToArray();
            TestAssert.True(expectedPaint.SequenceEqual(painted.SelectMany(page => page.Labels)),
                "The box and every table label paint exactly once in source order.");
            foreach (var (index, found) in painted.Where(page => page.Labels.Length != 0))
                PortableRenderingTests.ReadPaintedSourceLabels(pages[index], found);
            TestAssert.True(painted.Count(page => page.Labels.Any(text => text.StartsWith(prefix, StringComparison.Ordinal))) > 1,
                "The tall table continues across page windows.");
            if (separated)
                foreach (string[] chunk in labels.Chunk(6))
                    TestAssert.True(painted.Any(page => chunk.All(label => page.Labels.Contains(label))),
                        "A fitting bordered table stays in its own page window.");
            if (mergeRows == 3)
            {
                var leading = painted.Single(page => page.Labels.Contains("ID"));
                TestAssert.True(labels.Take(mergeRows).All(leading.Labels.Contains),
                    "A fitting vertical merge occupies one page window.");
            }
        }
    }

    public static void DocxOversizedStackedCellBoxKeepsItsParagraphInk()
    {
        string path = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "InlineBoxMath", "oversized-cell-box-sibling-text.docx");
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
                .RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable().ToArray();
            var owner = pages.Single(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Any(show => show.Text.Trim() == "SIDE MARK"));
            TestAssert.Equal(8, PortableRenderingTests.ReadPaintedSourceLabel(owner, "SIDE MARK").Count);
        }
    }

    public static void DocxCellInlineBoxesUseAuthoredTabOrReserveStackedDepth()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (stacked, prefixLines, standalone, paddedContinuation) in new[]
        {
            (false, 0, false, false), (true, 0, false, false), (true, 10, false, false), (true, 11, true, false), (true, 8, true, true),
        })
        {
            var source = ReadMutation("InlineBoxMath/inline-box-boxed-text-valid", mode, false, false, (xml, w, _) =>
            {
                var content = xml.Descendants(w + "txbxContent").Single();
                var drawing = content.Ancestors(w + "drawing").First();
                var box = new XElement(drawing);
                box.Descendants(OoxNamespaces.DrawingNamespace + "ln").Remove();
                foreach (var extent in box.Descendants().Where(node => node.Name.LocalName is "extent" or "ext"))
                    if (extent.Attribute("cy") is not null)
                    {
                        extent.SetAttributeValue("cy", (stacked ? 36 : 19) * 12700);
                        extent.SetAttributeValue("cx", 82 * 12700);
                    }
                foreach (var properties in box.Descendants().Where(node => node.Name.LocalName == "bodyPr"))
                    foreach (string inset in new[] { "lIns", "rIns", "tIns", "bIns" }) properties.SetAttributeValue(inset, 0);
                box.Descendants(w + "txbxContent").Single().ReplaceNodes((stacked ? new[] { "BOX KEY", "MIDDLE", "BOX TAIL" } : ["BOX KEY"])
                    .Select(label => Paragraph(label, 240, 20)));

                var heading = Paragraph("CELL HEADING", 480, 24);
                if (standalone)
                    heading.Elements(w + "r").Remove();
                else
                {
                    heading.Element(w + "pPr")!.Add(new XElement(w + "tabs", new XElement(w + "tab",
                        new XAttribute(w + "val", "left"), new XAttribute(w + "pos", 2000))));
                    heading.Add(new XElement(w + "r", new XElement(w + "tab")));
                }
                heading.Add(new XElement(w + "r", box));
                string[] edges = ["top", "bottom", "left", "right"];
                var header = new XElement(w + "tr", new XElement(w + "tc", heading));
                if (prefixLines > 0)
                    heading.AddBeforeSelf(Enumerable.Range(1, prefixLines).Select(line => Paragraph($"BODY {line}", 480, 24)));
                if (paddedContinuation)
                {
                    var second = new XElement(heading);
                    second.Descendants(w + "txbxContent").Single().ReplaceNodes(new[] { "SECOND KEY", "SECOND MID", "SECOND TAIL" }
                        .Select(label => Paragraph(label, 240, 20)));
                    second.Descendants().Single(element => element.Name.LocalName == "docPr").SetAttributeValue("id", 71);
                    heading.AddAfterSelf(second);
                    header.Element(w + "tc")!.AddFirst(new XElement(w + "tcPr", new XElement(w + "tcMar", Width("top", 240))));
                }
                if (!stacked) header.AddFirst(new XElement(w + "trPr", new XElement(w + "tblHeader")));
                var table = new XElement(w + "tbl",
                    new XElement(w + "tblPr", Width("tblW", 4000), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")),
                        new XElement(w + "tblCellMar", edges.Select(edge => Width(edge, 0)))),
                    new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 4000))), header);
                if (!stacked)
                    table.Add(new XElement(w + "tr", new XElement(w + "tc",
                        Enumerable.Range(1, 13).Select(line => Paragraph($"BODY {line}", 480, 24)))));
                var body = xml.Descendants(w + "body").Single();
                body.ReplaceNodes(table, Paragraph("AFTER THE TABLE", 480, 24), new XElement(w + "sectPr",
                    new XElement(w + "pgSz", new XAttribute(w + "w", 12240), new XAttribute(w + "h", 4400)),
                    new XElement(w + "pgMar", edges.Select(edge => new XAttribute(w + edge, 720)))));

                XElement Width(string name, int twips) => new(w + name,
                    new XAttribute(w + "w", twips), new XAttribute(w + "type", "dxa"));
                XElement Paragraph(string text, int height, int size) =>
                    new(w + "p", new XElement(w + "pPr", new XElement(w + "spacing",
                            new XAttribute(w + "line", height), new XAttribute(w + "lineRule", "exact"),
                            new XAttribute(w + "before", 0), new XAttribute(w + "after", 0))),
                        new XElement(w + "r", new XElement(w + "rPr", new XElement(w + "sz", new XAttribute(w + "val", size))),
                            new XElement(w + "t", text)));
            });
            var pages = new DocxRenderer(resolver, mode, CachedMathGeometry(mode))
                .RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(stacked && prefixLines == 0 ? 1 : 3, pages.Length);
            for (int pageIndex = 0; pageIndex < pages.Length; pageIndex++)
            {
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(pages[pageIndex], usePageCoordinates: true).ToArray();
                var words = shows.Select(show => show.Text.Trim()).Where(text => text.Length != 0);
                if (paddedContinuation)
                {
                    string expectedPage = pageIndex switch
                    {
                        0 => "BODY 1|BODY 2|BODY 3|BODY 4|BODY 5",
                        1 => "BODY 6|BODY 7|BODY 8|BOX KEY|MIDDLE|BOX TAIL",
                        _ => "SECOND KEY|SECOND MID|SECOND TAIL|AFTER THE TABLE",
                    };
                    TestAssert.Equal(expectedPage, string.Join("|", words));
                    continue;
                }
                if (prefixLines > 0 && pageIndex < pages.Length - 1)
                {
                    var witnesses = (pageIndex == 0 ? Enumerable.Range(1, 6) : Enumerable.Range(7, prefixLines - 6))
                        .Select(line => $"BODY {line}");
                    TestAssert.Equal(string.Join("|", witnesses), string.Join("|", words));
                    continue;
                }
                var label = shows.Single(show => show.Text.Trim() == "BOX KEY");
                double expectedX = standalone ? 36d :
                    shows.Single(show => show.Text.Trim() == "CELL HEADING").X + (stacked ? 0d : 100d);
                TestAssert.True(Math.Abs(label.X - expectedX) < .003d,
                    $"The authored box position should be {expectedX}, found {label.X} ({mode}, stacked: {stacked}).");
                if (stacked) TestAssert.True(shows.Any(show => show.Text.Trim() == "BOX TAIL"),
                    "The automatic cell retains the last stacked-box line.");
                if (prefixLines > 0)
                {
                    string expected = standalone ? "BOX KEY|MIDDLE|BOX TAIL|AFTER THE TABLE" :
                        "CELL HEADING|BOX KEY|MIDDLE|BOX TAIL|AFTER THE TABLE";
                    TestAssert.Equal(expected, string.Join("|", words));
                }
            }
        }
    }
}
