using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxTableMergeTests
{
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static void PptxMergedTableNeighborsKeepAllSourceContent()
    {
        using JsonDocument golden = JsonDocument.Parse(File.ReadAllText(Case("office.json")));
        foreach (JsonElement control in golden.RootElement.GetProperty("Cases").EnumerateArray())
        {
            string input = Case(control.GetProperty("Input").GetString()!);
            TestAssert.Equal(control.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            var (document, package) = Read(input);
            PdfPage page = new PptxRenderer(new TestFaceFontResolver()).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
            string painted = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page).Select(show => show.Text));
            foreach (JsonElement cell in control.GetProperty("Cells").EnumerateArray())
                TestAssert.Contains(cell.GetProperty("Text").GetString()!, painted);
        }
    }

    public static void PptxRightToLeftTableKeepsMergedCellAndTailWidths()
    {
        foreach (bool rightToLeft in new[] { false, true })
        {
            WithSlide("rectangle", slide =>
            {
                slide.Descendants(A + "tblPr").Single().SetAttributeValue("rtl", rightToLeft ? "1" : "0");
                foreach (var (column, width) in slide.Descendants(A + "gridCol").Zip(new[] { 72, 144, 216 }))
                    column.SetAttributeValue("w", width * 12700);
            }, path =>
            {
                var (document, package) = Read(path);
                using (package)
                {
                    var renderer = new PptxRenderer(new TestFaceFontResolver());
                    PdfPage page = renderer.RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
                    var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).ToArray();
                    double mergedX = shows.Single(show => show.Text == "Merged block").X;
                    double tailX = shows.Single(show => show.Text == "Right tail").X;
                    double belowX = shows.Single(show => show.Text == "Below right").X;
                    Near(216d, Math.Abs(mergedX - tailX), .001d, "The merged span and its neighboring cell each occupy 216pt.");
                    Near(tailX, belowX, .001d, "The two rows use the same physical column edge.");
                    TestAssert.Equal(rightToLeft, tailX < mergedX);
                }
            });
        }
    }

    public static void PptxMergedTableColumnsKeepStyleAndLinkOwnership()
    {
        var (document, package) = Read(Case("styled-body.pptx"));
        PptxSceneTable table = new PptxSceneBuilder().Build(document, package, default).Slides[0].SlideNodes
            .Select(node => node.Table).OfType<PptxSceneTable>().Single();
        foreach (PptxSceneTableRow row in table.Rows)
            for (int column = 0; column < row.Cells.Count; column++)
                TestAssert.Equal(column, row.Cells[column].ColumnIndex);
        TestAssert.True(table.Rows[1].Cells[2].StyleText.Bold, "The following cell must retain the last-column style.");
        TestAssert.Equal(new RgbColor(255, 255, 255), table.Rows[1].Cells[2].StyleText.Color!.Value);
        PptxTextFrameModelSnapshot frame = TailFrame(document, package);
        TestAssert.Equal(2, frame.TableColumnIndex!.Value);
        Near(360, frame.FrameX, .000001, "The cell starts at its source grid column.");
        Near(144, frame.FrameWidth, .000001, "The cell keeps its source grid width.");

        PdfPage? canonical = null;
        foreach (bool omitFlag in new[] { false, true })
            WithSlide("merged", xml => {
                XElement covered = xml.Descendants(A + "tr").First().Elements(A + "tc").ElementAt(1);
                if (omitFlag)
                    covered.Attribute("hMerge")!.Remove();
                covered.Descendants(A + "t").Single().Value = "Covered label";
                AddRunLink(covered);
                AddRunLink(TailCell(xml));
            }, path => {
                var source = Read(path);
                using OoxPackage input = source.Package;
                PdfPage page = new PptxRenderer(new TestFaceFontResolver()).RenderPagesAsync(source.Document, input, null, default).ToBlockingEnumerable().Single();
                PdfLinkAnnotation link = page.Annotations.Single();
                TestAssert.Equal("https://example.invalid/merged-cell", link.Uri);
                TestAssert.True(link.Width > 0 && link.X >= 360 && link.X + link.Width <= 504,
                    "All merge spellings keep the exposed cell's visible link bounds.");
                var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).ToArray();
                var tail = shows.Single(show => show.Text == "Right tail");
                var below = shows.Single(show => show.Text == "Below right");
                Near(below.X, tail.X, .001d, "The exposed labels use the same physical grid column.");
                TestAssert.True(shows.All(show => show.Text != "Covered label"), "The covered link's text must not paint.");
                if (canonical is PdfPage expected)
                {
                    TestAssert.Equal(expected.Content, page.Content);
                    TestAssert.Equal(expected.Annotations.Single(), link);
                }
                canonical ??= page;
            }, AddMergeTestLinkRelationship);
    }

    public static void PptxCompleteGridOrphanMergeFlagsKeepCellInkAndLinks()
    {
        string[] labels = ["r1c1", "r1c2", "r1c3", "r2c1", "r2c2", "r2c3"];
        var linkCells = new[] { (Row: 0, Column: 1), (Row: 1, Column: 0), (Row: 1, Column: 1) };
        PdfPage canonical = RenderLabeledRectangle();
        TestAssert.Equal(linkCells.Length, canonical.Annotations.Count);
        foreach (var (row, column) in linkCells)
        {
            string label = labels[row * 3 + column];
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(canonical, label);
            TestAssert.True(canonical.Annotations.Any(link => link.Uri == "https://example.invalid/merged-cell" &&
                glyphs.All(glyph => glyph.Origin.X >= link.X - .02 && glyph.Origin.X <= link.X + link.Width + .02 &&
                    glyph.Origin.Y >= link.Y - .02 && glyph.Origin.Y <= link.Y + link.Height + .02)),
                $"The exposed cell {label} supplies its own visible link.");
        }

        foreach (var (row, column, horizontal, vertical) in new[] { (0, 1, true, false), (1, 0, false, true), (1, 1, true, true) })
        {
            PdfPage orphan = RenderLabeledRectangle(cells =>
            {
                if (horizontal) cells[row][column].SetAttributeValue("hMerge", "1");
                if (vertical) cells[row][column].SetAttributeValue("vMerge", "1");
            });
            TestAssert.Equal(canonical.Content, orphan.Content);
            TestAssert.True(canonical.Annotations.SequenceEqual(orphan.Annotations),
                "The orphan flags leave the canonical grid and all run links intact.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabels(orphan, labels).All(glyphs => glyphs.Count == 4),
                "The full six-label grid still paints.");
        }

        PdfPage realMerge = RenderLabeledRectangle(keepMerge: true);
        TestAssert.Equal(0, realMerge.Annotations.Count);
        TestAssert.Equal("r1c1|r1c3|r2c3",
            string.Join('|', DocxCommentsTests.ReadEmbeddedGlyphTextShows(realMerge).Select(show => show.Text)));

    }

    public static void PptxCompleteGridCoveredCellsDoNotStartNewSpans()
    {
        foreach (bool horizontalOwner in new[] { false, true })
        {
            PdfPage canonical = Render(horizontalOwner, addCoveredExtent: false);
            PdfPage authored = Render(horizontalOwner, addCoveredExtent: true);
            TestAssert.Equal(canonical.Content, authored.Content);
            TestAssert.Equal(2, authored.Annotations.Count);
            TestAssert.True(canonical.Annotations.SequenceEqual(authored.Annotations),
                "The covered extent leaves exposed run links in their own cells.");

            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(authored, "r2c2");
            string coveredLabel = horizontalOwner ? "r1c2" : "r2c1";
            TestAssert.True(glyphs.Count == 4 &&
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(authored).All(show => show.Text != coveredLabel),
                "The lexical span adds no second merge. The corner paints, and the actual continuation remains hidden.");
        }

        static PdfPage Render(bool horizontalOwner, bool addCoveredExtent) => RenderLabeledRectangle(cells =>
        {
            cells[0][0].SetAttributeValue(horizontalOwner ? "gridSpan" : "rowSpan", "2");
            XElement covered = horizontalOwner ? cells[0][1] : cells[1][0];
            covered.SetAttributeValue(horizontalOwner ? "hMerge" : "vMerge", "1");
            if (addCoveredExtent)
            {
                covered.SetAttributeValue(horizontalOwner ? "rowSpan" : "gridSpan", "2");
                cells[1][1].SetAttributeValue(horizontalOwner ? "vMerge" : "hMerge", "1");
            }
        });
    }

    public static void PptxCompleteGridHorizontalSpanStopsAtAnOlderVerticalOwner()
    {
        foreach (var (verticalColumn, authoredWidth) in new[] { (1, 2), (2, 4) })
        {
            PdfPage canonical = Render(verticalColumn, verticalColumn);
            PdfPage crossed = Render(verticalColumn, authoredWidth);
            TestAssert.Equal(canonical.Content, crossed.Content);
            TestAssert.Equal(3, crossed.Annotations.Count);
            TestAssert.True(canonical.Annotations.SequenceEqual(crossed.Annotations),
                "The clipped horizontal span leaves run links on the physical cells that paint.");

            var tail = PortableRenderingTests.ReadPaintedSourceLabel(crossed, "r2c4");
            PdfLinkAnnotation tailLink = crossed.Annotations[^1];
            TestAssert.True(tail.Count == 4 && tail.All(glyph =>
                glyph.Origin.X >= tailLink.X - .02 && glyph.Origin.X <= tailLink.X + tailLink.Width + .02 &&
                glyph.Origin.Y >= tailLink.Y - .02 && glyph.Origin.Y <= tailLink.Y + tailLink.Height + .02),
                "The exposed suffix cell paints and retains its own link.");
            string lowerLabels = verticalColumn == 1 ? "r2c1|r2c3|r2c4" : "r2c1|r2c4";
            TestAssert.Equal("r1c1|r1c2|r1c3|r1c4|" + lowerLabels,
                string.Join('|', DocxCommentsTests.ReadEmbeddedGlyphTextShows(crossed).Select(show => show.Text)));
        }

        static PdfPage Render(int verticalColumn, int width) => RenderLabeledRectangle(cells =>
        {
            cells[0][verticalColumn].SetAttributeValue("rowSpan", "2");
            cells[1][verticalColumn].SetAttributeValue("vMerge", "1");
            if (width > 1)
            {
                cells[1][0].SetAttributeValue("gridSpan", width);
                for (int column = 1; column < width; ++column)
                    cells[1][column].SetAttributeValue("hMerge", "1");
            }
        }, addColumn: true);
    }

    public static void PptxCompleteGridExplicitFalseKeepsHorizontalOwnerAndTailLink()
    {
        PdfPage canonical = Render(coveredFlag: "1", ordinaryFlag: null);
        foreach (string? flag in new[] { null, "false", "0" })
        {
            PdfPage recovered = Render(flag, ordinaryFlag: "false");
            TestAssert.Equal(canonical.Content, recovered.Content);
            TestAssert.True(canonical.Annotations.SequenceEqual(recovered.Annotations),
                "The written default preserves the continuation and the exposed cell links.");

            var tail = PortableRenderingTests.ReadPaintedSourceLabel(recovered, "r1c4");
            TestAssert.True(tail.Count == 4 && recovered.Annotations.Any(link =>
                link.Uri == "https://example.invalid/merged-cell" && tail.All(glyph =>
                    glyph.Origin.X >= link.X - .02 && glyph.Origin.X <= link.X + link.Width + .02 &&
                    glyph.Origin.Y >= link.Y - .02 && glyph.Origin.Y <= link.Y + link.Height + .02)),
                "The last cell paints and keeps its link at its physical position.");
            TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(recovered).All(show => show.Text != "r1c2"),
                "The true covered cell contributes no label.");
        }

        static PdfPage Render(string? coveredFlag, string? ordinaryFlag) => RenderLabeledRectangle(cells =>
        {
            cells[0][0].SetAttributeValue("gridSpan", "2");
            cells[0][1].SetAttributeValue("hMerge", coveredFlag);
            cells[1][1].SetAttributeValue("hMerge", ordinaryFlag);
            AddRunLink(cells[0][3]);
        }, addColumn: true);
    }

    public static void PptxCompleteGridKeepsVerticalAndCornerMergeOwners()
    {
        PdfPage canonical = Render(verticalFlag: "1", cornerFlags: true);
        PdfPage omitted = Render(verticalFlag: null, cornerFlags: false);
        TestAssert.Equal(canonical.Content, omitted.Content);
        var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(omitted, usePageCoordinates: true).ToArray();
        TestAssert.Equal(3, shows.Length);
        TestAssert.True(shows.All(show => !show.Text.EndsWith("covered", StringComparison.Ordinal)),
            "Only exposed cells contribute drawn labels.");
        Near(shows.Single(show => show.Text == "Right tail").X, shows.Single(show => show.Text == "Below right").X,
            .001d, "A flagless corner keeps the lower visible label in its physical column.");

        // The written XML defaults keep the same declared vertical coverage
        // as the omitted flag.
        foreach (string flag in new[] { "0", "false" })
            TestAssert.Equal(canonical.Content, Render(verticalFlag: flag, cornerFlags: true).Content);

        PdfPage legacyLexical = Render(verticalFlag: "off", cornerFlags: true);
        TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(legacyLexical).Any(show => show.Text == "Vertical covered"),
            "The non-XML off token retains the legacy placement.");

        static PdfPage Render(string? verticalFlag, bool cornerFlags)
        {
            PdfPage page = default;
            WithSlide("rectangle", xml =>
            {
                XElement[] lowerCells = xml.Descendants(A + "tr").ElementAt(1).Elements(A + "tc").ToArray();
                lowerCells[0].SetAttributeValue("vMerge", verticalFlag);
                lowerCells[0].Descendants(A + "t").Single().Value = "Vertical covered";
                lowerCells[1].Descendants(A + "t").Single().Value = "Corner covered";
                if (!cornerFlags)
                {
                    lowerCells[1].Attribute("vMerge")!.Remove();
                    lowerCells[1].Attribute("hMerge")!.Remove();
                }
            }, path =>
            {
                var source = Read(path);
                using OoxPackage input = source.Package;
                page = new PptxRenderer(new TestFaceFontResolver()).RenderPagesAsync(source.Document, input, null, default)
                    .ToBlockingEnumerable().Single();
            });
            return page;
        }
    }

    public static void PptxShortTableRowsKeepPhysicalMergeOwnership()
    {
        foreach (string? flag in new[] { null, "hMerge", "vMerge" })
        {
            PdfPage canonical = Render(flag, shortRow: false);
            PdfPage shortRow = Render(flag, shortRow: true);
            var expected = ReadPaint(canonical);
            var actual = ReadPaint(shortRow);
            TestAssert.True(expected.SequenceEqual(actual),
                "A short row preserves the native saved form's exposed labels and physical origins.");
            TestAssert.True(canonical.Annotations.SequenceEqual(shortRow.Annotations),
                "Only painted physical cells supply their run links.");
            string? covered = flag == "hMerge" ? "r1c2" : flag == "vMerge" ? "r2c1" : null;
            TestAssert.Equal(covered is null ? 7 : 6, actual.Length);
            TestAssert.True(covered is null || actual.All(show => show.Text != covered),
                "An authored run in a covered physical slot cannot paint.");
            Near(actual.Single(show => show.Text == "r1c3").X, actual.Single(show => show.Text == "r2c3").X,
                .001, "Both surviving third-column labels keep the same physical edge.");
        }

        // This older compact spelling removes the actual interior continuation.
        // The next stored cell stays at its physical ordinal, inside the span.
        WithSlide("merged", xml =>
        {
            xml.Descendants(A + "tr").First().Elements(A + "tc").ElementAt(1).Remove();
            AddRunLink(TailCell(xml));
        }, path =>
        {
            var (document, package) = Read(path);
            using (package)
            {
                PdfPage page = new PptxRenderer(new TestFaceFontResolver()).RenderPagesAsync(document, package, null, default)
                    .ToBlockingEnumerable().Single();
                var paint = ReadPaint(page);
                TestAssert.True(paint.Any(show => show.Text == "Below right") && paint.All(show => show.Text != "Right tail"),
                    "Only the exposed row's tail paints.");
                TestAssert.Equal(0, page.Annotations.Count);
            }
        }, AddMergeTestLinkRelationship);

        static (string Text, double X, double Y)[] ReadPaint(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                .Select(show => (show.Text, show.X, show.Y)).ToArray();

        static PdfPage Render(string? flag, bool shortRow) => RenderLabeledRectangle(cells =>
        {
            int row = flag == "vMerge" ? 1 : 0;
            if (flag is not null)
            {
                bool horizontal = flag == "hMerge";
                cells[0][0].SetAttributeValue(horizontal ? "gridSpan" : "rowSpan", "2");
                if (!shortRow)
                    cells[row][horizontal ? 1 : 0].SetAttributeValue(flag, "1");
            }

            XElement last = cells[row][3];
            if (shortRow)
                last.Remove();
            else
                last.ReplaceNodes(new XElement(A + "txBody", new XElement(A + "bodyPr"),
                    new XElement(A + "lstStyle"), new XElement(A + "p")), new XElement(A + "tcPr"));
        }, addColumn: true);
    }

    public static void PptxMergedTableHeightMatchesFlaglessRecovery()
    {
        double? firstHeight = null;
        foreach (bool omitFlag in new[] { false, true })
            WithSlide("merged", xml => {
                if (omitFlag) xml.Descendants(A + "tr").First().Elements(A + "tc").ElementAt(1).Attribute("hMerge")!.Remove();
                // Exercise the existing content-minimum path; a tightly declared
                // frame deliberately retains its fixed rows instead of expanding.
                xml.Descendants(P + "xfrm").Single().Element(A + "ext")!.SetAttributeValue("cy", 3048000);
                XElement paragraph = TailCell(xml).Descendants(A + "p").First();
                XElement runProperties = new(paragraph.Descendants(A + "rPr").First());
                paragraph.RemoveNodes();
                for (int index = 1; index <= 10; index++)
                {
                    if (index != 1) paragraph.Add(new XElement(A + "br"));
                    paragraph.Add(new XElement(A + "r", new XElement(runProperties), new XElement(A + "t", $"Right tail {index}")));
                }
            }, path => {
                var source = Read(path);
                double height = TailFrame(source.Document, source.Package).FrameHeight;
                TestAssert.True(height > 72, "The following cell's ten lines must participate in row-height measurement.");
                if (firstHeight is double expected) Near(expected, height, .000001, "Continuation placeholders must not change measured row height.");
                firstHeight = height;
            });
    }

    public static void PptxMergedTableGeometryMatchesIndependentOfficeOrigins()
    {
        if (!OperatingSystem.IsWindows()) TestAssert.Skip("Independent Office geometry requires the source-declared installed Aptos faces.");
        var fonts = new WindowsFontResolver();
        foreach (bool bold in new[] { false, true })
        {
            FontFaceResolution face = fonts.Resolve(new FontRequest("Aptos", bold, false));
            if (face.IsFallback || !face.ResolvedFamily.Equals("Aptos", StringComparison.OrdinalIgnoreCase))
                TestAssert.Skip("Independent Office geometry requires the source-declared installed Aptos faces.");
        }
        using JsonDocument golden = JsonDocument.Parse(File.ReadAllText(Case("office.json")));
        foreach (JsonElement control in golden.RootElement.GetProperty("Cases").EnumerateArray())
        {
            string input = Case(control.GetProperty("Input").GetString()!);
            TestAssert.Equal(control.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            var source = Read(input);
            PdfPage page = new PptxRenderer(fonts).RenderPagesAsync(source.Document, source.Package, null, default).ToBlockingEnumerable().Single();
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).ToArray();
            foreach (JsonElement cell in control.GetProperty("Cells").EnumerateArray())
            {
                string text = cell.GetProperty("Text").GetString()!;
                var matches = shows.Where(show => show.Text == text).ToArray();
                TestAssert.True(matches.Length == 1, "Expected one painted source cell: " + text);
                var actual = matches.Single();
                Near(cell.GetProperty("OfficeX").GetDouble(), actual.X, golden.RootElement.GetProperty("OriginTolerancePoints").GetDouble(), "Independent Office cell X: " + text);
                Near(cell.GetProperty("OfficeTopBaseline").GetDouble(), page.Height - actual.Y, golden.RootElement.GetProperty("OriginTolerancePoints").GetDouble(), "Independent Office cell Y: " + text);
                Near(cell.GetProperty("OfficeFontSize").GetDouble(), actual.Size, golden.RootElement.GetProperty("FontSizeTolerancePoints").GetDouble(), "Independent Office cell size: " + text);
            }
        }
    }

    private static PptxTextFrameModelSnapshot TailFrame(PptxDocument document, OoxPackage package) =>
        PptxRenderer.InspectTableTextFrameModels(document, package, 0, inspectionFonts: new PresentationFontResolver(new TestFaceFontResolver()))
            .Single(frame => frame.Paragraphs.SelectMany(paragraph => paragraph.Runs).Any(run => run.Text.StartsWith("Right tail", StringComparison.Ordinal)));

    private static XElement TailCell(XDocument xml) => xml.Descendants(A + "tc")
        .Single(cell => cell.Descendants(A + "t").Any(text => text.Value == "Right tail"));

    private static (PptxDocument Document, OoxPackage Package) Read(string path)
    {
        OoxPackage package = OoxPackage.Open(path, default);
        return (new PptxReader().Read(package, default), package);
    }

    private static void WithSlide(string id, Action<XDocument> change, Action<string> check, Action<Dictionary<string, byte[]>>? changeParts = null)
    {
        using var archive = ZipFile.OpenRead(Case(id + ".pptx"));
        var parts = archive.Entries.ToDictionary(entry => entry.FullName, entry => {
            using var source = entry.Open(); using var output = new MemoryStream(); source.CopyTo(output); return output.ToArray();
        });
        const string slide = "ppt/slides/slide1.xml";
        XDocument xml = XDocument.Parse(Encoding.UTF8.GetString(parts[slide]));
        change(xml); parts[slide] = Encoding.UTF8.GetBytes(xml.ToString());
        changeParts?.Invoke(parts);
        string path = TestFixtures.WriteTempPackage(".pptx", parts);
        try { check(path); } finally { File.Delete(path); }
    }

    private static void Near(double expected, double actual, double tolerance, string message) =>
        TestAssert.True(double.IsFinite(actual) && Math.Abs(actual - expected) <= tolerance,
            $"{message} Expected {expected}, actual {actual}, tolerance {tolerance}.");

    private static PdfPage RenderLabeledRectangle(Action<XElement[][]>? configure = null, bool keepMerge = false, bool addColumn = false)
    {
        PdfPage page = default;
        WithSlide("rectangle", xml =>
        {
            if (addColumn)
            {
                XElement grid = xml.Descendants(A + "tblGrid").Single();
                grid.Add(new XElement(grid.Elements(A + "gridCol").Last()));
                foreach (XElement row in xml.Descendants(A + "tr"))
                    row.Add(new XElement(row.Elements(A + "tc").Last()));
            }
            XElement[][] cells = xml.Descendants(A + "tr").Select(row => row.Elements(A + "tc").ToArray()).ToArray();
            for (int row = 0; row < cells.Length; ++row)
            for (int column = 0; column < cells[row].Length; ++column)
            {
                XElement cell = cells[row][column];
                if (!keepMerge)
                {
                    cell.Attribute("gridSpan")?.Remove();
                    cell.Attribute("rowSpan")?.Remove();
                    cell.Attribute("hMerge")?.Remove();
                    cell.Attribute("vMerge")?.Remove();
                }
                cell.Descendants(A + "t").Single().Value = $"r{row + 1}c{column + 1}";
            }
            AddRunLink(cells[0][1]);
            AddRunLink(cells[1][0]);
            AddRunLink(cells[1][1]);
            if (addColumn) AddRunLink(cells[1][3]);
            configure?.Invoke(cells);
        }, path =>
        {
            var (document, package) = Read(path);
            using (package)
                page = new PptxRenderer(new TestFaceFontResolver()).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }, AddMergeTestLinkRelationship);
        return page;
    }

    private static void AddRunLink(XElement cell) => cell.Descendants(A + "rPr").First()
        .Add(new XElement(A + "hlinkClick", new XAttribute(R + "id", "rIdMergeLink")));

    private static void AddMergeTestLinkRelationship(Dictionary<string, byte[]> parts)
    {
        const string name = "ppt/slides/_rels/slide1.xml.rels";
        XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        XDocument xml = parts.TryGetValue(name, out byte[]? bytes) ? XDocument.Parse(Encoding.UTF8.GetString(bytes)) : new(new XElement(rel + "Relationships"));
        xml.Root!.Add(new XElement(rel + "Relationship", new XAttribute("Id", "rIdMergeLink"),
            new XAttribute("Type", R.NamespaceName + "/hyperlink"), new XAttribute("Target", "https://example.invalid/merged-cell"), new XAttribute("TargetMode", "External")));
        parts[name] = Encoding.UTF8.GetBytes(xml.ToString());
    }

    private static string Case(string file) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "TableMerges", file));
}
