using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Tests.PptxHyperlinksTests;

namespace Lokad.OoxPdf.Tests;

internal static class PptxFrameHyperlinksTests
{
    public static void PptxTableFrameHyperlinkSitsBelowCellRunLinks()
    {
        string input = WriteLinkedCellTable(linkFrame: true);
        var (pages, diagnostics) = RenderSlidePages(input, new PortableRenderingTests.PinnedResolver());

        PdfPage page = pages.Single();
        TestAssert.Equal(2, page.Annotations.Count);
        var frame = page.Annotations[0];
        TestAssert.Equal("https://example.invalid/table", frame.Uri);
        TestAssert.Equal(72d, frame.X);
        TestAssert.Equal(396d, frame.Y);
        TestAssert.Equal(144d, frame.Width);
        TestAssert.Equal(72d, frame.Height);

        var cell = page.Annotations[1];
        TestAssert.Equal("https://example.invalid/cell", cell.Uri);
        TestAssert.True(cell.X >= frame.X && cell.X + cell.Width <= frame.X + frame.Width &&
            cell.Y >= frame.Y && cell.Y + cell.Height <= frame.Y + frame.Height &&
            cell.Width < frame.Width && cell.Height < frame.Height,
            "The cell link occupies its own area within the frame link.");
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(page, "Cell");
        TestAssert.Equal(4, glyphs.Count);
        TestAssert.True(glyphs.All(glyph => glyph.Ink.X >= cell.X - .01d &&
            glyph.Ink.X + glyph.Ink.Width <= cell.X + cell.Width + .01d &&
            glyph.Ink.Y >= cell.Y - .01d && glyph.Ink.Y + glyph.Ink.Height <= cell.Y + cell.Height + .01d),
            "The cell link covers all four painted letters.");
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "Resolvable frame and cell links should not emit hyperlink diagnostics.");
        CheckLocalCellListHyperlinks();
    }

    private static void CheckLocalCellListHyperlinks()
    {
        PdfPage direct = Render(runLink: "rIdCellLink");
        PdfPage paragraph = Render(paragraphLink: "rIdCellLink");
        PdfPage list = Render(listLevel: "lvl1pPr");
        foreach (PdfPage equivalent in new[] { paragraph, list })
        {
            TestAssert.Equal(direct.Content, equivalent.Content);
            TestAssert.True(direct.Annotations.SequenceEqual(equivalent.Annotations),
                "The local selected list default keeps the cell link and its exact hitbox.");
        }
        TestAssert.Equal("https://example.invalid/cell", list.Annotations[1].Uri);
        TestAssert.Contains("1 0 0 rg", list.Content);

        foreach (PdfPage inactive in new[] { Render(listLevel: "lvl2pPr"), Render(listLevel: "lvl1pPr", foreignPayload: true) })
        {
            TestAssert.Equal(direct.Content, inactive.Content);
            TestAssert.Equal(direct.Annotations[0], inactive.Annotations.Single());
        }
        PdfPage paragraphOverride = Render(listLevel: "lvl1pPr", paragraphLink: "rIdFrameLink");
        PdfPage runOverride = Render(listLevel: "lvl1pPr", paragraphLink: "rIdCellLink", runLink: "rIdFrameLink");
        foreach (PdfPage overridden in new[] { paragraphOverride, runOverride })
        {
            TestAssert.Equal(direct.Content, overridden.Content);
            TestAssert.Equal(2, overridden.Annotations.Count);
            TestAssert.Equal("https://example.invalid/table", overridden.Annotations[1].Uri);
        }

        static PdfPage Render(string? listLevel = null, string? paragraphLink = null, string? runLink = null,
            bool foreignPayload = false)
        {
            var parts = LinkedCellTableParts(linkFrame: true);
            XNamespace a = OoxNamespaces.DrawingNamespace;
            XNamespace r = OoxNamespaces.RelationshipsNamespace;
            XNamespace ahyp = OoxNamespaces.DrawingHyperlinkColorNamespace;
            XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
            const string slidePart = "ppt/slides/slide1.xml";
            var slide = XDocument.Parse(parts[slidePart]);
            slide.Root!.SetAttributeValue(XNamespace.Xmlns + "ahyp", ahyp.NamespaceName);
            slide.Root!.SetAttributeValue(mc + "Ignorable", "ahyp");
            XElement body = slide.Descendants(a + "txBody").Single();
            XElement paragraph = body.Element(a + "p")!;
            XElement run = paragraph.Descendants(a + "rPr").Single();
            run.Element(a + "hlinkClick")!.Remove();
            run.SetAttributeValue("u", "none");
            run.AddFirst(new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "FF0000"))));
            if (listLevel is not null)
                body.Element(a + "lstStyle")!.Add(new XElement(a + listLevel,
                    new XElement(a + "defRPr", Click("rIdCellLink"))));
            if (paragraphLink is not null)
                paragraph.AddFirst(new XElement(a + "pPr", new XElement(a + "defRPr", Click(paragraphLink))));
            if (runLink is not null) run.Add(Click(runLink));
            if (foreignPayload)
                slide.Descendants(a + "graphicData").Single().SetAttributeValue("uri", "urn:foreign:graphic");
            parts[slidePart] = slide.ToString(SaveOptions.DisableFormatting);

            const string presentationRels = "ppt/_rels/presentation.xml.rels";
            parts[presentationRels] = parts[presentationRels].Replace("</Relationships>", """
                <Relationship Id="theme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>
                """, StringComparison.Ordinal);
            parts["[Content_Types].xml"] = parts["[Content_Types].xml"].Replace("</Types>", """
                <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>
                """, StringComparison.Ordinal);
            parts["ppt/theme/theme1.xml"] = """
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Link">
                  <a:themeElements><a:clrScheme name="Link"><a:hlink><a:srgbClr val="FFFFFF"/></a:hlink></a:clrScheme></a:themeElements>
                </a:theme>
                """;
            using var input = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(input, new PortableRenderingTests.PinnedResolver());

            XElement Click(string id) => new(a + "hlinkClick", new XAttribute(r + "id", id),
                new XElement(a + "extLst", new XElement(a + "ext",
                    new XAttribute("uri", "{A12FA001-AC4F-418D-AE19-62706E023703}"),
                    new XElement(ahyp + "hlinkClr", new XAttribute("val", "tx")))));
        }
    }

    public static void PptxStandaloneTableGridOwnsPaintAndLinks()
    {
        PdfPage coherent = Render(144);
        foreach (int metadataWidth in new[] { 72, 288 })
        {
            PdfPage mismatched = Render(metadataWidth);
            TestAssert.Equal(coherent.Content, mismatched.Content);
            TestAssert.True(coherent.Annotations.SequenceEqual(mismatched.Annotations),
                "Changing the frame bookkeeping width leaves table and cell navigation on the grid.");
        }
        var frame = coherent.Annotations[0];
        var cell = coherent.Annotations[1];
        TestAssert.Equal("https://example.invalid/table", frame.Uri);
        TestAssert.Equal("https://example.invalid/cell", cell.Uri);
        TestAssert.Equal(72d, frame.X);
        TestAssert.Equal(144d, frame.Width);
        TestAssert.True(cell.X > 144d && cell.X + cell.Width <= 216d, "The linked text is in the second grid column.");
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(coherent, "Cell");
        TestAssert.Equal(4, glyphs.Count);
        TestAssert.True(glyphs.All(glyph => glyph.Ink.X >= cell.X - .01d &&
            glyph.Ink.X + glyph.Ink.Width <= cell.X + cell.Width + .01d), "The cell link covers the visible glyphs.");

        PdfPage grouped = Render(72, grouped: true);
        TestAssert.Equal(144d, grouped.Annotations[0].X);
        TestAssert.Equal(144d, grouped.Annotations[0].Width);
        TestAssert.True(grouped.Annotations[1].X > 216d && grouped.Annotations[1].X < 288d,
            "Grouped tables keep their frame-relative column scaling.");
        PdfPage missing = Render(288, gridWidth: null);
        TestAssert.Equal(288d, missing.Annotations[0].Width);
        foreach (string width in new[] { "-1", "-0.00001pt" })
        {
            PdfPage negative = Render(288, gridWidth: width);
            TestAssert.Equal(missing.Content, negative.Content);
            TestAssert.True(missing.Annotations.SequenceEqual(negative.Annotations), "Incomplete grids keep the prior frame fallback.");
        }
        PdfPage minimum = Render(288, gridWidth: "208280");
        foreach (string width in new[] { "0", "0pt" })
        {
            PdfPage zero = Render(288, gridWidth: width);
            TestAssert.Equal(minimum.Content, zero.Content);
            TestAssert.True(minimum.Annotations.SequenceEqual(zero.Annotations), "Explicit zero uses the measured column and link width.");
        }

        static PdfPage Render(int metadataWidth, bool grouped = false, string? gridWidth = "914400")
        {
            var parts = LinkedCellTableParts(linkFrame: true);
            const string slidePart = "ppt/slides/slide1.xml";
            var xml = XDocument.Parse(parts[slidePart]);
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement frame = xml.Descendants(p + "graphicFrame").Single();
            frame.Element(p + "xfrm")!.Element(a + "ext")!.SetAttributeValue("cx", metadataWidth * 12700);
            XElement column = frame.Descendants(a + "gridCol").Single();
            column.SetAttributeValue("w", gridWidth);
            column.AddBeforeSelf(new XElement(a + "gridCol", new XAttribute("w", 914400)));
            XElement linkedCell = frame.Descendants(a + "tc").Single();
            XElement firstCell = new XElement(linkedCell);
            firstCell.Descendants(a + "t").Single().Value = "Front";
            firstCell.Descendants(a + "hlinkClick").Single().Remove();
            linkedCell.AddBeforeSelf(firstCell);
            if (grouped)
            {
                XElement group = new(p + "grpSp", XElement.Parse("""
                    <p:grpSpPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <a:xfrm><a:off x="0" y="0"/><a:ext cx="3657600" cy="1828800"/><a:chOff x="0" y="0"/><a:chExt cx="1828800" cy="1828800"/></a:xfrm>
                    </p:grpSpPr>
                    """));
                frame.ReplaceWith(group);
                group.Add(frame);
            }
            parts[slidePart] = xml.ToString();
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = Ooxml.OoxPackage.Open(input, default);
            var document = new Pptx.PptxReader().Read(package, default);
            return new Pptx.PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxStandaloneTableWithoutTransformUsesNativeZeroFrame()
    {
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";

        PdfPage zero = Render(frame => SetOriginFrame(frame, 0, 0));
        PdfPage explicitFrame = Render(frame => SetOriginFrame(frame, 1828800, 914400));
        PdfPage missing = Render(frame => frame.Element(p + "xfrm")!.Remove());
        TestAssert.Equal(zero.Content, missing.Content);
        TestAssert.Equal(explicitFrame.Content, missing.Content);
        TestAssert.True(zero.Annotations.SequenceEqual(missing.Annotations), "Frame recovery preserves the zero-frame annotations.");
        TestAssert.True(explicitFrame.Annotations.SequenceEqual(missing.Annotations),
            "The recovered table's frame and cell links match the explicitly sized table.");
        TestAssert.Equal(2, missing.Annotations.Count);
        TestAssert.Equal("https://example.invalid/table", missing.Annotations[0].Uri);
        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(missing, "Cell");
        TestAssert.Equal(4, glyphs.Count);
        var link = missing.Annotations[1];
        TestAssert.Equal("https://example.invalid/cell", link.Uri);
        TestAssert.True(glyphs.All(glyph => glyph.Ink.X >= link.X - .01d &&
            glyph.Ink.X + glyph.Ink.Width <= link.X + link.Width + .01d), "The recovered cell link covers the visible glyphs.");
        TestAssert.True(link.X >= 0d && link.X < 72d, "The recovered table starts at the slide origin.");

        PdfPage partial = Render(frame => frame.Element(p + "xfrm")!.Element(a + "ext")!.Remove());
        PdfPage grouped = Render(frame =>
        {
            frame.Element(p + "xfrm")!.Remove();
            var group = new XElement(p + "grpSp");
            frame.ReplaceWith(group);
            group.Add(frame);
        });
        PdfPage placeholder = Render(frame =>
        {
            frame.Element(p + "xfrm")!.Remove();
            frame.Descendants(p + "nvPr").Single().Add(new XElement(p + "ph"));
        });
        foreach (PdfPage unsupported in new[] { partial, grouped, placeholder })
        {
            TestAssert.Equal(0, DocxCommentsTests.ReadEmbeddedGlyphTextShows(unsupported).Count());
            TestAssert.Equal(0, unsupported.Annotations.Count);
        }

        void SetOriginFrame(XElement frame, long width, long height) => frame.Element(p + "xfrm")!.ReplaceNodes(
            new XElement(a + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
            new XElement(a + "ext", new XAttribute("cx", width), new XAttribute("cy", height)));

        PdfPage Render(Action<XElement> edit)
        {
            var parts = LinkedCellTableParts(linkFrame: true);
            const string slidePart = "ppt/slides/slide1.xml";
            var xml = XDocument.Parse(parts[slidePart]);
            edit(xml.Descendants(p + "graphicFrame").Single());
            parts[slidePart] = xml.ToString();
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = Ooxml.OoxPackage.Open(input, default);
            var document = new Pptx.PptxReader().Read(package, default);
            return new Pptx.PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxTableCellLinearGradientKeepsCellPaintAndLinks()
    {
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var solid = Render(new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "2F80ED"))));
        var equal = Render(Gradient("2F80ED"));
        var varying = Render(Gradient("F28C29", alpha: true));
        AssertGradient(equal.Page, new PdfShadingStop(1d, 47, 128, 237));
        AssertGradient(varying.Page, new PdfShadingStop(1d, 242, 140, 41));
        TestAssert.True(varying.Page.ExtGStates.Any(state => state.FillAlpha == 0.6d), "Uniform stop alpha applies to cell shading.");

        var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(solid.Page, "Cell");
        foreach (var result in new[] { equal, varying })
        {
            TestAssert.Equal(0, result.Diagnostics.Count);
            TestAssert.True(solid.Page.Annotations.SequenceEqual(result.Page.Annotations),
                "Fill selection preserves frame and cell link ownership.");
            TestAssert.True(glyphs.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(result.Page, "Cell")),
                "Cell glyphs keep their paint origins and ink.");
        }

        var path = Render(Gradient("F28C29", path: true));
        var absent = Render(null);
        TestAssert.Equal(0, path.Page.Shadings.Count);
        TestAssert.Equal(absent.Page.Content, path.Page.Content);
        TestAssert.Equal("PPTX_UNSUPPORTED_GRADIENT_FILL", path.Diagnostics.Single().Id);

        var turned = Render(Gradient("F28C29"), rotate: true);
        TestAssert.Equal(0, turned.Page.Shadings.Count);
        TestAssert.Equal("PPTX_UNSUPPORTED_GRADIENT_FILL", turned.Diagnostics.Single().Id);

        XElement Gradient(string endColor, bool alpha = false, bool path = false) => new(a + "gradFill",
            new XElement(a + "gsLst", Stop(0, "2F80ED", alpha), Stop(100000, endColor, alpha)),
            path ? new XElement(a + "path", new XAttribute("path", "circle"))
                : new XElement(a + "lin", new XAttribute("ang", 0), new XAttribute("scaled", 0)));

        XElement Stop(int position, string color, bool alpha) => new(a + "gs", new XAttribute("pos", position),
            new XElement(a + "srgbClr", new XAttribute("val", color),
                alpha ? new XElement(a + "alpha", new XAttribute("val", 60000)) : null));

        static void AssertGradient(PdfPage page, PdfShadingStop end)
        {
            PdfShadingResource resource = page.Shadings.Single();
            var shading = TestAssert.NotNull(resource.Shading as PdfAxialShading);
            TestAssert.Equal((72d, 432d, 216d, 432d), (shading.X0, shading.Y0, shading.X1, shading.Y1));
            TestAssert.Equal(new PdfShadingStop(0d, 47, 128, 237), shading.Stops[0]);
            TestAssert.Equal(end, shading.Stops[^1]);
            TestAssert.Contains("72 396 144 72 re W* n", page.Content);
            TestAssert.Contains("/" + resource.ResourceName + " sh", page.Content);
            PdfContentValidator.ValidatePage(page, 0, default);
        }

        (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(XElement? fill, bool rotate = false)
        {
            var parts = LinkedCellTableParts(linkFrame: true);
            const string slidePart = "ppt/slides/slide1.xml";
            var xml = XDocument.Parse(parts[slidePart]);
            XElement frame = xml.Descendants(p + "graphicFrame").Single();
            frame.Descendants(a + "tcPr").Single().Add(fill);
            if (rotate) frame.Element(p + "xfrm")!.SetAttributeValue("rot", 5400000);
            parts[slidePart] = xml.ToString();
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = Ooxml.OoxPackage.Open(input, default);
            var document = new Pptx.PptxReader().Read(package, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = new Pptx.PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, diagnostics.Add, default).ToBlockingEnumerable().Single();
            return (page, diagnostics);
        }
    }

    public static void PptxNarrowStandaloneTableColumnsShareWrapHeightAndPaint()
    {
        const int minimumWithDefaultMargins = 208280;
        PdfPage narrow = Render(100000);
        PdfPage literal = Render(minimumWithDefaultMargins);
        TestAssert.Equal(literal.Content, narrow.Content);
        TestAssert.Equal(literal.Content, Render(0).Content);
        TestAssert.Contains("196.4 468.5 m 196.4 273.6 l S", narrow.Content);
        TestAssert.Contains("72 403.2 m 412.4 403.2 l S", narrow.Content);
        TestAssert.Contains("72 338.4 m 412.4 338.4 l S", narrow.Content);
        TestAssert.Contains("71.5 273.6 m 412.9 273.6 l S", narrow.Content);

        string[] labels = [.. Enumerable.Range(1, 3).SelectMany(row => Enumerable.Range(1, 4)
            .Select(column => $"r{row}c{column}"))];
        var painted = PortableRenderingTests.ReadPaintedSourceLabels(narrow, labels);
        TestAssert.True(painted.All(label => label.Count == 4), "Every narrow label retains its source glyphs across the wrapped lines.");
        for (int row = 0; row < 3; row++)
        {
            var narrowLabel = painted[row * 4 + 1];
            TestAssert.True(narrowLabel.Zip(narrowLabel.Skip(1), (a, b) => Math.Abs(a.Origin.Y - b.Origin.Y))
                .All(delta => Math.Abs(delta - 14.4d) < .002d), "Narrow cell glyphs share the existing line advance.");
        }

        TestAssert.Contains("182 468.5 m 182 273.6 l S", Render(0, sideMargin: 0).Content);
        TestAssert.Contains("210.8 468.5 m 210.8 273.6 l S", Render(0, sideMargin: 182880).Content);
        PdfPage wide = Render(1371600);
        TestAssert.Contains("288 468.5 m 288 360 l S", wide.Content);
        TestAssert.Contains("72 432 m 504 432 l S", wide.Content);
        var wideLabels = PortableRenderingTests.ReadPaintedSourceLabels(wide, labels);
        TestAssert.True(wideLabels.All(label => label.Select(glyph => glyph.Origin.Y).Distinct().Count() == 1),
            "The wide control keeps all twelve labels on their single authored lines.");

        static PdfPage Render(int narrowWidth, int? sideMargin = null)
        {
            var parts = LinkedCellTableParts(linkFrame: false);
            const string slidePart = "ppt/slides/slide1.xml";
            var xml = XDocument.Parse(parts[slidePart]);
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement table = xml.Descendants(a + "tbl").Single();
            table.Descendants(a + "tblGrid").Single().ReplaceNodes(Enumerable.Range(1, 4).Select(column =>
                new XElement(a + "gridCol", new XAttribute("w", column == 2 ? narrowWidth : 1371600))));
            XElement frame = xml.Descendants(a + "ext").Single();
            frame.SetAttributeValue("cx", 4214800);
            frame.SetAttributeValue("cy", 1371600);
            XElement rowTemplate = table.Element(a + "tr")!;
            XElement cellTemplate = rowTemplate.Element(a + "tc")!;
            cellTemplate.Descendants(a + "rPr").Single().SetAttributeValue("sz", 1200);
            cellTemplate.Descendants(a + "hlinkClick").Single().Remove();
            for (int row = 1; row <= 3; row++)
            {
                XElement sourceRow = new(a + "tr", new XAttribute("h", 457200));
                for (int column = 1; column <= 4; column++)
                {
                    XElement cell = new(cellTemplate);
                    cell.Descendants(a + "t").Single().Value = $"r{row}c{column}";
                    if (column == 2)
                    {
                        cell.Element(a + "tcPr")!.SetAttributeValue("marL", sideMargin);
                        cell.Element(a + "tcPr")!.SetAttributeValue("marR", sideMargin);
                    }
                    sourceRow.Add(cell);
                }
                table.Add(sourceRow);
            }
            rowTemplate.Remove();
            parts[slidePart] = xml.ToString();
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = Ooxml.OoxPackage.Open(input, default);
            var document = new Pptx.PptxReader().Read(package, default);
            return new Pptx.PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxExplicitZeroEmptyTableRowKeepsLineBoxAndFollowingLink()
    {
        foreach (var (endSize, topInset, bottomInset, expectedHeight) in
            new (int?, int?, int?, int)[] { (null, null, null, 365760), (1000, 25400, 63500, 241300) })
        {
            PdfPage literal = Render(expectedHeight, endSize, topInset, bottomInset);
            PdfPage zero = Render(0, endSize, topInset, bottomInset);
            PdfPage missing = Render(null, endSize, topInset, bottomInset);
            TestAssert.Equal(missing.Content, Render("0.00001pt", endSize, topInset, bottomInset).Content);
            TestAssert.Equal(literal.Content, zero.Content);
            TestAssert.True(zero.Annotations.SequenceEqual(literal.Annotations), "The following cell link shares the recovered row placement.");
            var glyphs = PortableRenderingTests.ReadPaintedSourceLabel(zero, "Cell");
            TestAssert.Equal(4, glyphs.Count);
            PdfLinkAnnotation cellLink = zero.Annotations.Single(link => link.Uri == "https://example.invalid/cell");
            TestAssert.True(glyphs.All(glyph => glyph.Ink.Y >= cellLink.Y - .01d &&
                glyph.Ink.Y + glyph.Ink.Height <= cellLink.Y + cellLink.Height + .01d), "The moved cell link covers the visible glyphs.");
            PdfLinkAnnotation missingHeightLink = missing.Annotations
                .Single(link => link.Uri == "https://example.invalid/cell");
            TestAssert.True(Math.Abs(missingHeightLink.Y - cellLink.Y - expectedHeight / 12700d) < .002d,
                "Only an explicit zero height admits the empty table row to the measured line box.");
        }

        PdfPage centeredZero = Render(0, null, null, null, largeFrameSlack: true);
        PdfPage centeredMissing = Render(null, null, null, null, largeFrameSlack: true);
        TestAssert.Equal(centeredMissing.Content, centeredZero.Content);
        TestAssert.True(centeredZero.Annotations.SequenceEqual(centeredMissing.Annotations),
            "The explicit zero rule leaves the large-slack layout and centered cell links unchanged.");

        static PdfPage Render(object? middleHeight, int? endSize, int? topInset, int? bottomInset, bool largeFrameSlack = false)
        {
            var parts = LinkedCellTableParts(linkFrame: true);
            const string slidePart = "ppt/slides/slide1.xml";
            var xml = XDocument.Parse(parts[slidePart]);
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XElement closingRow = xml.Descendants(a + "tr").Single();
            closingRow.SetAttributeValue("h", 457200);
            if (largeFrameSlack)
            {
                xml.Descendants(a + "ext").Single().SetAttributeValue("cy", 1828800);
                closingRow.Descendants(a + "tcPr").Single().SetAttributeValue("anchor", "ctr");
            }
            XElement openingRow = new(closingRow);
            openingRow.Descendants(a + "t").Single().Value = "First";
            openingRow.Descendants(a + "hlinkClick").Single().Remove();
            XElement emptyRow = new(openingRow);
            emptyRow.SetAttributeValue("h", middleHeight);
            XElement emptyText = emptyRow.Descendants(a + "t").Single();
            emptyText.Value = "";
            emptyRow.Descendants(a + "rPr").Single().SetAttributeValue("sz", 1200);
            if (endSize is int size) emptyRow.Descendants(a + "p").Single().Add(new XElement(a + "endParaRPr", new XAttribute("sz", size)));
            XElement cellProperties = emptyRow.Descendants(a + "tcPr").Single();
            cellProperties.SetAttributeValue("marT", topInset);
            cellProperties.SetAttributeValue("marB", bottomInset);
            closingRow.AddBeforeSelf(openingRow, emptyRow);
            parts[slidePart] = xml.ToString();
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = Ooxml.OoxPackage.Open(input, default);
            var document = new Pptx.PptxReader().Read(package, default);
            return new Pptx.PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxHyperlinkTextColorKeepsShapeAndCellInkAndLinks()
    {
        const string uri = "{A12FA001-AC4F-418D-AE19-62706E023703}";
        const string solidRed = """<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>""";
        const string halfRed = """<a:solidFill><a:srgbClr val="FF0000"><a:alpha val="50000"/></a:srgbClr></a:solidFill>""";
        const string noFill = "<a:noFill/>";
        const string theme = """
            <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Link">
              <a:themeElements><a:clrScheme name="Link"><a:hlink><a:srgbClr val="FFFFFF"/></a:hlink></a:clrScheme></a:themeElements>
            </a:theme>
            """;
        const string click = """<a:hlinkClick r:id="rIdCellLink"/>""";
        const string shape = $"""
            <p:sp><p:nvSpPr><p:cNvPr id="7" name="Linked shape"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="914400" y="2743200"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
              <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/>{click}</a:rPr><a:t>Shape</a:t></a:r></a:p></p:txBody>
            </p:sp>
            """;
        var parts = LinkedCellTableParts(linkFrame: false);
        parts["[Content_Types].xml"] = parts["[Content_Types].xml"].Replace("</Types>",
            """<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/></Types>""",
            StringComparison.Ordinal);
        const string presentationRels = "ppt/_rels/presentation.xml.rels";
        parts[presentationRels] = parts[presentationRels].Replace("</Relationships>",
            """<Relationship Id="theme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/></Relationships>""",
            StringComparison.Ordinal);
        parts["ppt/theme/theme1.xml"] = theme;
        const string slidePart = "ppt/slides/slide1.xml";
        string slide = parts[slidePart]
            .Replace("<p:sld ", """
                <p:sld xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:ahyp="http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor" mc:Ignorable="ahyp"
                """ + " ", StringComparison.Ordinal)
            .Replace("</p:spTree>", shape + "</p:spTree>", StringComparison.Ordinal);
        var fonts = new PortableRenderingTests.PinnedResolver();

        PdfPage defaultPage = Render();
        PdfPage textPage = Render("tx");
        TestAssert.Equal("Cell|Shape", TextWithPaint(defaultPage, "1 g"));
        TestAssert.Equal("Cell|Shape", TextWithPaint(textPage, "1 0 0 rg"));
        TestAssert.Equal(2, textPage.Annotations.Count);
        TestAssert.True(textPage.Annotations.All(annotation => annotation.Uri == "https://example.invalid/cell"),
            "The original direct click still owns both annotations.");
        TestAssert.True(defaultPage.Annotations.SequenceEqual(textPage.Annotations),
            "Selecting text paint leaves click geometry and destinations unchanged.");

        PdfPage paragraphText = Render("tx", paragraphDefault: true);
        TestAssert.Equal(textPage.Content, paragraphText.Content);
        TestAssert.True(textPage.Annotations.SequenceEqual(paragraphText.Annotations),
            "Paragraph-owned click paint preserves the shape and cell links.");
        foreach (PdfPage fallback in new[] { Render("hlink", paragraphDefault: true),
            Render("tx", paragraphDefault: true, directClickOverridesDefault: true) })
        {
            TestAssert.Equal(defaultPage.Content, fallback.Content);
            TestAssert.True(defaultPage.Annotations.SequenceEqual(fallback.Annotations),
                "The selected click keeps its own paint and destination.");
        }

        PdfPage fieldPaint = Render("tx", slideNumber: true);
        PdfPage fieldTheme = Render("hlink", slideNumber: true);
        TestAssert.Equal("1|1", TextWithPaint(fieldPaint, "1 0 0 rg"));
        TestAssert.Equal("1|1", TextWithPaint(fieldTheme, "1 g"));
        TestAssert.Equal(2, fieldPaint.Annotations.Count);
        TestAssert.True(fieldTheme.Annotations.SequenceEqual(fieldPaint.Annotations),
            "The two computed slide numbers retain identical hitboxes and targets across paint choices.");

        PdfPage trimmedCell = Render("tx", leadingEmptyCellParagraph: true);
        TestAssert.Equal("Cell|Shape", TextWithPaint(trimmedCell, "1 0 0 rg"));
        TestAssert.Equal(textPage.Content, trimmedCell.Content);
        TestAssert.True(textPage.Annotations.SequenceEqual(trimmedCell.Annotations),
            "Skipping a leading empty paragraph preserves the cell link's text paint and destination.");

        foreach (PdfPage fallback in new[] { Render("hlink"), Render("unknown"),
            Render("tx", extensionUri: "{00000000-0000-0000-0000-000000000000}"), Render("tx", outsideClick: true) })
        {
            TestAssert.Equal(defaultPage.Content, fallback.Content);
            TestAssert.True(defaultPage.Annotations.SequenceEqual(fallback.Annotations),
                "Unselected and unrelated extensions preserve the original click.");
        }

        PdfPage translucent = Render("tx", fill: halfRed);
        TestAssert.True(translucent.Content.Split('\n').Count(line => line.TrimEnd('\r') == "1 0 0 rg") == 4,
            "The two translucent glyph outlines and their underlines carry the authored red paint.");
        TestAssert.True(translucent.ExtGStates.Any(state => state.FillAlpha == 0.5d),
            "Selected text paint carries its authored opacity.");
        TestAssert.True(defaultPage.Annotations.SequenceEqual(translucent.Annotations),
            "Partial opacity does not move the clickable text.");
        PdfPage transparent = Render("tx", fill: noFill);
        TestAssert.Equal(Render(fill: noFill).Content, transparent.Content);
        TestAssert.Equal(string.Empty, TextWithPaint(transparent, "1 g"));

        PdfPage Render(string? selector = null, string extensionUri = uri, bool outsideClick = false, string fill = solidRed,
            bool leadingEmptyCellParagraph = false, bool paragraphDefault = false, bool directClickOverridesDefault = false,
            bool slideNumber = false)
        {
            string extension = selector is null ? string.Empty : $"""
                <a:extLst><a:ext uri="{extensionUri}"><ahyp:hlinkClr val="{selector}"/></a:ext></a:extLst>
                """;
            string selectedClick = selector is null || outsideClick
                ? click + extension
                : $"""<a:hlinkClick r:id="rIdCellLink">{extension}</a:hlinkClick>""";
            string styled = slide.Replace("<a:rPr sz=\"1800\">", "<a:rPr sz=\"1800\">" + fill, StringComparison.Ordinal);
            parts[slidePart] = paragraphDefault
                ? styled.Replace(click, directClickOverridesDefault ? click : string.Empty, StringComparison.Ordinal)
                    .Replace("<a:p><a:r>", $"<a:p><a:pPr><a:defRPr>{selectedClick}</a:defRPr></a:pPr><a:r>", StringComparison.Ordinal)
                : styled.Replace(click, selectedClick, StringComparison.Ordinal);
            if (leadingEmptyCellParagraph)
            {
                const string cellBody = "<a:txBody><a:bodyPr/><a:lstStyle/>";
                parts[slidePart] = parts[slidePart].Replace(cellBody, cellBody + "<a:p/>", StringComparison.Ordinal);
            }
            if (slideNumber)
            {
                XNamespace drawing = "http://schemas.openxmlformats.org/drawingml/2006/main";
                var authored = XDocument.Parse(parts[slidePart], LoadOptions.PreserveWhitespace);
                foreach (var run in authored.Descendants(drawing + "r").ToArray())
                {
                    var text = run.Element(drawing + "t")!;
                    run.Name = drawing + "fld";
                    run.SetAttributeValue("id", text.Value == "Cell" ? "{00000000-0000-0000-0000-000000000001}"
                        : "{00000000-0000-0000-0000-000000000002}");
                    run.SetAttributeValue("type", "slidenum");
                    text.Value = "999";
                }
                parts[slidePart] = authored.ToString(SaveOptions.DisableFormatting);
            }
            string input = TestFixtures.WriteTempPackage(".pptx", parts);
            var (pages, diagnostics) = RenderSlidePages(input, fonts);
            TestAssert.Equal(0, diagnostics.Count);
            PdfPage page = pages.Single();
            PdfContentValidator.ValidatePage(page, 0, default);
            return page;
        }

        static string TextWithPaint(PdfPage page, string fillOperator) => string.Join('|', DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
            .Where(frame => frame.VisibleTextPaint is true &&
                frame.Block.Split('\n').Any(line => line.TrimEnd('\r') == fillOperator))
            .SelectMany(frame => DocxCommentsTests.ReadEmbeddedGlyphTextShows(
                new PdfPage(page.Width, page.Height, frame.Block, page.Fonts), usePageCoordinates: false, honorActualText: false))
            .Select(show => show.Text).Order(StringComparer.Ordinal));
    }

    internal static string WriteLinkedCellTable(bool linkFrame) =>
        TestFixtures.WriteTempPackage(".pptx", LinkedCellTableParts(linkFrame));

    private static Dictionary<string, string> LinkedCellTableParts(bool linkFrame)
    {
        const string frameRelationship = """<Relationship Id="rIdFrameLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/table" TargetMode="External"/>""";
        const string frameProperties = """<p:nvGraphicFramePr><p:cNvPr id="6" name="LinkedTable"><a:hlinkClick r:id="rIdFrameLink"/></p:cNvPr><p:nvPr/></p:nvGraphicFramePr>""";
        return new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/_rels/slide1.xml.rels"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  {{(linkFrame ? frameRelationship : "")}}
                  <Relationship Id="rIdCellLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/cell" TargetMode="External"/>
                </Relationships>
                """,
            ["ppt/slides/slide1.xml"] = $$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      {{(linkFrame ? frameProperties : "")}}
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl>
                        <a:tblGrid><a:gridCol w="1828800"/></a:tblGrid>
                        <a:tr h="914400"><a:tc>
                          <a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="1800"><a:latin typeface="Link Sans"/><a:hlinkClick r:id="rIdCellLink"/></a:rPr><a:t>Cell</a:t></a:r></a:p></a:txBody>
                          <a:tcPr/>
                        </a:tc></a:tr>
                      </a:tbl></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        };
    }

    public static void PptxChartFrameHyperlinkEmitsUriAnnotation()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8(PptxTests.BasicContentTypes()),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
                  <Relationship Id="rIdFrameLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/chart" TargetMode="External"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:nvGraphicFramePr><p:cNvPr id="6" name="LinkedChart"><a:hlinkClick r:id="rIdFrameLink"/></p:cNvPr><p:nvPr/></p:nvGraphicFramePr>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="5486400" cy="3657600"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rIdChart"/></a:graphicData></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/charts/chart1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:lineChart>
                  <c:grouping val="standard"/>
                  <c:ser>
                    <c:cat><c:strLit><c:ptCount val="2"/><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt></c:strLit></c:cat>
                    <c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v>20</c:v></c:pt></c:numLit></c:val>
                  </c:ser>
                  <c:axId val="10"/><c:axId val="20"/>
                </c:lineChart><c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:axPos val="b"/><c:tickLblPos val="none"/><c:crossAx val="20"/></c:catAx><c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/><c:min val="0"/><c:max val="20"/></c:scaling><c:axPos val="l"/><c:tickLblPos val="none"/><c:crossAx val="10"/></c:valAx></c:plotArea></c:chart></c:chartSpace>
                """)
        });

        (IReadOnlyList<PdfPage> pages, List<OoxPdfDiagnostic> diagnostics) = RenderSlidePages(input, new TestFaceFontResolver());

        PdfLinkAnnotation annotation = pages.Single().Annotations.Single();
        TestAssert.Equal("https://example.invalid/chart", annotation.Uri);
        TestAssert.Equal(72d, annotation.X);
        TestAssert.Equal(180d, annotation.Y);
        TestAssert.Equal(432d, annotation.Width);
        TestAssert.Equal(288d, annotation.Height);
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_HYPERLINK" && d.Id != "PPTX_UNSUPPORTED_HYPERLINK_ACTION"), "A resolvable chart-frame link should not emit hyperlink diagnostics.");
    }

    public static void PptxUnknownFrameHyperlinkEmitsUriAnnotation()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/slides/_rels/slide1.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdFrameLink" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://example.invalid/frame" TargetMode="External"/>
                </Relationships>
                """,
            ["ppt/slides/slide1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:graphicFrame>
                      <p:nvGraphicFramePr><p:cNvPr id="6" name="LinkedUnknown"><a:hlinkClick r:id="rIdFrameLink"/></p:cNvPr><p:nvPr/></p:nvGraphicFramePr>
                      <p:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></p:xfrm>
                      <a:graphic><a:graphicData uri="http://example.invalid/unknown-shape" /></a:graphic>
                    </p:graphicFrame>
                  </p:spTree></p:cSld>
                </p:sld>
                """
        });

        (IReadOnlyList<PdfPage> pages, _) = RenderSlidePages(input, new TestFaceFontResolver());

        PdfLinkAnnotation annotation = pages.Single().Annotations.Single();
        TestAssert.Equal("https://example.invalid/frame", annotation.Uri);
        TestAssert.Equal(72d, annotation.X);
        TestAssert.Equal(396d, annotation.Y);
        TestAssert.Equal(144d, annotation.Width);
        TestAssert.Equal(72d, annotation.Height);
    }
}
