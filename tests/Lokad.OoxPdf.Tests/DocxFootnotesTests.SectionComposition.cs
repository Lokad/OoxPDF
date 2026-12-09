using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxFootnotesTests
{
    public static void DocxSectionStartsKeepPictureAndTableContentOnOwnedPages() =>
        CheckComposedSectionStarts(["picture", "table"]);

    public static void DocxSectionStartsKeepCommentAndMixedContentOnOwnedPages() =>
        CheckComposedSectionStarts(["comment", "mixed"]);

    public static void DocxNextColumnSectionStartsKeepTextInItsColumnAndPage()
    {
        XNamespace w = NoteWord;
        const string first = "FIRST SECTION WORDS";
        const string second = "SECOND SECTION WORDS";
        const string third = "THIRD SECTION WORDS";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var samePage = Render(afterColumns: 2, lastColumn: false);
            TestAssert.Equal(1, samePage.Length);
            var firstGlyphs = Find(samePage[0], first);
            var secondGlyphs = Find(samePage[0], second);
            TestAssert.True(secondGlyphs.X - firstGlyphs.X > 150d, "The following section starts in the next column.");
            TestAssert.True(Math.Abs(secondGlyphs.Y - firstGlyphs.Y) < 0.01d, "The next column starts at the shared top.");
            TestAssert.Equal(1, samePage[0].Images.Count);

            var mirrored = Render(2, false, settings: new XElement(w + "settings", new XElement(w + "mirrorMargins"))).Single();
            TestAssert.Equal(samePage[0].Content, mirrored.Content);
            TestAssert.Equal(1, mirrored.Images.Count);

            var mirroredSideGutter = Render(2, false, gutterTwips: 240,
                settings: new XElement(w + "settings", new XElement(w + "mirrorMargins")));
            TestAssert.Equal(2, mirroredSideGutter.Length);
            TestAssert.Equal(firstGlyphs.X, Find(mirroredSideGutter[1], second).X);

            var nextPage = Render(2, false, "nextPage", paperWidth: 540);
            TestAssert.Equal(2, nextPage.Length);
            TestAssert.Equal(secondGlyphs.X, Find(nextPage[0], second).X);
            TestAssert.Equal(firstGlyphs.X, Find(nextPage[1], third).X);

            foreach (var (afterColumns, lastColumn) in new[] { (2, true), (1, false) })
            {
                var paged = Render(afterColumns, lastColumn);
                TestAssert.Equal(2, paged.Length);
                TestAssert.Equal(lastColumn ? secondGlyphs.X : firstGlyphs.X, Find(paged[0], first).X);
                TestAssert.Equal(firstGlyphs.X, Find(paged[1], second).X);
                TestAssert.Equal(1, paged.Sum(page => page.Images.Count));
            }

            var continuous = Render(2, false, "continuous");
            TestAssert.Equal(1, continuous.Length);
            TestAssert.Equal(secondGlyphs.X, Find(continuous[0], third).X);
            TestAssert.Equal(0, continuous[0].Annotations.Single().Destination?.PageIndex);

            var differentPaper = Render(2, false, "continuous", paperWidth: 540);
            TestAssert.Equal(2, differentPaper.Length);
            TestAssert.Equal(612d, differentPaper[0].Width);
            TestAssert.Equal(540d, differentPaper[1].Width);
            TestAssert.Equal(1, differentPaper[0].Images.Count);
            TestAssert.Equal(secondGlyphs, Find(differentPaper[0], second));
            TestAssert.Equal(Find(nextPage[1], third), Find(differentPaper[1], third));
            TestAssert.Equal(1, differentPaper[0].Annotations.Single().Destination?.PageIndex);

            PdfPage[] Render(int afterColumns, bool lastColumn, string? thirdStart = null, int paperWidth = 612,
                XElement? settings = null, int gutterTwips = 0)
            {
                DocxDocument source = ReadComposedSections("nextPage", "nextColumn", "picture", mode, editBody: body =>
                {
                    XElement closingSection = body.Descendants(w + "sectPr").First();
                    XElement finalSection = body.Element(w + "sectPr")!;
                    closingSection.Add(SectionColumns(2));
                    finalSection.Add(SectionColumns(afterColumns));
                    if (gutterTwips != 0)
                    {
                        closingSection.Element(w + "pgMar")!.SetAttributeValue(w + "gutter", gutterTwips);
                        finalSection.Element(w + "pgMar")!.SetAttributeValue(w + "gutter", gutterTwips);
                    }
                    if (lastColumn)
                    {
                        body.Descendants(w + "r").First().AddFirst(new XElement(w + "br", new XAttribute(w + "type", "column")));
                    }
                    if (thirdStart is not null)
                    {
                        const string target = "PublicThirdSection";
                        body.Elements(w + "p").First().Add(new XElement(w + "hyperlink", new XAttribute(w + "anchor", target),
                            new XElement(w + "r", new XElement(w + "t", "Follow"))));
                        body.Elements(w + "p").Last().AddFirst(new XElement(w + "pPr", new XElement(finalSection)));
                        finalSection.Element(w + "type")!.SetAttributeValue(w + "val", thirdStart);
                        finalSection.Element(w + "pgSz")!.SetAttributeValue(w + "w", paperWidth * 20);
                        finalSection.AddBeforeSelf(new XElement(w + "p",
                            new XElement(w + "bookmarkStart", new XAttribute(w + "id", "1"), new XAttribute(w + "name", target)),
                            new XElement(w + "r", new XElement(w + "t", third)),
                            new XElement(w + "bookmarkEnd", new XAttribute(w + "id", "1"))));
                    }
                }, settings: settings);
                return SectionCompositionRenderer(mode).RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            }
        }

        static (string Text, double Size, double X, double Y) Find(PdfPage page, string label) =>
            PhysicalSectionGlyphs(page).Single(glyphs => glyphs.Text == label);
    }

    public static void DocxNextColumnSharesEquivalentSectionNoteSettings()
    {
        XNamespace w = NoteWord;
        const string first = "FIRST SECTION WORDS";
        const string second = "SECOND SECTION WORDS";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = SectionCompositionRenderer(mode);
            var baseline = Render().Single();
            var firstGlyphs = Find(baseline, first);
            TestAssert.True(Find(baseline, second).X > firstGlyphs.X + 150d,
                "The control starts its incoming section in the second column.");
            TestAssert.Equal(1, baseline.Images.Count);

            foreach (string noteKind in new[] { "footnotePr", "endnotePr" })
            {
                foreach (string? restart in new[] { null, "continuous" })
                {
                    var actual = Render(noteKind, restart).Single();
                    TestAssert.Equal(baseline.Content, actual.Content);
                    TestAssert.Equal(1, actual.Images.Count);
                }

                var canonical = Render(noteKind, firstStart: "1", secondStart: "1").Single();
                string equivalent = noteKind == "footnotePr" ? "+1" : "01";
                var normalized = Render(noteKind, firstStart: "1", secondStart: equivalent).Single();
                TestAssert.Equal(canonical.Content, normalized.Content);
                TestAssert.Equal(1, normalized.Images.Count);

                var decimalFormats = Render(noteKind, firstFormat: "decimal", secondFormat: "decimal").Single();
                var bulletFormat = Render(noteKind, firstFormat: "decimal", secondFormat: "bullet").Single();
                TestAssert.Equal(decimalFormats.Content, bulletFormat.Content);
                TestAssert.Equal(1, bulletFormat.Images.Count);
                AssertPageBreak(Render(noteKind, firstFormat: "decimal", secondFormat: "lowerRoman"));

                string defaultFormat = noteKind == "footnotePr" ? "decimal" : "lowerRoman";
                var explicitDefault = Render(noteKind, secondFormat: defaultFormat).Single();
                TestAssert.Equal(baseline.Content, explicitDefault.Content);
                AssertPageBreak(Render(noteKind, secondFormat: defaultFormat, documentFormat: "upperRoman"));

                AssertPageBreak(Render(noteKind, "eachSect"));
                AssertPageBreak(Render(noteKind, firstStart: "1", secondStart: "2"));
                AssertPageBreak(Render(noteKind, firstStart: "1", secondStart: "bad"));
            }

            foreach (var (noteKind, position) in new[] { ("endnotePr", "sectEnd"), ("footnotePr", "pageBottom") })
            {
                var matchingPosition = Render(noteKind, sectionPosition: position).Single();
                TestAssert.Equal(baseline.Content, matchingPosition.Content);
                TestAssert.Equal(1, matchingPosition.Images.Count);
            }

            var beneathText = Render("footnotePr", firstSectionPosition: "beneathText", sectionPosition: "beneathText").Single();
            var sectionEndAlias = Render("footnotePr", firstSectionPosition: "beneathText", sectionPosition: "sectEnd").Single();
            TestAssert.Equal(baseline.Content, beneathText.Content);
            TestAssert.Equal(beneathText.Content, sectionEndAlias.Content);
            TestAssert.Equal(1, sectionEndAlias.Images.Count);
            AssertPageBreak(Render("footnotePr", sectionPosition: "beneathText"));
            AssertPageBreak(Render("footnotePr", firstSectionPosition: "beneathText", sectionPosition: "pageBottom"));

            void AssertPageBreak(PdfPage[] pages)
            {
                TestAssert.Equal(2, pages.Length);
                TestAssert.Equal(firstGlyphs.X, Find(pages[1], second).X);
                TestAssert.True(PhysicalSectionGlyphs(pages[0]).All(glyphs => glyphs.Text != second),
                    "Distinct note settings keep the incoming section on the following page.");
                TestAssert.Equal(1, pages[0].Images.Count);
            }

            PdfPage[] Render(string? noteKind = null, string? documentRestart = null,
                string? firstStart = null, string? secondStart = null, string? sectionPosition = null,
                string? firstFormat = null, string? secondFormat = null, string? documentFormat = null,
                string? firstSectionPosition = null)
            {
                var settings = noteKind is not null && (documentRestart is not null || documentFormat is not null)
                    ? new XElement(w + "settings", NoteProperties(noteKind, documentRestart, format: documentFormat)) : null;
                var source = ReadComposedSections("nextPage", "nextColumn", "picture", mode,
                    editBody: body =>
                    {
                        var preceding = body.Descendants(w + "sectPr").First();
                        preceding.Add(SectionColumns(2));
                        var incoming = body.Element(w + "sectPr")!;
                        incoming.Add(SectionColumns(2));
                        if (noteKind is not null)
                        {
                            if (firstStart is not null || firstFormat is not null || firstSectionPosition is not null)
                                preceding.AddFirst(NoteProperties(noteKind, start: firstStart, format: firstFormat,
                                    position: firstSectionPosition));
                            incoming.AddFirst(NoteProperties(noteKind, sectionPosition is null ? "continuous" : null,
                                secondStart, secondFormat, sectionPosition));
                        }
                    }, settings: settings);
                if (firstSectionPosition is not null)
                {
                    var preceding = source.BodyElements.OfType<DocxSectionBreakElement>().Single();
                    TestAssert.Equal(firstSectionPosition, preceding.PageSettings.FootnoteReferenceSettings.PositionValue);
                    TestAssert.Equal(sectionPosition, source.FinalSectionBreak!.PageSettings.FootnoteReferenceSettings.PositionValue);
                }
                return renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            }
        }

        XElement NoteProperties(string noteKind, string? restart = null, string? start = null, string? format = null,
            string? position = null) => new(w + noteKind,
            position is null ? null : new XElement(w + "pos", new XAttribute(w + "val", position)),
            format is null ? null : new XElement(w + "numFmt", new XAttribute(w + "val", format)),
            start is null ? null : new XElement(w + "numStart", new XAttribute(w + "val", start)),
            restart is null ? null : new XElement(w + "numRestart", new XAttribute(w + "val", restart)));

        static (string Text, double Size, double X, double Y) Find(PdfPage page, string label) =>
            PhysicalSectionGlyphs(page).Single(glyphs => glyphs.Text == label);
    }

    public static void DocxNextColumnFallbackRestartsOwnedPageNumber()
    {
        XNamespace w = NoteWord;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (columns, exhausted) in new[] { (2, true), (1, false) })
        {
            var source = ReadComposedSections("nextPage", "nextColumn", "picture", mode, editBody: body =>
            {
                var first = body.Elements(w + "p").First();
                var second = body.Elements(w + "p").Last();
                var final = body.Element(w + "sectPr")!;
                first.Descendants(w + "sectPr").Single().Add(SectionColumns(2));
                final.Add(new XElement(w + "pgNumType", new XAttribute(w + "start", 40)), SectionColumns(columns));
                if (exhausted)
                    first.Descendants(w + "r").First().AddFirst(new XElement(w + "br", new XAttribute(w + "type", "column")));
                const string target = "NumberedSection";
                first.Add(new XElement(w + "hyperlink", new XAttribute(w + "anchor", target), Run("Follow")));
                second.AddFirst(new XElement(w + "bookmarkStart", new XAttribute(w + "id", 1), new XAttribute(w + "name", target)));
                second.Add(Run(" BODY PAGE "), Field("PAGE"), Run(" OF "), Field("NUMPAGES"),
                    new XElement(w + "bookmarkEnd", new XAttribute(w + "id", 1)));
            });
            var pages = SectionCompositionRenderer(mode).RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            TestAssert.Equal(1, pages[0].Images.Count);
            TestAssert.Equal(1, pages[0].Annotations.Single().Destination?.PageIndex);
            var text = DocxPageFootnoteNumberingTests.DecodeText(pages[1]);
            TestAssert.True(Regex.Replace(text, @"\s+", "").Contains("BODYPAGE40OF2", StringComparison.Ordinal),
                $"Expected BODY PAGE 40 OF 2 on the owned page, got '{text}'.");
        }

        XElement Run(string text) => new(w + "r", new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
        XElement Field(string instruction) => new(w + "fldSimple", new XAttribute(w + "instr", instruction), Run("900"));
    }

    public static void DocxStandaloneInlineSmartArtReservesItsFrameWithoutPainting()
    {
        XNamespace w = NoteWord;
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XNamespace diagram = "http://schemas.openxmlformats.org/drawingml/2006/diagram";
        const string width = "6146800";
        const string height = "1496060";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            PdfPage supportedPicture = Paint(height, picture: true);
            PdfPage diagramFootprint = Paint(height);
            PdfPage missing = Paint(null);
            var expected = PhysicalSectionGlyphs(supportedPicture);
            var actual = PhysicalSectionGlyphs(diagramFootprint);
            TestAssert.True(expected.Select(glyph => glyph.Text).SequenceEqual(actual.Select(glyph => glyph.Text)),
                "Both frames preserve every surrounding glyph in source order.");
            TestAssert.Equal(expected.Single(glyph => glyph.Text == "FIRST SECTION WORDS"),
                actual.Single(glyph => glyph.Text == "FIRST SECTION WORDS"));
            double heading = actual.Single(glyph => glyph.Text == "SECOND SECTION WORDS").Y;
            double pictureHeading = expected.Single(glyph => glyph.Text == "SECOND SECTION WORDS").Y;
            double omittedHeading = PhysicalSectionGlyphs(missing).Single(glyph => glyph.Text == "SECOND SECTION WORDS").Y;
            TestAssert.True(Math.Abs(heading - pictureHeading) < 1d && omittedHeading - heading > 90d,
                "The inkless diagram reserves the same fitted line as the picture.");
            TestAssert.Equal(1, supportedPicture.Images.Count);
            TestAssert.Equal(0, diagramFootprint.Images.Count);
            TestAssert.Equal(0, diagramFootprint.Annotations.Count);
            TestAssert.Equal(missing.Content, Paint("9223372036854775807").Content);
            TestAssert.Equal(missing.Content, Paint("0").Content);
            TestAssert.Equal(Paint(null, mixedText: true).Content, Paint(height, mixedText: true).Content);

            PdfPage Paint(string? heightValue, bool picture = false, bool mixedText = false)
            {
                var source = ReadComposedSections(null, "continuous", "picture", mode, editBody: body =>
                {
                    var first = body.Elements(w + "p").First();
                    var section = first.Descendants(w + "sectPr").Single();
                    section.Remove();
                    var inline = first.Descendants(wp + "inline").Single();
                    var run = inline.Ancestors(w + "r").Single();
                    run.Remove();
                    first.AddAfterSelf(new XElement(w + "p", new XElement(w + "pPr", section), run,
                        mixedText ? new XElement(w + "r", new XElement(w + "t", "MIXED CONTROL")) : null));
                    var extent = inline.Element(wp + "extent")!;
                    extent.SetAttributeValue("cx", width);
                    extent.SetAttributeValue("cy", heightValue);
                    var graphic = inline.Element(a + "graphic")!.Element(a + "graphicData")!;
                    if (picture)
                    {
                        var shapeExtent = graphic.Descendants(a + "ext").Single();
                        shapeExtent.SetAttributeValue("cx", width);
                        shapeExtent.SetAttributeValue("cy", heightValue);
                    }
                    else
                    {
                        graphic.SetAttributeValue("uri", diagram.NamespaceName);
                        graphic.ReplaceNodes(new XElement(diagram + "relIds"));
                    }
                });
                return SectionCompositionRenderer(mode).RenderPagesAsync(source, null, default)
                    .ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxCompleteContinuousSectionsOmitOnlyTheFallbackWarning()
    {
        XNamespace w = NoteWord;
        const string warning = "DOCX_UNSUPPORTED_SECTION_BREAK";
        string[] labels = ["FIRST SECTION WORDS", "SECOND SECTION WORDS", "THIRD SECTION WORDS", "FOURTH SECTION WORDS"];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var paged = Render("continuous", pageBreaks: true);
            var nextPage = Render("nextPage", pageBreaks: true);
            TestAssert.Equal(labels.Length, paged.Length);
            TestAssert.True(nextPage.Select(page => page.Content).SequenceEqual(paged.Select(page => page.Content)),
                "Authored page starts retain the same native paint and physical owners.");
            for (int page = 0; page < labels.Length; page++)
                _ = PortableRenderingTests.ReadPaintedSourceLabel(paged[page], labels[page]);

            var flow = Render("continuous", pageBreaks: false).Single();
            var stored = Render("continuous", pageBreaks: false, stored: true).Single();
            TestAssert.Equal(flow.Content, stored.Content);
            _ = PortableRenderingTests.ReadPaintedSourceLabels(flow, labels);
            var noGrid = Render("continuous", pageBreaks: false, defaultGrid: true).Single();
            TestAssert.Equal(flow.Content, noGrid.Content);

            _ = Render("continuous", pageBreaks: true, fallback: "paper");
            _ = Render("continuous", pageBreaks: true, fallback: "paper", stored: true);
            _ = Render("continuous", pageBreaks: false, fallback: "columns");
            _ = Render("continuous", pageBreaks: false, fallback: "header-distance");
            _ = Render("continuous", pageBreaks: false, fallback: "nested-unknown");
            _ = Render("continuous", pageBreaks: false, fallback: "document-grid");
            _ = Render("continuous", pageBreaks: false, fallback: "untyped-grid");

            PdfPage[] Render(string type, bool pageBreaks, string? fallback = null, bool defaultGrid = false, bool stored = false)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = ReadComposedSections(type, type, "plain", mode,
                    fallback: fallback is "columns" or "header-distance" ? fallback : null, editBody: body =>
                    {
                        XElement first = body.Elements(w + "p").First();
                        XElement second = body.Elements(w + "p").Last();
                        XElement final = body.Element(w + "sectPr")!;
                        XElement SectionProperties() => new(w + "pPr",
                            pageBreaks ? new XElement(w + "pageBreakBefore") : null,
                            new XElement(first.Element(w + "pPr")!.Element(w + "sectPr")!));
                        second.AddFirst(SectionProperties());
                        var third = new XElement(w + "p", SectionProperties(), Text(labels[2]));
                        var fourth = new XElement(w + "p",
                            pageBreaks ? new XElement(w + "pPr", new XElement(w + "pageBreakBefore")) : null,
                            Text(labels[3]));
                        final.AddBeforeSelf(stored
                            ? new XElement(w + "sdt", new XElement(w + "sdtPr"), new XElement(w + "sdtContent", third))
                            : third, fourth);
                        if (fallback == "paper")
                            final.Element(w + "pgSz")!.SetAttributeValue(w + "w", "10800");
                        if (defaultGrid)
                            foreach (XElement section in body.Descendants(w + "sectPr"))
                                section.Add(new XElement(w + "docGrid", new XAttribute(w + "type", "default"),
                                    new XAttribute(w + "linePitch", 360)));
                        if (fallback is "document-grid" or "untyped-grid")
                            final.Add(new XElement(w + "docGrid", new XAttribute(w + "linePitch", 360),
                                fallback == "document-grid" ? new XAttribute(w + "type", "lines") : null));
                        if (fallback == "nested-unknown")
                            final.AddBeforeSelf(new XElement(w + "tbl", new XElement(w + "tr", new XElement(w + "tc",
                                new XElement(w + "p", new XElement(w + "pPr", new XElement(w + "sectPr",
                                    new XElement(w + "type", new XAttribute(w + "val", "unknown")))), Text("Cell control"))))));

                        XElement Text(string label) => new(w + "r", new XElement(w + "t", label));
                    }, diagnosticSink: diagnostics.Add);
                var pages = SectionCompositionRenderer(mode).RenderPagesAsync(source, diagnostics.Add, default)
                    .ToBlockingEnumerable().ToArray();
                var warnings = diagnostics.Where(item => item.Id == warning).ToArray();
                TestAssert.Equal(fallback is null ? 0 : 1, warnings.Length);
                if (fallback is not null) TestAssert.Equal("/word/document.xml", warnings[0].PartName);
                return pages;
            }
        }
    }


    public static void DocxFloatingPicturePreservesMatchingContinuousSectionStart()
    {
        XNamespace w = NoteWord;
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            Check("continuous", 1);
            Check("nextPage", 2);
            Check("continuous", 2, fallback: "margins");
            Check("continuous", 2, fallback: "columns");
            Check("continuous", 2, fallback: "header");
            Check("continuous", 2, notes: true);

            void Check(string incoming, int pageCount, string? fallback = null, bool notes = false)
            {
                var source = ReadComposedSections(null, incoming, "picture", mode, notes, fallback, editBody: body =>
                {
                    var anchor = body.Descendants(wp + "inline").Single();
                    anchor.Name = wp + "anchor";
                    anchor.SetAttributeValue("simplePos", "0");
                    anchor.SetAttributeValue("relativeHeight", "0");
                    anchor.SetAttributeValue("behindDoc", "0");
                    anchor.SetAttributeValue("locked", "0");
                    anchor.SetAttributeValue("layoutInCell", "1");
                    anchor.SetAttributeValue("allowOverlap", "1");
                    anchor.AddFirst(
                        new XElement(wp + "simplePos", new XAttribute("x", "0"), new XAttribute("y", "0")),
                        new XElement(wp + "positionH", new XAttribute("relativeFrom", "page"),
                            new XElement(wp + "posOffset", 220 * 12700)),
                        new XElement(wp + "positionV", new XAttribute("relativeFrom", "page"),
                            new XElement(wp + "posOffset", 240 * 12700)));
                    anchor.Element(wp + "docPr")!.AddBeforeSelf(
                        new XElement(wp + "wrapSquare", new XAttribute("wrapText", "bothSides")));
                });
                TestAssert.True(source.FloatingDrawings.Single().Image is not null, "The PNG belongs to a floating body drawing.");
                var pages = SectionCompositionRenderer(mode).RenderPagesAsync(source, null, default)
                    .ToBlockingEnumerable().ToArray();
                TestAssert.Equal(pageCount, pages.Length);
                TestAssert.Contains("FIRST SECTION WORDS", string.Concat(PhysicalSectionGlyphs(pages[0]).Select(glyph => glyph.Text)));
                TestAssert.Contains("SECOND SECTION WORDS", string.Concat(PhysicalSectionGlyphs(pages[pageCount - 1]).Select(glyph => glyph.Text)));
                if (pageCount > 1)
                    TestAssert.DoesNotContain("SECOND SECTION WORDS", string.Concat(PhysicalSectionGlyphs(pages[0]).Select(glyph => glyph.Text)));
                TestAssert.Equal(1, pages.Sum(page => page.Images.Count));
                TestAssert.Contains($"/{pages[0].Images.Single().ResourceName} Do", pages[0].Content);
            }
        }
    }

    public static void DocxLaterPagePictureKeepsEarlierNextColumnOwnership()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var control = RenderNextColumnWithLaterPicture(mode, withPicture: false);
            var later = RenderNextColumnWithLaterPicture(mode, withPicture: true);
            TestAssert.Equal(2, control.Length);
            TestAssert.True(later.Length == control.Length, "A picture after the authored page start preserves the earlier shared column.");
            for (int page = 0; page < later.Length; page++)
                TestAssert.True(PhysicalSectionGlyphs(control[page]).SequenceEqual(PhysicalSectionGlyphs(later[page])),
                    "The picture preserves visible words and their physical page geometry.");
            var firstGlyphs = PhysicalSectionGlyphs(later[0]);
            TestAssert.True(firstGlyphs.Single(g => g.Text == "SECOND SECTION WORDS").X >
                firstGlyphs.Single(g => g.Text == "FIRST SECTION WORDS").X + 150d, "The second section occupies the next column.");
            TestAssert.True(NextColumnDestinations(later[0]).SequenceEqual(new int?[] { 0, 1 }),
                "Both links keep their authored physical destinations.");
            TestAssert.Equal(1, later[0].Images.Count);
            TestAssert.Equal(1, later[1].Images.Count);
            TestAssert.Contains($"/{later[1].Images.Single().ResourceName} Do", later[1].Content);

            var hardBreak = RenderNextColumnWithLaterPicture(mode, withPicture: true, useRunPageBreak: true);
            TestAssert.Equal(later.Length, hardBreak.Length);
            TestAssert.True(PhysicalSectionGlyphs(later[0]).SequenceEqual(PhysicalSectionGlyphs(hardBreak[0])),
                "A leading hard page break preserves the earlier page's words and column positions.");
            TestAssert.True(PhysicalSectionGlyphs(later[1]).Select(glyphs => glyphs.Text)
                .SequenceEqual(PhysicalSectionGlyphs(hardBreak[1]).Select(glyphs => glyphs.Text)),
                "The same later labels stay on the page with the anchored picture.");
            TestAssert.True(LinkOwners(later[0]).SequenceEqual(LinkOwners(hardBreak[0])),
                "Both source hitboxes retain their original physical destination pages.");
            TestAssert.Equal(1, hardBreak[0].Images.Count);
            TestAssert.Contains($"/{hardBreak[1].Images.Single().ResourceName} Do", hardBreak[1].Content);

            foreach (bool topAndBottom in new[] { false, true })
            {
                var distant = RenderNextColumnWithLaterPicture(mode, withPicture: true, useRunPageBreak: true,
                    editAnchor: anchor => SetPictureWrap(anchor, topAndBottom, intersectsLaterText: false));
                TestAssert.Equal(hardBreak.Length, distant.Length);
                for (int page = 0; page < hardBreak.Length; page++)
                    TestAssert.True(PhysicalSectionGlyphs(hardBreak[page]).SequenceEqual(PhysicalSectionGlyphs(distant[page])) &&
                        LinkOwners(hardBreak[page]).SequenceEqual(LinkOwners(distant[page])),
                        "A distant exclusion preserves the source text and link owners across the authored break.");
                TestAssert.Equal(PicturePaint(hardBreak[0]), PicturePaint(distant[0]));
                TestAssert.Equal(PicturePaint(hardBreak[1]), PicturePaint(distant[1]));

                var intersecting = RenderNextColumnWithLaterPicture(mode, withPicture: true, useRunPageBreak: true,
                    editAnchor: anchor => SetPictureWrap(anchor, topAndBottom, intersectsLaterText: true));
                TestAssert.Equal(distant.Length, intersecting.Length);
                TestAssert.True(PhysicalSectionGlyphs(distant[0]).SequenceEqual(PhysicalSectionGlyphs(intersecting[0])) &&
                    LinkOwners(distant[0]).SequenceEqual(LinkOwners(intersecting[0])),
                    "An exclusion acting on the later page keeps the earlier shared columns and destinations.");
                TestAssert.Equal(PicturePaint(distant[0]), PicturePaint(intersecting[0]));
                var laterGlyphs = PortableRenderingTests.ReadPaintedSourceLabels(intersecting[1], ["LATER PICTURE PAGE"])[0];
                var picture = PicturePaint(intersecting[1]);
                TestAssert.True(laterGlyphs.All(glyph => glyph.Ink.Y + glyph.Ink.Height <= picture.M32 + .001d ||
                    !topAndBottom && (glyph.Ink.X >= picture.M31 + picture.M11 - .001d ||
                        glyph.Ink.Y >= picture.M32 + picture.M22 - .001d)),
                    "The later line clears the active exclusion and retains every glyph.");
                TestAssert.True(!PhysicalSectionGlyphs(distant[1]).SequenceEqual(PhysicalSectionGlyphs(intersecting[1])),
                    "Moving the same picture across the later text exercises actual wrap clearance.");
            }

            var neighbouring = RenderNextColumnWithLaterPicture(mode, withPicture: true, neighbouringPicture: true);
            TestAssert.Equal(3, neighbouring.Length);
            TestAssert.True(PhysicalSectionGlyphs(neighbouring[1]).Any(g => g.Text == "SECOND SECTION WORDS") &&
                neighbouring[1].Images.Count == 1, "The neighbouring picture retains the established separate-page fallback.");
            TestAssert.True(NextColumnDestinations(neighbouring[0]).SequenceEqual(new int?[] { 1, 2 }),
                "Both links follow the fallback's physical page ownership.");
        }

        static IEnumerable<(double X, double Y, double Width, double Height, int? DestinationPage)> LinkOwners(PdfPage page) =>
            page.Annotations.Select(link => (link.X, link.Y, link.Width, link.Height, link.Destination?.PageIndex));

        static System.Numerics.Matrix3x2 PicturePaint(PdfPage page) => DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
            .Single(frame => frame.Block == $"/{page.Images.Single().ResourceName} Do").Transform;

        static void SetPictureWrap(XElement anchor, bool topAndBottom, bool intersectsLaterText)
        {
            XNamespace wp = anchor.Name.Namespace;
            anchor.Element(wp + "wrapNone")!.ReplaceWith(topAndBottom
                ? new XElement(wp + "wrapTopAndBottom")
                : new XElement(wp + "wrapSquare", new XAttribute("wrapText", "bothSides")));
            if (!intersectsLaterText) return;
            anchor.Element(wp + "positionH")!.Element(wp + "posOffset")!.Value = "914400"; // 72pt
            anchor.Element(wp + "positionV")!.Element(wp + "posOffset")!.Value = topAndBottom ? "914400" : "1092200";
        }
    }

    private static PdfPage[] RenderNextColumnWithLaterPicture(OoxPdfDocxMarkupMode mode, bool withPicture,
        bool neighbouringPicture = false, Action<XElement>? editAnchor = null, bool useRunPageBreak = false)
    {
        XNamespace w = NoteWord;
        XNamespace wp = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var source = ReadComposedSections("nextPage", "nextColumn", "picture", mode, editBody: body =>
        {
            var first = body.Elements(w + "p").First();
            var second = body.Elements(w + "p").Last();
            var final = body.Element(w + "sectPr")!;
            first.Descendants(w + "sectPr").Single().Add(SectionColumns(2));
            final.Add(SectionColumns(2));
            first.Add(Link("ColumnBody", "Go"), Link("LaterBody", "Later"));
            Bookmark(second, 1, "ColumnBody");
            var start = Paragraph("LATER PAGE START");
            start.AddFirst(useRunPageBreak
                ? new XElement(w + "r", new XElement(w + "br", new XAttribute(w + "type", "page")))
                : new XElement(w + "pPr", new XElement(w + "pageBreakBefore")));
            var tail = Paragraph("LATER PICTURE PAGE");
            Bookmark(tail, 2, "LaterBody");
            final.AddBeforeSelf(start, tail);
            if (withPicture)
            {
                var graphic = new XElement(first.Descendants(a + "graphic").Single());
                var transformExtent = graphic.Descendants(a + "ext").Single();
                transformExtent.SetAttributeValue("cx", 144 * 12700);
                transformExtent.SetAttributeValue("cy", 72 * 12700);
                var anchor = new XElement(wp + "anchor",
                    new XElement(wp + "positionH", new XAttribute("relativeFrom", "page"),
                        new XElement(wp + "posOffset", 220 * 12700)),
                    new XElement(wp + "positionV", new XAttribute("relativeFrom", "page"),
                        new XElement(wp + "posOffset", 240 * 12700)),
                    new XElement(wp + "extent", new XAttribute("cx", 144 * 12700), new XAttribute("cy", 72 * 12700)),
                    new XElement(wp + "wrapNone"),
                    new XElement(wp + "docPr", new XAttribute("id", 2), new XAttribute("name", "Public anchored picture")),
                    graphic);
                editAnchor?.Invoke(anchor);
                (neighbouringPicture ? second : tail).Add(new XElement(w + "r", new XElement(w + "drawing", anchor)));
            }
        });
        return SectionCompositionRenderer(mode).RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();

        XElement Paragraph(string text) => new(w + "p", new XElement(w + "r", new XElement(w + "t", text)));
        XElement Link(string target, string label) => new(w + "hyperlink", new XAttribute(w + "anchor", target),
            new XElement(w + "r", new XElement(w + "t", label)));
        void Bookmark(XElement paragraph, int id, string name)
        {
            paragraph.AddFirst(new XElement(w + "bookmarkStart", new XAttribute(w + "id", id), new XAttribute(w + "name", name)));
            paragraph.Add(new XElement(w + "bookmarkEnd", new XAttribute(w + "id", id)));
        }
    }

    private static IEnumerable<int?> NextColumnDestinations(PdfPage page) =>
        page.Annotations.Select(link => link.Destination?.PageIndex).Distinct().Order();

    public static void DocxNextColumnSharesOnlyCompatibleStaticFrames()
    {
        XNamespace w = NoteWord;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string change in new[] { "inherit", "distance", "title" })
        {
            var source = ReadComposedSections("nextPage", "nextColumn", "picture", mode, fallback: "header", editBody: body =>
            {
                body.Descendants(w + "sectPr").First().Add(SectionColumns(2));
                var incoming = body.Element(w + "sectPr")!;
                incoming.Add(SectionColumns(2));
                if (change == "distance")
                    incoming.Element(w + "pgMar")!.SetAttributeValue(w + "header", "1080");
                if (change == "title")
                    incoming.Add(new XElement(w + "titlePg"));
            });
            var pages = SectionCompositionRenderer(mode).RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            bool sharesPage = change == "inherit";
            TestAssert.Equal(sharesPage ? 1 : 2, pages.Length);
            var first = PhysicalSectionGlyphs(pages[0]).Single(glyphs => glyphs.Text == "FIRST SECTION WORDS");
            var second = PhysicalSectionGlyphs(pages[^1]).Single(glyphs => glyphs.Text == "SECOND SECTION WORDS");
            TestAssert.True(sharesPage ? second.X > first.X + 150d : Math.Abs(second.X - first.X) < .01d,
                "A compatible frame shares the page and an incompatible frame starts a new page.");
            TestAssert.Equal(1, pages[0].Images.Count);
            string header = "PUBLIC HEADER";
            TestAssert.Contains(header, DocxPageFootnoteNumberingTests.DecodeText(pages[0]));
            string lastPage = DocxPageFootnoteNumberingTests.DecodeText(pages[^1]);
            TestAssert.Equal(change == "title" ? 0 : 1, lastPage.Split(header, StringSplitOptions.None).Length - 1);
            if (sharesPage)
                TestAssert.True(Math.Abs(second.Y - first.Y) < .01d, "Both columns start at the shared top.");
        }
    }

    public static void DocxActiveSimplePicturePositionPreservesEarlierSectionPages()
    {
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var ordinary = Render("page", simple: false);
        var active = Render("column", simple: true);
        var physical = Render("column", simple: true, usePhysicalX: true);
        AssertOwners(ordinary, secondPage: 0, lastPage: 1);
        AssertOwners(active, secondPage: 0, lastPage: 1);
        AssertOwners(physical, secondPage: 0, lastPage: 1);
        AssertSamePages(ordinary, active);
        AssertSamePages(ordinary, physical);

        var disabled = Render("column", simple: false);
        var incomplete = Render("column", simple: true, complete: false, usePhysicalX: true);
        AssertOwners(disabled, secondPage: 1, lastPage: 2);
        AssertOwners(incomplete, secondPage: 1, lastPage: 2);
        AssertSamePages(disabled, incomplete);

        PdfPage[] Render(string relativeFrom, bool simple, bool complete = true, bool usePhysicalX = false) =>
            RenderNextColumnWithLaterPicture(mode, withPicture: true, editAnchor: anchor =>
            {
                XNamespace wp = anchor.Name.Namespace;
                anchor.SetAttributeValue("simplePos", simple ? "1" : "0");
                anchor.AddFirst(new XElement(wp + "simplePos", new XAttribute("x", usePhysicalX ? "220pt" : 220 * 12700),
                    complete ? new XAttribute("y", 240 * 12700) : null));
                anchor.Element(wp + "positionH")!.SetAttributeValue("relativeFrom", relativeFrom);
            });

        static void AssertOwners(PdfPage[] pages, int secondPage, int lastPage)
        {
            TestAssert.Equal(lastPage + 1, pages.Length);
            TestAssert.True(PhysicalSectionGlyphs(pages[secondPage]).Any(glyphs => glyphs.Text == "SECOND SECTION WORDS"),
                "The second section paints on its expected page.");
            TestAssert.True(PhysicalSectionGlyphs(pages[lastPage]).Any(glyphs => glyphs.Text == "LATER PICTURE PAGE"),
                "The final paragraph paints on the picture page.");
            TestAssert.True(NextColumnDestinations(pages[0]).SequenceEqual(new int?[] { secondPage, lastPage }),
                "The two bookmarks target the pages that paint their text.");
            TestAssert.Equal(1, pages[lastPage].Images.Count);
            TestAssert.Contains($"/{pages[lastPage].Images.Single().ResourceName} Do", pages[lastPage].Content);
        }

        static void AssertSamePages(PdfPage[] expected, PdfPage[] actual)
        {
            TestAssert.True(expected.Select(page => page.Content).SequenceEqual(actual.Select(page => page.Content)),
                "Equivalent positions produce the same page content.");
            for (int index = 0; index < expected.Length; index++)
                TestAssert.True(expected[index].Annotations.SequenceEqual(actual[index].Annotations),
                    $"Equivalent positions produce the same annotations on page {index + 1}.");
        }
    }

    public static void DocxSharedSectionPagesAdoptIncomingGridAndDefaultStories()
    {
        XNamespace w = NoteWord;
        const string shared = "SHARED SECTION BODY";
        const string headerText = "CONTINUOUS SECTION HEADER";
        const string footerText = "CONTINUOUS FOOTER ";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var source = ReadComposedSections("nextPage", "nextColumn", "picture", mode, editBody: body =>
            {
                var first = body.Elements(w + "p").First();
                var second = body.Elements(w + "p").Last();
                var final = body.Element(w + "sectPr")!;
                first.Descendants(w + "sectPr").Single().Add(SectionColumns(2));
                final.Add(SectionColumns(2));
                second.AddFirst(new XElement(w + "pPr", new XElement(final)));
                final.Element(w + "type")!.SetAttributeValue(w + "val", "continuous");
                final.Element(w + "cols")!.SetAttributeValue(w + "num", 1);
                final.Element(w + "pgMar")!.SetAttributeValue(w + "left", 1920);
                final.AddBeforeSelf(Paragraph(shared));
                for (int page = 2; page <= 3; page++)
                {
                    var continuation = Paragraph($"FINAL SECTION PAGE {page}");
                    continuation.AddFirst(new XElement(w + "pPr", new XElement(w + "pageBreakBefore")));
                    if (page == 3)
                    {
                        continuation.Element(w + "r")!.AddBeforeSelf(new XElement(w + "bookmarkStart",
                            new XAttribute(w + "id", 1), new XAttribute(w + "name", "FinalBody")));
                        continuation.Add(new XElement(w + "bookmarkEnd", new XAttribute(w + "id", 1)));
                    }
                    final.AddBeforeSelf(continuation);
                }
                first.Add(new XElement(w + "hyperlink", new XAttribute(w + "anchor", "FinalBody"),
                    new XElement(w + "r", new XElement(w + "t", "Follow"))));
            });
            var header = DocxTests.CreateDocxLayoutParagraph(headerText, 12d, 14d);
            var footer = DocxTests.CreateDocxLayoutParagraph(footerText, 12d, 14d);
            var run = footer.Runs.Single();
            footer = footer with { Runs = [run, run with { Text = "{PAGE}", FieldKind = DocxFieldKind.Page },
                run with { Text = " OF " }, run with { Text = "{NUMPAGES}", FieldKind = DocxFieldKind.NumPages }] };
            var settings = source.PageSettings with
            {
                HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(header) },
                FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = DocxTests.CreateParagraphBlocks(footer) }
            };
            var document = source with { PageSettings = settings, FinalSectionBreak = source.FinalSectionBreak! with { PageSettings = settings } };
            var pages = SectionCompositionRenderer(mode).RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(3, pages.Length);
            TestAssert.Equal(1, pages[0].Images.Count);
            var sharedPage = PhysicalSectionGlyphs(pages[0]);
            TestAssert.Equal(sharedPage.Single(g => g.Text == "SECOND SECTION WORDS").X, sharedPage.Single(g => g.Text == shared).X);
            TestAssert.DoesNotContain(headerText, DocxPageFootnoteNumberingTests.DecodeText(pages[0]));
            TestAssert.Equal(2, pages[0].Annotations.Single().Destination?.PageIndex);
            for (int index = 1; index < pages.Length; index++)
            {
                string text = DocxPageFootnoteNumberingTests.DecodeText(pages[index]);
                TestAssert.Contains(headerText, text);
                TestAssert.Contains($"{footerText}{index + 1} OF 3", text);
                var body = PhysicalSectionGlyphs(pages[index]).Single(g => g.Text == $"FINAL SECTION PAGE {index + 1}");
                TestAssert.True(Math.Abs(body.X - 96d) < .01d, "Later pages use the incoming section's authored left margin.");
            }
        }

        XElement Paragraph(string text) => new(w + "p", new XElement(w + "r", new XElement(w + "t", text)));
    }

    private static XElement SectionColumns(int count) => new(NoteWord + "cols",
        new XAttribute(NoteWord + "num", count), new XAttribute(NoteWord + "space", 720));

    private static void CheckComposedSectionStarts(string[] contents)
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (first, following) in new (string?, string?)[]
            { ("nextPage", "continuous"), ("continuous", "nextPage"), (null, "continuous"), ("continuous", null) })
        foreach (string content in contents)
        {
            var renderer = SectionCompositionRenderer(mode);
            var source = ReadComposedSections(first, following, content, mode);
            var control = ReadComposedSections(following, following, content, mode);
            var expected = renderer.RenderPagesAsync(control, null, default).ToBlockingEnumerable().ToArray();
            var actual = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(following == "continuous" ? 1 : 2, expected.Length);
            TestAssert.True(actual.Length == expected.Length,
                $"{content}/{mode}: the following section owns the boundary, including a source-matched first-section control.");
            for (int page = 0; page < actual.Length; page++)
            {
                var a = PhysicalSectionGlyphs(actual[page]); var b = PhysicalSectionGlyphs(expected[page]);
                TestAssert.Equal(b.Length, a.Length);
                for (int glyph = 0; glyph < a.Length; glyph++) TestAssert.Equal(b[glyph], a[glyph]);
                TestAssert.Equal(expected[page].Annotations.Count, actual[page].Annotations.Count);
                TestAssert.Equal(Regex.Matches(expected[page].Content, @"/Im\d+ Do").Count,
                    Regex.Matches(actual[page].Content, @"/Im\d+ Do").Count);
            }
            string text = string.Concat(actual.SelectMany(PhysicalSectionGlyphs).Select(x => x.Text));
            TestAssert.Contains("FIRST SECTION WORDS", text); TestAssert.Contains("SECOND SECTION WORDS", text);
            if (content == "table") TestAssert.Contains("TABLE CELL WORDS", text);
            if (content is "picture" or "mixed")
                TestAssert.Equal(1, actual.Sum(page => Regex.Matches(page.Content, @"/Im\d+ Do").Count));
            if (mode == OoxPdfDocxMarkupMode.Final)
                TestAssert.True(!text.Contains("A public comment.", StringComparison.Ordinal), "Final comments remain unpainted.");
        }
    }

    public static void DocxSectionStartOwnershipKeepsNoteAndFrameAdmissionFallbacks()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string content in new[] { "plain", "picture", "comment" })
        {
            var source = ReadComposedSections("continuous", "continuous", content, mode, notes: true);
            var pages = SectionCompositionRenderer(mode).RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(content == "plain" ? 2 : 1, pages.Length);
            TestAssert.Contains("PUBLIC NOTE", string.Concat(pages.SelectMany(PhysicalSectionGlyphs).Select(x => x.Text)));
            TestAssert.Equal(1, pages.SelectMany(page => page.Annotations).Count(link => link.Destination.HasValue));
        }
        foreach (string fallback in new[] { "margins", "columns", "header-distance", "mirror", "unknown-final" })
        {
            var source = ReadComposedSections("nextPage", "continuous", "picture", OoxPdfDocxMarkupMode.Final,
                fallback: fallback);
            if (fallback == "mirror") source = source with { Settings = source.Settings with { MirrorMargins = true } };
            if (fallback == "unknown-final") source = source with { FinalSectionBreak = null };
            var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            TestAssert.True(engine.Create(source, new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Count == 2,
                "The existing frame fallback remains explicit: " + fallback);
        }
        foreach (double scale in new[] { .5d, .75d, 1d })
        foreach (string following in new[] { "continuous", "nextPage" })
        {
            var source = ReadComposedSections(following == "continuous" ? "nextPage" : "continuous", following,
                "picture", OoxPdfDocxMarkupMode.AllMarkup);
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, wordCompatiblePrintScale: scale)
                .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default);
            TestAssert.Equal(following == "continuous" ? 1 : 2, layout.Pages.Count);
        }
    }

    private static DocxRenderer SectionCompositionRenderer(OoxPdfDocxMarkupMode mode) => new(new TestFaceFontResolver(), mode,
        mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
            : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);

    private static DocxDocument ReadComposedSections(string? first, string? following, string content,
        OoxPdfDocxMarkupMode mode, bool notes = false, string? fallback = null, Action<XElement>? editBody = null,
        XElement? settings = null, Action<OoxPdfDiagnostic>? diagnosticSink = null)
    {
        XNamespace w = NoteWord;
        XNamespace rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace pr = "http://schemas.openxmlformats.org/package/2006/relationships";
        XNamespace ct = "http://schemas.openxmlformats.org/package/2006/content-types";
        var types = new XElement(ct + "Types",
            new XElement(ct + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(ct + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")),
            new XElement(ct + "Override", new XAttribute("PartName", "/word/document.xml"),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")));
        var relationships = new XElement(pr + "Relationships");
        var parts = new Dictionary<string, byte[]>();
        void AddPart(string name, string kind, string id, byte[] data)
        {
            parts["word/" + name] = data;
            relationships.Add(new XElement(pr + "Relationship", new XAttribute("Id", id),
                new XAttribute("Type", rel.NamespaceName + "/" + kind), new XAttribute("Target", name)));
            if (kind != "image") types.Add(new XElement(ct + "Override", new XAttribute("PartName", "/word/" + name),
                new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml." + kind + "+xml")));
        }
        XElement Section(string? kind) => new(w + "sectPr",
            kind is null ? null : new XElement(w + "type", new XAttribute(w + "val", kind)),
            new XElement(w + "pgSz", new XAttribute(w + "w", "12240"), new XAttribute(w + "h", "15840")),
            new XElement(w + "pgMar", new XAttribute(w + "top", "1440"), new XAttribute(w + "bottom", "1440"),
                new XAttribute(w + "left", "1440"), new XAttribute(w + "right", "1440")));
        XElement Paragraph(string text) => new(w + "p", new XElement(w + "r", new XElement(w + "t", text)));
        var firstSection = Section(first); var finalSection = Section(following);
        var firstParagraph = Paragraph("FIRST SECTION WORDS");
        firstParagraph.AddFirst(new XElement(w + "pPr", firstSection));
        var body = new XElement(w + "body", firstParagraph, Paragraph("SECOND SECTION WORDS"), finalSection);
        if (content is "picture" or "mixed")
        {
            AddPart("media/picture.png", "image", "rPicture", TestFixtures.CreateTinyStoredRgbPng());
            types.Add(new XElement(ct + "Default", new XAttribute("Extension", "png"), new XAttribute("ContentType", "image/png")));
            firstParagraph.Add(XElement.Parse($$"""
                <w:r xmlns:w="{{w}}" xmlns:r="{{rel}}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><w:drawing><wp:inline><wp:extent cx="12700" cy="12700"/><wp:docPr id="1" name="Public picture"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="Public picture"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rPicture"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="12700" cy="12700"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
                """));
        }
        if (content is "comment" or "mixed")
        {
            firstParagraph.Element(w + "r")!.AddBeforeSelf(new XElement(w + "commentRangeStart", new XAttribute(w + "id", "0")));
            firstParagraph.Add(new XElement(w + "commentRangeEnd", new XAttribute(w + "id", "0")),
                new XElement(w + "r", new XElement(w + "commentReference", new XAttribute(w + "id", "0"))));
            AddPart("comments.xml", "comments", "rComment", Encoding.UTF8.GetBytes(new XElement(w + "comments",
                new XElement(w + "comment", new XAttribute(w + "id", "0"), new XAttribute(w + "author", "Public Reviewer"),
                    Paragraph("A public comment."))).ToString()));
        }
        if (content == "table")
        {
            firstSection.Remove();
            firstParagraph.AddAfterSelf(new XElement(w + "tbl", new XElement(w + "tr", new XElement(w + "tc", Paragraph("TABLE CELL WORDS")))),
                new XElement(w + "p", new XElement(w + "pPr", firstSection)));
        }
        if (notes)
        {
            firstParagraph.Add(new XElement(w + "r", new XElement(w + "footnoteReference", new XAttribute(w + "id", "1"))));
            AddPart("footnotes.xml", "footnotes", "rNote", Encoding.UTF8.GetBytes(new XElement(w + "footnotes",
                new XElement(w + "footnote", new XAttribute(w + "id", "1"), Paragraph("PUBLIC NOTE"))).ToString()));
        }
        if (settings is not null)
            AddPart("settings.xml", "settings", "rSettings", Encoding.UTF8.GetBytes(settings.ToString()));
        if (fallback == "margins") finalSection.Element(w + "pgMar")!.SetAttributeValue(w + "left", "1800");
        if (fallback == "columns") finalSection.Add(new XElement(w + "cols", new XAttribute(w + "num", "2")));
        if (fallback is "header" or "header-distance")
        {
            firstSection.AddFirst(new XElement(w + "headerReference", new XAttribute(w + "type", "default"), new XAttribute(rel + "id", "rHeader")));
            AddPart("header.xml", "header", "rHeader", Encoding.UTF8.GetBytes(new XElement(w + "hdr", Paragraph("PUBLIC HEADER")).ToString()));
            if (fallback == "header-distance")
                finalSection.Element(w + "pgMar")!.SetAttributeValue(w + "header", "1080");
        }
        editBody?.Invoke(body);
        parts["[Content_Types].xml"] = Encoding.UTF8.GetBytes(types.ToString());
        parts["_rels/.rels"] = Encoding.UTF8.GetBytes(new XElement(pr + "Relationships", new XElement(pr + "Relationship",
            new XAttribute("Id", "rDocument"), new XAttribute("Type", rel.NamespaceName + "/officeDocument"), new XAttribute("Target", "word/document.xml"))).ToString());
        parts["word/_rels/document.xml.rels"] = Encoding.UTF8.GetBytes(relationships.ToString());
        parts["word/document.xml"] = Encoding.UTF8.GetBytes(new XElement(w + "document", body).ToString());
        string input = TestFixtures.WriteTempPackage(".docx", parts);
        try
        {
            using var stream = File.OpenRead(input);
            using var package = OoxPackage.Open(stream, default);
            return new DocxReader().Read(package, diagnosticSink, default, mode);
        }
        finally { File.Delete(input); }
    }
}
