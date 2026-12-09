using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxHeaderFooterTests
{
    public static void DocxFixedStaticForegroundDrawingsPaintBeforeBodyProse()
    {
        const string header = "HEADER TEXT", footer = "FOOTER TEXT", body = "VISIBLE BODY";
        const string headerBox = "HEADER ART", footerBox = "FOOTER ART", bodyBox = "BODY ART";
        var opaqueHeader = Box(headerBox, horizontalOffset: 10, verticalOffset: 10) with
        {
            HasFixedTextBoxFlowClip = true,
            TextBoxBackingFill = (new(238, 238, 238), 1d)
        };
        var settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 12d,
            FooterDistancePoints = 12d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = [Paragraph(header)] },
            FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = [Paragraph(footer)] },
            HeaderFloatingDrawingsByType = new Dictionary<string, IReadOnlyList<DocxFloatingDrawing>> { ["default"] = [opaqueHeader] },
            FooterFloatingDrawingsByType = new Dictionary<string, IReadOnlyList<DocxFloatingDrawing>>
            {
                ["default"] = [Box(footerBox, horizontalOffset: 200, verticalOffset: 245) with { HasFixedTextBoxFlowClip = true }]
            }
        };
        var document = new DocxDocument(360d, 360d, 30d, 30d, 40d, 30d, settings, [], [], [], [Paragraph(body)])
        {
            FloatingDrawings = [Box(bodyBox, horizontalOffset: 200, verticalOffset: 40)]
        };

        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            var page = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            var frames = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).ToArray();
            var fill = DocxParagraphShadingTests.ReadRectangles(page.Content).Single(rect => rect.Color == "EEEEEE");
            var ink = PortableRenderingTests.ReadPaintedSourceLabel(page, body)[0].Ink;
            TestAssert.True(ink.X > fill.X && ink.X + ink.Width < fill.X + fill.Width &&
                ink.Y > fill.Y && ink.Y + ink.Height < fill.Y + fill.Height, "The body ink lies inside the opaque header backing.");
            int bodyPaint = PaintOffset(body);
            TestAssert.True(PaintOffset(header) < fill.Position && fill.Position < PaintOffset(headerBox) &&
                PaintOffset(headerBox) < bodyPaint && PaintOffset(footer) < PaintOffset(footerBox) &&
                PaintOffset(footerBox) < bodyPaint && bodyPaint < PaintOffset(bodyBox),
                "Fixed page-relative boxes paint with their stories before body content.");

            var mixed = document with
            {
                PageSettings = settings with
                {
                    FooterFloatingDrawingsByType = new Dictionary<string, IReadOnlyList<DocxFloatingDrawing>>
                    {
                        ["default"] = [Box(footerBox, horizontalOffset: 200, verticalOffset: 245) with { UsesTextBoxShapeAutoFit = true }]
                    }
                }
            };
            page = renderer.RenderPagesAsync(mixed, null, default).ToBlockingEnumerable().Single();
            frames = DocxNoteClippingTests.ReadPhysicalPaintFrames(page).ToArray();
            TestAssert.True(PaintOffset(bodyBox) < PaintOffset(headerBox) && PaintOffset(headerBox) < PaintOffset(footerBox),
                "Mixed foreground boxes retain their paint order as a group.");

            int PaintOffset(string label) => frames.Single(frame =>
                DocxCommentsTests.ReadEmbeddedGlyphTextShows(new PdfPage(page.Width, page.Height, frame.Block, page.Fonts))
                    .Any(show => show.Text.Trim() == label)).ContentOffset;
        }

        static DocxParagraphElement Paragraph(string label) => new(DocxTests.CreateDocxLayoutParagraph(label, 10d, 12d));

        static DocxFloatingDrawing Box(string label, int horizontalOffset, int verticalOffset) =>
            DocxTests.CreateFloatingTextBoxDrawing([Paragraph(label)]) with
            {
                HorizontalOffsetValue = (horizontalOffset * 12700).ToString(CultureInfo.InvariantCulture),
                VerticalOffsetValue = (verticalOffset * 12700).ToString(CultureInfo.InvariantCulture),
                ExtentCxValue = "1778000",
                ExtentCyValue = "1270000"
            };
    }

    public static void DocxLayoutStageOwnsSelectedStaticHeaderFooterLines()
    {
        DocxParagraph header = new(
            [
                new DocxTextRun("H", 10d, "FF0000", false, false, false, null, "Narrow"),
                new DocxTextRun("{PAGE}", 14d, "0000FF", false, false, false, null, "Narrow") { FieldKind = DocxFieldKind.Page }
            ],
            [],
            null,
            DocxTextAlignment.Center,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph footer = new(
            [new DocxTextRun("F", 10d, null, false, false, false, null, "Narrow")],
            [],
            null,
            DocxTextAlignment.Right,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 12d,
            FooterDistancePoints = 12d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(header)
            },
            FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(footer)
            }
        };
        DocxDocument document = new(
            200d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(body)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);

        DocxTextLineLayout[] staticLines = layout.Pages[0].StaticTextLines.ToArray();
        TestAssert.Equal(2, staticLines.Length);
        TestAssert.Equal("H1", staticLines[0].Text);
        TestAssert.Equal(95d, staticLines[0].X);
        TestAssert.Equal(174.84d, staticLines[0].BaselineY);
        TestAssert.Equal(2, staticLines[0].Segments.Count);
        TestAssert.Equal(10d, staticLines[0].Segments[0].FontSize ?? 0d);
        TestAssert.Equal(14d, staticLines[0].Segments[1].FontSize ?? 0d);
        TestAssert.Equal("1", staticLines[0].Segments[1].Text);
        TestAssert.Equal("0000FF", staticLines[0].Segments[1].StyleRun.ColorHex ?? string.Empty);
        TestAssert.Equal("F", staticLines[1].Text);
        TestAssert.Equal(185d, staticLines[1].X);
        TestAssert.Equal(12.6d, Math.Round(staticLines[1].BaselineY, 4));
        TestAssert.Equal(1, layout.Pages[0].Items.OfType<DocxTextLineLayout>().Count());

        DocxLayoutSnapshot snapshot = DocxLayoutSnapshot.FromLayout(layout);
        TestAssert.Equal(2, snapshot.Pages[0].StaticTextLineCount);
        TestAssert.Equal(2, snapshot.Pages[0].StaticItems.Count);
        TestAssert.Equal("StaticHeaderTextLine", snapshot.Pages[0].StaticItems[0].Kind);
        TestAssert.Equal("StaticFooterTextLine", snapshot.Pages[0].StaticItems[1].Kind);
        TestAssert.Equal(2, snapshot.Pages[0].StaticStories.Count);
        DocxStaticStoryLayoutSnapshot headerStory = snapshot.Pages[0].StaticStories.Single(story => story.Kind == "Header");
        DocxStaticStoryLayoutSnapshot footerStory = snapshot.Pages[0].StaticStories.Single(story => story.Kind == "Footer");
        TestAssert.True(headerStory.VariantType == "default" && headerStory.TextLineCount == 1 && headerStory.ParagraphCount == 1 && headerStory.TextLength == 2 && headerStory.Items.Single().Kind == "StaticHeaderTextLine", "Static header story snapshots should group private-safe selected header line geometry.");
        TestAssert.True(footerStory.VariantType == "default" && footerStory.TextLineCount == 1 && footerStory.ParagraphCount == 1 && footerStory.TextLength == 1 && footerStory.Items.Single().Kind == "StaticFooterTextLine", "Static footer story snapshots should group private-safe selected footer line geometry.");
        TestAssert.Equal(1, snapshot.Pages[0].TextLineCount);
    }

    public static void DocxStaticHeaderMixedSizePitchTransitionsScaleWithPrintScale()
    {
        // RV06 pagination probe (edge-mixedstory-wc, Word 16.0): under a
        // word-compatible print scale, header 12->15 exceeds by 0.75 and 15->12
        // undershoots by 0.69. Pre-fix the scaled layout matches preserve.
        DocxParagraph SizedLine(string text, double fontSize)
        {
            return DocxTests.CreateDocxLayoutParagraph(text, fontSize, 12d) with
            {
                LineSpacingPoints = null
            };
        }

        double[] Pitches(OoxPdfDocxMarkupGeometryMode mode, double scale)
        {
            DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
            DocxPageSettings settings = DocxPageSettings.Empty with
            {
                HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
                {
                    ["default"] = DocxTests.CreateParagraphBlocks(SizedLine("Alpha", 12d), SizedLine("Beta", 15d), SizedLine("Gamma", 12d))
                }
            };
            DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
            DocxTextLineLayout[] lines = new DocxLayoutEngine(mode, scale)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().StaticTextLines.ToArray();
            TestAssert.Equal(3, lines.Length);
            return [lines[0].BaselineY - lines[1].BaselineY, lines[1].BaselineY - lines[2].BaselineY];
        }

        // Static line heights scale through the spacing scale even in unit tests,
        // so the assertion is whole-pitch scaling (transition included).
        double[] preserve = Pitches(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, 1d);
        double[] scaled = Pitches(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, 0.75d);
        TestAssert.True(
            Math.Abs(scaled[0] - preserve[0] * 0.75d) < 0.001d,
            $"Header 12->15 pitch should scale uniformly. preserve={preserve[0]} scaled={scaled[0]}.");
        TestAssert.True(
            Math.Abs(scaled[1] - preserve[1] * 0.75d) < 0.001d,
            $"Header 15->12 pitch should scale uniformly. preserve={preserve[1]} scaled={scaled[1]}.");
    }

    public static void DocxLayoutStageAddsStaticHeaderAfterEndnoteContinuationPages()
    {
        DocxParagraph header = new(
            [
                new DocxTextRun("H", 10d, "000000", false, false, false, null, "Narrow"),
                new DocxTextRun("{PAGE}", 10d, "000000", false, false, false, null, "Narrow") { FieldKind = DocxFieldKind.Page }
            ],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body endnote marker", 10d, 12d) with
        {
            InlineReferences =
            [
                new DocxInlineReference(
                    DocxRelatedStoryKind.Endnote,
                    "5",
                    CustomMarkFollowsValue: null,
                    DisplayText: "1",
                    SourceRunIndex: 0,
                    RunChildIndex: 1,
                    TextOffsetInRun: 4)
            ]
        };
        DocxParagraph endnoteParagraph = DocxTests.CreateDocxLayoutParagraph("Endnote continuation line", 10d, 12d);
        var endnoteStory = new DocxRelatedStory(
            DocxRelatedStoryKind.Endnote,
            "/word/endnotes.xml",
            "5",
            Enumerable.Range(0, 8).Select(_ => new DocxParagraphElement(endnoteParagraph)).Cast<DocxBodyElement>().ToArray(), null);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = [new DocxParagraphElement(header)]
            }
        };
        DocxDocument document = new(
            200d,
            100d,
            10d,
            10d,
            10d,
            10d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(body)])
        {
            RelatedStories = [endnoteStory]
        };

        DocxLayoutSnapshot snapshot = new DocxRenderer(null, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).InspectLayout(document);

        TestAssert.True(snapshot.Pages.Count >= 2, "The oversized endnote story should create a continuation page.");
        DocxLayoutPageSnapshot[] endnotePages = snapshot.Pages
            .Where(page => page.PlacedEndnoteStoryCount == 1)
            .ToArray();
        TestAssert.True(endnotePages.Length >= 1, "At least one page should own an endnote story slice.");
        foreach (DocxLayoutPageSnapshot endnotePage in endnotePages)
        {
            TestAssert.Equal(1, endnotePage.StaticTextLineCount);
            DocxLayoutItemSnapshot headerItem = endnotePage.StaticItems.Single(item => item.Kind == "StaticHeaderTextLine");
            TestAssert.Equal(2, headerItem.TextLength);
        }
    }

    public static void DocxLayoutStageSelectsStaticHeaderBodyElements()
    {
        DocxParagraph header = DocxTests.CreateDocxLayoutParagraph("HB", 10d, 10d);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = [new DocxParagraphElement(header)]
            }
        };
        DocxDocument document = new(
            200d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(body)]);

        DocxLayoutSnapshot snapshot = DocxLayoutSnapshot.FromLayout(new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None));

        DocxStaticStoryLayoutSnapshot headerStory = snapshot.Pages[0].StaticStories.Single();
        TestAssert.True(headerStory.Kind == "Header" && headerStory.VariantType == "default" && headerStory.TextLineCount == 1 && headerStory.ParagraphCount == 1 && headerStory.TextLength == 2, "Static header layout should select body elements directly instead of requiring the legacy paragraph map.");
        TestAssert.Equal("StaticHeaderTextLine", snapshot.Pages[0].StaticItems.Single().Kind);
    }

    public static void DocxLayoutStageResolvesStaticHeaderFloatingTextBoxNumPagesFieldFromPageCount()
    {
        DocxParagraph textBoxParagraph = DocxTests.CreateDocxLayoutParagraph("Total {NUMPAGES}", 10d, 10d);
        DocxFloatingDrawing headerDrawing = DocxTests.CreateFloatingTextBoxDrawing([new DocxParagraphElement(textBoxParagraph)]);
        DocxParagraph firstBody = DocxTests.CreateDocxLayoutParagraph("First", 10d, 10d);
        DocxParagraph secondBody = DocxTests.CreateDocxLayoutParagraph("Second", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderFloatingDrawingsByType = new Dictionary<string, IReadOnlyList<DocxFloatingDrawing>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = [headerDrawing]
            }
        };
        DocxDocument document = new(
            200d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(firstBody), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxParagraphElement(secondBody)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);

        TestAssert.Equal(2, layout.Pages.Count);
        DocxFloatingDrawingLayout[] staticDrawings = layout.StaticFloatingDrawings.OrderBy(drawing => drawing.AnchorPageIndex).ToArray();
        TestAssert.Equal(2, staticDrawings.Length);
        TestAssert.Equal("Total 2", staticDrawings[0].TextBoxLayout!.TextLines.Single().Text);
        TestAssert.Equal("Total 2", staticDrawings[1].TextBoxLayout!.TextLines.Single().Text);
    }

    public static void DocxRendererTreatsStaticHeaderBodyElementsAsRenderableContent()
    {
        DocxParagraph headerCellParagraph = DocxTests.CreateDocxLayoutParagraph("HT", 10d, 10d);
        DocxTableCell headerCell = new([headerCellParagraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        DocxTable headerTable = new(null, [40d], [new DocxTableRow([headerCell], 18d)]);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = [new DocxTableElement(headerTable)]
            }
        };
        DocxDocument document = new(
            200d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            []);

        PdfPage page = new DocxRenderer(null, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();

        TestAssert.True(DocxTests.CountPdfTextShows(page.Content) >= 1, "Static header body elements should pass the renderer's empty-document guard instead of producing a blank page.");
    }

    public static void DocxRendererTreatsStaticHeaderFloatingImagesAsRenderableContent()
    {
        const string uri = "https://example.invalid/header-picture";
        var headerImage = new DocxInlineImage(72d, 36d, "image/png", TestFixtures.CreateRgbPng(1, 1, [32, 64, 96]), "/word/media/header.png")
        {
            ClickTarget = uri
        };
        var headerDrawing = new DocxFloatingDrawing(
            DistanceTopValue: "0",
            DistanceBottomValue: "0",
            DistanceLeftValue: "0",
            DistanceRightValue: "0",
            SimplePositionValue: "0",
            RelativeHeightValue: "0",
            BehindDocumentValue: "0",
            LockedValue: null,
            LayoutInCellValue: null,
            AllowOverlapValue: null,
            ExtentCxValue: "914400",
            ExtentCyValue: "457200",
            HorizontalRelativeFromValue: "page",
            HorizontalAlignValue: null,
            HorizontalOffsetValue: "914400",
            VerticalRelativeFromValue: "page",
            VerticalAlignValue: null,
            VerticalOffsetValue: "457200",
            WrapKind: DocxFloatingWrapKind.None,
            WrapTextValue: null,
            ImageRelationshipId: "rIdHeaderImage1",
            Image: headerImage, SourceParagraphIndex: null, SourceBlockIndex: null);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderFloatingDrawingsByType = new Dictionary<string, IReadOnlyList<DocxFloatingDrawing>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = [headerDrawing]
            }
        };
        DocxDocument document = new(
            200d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            []);

        PdfPage page = new DocxRenderer(null, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).RenderPagesAsync(document, null, CancellationToken.None).ToBlockingEnumerable().Single();

        TestAssert.Equal(1, page.Images.Count);
        TestAssert.Contains("/Im1 Do", page.Content);
        var link = page.Annotations.Single();
        TestAssert.Equal(uri, link.Uri);
        TestAssert.Equal((72d, 128d, 72d, 36d), (link.X, link.Y, link.Width, link.Height));
    }

    public static void DocxLayoutStageSummarizesSelectedStaticHeaderFooterVariants()
    {
        DocxParagraph defaultHeader = DocxTests.CreateDocxLayoutParagraph("DH", 10d, 10d);
        DocxParagraph firstHeader = DocxTests.CreateDocxLayoutParagraph("FH", 10d, 10d);
        DocxParagraph evenFooter = DocxTests.CreateDocxLayoutParagraph("EF", 10d, 10d);
        DocxParagraph firstBody = DocxTests.CreateDocxLayoutParagraph("First", 10d, 10d);
        DocxParagraph secondBody = DocxTests.CreateDocxLayoutParagraph("Second", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            TitlePage = true,
            EvenAndOddHeaders = true,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(defaultHeader),
                ["first"] = DocxTests.CreateParagraphBlocks(firstHeader)
            },
            FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["even"] = DocxTests.CreateParagraphBlocks(evenFooter)
            }
        };
        DocxDocument document = new(
            200d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(firstBody), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxParagraphElement(secondBody)]);

        DocxLayoutSnapshot snapshot = DocxLayoutSnapshot.FromLayout(new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None));

        TestAssert.Equal(2, snapshot.Pages.Count);
        TestAssert.Equal("first", snapshot.Pages[0].StaticStories.Single().VariantType ?? string.Empty);
        TestAssert.True(!snapshot.Pages[1].StaticStories.Any(story => story.Kind == "Header"), "Even pages without an even header story must not fall back to the default header (w53 even-pages Office probe: Word renders those pages headerless).");
        TestAssert.Equal("even", snapshot.Pages[1].StaticStories.Single(story => story.Kind == "Footer").VariantType ?? string.Empty);
        TestAssert.True(snapshot.Pages[1].StaticItems.All(item => item.StoryVariantType is "default" or "even"), "Static item snapshots should retain the selected header/footer variant type.");
    }

    public static void DocxLayoutStageOwnsStaticHeaderInlineImages()
    {
        DocxInlineImage headerImage = new(36d, 18d, "image/png", [1, 2, 3], "/word/media/header.png");
        DocxParagraph header = new(
            [],
            [headerImage],
            null,
            DocxTextAlignment.Center,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(header)
            }
        };
        DocxDocument document = new(
            200d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(body)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);

        DocxInlineImageLayout staticImage = layout.Pages[0].StaticInlineImages.Single();
        TestAssert.True(staticImage.Image == headerImage && staticImage.Width == 36d && staticImage.Height == 18d, "Static header inline images should be first-class page layout items with image geometry.");
        TestAssert.True(staticImage.SourceParagraphIndex == 0 && staticImage.Story?.Kind == DocxStoryKind.Header && staticImage.Story?.VariantType == "default", "Static header inline image layout should retain selected-story provenance.");

        DocxLayoutSnapshot snapshot = DocxLayoutSnapshot.FromLayout(layout);
        TestAssert.Equal(1, snapshot.Pages[0].StaticInlineImageCount);
        DocxLayoutItemSnapshot staticItem = snapshot.Pages[0].StaticItems.Single();
        TestAssert.True(staticItem.Kind == "StaticHeaderInlineImage" && staticItem.StoryVariantType == "default" && staticItem.SourceParagraphIndex == 0, "Static image snapshots should expose private-safe header story ownership.");
        DocxStaticStoryLayoutSnapshot headerStory = snapshot.Pages[0].StaticStories.Single();
        TestAssert.True(headerStory.Kind == "Header" && headerStory.TextLineCount == 0 && headerStory.InlineImageCount == 1 && headerStory.ParagraphCount == 1, "Static story snapshots should summarize inline image ownership separately from text line counts.");
    }

    public static void DocxLayoutStageWrapsStaticHeaderLines()
    {
        DocxParagraph header = new(
            [new DocxTextRun("Alpha Beta", 10d, null, false, false, false, null, "Narrow")],
            [],
            null,
            DocxTextAlignment.Center,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 12d,
            FooterDistancePoints = 12d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(header)
            }
        };
        DocxDocument document = new(
            100d,
            200d,
            10d,
            50d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(body)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);

        DocxTextLineLayout[] staticLines = layout.Pages[0].StaticTextLines.ToArray();
        TestAssert.Equal(2, staticLines.Length);
        TestAssert.Equal("Alpha ", staticLines[0].Text);
        // RV06 wrapalign probe: Office centers drawable text even on wrapped
        // non-last lines (break space excluded from the centering width).
        TestAssert.Equal(17.5d, staticLines[0].X);
        TestAssert.Equal(178.6d, staticLines[0].BaselineY);
        TestAssert.Equal(0, staticLines[0].SourceParagraphIndex ?? -1);
        TestAssert.Equal(0, staticLines[0].SourceLineIndex ?? -1);
        TestAssert.True(staticLines[0].IsFirstParagraphLine == true, "The first wrapped static line should carry first-line ownership.");
        TestAssert.Equal("Beta", staticLines[1].Text);
        TestAssert.Equal(20d, staticLines[1].X);
        TestAssert.Equal(168.6d, staticLines[1].BaselineY);
        TestAssert.Equal(0, staticLines[1].SourceParagraphIndex ?? -1);
        TestAssert.Equal(1, staticLines[1].SourceLineIndex ?? -1);
        TestAssert.True(staticLines[1].IsFirstParagraphLine == false, "Continuation static lines should not look like first paragraph lines.");

        DocxLayoutSnapshot snapshot = DocxLayoutSnapshot.FromLayout(layout);
        TestAssert.Equal(2, snapshot.Pages[0].StaticTextLineCount);
        TestAssert.Equal(2, snapshot.Pages[0].StaticItems.Count);
        TestAssert.Equal("StaticHeaderTextLine", snapshot.Pages[0].StaticItems[0].Kind);
        TestAssert.Equal(0, snapshot.Pages[0].StaticItems[0].SourceParagraphIndex ?? -1);
        TestAssert.Equal(0, snapshot.Pages[0].StaticItems[0].SourceLineIndex ?? -1);
        TestAssert.True(snapshot.Pages[0].StaticItems[0].IsFirstParagraphLine == true, "The static snapshot should preserve first-line ownership.");
        TestAssert.Equal(1, snapshot.Pages[0].StaticItems[1].SourceLineIndex ?? -1);
        TestAssert.True(snapshot.Pages[0].StaticItems[1].IsFirstParagraphLine == false, "The static snapshot should preserve continuation-line ownership.");
        DocxStaticStoryLayoutSnapshot headerStory = snapshot.Pages[0].StaticStories.Single();
        TestAssert.True(headerStory.Kind == "Header" && headerStory.TextLineCount == 2 && headerStory.ParagraphCount == 1 && headerStory.SourceLineCount == 2 && headerStory.FirstParagraphLineCount == 1 && headerStory.Items.Count == 2, "Static story snapshots should summarize wrapped selected header line ownership without exposing text.");
        TestAssert.Equal(0, headerStory.FirstSourceLineIndex ?? -1);
        TestAssert.Equal(1, headerStory.LastSourceLineIndex ?? -1);
    }

    public static void DocxLayoutStageAppliesStaticHeaderParagraphSpacing()
    {
        DocxParagraph first = new(
            [new DocxTextRun("A", 10d, null, false, false, false, null, "Narrow")],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            6d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph second = new(
            [new DocxTextRun("B", 10d, null, false, false, false, null, "Narrow")],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            4d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 12d,
            FooterDistancePoints = 12d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(first, second)
            }
        };
        DocxDocument document = new(
            100d,
            200d,
            10d,
            10d,
            20d,
            20d,
            settings,
            [],
            [],
            [],
            [new DocxParagraphElement(body)]);

        DocxTextLineLayout[] staticLines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .StaticTextLines
            .ToArray();

        TestAssert.Equal(2, staticLines.Length);
        TestAssert.Equal("A", staticLines[0].Text);
        TestAssert.Equal(178.6d, staticLines[0].BaselineY);
        TestAssert.Equal("B", staticLines[1].Text);
        TestAssert.Equal(162.6d, staticLines[1].BaselineY);
    }

    public static void DocxSyntheticHeaderAndFooterRenderOnPage()
    {
        var lines = ReadStaticStoryLines("text");
        TestAssert.Equal(3, lines.Length);
        TestAssert.Equal("Header text", lines[0].Text);
        TestAssert.Equal("Body text", lines[1].Text);
        TestAssert.Equal("Footer text", lines[2].Text);
        TestAssert.True(lines.All(line => line.X == 72d && line.Y > 0d && line.Y < 792d),
            "The three stories should start at the default left margin inside the authored page.");
    }

    public static void DocxSyntheticHeaderReferenceTypesSelectDefaultWhenNoFirstOrEvenSetting()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
                  <Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
                  <Override PartName="/word/header3.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/_rels/document.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdHeaderEven" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
                  <Relationship Id="rIdHeaderDefault" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
                  <Relationship Id="rIdHeaderFirst" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header3.xml"/>
                </Relationships>
                """,
            ["word/header1.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Even header</w:t></w:r></w:p></w:hdr>
                """,
            ["word/header2.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Default header</w:t></w:r></w:p></w:hdr>
                """,
            ["word/header3.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>First header</w:t></w:r></w:p></w:hdr>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    <w:p><w:r><w:t>Body text</w:t></w:r></w:p>
                    <w:sectPr>
                      <w:headerReference w:type="even" r:id="rIdHeaderEven"/>
                      <w:headerReference w:type="default" r:id="rIdHeaderDefault"/>
                      <w:headerReference w:type="first" r:id="rIdHeaderFirst"/>
                      <w:pgSz w:w="12240" w:h="15840"/>
                    </w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
            TestAssert.Equal(3, document.HeaderBodyElementsByType.Count);
            TestAssert.Equal(1, document.HeaderParagraphs.Count);
        }

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Equal(4, DocxTests.CountPdfTextShows(pdf));
    }

    public static void DocxReaderPreservesHeaderFloatingDrawingsByVariant()
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """),
            ["word/_rels/document.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
                  <Relationship Id="rIdEarlierHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>
                  <Relationship Id="rIdMissingHeader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="missing-header.xml"/>
                </Relationships>
                """),
            ["word/_rels/header1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdHeaderImage1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/header.png"/>
                </Relationships>
                """),
            ["word/header1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                       xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:p>
                    <w:r><w:t>Selected header</w:t></w:r>
                    <w:r>
                      <w:drawing>
                        <wp:anchor distT="0" distB="0" distL="0" distR="0" behindDoc="1">
                          <wp:extent cx="914400" cy="457200"/>
                          <wp:positionH relativeFrom="page"><wp:posOffset>914400</wp:posOffset></wp:positionH>
                          <wp:positionV relativeFrom="page"><wp:posOffset>457200</wp:posOffset></wp:positionV>
                          <wp:wrapNone/>
                          <a:graphic>
                            <a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                              <pic:pic><pic:blipFill><a:blip r:embed="rIdHeaderImage1"/></pic:blipFill></pic:pic>
                            </a:graphicData>
                          </a:graphic>
                        </wp:anchor>
                      </w:drawing>
                    </w:r>
                  </w:p>
                </w:hdr>
                """),
            ["word/header2.xml"] = TestFixtures.Utf8("""
                <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:p><w:r><w:t>Earlier header</w:t></w:r></w:p>
                </w:hdr>
                """),
            ["word/document.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    <w:p><w:r><w:t>Body text</w:t></w:r></w:p>
                    <w:sectPr>
                      <w:headerReference w:type="default" r:id="rIdEarlierHeader"/>
                      <w:headerReference w:type="default" r:id="rIdHeader1"/>
                      <w:headerReference w:type="default" r:id="rIdMissingHeader"/>
                      <w:pgSz w:w="12240" w:h="15840"/>
                    </w:sectPr>
                  </w:body>
                </w:document>
                """),
            ["word/media/header.png"] = TestFixtures.CreateRgbPng(1, 1, [32, 64, 96])
        });

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);

        var headerBlocks = document.HeaderBodyElementsByType["default"];
        TestAssert.True(ReferenceEquals(headerBlocks, document.PageSettings.HeaderBodyElementsByType["default"]),
            "The document and section references share the parsed header blocks.");
        var header = DocxBlockTraversal.EnumerateDirectParagraphs(headerBlocks).Single();
        TestAssert.Equal("Selected header", string.Concat(header.Runs.Select(run => run.Text)));
        DocxFloatingDrawing drawing = document.HeaderFloatingDrawingsByType["default"].Single();
        TestAssert.Equal(1, document.PageSettings.HeaderFloatingDrawingsByType["default"].Count);
        TestAssert.Equal("rIdHeaderImage1", drawing.ImageRelationshipId ?? string.Empty);
        TestAssert.Equal("/word/media/header.png", drawing.Image?.PartName ?? string.Empty);
        TestAssert.Equal(0, drawing.SourceParagraphIndex ?? -1);
        TestAssert.True(drawing.SourceBlockIndex is null, "Header floating drawings should not pretend to belong to a body block.");

        DocxStructureStorySnapshot story = DocxStructureSnapshot.FromDocument(document).Stories.Single(story => story.Kind == "Header" && story.VariantType == "default");
        TestAssert.True(story.FloatingDrawingCount == 1 && story.ParagraphCount == 1, "Static header story snapshots should expose anchored drawing ownership without rendering it yet.");

        DocxLayoutSnapshot layout = new DocxRenderer(null, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).InspectLayout(document);
        DocxFloatingDrawingLayoutSnapshot layoutDrawing = layout.StaticFloatingDrawings.Single();
        TestAssert.True(layout.FloatingDrawings.Count == 0 && layoutDrawing.StoryKind == "Header" && layoutDrawing.StoryVariantType == "default", "Selected header drawings should be laid out in the static drawing stream, not mixed with body floating drawings.");
        TestAssert.Equal(0, layoutDrawing.AnchorPageIndex ?? -1);
        TestAssert.Equal(72d, layoutDrawing.PlacedX ?? 0d);
        TestAssert.Equal(756d, layoutDrawing.PlacedTop ?? 0d);
        TestAssert.Equal("Offset", layoutDrawing.HorizontalPlacementSource ?? string.Empty);
        TestAssert.Equal("Offset", layoutDrawing.VerticalPlacementSource ?? string.Empty);
        TestAssert.Equal(72d, layoutDrawing.ExtentWidthPoints ?? 0d);
        TestAssert.Equal(36d, layoutDrawing.ExtentHeightPoints ?? 0d);

        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        OoxPdfConverter.Convert(input, output);
        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/Subtype /Image", pdf);
        TestAssert.Contains("/Im1 Do", pdf);
    }

    public static void DocxSyntheticHeaderFooterDistancesUsePageMarginTokens()
    {
        var lines = ReadStaticStoryLines("distance",
            """<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="1440" w:footer="1080"/>""");
        TestAssert.Equal(3, lines.Length);
        TestAssert.Equal("Header distance", lines[0].Text);
        TestAssert.Equal("Body text", lines[1].Text);
        TestAssert.Equal("Footer distance", lines[2].Text);
        TestAssert.True(lines.All(line => line.X == 36d), "All three stories should start at the authored left margin.");
        TestAssert.True(lines[0].Y is > 704d and < 720d,
            "The header baseline should be inset from the authored header distance.");
        TestAssert.True(lines[2].Y is > 63d and < 70d,
            "The footer baseline should include the trailing line remainder and paragraph spacing.");
    }

    public static void DocxSignedTopMarginKeepsTheAuthoredBodyInset()
    {
        var displaced = ReadStaticStoryLines("margin",
            """<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="1440" w:footer="360"/>""");
        var fixedTop = ReadStaticStoryLines("margin",
            """<w:pgMar w:top="-720" w:right="720" w:bottom="720" w:left="720" w:header="1440" w:footer="360"/>""");
        var fitting = ReadStaticStoryLines("margin",
            """<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="180" w:footer="360"/>""");
        var actualBody = fixedTop.Single(line => line.Text == "Body text");
        TestAssert.Equal(fitting.Single(line => line.Text == "Body text"), actualBody);
        TestAssert.True(actualBody.Y > displaced.Single(line => line.Text == "Body text").Y,
            "An authored fixed inset leaves the body at the paper-relative margin.");
        TestAssert.True(fixedTop.Where(line => line.Text != "Body text").SequenceEqual(
            displaced.Where(line => line.Text != "Body text")), "Both static stories keep their own origins.");
    }

    public static void DocxStaticHeaderAndFooterReportTextOutsideThePaper()
    {
        const string margins =
            """<w:pgMar w:top="-720" w:right="720" w:bottom="-720" w:left="720" w:header="180" w:footer="360"/>""";
        const string warningId = "DOCX_CLIPPED_STATIC_STORY_TEXT";
        var diagnostics = new List<OoxPdfDiagnostic>();
        var fitting = ReadStaticStoryLines("fit", margins, diagnostics: diagnostics.Add);
        TestAssert.True(fitting.Any(line => line.Text == "Footer fit"), "The ordinary footer must paint.");
        TestAssert.True(diagnostics.All(item => item.Id != warningId), "Text on the sheet must not report clipping.");

        foreach (bool footer in new[] { false, true })
        {
            diagnostics.Clear();
            var overflowing = ReadStaticStoryLines("overflow", margins, diagnostics: diagnostics.Add,
                headerRepeats: footer ? 1 : 96, footerRepeats: footer ? 96 : 1);
            TestAssert.True(overflowing.Any(line => footer ? line.Text == "Footer overflow" && line.Y > 804d :
                line.Text == "Header overflow" && line.Y < -12d), "Repeated story text must cross the paper edge.");
            var warning = diagnostics.Single(item => item.Id == warningId);
            TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
            TestAssert.Equal(1, warning.PageIndex);
            TestAssert.Equal(footer ? "footer text" : "header text", warning.Feature);
        }

        diagnostics.Clear();
        var both = ReadStaticStoryLines("overflow", margins, diagnostics: diagnostics.Add,
            headerRepeats: 96, footerRepeats: 96);
        TestAssert.True(both.Any(line => line.Text == "Header overflow" && line.Y < -12d) &&
            both.Any(line => line.Text == "Footer overflow" && line.Y > 804d),
            "Both stories must cross their paper edge on the same page.");
        var warnings = diagnostics.Where(item => item.Id == warningId).ToArray();
        TestAssert.Equal(2, warnings.Length);
        foreach (string feature in new[] { "header text", "footer text" })
        {
            var warning = warnings.Single(item => item.Feature == feature);
            TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
            TestAssert.Equal(1, warning.PageIndex);
        }

        const string footerParagraph = """
            <w:p>
              <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
              <w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/><w:sz w:val="144"/></w:rPr>
                <w:t>_</w:t></w:r>
            </w:p>
            """;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            foreach (int footerDistance in new[] { 0, 240, 480 })
            {
                diagnostics.Clear();
                string pageMargins =
                    $"""<w:pgMar w:top="-720" w:right="720" w:bottom="-720" w:left="720" w:header="180" w:footer="{footerDistance}"/>""";
                PdfPage page = RenderStaticStories("fit", pageMargins, diagnostics.Add, mode: mode,
                    footerParagraph: footerParagraph);
                var show = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
                    .Single(show => show.Text.Trim() == "_");
                TestAssert.True(show.Y > 0d && show.Y < page.Height, "The underscore baseline must stay on the sheet.");
                var font = show.Font.Font;
                TestAssert.True(font.TryGetGlyphBounds(font.MapCodePoint('_'), out var ink) && ink.YMin < ink.YMax,
                    "The emitted pinned underscore must have measurable ink.");
                double inkBottom = show.Y + ink.YMin * show.Size / font.UnitsPerEm;
                double inkTop = show.Y + ink.YMax * show.Size / font.UnitsPerEm;
                if (footerDistance == 0)
                {
                    TestAssert.True(inkTop < 0d, "All underscore ink must fall below the sheet.");
                    var warning = diagnostics.Single(item => item.Id == warningId);
                    TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
                    TestAssert.Equal("footer text", warning.Feature);
                    TestAssert.Equal(1, warning.PageIndex);
                }
                else
                {
                    if (footerDistance == 240)
                        TestAssert.True(inkBottom < 0d && inkTop > 0d, "The sheet edge must cross the underscore ink.");
                    else
                        TestAssert.True(inkBottom > 0d && inkTop < page.Height, "The fitting underscore must be on the sheet.");
                    TestAssert.True(diagnostics.All(item => item.Id != warningId), "Ink on the sheet must not report whole-glyph clipping.");
                }
            }
        }
    }

    public static void DocxDirectBodyTextReportsInkEntirelyOutsideThePaper()
    {
        const string body = """
            <w:p>
              <w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
              <w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/><w:sz w:val="144"/></w:rPr>
                <w:t>_</w:t></w:r>
            </w:p>
            """;
        const string warningId = "DOCX_CLIPPED_BODY_TEXT";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            foreach (int topMargin in new[] { 15600, 15360, 15200 })
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                string margins = $"""<w:pgMar w:top="{topMargin}" w:right="720" w:bottom="-1" w:left="720" w:header="180" w:footer="360"/>""";
                PdfPage page = RenderStaticStories("fit", margins, diagnostics.Add, mode: mode, bodyParagraph: body);
                var show = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
                    .Single(show => show.Text.Trim() == "_");
                TestAssert.True(show.Y > 0d && show.Y < page.Height, "The underscore baseline must stay on the sheet.");
                var font = show.Font.Font;
                TestAssert.True(font.TryGetGlyphBounds(font.MapCodePoint('_'), out var ink) && ink.YMin < ink.YMax,
                    "The emitted pinned underscore must have measurable ink.");
                double inkBottom = show.Y + ink.YMin * show.Size / font.UnitsPerEm;
                double inkTop = show.Y + ink.YMax * show.Size / font.UnitsPerEm;
                if (topMargin == 15600)
                {
                    TestAssert.True(inkTop < 0d, $"All underscore ink must fall below the sheet. Top: {inkTop}.");
                    var warning = diagnostics.Single(item => item.Id == warningId);
                    TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
                    TestAssert.Equal("body text", warning.Feature);
                    TestAssert.Equal("/word/document.xml", warning.PartName);
                    TestAssert.Equal(1, warning.PageIndex);
                    TestAssert.Equal(page.Content, RenderStaticStories("fit", margins, null, mode: mode, bodyParagraph: body).Content);
                }
                else
                {
                    TestAssert.True(topMargin == 15360 ? inkBottom < 0d && inkTop > 0d : inkBottom > 0d,
                        $"Expected measured partial or fitting ink, got {inkBottom} through {inkTop}.");
                    TestAssert.True(diagnostics.All(item => item.Id != warningId), "Ink on the sheet must not report whole-glyph clipping.");
                }
            }
        }
    }

    public static void DocxBodyTextReportsInkBeyondThePaperSide()
    {
        const string margins = """<w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>""";
        const string warningId = "DOCX_CLIPPED_BODY_TEXT";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            foreach (int indent in new[] { 13000, 11200, 6000 })
            {
                string body = $"""
                    <w:p>
                      <w:pPr><w:ind w:firstLine="{indent}"/></w:pPr>
                      <w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/><w:sz w:val="144"/></w:rPr>
                        <w:t>_</w:t></w:r>
                    </w:p>
                    <w:p><w:r><w:t>Visible control</w:t></w:r></w:p>
                    """;
                var diagnostics = new List<OoxPdfDiagnostic>();
                PdfPage page = RenderStaticStories("fit", margins, diagnostics.Add, mode: mode, bodyParagraph: body);
                var text = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false);
                var show = text.Single(item => item.Text.Trim() == "_");
                TestAssert.True(text.Any(item => item.Text.Contains("Visible", StringComparison.Ordinal) &&
                    item.X > 0d && item.X < page.Width), "The neighboring text must stay on the sheet.");
                var font = show.Font.Font;
                TestAssert.True(font.TryGetGlyphBounds(font.MapCodePoint('_'), out var ink) && ink.XMin < ink.XMax,
                    "The emitted pinned underscore must have measurable ink.");
                double left = show.X + ink.XMin * show.Size / font.UnitsPerEm;
                double right = show.X + ink.XMax * show.Size / font.UnitsPerEm;
                if (indent == 13000)
                {
                    TestAssert.True(left > page.Width, $"All underscore ink must fall to the right of the sheet. Left: {left}.");
                    var warning = diagnostics.Single(item => item.Id == warningId);
                    TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
                    TestAssert.Equal("body text", warning.Feature);
                    TestAssert.Equal("/word/document.xml", warning.PartName);
                    TestAssert.Equal(1, warning.PageIndex);
                    TestAssert.Equal(page.Content, RenderStaticStories("fit", margins, null, mode: mode, bodyParagraph: body).Content);
                }
                else
                {
                    TestAssert.True(indent == 11200 ? left < page.Width && right > page.Width : right < page.Width,
                        $"Expected measured partial or fitting ink, got {left} through {right}.");
                    TestAssert.True(diagnostics.All(item => item.Id != warningId), "Ink on the sheet must not report whole-glyph clipping.");
                }
            }
        }
    }

    public static void DocxStaticParagraphSectionPropertiesReportEachStoryWithoutChangingPaint()
    {
        const string section = """<w:pPr><w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr></w:pPr>""";
        const string id = "DOCX_UNSUPPORTED_STATIC_SECTION_BREAK";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var plain = ReadStaticStoryLines("keep", diagnostics: diagnostics.Add, headerRepeats: 2, footerRepeats: 2, mode: mode);
            TestAssert.True(diagnostics.All(item => item.Id != id), "An ordinary header and footer need no section warning.");
            var authored = ReadStaticStoryLines("keep", diagnostics: diagnostics.Add, headerRepeats: 2, footerRepeats: 2,
                paragraphProperties: section, mode: mode);
            TestAssert.True(plain.SequenceEqual(authored), "Story-local section properties must preserve the rendered text and coordinates.");
            var warnings = diagnostics.Where(item => item.Id == id).ToArray();
            TestAssert.Equal(2, warnings.Length);
            foreach (string part in new[] { "/word/header1.xml", "/word/footer1.xml" })
            {
                var warning = warnings.Single(item => item.PartName == part);
                TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
                TestAssert.Equal("Ignored", warning.Fallback);
            }
        }
    }

    private static (string Text, double X, double Y)[] ReadStaticStoryLines(string suffix, string pageMargins = "",
        Action<OoxPdfDiagnostic>? diagnostics = null, int headerRepeats = 1, int footerRepeats = 1,
        string paragraphProperties = "", OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final) =>
        ReadStaticStoryLines(RenderStaticStories(suffix, pageMargins, diagnostics, headerRepeats, footerRepeats,
            paragraphProperties, mode));

    private static PdfPage RenderStaticStories(string suffix, string pageMargins,
        Action<OoxPdfDiagnostic>? diagnostics, int headerRepeats = 1, int footerRepeats = 1,
        string paragraphProperties = "", OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final, string? footerParagraph = null,
        string bodyParagraph = "<w:p><w:r><w:t>Body text</w:t></w:r></w:p>")
    {
        string header = string.Concat(Enumerable.Repeat($"<w:p>{paragraphProperties}<w:r><w:t>Header {suffix}</w:t></w:r></w:p>", headerRepeats));
        string footer = footerParagraph ??
            string.Concat(Enumerable.Repeat($"<w:p>{paragraphProperties}<w:r><w:t>Footer {suffix}</w:t></w:r></w:p>", footerRepeats));
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                  <Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
                  <Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/_rels/document.xml.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
                  <Relationship Id="rIdFooter1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
                </Relationships>
                """,
            ["word/header1.xml"] = $"""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{header}</w:hdr>
                """,
            ["word/footer1.xml"] = $"""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">{footer}</w:ftr>
                """,
            ["word/document.xml"] = $"""
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    {bodyParagraph}
                    <w:sectPr>
                      <w:headerReference w:type="default" r:id="rIdHeader1"/>
                      <w:footerReference w:type="default" r:id="rIdFooter1"/>
                      <w:pgSz w:w="12240" w:h="15840"/>
                      {pageMargins}
                    </w:sectPr>
                  </w:body>
                </w:document>
                """
        });

        using var package = OoxPackage.Open(input, default);
        DocxDocument document = new DocxReader().Read(package, diagnostics, default, mode);
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, mode == OoxPdfDocxMarkupMode.Final
            ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
        return renderer.RenderPagesAsync(document, diagnostics, default).ToBlockingEnumerable().Single();
    }

    private static (string Text, double X, double Y)[] ReadStaticStoryLines(PdfPage page) =>
        DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true, honorActualText: false)
            .GroupBy(show => show.Y)
            .OrderByDescending(line => line.Key)
            .Select(line => (Text: string.Concat(line.Select(show => show.Text)).Trim(), X: line.Min(show => show.X), Y: line.Key))
            .Where(line => line.Text.Length > 0)
            .ToArray();

    public static void DocxSyntheticSectionHeadersUsePageLocalGeometry()
    {
        PdfPage[] pages = RenderSyntheticSectionStories(firstSectionHasStories: true);
        var lines = ReadStaticStoryLines(pages[0]);
        AssertSectionStory(lines, "Section header", 18d, 168d, 182d);
        AssertSectionStory(lines, "Section footer", 18d, 27d, 34d);
        TestAssert.Contains("1 0 0 rg", pages[0].Content);
        TestAssert.Contains("0 0 1 rg", pages[0].Content);
        AssertFinalSectionStories(pages[1]);
    }

    public static void DocxSyntheticSectionHeadersDoNotBackfillEarlierSectionsFromFinalReferences()
    {
        PdfPage[] pages = RenderSyntheticSectionStories(firstSectionHasStories: false);
        TestAssert.Equal("First body", ReadStaticStoryLines(pages[0]).Single().Text);
        AssertFinalSectionStories(pages[1]);
    }

    private static void AssertFinalSectionStories(PdfPage page)
    {
        var lines = ReadStaticStoryLines(page);
        AssertSectionStory(lines, "Final header", 72d, 232d, 246d);
        AssertSectionStory(lines, "Final footer", 72d, 63d, 70d);
        TestAssert.Contains("0 1 0 rg", page.Content);
        TestAssert.Contains("1 0 1 rg", page.Content);
    }

    private static void AssertSectionStory((string Text, double X, double Y)[] lines,
        string text, double x, double lowerBaseline, double upperBaseline)
    {
        var story = lines.Single(line => line.Text == text);
        TestAssert.Equal(x, story.X);
        TestAssert.True(story.Y > lowerBaseline && story.Y < upperBaseline,
            $"The painted {text} baseline {story.Y} belongs inside its authored section frame.");
    }

    private static PdfPage[] RenderSyntheticSectionStories(bool firstSectionHasStories)
    {
        string firstReferences = firstSectionHasStories ? StoryReferences(1) : string.Empty;
        var parts = new Dictionary<string, string>
        {
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/document.xml"] = $$"""
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
                            xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <w:body>
                    <w:p><w:r><w:t>First body</w:t></w:r></w:p>
                    <w:p><w:pPr><w:sectPr>
                      {{firstReferences}}
                      <w:pgSz w:w="4000" w:h="4000"/>
                      <w:pgMar w:top="720" w:right="360" w:bottom="720" w:left="360" w:header="360" w:footer="360"/>
                      <w:type w:val="nextPage"/>
                    </w:sectPr></w:pPr></w:p>
                    <w:p><w:r><w:t>Second body</w:t></w:r></w:p>
                    <w:sectPr>
                      {{StoryReferences(2)}}
                      <w:pgSz w:w="6000" w:h="6000"/>
                      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="1080" w:footer="1080"/>
                    </w:sectPr>
                  </w:body>
                </w:document>
                """
        };
        if (firstSectionHasStories)
        {
            parts.Add("word/header1.xml", StoryXml("hdr", "Section header", "FF0000"));
            parts.Add("word/footer1.xml", StoryXml("ftr", "Section footer", "0000FF"));
        }
        parts.Add("word/header2.xml", StoryXml("hdr", "Final header", "00FF00"));
        parts.Add("word/footer2.xml", StoryXml("ftr", "Final footer", "FF00FF"));

        var stories = new[] { 1, 2 }.Where(index => index == 2 || firstSectionHasStories)
            .SelectMany(index => new[] { (Kind: "header", Index: index), (Kind: "footer", Index: index) }).ToArray();
        string overrides = string.Concat(stories.Select(story =>
            $"""<Override PartName="/word/{story.Kind}{story.Index}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{story.Kind}+xml"/>"""));
        parts.Add("[Content_Types].xml", $$"""
            <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
              <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
              <Default Extension="xml" ContentType="application/xml"/>
              <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
              {{overrides}}
            </Types>
            """);
        string relationships = string.Concat(stories.Select(story =>
            $"""<Relationship Id="{story.Kind}{story.Index}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/{story.Kind}" Target="{story.Kind}{story.Index}.xml"/>"""));
        parts.Add("word/_rels/document.xml.rels", $$"""
            <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
              {{relationships}}
            </Relationships>
            """);

        using var input = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(input, default);
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var document = new DocxReader().Read(package, null, default, mode);
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage[] pages = renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
        TestAssert.Equal(2, pages.Length);
        return pages;

        static string StoryReferences(int index) => $$"""
            <w:headerReference w:type="default" r:id="header{{index}}"/>
            <w:footerReference w:type="default" r:id="footer{{index}}"/>
            """;
        static string StoryXml(string root, string text, string color) => $$"""
            <w:{{root}} xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
              <w:p><w:r><w:rPr><w:color w:val="{{color}}"/></w:rPr><w:t>{{text}}</w:t></w:r></w:p>
            </w:{{root}}>
            """;
    }

    public static void DocxEmptyHeaderDisplacesNothing()
    {
        // Empty header stories expose positive infinity so the renderer two-pass keeps
        // the single-pass layout untouched (table-fragment regression 2026-09-08: an
        // empty header cursor inside the header zone read as overflow whenever the
        // header distance was smaller than the top margin).
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.Equal(double.PositiveInfinity, layout.HeaderContentBottomByPage[0]);
    }

    private static DocxParagraph CreateStaticParagraph(string text) => new(
        [new DocxTextRun(text, 10d, null, false, false, false, null, null)],
        [],
        null,
        DocxTextAlignment.Left,
        null,
        0d,
        0d,
        278d / 240d,
        null,
        new DocxParagraphSpacing(null, "0", null, null, null, null, null, null, null),
        DocxParagraphKeepRules.Empty,
        null);

    public static void DocxOverflowingFooterTopIsExposedOnLayout()
    {
        // Supports footer-overflow frame raising: two tokened footer paras advance
        // 11.5833 each inside an R1 bottom-anchored block (first baseline 33.7667),
        // so the content top (first baseline plus the 9.4 body-rule offset) lands at
        // 43.1667 on the layout for the renderer two-pass to raise the frame by.
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("Fa"), CreateStaticParagraph("Fb"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.Equal(43.1667, Math.Round(layout.FooterContentTopByPage[0], 4));
    }

    public static void DocxBodyBreaksBeforeRaisedFooterFrameBottom()
    {
        // Office A/B (w48 multi-line footer plus long body, Word-COM rendered): body
        // breaks before footer content instead of overlapping it (30 body lines on page
        // one, then the break). The footer frame map raises the page bottom, so the
        // second 10pt body para no longer fits under the first on a 100pt page.
        DocxParagraph first = CreateStaticParagraph("One");
        DocxParagraph second = CreateStaticParagraph("Two");
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 10d,
            FooterDistancePoints = 10d,
            FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("F"))
            }
        };
        DocxDocument document = new(100d, 100d, 10d, 10d, 10d, 10d, settings, [], [], [], [new DocxParagraphElement(first), new DocxParagraphElement(second)]);
        var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        DocxLayout measured = engine.Create(document, measurer, default) with
        {
            FooterContentTopByPage = new Dictionary<int, double> { [0] = 70d }
        };
        DocxLayout layout = engine.Create(document, measurer, default, previousStaticLayout: measured);
        TestAssert.Equal(2, layout.Pages.Count);
        DocxTextLineLayout secondPageFirstLine = layout.Pages[1].Items.OfType<DocxTextLineLayout>().First();
        TestAssert.Equal(80.6, Math.Round(secondPageFirstLine.BaselineY, 4));

        DocxDocument fixedBottom = document with { PageSettings = settings with { MarginBottomValue = "-200" } };
        DocxLayout fixedLayout = engine.Create(fixedBottom, measurer, default, previousStaticLayout: measured);
        TestAssert.Equal(10d, fixedLayout.Pages.Single().MarginBottom);
        TestAssert.Equal(2, fixedLayout.Pages.Single().Items.OfType<DocxTextLineLayout>().Count());
    }

    public static void DocxBodyWidowGroupFitsExactlyBetweenStaticStoryEdges()
    {
        // The tall-story Word witness fits both 12pt lines exactly after the
        // caption. Either measured edge can leave a binary64 subtraction short.
        const double pageHeight = 841.9d;
        const double topMargin = 56.7d;
        const double bottomMargin = 65.2d;
        const double storyHeight = 59 * 12d;
        const double twip = .05d;
        var caption = DocxTests.CreateDocxLayoutParagraph("Caption", 12d, 12d);
        var body = DocxTests.CreateDocxLayoutParagraph("First line\nSecond line", 12d, 12d,
            DocxParagraphKeepRules.Empty with { WidowControl = true });
        var document = new DocxDocument(300d, pageHeight, 40d, 40d, topMargin, bottomMargin,
            DocxPageSettings.Empty, [], [], [], DocxTests.CreateParagraphBlocks(caption, body));
        var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        var baseline = engine.Create(document, measurer, default);

        foreach (bool header in new[] { true, false })
        {
            foreach (double space in new[] { twip, 0d, -twip })
            {
                var previous = header ? baseline with
                {
                    HeaderContentBottomByPage = new Dictionary<int, double> { [0] = pageHeight - 32.7d - storyHeight + space }
                } : baseline with
                {
                    FooterContentTopByPage = new Dictionary<int, double> { [0] = 41.2d + storyHeight - space }
                };
                var layout = engine.Create(document, measurer, default, previousStaticLayout: previous);
                int bodyPage = space < 0d ? 1 : 0;
                TestAssert.Equal(bodyPage + 1, layout.Pages.Count);
                var placed = layout.Pages[bodyPage].Items.OfType<DocxTextLineLayout>().Select(line => line.Text).ToArray();
                TestAssert.True(placed.TakeLast(2).SequenceEqual(new[] { "First line", "Second line" }),
                    "Both lines of the widow-controlled paragraph belong to the same page.");
            }
        }
    }

    public static void DocxTerminalAutoLeadingDoesNotDisplaceTextClearOfARaisedFooter()
    {
        const string preceding = "Preceding body", target = "Target gyp", footer = "First footer";
        const double footerTop = 96d; // 24pt footer distance and three exact 24pt paragraphs
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var calibration = Render(2350, fixedBottom: true).Single();
        double inkBottom = InkBottom(calibration);
        int clearPush = 2350 + (int)Math.Round((inkBottom - footerTop - .25d) * 20d);
        int crossingPush = clearPush + 10;

        var fixedClear = Render(clearPush, fixedBottom: true).Single();
        var fixedCrossing = Render(crossingPush, fixedBottom: true).Single();
        TestAssert.True(InkBottom(fixedClear) > footerTop && InkBottom(fixedCrossing) < footerTop,
            "The 0.5pt pair straddles the footer edge in actual glyph ink.");
        var clear = Render(clearPush).Single();
        TestAssert.Equal(fixedClear.Content, clear.Content);
        string[] labels = [preceding, target, footer, "Second footer", "Third footer"];
        var paint = PortableRenderingTests.ReadPaintedSourceLabels(clear, labels);

        var crossing = Render(crossingPush);
        TestAssert.Equal(2, crossing.Length);
        _ = PortableRenderingTests.ReadPaintedSourceLabels(crossing[0], [preceding, footer]);
        _ = PortableRenderingTests.ReadPaintedSourceLabels(crossing[1], [target, footer]);
        TestAssert.True(!DocxPageFootnoteNumberingTests.DecodeText(crossing[0]).Contains(target, StringComparison.Ordinal),
            "The crossing line appears only on the next page.");
        // This pinned face has a slightly taller natural slot than its ink.
        int singlePush = clearPush - 40;
        var single = Render(singlePush, line: 240).Single();
        TestAssert.Equal(Render(singlePush, line: 240, fixedBottom: true).Single().Content, single.Content);

        var following = Render(clearPush, followingLabel: "Following body");
        TestAssert.Equal(2, following.Length);
        var followingPaint = PortableRenderingTests.ReadPaintedSourceLabels(following[0], labels);
        for (int label = 0; label < labels.Length; label++)
            TestAssert.True(paint[label].SequenceEqual(followingPaint[label]), "The added paragraph keeps prior paint in place.");
        _ = PortableRenderingTests.ReadPaintedSourceLabel(following[1], "Following body");

        var authoredBreak = Render(clearPush, breakBeforeTarget: true);
        TestAssert.Equal(2, authoredBreak.Length);
        _ = PortableRenderingTests.ReadPaintedSourceLabel(authoredBreak[1], target);

        double InkBottom(PdfPage page) => PortableRenderingTests.ReadPaintedSourceLabel(page, target).Min(glyph => glyph.Ink.Y);

        PdfPage[] Render(int after, int line = 360, bool fixedBottom = false, string? followingLabel = null,
            bool breakBeforeTarget = false)
        {
            var w = OoxNamespaces.WordprocessingNamespace;
            var r = OoxNamespaces.RelationshipsNamespace;
            const string footerType = """<Override PartName="/word/footer.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>""";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", footerType + "</Types>", StringComparison.Ordinal),
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = $$"""
                    <Relationships xmlns="{{OoxNamespaces.PackageRelationshipsNamespace}}">
                      <Relationship Id="footer" Type="{{r}}/footer" Target="footer.xml"/>
                    </Relationships>
                    """,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{w}}" xmlns:r="{{r}}"><w:body>
                      {{Paragraph(preceding, after: after)}}{{Paragraph(target, line: line, breakBefore: breakBeforeTarget)}}
                      {{(followingLabel is null ? "" : Paragraph(followingLabel))}}
                      <w:sectPr><w:footerReference w:type="default" r:id="footer"/>
                        <w:pgSz w:w="6000" w:h="6000"/>
                        <w:pgMar w:top="600" w:bottom="{{(fixedBottom ? -600 : 600)}}" w:left="600" w:right="600" w:footer="480"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """,
                ["word/footer.xml"] = $"""
                    <w:ftr xmlns:w="{w}">{Paragraph(footer, 480, "exact")}{Paragraph("Second footer", 480, "exact")}
                      {Paragraph("Third footer", 480, "exact")}</w:ftr>
                    """
            });
            return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final), null, default)
                .ToBlockingEnumerable().ToArray();
        }

        static string Paragraph(string label, int line = 240, string rule = "auto", int after = 0, bool breakBefore = false) => $"""
            <w:p><w:pPr>{(breakBefore ? "<w:pageBreakBefore/>" : "")}<w:spacing w:before="0" w:after="{after}" w:line="{line}" w:lineRule="{rule}"/>
              <w:widowControl w:val="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/>
                <w:sz w:val="24"/></w:rPr><w:t>{label}</w:t></w:r>
            </w:p>
            """;
    }

    public static void DocxStaticRightTabsFitTheExactAuthoredFrameEdge()
    {
        const string headerSuffix = "Right heading";
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var inside = Render(9353);
        var edge = Render(9354);
        var outside = Render(9355);
        for (int page = 0; page < 2; page++)
        {
            foreach (string label in new[] { headerSuffix, $"Page {page + 1} of 2" })
            {
                var before = PortableRenderingTests.ReadPaintedSourceLabel(inside[page], label);
                var exact = PortableRenderingTests.ReadPaintedSourceLabel(edge[page], label);
                var beyond = PortableRenderingTests.ReadPaintedSourceLabel(outside[page], label);
                TestAssert.Equal(before.Count, exact.Count);
                TestAssert.Equal(exact.Count, beyond.Count);
                for (int glyph = 0; glyph < exact.Count; glyph++)
                {
                    TestAssert.True(Math.Abs(exact[glyph].Ink.X - before[glyph].Ink.X - 0.05d) < .02d &&
                        Math.Abs(exact[glyph].Ink.Y - before[glyph].Ink.Y) < .02d,
                        "The complete field follows the right tab by one twip on the same baseline.");
                    TestAssert.True(beyond[glyph].Ink.X < 200d,
                        "A tab one twip beyond the frame stays on its continuation.");
                }
            }

            string body = page == 0 ? "First body page" : "Second body page";
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(inside[page], body)
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(edge[page], body)),
                "Admitting the exact tab edge preserves the body label and its page.");
        }

        PdfPage[] Render(int stop)
        {
            const string types = """
                <Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
                <Override PartName="/word/footer.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
                """;
            string w = OoxNamespaces.WordprocessingNamespace.NamespaceName;
            string r = OoxNamespaces.RelationshipsNamespace.NamespaceName;
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", types + "</Types>", StringComparison.Ordinal),
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = $"""
                    <Relationships xmlns="{OoxNamespaces.PackageRelationshipsNamespace}">
                      <Relationship Id="header" Type="{r}/header" Target="header.xml"/>
                      <Relationship Id="footer" Type="{r}/footer" Target="footer.xml"/>
                    </Relationships>
                    """,
                ["word/document.xml"] = $"""
                    <w:document xmlns:w="{w}" xmlns:r="{r}"><w:body>
                      <w:p>{Run("First body page")}</w:p>
                      <w:p><w:pPr><w:pageBreakBefore/></w:pPr>{Run("Second body page")}</w:p>
                      <w:sectPr><w:headerReference w:type="default" r:id="header"/>
                        <w:footerReference w:type="default" r:id="footer"/>
                        <w:pgSz w:w="11906" w:h="16838"/>
                        <w:pgMar w:top="1134" w:bottom="1304" w:left="1417" w:right="1135" w:header="654" w:footer="824"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """,
                ["word/header.xml"] = $"""
                    <w:hdr xmlns:w="{w}">{Story("Left heading", Run(headerSuffix))}</w:hdr>
                    """,
                ["word/footer.xml"] = $"""
                    <w:ftr xmlns:w="{w}">{Story("Left footer", $"""
                        {Run("Page ")}<w:fldSimple w:instr=" PAGE ">{Run("1")}</w:fldSimple>
                        {Run(" of ")}<w:fldSimple w:instr=" NUMPAGES ">{Run("2")}</w:fldSimple>
                        """)}</w:ftr>
                    """
            });
            var pages = renderer.RenderPagesAsync(DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final), null, default)
                .ToBlockingEnumerable().ToArray();
            TestAssert.Equal(2, pages.Length);
            return pages;

            string Story(string prefix, string suffix) => $"""
                <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>
                  <w:tabs><w:tab w:val="right" w:pos="{stop}"/></w:tabs></w:pPr>{Run(prefix)}
                  <w:r><w:tab/></w:r>{suffix}</w:p>
                """;
        }

        static string Run(string text) => $"""
            <w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/>
              <w:sz w:val="18"/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r>
            """;
    }

    public static void DocxFooterPageFramesUseAuthoredPositionsAndMeasuredWrapSlots()
    {
        const string frameLabel = "Floating label", footerLabel = "Anchor line", bodyLabel = "Body flow";
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var ordinary = Render(0, null);
        var above = Render(5000, "none");
        var below = Render(5480, "none");
        foreach (string label in new[] { footerLabel, bodyLabel })
        {
            var ordinaryPaint = PortableRenderingTests.ReadPaintedSourceLabel(ordinary, label);
            TestAssert.True(ordinaryPaint.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(above, label)), "The upper frame preserves ordinary paint.");
            TestAssert.True(ordinaryPaint.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(below, label)), "The lower frame preserves ordinary paint.");
        }

        var ordinaryLabel = PortableRenderingTests.ReadPaintedSourceLabel(ordinary, frameLabel);
        var aboveLabel = PortableRenderingTests.ReadPaintedSourceLabel(above, frameLabel);
        var belowLabel = PortableRenderingTests.ReadPaintedSourceLabel(below, frameLabel);
        int visibleGlyphs = frameLabel.Count(character => !char.IsWhiteSpace(character));
        TestAssert.Equal(visibleGlyphs, aboveLabel.Count);
        TestAssert.Equal(visibleGlyphs, belowLabel.Count);
        for (int i = 0; i < aboveLabel.Count; i++)
        {
            TestAssert.True(Math.Abs(aboveLabel[i].Ink.X - ordinaryLabel[i].Ink.X - 120d) < .02d, "The label follows its authored margin offset.");
            TestAssert.True(Math.Abs(belowLabel[i].Ink.Y - aboveLabel[i].Ink.Y + 24d) < .02d, "The label follows the authored vertical shift.");
            TestAssert.True(belowLabel[i].Ink.Y is > 0d and < 24d, "The lower label paints below the ordinary footer distance.");
        }
        var side = Render(5280, "around");
        var blockedSide = Render(5280, "around", offset: 0, width: 4800);
        var blockedHeight = Render(5280, "notBeside");
        var blockedMarginHeight = Render(4680, "notBeside", verticalAnchor: "margin");
        TestAssert.Equal(blockedHeight.Content, blockedMarginHeight.Content);
        const string suppressedBorder = """<w:pBdr><w:bottom w:val="none"/></w:pBdr>""";
        TestAssert.Equal(blockedMarginHeight.Content,
            Render(4680, "notBeside", verticalAnchor: "margin", frameBorder: suppressedBorder).Content);
        foreach (string value in new[] { "single", "futureBorder" })
        {
            string border = $"""<w:pBdr><w:bottom w:val="{value}" w:sz="8" w:color="000000"/></w:pBdr>""";
            TestAssert.Equal(Render(0, null, frameBorder: border).Content,
                Render(4680, "notBeside", verticalAnchor: "margin", frameBorder: border).Content);
        }
        TestAssert.Equal(ordinary.Content, Render(4681, "notBeside", verticalAnchor: "margin").Content);
        TestAssert.Equal(ordinary.Content, Render(4680, "none", verticalAnchor: "margin").Content);
        TestAssert.Equal(ordinary.Content, Render(4680, "notBeside", verticalAnchor: "text").Content);
        TestAssert.Equal(Render(0, null, topMargin: -600).Content,
            Render(4680, "notBeside", verticalAnchor: "margin", topMargin: -600).Content);
        var disjointHeight = Render(5520, "notBeside");
        var anchor = PortableRenderingTests.ReadPaintedSourceLabel(ordinary, footerLabel);
        foreach (var page in new[] { side, disjointHeight })
            TestAssert.True(anchor.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(page, footerLabel)),
                "The ordinary line keeps a clear horizontal or vertical slot.");
        foreach (var page in new[] { blockedSide, blockedHeight })
        {
            var shifted = PortableRenderingTests.ReadPaintedSourceLabel(page, footerLabel);
            for (int i = 0; i < anchor.Count; i++)
                TestAssert.True(Math.Abs(anchor[i].Ink.Y - shifted[i].Ink.Y - 12d) < .02d,
                    "A blocked coincident slot clears the full measured frame height.");
            _ = PortableRenderingTests.ReadPaintedSourceLabel(page, frameLabel);
        }
        var sideFrame = PortableRenderingTests.ReadPaintedSourceLabel(side, frameLabel);
        TestAssert.True(sideFrame.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(blockedHeight, frameLabel)),
            "Changing the wrapping policy keeps the authored position of the frame.");
        var partial = Render(5160, "notBeside");
        var partialAnchor = PortableRenderingTests.ReadPaintedSourceLabel(partial, footerLabel);
        TestAssert.Equal(anchor.Count, partialAnchor.Count);
        for (int i = 0; i < anchor.Count; i++)
            TestAssert.True(Math.Abs(partialAnchor[i].Ink.Y - anchor[i].Ink.Y - 24d) < .02d,
                "A frame entering from above clears to the first earlier complete footer slot.");
        foreach (var (label, control) in new[] { (frameLabel, Render(5160, "none")), (bodyLabel, ordinary) })
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(control, label)
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(partial, label)),
                "Clearing the anchor preserves the independently placed frame and clear body ink.");

        TestAssert.Equal(ordinary.Content, Render(5400, "notBeside").Content);
        TestAssert.Equal(ordinary.Content, Render(5160, "notBeside", fixedBottom: true).Content);
        var aboveBodyEdge = Render(4800, "none");
        foreach (string wrap in new[] { "around", "notBeside" })
        {
            var clearBody = Render(4800, wrap);
            foreach (var (label, control) in new[] { (frameLabel, aboveBodyEdge), (footerLabel, ordinary), (bodyLabel, ordinary) })
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(control, label)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(clearBody, label)),
                    "A measured frame above the footer edge paints at its authored spot with no change to other labels.");
        }

        var occupiedBody = RenderPages(4800, "around", 2400, 1700, fixedBottom: false, bodyLineCount: 18);
        TestAssert.Equal(1, occupiedBody.Length);
        TestAssert.Equal(RenderPages(0, null, 2400, 1700, fixedBottom: false, bodyLineCount: 18).Single().Content,
            occupiedBody.Single().Content);
        TestAssert.Equal(ordinary.Content, Render(5480, "tight").Content);
        TestAssert.Equal(ordinary.Content, Render(5900, "none").Content);

        var ordinaryAtBodyEnd = RenderPages(0, null, 2400, 1700, fixedBottom: false, bodyLineCount: 18);
        var partialAtBodyEnd = RenderPages(5160, "notBeside", 2400, 1700, fixedBottom: false, bodyLineCount: 18);
        TestAssert.Equal(1, ordinaryAtBodyEnd.Length);
        TestAssert.Equal(2, partialAtBodyEnd.Length);
        _ = PortableRenderingTests.ReadPaintedSourceLabel(ordinaryAtBodyEnd[0], bodyLabel);
        _ = PortableRenderingTests.ReadPaintedSourceLabel(partialAtBodyEnd[1], bodyLabel);

        var storedAtBodyEnd = RenderPages(5160, "notBeside", 2400, 1700, fixedBottom: false,
            bodyLineCount: 18, stored: true);
        TestAssert.True(partialAtBodyEnd.Select(page => page.Content)
            .SequenceEqual(storedAtBodyEnd.Select(page => page.Content)),
            "A footer frame in stored content keeps its paint and the body page break.");

        PdfPage Render(int pageY, string? wrap, int offset = 2400, int width = 1700, bool fixedBottom = false,
            string verticalAnchor = "page", int topMargin = 600, string frameBorder = "") =>
            RenderPages(pageY, wrap, offset, width, fixedBottom, bodyLineCount: 1, verticalAnchor, topMargin, frameBorder).Single();

        PdfPage[] RenderPages(int pageY, string? wrap, int offset, int width, bool fixedBottom, int bodyLineCount,
            string verticalAnchor = "page", int topMargin = 600, string frameBorder = "", bool stored = false)
        {
            var w = OoxNamespaces.WordprocessingNamespace;
            var r = OoxNamespaces.RelationshipsNamespace;
            string frame = wrap is null ? "" : $"""
                <w:framePr w:w="{width}" w:hAnchor="margin" w:vAnchor="{verticalAnchor}" w:x="{offset}" w:y="{pageY}" w:wrap="{wrap}"/>
                """;
            string frameParagraph = Paragraph(frameLabel, frame + frameBorder);
            if (stored)
                frameParagraph = $"""<w:customXml w:element="frame">{frameParagraph}</w:customXml>""";
            const string footerType = """<Override PartName="/word/footer.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>""";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", footerType + "</Types>", StringComparison.Ordinal),
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = $$"""
                    <Relationships xmlns="{{OoxNamespaces.PackageRelationshipsNamespace}}">
                      <Relationship Id="footer" Type="{{r}}/footer" Target="footer.xml"/>
                    </Relationships>
                    """,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{w}}" xmlns:r="{{r}}"><w:body>
                      {{string.Concat(Enumerable.Repeat(Paragraph("Body filler"), bodyLineCount - 1))}}{{Paragraph(bodyLabel)}}
                      <w:sectPr><w:footerReference w:type="default" r:id="footer"/>
                        <w:pgSz w:w="6000" w:h="6000"/>
                        <w:pgMar w:top="{{topMargin}}" w:bottom="{{(fixedBottom ? -960 : 960)}}" w:left="600" w:right="600" w:footer="480"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """,
                ["word/footer.xml"] = $"""
                    <w:ftr xmlns:w="{w}">{frameParagraph}{Paragraph(footerLabel)}</w:ftr>
                    """
            });
            return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final), null, default)
                .ToBlockingEnumerable().ToArray();
        }

        static string Paragraph(string label, string frame = "") => $"""
            <w:p><w:pPr>{frame}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/>
              </w:pPr><w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/>
                <w:sz w:val="18"/></w:rPr><w:t>{label}</w:t></w:r>
            </w:p>
            """;
    }

    public static void DocxOpeningHeaderPageFrameUsesClearMeasuredSlots()
    {
        const string frameLabel = "Floating side label", tableLabel = "Table label";
        const string ordinaryLabel = "Ordinary header", bodyLabel = "Body flow";
        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var clear = Render(2400);
        var noFrame = Render(null);
        foreach (string label in new[] { tableLabel, ordinaryLabel, bodyLabel })
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(clear, label)
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(noFrame, label)),
                "The detached header frame leaves the ordinary header and body positions intact.");

        var placed = PortableRenderingTests.ReadPaintedSourceLabel(clear, frameLabel);
        var colliding = Render(0);
        var unpositioned = Render(-1);
        var fallback = PortableRenderingTests.ReadPaintedSourceLabel(unpositioned, frameLabel);
        TestAssert.Equal(fallback.Count, placed.Count);
        for (int i = 0; i < placed.Count; i++)
            TestAssert.True(Math.Abs(placed[i].Ink.X - fallback[i].Ink.X - 120d) < .02d,
                "The clear frame uses its authored margin-relative origin.");
        TestAssert.Equal(unpositioned.Content, colliding.Content);
        TestAssert.Equal(clear.Content, Render(2400, stored: true).Content);
        TestAssert.Equal(colliding.Content, Render(0, stored: true).Content);

        PdfPage Render(int? offset, bool stored = false)
        {
            var w = OoxNamespaces.WordprocessingNamespace;
            var r = OoxNamespaces.RelationshipsNamespace;
            string frame = offset is >= 0 ? $"""
                <w:framePr w:w="1700" w:hAnchor="margin" w:vAnchor="page" w:x="{offset}" w:y="240" w:wrap="around"/>
                """ : "";
            string frameParagraph = offset is null ? "" : Paragraph(frameLabel, frame);
            if (stored)
                frameParagraph = $"<w:sdt><w:sdtPr/><w:sdtContent>{frameParagraph}</w:sdtContent></w:sdt>";
            const string headerType = """<Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>""";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", headerType + "</Types>", StringComparison.Ordinal),
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = $$"""
                    <Relationships xmlns="{{OoxNamespaces.PackageRelationshipsNamespace}}">
                      <Relationship Id="header" Type="{{r}}/header" Target="header.xml"/>
                    </Relationships>
                    """,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{w}}" xmlns:r="{{r}}"><w:body>{{Paragraph(bodyLabel)}}
                      <w:sectPr><w:headerReference w:type="default" r:id="header"/>
                        <w:pgSz w:w="6000" w:h="6000"/>
                        <w:pgMar w:top="720" w:bottom="600" w:left="600" w:right="600" w:header="240"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """,
                ["word/header.xml"] = $$"""
                    <w:hdr xmlns:w="{{w}}">{{frameParagraph}}
                      <w:tbl><w:tblPr><w:tblW w:w="1800" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid>
                        <w:tr><w:tc><w:tcPr><w:tcW w:w="1800" w:type="dxa"/></w:tcPr>{{Paragraph(tableLabel)}}</w:tc></w:tr>
                      </w:tbl>
                      {{Paragraph(ordinaryLabel)}}
                    </w:hdr>
                    """
            });
            return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final), null, default)
                .ToBlockingEnumerable().Single();
        }

        static string Paragraph(string label, string frame = "") => $"""
            <w:p><w:pPr>{frame}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
              <w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/><w:sz w:val="18"/></w:rPr><w:t>{label}</w:t></w:r>
            </w:p>
            """;
    }

    public static void DocxTerminalAutoLeadingDoesNotDisplaceTextClearOfThePageMargin()
    {
        const string preceding = "Preceding body", target = "Target gyp", following = "Following body";
        const int clearMargin = 850, crossingMargin = 900;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var roomy = Render(600).Single();
            var targetPaint = PortableRenderingTests.ReadPaintedSourceLabel(roomy, target);
            double inkBottom = targetPaint.Min(glyph => glyph.Ink.Y);
            TestAssert.True(inkBottom > clearMargin / 20d && inkBottom < crossingMargin / 20d,
                "The matched margin controls straddle actual glyph ink.");
            TestAssert.Equal(roomy.Content, Render(clearMargin).Single().Content);
            TestAssert.True(targetPaint.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(
                Render(clearMargin, line: 240).Single(), target)), "Removing leading preserves the baseline and glyph ink.");

            var crossing = Render(crossingMargin);
            TestAssert.Equal(2, crossing.Length);
            TestAssert.True(!DocxPageFootnoteNumberingTests.DecodeText(crossing[0]).Contains(target, StringComparison.Ordinal),
                "The line whose ink crosses the boundary moves intact.");
            _ = PortableRenderingTests.ReadPaintedSourceLabel(crossing[1], target);

            var successor = Render(clearMargin, includeSuccessor: true);
            TestAssert.Equal(2, successor.Length);
            foreach (string label in new[] { preceding, target })
                TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(roomy, label)
                    .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(successor[0], label)),
                    "Following text leaves the first sheet's glyphs in place.");
            _ = PortableRenderingTests.ReadPaintedSourceLabel(successor[1], following);

            PdfPage[] Render(int margin, int line = 360, bool includeSuccessor = false)
            {
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="{{OoxNamespaces.WordprocessingNamespace}}"><w:body>
                          {{Paragraph(preceding, 240, "exact", after: 4000)}}{{Paragraph(target, line, "auto")}}
                          {{(includeSuccessor ? Paragraph(following, 240, "auto") : "")}}
                          <w:sectPr><w:pgSz w:w="6000" w:h="6000"/>
                            <w:pgMar w:top="600" w:bottom="{{margin}}" w:left="600" w:right="600"/>
                          </w:sectPr>
                        </w:body></w:document>
                        """,
                });
                return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();
            }
        }

        static string Paragraph(string label, int line, string rule, int after = 0) => $"""
            <w:p><w:pPr><w:spacing w:before="0" w:after="{after}" w:line="{line}" w:lineRule="{rule}"/>
              </w:pPr><w:r><w:rPr><w:rFonts w:ascii="DejaVu Sans" w:hAnsi="DejaVu Sans"/>
                <w:sz w:val="24"/></w:rPr><w:t>{label}</w:t></w:r>
            </w:p>
            """;
    }


    public static void DocxBodyTrailingAfterDoesNotMoveFooter()
    {
        // Office A/B (w49 body-trailing probe, Word-COM rendered): body trailing
        // after-spacing is swallowed at the body-to-footer boundary (footer at 47.90
        // with body after-24 and after-0 alike). Guards against future cross-boundary
        // tuck regressions: the footer baseline must not depend on body trailing.
        static DocxParagraph BodyPara(double afterPoints, string? afterValue) => new(
            [new DocxTextRun("Body", 12d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            afterPoints,
            278d / 240d,
            null,
            new DocxParagraphSpacing(null, afterValue, null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        static DocxParagraph FootPara() => new(
            [new DocxTextRun("Foot", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            278d / 240d,
            null,
            new DocxParagraphSpacing(null, "0", null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        static double FootBaseline(double bodyAfterPoints, string? bodyAfterValue)
        {
            DocxPageSettings settings = DocxPageSettings.Empty with
            {
                HeaderDistancePoints = 20d,
                FooterDistancePoints = 20d,
                FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
                {
                    ["default"] = DocxTests.CreateParagraphBlocks(FootPara())
                }
            };
            DocxParagraph body = BodyPara(bodyAfterPoints, bodyAfterValue);
            DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
            return layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Footer).Single().BaselineY;
        }

        TestAssert.Equal(Math.Round(FootBaseline(0d, "0"), 4), Math.Round(FootBaseline(24d, "480"), 4));
    }

    public static void DocxFooterLeadingBeforeDoesNotMoveFooter()
    {
        // Office A/B (w50 footer-before probe, Word-COM rendered): footer-first
        // before-spacing is absorbed by the R1 bottom-anchor shift (footer at 47.90
        // with before-24 and before-0 alike). Guards the anchor against regressions.
        static DocxParagraph FootPara(double beforePoints, string? beforeValue) => new(
            [new DocxTextRun("Foot", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            beforePoints,
            0d,
            278d / 240d,
            null,
            new DocxParagraphSpacing(beforeValue, "0", null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        static double FootBaseline(double beforePoints, string? beforeValue)
        {
            DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
            DocxPageSettings settings = DocxPageSettings.Empty with
            {
                HeaderDistancePoints = 20d,
                FooterDistancePoints = 20d,
                FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
                {
                    ["default"] = DocxTests.CreateParagraphBlocks(FootPara(beforePoints, beforeValue))
                }
            };
            DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
            return layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Footer).Single().BaselineY;
        }

        TestAssert.Equal(Math.Round(FootBaseline(0d, null), 4), Math.Round(FootBaseline(24d, "480"), 4));
    }

    public static void DocxReaderReadsEvenAndOddHeadersFromSectionProperties()
    {
        // Office A/B (w53 even-pages probe, Word-COM rendered): Word honors the
        // section-level w:evenAndOddHeaders flag (page-two stories suppressed without
        // even variants), but the reader only consulted settings.xml, so section-level
        // flags never reached story selection.
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <?xml version="1.0" encoding="UTF-8"?>
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:p><w:r><w:t>Body</w:t></w:r></w:p>
                    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:evenAndOddHeaders/></w:sectPr>
                  </w:body>
                </w:document>
                """
        });
        using FileStream stream = File.OpenRead(input);
        DocxDocument document = new DocxReader().Read(OoxPackage.Open(stream, CancellationToken.None), null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        TestAssert.True(document.FinalSectionBreak?.PageSettings.EvenAndOddHeaders == true, "Section-level evenAndOddHeaders should resolve.");
    }

    public static void DocxTitlePageSuppressesDefaultHeaderWithoutFirstStory()
    {
        // Office A/B (w52 title-page probe, Word-COM rendered): with titlePg set and no
        // first story defined, page one shows no header (Word does not fall back to the
        // default story), while page-one footers behave the same way. Guards the story
        // selection against default-fallback regressions.
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            TitlePage = true,
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("H"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.Equal(0, layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Header).Count());
    }

    public static void DocxEvenPagesSuppressDefaultHeaderWithoutEvenStory()
    {
        // Office A/B (w53 even-pages probe, Word-COM rendered): with even/odd headers on
        // and no even story defined, even pages show no header (Word does not fall back
        // to the default story there either), while odd pages keep the default story.
        DocxParagraph body = new(
            [new DocxTextRun(string.Concat(Enumerable.Repeat("word ", 80)), 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            278d / 240d,
            null,
            new DocxParagraphSpacing(null, "0", null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            EvenAndOddHeaders = true,
            HeaderDistancePoints = 10d,
            FooterDistancePoints = 10d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("H"))
            }
        };
        DocxDocument document = new(100d, 100d, 10d, 10d, 10d, 10d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.True(layout.Pages.Count > 1, "The long body should paginate.");
        TestAssert.Equal(1, layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Header).Count());
        TestAssert.Equal(0, layout.Pages[1].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Header).Count());
    }

    public static void DocxOverflowingHeaderBottomIsExposedOnLayout()
    {
        // Supports header-overflow displacement: three tokened 10pt header paras
        // advance 11.5833 each from startY 180, so the trailing content bottom lands
        // at 145.25 on the layout for the renderer two-pass to displace by.
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("Ha"), CreateStaticParagraph("Hb"), CreateStaticParagraph("Hc"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.Equal(145.25, Math.Round(layout.HeaderContentBottomByPage[0], 4));
    }

    public static void DocxBodyStartsBelowOverflowingHeaderContent()
    {
        // Office A/B (w37/w39 multi-paragraph headers, Word-COM rendered): body starts
        // below overflowing header content (w39 body top equals header content bottom
        // 681.39). The displacement map pins the page start cursor, so the 10pt body
        // first baseline lands at 135.85 instead of the undisplaced 180.6.
        DocxParagraph body = new(
            [new DocxTextRun("Body", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            8d,
            278d / 240d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("Ha"), CreateStaticParagraph("Hb"), CreateStaticParagraph("Hc"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        DocxLayout measured = engine.Create(document, measurer, default) with
        {
            HeaderContentBottomByPage = new Dictionary<int, double> { [0] = 180d - 34.75d }
        };
        DocxLayout layout = engine.Create(document, measurer, default, previousStaticLayout: measured);
        DocxTextLineLayout bodyLine = layout.Pages[0].Items.OfType<DocxTextLineLayout>().Single();
        TestAssert.Equal(135.85, Math.Round(bodyLine.BaselineY, 4));
    }

    public static void DocxBodyAppliesOwnBeforeBelowHeaderContentBottom()
    {
        // Office A/B (w47 cross-story spacing probe, Word-COM rendered): the header
        // trailing after-spacing does not cross the story boundary (header after-24
        // plus body before-12 applies 12, landing 682.06). The displaced page start is
        // the header trailing cursor including trailing after-spacing; the body first
        // paragraph then applies its own before-spacing fresh.
        static DocxParagraph HeaderPara(string text, double afterPoints, string? afterValue) => new(
            [new DocxTextRun(text, 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            afterPoints,
            278d / 240d,
            null,
            new DocxParagraphSpacing(null, afterValue, null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = new(
            [new DocxTextRun("Body", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            12d,
            8d,
            278d / 240d,
            null,
            new DocxParagraphSpacing("240", null, null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(HeaderPara("Ha", 0d, "0"), HeaderPara("Hb", 24d, "480"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout undisplaced = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        double headerBottom = undisplaced.HeaderContentBottomByPage[0];
        TestAssert.Equal(132.8333, Math.Round(headerBottom, 4));
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default, previousStaticLayout: undisplaced);
        DocxTextLineLayout bodyLine = layout.Pages[0].Items.OfType<DocxTextLineLayout>().Single();
        TestAssert.Equal(111.4333, Math.Round(bodyLine.BaselineY, 4));
    }

    public static void DocxRecordedZeroDisplacementBeatsFallback()
    {
        // Office A/B (w53 even-pages probe, Word-COM rendered): page two carries no
        // stories, so it starts at the top with a full frame even though page one
        // displaces. Explicit zero entries record that measured frame.
        DocxParagraph body = new(
            [new DocxTextRun(string.Concat(Enumerable.Repeat("word ", 80)), 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            278d / 240d,
            null,
            new DocxParagraphSpacing(null, "0", null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        DocxPageSettings settings = DocxPageSettings.Empty;
        DocxDocument document = new(100d, 100d, 10d, 10d, 10d, 10d, settings, [], [], [], [new DocxParagraphElement(body)]);
        var engine = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        DocxLayout measured = engine.Create(document, measurer, default) with
        {
            HeaderContentBottomByPage = new Dictionary<int, double> { [0] = 90d - 11.5833d, [1] = 90d },
            FooterContentTopByPage = new Dictionary<int, double> { [0] = 70d, [1] = 10d }
        };
        DocxLayout layout = engine.Create(document, measurer, default, previousStaticLayout: measured);
        TestAssert.True(layout.Pages.Count > 1, "The long body should paginate.");
        DocxTextLineLayout secondPageFirstLine = layout.Pages[1].Items.OfType<DocxTextLineLayout>().First();
        TestAssert.Equal(80.6, Math.Round(secondPageFirstLine.BaselineY, 4));
    }

    public static void DocxNewBodyPagesUseTheirSelectedStaticStories()
    {
        foreach (bool header in new[] { true, false })
        foreach (int evenLines in new[] { 0, 2, 5 })
        {
            int oddPitch = evenLines == 5 ? 24 : 28;
            int firstPageLines = evenLines == 5 ? 3 : 2;
            var stories = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = ExactStaticStory("ODD", 4, oddPitch)
            };
            if (evenLines != 0) stories["even"] = ExactStaticStory("EVEN", evenLines, evenLines == 5 ? 24 : 31);
            DocxPageSettings settings = DocxPageSettings.Empty with
            {
                EvenAndOddHeaders = true,
                HeaderDistancePoints = 8d,
                FooterDistancePoints = 8d,
                HeaderBodyElementsByType = header ? stories : DocxPageSettings.Empty.HeaderBodyElementsByType,
                FooterBodyElementsByType = header ? DocxPageSettings.Empty.FooterBodyElementsByType : stories
            };
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            PdfPage[] actual = Render(false);
            PdfPage[] expected = Render(true);
            TestAssert.Equal(evenLines == 5 ? 3 : 2, expected.Length);
            TestAssert.Equal(expected.Length, actual.Length);
            for (int page = 0; page < actual.Length; page++)
                TestAssert.Equal(expected[page].Content, actual[page].Content);

            PdfPage[] Render(bool manualBreaks)
            {
                var body = new List<DocxBodyElement>();
                for (int line = 0; line < 6; line++)
                {
                    if (manualBreaks && (line == firstPageLines || evenLines == 5 && line == 5))
                        body.Add(new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null));
                    body.Add(ExactLine($"BODY {line}", 24));
                }
                var document = new DocxDocument(612d, 220d, 36d, 36d, 36d, 36d, settings, [], [], [], body);
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            }
        }

    }

    public static void DocxRepaginatedBodyPagesKeepTheirSectionStaticClearance()
    {
        foreach (bool header in new[] { true, false })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            PdfPage[] expected = Render(true);
            PdfPage[] actual = Render(false);
            TestAssert.Equal(4, expected.Length);
            TestAssert.Equal(expected.Length, actual.Length);
            for (int page = 0; page < actual.Length; page++)
                TestAssert.Equal(expected[page].Content, actual[page].Content);

            PdfPage[] Render(bool manualBreaks)
            {
                DocxPageSettings first = SectionStories("FIRST", 5);
                DocxPageSettings second = SectionStories("SECOND", 1);
                var body = new List<DocxBodyElement>();
                for (int line = 0; line < 6; line++)
                {
                    if (manualBreaks && line is 2 or 4)
                        body.Add(new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null));
                    body.Add(ExactLine($"BODY {line}", 24));
                }
                body.Add(new DocxSectionBreakElement(first, DocxSectionBreakType.NextPage, null, null, null, []));
                body.Add(ExactLine("SECOND SECTION CONTENT", 24));
                var document = new DocxDocument(612d, 220d, 36d, 36d, 36d, 36d, second, [], [], [], body)
                {
                    FinalSectionBreak = new DocxSectionBreakElement(second, DocxSectionBreakType.NextPage, null, null, null, [])
                };
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            }

            DocxPageSettings SectionStories(string name, int count)
            {
                var stories = new Dictionary<string, IReadOnlyList<DocxBodyElement>> { ["default"] = ExactStaticStory(name, count, 24) };
                return DocxPageSettings.Empty with
                {
                    HeaderDistancePoints = 8d,
                    FooterDistancePoints = 8d,
                    HeaderBodyElementsByType = header ? stories : DocxPageSettings.Empty.HeaderBodyElementsByType,
                    FooterBodyElementsByType = header ? DocxPageSettings.Empty.FooterBodyElementsByType : stories
                };
            }
        }
    }

    public static void DocxPageCountReflowsStaticStoriesBeforeBodyAdmission()
    {
        foreach (bool header in new[] { true, false })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            PdfPage[] expected = Render(computed: false);
            PdfPage[] actual = Render(computed: true);
            TestAssert.Equal(10, expected.Length);
            TestAssert.Equal(expected.Length, actual.Length);
            TestAssert.True(ReadStaticStoryLines(expected[0]).Any(line => line.Text == "10"),
                "Two digits should wrap onto their own static line.");
            for (int index = 0; index < expected.Length; index++)
                TestAssert.True(ReadStaticStoryLines(expected[index]).SequenceEqual(ReadStaticStoryLines(actual[index])),
                    $"Static count, body labels and their origins should agree on page {index + 1}.");

            PdfPage[] Render(bool computed)
            {
                var countLine = ExactLine("TOTAL PAGES ", 24).Paragraph;
                var count = countLine.Runs[0] with
                {
                    Text = computed ? "{NUMPAGES}" : "10",
                    FieldKind = computed ? DocxFieldKind.NumPages : null
                };
                var stories = new Dictionary<string, IReadOnlyList<DocxBodyElement>>
                {
                    ["default"] = [ExactLine("STATIC", 24), new DocxParagraphElement(countLine with { Runs = [countLine.Runs[0], count] })]
                };
                var settings = DocxPageSettings.Empty with
                {
                    HeaderDistancePoints = 8d,
                    FooterDistancePoints = 8d,
                    HeaderBodyElementsByType = header ? stories : DocxPageSettings.Empty.HeaderBodyElementsByType,
                    FooterBodyElementsByType = header ? DocxPageSettings.Empty.FooterBodyElementsByType : stories
                };
                var body = new List<DocxBodyElement>();
                for (int index = 0; index < 9; index++)
                {
                    if (index > 0) body.Add(new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null));
                    if (index < 8) body.Add(ExactLine($"PAGE LABEL {index + 1}", 24));
                }
                foreach (var label in new[] { "ALPHA", "BRAVO", "CHARLIE", "DELTA", "ECHO", "FOXTROT" })
                    body.Add(ExactLine(label, 24));
                var document = new DocxDocument(170d, 220d, 36d, 36d, 36d, 36d, settings, [], [], [], body);
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            }
        }
    }

    private static DocxParagraphElement ExactLine(string text, int pitch)
    {
        var paragraph = DocxTests.CreateDocxLayoutParagraph(text, 12d, pitch) with
        {
            Spacing = DocxParagraphSpacing.Empty with
            {
                BeforeValue = "0", AfterValue = "0",
                LineValue = (pitch * 20).ToString(CultureInfo.InvariantCulture), LineRuleValue = "exact"
            }
        };
        return new DocxParagraphElement(paragraph);
    }

    private static DocxBodyElement[] ExactStaticStory(string name, int count, int pitch) =>
        Enumerable.Range(1, count).Select(i => (DocxBodyElement)ExactLine($"{name} {i}", pitch)).ToArray();

    public static void DocxStaticHeaderAutoAdvanceFollowsSingleLineFactor()
    {
        // Office A/B (w37-staticfree Final-mode probe, Word-COM rendered): static auto
        // lineHeight is single-height times 278/240 (Arial10 pitch 13.32 vs 13.321,
        // Aptos16 22.56 vs 22.624), while the layout used windows extents (12.0 here);
        // header origin follows the body baseline rule (w39 bare-11 inset 10.44 vs
        // body-bare 10.46), not winAscent (which sits 0.31 high at this size).
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("Ha"), CreateStaticParagraph("Hb"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTextLineLayout[] headerLines = layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Header).ToArray();
        TestAssert.Equal(2, headerLines.Length);
        TestAssert.Equal(170.6, Math.Round(headerLines[0].BaselineY, 4));
        TestAssert.Equal(11.5833, Math.Round(headerLines[0].BaselineY - headerLines[1].BaselineY, 4));
    }

    public static void DocxStaticFooterAutoAdvanceBottomAnchorsBlock()
    {
        // Office A/B (w38 default, w39 tokened and w40 bare multi-line footers at
        // distances 36/72/54 plus w43-solo single-line bare footer, Word-COM rendered):
        // footer auto advances follow the single-times-factor law and the text-only
        // block bottom-anchors its trailing cursor at the footer distance, so this
        // two-line tokened block lands its first baseline at 33.7667 with the 11.5833
        // pitch preserved.
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("Fa"), CreateStaticParagraph("Fb"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTextLineLayout[] footerLines = layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Footer).ToArray();
        TestAssert.Equal(2, footerLines.Length);
        TestAssert.Equal(33.7667, Math.Round(footerLines[0].BaselineY, 4));
        TestAssert.Equal(11.5833, Math.Round(footerLines[0].BaselineY - footerLines[1].BaselineY, 4));
    }

    public static void DocxStaticFooterFollowerLinesUseBodyRuleOffsets()
    {
        // Office A/B (w38/w39/w40 footer probes, Word-COM rendered): footer lines use
        // body-rule offsets inside a bottom-anchored block (Ften-b to Fsix-a gaps read
        // 19.08 to 19.11 for a 18.96 body-rule prediction). FamilyWidth arithmetic
        // here: top-down first baseline 10.6, advances 11.5833 and 18.5333, then the
        // block shift of 30.1167 pins the trailing cursor at the footer distance 20.
        static DocxParagraph StaticPara(string text, double fontSize) => new(
            [new DocxTextRun(text, fontSize, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            278d / 240d,
            null,
            new DocxParagraphSpacing(null, "0", null, null, null, null, null, null, null),
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            FooterBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(StaticPara("Fa", 10d), StaticPara("Fb", 16d))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTextLineLayout[] footerLines = layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Footer).ToArray();
        TestAssert.Equal(2, footerLines.Length);
        TestAssert.Equal(40.7167, Math.Round(footerLines[0].BaselineY, 4));
        TestAssert.Equal(23.4933, Math.Round(footerLines[1].BaselineY, 4));
    }

    public static void DocxStaticHeaderAutoAdvanceScalesUniformlyWithSpacing()
    {
        // Office A/B (w36 WC re-baselines, Word-COM balloon refs): Word scales static
        // advances uniformly with the lane scale (single-x-factor times s, after-steps
        // agree to 0.03), while the layout scaled line metrics by the 0.7936 fitted
        // compromise (9.5232 here) and spacing by s. The production-plumbing mirror
        // (scaled layout measurer plus raw fallback) must advance by raw single times
        // factor times the spacing scale.
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(CreateStaticParagraph("Ha"), CreateStaticParagraph("Hb"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        var raw = new DocxTests.FamilyWidthTextMeasurer();
        var scaled = new DocxRenderer.ScaledDocxTextMeasurer(raw, 0.76d, 0.79359971328d);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, 0.76d).Create(document, scaled, CancellationToken.None, raw);
        DocxTextLineLayout[] headerLines = layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Header).ToArray();
        TestAssert.Equal(2, headerLines.Length);
        // The natural frame exposes printed coordinates: source baseline170.6
        // maps about the200pt page center at scale0.76. Its pitch is unchanged.
        TestAssert.True(headerLines.All(line => line.StaticStoryUsesPhysicalY), "The complete natural story owns its printed origin.");
        TestAssert.Equal(153.656, Math.Round(headerLines[0].BaselineY, 4));
        TestAssert.Equal(8.8033, Math.Round(headerLines[0].BaselineY - headerLines[1].BaselineY, 4));
    }

    public static void DocxStaticHeaderExplicitLineFactorFollowsSingleLineFactor()
    {
        // Office A/B (w44 explicit-factor probe, Word-COM rendered): explicit w:line
        // factors scale the single height too (Arial12 E100 pitch 13.80 vs 13.80, E115
        // pitch 15.86 vs 15.871), and explicit-rule origin follows the body baseline
        // rule (locked explicit-100 header2 inset 9.36 vs 9.40). Only exact/atLeast
        // statics keep legacy behavior (unprobed).
        static DocxParagraph StaticPara(string text) => new(
            [new DocxTextRun(text, 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            276d / 240d,
            null,
            new DocxParagraphSpacing(null, "0", null, null, null, null, "276", "auto", null),
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 10d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 20d,
            FooterDistancePoints = 20d,
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(StaticPara("Ha"), StaticPara("Hb"))
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 20d, 20d, settings, [], [], [], [new DocxParagraphElement(body)]);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTextLineLayout[] headerLines = layout.Pages[0].StaticTextLines.Where(line => line.Story?.Kind == DocxStoryKind.Header).ToArray();
        TestAssert.Equal(2, headerLines.Length);
        TestAssert.Equal(170.6d, Math.Round(headerLines[0].BaselineY, 4));
        TestAssert.Equal(11.5d, Math.Round(headerLines[0].BaselineY - headerLines[1].BaselineY, 4));
    }

    public static void DocxHeaderTrailingLinesShareDrawableLinePositions()
    {
        // RV06 header-align probe: Office centers/rights drawable header text and
        // keeps one row-end space beyond authored trailing in headers too.
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>""",
            ["_rels/.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            ["word/_rels/document.xml.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>""",
            ["word/header1.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">H trail   </w:t></w:r></w:p><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">H trail</w:t></w:r></w:p></w:hdr>""",
            ["word/document.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"""
        });
        DocxDocument document;
        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        }

        DocxTextLineLayout[] headerLines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .StaticTextLines
            .ToArray();
        DocxTextLineLayout trailLine = headerLines.Single(line => line.Text.EndsWith("   ", StringComparison.Ordinal));
        DocxTextLineLayout cleanLine = headerLines.Single(line => line.Text == "H trail");
        TestAssert.Equal("H trail    ", trailLine.Text);
        TestAssert.Equal(cleanLine.X, trailLine.X);
    }

    public static void DocxStaticHeaderFirstBaselineUsesHheaAscenderWhenLarger()
    {
        // Word 16.0 header grid (Calibri/Tahoma 10pt first baselines 746.52 vs
        // 746.04): static first baselines join the hhea-ascender opt-in (Tahoma gap
        // 0.56 matches hheaAsc 1.0005 over Calibri 0.9521). The patched synthetic
        // face pins hheaAsc at 1.1em, so the header first baseline must sit 1.6pt
        // below its legacy position.
        DocxTextRun run = new("H", 10d, null, false, false, false, null, null);
        DocxParagraph header = new([run], [], null, DocxTextAlignment.Left, null, 0d, 0d, 1d, null, DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, null);
        DocxParagraph body = DocxTests.CreateDocxLayoutParagraph("Body", 10d, 12d);
        DocxPageSettings settings = DocxPageSettings.Empty with
        {
            HeaderDistancePoints = 18d, // This control measures hhea metrics, independently of source-default distance.
            HeaderBodyElementsByType = new Dictionary<string, IReadOnlyList<DocxBodyElement>>(StringComparer.OrdinalIgnoreCase)
            {
                ["default"] = DocxTests.CreateParagraphBlocks(header)
            }
        };
        DocxDocument document = new(200d, 200d, 10d, 10d, 10d, 10d, settings, [], [], [], [new DocxParagraphElement(body)]);
        var resolver = new DocxTests.TallHheaFontResolver();
        DocxFontPlan fontPlan = DocxFontPlan.Create(document, resolver, CancellationToken.None);
        var measurer = DocxFontPlanTextMeasurer.CreateAsync(fontPlan, resolver.Resolve(new FontRequest("HheaFace")), CancellationToken.None, resolver).GetAwaiter().GetResult();
        DocxTextLineLayout[] staticLines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, measurer, CancellationToken.None)
            .Pages[0].StaticTextLines.ToArray();
        TestAssert.Equal(1, staticLines.Length);
        TestAssert.True(Math.Abs(staticLines[0].BaselineY - 171.0d) < 0.000001d, "Header first baseline must follow max hhea ascender when larger; observed baseline=" + staticLines[0].BaselineY.ToString(CultureInfo.InvariantCulture));
    }

    public static void DocxStaticHeaderFirstBaselineFollowsMaxHheaRun()
    {
        // RV05 headermix probes (Word COM references edge-headermix-cal/tah): static
        // headers follow the same max-hhea rule as body text (a direct Tahoma 12pt run
        // shifts the header baseline by 0.73); widest-by-size layout keeps both equal.
        double calBaseline = LayoutStaticHeaderBaselineMixedRun("Calibri");
        double tahBaseline = LayoutStaticHeaderBaselineMixedRun("Tahoma");
        TestAssert.True(Math.Abs((calBaseline - tahBaseline) - 0.73d) < 0.05d, "Static header baseline must follow the max-hhea run; observed shift=" + (calBaseline - tahBaseline).ToString(CultureInfo.InvariantCulture) + ".");
    }

    private sealed class MixedHheaTextMeasurer(IDocxTextMeasurer inner) : IDocxTextMeasurer, IDocxLineMetricsProvider, IDocxStaticTextMetricsProvider
    {
        public double MeasureText(DocxTextRun? run, string text, double fontSize) => inner.MeasureText(run, text, fontSize);

        public double MeasureSingleLineHeight(DocxTextRun? run, double fontSize) => inner is IDocxLineMetricsProvider lineMetrics ? lineMetrics.MeasureSingleLineHeight(run, fontSize) : fontSize;

        public double MeasureWindowsAscender(DocxTextRun? run, double fontSize) => inner is IDocxStaticTextMetricsProvider staticMetrics ? staticMetrics.MeasureWindowsAscender(run, fontSize) : fontSize;

        public double MeasureWindowsDescender(DocxTextRun? run, double fontSize) => inner is IDocxStaticTextMetricsProvider staticMetrics ? staticMetrics.MeasureWindowsDescender(run, fontSize) : fontSize * 0.2d;

        public double MeasureHheaAscender(DocxTextRun? run, double fontSize)
        {
            double em = run?.FontFamily == "Tahoma" ? 1.0005d : 0.75d;
            return em * fontSize;
        }
    }

    private static double LayoutStaticHeaderBaselineMixedRun(string midFamily)
    {
        string input = TestFixtures.WriteTempPackage(".docx", new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>""",
            ["_rels/.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>""",
            ["word/_rels/document.xml.rels"] = """<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdHeader1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>""",
            ["word/header1.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t xml:space="preserve">Hdr start words </w:t></w:r><w:r><w:rPr><w:rFonts w:ascii="FAM" w:hAnsi="FAM"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr><w:t xml:space="preserve">middle mixed words</w:t></w:r></w:p></w:hdr>""".Replace("FAM", midFamily),
            ["word/document.xml"] = """<?xml version="1.0" encoding="UTF-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdHeader1"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>"""
        });
        DocxDocument document;
        using (FileStream stream = File.OpenRead(input))
        {
            OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
            document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        }

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new MixedHheaTextMeasurer(new DocxTests.FamilyWidthTextMeasurer()), CancellationToken.None);
        return layout.Pages.Single().StaticTextLines.Single().BaselineY;
    }

    }
