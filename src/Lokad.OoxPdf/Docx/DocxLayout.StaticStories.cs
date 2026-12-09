using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    // RV06 wclong header probes (Word 16.0, h1/h5/nohdr): continued notes leave the
    // static header zone clear on continuation pages (h5 takes 22 vs 25 blind with
    // the rule below the header text; nohdr agrees 25/25). The layout runs the same
    // static machinery as the final pass, so takes and rendering agree; callers map
    // the keep-out through the first-pin shift into take space. Plain
    // document-end notes also use the selected footer's body-frame edge.
    private static DocxStaticStoryLayoutResult? LayoutContinuationStaticStory(
        DocxLayoutPage templatePage,
        int pageNumber,
        int pageCount,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        IDocxTextMeasurer? unscaledTextMeasurer,
        CancellationToken cancellationToken,
        bool header,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null)
    {
        var staticMetrics = textMeasurer as IDocxStaticTextMetricsProvider;
        IDocxTextMeasurer? storyMeasurer = staticMetrics is null ? null : textMeasurer;

        IDocxLineMetricsProvider? unscaledLineMetrics =
            (unscaledTextMeasurer as IDocxLineMetricsProvider) ?? (textMeasurer as IDocxLineMetricsProvider);
        double bodyWidth = Math.Max(1d, templatePage.Width - templatePage.MarginLeft - templatePage.MarginRight);
        string variant = GetStaticStoryVariant(templatePage.PageSettings, templatePage.GetPageNumber(pageNumber), templatePage.SectionFirstPageNumber);
        DocxSelectedStaticStory selectedStory = SelectStaticHeaderFooter(templatePage.PageSettings, header, variant);
        if (selectedStory.BodyElements.Count == 0) return null;
        DocxStaticStoryLayoutResult layout = CreatePageStaticStoryLayout(
            templatePage, selectedStory,
            templatePage.MarginLeft,
            bodyWidth,
            header ? templatePage.Height - ResolveHeaderDistance(templatePage) : ResolveFooterDistance(templatePage),
            header,
            templatePage.GetPageNumber(pageNumber),
            pageCount,
            storyMeasurer,
            staticMetrics,
            defaultTabStopPoints,
            paragraphSpacingScale,
            unscaledLineMetrics,
            cancellationToken, mathEquations, unscaledTextMeasurer);
        if (!HasVisibleStaticContent(layout))
        {
            return null;
        }

        return layout;
    }

    private static bool HasVisibleStaticContent(DocxStaticStoryLayoutResult layout)
    {
        return layout.TextLines.Count != 0 ||
            layout.InlineImages.Count != 0 ||
            layout.TableRows.Count != 0 ||
            layout.InlineTextBoxes.Count != 0;
    }

    private static double ResolveStaticHeaderContentBottom(DocxStaticStoryLayoutResult layout) =>
        HasVisibleStaticContent(layout) ? layout.EndCursorY - layout.EndPendingAfterSpacing : double.PositiveInfinity;

    private static double ResolveStaticFooterContentTop(DocxStaticStoryLayoutResult footerLayout,
        IDocxLineMetricsProvider? unscaledLineMetrics)
    {
        if (footerLayout.BodyFooterContentTop is { } top) { return top; }
        double footerContentTop = double.NegativeInfinity;
        DocxTextLineLayout? firstFooterLine = footerLayout.TextLines.FirstOrDefault();
        if (firstFooterLine?.SourceParagraph is DocxParagraph firstFooterParagraph)
        {
            if (firstFooterLine.InlineFrame is { } frame)
                footerContentTop = firstFooterLine.BaselineY + frame.BaselineInset;
            else if (firstFooterLine.Math is { } math)
            {
                footerContentTop = firstFooterLine.BaselineY + math.BaselineInset * firstFooterLine.MathScale;
            }
            else if (firstFooterLine.OccupiedLineBox is { } occupied)
            {
                footerContentTop = firstFooterLine.BaselineY + occupied.BaselineInset;
            }
            else
            {
                double firstFooterSize = GetParagraphFontSize(firstFooterParagraph);
                // Static first baselines join the hhea-ascender opt-in (Word 16.0 header
                // grid: Tahoma sits 0.56 low with hheaAsc 1.0005); providers without hhea
                // metrics keep legacy.
                double? footerHheaAscender = DocxLineMetrics.ResolveHheaAscenderPoints(firstFooterParagraph, unscaledLineMetrics);
                double firstFooterOffset = DocxLineMetrics.ResolveBodyBaselineOffset(firstFooterSize, firstFooterLine.LineHeight ?? firstFooterSize, hasExplicitLineSpacing: false, footerHheaAscender);
                if (firstFooterLine.LineHeightSource == DocxLineHeightSource.ExactLineSpacing)
                {
                    firstFooterOffset = ResolveDeclaredStaticBaselineOffset(firstFooterLine.LineHeightSource, firstFooterSize, firstFooterLine.LineHeight ?? firstFooterSize, 0d);
                }
                else if (firstFooterLine.LineHeightSource == DocxLineHeightSource.AtLeastLineSpacing &&
                    unscaledLineMetrics is IDocxStaticTextMetricsProvider footerMetrics)
                {
                    double descender = firstFooterParagraph.Runs.Select(run => footerMetrics.MeasureWindowsDescender(run, run.EffectiveProperties.FontSize)).DefaultIfEmpty(0d).Max();
                    firstFooterOffset = ResolveDeclaredStaticBaselineOffset(firstFooterLine.LineHeightSource, firstFooterSize, firstFooterLine.LineHeight ?? firstFooterSize, descender);
                }
                else if (HasNoSpacingElement(firstFooterParagraph.EffectiveProperties) && Math.Abs(firstFooterSize - 11d) < 0.000000001d)
                {
                    firstFooterOffset += UntokenedParagraphBaselineExtraPoints;
                }

                footerContentTop = firstFooterLine.BaselineY + firstFooterOffset;
            }
        }

        foreach (DocxInlineImageLayout image in footerLayout.InlineImages)
        {
            double visibleTop = image.ClipBounds is { } clip ? clip.Y + clip.Height : image.Y + image.Height;
            footerContentTop = Math.Max(footerContentTop, visibleTop);
        }

        foreach (DocxTableRowLayout row in footerLayout.TableRows)
        {
            footerContentTop = Math.Max(footerContentTop, row.Y + row.Height);
            if (!row.HasCenteredFooterTopBorder) continue;
            foreach (DocxTableCellLayout cell in row.Cells)
            {
                double width = DocxTableBorderGeometry.ResolveVisibleWidth(
                    DocxTableBorderGeometry.Find(cell.VisualCell.Borders, "top"));
                if (width > 0d)
                    footerContentTop = Math.Max(footerContentTop,
                        DocxTableBorderGeometry.ResolveTopStripTop(cell, width, centered: true));
            }
        }

        foreach (DocxInlineTextBoxLayout box in footerLayout.InlineTextBoxes)
            footerContentTop = Math.Max(footerContentTop, box.BoxTop);

        return footerContentTop;
    }

    private static DocxStaticStoryLayoutResult BindStaticSectionPageTotal(DocxStaticStoryLayoutResult layout,
        DocxLayoutPage page, int physicalPage, IReadOnlyList<DocxLayoutPage> pages, IDocxTextMeasurer measurer, CancellationToken token,
        ref Dictionary<DocxSectionLayoutProperties, (int First, int Last)>? sectionPageSpans)
    {
        if (layout is not { TextLines: [var line], InlineImages.Count: 0, InlineTextBoxes.Count: 0, TableRows.Count: 0 })
            return layout;
        var bound = BindSectionPageTotal(line, page.SectionProperties, physicalPage, pages, measurer, token, ref sectionPageSpans);
        return ReferenceEquals(bound, line) ? layout : layout with { TextLines = [bound] };
    }

    private static void BindBodySectionPageTotals(IReadOnlyList<DocxBodyElement> elements, DocxLayoutPage[] pages,
        IReadOnlyDictionary<int, DocxSectionLayoutProperties> owners, IDocxTextMeasurer measurer, CancellationToken token,
        ref Dictionary<DocxSectionLayoutProperties, (int First, int Last)>? sectionPageSpans)
    {
        for (int pageIndex = 0; pageIndex < pages.Length; pageIndex++)
        {
            var page = pages[pageIndex];
            DocxLayoutItem[]? items = null;
            for (int i = 0; i < page.Items.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                if (page.Items[i] is not DocxTextLineLayout { SourceBlockIndex: int block, SourceParagraph: not null } line ||
                    !owners.TryGetValue(block, out var owner) ||
                    elements[block] is not DocxParagraphElement source || !ReferenceEquals(line.SourceParagraph, source.Paragraph))
                    continue;

                var bound = BindSectionPageTotal(line, owner, pageIndex + 1, pages, measurer, token, ref sectionPageSpans);
                if (!ReferenceEquals(bound, line))
                    (items ??= page.Items.ToArray())[i] = bound;
            }
            if (items is not null)
                pages[pageIndex] = page with { Items = items };
        }
    }

    private static DocxTextLineLayout BindSectionPageTotal(DocxTextLineLayout line,
        DocxSectionLayoutProperties owner, int physicalPage, IReadOnlyList<DocxLayoutPage> pages, IDocxTextMeasurer measurer,
        CancellationToken token, ref Dictionary<DocxSectionLayoutProperties, (int First, int Last)>? sectionPageSpans)
    {
        if (line.SourceParagraph is not { FieldReferences.Count: > 0, Shading: null, Hyperlinks.Count: 0, Revisions.Count: 0,
                BookmarkAnchors.Count: 0, CommentRanges.Count: 0, ListLabel: null, InlineReferences.Count: 0 } paragraph ||
            line.Segments.Count == 0)
            return line;

        var field = paragraph.FieldReferences.FirstOrDefault(static reference => reference.CanUpdateSectionPages);
        if (field is null || (uint)field.TextRunIndex >= (uint)paragraph.Runs.Count)
            return line;

        var run = paragraph.Runs[field.TextRunIndex];
        string saved = run.Text;
        if (saved.Length == 0 || saved.AsSpan().IndexOfAnyExceptInRange('0', '9') >= 0)
            return line;

        int index = line.Segments.Count - 1;
        int fieldOffset = line.Text.Length - saved.Length;
        var terminal = line.Segments[index];
        if (!ReferenceEquals(terminal.StyleRun, run) || terminal.Text != saved ||
            !line.Text.EndsWith(saved, StringComparison.Ordinal))
        {
            index = -1;
            int offset = 0;
            for (int i = 0; i < line.Segments.Count; i++)
            {
                var part = line.Segments[i];
                if (part.Text.Length > line.Text.Length - offset ||
                    !line.Text.AsSpan(offset, part.Text.Length).SequenceEqual(part.Text)) return line;
                if (ReferenceEquals(part.StyleRun, run))
                {
                    if (index >= 0 || part.Text != saved) return line;
                    index = i;
                    fieldOffset = offset;
                }
                offset += part.Text.Length;
            }
            if (index < 0 || offset != line.Text.Length) return line;
        }

        sectionPageSpans ??= MeasureSectionPageSpans(pages, token);
        if (!sectionPageSpans.TryGetValue(owner, out var span) || physicalPage < span.First || physicalPage > span.Last)
            return line;

        string total = (span.Last - span.First + 1).ToString(CultureInfo.InvariantCulture);
        var segment = line.Segments[index];
        double size = segment.FontSize ?? line.FontSize;
        if (total == saved || total.Length != saved.Length || segment.FallbackFace is not null ||
            !measurer.HasPrimaryGlyphCoverage(run, saved) || !measurer.HasPrimaryGlyphCoverage(run, total) ||
            measurer.MeasureText(run, saved, size) != measurer.MeasureText(run, total, size))
            return line;

        // Only a complete, equal-advance number can take the measured slot.
        // Leave the original run intact for source formatting and references.
        var segments = line.Segments.ToArray();
        segments[index] = segment with { Text = total };
        return line with
        {
            Segments = segments,
            Text = string.Concat(line.Text.AsSpan(0, fieldOffset), total, line.Text.AsSpan(fieldOffset + saved.Length))
        };
    }

    private static Dictionary<DocxSectionLayoutProperties, (int First, int Last)> MeasureSectionPageSpans(
        IReadOnlyList<DocxLayoutPage> pages, CancellationToken token)
    {
        var spans = new Dictionary<DocxSectionLayoutProperties, (int First, int Last)>(ReferenceEqualityComparer.Instance);
        for (int index = 0; index < pages.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var page = pages[index];
            int physical = index + 1;
            int first = page.SectionFirstPageNumber;
            if (page.IsSectionParityFiller || page.PlacedRelatedStories.Count != 0 ||
                first <= 0 || first > physical)
                return [];

            if (spans.TryGetValue(page.SectionProperties, out var span))
            {
                if (span.First != first || span.Last != physical - 1) return [];
            }
            // A continuous section can begin on the same physical page as
            // the outgoing section. That page still contributes to its total.
            else if (first < physical && (first != physical - 1 || page.SectionProperties.BreakTypeValue != "continuous"))
                return [];

            spans[page.SectionProperties] = (first, physical);
        }
        return spans;
    }

    private static (IReadOnlyList<DocxLayoutPage> Pages, IReadOnlyList<DocxFloatingDrawingLayout> Drawings,
        IReadOnlyDictionary<int, double> HeaderContentBottomByPage, IReadOnlyDictionary<int, double> FooterContentTopByPage) AddStaticContent(
        IReadOnlyList<DocxLayoutPage> pages, int pageCount,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        IDocxTextMeasurer? unscaledTextMeasurer,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null,
        IReadOnlyDictionary<(int Page, bool Header), DocxStaticStoryLayoutResult>? positionedStories = null,
        bool allowClearBodyFooterFramePaint = false,
        Dictionary<DocxSectionLayoutProperties, (int First, int Last)>? sectionPageSpans = null)
    {
        var drawings = new List<DocxFloatingDrawingLayout>();
        var staticMetrics = textMeasurer as IDocxStaticTextMetricsProvider;
        IDocxTextMeasurer? storyMeasurer = staticMetrics is null ? null : textMeasurer;

        IDocxLineMetricsProvider? unscaledLineMetrics =
            (unscaledTextMeasurer as IDocxLineMetricsProvider) ?? (textMeasurer as IDocxLineMetricsProvider);

        var pagesWithStaticText = new DocxLayoutPage[pages.Count];
        var headerBottomCursors = new double[pages.Count];
        var footerTopEdges = new double[pages.Count];
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxLayoutPage page = pages[pageIndex];
            if (page.IsBlankParityPage)
            {
                pagesWithStaticText[pageIndex] = page;
                headerBottomCursors[pageIndex] = double.PositiveInfinity;
                footerTopEdges[pageIndex] = double.NegativeInfinity;
                continue;
            }
            var pageNumber = page.GetPageNumber(pageIndex + 1);
            double bodyWidth = Math.Max(1d, page.Width - page.MarginLeft - page.MarginRight);
            string variant = GetStaticStoryVariant(page.PageSettings, pageNumber, page.SectionFirstPageNumber);
            var selectedHeader = SelectStaticHeaderFooter(page.PageSettings, header: true, variant);
            var selectedFooter = SelectStaticHeaderFooter(page.PageSettings, header: false, variant);
            var headerDrawings = SelectStaticHeaderFooterDrawings(page.PageSettings, header: true, variant);
            var footerDrawings = SelectStaticHeaderFooterDrawings(page.PageSettings, header: false, variant);
            var positionedHeader = positionedStories?.GetValueOrDefault((pageIndex + 1, true));
            DocxStaticStoryLayoutResult headerLayout = positionedHeader ??
                CreatePageStaticStoryLayout(
                    page, selectedHeader,
                    page.MarginLeft,
                    bodyWidth,
                    page.Height - ResolveHeaderDistance(page),
                    true,
                    pageNumber,
                    pageCount,
                    storyMeasurer,
                    staticMetrics,
                    defaultTabStopPoints,
                    paragraphSpacingScale,
                    unscaledLineMetrics,
                    cancellationToken, mathEquations, unscaledTextMeasurer);
            DocxStaticStoryLayoutResult footerLayout = positionedStories?.GetValueOrDefault((pageIndex + 1, false)) ??
                CreatePageStaticStoryLayout(
                    page, selectedFooter,
                    page.MarginLeft,
                    bodyWidth,
                    ResolveFooterDistance(page),
                    false,
                    pageNumber,
                    pageCount,
                    storyMeasurer,
                    staticMetrics,
                    defaultTabStopPoints,
                    paragraphSpacingScale,
                    unscaledLineMetrics,
                    cancellationToken, mathEquations, unscaledTextMeasurer,
                    allowClearBodyFooterFramePaint: allowClearBodyFooterFramePaint && paragraphSpacingScale == 1d &&
                    headerDrawings.Drawings.Count == 0 && footerDrawings.Drawings.Count == 0 &&
                    !HasVisibleStaticContent(headerLayout) && page.PlacedRelatedStories.Count == 0);
            if (storyMeasurer is not null && paragraphSpacingScale == 1d)
            {
                if (headerDrawings.Drawings.Count == 0)
                    headerLayout = BindStaticSectionPageTotal(headerLayout, page, pageIndex + 1, pages, storyMeasurer, cancellationToken, ref sectionPageSpans);
                if (footerDrawings.Drawings.Count == 0)
                    footerLayout = BindStaticSectionPageTotal(footerLayout, page, pageIndex + 1, pages, storyMeasurer, cancellationToken, ref sectionPageSpans);
            }
            // Stories that laid out no visible content (absent headers, empty selections)
            // displace nothing: their untouched start cursor sits inside the header zone,
            // which would otherwise read as overflow whenever the header distance is
            // smaller than the top margin (table-fragment regression 2026-09-08: empty
            // headers on a 100pt page displaced body by 8).
            headerBottomCursors[pageIndex] = ResolveStaticHeaderContentBottom(headerLayout);
            // The footer's occupied edge bounds the body frame from below.
            // Text uses the first line's top under the body baseline rule.
            double footerContentTop = ResolveStaticFooterContentTop(footerLayout, unscaledLineMetrics);

            footerTopEdges[pageIndex] = footerContentTop;
            var headerLines = headerLayout.TextLines;
            if (paragraphSpacingScale == 1d && positionedHeader is null && headerDrawings.Drawings.Count == 0 &&
                selectedHeader.BodyElements is [DocxParagraphElement { Paragraph: var paragraph }])
                headerLines = PlaceFittingHeaderBottomBorder(page, paragraph, bodyWidth, headerLayout);
            pagesWithStaticText[pageIndex] = page with
            {
                StaticTextLines = headerLines.Concat(footerLayout.TextLines).ToArray(),
                StaticInlineImages = headerLayout.InlineImages.Concat(footerLayout.InlineImages).ToArray(),
                StaticTableRows = headerLayout.TableRows.Concat(footerLayout.TableRows).ToArray(),
                StaticInlineTextBoxes = headerLayout.InlineTextBoxes.Concat(footerLayout.InlineTextBoxes).ToArray(),
                StaticFooterFrameTop = footerLayout.PhysicalFooterFrameTop
            };
            DocxAnchorReferenceFrame? headerMarginFrame = null;
            // A static drawing already owns a physical page, but margin anchors
            // do not carry a paragraph owner. Keep table and other header owners
            // on their existing placement until their bounds are qualified.
            if (paragraphSpacingScale == 1d && headerDrawings.Drawings.Count > 0 &&
                selectedHeader.BodyElements.Count > 0 &&
                selectedHeader.BodyElements.All(element => element is DocxParagraphElement))
            {
                double headerDisplacement = page.BodyHeaderDisplacement(headerBottomCursors[pageIndex]);
                double footerDisplacement = page.BodyFooterDisplacement(footerContentTop);
                double bodyTop = page.Height - page.MarginTop - headerDisplacement;
                double bodyBottom = page.MarginBottom + footerDisplacement;
                if ((headerDisplacement > 0d || footerDisplacement > 0d) &&
                    bodyTop <= page.Height && bodyBottom >= 0d && bodyTop > bodyBottom)
                    headerMarginFrame = new(bodyTop, bodyBottom);
            }
            AddDrawings(pagesWithStaticText[pageIndex], pageIndex, true, headerDrawings, headerLayout, headerMarginFrame);
            AddDrawings(pagesWithStaticText[pageIndex], pageIndex, false, footerDrawings, footerLayout);
        }

        var headerContentBottomByPage = new Dictionary<int, double>();
        var footerContentTopByPage = new Dictionary<int, double>();
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++)
        {
            headerContentBottomByPage[pageIndex] = headerBottomCursors[pageIndex];
            footerContentTopByPage[pageIndex] = footerTopEdges[pageIndex];
        }

        return (pagesWithStaticText, drawings, headerContentBottomByPage, footerContentTopByPage);

        void AddDrawings(DocxLayoutPage page, int pageIndex, bool isHeader, DocxSelectedStaticDrawings selected,
            DocxStaticStoryLayoutResult? placedStory, DocxAnchorReferenceFrame? headerMarginFrame = null) =>
            drawings.AddRange(CreateStaticFloatingDrawingLayouts(
                selected, DocxStoryId.HeaderOrFooter(isHeader, selected.VariantType), page, pageIndex, pageCount,
                textMeasurer, defaultTabStopPoints, paragraphSpacingScale, cancellationToken, placedStory, unscaledTextMeasurer, mathEquations,
                headerMarginFrame));
    }

    private static IReadOnlyList<DocxTextLineLayout> PlaceFittingHeaderBottomBorder(DocxLayoutPage page,
        DocxParagraph paragraph, double width, DocxStaticStoryLayoutResult header)
    {
        if (paragraph is not { BottomBorder: { Edge.Value: "single" } border, StaticPageFrame: null,
                Shading: null, PropertyRevision: null, DrawingOwners.Count: 0, InlineReferences.Count: 0 } ||
            header is not { TextLines: [var line], InlineImages.Count: 0, TableRows.Count: 0, InlineTextBoxes.Count: 0,
                DetachedHeaderFrame: null, PhysicalHeaderFrameBottom: null } ||
            !ReferenceEquals(line.SourceParagraph, paragraph) || line.UsesHeaderMarginTab ||
            line.LineHeightSource != DocxLineHeightSource.StaticWindowsExtents || string.IsNullOrWhiteSpace(line.Text) ||
            !DocxPlainBodyFrame.HasPlainTextContent(paragraph, requireSimpleScript: false)) return header.TextLines;

        // The Word portrait and landscape controls keep the rule entirely in
        // the header margin. Leave the measured story reserve alone when the
        // entire authored band clears the body, even if its paint is thinner.
        double slotBottom = header.EndCursorY;
        if (slotBottom - border.SpacePoints - DocxTableBorderGeometry.ResolveNominalWidth(border.Edge) < page.Height - page.MarginTop)
            return header.TextLines;
        return [line with { ParagraphBottomBorderFrame = CreateParagraphBottomBorderFrame(paragraph, border,
            page.MarginLeft, width, line.X, slotBottom - line.BaselineY) }];
    }

    private static DocxStaticStoryLayoutResult CreateStaticStoryLayout(
        DocxSelectedStaticStory story,
        double x,
        double width,
        double startY,
        bool isHeader,
        DocxPageNumber pageNumber,
        int pageCount,
        IDocxTextMeasurer? textMeasurer,
        IDocxStaticTextMetricsProvider? staticMetrics,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        IDocxLineMetricsProvider? unscaledLineMetrics,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null,
        bool measureStaticWrap = false, bool allowHeaderMarginTab = false, bool allowCenteredFooterTopBorder = true,
        double? tabbedPicturePaperRight = null, DocxLayoutPage? unscaledStaticPage = null,
        bool anchorFooterToBottom = true,
        IReadOnlyDictionary<int, (DocxTableLayoutFrame Frame, double Top)>? positionedTables = null,
        bool allowClearBodyFooterFramePaint = false)
    {
        if (!isHeader && unscaledStaticPage is { } measuredFooterPage && story.BodyElements is
            [DocxParagraphElement { Paragraph.StaticPageFrame: { WrapKind: not DocxFloatingWrapKind.None } frame } floating,
             DocxParagraphElement { Paragraph.StaticPageFrame: null } ordinary] &&
            PlaceWrappedFooterPageFrame(measuredFooterPage, frame, floating, ordinary) is { } wrappedFooter)
            return wrappedFooter;

        List<DocxTextLineLayout>? footerFrameLines = null;
        (DocxTextLineLayout Line, PdfRectangle Viewport)? detachedHeaderFrame = null;
        List<DocxOccupiedLineBox>? staticWrapLineBoxes = measureStaticWrap ? [] : null;
        var lines = new List<DocxTextLineLayout>();
        var images = new List<DocxInlineImageLayout>();
        var tableRows = new List<DocxTableRowLayout>();
        List<DocxTableRowLayout>? positionedRows = null;
        var boxes = new List<DocxInlineTextBoxLayout>();
        Dictionary<DocxParagraphDrawingOwner, DocxPlacedDrawingAnchor>? drawingAnchors = null;
        double cursorY = startY;
        double pendingSpacingAfter = 0d;
        DocxParagraph? previousParagraph = null;
        double? firstStaticLineBaselineOffset = null;
        int paragraphIndex = 0;
        int tableIndex = 0;
        for (int elementIndex = 0; elementIndex < story.BodyElements.Count; elementIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (story.BodyElements[elementIndex] is DocxTableElement tableElement)
            {
                if (positionedTables?.TryGetValue(elementIndex, out var positioned) == true)
                {
                    AppendCompleteTableRows((positionedRows ??= []).Add, null, tableElement.Table, positioned.Frame, positioned.Top,
                        DocxStoryId.HeaderOrFooter(isHeader, story.VariantType), textMeasurer, defaultTabStopPoints,
                        paragraphSpacingScale, pageNumber, pageCount, cancellationToken);
                    tableIndex++;
                    continue;
                }

                cursorY -= pendingSpacingAfter;
                pendingSpacingAfter = 0d;
                previousParagraph = null;
                firstStaticLineBaselineOffset = null;
                cursorY = AppendUnpagedStoryTable(tableRows, tableElement.Table, tableIndex++, elementIndex, x, width, cursorY,
                    DocxStoryId.HeaderOrFooter(isHeader, story.VariantType), textMeasurer, defaultTabStopPoints,
                    paragraphSpacingScale, pageNumber, pageCount, mathEquations, anchorAuthoredCellText: false, cancellationToken,
                    allowCenteredFooterTopBorder: !isHeader && paragraphSpacingScale == 1d && allowCenteredFooterTopBorder);

                continue;
            }

            if (story.BodyElements[elementIndex] is not DocxParagraphElement paragraphElement)
            {
                pendingSpacingAfter = 0d;
                previousParagraph = null;
                firstStaticLineBaselineOffset = null;
                continue;
            }

            DocxParagraph paragraph = paragraphElement.Paragraph;
            if (unscaledStaticPage is { } staticPage && paragraph.StaticPageFrame is { } pageFrame &&
                (isHeader ? elementIndex == 0 && pageFrame.WrapKind == DocxFloatingWrapKind.Square :
                    pageFrame.WrapKind == DocxFloatingWrapKind.None) &&
                ResolveStaticFrameTop(staticPage, pageFrame) is { } positionedTop &&
                MeasureStaticPageFrame(staticPage, pageFrame, paragraphElement, positionedTop) is { } placedFrame)
            {
                var line = placedFrame.Line with { SourceParagraphIndex = paragraphIndex++ };
                if (isHeader)
                    detachedHeaderFrame = (line, placedFrame.Viewport);
                else
                    (footerFrameLines ??= []).Add(line);
                continue;
            }

            // Automatic lines use the shared same-style spacing rule. Keep the
            // established fallback for explicit line boxes and page starts.
            bool useContextualContributions = previousParagraph is { PageBreakBefore: false } &&
                !paragraph.PageBreakBefore && DocxPlainBodyFrame.HasAutomaticLineFlow(previousParagraph) &&
                DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph);
            DocxParagraphSpacingProfile spacingProfile = ResolveParagraphSpacingProfile(previousParagraph, paragraph,
                pendingSpacingAfter, paragraphSpacingScale, resolveContextualContributions: useContextualContributions,
                allowSourceAffinedImages: true, atFrameStart: elementIndex == 0);
            cursorY -= spacingProfile.AppliedBeforeSpacing;
            pendingSpacingAfter = 0d;
            double paragraphTop = cursorY;
            if (TryGetStandaloneMath(paragraph, width, paragraphSpacingScale, mathEquations, out var math))
            {
                lines.Add(CreateStandaloneMathLine(paragraph, math, x, width, cursorY,
                    paragraphSpacingScale, paragraphIndex, spacingProfile, HasFollowingParagraphShading(story.BodyElements, elementIndex),
                    ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile)) with
                {
                    Story = DocxStoryId.HeaderOrFooter(isHeader, story.VariantType),
                    SingleLineHeight = math.LineHeight
                });
                cursorY -= math.LineHeight * paragraphSpacingScale;
                RecordDrawingAnchor();
                pendingSpacingAfter = spacingProfile.ParagraphAfterSpacing;
                previousParagraph = paragraph;
                paragraphIndex++;
                continue;
            }
            bool pictureOnly = DocxPlainBodyFrame.IsPlainPictureOnlyParagraph(paragraph);
            // Legacy unpositioned objects keep their block fallback. Parsed
            // pictures have source positions for the shared ordered path.
            bool sourcePictures = paragraph.Images.Count != 0 && paragraph.Images.All(image => image.SourceRunIndex >= 0);
            var headerTabParagraph = allowHeaderMarginTab && textMeasurer is not null
                ? TryResolveHeaderMarginTab(paragraph, width, paragraphSpacingScale) : null;
            bool sourceControls = (headerTabParagraph ?? paragraph).Runs.Any(run => !run.EffectiveProperties.Hidden &&
                (run.Text.Contains('\t') || run.Text.Contains('\n')));
            bool hasVisibleText = paragraph.Runs.Any(run => run.Text.Length != 0 && !run.EffectiveProperties.Hidden);
            bool needsInlineFrame = hasVisibleText && (sourceControls ||
                GetParagraphFirstLineIndentOffset(paragraph, paragraphSpacingScale) != 0d ||
                GetParagraphTextStartOffset(paragraph, paragraphSpacingScale) != 0d ||
                GetParagraphRightInset(paragraph, paragraphSpacingScale) != 0d);
            if (HasFontlessMediaComposition(paragraph) && textMeasurer is null ||
                textMeasurer is not null &&
                (paragraph.Equations.Count != 0 || paragraph.ListLabel is not null && paragraph.Images.Count == 0 ||
                 paragraph.InlineTextBoxes.Count != 0 || needsInlineFrame ||
                 sourcePictures && (!pictureOnly || unscaledLineMetrics is not null)))
            {
                double size = GetParagraphFontSize(paragraph);
                var profile = ResolveLineHeightProfile(paragraph, size, textMeasurer);
                var metricRun = DocxLineMetrics.GetMetricRuns(paragraph).FirstOrDefault() ?? (pictureOnly ? paragraph.ParagraphMarkRun : null);
                double sourceHeight = unscaledLineMetrics?.MeasureSingleLineHeight(metricRun, size)
                    ?? profile.SingleLineHeight ?? profile.LineHeight;
                double factor = paragraph.LineSpacingFactor;
                // Without glyphs, the paragraph-mark strut owns the whole line
                // above the picture baseline. The shared fragment frame takes
                // the larger of that strut and each picture's occupied height.
                double sourceInset = pictureOnly ? sourceHeight * factor : DocxLineMetrics.ResolveBodyBaselineOffset(size, sourceHeight * factor, false,
                    DocxLineMetrics.ResolveHheaAscenderPoints(paragraph, unscaledLineMetrics));
                double firstInset = GetParagraphFirstLineTextStartOffset(paragraph, size, textMeasurer, paragraphSpacingScale, defaultTabStopPoints);
                double nextInset = GetParagraphTextStartOffset(paragraph, paragraphSpacingScale);
                double rightInset = GetParagraphRightInset(paragraph, paragraphSpacingScale);
                if (TryMeasureOrderedInlineContent(headerTabParagraph ?? paragraph, mathEquations, textMeasurer, size,
                    Math.Max(1d, width - firstInset - rightInset), Math.Max(1d, width - nextInset - rightInset),
                    sourceInset * paragraphSpacingScale, sourceHeight * factor * paragraphSpacingScale,
                    paragraphSpacingScale, cancellationToken, out var measured, defaultTabStopPoints: defaultTabStopPoints,
                    pageNumber: pageNumber, pageCount: pageCount, allowStaticFallback: true, bindDrawingPositions: true,
                    inlinePicturePositionFlow: measureStaticWrap
                        ? DocxInlinePicturePositionFlow.Disabled : DocxInlinePicturePositionFlow.Automatic,
                    tabbedPicturePhysicalWidth: tabbedPicturePaperRight - x - nextInset) &&
                    (headerTabParagraph is null || measured is [{ EndsInAlignedTabField: true, Advance: var advance }] &&
                        (paragraph.HeaderMarginTab?.Alignment == "center" || Math.Abs(advance - width) <= LineFitRoundoff)))
                {
                    for (int index = 0; index < measured.Count; index++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var line = measured[index];
                        double inset = index == 0 ? firstInset : nextInset;
                        double available = Math.Max(1d, width - inset - rightInset);
                        double align = ResolveOrderedInlineAlignment(line, paragraph.Alignment, available);
                        var placed = PlaceOrderedInlineLine(paragraph, line, x + inset + align, x, cursorY,
                            size, paragraphSpacingScale, pageNumber.Physical, null, paragraphIndex, index,
                            DocxStoryId.HeaderOrFooter(isHeader, story.VariantType), cancellationToken);
                        lines.Add(placed.Line with { SingleLineHeight = sourceHeight, UsesHeaderMarginTab = headerTabParagraph is not null,
                            ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, HasFollowingParagraphShading(story.BodyElements, elementIndex), x, width, placed.Line.X,
                                line.BaselineInset, line.OccupiedHeight, paragraphSpacingScale,
                                index == measured.Count - 1 ? spacingProfile.ParagraphAfterSpacing : 0d,
                                index == 0 ? ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile) : 0d),
                            AppliedBeforeSpacing = index == 0 ? spacingProfile.AppliedBeforeSpacing : 0d,
                            ParagraphAfterSpacing = index == measured.Count - 1 ? spacingProfile.ParagraphAfterSpacing : 0d });
                        images.AddRange(placed.Images.Select(image =>
                            DocxPlainBodyFrame.HasFixedLineFlow(paragraph) && image.Height > line.BaselineInset
                                ? image.WithBaselineClip(line.BaselineInset) : image));
                        boxes.AddRange(placed.TextBoxes);
                        cursorY -= line.OccupiedHeight;
                    }
                    pendingSpacingAfter = spacingProfile.ParagraphAfterSpacing;
                    previousParagraph = paragraph;
                    paragraphIndex++;
                    RecordDrawingAnchor();
                    continue;
                }
            }
            DocxTextSpan[] spans = textMeasurer is null ? [] : CreateTextSpans(paragraph.Runs, pageNumber, pageCount);
            int sourceLineIndex = 0;
            var placedStaticImages = new List<DocxInlineImage>();
            if (textMeasurer is not null && staticMetrics is not null && spans.Length != 0)
            {
                // Token admission is shared with flowing/ordered inline content;
                // the static story still owns its metrics, placement and alignment.
                DocxWrappedTextLine[] staticLines = WrapTextLines(spans, width, width,
                    GetParagraphFontSize(paragraph), textMeasurer, paragraph.EffectiveProperties.TabStops,
                    defaultTabStopPoints, ShouldAllowCharacterLevelWordWrap(paragraph), pageNumber,
                    cancellationToken, ResolveInlineImageWrapWidths(paragraph, spans), sourceParagraph: paragraph).ToArray();
                // RV05: ordered inline atoms (static header/footer path). Affined images in
                // text-mixed paragraphs attach to wrapped lines at run position.
                DocxMidLinePlan? staticMidLinePlan = CreateStaticMidLinePlan(paragraph, spans, staticLines, width, isHeader, staticMetrics, unscaledLineMetrics, paragraphSpacingScale, cancellationToken);
                var drawingPositions = ProjectDrawingTextPositions(paragraph, spans, cancellationToken);
                int nextDrawingPosition = 0;
                for (int staticLineIndex = 0; staticLineIndex < staticLines.Length; staticLineIndex++)
                {
                    DocxWrappedTextLine line = staticLines[staticLineIndex];
                    cancellationToken.ThrowIfCancellationRequested();
                    int nextLineStart = staticLineIndex + 1 < staticLines.Length
                        ? staticLines[staticLineIndex + 1].SourceTextStart : int.MaxValue;
                    if (line.Spans.Count == 0)
                    {
                        // The legacy static path has no placed frame for an
                        // empty line, so its anchors cannot attach to later ink.
                        while (nextDrawingPosition < drawingPositions.Count &&
                            drawingPositions[nextDrawingPosition].Offset < nextLineStart)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            nextDrawingPosition++;
                        }
                        continue;
                    }

                    double lineImageWidth = staticMidLinePlan?.LineImageWidths[staticLineIndex] ?? 0d;
                    double lineWidth = MeasureStaticTextSpans(line.Spans, textMeasurer) + lineImageWidth;
                    // RV06 header-align probe: Office centers/rights drawable header and
                    // footer text too, letting trailing spaces overflow past the edge.
                    double lineAlignWidth = paragraph.EffectiveProperties.Alignment is DocxTextAlignment.Center or DocxTextAlignment.Right or DocxTextAlignment.Justified
                        ? MeasureStaticTextSpans(SliceTextSpans(line.Spans, 0, FindDrawableTextLength(line.Spans)), textMeasurer) + lineImageWidth
                        : lineWidth;
                    double lineX = GetAlignedStaticLineX(x, width, lineAlignWidth, paragraph.EffectiveProperties.Alignment);
                    // RV05 calibration (Word 16.0): image top pins to the natural line top.
                    double extraAbove = IsExactLineSpacing(paragraph.EffectiveProperties) ? 0d : (staticMidLinePlan?.ShiftAboveHeights[staticLineIndex] ?? 0d);
                    cursorY -= extraAbove;

                    double ascender = line.Spans.Max(span => staticMetrics.MeasureWindowsAscender(span.StyleRun, span.StyleRun.EffectiveProperties.FontSize));
                    double descender = line.Spans.Max(span => staticMetrics.MeasureWindowsDescender(span.StyleRun, span.StyleRun.EffectiveProperties.FontSize));
                    DocxEffectiveParagraphProperties staticEffective = paragraph.EffectiveProperties;
                    double staticFontSize = GetParagraphFontSize(paragraph);
                    double staticLineHeight = ascender + descender;
                    double staticBaselineY = isHeader ? cursorY - ascender : cursorY + descender;
                    double? staticSingleLineHeight = null;
                    DocxOccupiedLineBox? staticOccupiedLineBox = null;
                    DocxLineHeightSource staticLineHeightSource = DocxLineHeightSource.StaticWindowsExtents;
                    if (unscaledLineMetrics is not null &&
                        staticEffective.LineSpacingPoints is null)
                    {
                        // Office A/B (w37-staticfree/w38-footer-free/w43-solo Final-mode
                        // probes at s=1 plus w36 WC balloon re-baselines, the w39 bare-11
                        // header probe, the w44 explicit-factor probe, and locked
                        // header2/footer2, all Word-COM rendered): static lineHeight is
                        // single-height times the spacing factor whenever no exact or
                        // atLeast height is pinned (auto Arial10 pitch 13.32 vs 13.321,
                        // explicit-100 Arial12 pitch 13.80 vs 13.80, explicit-115 pitch
                        // 15.86 vs 15.871, all 16 within 0.08), not windows extents; Word
                        // scales static advances uniformly with the lane scale
                        // (after-steps agree to 0.03), not the 0.7936 line-metric
                        // compromise, so the raw single height advances by the spacing
                        // scale here. Origin follows the body baseline rule including the
                        // bare-11 bump (w39 header inset 10.44 vs body-bare 10.46, locked
                        // explicit-100 header2 inset 9.36 vs 9.40); exact/atLeast statics
                        // keep legacy behavior (unprobed).
                        double rawSingleLineHeight = unscaledLineMetrics.MeasureSingleLineHeight(DocxLineMetrics.GetMetricRuns(paragraph).FirstOrDefault(), staticFontSize);
                        double staticAutoFactor = paragraph.LineSpacingFactor;
                        double staticDesignLineHeight = rawSingleLineHeight * staticAutoFactor;
                        staticSingleLineHeight = rawSingleLineHeight;
                        staticLineHeight = staticDesignLineHeight * paragraphSpacingScale;
                        double? staticHheaAscender = DocxLineMetrics.ResolveHheaAscenderPoints(paragraph, unscaledLineMetrics);
                        double staticBaselineOffset = DocxLineMetrics.ResolveBodyBaselineOffset(staticFontSize, staticDesignLineHeight, hasExplicitLineSpacing: false, staticHheaAscender);
                        if (HasNoSpacingElement(staticEffective) && Math.Abs(staticFontSize - 11d) < 0.000000001d)
                        {
                            staticBaselineOffset += UntokenedParagraphBaselineExtraPoints;
                        }

                        // RV06 pagination probe (edge-mixedstory-wc, Word 16.0): under a
                        // word-compatible print scale, Office scales whole pitches
                        // including the font-size offset transition. Each line
                        // corrects against the story-block-first offset; same-size
                        // lines self-zero and scale 1.0 keeps legacy exactly.
                        double rawStaticBaselineOffset = staticBaselineOffset;
                        firstStaticLineBaselineOffset ??= rawStaticBaselineOffset;
                        if (firstStaticLineBaselineOffset is { } firstStaticOffset)
                        {
                            staticBaselineOffset -= (staticBaselineOffset - firstStaticOffset) * (1d - paragraphSpacingScale);
                        }

                        staticBaselineY = cursorY - staticBaselineOffset;
                    }
                    else if (unscaledLineMetrics is not null && staticEffective.LineSpacingPoints is > 0d)
                    {
                        DocxLineHeightProfile profile = ResolveLineHeightProfile(paragraph, staticFontSize, textMeasurer, selectMaxAcrossRuns: true);
                        staticLineHeight = profile.LineHeight * paragraphSpacingScale;
                        staticSingleLineHeight = profile.SingleLineHeight;
                        staticLineHeightSource = profile.Source;
                        double declaredDescender = profile.Source == DocxLineHeightSource.AtLeastLineSpacing
                            ? line.Spans.Max(span => MeasureStaticMinimumDescender(span.StyleRun, staticMetrics)) : descender;
                        double baselineOffset = ResolveDeclaredStaticBaselineOffset(profile.Source, staticFontSize, profile.LineHeight, declaredDescender);
                        staticBaselineY = cursorY - baselineOffset;
                        if (profile.Source == DocxLineHeightSource.AtLeastLineSpacing &&
                            double.IsFinite(staticLineHeight) && staticLineHeight > 0d &&
                            double.IsFinite(baselineOffset) && baselineOffset >= 0d && baselineOffset <= staticLineHeight)
                            staticOccupiedLineBox = new(staticLineHeight, baselineOffset);
                    }
                    bool justifyLine = ShouldJustifyTextLine(paragraph.EffectiveProperties.Alignment,
                        staticLineIndex == staticLines.Length - 1, lineAlignWidth, width, line.Spans);
                    IReadOnlyList<DocxTextSegmentLayout> segments = justifyLine
                        ? CreateJustifiedTextSegments(line.Spans, lineX, lineAlignWidth - lineImageWidth, width,
                            lineImageWidth, staticFontSize, textMeasurer, [], defaultTabStopPoints * paragraphSpacingScale)
                        : CreateStaticTextSegments(line.Spans, lineX, textMeasurer);
                    if (justifyLine) lineWidth = width;
                    IReadOnlyList<DocxTextSegmentLayout> emissionSegments = segments;
                    if (staticMidLinePlan is not null && staticMidLinePlan.ImagesByLine[staticLineIndex].Count != 0)
                    {
                        var imageShifts = new List<(double BoundaryX, double Shift)>();
                        foreach (DocxMidLineImage placed in staticMidLinePlan.ImagesByLine[staticLineIndex])
                        {
                            double shiftBeforeWidth = MeasureStaticTextSpans(SliceTextSpans(line.Spans, 0, placed.LineCharOffset), textMeasurer);
                            imageShifts.Add((shiftBeforeWidth, placed.Width));
                        }

                        emissionSegments = ShiftSegmentsPastMidLineImages(segments, line.Spans, paragraph, sourceLineIndex == 0, lineX, imageShifts);
                    }
                    staticWrapLineBoxes?.Add(new(staticLineHeight, cursorY - staticBaselineY));
                    lines.Add(new DocxTextLineLayout(
                        line.Text,
                        line.Spans[0].StyleRun,
                        line.Spans.Max(span => span.StyleRun.EffectiveProperties.FontSize),
                        lineX,
                        staticBaselineY,
                        lineWidth,
                        emissionSegments,
                        LineHeight: staticLineHeight,
                        AppliedBeforeSpacing: sourceLineIndex == 0 ? spacingProfile.AppliedBeforeSpacing : 0d,
                        IsFirstParagraphLine: sourceLineIndex == 0,
                        SourceLineIndex: sourceLineIndex,
                        PendingAfterSpacing: sourceLineIndex == 0 ? spacingProfile.PendingAfterSpacing : null,
                        ParagraphBeforeSpacing: sourceLineIndex == 0 ? spacingProfile.ParagraphBeforeSpacing : null,
                        ParagraphAfterSpacing: sourceLineIndex == 0 ? spacingProfile.ParagraphAfterSpacing : null,
                        ContextualSpacingSuppressed: sourceLineIndex == 0 ? spacingProfile.ContextualSpacingSuppressed : null,
                        SourceParagraph: paragraph,
                        SourceParagraphIndex: paragraphIndex,
                        Story: DocxStoryId.HeaderOrFooter(isHeader, story.VariantType),
                        LineHeightSource: staticLineHeightSource, SourceBlockIndex: null, EndsWithIntraTokenBreak: line.EndsWithIntraTokenBreak, SingleLineHeight: staticSingleLineHeight, ListLabelSingleLineHeight: null, BodyWindowsLineHeight: null, ListLabelWindowsLineHeight: null, EffectiveLineSpacingFactor: null, EmitsTerminalParagraphMark: false)
                    { OccupiedLineBox = staticOccupiedLineBox,
                        DrawingTextPositions = PlaceDrawingTextPositions(drawingPositions, ref nextDrawingPosition,
                            nextLineStart, lineX, lineWidth, isHeader || unscaledLineMetrics is not null
                                ? cursorY - staticBaselineY : ascender, emissionSegments, cancellationToken),
                        ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, HasFollowingParagraphShading(story.BodyElements, elementIndex), x, width, lineX,
                            cursorY - staticBaselineY + extraAbove, staticLineHeight + extraAbove,
                            paragraphSpacingScale, staticLineIndex == staticLines.Length - 1 ? spacingProfile.ParagraphAfterSpacing : 0d,
                            staticLineIndex == 0 ? ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile) : 0d) });
                    // RV06 header-align probe: headers and footers keep one row-end space
                    // beyond authored trailing on the last wrapped line too.
                    if (paragraph.Images.Count == 0 &&
                        paragraph.InlineTextBoxes.Count == 0 &&
                        staticLineIndex == staticLines.Length - 1 &&
                        line.Text.EndsWith(' ') &&
                        spans.Any(static span => span.Text.Any(static character => !char.IsWhiteSpace(character))))
                    {
                        for (int headerLineIndex = lines.Count - 1; headerLineIndex >= 0; headerLineIndex--)
                        {
                            if (lines[headerLineIndex] is not DocxTextLineLayout staticLastLine ||
                                !ReferenceEquals(staticLastLine.SourceParagraph, paragraph) ||
                                staticLastLine.Text.Length == 0)
                            {
                                continue;
                            }

                            DocxTextRun staticStyleRun = line.Spans[0].StyleRun;
                            double staticSpaceFontSize = line.Spans.Max(span => span.StyleRun.EffectiveProperties.FontSize);
                            double staticSpaceWidth = textMeasurer.MeasureText(staticStyleRun, " ", staticSpaceFontSize);
                            lines[headerLineIndex] = staticLastLine with
                            {
                                Text = staticLastLine.Text + " ",
                                Width = staticLastLine.Width + staticSpaceWidth,
                                Segments =
                                [
                                    .. staticLastLine.Segments,
                                    new DocxTextSegmentLayout(
                                        " ",
                                        staticStyleRun,
                                        staticLastLine.X + staticLastLine.Width,
                                        staticSpaceWidth,
                                        staticSpaceFontSize,
                                        0d,
                                        0d,
                                        DocxTextStateCharacterSpacingSource.None,
                                        true,
                                        -1,
                                        0,
                                        DocxTextSegmentRole.BreakSpill),
                                ],
                            };
                            break;
                        }
                    }
                    if (staticMidLinePlan is not null)
                    {
                        foreach (DocxMidLineImage placed in staticMidLinePlan.ImagesByLine[staticLineIndex])
                        {
                            double beforeWidth = MeasureStaticTextSpans(SliceTextSpans(line.Spans, 0, placed.LineCharOffset), textMeasurer);
                            var staticImage = new DocxInlineImageLayout(
                                placed.Image,
                                lineX + beforeWidth + placed.AdvanceBefore,
                                staticSingleLineHeight.HasValue || staticLineHeightSource == DocxLineHeightSource.ExactLineSpacing
                                    ? staticBaselineY : staticBaselineY - placed.Height,
                                placed.Width,
                                placed.Height,
                                pageNumber.Physical,
                                SourceBlockIndex: null,
                                SourceParagraphIndex: paragraphIndex,
                                Story: DocxStoryId.HeaderOrFooter(isHeader, story.VariantType))
                            {
                                LineFrame = DocxPictureLineFrame.FromLine(cursorY, staticLineHeight, extraAbove, staticLineIndex == staticLines.Length - 1 ? spacingProfile.ParagraphAfterSpacing : 0d)
                            };
                            images.Add(staticLineHeightSource == DocxLineHeightSource.ExactLineSpacing
                                ? staticImage.WithBaselineClip(cursorY - staticBaselineY) : staticImage);
                            placedStaticImages.Add(placed.Image);
                        }
                    }
                    sourceLineIndex++;
                    cursorY -= staticLineHeight;
                }
            }

            for (int imageIndex = 0; imageIndex < paragraph.Images.Count; imageIndex++)
            {
                DocxInlineImage image = paragraph.Images[imageIndex];
                cancellationToken.ThrowIfCancellationRequested();
                if (placedStaticImages.Any(placed => ReferenceEquals(placed, image)))
                {
                    continue;
                }

                var (imageWidth, imageHeight) = ResolveInlineImageSize(image, width, 1d);
                double imageX = paragraph.EffectiveProperties.Alignment switch
                {
                    DocxTextAlignment.Center => x + Math.Max(0d, width - imageWidth) / 2d,
                    DocxTextAlignment.Right => x + Math.Max(0d, width - imageWidth),
                    _ => x
                };
                images.Add(new DocxInlineImageLayout(
                    image,
                    imageX,
                    cursorY - imageHeight,
                    imageWidth,
                    imageHeight,
                    pageNumber.Physical,
                    SourceBlockIndex: null,
                    SourceParagraphIndex: paragraphIndex,
                    Story: DocxStoryId.HeaderOrFooter(isHeader, story.VariantType))
                { SourceParagraph = paragraph,
                    ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, HasFollowingParagraphShading(story.BodyElements, elementIndex), x, width, imageX,
                        imageHeight, imageHeight, paragraphSpacingScale, spacingProfile.ParagraphAfterSpacing,
                        spans.Length == 0 && imageIndex == 0 ? ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile) : 0d) });
                cursorY -= imageHeight + InlineImageParagraphGapPoints;
            }

            foreach (DocxInlineTextBox textBox in paragraph.InlineTextBoxes)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DocxInlineTextBoxLayout? textBoxLayout = CreateInlineTextBoxLayout(
                    textBox,
                    sourceBlockIndex: null,
                    x,
                    width,
                    cursorY,
                    paragraph.EffectiveProperties.Alignment,
                    textMeasurer,
                    defaultTabStopPoints,
                    paragraphSpacingScale,
                    pageNumber,
                    cancellationToken,
                    sourceParagraphIndex: paragraphIndex,
                    mathEquations: mathEquations, pageCount: pageCount);
                if (textBoxLayout is null)
                {
                    continue;
                }

                boxes.Add(textBoxLayout with { Story = DocxStoryId.HeaderOrFooter(isHeader, story.VariantType) });
                // Paragraph spacing owns separation after a complete box frame.
                // An extra picture gap would also inflate the footer anchor.
                cursorY -= textBoxLayout.BoxHeight;
            }

            pendingSpacingAfter = spacingProfile.ParagraphAfterSpacing;
            previousParagraph = paragraph;
            paragraphIndex++;
            RecordDrawingAnchor();

            void RecordDrawingAnchor()
            {
                if (paragraph.DrawingOwners.Count == 0) return;
                double before = isHeader && elementIndex == 0 && DocxPlainBodyFrame.HasPlainTextContent(paragraph)
                    ? spacingProfile.AppliedBeforeSpacing : 0d;
                foreach (var owner in paragraph.DrawingOwners)
                    (drawingAnchors ??= new()).Add(owner, new(owner, paragraphTop, cursorY) { OpeningBeforeSpacing = before });
            }
        }

        bool canAnchorInlineImages = images.All(image => image.Image.SourceRunIndex >= 0) &&
            lines.All(line => line.SingleLineHeight.HasValue || line.LineHeightSource == DocxLineHeightSource.ExactLineSpacing);
        if (!isHeader && anchorFooterToBottom &&
            (images.Count == 0 || canAnchorInlineImages) &&
            (tableRows.Count != 0 || boxes.Count != 0 ||
             lines.Any(line => line.SingleLineHeight.HasValue || line.LineHeightSource == DocxLineHeightSource.ExactLineSpacing)))
        {
            // Office A/B (w38 default multi-line footer at distance 36, w39 tokened
            // multi-line footer at 72, w40 bare multi-line footer at 54, w43-solo
            // single-line bare footer, all Word-COM rendered): a text-only footer
            // block bottom-anchors its trailing cursor (content plus trailing after
            // spacing) at the footer distance (residuals minus 0.11, minus 0.15,
            // minus 0.11, minus 0.02). The shift preserves every internal pitch (all
            // proven above) and only translates the block. Measured natural and
            // declared frames share this owner, including affined pictures and
            // their clips. Cell frames join the same block translation, including
            // nested geometry. Independent textbox frames and their children
            // share this same trailing-cursor anchor. Standalone images and
            // text without resolved metrics retain their separate placement.
            double footerShift = startY - (cursorY - pendingSpacingAfter);
            if (drawingAnchors is not null)
                foreach (var owner in drawingAnchors.Keys.ToArray())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    drawingAnchors[owner] = drawingAnchors[owner].TranslateY(footerShift);
                }
            for (int lineIndex = 0; lineIndex < lines.Count; lineIndex++)
            {
                lines[lineIndex] = lines[lineIndex] with { BaselineY = lines[lineIndex].BaselineY + footerShift };
            }
            for (int imageIndex = 0; imageIndex < images.Count; imageIndex++)
            {
                DocxInlineImageLayout image = images[imageIndex];
                images[imageIndex] = image.Translate(0d, footerShift);
            }
            tableRows = ShiftTableRows(tableRows, footerShift, 0d).ToList();
            for (int boxIndex = 0; boxIndex < boxes.Count; boxIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                boxes[boxIndex] = ShiftInlineTextBox(boxes[boxIndex], footerShift, 0d);
            }
        }

        var result = new DocxStaticStoryLayoutResult(lines.ToArray(), images.ToArray(), tableRows.ToArray(), boxes.ToArray(), cursorY, pendingSpacingAfter)
        {
            DrawingAnchors = drawingAnchors, StaticWrapLineBoxes = staticWrapLineBoxes,
            DetachedHeaderFrame = detachedHeaderFrame
        };
        if (footerFrameLines is not null || positionedRows is not null)
        {
            // Physical tables and no-wrap lines keep their page coordinates.
            // Measure the ordinary footer before appending that paint.
            result = result with
            {
                BodyFooterContentTop = isHeader ? null : ResolveStaticFooterContentTop(result, unscaledLineMetrics),
                TextLines = footerFrameLines is null ? result.TextLines : [.. result.TextLines, .. footerFrameLines],
                TableRows = positionedRows is null ? result.TableRows : [.. result.TableRows, .. positionedRows]
            };
        }
        // A final physical page can prove a separated footer frame clears its actual body.
        // Keep the fallback's measured reserve and ordinary footer line.
        if (allowClearBodyFooterFramePaint && unscaledStaticPage is { HasFixedBottomMargin: false } finalPage &&
            story.BodyElements is
            [DocxParagraphElement { Paragraph.StaticPageFrame: { WrapKind: DocxFloatingWrapKind.Square or DocxFloatingWrapKind.TopAndBottom,
                IsMarginRelative: false } wrappedFooterFrame } frameOwner,
             DocxParagraphElement { Paragraph.StaticPageFrame: null }] &&
            ResolveStaticFrameTop(finalPage, wrappedFooterFrame) is { } wrappedFrameTop &&
            wrappedFrameTop > finalPage.MarginBottom &&
            result is { TextLines: [var frameLine, var ordinaryLine], TableRows.Count: 0,
                InlineImages.Count: 0, InlineTextBoxes.Count: 0, DrawingAnchors: null } &&
            frameLine.SourceParagraphIndex == 0 && ordinaryLine.SourceParagraphIndex == 1 &&
            MeasureStaticPageFrame(finalPage, wrappedFooterFrame, frameOwner, wrappedFrameTop) is { } positionedFooterFrame &&
            TryGetPlainLineBounds(positionedFooterFrame.Line, out double frameBottom, out double frameTop) &&
            frameBottom >= 0d && frameTop <= finalPage.Height &&
            TryGetPlainLineBounds(ordinaryLine, out _, out double ordinaryTop) &&
            Math.Min(frameBottom, positionedFooterFrame.Viewport.Y) >= ordinaryTop &&
            PlacedBodyClearsFooterFrame(finalPage, Math.Max(frameTop, positionedFooterFrame.Viewport.Y + positionedFooterFrame.Viewport.Height)))
        {
            result = result with
            {
                BodyFooterContentTop = ResolveStaticFooterContentTop(result, unscaledLineMetrics),
                TextLines = [positionedFooterFrame.Line with { SourceParagraphIndex = 0 }, ordinaryLine]
            };
        }
        return result;

        bool PlacedBodyClearsFooterFrame(DocxLayoutPage page, double frameTop)
        {
            foreach (var item in page.Items)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (item is not DocxTextLineLayout line || !TryGetPlainLineBounds(line, out double bottom, out _) ||
                    bottom <= frameTop)
                    return false;
            }
            return true;
        }

        bool TryGetPlainLineBounds(DocxTextLineLayout line, out double bottom, out double top)
        {
            bottom = top = 0d;
            if (line is not { SourceParagraph: { } source, Segments.Count: > 0, ParagraphShadingFrame: null,
                    ParagraphTopBorderFrame: null, ParagraphBottomBorderFrame: null, ParagraphBoxBorderFrame: null } ||
                !DocxPlainBodyFrame.HasPlainTextContent(source) ||
                textMeasurer is not DocxFontPlanTextMeasurer fontPlan)
                return false;
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out bottom, out top))
            {
                if (line is not { Story.Kind: DocxStoryKind.Footer, LineHeightSource: DocxLineHeightSource.ExactLineSpacing,
                        LineHeight: > 0d and double height })
                    return false;
                double inset = ResolveDeclaredStaticBaselineOffset(line.LineHeightSource,
                    GetParagraphFontSize(source), height, 0d);
                bottom = line.BaselineY + inset - height;
                top = line.BaselineY + inset;
            }
            foreach (var segment in line.Segments)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (segment is not { Role: DocxTextSegmentRole.Text, FallbackFace: null } ||
                    !fontPlan.TryMeasurePlainTextInkVerticalBounds(new(segment.Text, segment.StyleRun,
                        segment.SourceTextRunIndex, segment.SourceTextOffsetInRun), out double ascent, out double descent))
                    return false;
                double baseline = line.BaselineY + segment.BaselineOffsetY;
                bottom = Math.Min(bottom, baseline - descent);
                top = Math.Max(top, baseline + ascent);
            }
            return true;
        }

        DocxStaticStoryLayoutResult? PlaceWrappedFooterPageFrame(DocxLayoutPage page, DocxStaticPageFrame frame,
            DocxParagraphElement floating, DocxParagraphElement ordinary)
        {
            // Frames that enter body space or a complex story keep ordinary flow.
            if (ResolveStaticFrameTop(page, frame) is not { } frameTop || frameTop > page.MarginBottom ||
                MeasureStaticPageFrame(page, frame, floating, frameTop) is not { } placed)
                return null;

            var flow = CreateStaticStoryLayout(story with { BodyElements = [ordinary] }, x, width, startY,
                false, pageNumber, pageCount, textMeasurer, staticMetrics, defaultTabStopPoints, 1d,
                unscaledLineMetrics, cancellationToken, mathEquations);
            if (flow is not { DrawingAnchors: null, InlineImages.Count: 0, InlineTextBoxes.Count: 0, TableRows.Count: 0 })
                return null;
            if (flow.TextLines.Count == 0)
                return frame.IsMarginRelative ? null :
                    flow with { BodyFooterContentTop = double.NegativeInfinity, TextLines = [placed.Line] };
            if (flow.TextLines is not [{ LineHeight: > 0d and double height } line] ||
                line.Math is not null || line.InlineMath.Count != 0)
                return null;

            double top = ResolveStaticFooterContentTop(flow, unscaledLineMetrics);
            double frameBottom = placed.Viewport.Y;
            if (!double.IsFinite(top) || top > page.MarginBottom || top - height < 0d) return null;
            bool coincidentSlot = Math.Abs(frameTop - top) <= 0.000001d;
            if (frame.IsMarginRelative && !coincidentSlot) return null;
            bool separateSlot = frameTop <= top - height || frameBottom >= top ||
                frame.WrapKind == DocxFloatingWrapKind.Square &&
                (line.X + line.Width <= placed.Viewport.X || line.X >= placed.Viewport.X + placed.Viewport.Width);
            if (!separateSlot)
            {
                if (coincidentSlot)
                {
                    if (frameBottom - height < 0d) return null;
                    line = line.Translate(0d, frameBottom - top);
                }
                else
                {
                    // A one-line notBeside frame entering the ordinary slot from above
                    // keeps the anchor on the first complete earlier slot of the same pitch.
                    if (frame.WrapKind != DocxFloatingWrapKind.TopAndBottom || frameTop < top ||
                        frameBottom <= top - height || Math.Abs(placed.Viewport.Height - height) > 0.000001d)
                        return null;
                    double anchorTop = top + Math.Ceiling((frameTop + height - top) / height) * height;
                    if (anchorTop > page.Height - page.MarginTop ||
                        (page.HasFixedBottomMargin && anchorTop > page.MarginBottom))
                        return null;
                    line = line.Translate(0d, anchorTop - top);
                    top = anchorTop;
                }
            }

            return flow with { BodyFooterContentTop = top, TextLines = [line with { SourceParagraphIndex = 1 }, placed.Line] };
        }

        double? ResolveStaticFrameTop(DocxLayoutPage page, DocxStaticPageFrame frame)
        {
            if (!frame.IsMarginRelative) return page.Height - frame.VerticalOffsetY;
            if (page.HasFixedTopMargin || page.HasFixedBottomMargin) return null;

            // The matching Word controls share an unobstructed nominal top margin.
            string variant = GetStaticStoryVariant(page.PageSettings, pageNumber, page.SectionFirstPageNumber);
            if (SelectStaticHeaderFooter(page.PageSettings, header: true, variant).BodyElements.Count != 0 ||
                SelectStaticHeaderFooterDrawings(page.PageSettings, header: true, variant).Drawings.Count != 0)
                return null;
            return page.Height - (page.MarginTop + frame.VerticalOffsetY);
        }

        (DocxTextLineLayout Line, PdfRectangle Viewport)? MeasureStaticPageFrame(DocxLayoutPage page,
            DocxStaticPageFrame frame, DocxParagraphElement element, double top)
        {
            double left = page.MarginLeft + frame.MarginOffsetX;
            if (staticMetrics is null || element.Paragraph is not
                    { ListLabel: null, PageBreakBefore: false, Revisions.Count: 0, HasDeletedParagraphMark: false } ||
                left < 0d || left + frame.Width > page.Width || top <= 0d || top > page.Height)
                return null;

            var isolated = CreateStaticStoryLayout(story with { BodyElements = [element] }, left, frame.Width,
                top, isHeader, pageNumber, pageCount, textMeasurer, staticMetrics, defaultTabStopPoints, 1d,
                unscaledLineMetrics, cancellationToken, anchorFooterToBottom: false);
            if (isolated.TextLines is not [{ } line] || isolated.EndCursorY < 0d ||
                top <= isolated.EndCursorY || string.IsNullOrWhiteSpace(line.Text) ||
                line.X < left || line.X + line.Width > left + frame.Width)
                return null;

            return (line, new(left, isolated.EndCursorY, frame.Width, top - isolated.EndCursorY));
        }

        // RV05: ordered inline atoms (static header/footer path). Growth uses the
        // largest per-line advance and baseline displacement, matching the scalar
        // convention of the body path; positioning stays per-line exact.
        DocxMidLinePlan? CreateStaticMidLinePlan(DocxParagraph planParagraph, DocxTextSpan[] planSpans, DocxWrappedTextLine[] planLines, double planWidth, bool planIsHeader, IDocxStaticTextMetricsProvider planMetrics, IDocxLineMetricsProvider? planUnscaledMetrics, double planScale, CancellationToken planCancellationToken)
        {
            bool hasAffined = false;
            foreach (DocxInlineImage planImage in planParagraph.Images)
            {
                planCancellationToken.ThrowIfCancellationRequested();
                if (planImage.SourceRunIndex >= 0)
                {
                    hasAffined = true;
                    break;
                }
            }

            if (!hasAffined || planLines.Length == 0)
            {
                return null;
            }

            double planFontSize = GetParagraphFontSize(planParagraph);
            bool useSingleHeight = planUnscaledMetrics is not null && planParagraph.EffectiveProperties.LineSpacingPoints is null;
            bool useDeclaredHeight = planUnscaledMetrics is not null && planParagraph.EffectiveProperties.LineSpacingPoints is > 0d;
            double maxHeight = 0d;
            double maxDisplacement = 0d;
            if (planUnscaledMetrics is not null && useSingleHeight)
            {
                double rawSingle = planUnscaledMetrics.MeasureSingleLineHeight(DocxLineMetrics.GetMetricRuns(planParagraph).FirstOrDefault(), planFontSize);
                double autoFactor = planParagraph.LineSpacingFactor;
                maxHeight = rawSingle * autoFactor * planScale;
                maxDisplacement = DocxLineMetrics.ResolveBodyBaselineOffset(planFontSize, rawSingle * autoFactor, hasExplicitLineSpacing: false);
                if (HasNoSpacingElement(planParagraph.EffectiveProperties) && Math.Abs(planFontSize - 11d) < 0.000000001d)
                {
                    maxDisplacement += UntokenedParagraphBaselineExtraPoints;
                }
            }
            else if (useDeclaredHeight)
            {
                DocxLineHeightProfile profile = ResolveLineHeightProfile(planParagraph, planFontSize, textMeasurer, selectMaxAcrossRuns: true);
                maxHeight = profile.LineHeight * planScale;
                double maximumDescender = planLines.SelectMany(line => line.Spans)
                    .Select(span => profile.Source == DocxLineHeightSource.AtLeastLineSpacing
                        ? MeasureStaticMinimumDescender(span.StyleRun, planMetrics)
                        : planMetrics.MeasureWindowsDescender(span.StyleRun, span.StyleRun.EffectiveProperties.FontSize)).DefaultIfEmpty(0d).Max();
                maxDisplacement = ResolveDeclaredStaticBaselineOffset(profile.Source, planFontSize, profile.LineHeight, maximumDescender);
            }

            foreach (DocxWrappedTextLine planLine in planLines)
            {
                planCancellationToken.ThrowIfCancellationRequested();
                if (planLine.Spans.Count == 0)
                {
                    continue;
                }

                double ascender = planLine.Spans.Max(span => planMetrics.MeasureWindowsAscender(span.StyleRun, span.StyleRun.EffectiveProperties.FontSize));
                double descender = planLine.Spans.Max(span => planMetrics.MeasureWindowsDescender(span.StyleRun, span.StyleRun.EffectiveProperties.FontSize));
                if (!useSingleHeight && !useDeclaredHeight)
                {
                    maxHeight = Math.Max(maxHeight, ascender + descender);
                    maxDisplacement = Math.Max(maxDisplacement, planIsHeader ? ascender : -descender);
                }
            }

            return CreateMidLinePlan(planParagraph, planSpans, planLines, planWidth, planWidth, maxDisplacement);
        }

    }

    private static double GetAlignedStaticLineX(double x, double available, double drawable, DocxTextAlignment alignment) =>
        alignment switch
        {
            DocxTextAlignment.Center => x + Math.Max(0d, available - drawable) / 2d,
            DocxTextAlignment.Right => x + Math.Max(0d, available - drawable),
            _ => x
        };

    private static IReadOnlyList<DocxTextSegmentLayout> CreateStaticTextSegments(IReadOnlyList<DocxTextSpan> spans, double lineX,
        IDocxTextMeasurer textMeasurer)
    {
        var segments = new List<DocxTextSegmentLayout>(spans.Count);
        double segmentX = lineX;
        for (int i = 0; i < spans.Count; i++)
        {
            DocxTextSpan span = spans[i];
            double nominalFontSize = span.StyleRun.EffectiveProperties.FontSize;
            double layoutFontSize = DocxVerticalAlignMetrics.ResolveFontSize(nominalFontSize, span.StyleRun);
            double baselineOffset = DocxVerticalAlignMetrics.ResolveBaselineOffset(nominalFontSize, span.StyleRun);
            double segmentWidth = textMeasurer.MeasureText(span.StyleRun, span.Text, layoutFontSize);
            segments.Add(new DocxTextSegmentLayout(
                span.Text,
                span.StyleRun,
                segmentX,
                segmentWidth,
                layoutFontSize,
                baselineOffset,
                SourceTextRunIndex: span.SourceTextRunIndex,
                SourceTextOffsetInRun: span.SourceTextOffsetInRun, PdfCharacterSpacing: 0d, PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.None, CompensatePdfCharacterSpacing: true, Role: DocxTextSegmentRole.Text));
            segmentX += segmentWidth;
            if (i + 1 < spans.Count)
            {
                segmentX += DocxTextSpacing.BoundarySpacing(span.StyleRun, span.Text, spans[i + 1].StyleRun, spans[i + 1].Text);
            }
        }

        return segments;
    }

    private static DocxParagraph? TryResolveHeaderMarginTab(DocxParagraph paragraph, double width, double scale)
    {
        if (paragraph.HeaderMarginTab is not { } tab ||
            !DocxPlainBodyFrame.IsPlainParagraph(paragraph) || paragraph.Shading is not null ||
            GetParagraphFirstLineIndentOffset(paragraph, scale) != 0d || GetParagraphTextStartOffset(paragraph, scale) != 0d ||
            GetParagraphRightInset(paragraph, scale) != 0d ||
            paragraph.Runs.Any(run => run.EffectiveProperties.Hidden || run.Text.AsSpan().ContainsAny('\t', '\n')))
            return null;

        var runs = paragraph.Runs;
        int tabRun = -1;
        for (int index = 0; index < runs.Count; index++)
        {
            if (runs[index].SourceRunIndex != tab.RunIndex) continue;
            if (tabRun != -1 || runs[index].Text != " ") return null;
            tabRun = index;
        }

        if (tabRun < 0 || !runs.Take(tabRun).Any(run => !string.IsNullOrWhiteSpace(run.Text)) ||
            !runs.Skip(tabRun + 1).Any(run => !string.IsNullOrWhiteSpace(run.Text)))
            return null;

        // Only the nonpainting tab run changes. Painted source runs retain the
        // original identity used by the font plan and the same offsets.
        var candidate = runs.ToArray();
        candidate[tabRun] = candidate[tabRun] with { Text = "\t" };
        double stop = (tab.Alignment == "center" ? width / 2d : width) / scale;
        return paragraph with { Runs = candidate, TabStops = [new(stop, null, tab.Alignment, null)] };
    }

    private static double MeasureStaticTextSpans(IReadOnlyList<DocxTextSpan> spans, IDocxTextMeasurer textMeasurer)
    {
        double width = 0d;
        for (int i = 0; i < spans.Count; i++)
        {
            DocxTextSpan span = spans[i];
            double layoutFontSize = DocxVerticalAlignMetrics.ResolveFontSize(span.StyleRun.EffectiveProperties.FontSize, span.StyleRun);
            width += textMeasurer.MeasureText(span.StyleRun, span.Text, layoutFontSize);
            if (i + 1 < spans.Count)
            {
                width += DocxTextSpacing.BoundarySpacing(span.StyleRun, span.Text, spans[i + 1].StyleRun, spans[i + 1].Text);
            }
        }

        return width;
    }

    private static double MeasureStaticMinimumDescender(DocxTextRun run, IDocxStaticTextMetricsProvider metrics)
    {
        double size = run.EffectiveProperties.FontSize;
        if (metrics is IDocxTypographicMetricsProvider typographic && typographic.UseTypographicMetrics(run))
        {
            double height = typographic.MeasureTypographicLineHeight(run, size);
            double inset = typographic.MeasureTypographicBaselineInset(run, size);
            if (double.IsFinite(height) && height > 0d && double.IsFinite(inset) && inset > 0d && inset <= height)
                return height - inset;
        }
        return metrics.MeasureWindowsDescender(run, size);
    }

    private static double ResolveDeclaredStaticBaselineOffset(DocxLineHeightSource? source, double fontSize, double lineHeight, double descender)
    {
        return source == DocxLineHeightSource.ExactLineSpacing
            ? DocxLineMetrics.ResolveBodyBaselineOffset(fontSize, lineHeight, hasExplicitLineSpacing: true)
            : Math.Max(0d, lineHeight - descender);
    }
}
