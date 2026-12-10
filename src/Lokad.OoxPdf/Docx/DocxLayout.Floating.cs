using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private static IReadOnlyList<DocxFloatingDrawingLayout> CreateRelatedStoryFloatingDrawingLayouts(
        DocxRelatedStory story,
        double bodyWidth,
        IReadOnlyList<DocxTextLineLayout> textLines,
        IReadOnlyList<DocxInlineImageLayout> inlineImages,
        IReadOnlyList<DocxTableRowLayout> tableRows,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        CancellationToken cancellationToken,
        int? pageCount,
        IDocxTextMeasurer? unscaledTextMeasurer,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations)
    {
        if (story.FloatingDrawings.Count == 0)
        {
            return [];
        }

        DocxLayoutPage storyCanvas = CreateRelatedStoryLayoutCanvas();
        IReadOnlyDictionary<int, DocxLayoutSourceBlockBounds> sourceBlocks = BuildSourceBlockIndex([storyCanvas], cancellationToken);
        return story.FloatingDrawings
            .Select(drawing =>
            {
                DocxLayoutSourceBlockBounds? sourceBlock = (drawing.LayoutBlockIndex ?? drawing.SourceBlockIndex) is { } storyBlockIndex
                    && sourceBlocks.TryGetValue(storyBlockIndex, out DocxLayoutSourceBlockBounds? storyFound)
                    ? storyFound
                    : null;
                return CreateFloatingDrawingLayout(
                    drawing,
                    storyCanvas,
                    pageStartIndex: null,
                    pageEndIndex: null,
                    anchorPageIndex: null,
                    anchorColumnIndex: sourceBlock?.FirstColumnIndex,
                    sourceBlock,
                    story: DocxStoryId.Related(story.Kind),
                    pageCount: pageCount,
                    textMeasurer: textMeasurer,
                    defaultTabStopPoints: defaultTabStopPoints,
                    paragraphSpacingScale: paragraphSpacingScale,
                    cancellationToken: cancellationToken,
                    unscaledTextMeasurer: unscaledTextMeasurer,
                    mathEquations: mathEquations);
            })
            .ToArray();

        DocxLayoutPage CreateRelatedStoryLayoutCanvas()
        {
            IReadOnlyList<DocxLayoutItem> items = textLines
                .Cast<DocxLayoutItem>()
                .Concat(inlineImages)
                .Concat(tableRows)
                .ToArray();
            return new DocxLayoutPage(
                bodyWidth,
                UnpagedRelatedStoryCanvasHeightPoints,
                0d,
                0d,
                0d,
                0d,
                0d,
                DocxPageSettings.Empty,
                new DocxSectionLayoutProperties(null, null, null, null, null, null, []),
                [new DocxLayoutColumnFrame(0, 0d, bodyWidth, null)],
                [],
                [],
                [],
                [],
                items);
        }
    }

    private static double? ResolveRelatedStoryFirstInsetPoints(DocxParagraph paragraph, IDocxTextMeasurer textMeasurer, IDocxHheaLineGapProvider gapProvider, bool selectMaxHheaRun = false)
    {
        if (textMeasurer is not IDocxLineMetricsProvider lineMetrics || paragraph.Runs.Count == 0)
        {
            return null;
        }

        // RV06 take battery (Word 16.0, a12 21/21/18): footnote slash endnote mixed notes
        // keep the legacy floor so take capacities hold, while uniform notes resolve their
        // own summed inset; a single distinct family-plus-size keeps the new path order-blind.
        // Textbox mixed notes resolve the max-hhea run instead (take-neutral: textbox takes
        // never drain pages).
        string? insetFamily = null;
        double insetSize = 0d;
        bool uniformRuns = true;
        foreach (DocxTextRun run in paragraph.Runs)
        {
            if (string.IsNullOrWhiteSpace(run.Text) || run.EffectiveProperties.Hidden)
            {
                continue;
            }

            double size = run.EffectiveProperties.FontSize;
            if (insetFamily is null)
            {
                insetFamily = run.FontFamily ?? string.Empty;
                insetSize = size;
            }
            else if (!string.Equals(insetFamily, run.FontFamily ?? string.Empty, StringComparison.Ordinal) || insetSize != size)
            {
                uniformRuns = false;
                break;
            }
        }

        DocxTextRun? insetRun = null;
        double insetRunSize = 0d;
        if (uniformRuns && insetFamily is not null)
        {
            foreach (DocxTextRun run in paragraph.Runs)
            {
                if (string.IsNullOrWhiteSpace(run.Text) || run.EffectiveProperties.Hidden)
                {
                    continue;
                }

                insetRun = run;
                insetRunSize = insetSize;
                break;
            }
        }
        else if (selectMaxHheaRun)
        {
            // RV06 floatmixsz probes (Word 16.0, Tahoma 10/14pt mixed with Calibri 12pt, both orders): Office
            // mixed-textbox insets take the max tier across runs (Tah10 reads Cal-tier, Tah14 and Tah12
            // read Tah-tier), unlike footnote mixed notes which keep the legacy floor so take capacities hold.
            double maxTierPoints = double.NegativeInfinity;
            foreach (DocxTextRun run in paragraph.Runs)
            {
                if (string.IsNullOrWhiteSpace(run.Text) || run.EffectiveProperties.Hidden)
                {
                    continue;
                }
                double size = run.EffectiveProperties.FontSize;
                double tier;
                if (textMeasurer is IDocxStaticTextMetricsProvider staticSel && textMeasurer is IDocxHheaDescenderProvider)
                {
                    tier = lineMetrics.MeasureHheaLineHeight(run, size) - staticSel.MeasureWindowsDescender(run, size);
                }
                else
                {
                    tier = lineMetrics.MeasureHheaAscender(run, size) + gapProvider.MeasureHheaLineGap(run, size);
                }
                if (tier > maxTierPoints)
                {
                    maxTierPoints = tier;
                    insetRun = run;
                    insetRunSize = size;
                }
            }
        }

        if (insetRun is null)
        {
            return null;
        }

        // RV06 gap slice (Palatino/Algerian first baselines) plus Calibri-class tie
        // (content single-em 1.220703125 against reference 1.2207): gap-overflowing notes
        // keep the legacy floor, so the new path applies only while content single-em
        // stays at or below the mark reference within float representation.
        if (insetRunSize > 0d && lineMetrics.MeasureSingleLineHeight(insetRun, insetRunSize) / insetRunSize > EndnoteSeparatorReferenceSingleLineEm + 1e-4)
        {
            return null;
        }

        if (textMeasurer is IDocxStaticTextMetricsProvider staticMetrics &&
            textMeasurer is IDocxHheaDescenderProvider)
        {
            // RV06 descender probes (Word 16.0, Informal Roman 10/12/14pt size matrix
            // plus Consolas, Magneto and Calibri resolved sheets): Office bottom bearing
            // follows the Windows descender even when the hhea descender runs deeper,
            // so the inset is the hhea box minus the Windows descender; the hhea
            // provider gate stays since full-metric measurers serve both faces together.
            return lineMetrics.MeasureHheaLineHeight(insetRun, insetRunSize) - staticMetrics.MeasureWindowsDescender(insetRun, insetRunSize);
        }

        return lineMetrics.MeasureHheaAscender(insetRun, insetRunSize) + gapProvider.MeasureHheaLineGap(insetRun, insetRunSize);
    }

    private static DocxParagraph? ResolveUnmarkedNoteMetricParagraph(DocxParagraph paragraph)
    {
        double contentSize = paragraph.Runs.Where(r => !IsAutomaticSuperscriptNoteMarker(r) &&
            !string.IsNullOrWhiteSpace(r.Text) && !r.EffectiveProperties.Hidden)
            .Select(r => r.EffectiveProperties.FontSize).DefaultIfEmpty(0d).Max();
        // Retain the independently qualified mixed inset when the source marker
        // does not dominate the content's nominal metric box.
        if (contentSize <= 0d || paragraph.Runs[0].EffectiveProperties.FontSize <= contentSize) return null;
        return paragraph with { Runs = paragraph.Runs.Where(r => !IsAutomaticSuperscriptNoteMarker(r)).ToArray() };
    }

    private static bool IsAutomaticSuperscriptNoteMarker(DocxTextRun run) =>
        run.IsAutomaticNoteStoryMarker && run.VerticalAlignment == DocxRunVerticalAlignment.Superscript;

    private static double ResolveRelatedStoryBaselineOffset(DocxParagraph paragraph, double fontSize,
        double lineHeight, IDocxTextMeasurer? textMeasurer, DocxStoryKind? kind)
    {
        double? hheaAscender = kind is DocxStoryKind.Footnote or DocxStoryKind.Endnote
            ? DocxLineMetrics.ResolveHheaAscenderPoints(paragraph, textMeasurer as IDocxLineMetricsProvider, selectMaxHhea: false) : null;
        if (kind is DocxStoryKind.Footnote or DocxStoryKind.Endnote or DocxStoryKind.TextBox &&
            textMeasurer is IDocxHheaLineGapProvider gapProvider &&
            ResolveRelatedStoryFirstInsetPoints(paragraph, textMeasurer, gapProvider, kind is DocxStoryKind.TextBox) is double inset &&
            double.IsFinite(inset) && inset >= 0d) return inset;
        // Global font descenders may exceed the note metric frame. Such a hint
        // cannot own a physical baseline; retain the existing measured fallback
        // instead of making ordered inline content fail its extent invariants.
        return DocxLineMetrics.ResolveBodyBaselineOffset(fontSize, lineHeight,
            IsExactLineSpacing(paragraph.EffectiveProperties), hheaAscender);
    }

    private static (IReadOnlyList<DocxTextLineLayout> Lines, IReadOnlyList<DocxInlineImageLayout> PlacedImages, double UsedHeight, double BaselineOffset) LayoutRelatedStoryParagraphTextLines(
        DocxParagraph paragraph,
        double fixedScale,
        int sourceBlockIndex,
        int sourceParagraphIndex,
        DocxStoryId? story,
        double bodyWidth,
        double cursorY,
        DocxParagraphSpacingProfile spacingProfile,
        bool continuesShading,
        double beforeSpacing,
        IDocxTextMeasurer textMeasurer,
        double defaultTabStopPoints,
        DocxPageNumber? pageNumber,
        int? pageCount,
        double? firstStoryBaselineOffset = null,
        double transitionScale = 1d,
        double sourceStoryScale = 1d,
        DocxTextRun? customNoteMarker = null,
        bool hasFixedTextBoxFlowClip = false)
    {
        IReadOnlyList<DocxTextSpan> textSpans = CreateTextSpans(paragraph.Runs, pageNumber, pageCount);
        if (textSpans.Count == 0)
        {
            return (Array.Empty<DocxTextLineLayout>(), Array.Empty<DocxInlineImageLayout>(), 0d, 0d);
        }

        double fontSize = GetParagraphFontSize(paragraph);
        DocxLineHeightProfile lineHeightProfile = ResolveLineHeightProfile(paragraph, fontSize, textMeasurer, selectMaxAcrossRuns: story?.Kind is DocxStoryKind.Footnote or DocxStoryKind.Endnote);
        double baseLineHeight = lineHeightProfile.LineHeight;
        DocxEffectiveParagraphProperties effective = paragraph.EffectiveProperties;
        double textStartOffset = GetParagraphFirstLineTextStartOffset(paragraph, fontSize, textMeasurer, fixedScale, defaultTabStopPoints);
        double continuationTextStartOffset = GetParagraphTextStartOffset(paragraph, fixedScale);
        double labelStartOffset = GetParagraphLabelStartOffset(paragraph, fixedScale);
        double paragraphX = textStartOffset;
        double paragraphWidth = Math.Max(1d, bodyWidth - textStartOffset - GetParagraphRightInset(paragraph, fixedScale));
        double continuationParagraphWidth = Math.Max(1d, bodyWidth - continuationTextStartOffset - GetParagraphRightInset(paragraph, fixedScale));
        DocxTextRun firstRun = paragraph.Runs[0];
        var storyTabStops = ScaleTabStopPositions(effective.TabStops, fixedScale);
        double defaultStoryTab = defaultTabStopPoints * fixedScale;
        DocxWrappedTextLine[] lines = WrapTextLines(textSpans, paragraphWidth, continuationParagraphWidth,
            fontSize, textMeasurer, storyTabStops, defaultStoryTab, ShouldAllowCharacterLevelWordWrap(paragraph), pageNumber,
            inlineImageWidths: ResolveInlineImageWrapWidths(paragraph, textSpans), sourceParagraph: paragraph,
            firstLineTabStops: ResolveFirstLineHangingTabStops(paragraph, storyTabStops, fixedScale)).ToArray();
        // Auto insets take max(hheaAscender, 0.94em) for footnote/endnote stories
        // (Word 16.0 endnote grids); comment stories keep legacy (unprobed).
        // RV06 shape probes (Word 16.0, eighteen families) plus take battery (a12
        // 21/21/18) plus floatinset probes (Tahoma slash Calibri slash Informal textboxes):
        // uniform-note first insets follow hhea box minus Windows descender with
        // no 0.94em floor, while mixed notes keep the legacy floor so take capacities
        // hold; gap-aware measurers resolve uniform notes directly and every other path
        // stays byte-identical.
        double storyBaselineOffset = ResolveRelatedStoryBaselineOffset(paragraph, fontSize, baseLineHeight, textMeasurer, story?.Kind);
        DocxLineHeightProfile? unmarkedProfile = null;
        double unmarkedBaselineOffset = storyBaselineOffset;
        bool plainNoteParagraph = fixedScale == 1d && transitionScale == 1d &&
            story?.Kind is DocxStoryKind.Footnote or DocxStoryKind.Endnote &&
            DocxPlainBodyFrame.IsPlainParagraph(paragraph) &&
            paragraph.Runs.Count >= 2 && IsAutomaticSuperscriptNoteMarker(paragraph.Runs[0]);
        bool plainNoteMetrics = plainNoteParagraph && DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph);
        if (plainNoteParagraph && HasNoteParagraphFlowProperties(paragraph) && sourceStoryScale == 1d &&
            lineHeightProfile.Source == DocxLineHeightSource.ExactLineSpacing &&
            double.IsFinite(baseLineHeight) && baseLineHeight > 0d)
        {
            // Plain notes share the Office-qualified body/table fixed-line inset.
            // Their fixed boxes retain clipping; they do not use unmarked natural metrics.
            storyBaselineOffset = DocxLineMetrics.ResolveBodyBaselineOffset(fontSize, baseLineHeight, hasExplicitLineSpacing: true);
            unmarkedBaselineOffset = storyBaselineOffset;
        }
        if (lines.Length > 1 && plainNoteMetrics &&
            ResolveUnmarkedNoteMetricParagraph(paragraph) is DocxParagraph metricParagraph)
        {
            double metricSize = GetParagraphFontSize(metricParagraph);
            unmarkedProfile = ResolveNoteContentLineHeightProfile(metricParagraph, metricSize, textMeasurer);
            unmarkedBaselineOffset = ResolveRelatedStoryBaselineOffset(metricParagraph, metricSize,
                unmarkedProfile.LineHeight, textMeasurer, story?.Kind);
        }
        bool customNoteMetrics = customNoteMarker is not null && sourceStoryScale == 1d && fixedScale == 1d &&
            transitionScale == 1d && DocxPlainBodyFrame.IsPlainParagraph(paragraph) &&
            HasNoteParagraphFlowProperties(paragraph) && DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph);
        if (sourceStoryScale == 1d && (customNoteMetrics ||
            plainNoteMetrics && HasNoteParagraphFlowProperties(paragraph)))
        {
            DocxLineHeightProfile natural = ResolveNoteContentLineHeightProfile(paragraph, fontSize,
                textMeasurer, out double? naturalInset);
            if (lineHeightProfile.SingleLineHeight is { } sourceBox &&
                natural.SingleLineHeight is { } naturalBox && naturalBox > sourceBox && naturalInset is { } inset)
            {
                // A larger natural first-line box owns its measured baseline
                // bearing as well as its flow charge. Changing either alone
                // moves the rule and glyphs by different amounts.
                lineHeightProfile = natural;
                storyBaselineOffset = Math.Max(storyBaselineOffset, inset);
            }
        }
        // RV05: ordered inline atoms (related-story path). Affined images in
        // text-mixed paragraphs attach to wrapped lines at run position.
        DocxMidLinePlan? storyMidLinePlan = CreateMidLinePlan(paragraph, textSpans, lines, paragraphWidth,
            continuationParagraphWidth, storyBaselineOffset, hasFixedTextBoxFlowClip: hasFixedTextBoxFlowClip);
        var layouts = new List<DocxTextLineLayout>(lines.Length);
        var placedImages = new List<DocxInlineImageLayout>();
        double startCursorY = cursorY;
        bool firstLine = true;
        for (int lineIndex = 0; lineIndex < lines.Length; lineIndex++)
        {
            DocxWrappedTextLine line = lines[lineIndex];
            bool unmarked = unmarkedProfile is not null && !line.Spans.Any(s => IsAutomaticSuperscriptNoteMarker(s.StyleRun));
            DocxLineHeightProfile activeProfile = unmarked ? unmarkedProfile! : lineHeightProfile;
            double customBaselineOffset = storyBaselineOffset;
            if (customNoteMetrics && !line.Spans.Any(span => ReferenceEquals(span.StyleRun, customNoteMarker)))
            {
                // A wrapped line owns only the source runs actually present on it.
                // An absent custom prefix does not inflate its natural metric box.
                DocxParagraph presentMetricParagraph = paragraph with
                {
                    Runs = line.Spans.Select(span => span.StyleRun).DistinctBy(run => run, ReferenceEqualityComparer.Instance).ToArray(),
                };
                double metricSize = GetParagraphFontSize(presentMetricParagraph);
                DocxLineHeightProfile presentProfile = ResolveNoteContentLineHeightProfile(presentMetricParagraph, metricSize, textMeasurer);
                // Preserve the qualified mixed inset when the prefix did not
                // enlarge the natural box. Only an absent dominating run needs
                // a new metric view, including inside an authored minimum box.
                if (presentProfile.SingleLineHeight is { } presentBox &&
                    lineHeightProfile.SingleLineHeight is { } sourceBox && presentBox < sourceBox)
                {
                    activeProfile = presentProfile;
                    customBaselineOffset = ResolveRelatedStoryBaselineOffset(presentMetricParagraph, metricSize,
                        activeProfile.LineHeight, textMeasurer, story?.Kind);
                }
            }
            double lineHeight = activeProfile.LineHeight;
            var lineTabs = line.TabStopsOverride ?? storyTabStops;
            double lineWidth = MeasureTextSpansForLayout(line.Spans, fontSize, textMeasurer, lineTabs, defaultStoryTab, pageNumber) + (storyMidLinePlan?.LineImageWidths[lineIndex] ?? 0d);
            // RV05 calibration (Word 16.0): image top pins to the natural line top.
            double extraAbove = IsExactLineSpacing(paragraph.EffectiveProperties) ? 0d : (storyMidLinePlan?.ShiftAboveHeights[lineIndex] ?? 0d);
            cursorY -= extraAbove;
            // RV06 footnote-align probe: Office centers/rights drawable related-story
            // text too, letting trailing spaces overflow past the edge.
            double lineAlignWidth = effective.Alignment is DocxTextAlignment.Center or DocxTextAlignment.Right
                ? MeasureDrawableTextSpansForLayout(line.Spans, fontSize, textMeasurer, lineTabs, defaultStoryTab, pageNumber) + (storyMidLinePlan?.LineImageWidths[lineIndex] ?? 0d)
                : lineWidth;
            double lineX = effective.Alignment switch
            {
                DocxTextAlignment.Center => paragraphX + Math.Max(0, paragraphWidth - lineAlignWidth) / 2d,
                DocxTextAlignment.Right => paragraphX + Math.Max(0, paragraphWidth - lineAlignWidth),
                _ => paragraphX
            };
            double baselineOffset = customNoteMetrics ? customBaselineOffset : unmarked ? unmarkedBaselineOffset : storyBaselineOffset;
            if ((unmarkedProfile is not null || customNoteMetrics || plainNoteMetrics && sourceStoryScale == 1d) &&
                activeProfile.Source == DocxLineHeightSource.AtLeastLineSpacing &&
                activeProfile.SingleLineHeight is { } naturalLineHeight)
            {
                // A minimum line box grows above the same source-owned bottom bearing.
                baselineOffset += Math.Max(0d, lineHeight - naturalLineHeight);
            }
            if (firstStoryBaselineOffset is { } firstStoryOffset)
            {
                // RV06 pagination probe (edge-mixedstory-wc, Word 16.0): under a
                // word-compatible print scale, Office scales whole pitches
                // including the font-size offset transition. Each line corrects
                // against the story-block-first offset; same-size lines self-zero
                // and scale 1.0 keeps legacy exactly.
                baselineOffset -= (baselineOffset - firstStoryOffset) * (1d - transitionScale);
            }
            DocxParagraphLineShape lineShape = CreateParagraphLineShape(
                paragraph,
                line,
                firstRun,
                firstLine,
                lineIndex == lines.Length - 1,
                labelStartOffset,
                lineX,
                paragraphWidth,
                fontSize,
                textMeasurer,
                lineTabs,
                defaultStoryTab,
                pageNumber, storyMidLinePlan?.LineImageWidths[lineIndex] ?? 0d);
            IReadOnlyList<DocxTextSegmentLayout> emissionSegments = lineShape.Segments;
            if (storyMidLinePlan is not null && storyMidLinePlan.ImagesByLine[lineIndex].Count != 0)
            {
                var imageShifts = new List<(double BoundaryX, double Shift)>();
                foreach (DocxMidLineImage placed in storyMidLinePlan.ImagesByLine[lineIndex])
                {
                    double beforeWidth = MeasureMidLineBeforeWidth(line.Spans, placed.LineCharOffset, paragraph,
                        firstLine, lineIndex == lines.Length - 1, paragraphWidth, fontSize, textMeasurer,
                        lineTabs, defaultStoryTab, pageNumber, storyMidLinePlan.LineImageWidths[lineIndex]);
                    imageShifts.Add((beforeWidth, placed.Width));
                    // The text origin is clamped to the frame. The picture's logical start can precede its paint clip.
                    double pictureX = lineX + beforeWidth + placed.AdvanceBefore;
                    if (placed.KeepsFixedTextBoxExtent && paragraph is { Alignment: DocxTextAlignment.Left, ListLabel: null })
                        pictureX += Math.Min(0d, paragraph.ResolveLeftIndent(numberingIndent: null).Points ?? 0d) * fixedScale;
                    placedImages.Add(new DocxInlineImageLayout(
                        placed.Image,
                        pictureX,
                        // RV05 calibration (Word 16.0 fnimg probe): Office footnote image bottoms sit
                        // at the text baseline (image cm bottom 85.7 against baseline 85.584), so
                        // related-story midline images anchor by the line baseline like cells.
                        cursorY - baselineOffset,
                        placed.Width,
                        placed.Height,
                        PageIndex: 0,
                        SourceBlockIndex: sourceBlockIndex,
                        SourceParagraphIndex: sourceParagraphIndex,
                        Story: null)
                    { SourceLineIndex = lineIndex,
                        LineFrame = DocxPictureLineFrame.FromLine(cursorY, lineHeight, extraAbove, lineIndex == lines.Length - 1 ? spacingProfile.ParagraphAfterSpacing : 0d) });
                }

                emissionSegments = ShiftSegmentsPastMidLineImages(lineShape.Segments, line.Spans, paragraph, firstLine, lineX, imageShifts);
            }

            layouts.Add(new DocxTextLineLayout(
                lineShape.Text,
                firstRun,
                fontSize,
                lineShape.X,
                cursorY - baselineOffset,
                lineShape.Width,
                emissionSegments,
                SourceBlockIndex: sourceBlockIndex,
                SourceParagraphIndex: sourceParagraphIndex,
                SourceLineIndex: lineIndex,
                Story: story,
                LineHeight: lineHeight,
                AppliedBeforeSpacing: firstLine ? spacingProfile.AppliedBeforeSpacing : 0d,
                IsFirstParagraphLine: firstLine,
                EndsWithIntraTokenBreak: line.EndsWithIntraTokenBreak,
                SingleLineHeight: activeProfile.SingleLineHeight,
                ListLabelSingleLineHeight: activeProfile.ListLabelSingleLineHeight,
                BodyWindowsLineHeight: activeProfile.BodyWindowsLineHeight,
                ListLabelWindowsLineHeight: activeProfile.ListLabelWindowsLineHeight,
                EffectiveLineSpacingFactor: activeProfile.EffectiveLineSpacingFactor,
                LineHeightSource: activeProfile.Source,
                PendingAfterSpacing: firstLine ? spacingProfile.PendingAfterSpacing : null,
                ParagraphBeforeSpacing: firstLine ? spacingProfile.ParagraphBeforeSpacing : null,
                ParagraphAfterSpacing: firstLine ? spacingProfile.ParagraphAfterSpacing : null,
                ContextualSpacingSuppressed: firstLine ? spacingProfile.ContextualSpacingSuppressed : null,
                SourceParagraph: paragraph, EmitsTerminalParagraphMark: false)
            { RelatedStoryAfterSpacing = lineIndex == lines.Length - 1 ? spacingProfile.ParagraphAfterSpacing : 0d,
                ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, continuesShading, 0d, bodyWidth, lineShape.X,
                baselineOffset + extraAbove, lineHeight + extraAbove, fixedScale,
                lineIndex == lines.Length - 1 ? spacingProfile.ParagraphAfterSpacing : 0d,
                lineIndex == 0 ? beforeSpacing : 0d) });
            firstLine = false;
            paragraphX = continuationTextStartOffset;
            paragraphWidth = Math.Max(1d, bodyWidth - continuationTextStartOffset - GetParagraphRightInset(paragraph, fixedScale));
            cursorY -= lineHeight;
        }

        // RV06 footnote-align probe: related stories keep one row-end space beyond
        // authored trailing too.
        if (paragraph.Images.Count == 0 &&
            paragraph.InlineTextBoxes.Count == 0 &&
            lines.Length > 0 &&
            lines[^1].Text.EndsWith(' ') &&
            HasVisibleTextSpans(textSpans))
        {
            AppendRowEndSpace(layouts, paragraph, firstRun, fontSize, textMeasurer);
        }

        return (layouts, placedImages, startCursorY - cursorY, storyBaselineOffset);
    }

    private static IReadOnlyList<DocxFloatingDrawingLayout> CreateFloatingDrawingLayouts(
        DocxDocument document,
        IReadOnlyList<DocxLayoutPage> pages,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        CancellationToken cancellationToken,
        IDocxTextMeasurer? unscaledTextMeasurer,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        IReadOnlyDictionary<DocxFloatingDrawing, DocxParagraphWrapPlacement>? paragraphWraps,
        IReadOnlyDictionary<DocxFloatingDrawing, (int Page, DocxRelatedStoryLayout Story)>? measuredLegacyPictureFrames)
    {
        var drawings = document.FloatingDrawings;
        var layouts = new DocxFloatingDrawingLayout[drawings.Count];
        IReadOnlyDictionary<int, DocxLayoutSourceBlockBounds>? sourceBlocks = null;
        Dictionary<int, IReadOnlyDictionary<int, DocxLayoutSourceBlockBounds>>? continuationBlocks = null;
        Dictionary<DocxParagraphDrawingOwner, DocxMeasuredCellAnchor>? cellAnchors = null;
        Dictionary<DocxDrawingTextSource, DocxDrawingTextFrame>? textFrames = null;
        Dictionary<DocxTableCellLayout, PdfRectangle?>? cellContentBounds = null;
        Dictionary<DocxTableCell, List<CellWrapCandidate>>? cellCandidates = null;
        Dictionary<DocxTableCellLayout, List<(int Index, DocxVerticalWrapBand Band, DocxCellWrapClearance Clearance)>>? placedCellWraps = null;
        for (int i = 0; i < drawings.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxFloatingDrawing drawing = drawings[i];
            DocxLayoutSourceBlockBounds? sourceBlock = null;
            DocxMeasuredCellAnchor? cellAnchor = null;
            if (drawing.ParagraphOwner is { } owner)
            {
                cellAnchors ??= IndexBodyCellDrawingAnchors(pages, paragraphSpacingScale < 1d, cancellationToken);
                if (cellAnchors.TryGetValue(owner, out cellAnchor)) sourceBlock = cellAnchor.Bounds;
            }
            if (sourceBlock is null && (drawing.LayoutBlockIndex ?? drawing.SourceBlockIndex) is { } blockIndex)
            {
                sourceBlocks ??= BuildSourceBlockIndex(pages, cancellationToken);
                sourceBlocks.TryGetValue(blockIndex, out sourceBlock);
            }
            DocxDrawingTextFrame? textFrame = null;
            bool cellWrapPicture = cellAnchor is not null && IsCellWrapPicture(drawing);
            bool usesTextReference = drawing.NeedsSourcePosition &&
                (drawing.WrapKind == DocxFloatingWrapKind.None ||
                 drawing.WrapKind == DocxFloatingWrapKind.TopAndBottom && (drawing.ParagraphOwner is null || cellWrapPicture) ||
                 drawing.SquareWrapSide is not null && drawing.Image is not null && drawing.TextBoxBodyElements.Count == 0 &&
                     drawing.HasBodyParagraphOwner(document.BodyElements));
            DocxLayoutSourceBlockBounds? continuationBlock = null;
            // An ending boundary can take the measured continuation frame
            // without making the source line itself the vertical basis.
            bool usesContinuationParagraph = UsesParagraphRectangularPicture(drawing, document.BodyElements) &&
                sourceBlock is { } paragraphBounds &&
                paragraphBounds.FirstPageIndex < paragraphBounds.LastPageIndex;
            if (drawing.TextSource is { } source && (usesTextReference || usesContinuationParagraph))
            {
                textFrames ??= IndexDrawingTextFrames(pages, cancellationToken);
                if (textFrames.TryGetValue(source, out var frame))
                {
                    if (usesTextReference && (frame.PageIndex == sourceBlock?.FirstPageIndex ||
                        !string.Equals(drawing.EffectiveVerticalRelativeFromValue, "paragraph", StringComparison.OrdinalIgnoreCase)))
                        textFrame = frame;
                    if (usesContinuationParagraph && sourceBlock is { } first && frame.PageIndex > first.FirstPageIndex &&
                        (frame.Line.SourceParagraph?.DrawingTextPositions is not [{ IsParagraphStart: true } opening, ..] ||
                            !ReferenceEquals(opening.Source, source)) &&
                        (drawing.LayoutBlockIndex ?? drawing.SourceBlockIndex) is { } ownerBlock && frame.Line.SourceBlockIndex == ownerBlock)
                    {
                        continuationBlocks ??= new();
                        if (!continuationBlocks.TryGetValue(frame.PageIndex, out var blocks))
                        {
                            blocks = BuildSourceBlockIndex(pages, cancellationToken, frame.PageIndex);
                            continuationBlocks.Add(frame.PageIndex, blocks);
                        }
                        if (blocks.TryGetValue(ownerBlock, out var continuation) && continuation.FirstColumnIndex == frame.ColumnIndex &&
                            (!drawing.HasFullImageContour || HasFullWidthContour(drawing, pages[frame.PageIndex], frame.PageIndex)))
                            continuationBlock = continuation;
                    }
                }
            }

            var applied = cellAnchor?.Cell.WrapClearance;
            DocxCellWrapPicture picture = default;
            double cellWrapTranslation = 0d;
            if (applied is { SquareRectangle: null, MergedBox: null })
            {
                // Keep the frame used by the cell's exclusion. The row can
                // move, so undo each source line's clearance in the final row.
                if (applied.Pictures.TryGetValue(drawing, out picture) && textFrame is { } sourceFrame &&
                    DocxCellWrapClearance.MatchesSourceLine(applied.Lines[picture.SourceLineIndex], sourceFrame.Line))
                {
                    var sourceLine = applied.Lines[picture.SourceLineIndex];
                    double offset = applied.LineOffsets[picture.SourceLineIndex];
                    cellWrapTranslation = sourceFrame.Line.BaselineY + offset - sourceLine.BaselineY;
                    textFrame = sourceFrame with { Top = sourceFrame.Top + offset, Bottom = sourceFrame.Bottom + offset };
                    if (applied.FromFragmentedRow && cellAnchor is { Row.FragmentCount: > 1 } endpoint &&
                        (sourceFrame.PageIndex > endpoint.Bounds.FirstPageIndex ||
                         sourceFrame.PageIndex == endpoint.Bounds.FirstPageIndex && sourceFrame.ColumnIndex > endpoint.Bounds.FirstColumnIndex) &&
                        sourceLine.LineHeight is double height && height == sourceFrame.Line.LineHeight &&
                        Math.Abs(sourceLine.Width - sourceFrame.Line.Width) <= .000001d)
                    {
                        // Clearance can carry the text to a later fragment
                        // while the paragraph's first line still owns the
                        // picture. Project the measured frame into that cell.
                        var cell = endpoint.Cell;
                        cellWrapTranslation = cell.Y + cell.Height + cell.WrapSourceTopOffset;
                        double top = sourceLine.BaselineY + cellWrapTranslation + picture.LineTopInset;
                        textFrame = new(endpoint.Bounds.FirstPageIndex, endpoint.Bounds.FirstColumnIndex,
                            cell.X + picture.CharacterInset, top, top - height, sourceFrame.Line);
                    }
                }
                else applied = null;
            }
            int? anchorPageIndex = textFrame?.PageIndex ?? continuationBlock?.FirstPageIndex ?? sourceBlock?.FirstPageIndex;
            DocxRelatedStoryLayout? measuredTextBox = null;
            if (drawing.KeepsLegacyPictureWithCaption)
            {
                if (measuredLegacyPictureFrames?.TryGetValue(drawing, out var captionFrame) == true && captionFrame.Page == anchorPageIndex)
                    measuredTextBox = captionFrame.Story;
                else
                {
                    sourceBlock = null;
                    anchorPageIndex = null;
                }
            }
            var paragraphReference = continuationBlock;
            if (sourceBlock is not null && paragraphWraps?.TryGetValue(drawing, out var boxWrap) == true &&
                boxWrap.Page == anchorPageIndex && boxWrap.AnchorTop is { } anchorTop)
                paragraphReference = sourceBlock with { VerticalTop = anchorTop };
            bool hasBodyParagraphOwner = drawing.HasBodyParagraphOwner(document.BodyElements);
            if (paragraphReference is null && cellAnchor is null &&
                sourceBlock is { AnchorTextLine: {
                    AppliedBeforeSpacing: > 0d and double before, PendingAfterSpacing: 0d,
                    ParagraphBeforeSpacing: double paragraphBefore, SourceParagraph: { } sourceParagraph } } bounds &&
                bounds.FirstPageIndex == bounds.LastPageIndex && before == paragraphBefore &&
                hasBodyParagraphOwner && DocxPlainBodyFrame.HasPlainTextContent(sourceParagraph))
                paragraphReference = ResolveBeforeSpacingDrawingReference(drawing, bounds, before, paragraphSpacingScale);
            DocxLayoutPage? anchorPage = anchorPageIndex is int index ? pages[index] : pages.FirstOrDefault();
            layouts[i] = CreateFloatingDrawingLayout(
                drawing,
                anchorPage,
                sourceBlock?.FirstPageIndex,
                sourceBlock?.LastPageIndex,
                anchorPageIndex,
                textFrame?.ColumnIndex ?? continuationBlock?.FirstColumnIndex ?? sourceBlock?.FirstColumnIndex,
                sourceBlock,
                story: null,
                pageCount: null,
                textMeasurer: textMeasurer,
                defaultTabStopPoints: defaultTabStopPoints,
                paragraphSpacingScale: paragraphSpacingScale,
                cancellationToken: cancellationToken,
                unscaledTextMeasurer: unscaledTextMeasurer,
                mathEquations: mathEquations,
                textFrame: textFrame,
                measuredTextBox: measuredTextBox,
                bodyCellAnchor: cellAnchor,
                paragraphReferenceBounds: paragraphReference,
                hasBodyParagraphOwner: hasBodyParagraphOwner,
                useCellContentEdge: drawing.IsHiddenCellAnchorRectangle && cellAnchor is { HiddenRectangleUsesFollowingLine: true } ||
                    applied?.SquareRectangle is { } squarePlan && ReferenceEquals(squarePlan.Drawing, drawing));

            if (drawing.IsHiddenBodyAnchorRectangle && hasBodyParagraphOwner &&
                sourceBlock?.AnchorTextLine is { OwnsHiddenAnchorRectangle: true } &&
                layouts[i] is { PlacedX: not null, PlacedTop: not null })
                layouts[i] = layouts[i] with { AdmittedBodyRectangle = true };

            // Foreground paint uses the ordinary anchor frame and adds no
            // exclusion or line height. Require a fully placed owner.
            if (drawing.Revisions.Count == 0 && paragraphSpacingScale == 1d && hasBodyParagraphOwner &&
                (drawing.AnchorAlignmentEffectExtentPoints is not null ||
                 drawing.IsBodyForegroundRectangle && sourceBlock is { AnchorTextLine: {
                     AppliedBeforeSpacing: 0d, ParagraphBeforeSpacing: 0d } ownerLine } foregroundOwner &&
                 foregroundOwner.FirstPageIndex == foregroundOwner.LastPageIndex &&
                 foregroundOwner.VerticalBottom == ownerLine.BaselineY &&
                 DocxInlineLineGeometry.HasTextOrMath(ownerLine) &&
                 DocxInlineLineGeometry.TryGetExactBodyLineBox(ownerLine, out _)) &&
                anchorPage is not null && layouts[i] is { PlacedX: >= 0d and double rectangleX, PlacedTop: double rectangleTop,
                    ExtentWidthPoints: > 0d and double rectangleWidth, ExtentHeightPoints: > 0d and double rectangleHeight } &&
                rectangleX + rectangleWidth <= anchorPage.Width && rectangleTop <= anchorPage.Height &&
                rectangleTop - rectangleHeight >= 0d)
                layouts[i] = layouts[i] with { AdmittedBodyRectangle = true };

            // The page owns this no-wrap rectangle, even where it extends
            // below the cell fragment that owns its source paragraph.
            if ((drawing.IsHiddenCellAnchorRectangle && cellAnchor is { HiddenRectangleUsesFollowingLine: true } ||
                 drawing.IsCellBackgroundRectangle && cellAnchor is not null) &&
                layouts[i] is { PlacedX: not null, PlacedTop: not null })
                layouts[i] = layouts[i] with { AdmittedBodyRectangle = true };

            if (drawing.IsCellSquareWrapRectangle && cellAnchor is { } squareOwner && anchorPageIndex is int squarePage)
            {
                var placed = layouts[i];
                if (applied?.SquareRectangle is { } square && ReferenceEquals(square.Drawing, drawing))
                {
                    if (ConfirmCellSquareWrap(placed, squareOwner, square, pages[squarePage], textMeasurer, cancellationToken,
                            out var clip))
                        layouts[i] = placed with { CellClip = clip, CellWrapClearance = applied,
                            AdmittedCellSquareWrapRectangle = true };
                }
                else if (applied is null && MeasureCellSquareWrap(placed, squareOwner, pages[squarePage],
                    paragraphSpacingScale, textMeasurer, cancellationToken) is { } requested)
                    layouts[i] = placed with { CellWrapClearance = requested };
                continue;
            }

            if (cellWrapPicture && textFrame is { } cellLine && cellAnchor is { } measured)
            {
                var placed = layouts[i];
                cellContentBounds ??= new(ReferenceEqualityComparer.Instance);
                if (!cellContentBounds.TryGetValue(measured.Cell, out var occupied))
                {
                    occupied = MeasureCellForeground(measured.Cell, cancellationToken);
                    cellContentBounds.Add(measured.Cell, occupied);
                }
                if (occupied is { } foreground && cellLine.PageIndex == measured.Bounds.FirstPageIndex &&
                    TryMeasureCellPicture(placed, cellLine, measured.Clip, paragraphSpacingScale, out var exclusion))
                {
                    var band = new DocxVerticalWrapBand(exclusion.Y + exclusion.Height, exclusion.Y);
                    if (applied is not null &&
                        Math.Abs(band.Top - picture.Band.Top - cellWrapTranslation) < .000001d &&
                        Math.Abs(band.Bottom - picture.Band.Bottom - cellWrapTranslation) < .000001d)
                    {
                        placedCellWraps ??= new(ReferenceEqualityComparer.Instance);
                        if (!placedCellWraps.TryGetValue(measured.Cell, out var wraps))
                            placedCellWraps.Add(measured.Cell, wraps = []);
                        wraps.Add((i, band, applied));
                        continue;
                    }
                    bool sharesWidth = exclusion.X < foreground.X + foreground.Width && exclusion.X + exclusion.Width > foreground.X;
                    if (sharesWidth && measured.Cell.WrapClearance is null && CanReflowCell(measured))
                    {
                        cellCandidates ??= new(ReferenceEqualityComparer.Instance);
                        if (!cellCandidates.TryGetValue(measured.Cell.Cell, out var candidates))
                            cellCandidates.Add(measured.Cell.Cell, candidates = []);
                        candidates.Add(new(i, drawing, cellLine, band, measured));
                    }
                    if (!SharesCellForeground(exclusion, foreground))
                    {
                        layouts[i] = placed with { ApproximatesCellWrap = true };
                        continue;
                    }
                }
                layouts[i] = OmitCellPicture(placed);
            }
        }

        if (placedCellWraps is not null)
            foreach (var (cell, wraps) in placedCellWraps)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var bands = wraps.Select(wrap => wrap.Band).ToList();
                DocxVerticalWrapBand.SortAndMerge(bands, cancellationToken);
                bool clear = CellLinesClearBands(cell, bands, cancellationToken);
                foreach (var (index, _, clearance) in wraps)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var drawing = layouts[index];
                    layouts[index] = clear ? drawing with { CellWrapClearance = clearance } : OmitCellPicture(drawing);
                }
            }

        if (cellCandidates is not null)
            foreach (var (cell, candidates) in cellCandidates)
            {
                if (MeasureCellWrapClearance(cell, candidates, pages, textMeasurer, defaultTabStopPoints,
                    paragraphSpacingScale, cancellationToken) is not { } clearance) continue;
                foreach (var candidate in candidates)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (clearance.Pictures.ContainsKey(candidate.Drawing))
                        layouts[candidate.DrawingIndex] = layouts[candidate.DrawingIndex] with { CellWrapClearance = clearance };
                }
            }
        return layouts;
    }

    internal static bool IsPlainParagraphWrapPicture(DocxFloatingDrawing drawing) =>
        drawing is { Image: { Opacity: > 0d } picture, TextBoxBodyElements.Count: 0 } &&
        IsUntransformedEmbeddedPicture(picture) && OoxImageDecoder.CanDecodePixels(picture.ContentType, picture.Bytes!);

    private static bool IsCellWrapPicture(DocxFloatingDrawing drawing) =>
        drawing.WrapKind == DocxFloatingWrapKind.TopAndBottom && drawing.Image is { RotationDegrees: 0d } &&
        OoxBoolean.IsTrue(drawing.LayoutInCellValue) &&
        string.Equals(drawing.EffectiveHorizontalRelativeFromValue, "character", StringComparison.OrdinalIgnoreCase) &&
        string.Equals(drawing.EffectiveVerticalRelativeFromValue, "line", StringComparison.OrdinalIgnoreCase);

    internal static DocxLayout PlaceRepeatedHeaderDrawings(DocxLayout layout, double scale, CancellationToken token)
    {
        Dictionary<DocxParagraphDrawingOwner, List<DocxFloatingDrawingLayout>>? sources = null;
        foreach (var original in layout.FloatingDrawings)
        {
            token.ThrowIfCancellationRequested();
            var drawing = original.Drawing;
            if (drawing.ParagraphOwner is not { } owner ||
                (drawing.TextBoxBodyElements.Count == 0 ? drawing.Image is null : original.TextBoxLayout is null) ||
                (drawing.WrapKind is not (null or DocxFloatingWrapKind.None) && !IsCellWrapPicture(drawing)))
                continue;
            sources ??= new();
            if (!sources.TryGetValue(owner, out var drawings)) sources.Add(owner, drawings = []);
            drawings.Add(original);
        }
        if (sources is null) return layout;

        Dictionary<DocxFloatingDrawing, List<DocxFloatingDrawingLayout>>? repeats = null;
        for (int pageIndex = 0; pageIndex < layout.Pages.Count; pageIndex++)
        {
            token.ThrowIfCancellationRequested();
            var page = layout.Pages[pageIndex];
            foreach (var item in page.Items)
            {
                token.ThrowIfCancellationRequested();
                if (item is not DocxTableRowLayout { IsRepeatedHeader: true } row) continue;
                Dictionary<DocxDrawingTextSource, DocxDrawingTextFrame>? textFrames = null;
                Dictionary<DocxParagraphDrawingOwner, DocxTextLineLayout>? paragraphLines = null;
                int? column = ResolveItemColumnIndex(page, row);
                foreach (var (anchor, clip, _, cell, _) in EnumerateCellDrawingAnchors(row, null, token))
                {
                    if (!sources.TryGetValue(anchor.Owner, out var drawings)) continue;
                    if (textFrames is null)
                    {
                        textFrames = new();
                        paragraphLines = new();
                        foreach (var (line, _) in DocxTableCellClipGeometry.EnumerateCellLines(row, null, token, includeDrawingFrames: true))
                        {
                            AddDrawingTextFrames(textFrames, page, pageIndex, line, token);
                            if (line is { IsFirstParagraphLine: true, SourceParagraph: { } paragraph })
                                foreach (var owner in paragraph.DrawingOwners)
                                {
                                    token.ThrowIfCancellationRequested();
                                    paragraphLines.TryAdd(owner, line);
                                }
                        }
                    }
                    var bounds = new DocxLayoutSourceBlockBounds(pageIndex, pageIndex, column, anchor.Top, anchor.Bottom)
                        { AnchorTextLine = paragraphLines!.GetValueOrDefault(anchor.Owner) };
                    foreach (var original in drawings)
                    {
                        token.ThrowIfCancellationRequested();
                        var drawing = original.Drawing;
                        DocxDrawingTextFrame? frame = drawing.TextSource is { } source && textFrames.TryGetValue(source, out var found)
                            ? found : null;
                        // The header's source content keeps its single
                        // measurement. Only the drawing reference frame moves.
                        var copy = CreateFloatingDrawingLayout(drawing, page, pageIndex, pageIndex, pageIndex, column,
                            bounds, story: null, pageCount: null, textMeasurer: null, WordDefaultTabStopPoints, scale,
                            token, textFrame: frame, measuredTextBox: original.TextBoxLayout);
                        if (IsCellWrapPicture(drawing))
                        {
                            // Repeated rows already have their admitted height.
                            // As for the source heading, keep a nonoverlapping band.
                            bool clearsCell = frame is { } line && MeasureCellForeground(cell, token) is { } foreground &&
                                TryMeasureCellPicture(copy, line, clip, scale, out var band) &&
                                !SharesCellForeground(band, foreground);
                            copy = clearsCell ? copy with { ApproximatesCellWrap = true } : OmitCellPicture(copy);
                        }
                        repeats ??= new(ReferenceEqualityComparer.Instance);
                        if (!repeats.TryGetValue(drawing, out var copies)) repeats.Add(drawing, copies = []);
                        copies.Add(copy);
                    }
                }
            }
        }
        if (repeats is null) return layout;

        // Keep document order as the tie-breaker for equal drawing z-orders.
        var placements = new List<DocxFloatingDrawingLayout>(layout.FloatingDrawings.Count);
        foreach (var original in layout.FloatingDrawings)
        {
            token.ThrowIfCancellationRequested();
            placements.Add(original);
            if (repeats.TryGetValue(original.Drawing, out var copies)) placements.AddRange(copies);
        }
        return layout with { FloatingDrawings = placements };
    }

    private static bool SharesCellForeground(PdfRectangle band, PdfRectangle foreground) =>
        band.X < foreground.X + foreground.Width && band.X + band.Width > foreground.X &&
        band.Y < foreground.Y + foreground.Height && band.Y + band.Height > foreground.Y;

    private static DocxFloatingDrawingLayout OmitCellPicture(DocxFloatingDrawingLayout drawing) => drawing with
    {
        PlacedX = null, PlacedTop = null, SourcePositionLine = null,
        WrapExclusionX = null, WrapExclusionTop = null, WrapExclusionWidth = null, WrapExclusionHeight = null
    };

    private readonly record struct DocxDrawingTextFrame(
        int PageIndex, int? ColumnIndex, double CharacterX, double Top, double Bottom, DocxTextLineLayout Line);

    private sealed record DocxMeasuredCellAnchor(DocxLayoutSourceBlockBounds Bounds, DocxTableCellClipSnapshot Clip,
        DocxTableCellLayout Cell, DocxTableRowLayout Row, double? DrawingOnlyAlignmentOffset, bool HiddenRectangleUsesFollowingLine);

    private static bool TryMeasureCellPicture(DocxFloatingDrawingLayout drawing, DocxDrawingTextFrame source,
        DocxTableCellClipSnapshot clip, double scale, out PdfRectangle exclusion)
    {
        exclusion = default;
        if (drawing.WrapExclusionX is not double x ||
            drawing.WrapExclusionTop is not double top || drawing.WrapExclusionWidth is not double width ||
            drawing.WrapExclusionHeight is not double height || drawing.PlacedX is not double pictureX ||
            drawing.PlacedTop is not double pictureTop || drawing.ExtentWidthPoints is not > 0d ||
            drawing.ExtentHeightPoints is not > 0d) return false;

        // Both references are measured in cell coordinates. The authored
        // offsets and extent scale once around those references in Review.
        pictureX = ProjectX(pictureX);
        pictureTop = ProjectY(pictureTop);
        double pictureWidth = drawing.ExtentWidthPoints.Value * scale;
        double pictureBottom = pictureTop - drawing.ExtentHeightPoints.Value * scale;
        double left = Math.Min(pictureX, ProjectX(x));
        double right = Math.Max(pictureX + pictureWidth, ProjectX(x + width));
        double bottom = Math.Min(pictureBottom, ProjectY(top - height));
        top = Math.Max(pictureTop, ProjectY(top));
        exclusion = new(left, bottom, right - left, top - bottom);
        return DocxTableCellClipGeometry.ContainsHorizontalRange(clip, pictureX, pictureWidth) &&
            DocxTableCellClipGeometry.ContainsVerticalRange(clip, pictureBottom, pictureTop);

        double ProjectX(double position) => source.CharacterX + (position - source.CharacterX) * scale;
        double ProjectY(double position) => source.Top + (position - source.Top) * scale;
    }

    private static PdfRectangle? MeasureCellForeground(DocxTableCellLayout cell, CancellationToken token)
    {
        if (cell.NestedRows.Count != 0 || cell.InlineTextBoxes.Count != 0) return null;
        double left = double.PositiveInfinity, bottom = double.PositiveInfinity;
        double right = double.NegativeInfinity, top = double.NegativeInfinity;
        foreach (var line in cell.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) continue;
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lineBottom, out double lineTop) ||
                !double.IsFinite(line.X) || !double.IsFinite(line.Width) || line.Width < 0d) return null;
            Include(line.X, lineBottom, line.X + line.Width, lineTop);
            foreach (var segment in line.Segments)
            {
                token.ThrowIfCancellationRequested();
                if (segment.Role != DocxTextSegmentRole.JustificationSpace)
                    Include(segment.X, lineBottom, segment.X + segment.Width, lineTop);
            }
            foreach (var extent in line.InlineSourceExtents)
            {
                token.ThrowIfCancellationRequested();
                Include(line.X + extent.StartOffset, lineBottom, line.X + extent.EndOffset, lineTop);
            }
        }
        foreach (var image in cell.InlineImages)
        {
            token.ThrowIfCancellationRequested();
            if (image.Image.RotationDegrees != 0d) return null;
            Include(image.X, image.Y, image.X + image.Width, image.Y + image.Height);
        }
        return double.IsFinite(left) && double.IsFinite(right) && double.IsFinite(bottom) && double.IsFinite(top)
            ? new(left, bottom, right - left, top - bottom) : null;

        void Include(double minX, double minY, double maxX, double maxY)
        {
            left = Math.Min(left, minX);
            bottom = Math.Min(bottom, minY);
            right = Math.Max(right, maxX);
            top = Math.Max(top, maxY);
        }
    }

    private static Dictionary<DocxDrawingTextSource, DocxDrawingTextFrame> IndexDrawingTextFrames(
        IReadOnlyList<DocxLayoutPage> pages, CancellationToken token)
    {
        var frames = new Dictionary<DocxDrawingTextSource, DocxDrawingTextFrame>();
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++)
        {
            token.ThrowIfCancellationRequested();
            var page = pages[pageIndex];
            foreach (var (line, _) in DocxTableCellClipGeometry.EnumerateBodyLines(page.Items, token, includeDrawingFrames: true))
                AddDrawingTextFrames(frames, page, pageIndex, line, token);
        }
        return frames;
    }

    private static void AddDrawingTextFrames(Dictionary<DocxDrawingTextSource, DocxDrawingTextFrame> frames,
        DocxLayoutPage page, int pageIndex, DocxTextLineLayout line, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (line.LineHeight is not { } height || line.DrawingTextPositions.Count == 0) return;
        int? column = ResolveItemColumnIndex(page, line);
        foreach (var position in line.DrawingTextPositions)
        {
            token.ThrowIfCancellationRequested();
            double top = line.BaselineY + position.BaselineInset;
            frames.TryAdd(position.Source, new(pageIndex, column, line.X + position.OffsetX, top, top - height, line));
        }
    }

    // Text wrapping uses offsets in its concatenated, visible spans. Project
    // the authored positions monotonically without adding a wrapping token.
    private static IReadOnlyList<(DocxDrawingTextPosition Source, int Offset)> ProjectDrawingTextPositions(
        DocxParagraph paragraph, IReadOnlyList<DocxTextSpan> spans, CancellationToken token)
    {
        var positions = paragraph.DrawingTextPositions;
        if (positions.Count == 0 || paragraph.Images.Count != 0 ||
            paragraph.Equations.Count != 0 || paragraph.InlineTextBoxes.Count != 0) return [];
        var result = new (DocxDrawingTextPosition Source, int Offset)[positions.Count];
        int spanIndex = 0, prefix = 0;
        for (int index = 0; index < positions.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var position = positions[index];
            int offset = 0;
            while (spanIndex < spans.Count)
            {
                token.ThrowIfCancellationRequested();
                var span = spans[spanIndex];
                if (span.SourceTextRunIndex > position.RunIndex) break;
                if (span.SourceTextRunIndex == position.RunIndex &&
                    span.SourceTextOffsetInRun + span.Text.Length > position.TextOffset)
                {
                    offset = Math.Max(0, position.TextOffset - span.SourceTextOffsetInRun);
                    break;
                }
                prefix += span.Text.Length;
                spanIndex++;
            }
            result[index] = (position, prefix + offset);
        }
        return result;
    }

    // A boundary at the next wrapped start belongs to the next admitted line.
    // Use placed segment origins so alignment and tabs are already resolved.
    private static IReadOnlyList<DocxPlacedDrawingTextPosition> PlaceDrawingTextPositions(
        IReadOnlyList<(DocxDrawingTextPosition Source, int Offset)> positions, ref int next, int nextLineStart,
        double lineX, double lineWidth, double baselineInset, IReadOnlyList<DocxTextSegmentLayout> segments,
        CancellationToken token)
    {
        if (next >= positions.Count || positions[next].Offset >= nextLineStart) return [];
        var placed = new List<DocxPlacedDrawingTextPosition>();
        int segmentIndex = 0;
        while (next < positions.Count && positions[next].Offset < nextLineStart)
        {
            token.ThrowIfCancellationRequested();
            var source = positions[next++].Source;
            while (segmentIndex < segments.Count)
            {
                token.ThrowIfCancellationRequested();
                var segment = segments[segmentIndex];
                if (segment.Role != DocxTextSegmentRole.JustificationSpace &&
                    (segment.SourceTextRunIndex > source.RunIndex || segment.SourceTextRunIndex == source.RunIndex &&
                     segment.SourceTextOffsetInRun >= source.TextOffset)) break;
                segmentIndex++;
            }
            double offset = source.IsParagraphStart ? 0d :
                segmentIndex < segments.Count ? segments[segmentIndex].X - lineX : lineWidth;
            placed.Add(new(source.Source, offset, baselineInset));
        }
        return placed;
    }

    private static Dictionary<DocxParagraphDrawingOwner, DocxMeasuredCellAnchor> IndexBodyCellDrawingAnchors(
        IReadOnlyList<DocxLayoutPage> pages, bool usePrintedLines, CancellationToken cancellationToken)
    {
        var anchors = new Dictionary<DocxParagraphDrawingOwner, DocxMeasuredCellAnchor>();
        for (int pageIndex = 0; pageIndex < pages.Count; pageIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var page = pages[pageIndex];
            foreach (var item in page.Items)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (item is not DocxTableRowLayout row) continue;
                int? column = ResolveItemColumnIndex(page, row);
                bool admitted = false;
                foreach (var (anchor, clip, _, cell, ownerRow) in EnumerateCellDrawingAnchors(row, null, cancellationToken))
                    admitted |= anchors.TryAdd(anchor.Owner, new(new(pageIndex, pageIndex, column, anchor.Top, anchor.Bottom),
                        clip, cell, ownerRow, anchor.DrawingOnlyAlignmentOffset, anchor.FollowingParagraphIndex is not null));
                if (!usePrintedLines || !admitted) continue;

                // The row's finalized lines include its Review projection and
                // any movement inherited from nested tables or page fragments.
                foreach (var (line, _) in DocxTableCellClipGeometry.EnumerateCellLines(row, null, cancellationToken))
                {
                    if (line is not { IsFirstParagraphLine: true, SourceParagraph: { } paragraph }) continue;
                    foreach (var owner in paragraph.DrawingOwners)
                    {
                        if (anchors.TryGetValue(owner, out var anchor) && anchor.Bounds.FirstPageIndex == pageIndex && anchor.Bounds.AnchorTextLine is null)
                            anchors[owner] = anchor with { Bounds = anchor.Bounds with { AnchorTextLine = line } };
                    }
                }
            }
        }
        return anchors;
    }

    private static IEnumerable<DocxFloatingDrawingLayout> CreateStaticFloatingDrawingLayouts(
        DocxSelectedStaticDrawings selectedDrawings,
        DocxStoryId story,
        DocxLayoutPage page,
        int pageIndex,
        int pageCount,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        CancellationToken cancellationToken,
        DocxStaticStoryLayoutResult? placedStory,
        IDocxTextMeasurer? unscaledTextMeasurer,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        DocxAnchorReferenceFrame? headerMarginFrame)
    {
        Dictionary<DocxParagraphDrawingOwner, (DocxPlacedDrawingAnchor Anchor, DocxStaticAnchorY Frame,
            PdfRectangle Clip, DocxTableCellLayout? DirectCell)>? cellAnchors = null;
        Dictionary<DocxDrawingTextSource, DocxDrawingTextFrame>? textFrames = null;
        foreach (DocxFloatingDrawing drawing in selectedDrawings.Drawings)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (placedStory?.WrappedHeaderRectangle is { } wrapped && ReferenceEquals(wrapped.Drawing, drawing))
            {
                yield return wrapped;
                continue;
            }
            DocxLayoutSourceBlockBounds? sourceBlock = null;
            DocxLayoutSourceBlockBounds? paragraphReference = null;
            DocxStaticAnchorY? anchorY = null;
            PdfRectangle? cellClip = null;
            DocxTableCellLayout? directStaticCell = null;
            if (drawing.ParagraphOwner is { } owner && placedStory is not null)
            {
                if (placedStory.DrawingAnchors is { } anchors && anchors.TryGetValue(owner, out var anchor))
                {
                    sourceBlock = new(pageIndex, pageIndex, null, anchor.Top, anchor.Bottom);
                    paragraphReference = ResolveBeforeSpacingDrawingReference(drawing, sourceBlock,
                        anchor.OpeningBeforeSpacing, paragraphSpacingScale);
                    anchorY = placedStory.DrawingAnchorsUseDesignY ? DocxStaticAnchorY.Design : DocxStaticAnchorY.Text;
                }
                else if (placedStory.TableRows.Count > 0)
                {
                    if (cellAnchors is null)
                    {
                        cellAnchors = new();
                        foreach (var row in placedStory.TableRows)
                        foreach (var (cellAnchor, clip, physicalY, ownedCell, ownerRow) in EnumerateCellDrawingAnchors(row, null, cancellationToken))
                            cellAnchors.TryAdd(cellAnchor.Owner, (cellAnchor,
                                physicalY ? DocxStaticAnchorY.Physical : DocxStaticAnchorY.Text,
                                new(clip.X, clip.Y, clip.Width, clip.Height), ReferenceEquals(row, ownerRow) ? ownedCell : null));
                    }
                    if (cellAnchors.TryGetValue(owner, out var cell))
                    {
                        var aligned = AlignStaticCellPicture(drawing, cell.Anchor, cell.DirectCell, page, paragraphSpacingScale);
                        sourceBlock = new(pageIndex, pageIndex, null, aligned.Top, aligned.Bottom);
                        anchorY = cell.Frame;
                        cellClip = cell.Clip;
                        directStaticCell = cell.DirectCell;
                    }
                }
            }
            DocxDrawingTextFrame? textFrame = null;
            if (placedStory is not null && drawing.NeedsSourcePosition &&
                drawing.WrapKind == DocxFloatingWrapKind.None && drawing.TextSource is { } source)
            {
                if (textFrames is null)
                {
                    textFrames = new();
                    foreach (var line in placedStory.TextLines)
                        AddDrawingTextFrames(textFrames, page, pageIndex, line, cancellationToken);
                    foreach (var row in placedStory.TableRows)
                    foreach (var (line, _) in DocxTableCellClipGeometry.EnumerateCellLines(row, null, cancellationToken))
                        AddDrawingTextFrames(textFrames, page, pageIndex, line, cancellationToken);
                }
                if (textFrames.TryGetValue(source, out var frame) &&
                    (paragraphSpacingScale == 1d || !placedStory.DrawingAnchorsUseDesignY || frame.Line.StaticStoryUsesPhysicalY))
                    textFrame = frame;
            }
            var placement = CreateFloatingDrawingLayout(
                drawing,
                page,
                pageStartIndex: pageIndex,
                pageEndIndex: pageIndex,
                anchorPageIndex: pageIndex,
                anchorColumnIndex: null,
                sourceBlock: sourceBlock,
                story: story,
                pageCount: pageCount,
                textMeasurer: textMeasurer,
                defaultTabStopPoints: defaultTabStopPoints,
                paragraphSpacingScale: paragraphSpacingScale,
                cancellationToken: cancellationToken,
                unscaledTextMeasurer: unscaledTextMeasurer,
                mathEquations: mathEquations,
                textFrame: textFrame, paragraphReferenceBounds: paragraphReference, headerMarginFrame: headerMarginFrame,
                directStaticCell: directStaticCell) with { StaticAnchorY = anchorY, CellClip = cellClip };
            // A horizontal rule has no occupied height. Its stroke must stay
            // wholly in the header area, clear of the separate body layer.
            if (drawing.IsPageHeaderWrapRectangle || drawing.HeaderRuleStroke is { } stroke &&
                (paragraphSpacingScale != 1d ||
                 placement is not { PlacedX: >= 0d and double left, PlacedTop: double center, ExtentWidthPoints: > 0d and double width } ||
                 left + width > page.Width || center + stroke.Width / 2d > page.Height ||
                 center - stroke.Width / 2d < page.Height - page.MarginTop))
                placement = placement with { PlacedX = null, PlacedTop = null };
            yield return placement;
        }
    }

    private static DocxLayoutSourceBlockBounds? ResolveBeforeSpacingDrawingReference(DocxFloatingDrawing drawing,
        DocxLayoutSourceBlockBounds source, double before, double paragraphSpacingScale)
    {
        if (!(before > 0d) || paragraphSpacingScale != 1d ||
            drawing is not { WrapKind: DocxFloatingWrapKind.None, EffectiveVerticalRelativeFromValue: "paragraph",
                VerticalOffsetFraction: null, IsLegacyParagraphFrame: false, Image: null, UsesTextBoxShapeAutoFit: false,
                TextBoxBodyElements: [DocxParagraphElement { Paragraph: { } text }] } ||
            !string.IsNullOrEmpty(drawing.EffectiveVerticalAlignValue) || ReadEmuPoints(drawing.VerticalOffsetValue) is null ||
            !DocxPlainBodyFrame.HasPlainTextContent(text))
            return null;

        // Only the drawing reference includes the opening spacing. Text,
        // wraps and reserves still consume the original measured paragraph.
        return source with { VerticalTop = source.VerticalTop + before };
    }

    private static DocxPlacedDrawingAnchor AlignStaticCellPicture(DocxFloatingDrawing drawing, DocxPlacedDrawingAnchor anchor,
        DocxTableCellLayout? cell, DocxLayoutPage page, double paragraphSpacingScale)
    {
        if (paragraphSpacingScale != 1d || cell is not { DrawingAnchors.Count: 1 } ||
            anchor.DrawingOnlyAlignmentOffset is not (> 0d and double alignment) ||
            drawing is not { WrapKind: DocxFloatingWrapKind.None, EffectiveVerticalRelativeFromValue: "paragraph",
                VerticalOffsetFraction: null } || !string.IsNullOrEmpty(drawing.EffectiveVerticalAlignValue) ||
            !OoxBoolean.IsTrue(drawing.LayoutInCellValue) ||
            ReadEmuPoints(drawing.VerticalOffsetValue) is not (> 0d and double offset) ||
            ReadEmuPoints(drawing.ExtentCyValue) is not (> 0d and double height) ||
            !IsPlainParagraphWrapPicture(drawing))
            return anchor;

        // Start from the unaligned paragraph. The larger occupied extent
        // controls alignment, but a no-wrap drawing leaves the row height alone.
        double pictureBottom = anchor.Top + alignment - offset - height;
        double freeBelowPicture = Math.Max(0d, pictureBottom - cell.Y - cell.ContentPaddingBottom);
        double applied = Math.Min(alignment, ResolveVerticalContentOffset(cell.Cell, freeBelowPicture));
        if (!(pictureBottom - applied >= 0d && pictureBottom - applied + height <= page.Height))
            return anchor;
        return anchor.TranslateY(alignment - applied);
    }

    private static IEnumerable<(DocxPlacedDrawingAnchor Anchor, DocxTableCellClipSnapshot Clip, bool PhysicalY, DocxTableCellLayout Cell, DocxTableRowLayout Row)> EnumerateCellDrawingAnchors(
        DocxTableRowLayout row, DocxTableCellClipSnapshot? parent, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        foreach (var cell in row.Cells)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (cell.VisualOwnership != DocxTableCellVisualOwnership.OwnCell) continue;
            var clip = DocxTableCellClipGeometry.Resolve(row, cell, parent);
            if (!(clip.Width > 0d && clip.Height > 0d)) continue;
            foreach (var anchor in cell.DrawingAnchors)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (double.IsFinite(anchor.Top) && double.IsFinite(anchor.Bottom) && anchor.Top >= anchor.Bottom &&
                    anchor.Top >= clip.Y - .000001d && anchor.Bottom <= clip.Y + clip.Height + .000001d)
                    yield return (anchor, clip, row.StaticStoryUsesPhysicalY, cell, row);
            }
            foreach (var nested in cell.NestedRows)
                foreach (var anchor in EnumerateCellDrawingAnchors(nested, clip, cancellationToken))
                    yield return anchor;
        }
    }

    internal static DocxFloatingDrawingLayout PlaceStaticAnchorInDesignFrame(
        DocxFloatingDrawingLayout drawing, double top, double bottom)
    {
        var placement = ResolveVerticalPlacement(new(top, bottom), drawing.ExtentHeightPoints,
            drawing.Drawing.EffectiveVerticalAlignValue, drawing.VerticalOffsetPoints);
        return drawing with
        {
            AnchorBlockVerticalTop = top, AnchorBlockVerticalBottom = bottom,
            VerticalReferenceTop = top, VerticalReferenceBottom = bottom,
            PlacedTop = placement.Position,
            WrapExclusionTop = drawing.WrapExclusionTop + (placement.Position - drawing.PlacedTop),
            StaticAnchorY = DocxStaticAnchorY.Design
        };
    }

    // Office defaults when bodyPr carries no explicit insets: 0.1in sides, 0.05in
    // top and bottom (w6a1d-tbx reference measures exactly these).
    private const long TextBoxDefaultHorizontalInsetEmu = 91440L;
    private const long TextBoxDefaultVerticalInsetEmu = 45720L;

    internal static (double Left, double Top, double Right, double Bottom) ResolveTextBoxContentInsets(DocxFloatingDrawing drawing) =>
        ResolveTextBoxContentInsets(drawing.TextBoxInsetLeftValue, drawing.TextBoxInsetTopValue,
            drawing.TextBoxInsetRightValue, drawing.TextBoxInsetBottomValue, drawing.TextBoxStrokeWidthEmuValue);

    internal static (double Left, double Top, double Right, double Bottom) ResolveTextBoxContentInsets(DocxInlineTextBox box) =>
        ResolveTextBoxContentInsets(box.TextBoxInsetLeftValue, box.TextBoxInsetTopValue,
            box.TextBoxInsetRightValue, box.TextBoxInsetBottomValue, box.TextBoxStrokeWidthEmuValue);

    private static (double Left, double Top, double Right, double Bottom) ResolveTextBoxContentInsets(
        string? left, string? top, string? right, string? bottom, string? strokeWidth)
    {
        // The Word inline and floating probes put the content inside the outline.
        double halfStrokePoints = (ReadEmuPoints(strokeWidth) ?? 0d) / 2d;
        return (ReadInsetEmuPoints(left, TextBoxDefaultHorizontalInsetEmu) + halfStrokePoints,
            ReadInsetEmuPoints(top, TextBoxDefaultVerticalInsetEmu) + halfStrokePoints,
            ReadInsetEmuPoints(right, TextBoxDefaultHorizontalInsetEmu) + halfStrokePoints,
            ReadInsetEmuPoints(bottom, TextBoxDefaultVerticalInsetEmu) + halfStrokePoints);
    }

    // Inline boxes join the scaled body flow uniformly (Office: the w6-inline probe shows
    // the box 191.1 wide equals 252 times s with 9.1pt content), so extents and insets
    // scale with the layout spacing scale like every other fixed design length (W6-a1).
    // Content measures with the ambient (scaled on WC pages) measurer; no raw threading
    // and no emission map apply: coordinates are absolute flow space from birth.
    internal static DocxInlineTextBoxLayout? CreateInlineTextBoxLayout(
        DocxInlineTextBox textBox,
        int? sourceBlockIndex,
        double x,
        double width,
        double boxTop,
        DocxTextAlignment alignment,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        DocxPageNumber pageNumber,
        CancellationToken cancellationToken,
        int sourceParagraphIndex = 0,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null,
        int? pageCount = null)
    {
        if (!TryReadInlineBoxExtent(textBox, out double fileWidth, out double fileHeight))
        {
            return null;
        }

        var (insetLeft, insetTop, insetRight, insetBottom) = ResolveTextBoxContentInsets(textBox);
        double savedWidth = fileWidth * paragraphSpacingScale;
        double boxWidth = Math.Min(width, savedWidth);
        double contentWidth = Math.Max(1d, boxWidth - (insetLeft + insetRight) * paragraphSpacingScale);
        var story = new DocxRelatedStory(
            DocxRelatedStoryKind.TextBox,
            "inline-textbox",
            null,
            textBox.BodyElements,
            null);
        DocxRelatedStoryLayout? storyLayout = CreateTextBoxStoryLayout(
            story,
            contentWidth,
            textMeasurer,
            defaultTabStopPoints,
            paragraphSpacingScale,
            pageNumber: pageNumber,
            pageCount: pageCount,
            cancellationToken: cancellationToken,
            mathEquations: mathEquations);
        if (storyLayout is null)
        {
            return null;
        }

        double boxX = alignment switch
        {
            DocxTextAlignment.Center => x + Math.Max(0, width - boxWidth) / 2d,
            DocxTextAlignment.Right => x + Math.Max(0, width - boxWidth),
            _ => x
        };
        double contentX = boxX + insetLeft * paragraphSpacingScale;
        double contentTop = boxTop - insetTop * paragraphSpacingScale;
        double fittedHeight = storyLayout.ContentHeight + (insetTop + insetBottom) * paragraphSpacingScale;
        // Fit explicit Shape AutoFit boxes in normal flow before page admission.
        // A complete prose measurement at the saved width owns both insets.
        bool useFittedHeight = textBox.UsesTextBoxShapeAutoFit && boxWidth == savedWidth &&
            double.IsFinite(fittedHeight) && fittedHeight > 0d &&
            storyLayout.TextLines.Count != 0 && storyLayout.HasResolvedCounterInputs &&
            textBox.BackingPicture is null && textBox.BodyElements.All(IsProseParagraph);
        double savedHeight = fileHeight * paragraphSpacingScale;
        // The fixed viewport sets both the occupied height and the child clip.
        // Measure the full story so glyphs crossing the edge still clip in place.
        double boxHeight = textBox.HasFixedTextBoxFlowClip ? savedHeight :
            useFittedHeight ? fittedHeight : Math.Max(savedHeight, fittedHeight);
        bool positionExactPictures = paragraphSpacingScale == 1d && boxWidth == savedWidth &&
            textBox is { HasFixedTextBoxFlowClip: true, Revisions.Count: 0, BackingPicture: null } &&
            textBox.BodyElements is [DocxParagraphElement] && storyLayout.TextLines.Count == 1 &&
            storyLayout.InlineImages.Any(image => image.SourceParagraph is not null);
        return new DocxInlineTextBoxLayout(
            textBox,
            boxX,
            boxTop,
            boxWidth,
            boxHeight,
            ShiftTextLines(storyLayout.TextLines, contentTop, contentX),
            storyLayout.InlineImages
                .Select(image => image.Relocate(contentX + image.X, contentTop + image.Y, pageNumber.Physical))
                .ToArray(),
            ShiftTableRows(storyLayout.TableRows, contentTop, contentX),
            sourceBlockIndex,
            SourceParagraphIndex: sourceParagraphIndex,
            Story: null)
        {
            PrintScale = paragraphSpacingScale,
            PositionsExactPicturesInViewport = positionExactPictures
        };

        bool IsProseParagraph(DocxBodyElement element)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return element is DocxParagraphElement
            {
                Paragraph: { Images.Count: 0, InlineTextBoxes.Count: 0, DrawingOwners.Count: 0, Equations.Count: 0 }
            };
        }
    }
    private static bool TryReadInlineBoxExtent(DocxInlineTextBox box, out double width, out double height)
    {
        width = ReadEmuPoints(box.ExtentCxValue) ?? 0d;
        height = ReadEmuPoints(box.ExtentCyValue) ?? 0d;
        return width > 0d && height > 0d && box.BodyElements.Count != 0;
    }

    private static double ReadInsetEmuPoints(string? value, long defaultEmu)
    {
        return OoxUnits.EmuToPoints(OoxUnits.ReadCoordinateEmus(value) ?? defaultEmu);
    }

    private static DocxFloatingDrawingLayout CreateFloatingDrawingLayout(
        DocxFloatingDrawing drawing,
        DocxLayoutPage? anchorPage,
        int? pageStartIndex,
        int? pageEndIndex,
        int? anchorPageIndex,
        int? anchorColumnIndex,
        DocxLayoutSourceBlockBounds? sourceBlock,
        DocxStoryId? story,
        int? pageCount,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        CancellationToken cancellationToken,
        IDocxTextMeasurer? unscaledTextMeasurer = null,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null,
        DocxDrawingTextFrame? textFrame = null,
        DocxRelatedStoryLayout? measuredTextBox = null,
        DocxMeasuredCellAnchor? bodyCellAnchor = null,
        DocxLayoutSourceBlockBounds? paragraphReferenceBounds = null,
        DocxAnchorReferenceFrame? headerMarginFrame = null,
        DocxTableCellLayout? directStaticCell = null,
        bool hasBodyParagraphOwner = false, bool useCellContentEdge = false)
    {
        var simplePosition = drawing.SimplePositionPoints;
        // Paragraph-opening anchors also work when the body line uses the
        // ordered media path. That path publishes its first line frame.
        if (textFrame is null && story is null && paragraphSpacingScale == 1d &&
            drawing.WrapKind == DocxFloatingWrapKind.None && drawing.TextSource is { } source &&
            anchorPageIndex is int textPage &&
            sourceBlock?.AnchorTextLine is { SourceParagraph: { } paragraph, FirstLineInsetPoints: { } inset,
                LineHeight: { } height } line &&
            paragraph.DrawingTextPositions is [{ IsParagraphStart: true } first, ..] && ReferenceEquals(first.Source, source))
        {
            double top = line.BaselineY + inset;
            textFrame = new(textPage, anchorColumnIndex, line.X, top, top - height, line);
        }
        string? horizontalRelativeFrom = drawing.EffectiveHorizontalRelativeFromValue?.ToLowerInvariant();
        string? verticalRelativeFrom = drawing.EffectiveVerticalRelativeFromValue;
        string? horizontalAlign = drawing.EffectiveHorizontalAlignValue?.ToLowerInvariant();
        string? verticalAlign = drawing.EffectiveVerticalAlignValue;
        bool hasCharacterOffset = string.IsNullOrEmpty(horizontalAlign) &&
            (drawing.HorizontalOffsetValue is not null ||
                DocxFloatingDrawing.IsSupportedTextRelativePercentageOffset(horizontalRelativeFrom, drawing.HorizontalOffsetFraction, horizontal: true));
        double? extentWidth = ReadEmuPoints(drawing.ExtentCxValue);
        double? horizontalAbsoluteOffset = simplePosition?.X ?? ReadEmuPoints(drawing.HorizontalOffsetValue);
        bool isSquareCellShapeAutoFit = drawing.UsesTextBoxShapeAutoFit && bodyCellAnchor is not null &&
            drawing.SquareWrapSide == "bothsides" && OoxBoolean.IsTrue(drawing.LayoutInCellValue) &&
            (drawing.BehindDocumentValue is null || OoxBoolean.IsOff(drawing.BehindDocumentValue)) && drawing.Image is null;
        bool isFixedCellTextBox = bodyCellAnchor is not null && simplePosition is null &&
            drawing is { HasFixedTextBoxFlowClip: true, TextBoxBodyElements.Count: > 0,
                Image: null, Revisions.Count: 0 } && OoxBoolean.IsTrue(drawing.LayoutInCellValue);
        DocxAnchorReferenceFrame? horizontalReference = ResolveHorizontalReferenceFrame(
            horizontalRelativeFrom, anchorPage, anchorPageIndex,
            textFrame?.ColumnIndex ?? paragraphReferenceBounds?.FirstColumnIndex ?? sourceBlock?.FirstColumnIndex,
            hasCharacterOffset ? textFrame : null,
            (drawing.IsHiddenBodyAnchorRectangle || drawing.IsColumnOpeningWrapRectangle) && horizontalRelativeFrom == "column"
                ? anchorPage?.ResolveSourceColumnFrames(drawing.LayoutBlockIndex ?? drawing.SourceBlockIndex) : null);
        if (drawing.IsCellBackgroundRectangle && bodyCellAnchor is { Cell: { } backgroundCell })
        {
            // In-cell positioning uses the measured cell edge. No-wrap
            // background paint can extend across cells to the page edge.
            horizontalReference = new DocxAnchorReferenceFrame(backgroundCell.X, backgroundCell.X + backgroundCell.Width);
        }
        if (directStaticCell is { ContentPaddingLeft: 0d } staticCell && anchorPage is not null &&
            drawing.WrapKind == DocxFloatingWrapKind.None && horizontalRelativeFrom == "column" &&
            string.IsNullOrEmpty(horizontalAlign) && drawing.HorizontalOffsetFraction is null &&
            OoxBoolean.IsTrue(drawing.LayoutInCellValue) &&
            horizontalAbsoluteOffset is >= 0d and double cellOffset && extentWidth is > 0d and double cellPictureWidth &&
            staticCell.X + cellOffset >= 0d && staticCell.X + cellOffset + cellPictureWidth <= anchorPage.Width &&
            IsPlainParagraphWrapPicture(drawing))
        {
            // A no-wrap picture can overlay the cell edge. Its explicit column
            // offset still belongs to the cell, independently of the paint viewport.
            horizontalReference = new DocxAnchorReferenceFrame(staticCell.X, staticCell.X + staticCell.Width);
        }
        bool usesCellContentEdge = false;
        if ((isSquareCellShapeAutoFit || isFixedCellTextBox || useCellContentEdge) &&
            horizontalRelativeFrom == "column" && string.IsNullOrEmpty(horizontalAlign) &&
            drawing.HorizontalOffsetFraction is null && horizontalAbsoluteOffset is >= 0d &&
            extentWidth is > 0d && bodyCellAnchor is { Cell: { } cell })
        {
            // A fitting in-cell drawing takes its column offset from the
            // cell content edge, independently of paragraph indent and Y.
            double start = cell.X + cell.ContentPaddingLeft;
            double end = cell.X + cell.Width - cell.ContentPaddingRight;
            if (horizontalAbsoluteOffset.Value + extentWidth.Value <= end - start + .000001d)
            {
                horizontalReference = new DocxAnchorReferenceFrame(start, end);
                usesCellContentEdge = true;
            }
        }
        bool hasLineOffset = string.IsNullOrEmpty(verticalAlign) &&
            (drawing.VerticalOffsetValue is not null ||
                DocxFloatingDrawing.IsSupportedTextRelativePercentageOffset(verticalRelativeFrom, drawing.VerticalOffsetFraction, horizontal: false));
        DocxAnchorReferenceFrame? verticalReference = ResolveVerticalReferenceFrame(
            verticalRelativeFrom, anchorPage, anchorPageIndex, paragraphReferenceBounds ?? sourceBlock, hasLineOffset ? textFrame : null);
        if (drawing.AnchorAlignmentEffectExtentPoints is not null &&
            DocxFloatingDrawing.IsPageFacingVerticalAlignment(verticalRelativeFrom, verticalAlign) &&
            anchorPageIndex is int facingPage && anchorPage is { } sheet)
        {
            // The facing edge follows the physical sheet. The measured Word
            // page-relative inset is half the corresponding header or footer distance.
            bool alignsTop = (facingPage % 2 == 0) == (verticalAlign == "inside");
            verticalAlign = alignsTop ? "top" : "bottom";
            verticalReference = new DocxAnchorReferenceFrame(
                sheet.Height - ResolveHeaderDistance(sheet) / 2d, ResolveFooterDistance(sheet) / 2d);
        }
        if (useCellContentEdge && drawing.IsCellSquareWrapRectangle && horizontalAlign == "right" &&
            bodyCellAnchor is { Cell: { } squareCell })
            verticalReference = new(squareCell.Y + squareCell.Height - ResolveTableCellTopBorderContentInset(squareCell.Cell, paragraphSpacingScale),
                squareCell.Y + ResolveSquareCellBottomBorderWidth(squareCell.Cell));

        if (usesCellContentEdge && !isFixedCellTextBox && string.Equals(verticalRelativeFrom, "paragraph", StringComparison.OrdinalIgnoreCase) &&
            string.IsNullOrEmpty(verticalAlign) && drawing.VerticalOffsetValue is not null && drawing.VerticalOffsetFraction is null &&
            bodyCellAnchor is { Cell.Cell.VerticalAlignment: DocxTableCellVerticalAlignment.Center,
                DrawingOnlyAlignmentOffset: double alignment } && alignment > 0d &&
            verticalReference is { } paragraphFrame)
        {
            // In a drawing-only cell, centering shifts the empty line. The box
            // still takes its offset from the paragraph's unaligned origin.
            verticalReference = new(paragraphFrame.Start + alignment, paragraphFrame.End + alignment);
        }
        double? extentHeight = ReadEmuPoints(drawing.ExtentCyValue);
        double? horizontalOffset = horizontalAbsoluteOffset ?? horizontalReference?.Size * drawing.HorizontalOffsetFraction;
        double? verticalOffset = simplePosition?.Y ?? ResolveAnchorOffset(verticalReference, drawing.VerticalOffsetValue, drawing.VerticalOffsetFraction);
        var alignmentEffects = drawing.AnchorAlignmentEffectExtentPoints;
        if (alignmentEffects is not null)
        {
            if (drawing.HorizontalOffsetFraction is { } fractionX) horizontalOffset = horizontalReference?.Size * fractionX;
            if (drawing.VerticalOffsetFraction is { } fractionY) verticalOffset = verticalReference?.Size * fractionY;
        }
        double? distanceTop = ReadEmuPoints(drawing.DistanceTopValue);
        double? distanceBottom = ReadEmuPoints(drawing.DistanceBottomValue);
        double? distanceLeft = ReadEmuPoints(drawing.DistanceLeftValue);
        double? distanceRight = ReadEmuPoints(drawing.DistanceRightValue);
        if (anchorPageIndex is { } pageIndex && DocxFloatingDrawing.SupportsFacingPageHorizontalAlignment(horizontalRelativeFrom))
        {
            bool oddPage = pageIndex % 2 == 0;
            horizontalAlign = horizontalAlign switch
            {
                "inside" => oddPage ? "left" : "right",
                "outside" => oddPage ? "right" : "left",
                _ => horizontalAlign
            };
        }
        double? measurementWidth = drawing.HasIntrinsicLegacyFrameWidth ? horizontalReference?.Size : extentWidth;
        DocxRelatedStoryLayout? textBoxLayout = measuredTextBox ?? CreateFloatingTextBoxLayout(
            anchorPageIndex is { } index ? anchorPage?.GetPageNumber(index + 1) ?? new DocxPageNumber(index + 1) : null,
            measurementWidth);
        if (drawing.HasIntrinsicLegacyFrameWidth &&
            textBoxLayout is { HasResolvedCounterInputs: true, TextLines: [{ X: 0d, Width: > 0d and double lineWidth }] } &&
            lineWidth <= measurementWidth)
        {
            // The one measured line supplies both the wrapping extent and the paint viewport.
            extentWidth = lineWidth;
        }
        double? alignmentWidth = alignmentEffects is { } horizontalEffects && !string.IsNullOrEmpty(horizontalAlign)
            ? extentWidth + horizontalEffects.Left + horizontalEffects.Right : extentWidth;
        DocxAnchorPlacement horizontalPlacement = ResolveHorizontalPlacement(horizontalReference, alignmentWidth,
            horizontalAlign, horizontalOffset);
        if (alignmentEffects is { } xEffects &&
            (horizontalPlacement.Source == DocxAnchorPlacementSource.Align || drawing.HorizontalOffsetFraction is not null))
            horizontalPlacement = horizontalPlacement with { Position = horizontalPlacement.Position + xEffects.Left };
        if (drawing.IsLegacyParagraphFrame && extentHeight is null && textBoxLayout is { ContentHeight: > 0d } legacyFrame)
        {
            var (_, topInset, _, bottomInset) = ResolveTextBoxContentInsets(drawing);
            extentHeight = legacyFrame.ContentHeight + topInset + bottomInset;
        }
        DocxAnchorPlacement verticalPlacement;
        if (headerMarginFrame is { } margin && anchorPage is not null &&
            horizontalPlacement.Position is not null && extentHeight is > 0d and double pictureHeight &&
            verticalRelativeFrom == "margin" && verticalAlign is "center" or "bottom" &&
            drawing.WrapKind == DocxFloatingWrapKind.None &&
            OoxBoolean.IsTrue(drawing.BehindDocumentValue) &&
            drawing.TextBoxBodyElements.Count == 0 &&
            drawing.Image is { } picture && IsUntransformedEmbeddedPicture(picture) &&
            drawing.VerticalOffsetValue is null && drawing.VerticalOffsetFraction is null &&
            ResolveVerticalPlacement(margin, pictureHeight, verticalAlign, null) is { Position: double alignedTop } aligned &&
            alignedTop <= anchorPage.Height && alignedTop - pictureHeight >= 0d)
        {
            // The final header picture uses the already measured body edges,
            // without contributing to the static flow used to find those edges.
            verticalReference = margin;
            verticalPlacement = aligned;
        }
        else
        {
            double? alignmentHeight = alignmentEffects is { } verticalEffects && !string.IsNullOrEmpty(verticalAlign)
                ? extentHeight + verticalEffects.Top + verticalEffects.Bottom : extentHeight;
            verticalPlacement = ResolveVerticalPlacement(verticalReference, alignmentHeight, verticalAlign, verticalOffset);
            if (alignmentEffects is { } yEffects &&
                (verticalPlacement.Source == DocxAnchorPlacementSource.Align || drawing.VerticalOffsetFraction is not null))
                verticalPlacement = verticalPlacement with { Position = verticalPlacement.Position - yEffects.Top };
        }
        double? placedX = horizontalPlacement.Position;
        double? placedTop = verticalPlacement.Position;
        bool wrapsText = drawing.WrapKind is DocxFloatingWrapKind.Square or DocxFloatingWrapKind.Tight
            or DocxFloatingWrapKind.Through or DocxFloatingWrapKind.TopAndBottom;
        if (hasBodyParagraphOwner && wrapsText && paragraphSpacingScale == 1d &&
            anchorPageIndex.HasValue && anchorPage is { Height: double pageHeight } &&
            verticalRelativeFrom == "page" && verticalPlacement.Source == DocxAnchorPlacementSource.Offset &&
            simplePosition is null && drawing.VerticalOffsetValue is not null &&
            placedTop is double offsetTop && extentHeight is > 0d and double fittedHeight && fittedHeight <= pageHeight &&
            (offsetTop < fittedHeight || offsetTop > pageHeight) && placedX.HasValue &&
            !OoxBoolean.IsTrue(drawing.BehindDocumentValue) && IsPlainParagraphWrapPicture(drawing))
        {
            // Word fits a wrapping picture to the physical page. Paint and the
            // exclusion frame both take their position from this placement.
            placedTop = Math.Clamp(offsetTop, fittedHeight, pageHeight);
        }
        bool shrinkCellBox = isSquareCellShapeAutoFit && drawing.TextBoxBackingFill is { Alpha: 1d } &&
            drawing.TextBoxBodyElements is [DocxParagraphElement { Paragraph: {
                Images.Count: 0, InlineTextBoxes.Count: 0, Equations.Count: 0, DrawingOwners.Count: 0 } }] &&
            textBoxLayout is { TextLines.Count: > 0, HasResolvedCounterInputs: true };
        if (drawing.UsesTextBoxShapeAutoFit && (drawing.WrapKind == DocxFloatingWrapKind.None || shrinkCellBox) &&
            placedX.HasValue && placedTop.HasValue && extentHeight is { } savedHeight && savedHeight > 0d &&
            textBoxLayout is { ContentHeight: > 0d } box &&
            (verticalPlacement.Source == DocxAnchorPlacementSource.Offset ||
                string.Equals(verticalAlign, "top", StringComparison.OrdinalIgnoreCase)))
        {
            // A body box that does not wrap surrounding text takes its height
            // from the measured content. A stale backing can cover body text.
            var (_, topInset, _, bottomInset) = ResolveTextBoxContentInsets(drawing);
            double requiredHeight = box.ContentHeight + topInset + bottomInset;
            if (requiredHeight > 0d && double.IsFinite(requiredHeight))
            {
                if (shrinkCellBox)
                    extentHeight = Math.Min(savedHeight, requiredHeight);
                else if (hasBodyParagraphOwner && box.HasResolvedCounterInputs)
                    extentHeight = requiredHeight;
                else
                    extentHeight = Math.Max(savedHeight, requiredHeight);
            }
        }
        DocxWrapExclusionFrame? wrapExclusion = CreateWrapExclusionFrame();
        var layout = new DocxFloatingDrawingLayout(
            drawing,
            pageStartIndex,
            pageEndIndex,
            anchorPageIndex,
            anchorColumnIndex,
            sourceBlock?.VerticalTop,
            sourceBlock?.VerticalBottom,
            extentWidth,
            extentHeight,
            horizontalOffset,
            verticalOffset,
            distanceTop,
            distanceBottom,
            distanceLeft,
            distanceRight,
            horizontalReference?.Start,
            horizontalReference?.Size,
            verticalReference?.Start,
            verticalReference?.End,
            placedX,
            placedTop,
            horizontalPlacement.Source,
            verticalPlacement.Source,
            wrapExclusion?.X,
            wrapExclusion?.Top,
            wrapExclusion?.Width,
            wrapExclusion?.Height,
            story,
            textBoxLayout) { AnchorTextLine = sourceBlock?.AnchorTextLine, SourcePositionLine = textFrame?.Line };
        return shrinkCellBox && bodyCellAnchor is { Cell.Cell.IsVerticalMergeRestart: true } owner && anchorPage is not null
            ? layout with { CellWrapClearance = ResolveMergedCellBoxWrap(layout, owner, anchorPage, paragraphSpacingScale, cancellationToken) }
            : layout;

        DocxRelatedStoryLayout? CreateFloatingTextBoxLayout(DocxPageNumber? pageNumber, double? frameWidth)
        {
            if (drawing.TextBoxBodyElements.Count == 0 || frameWidth is not (> 0d and double width))
            {
                return null;
            }

            // Textbox content lays out in design space on scaled pages (Office: the tbxrev
            // probe shows Word center-scales design content to 9.1pt beside scaled body, so
            // breaks must come from raw 12pt advances in the unscaled content box). The
            // renderer maps design coordinates uniformly to emission space
            // (FloatingTextBoxEmissionMap); unit-scale pages keep the single-measurer path.
            // Frames stay unscaled in every mode.
            IDocxTextMeasurer? contentMeasurer = textMeasurer;
            double contentSpacingScale = textMeasurer is null ? 1d : paragraphSpacingScale;
            if (unscaledTextMeasurer is not null &&
                Math.Abs(paragraphSpacingScale - 1d) >= 0.000000001d)
            {
                contentMeasurer = unscaledTextMeasurer;
                contentSpacingScale = 1d;
            }

            var insets = ResolveTextBoxContentInsets(drawing);
            var openingTopBorder = drawing.TextBoxBodyElements[0] is DocxParagraphElement
                { Revisions.Count: 0, Paragraph: { TextBoxTopBorder: { Edge.Value: "single" } border,
                    SpacingBeforePoints: 0d, PropertyRevision: null } opening } &&
                paragraphSpacingScale == 1d && contentMeasurer is not null &&
                story is null && bodyCellAnchor is null && insets == (0d, 0d, 0d, 0d) &&
                drawing is { HasEffectFreeTextBoxFrame: true, Revisions.Count: 0, Image: null,
                    TextBoxBackingFill: null, TextBoxGradientBacking: null } &&
                !(drawing.TextBoxBodyElements.Count > 1 &&
                    drawing.TextBoxBodyElements[1] is DocxParagraphElement { Paragraph.HasParagraphBorders: true }) &&
                opening.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text)) &&
                extentHeight > border.SpacePoints + DocxTableBorderGeometry.ResolveParagraphNominalWidth(border.Edge)
                ? border : null;
            var boxStory = new DocxRelatedStory(
                DocxRelatedStoryKind.TextBox,
                "floating-drawing",
                drawing.ImageRelationshipId,
                drawing.TextBoxBodyElements,
                null);
            var layout = CreateTextBoxStoryLayout(
                boxStory,
                Math.Max(1d, width - insets.Left - insets.Right),
                contentMeasurer,
                defaultTabStopPoints,
                contentSpacingScale,
                pageNumber: pageNumber,
                pageCount: pageCount,
                cancellationToken: cancellationToken,
                mathEquations: mathEquations,
                hasFixedTextBoxFlowClip: paragraphSpacingScale == 1d && extentHeight is > 0d &&
                    drawing is { HasFixedTextBoxFlowClip: true, Revisions.Count: 0 },
                openingTopBorder: openingTopBorder);
            if (drawing.DropCapBaselineOffsetPoints is not { } authoredOffset) return layout;
            if (paragraphSpacingScale != 1d || extentHeight is not { } capHeight ||
                layout is not { TextLines: [{ Segments: [var glyph] } line] }) return null;

            // The authored shift moves the glyph inside its exact line slot.
            // The original run, intrinsic advance and three-line exclusion
            // retain the same measurement and font ownership.
            double exactBaseline = -DocxLineMetrics.ResolveBodyBaselineOffset(line.FontSize, capHeight, hasExplicitLineSpacing: true);
            return layout with
            {
                TextLines = [line with { Segments = [glyph with { BaselineOffsetY = exactBaseline + authoredOffset - line.BaselineY }] }]
            };
        }

        DocxWrapExclusionFrame? CreateWrapExclusionFrame()
        {
            if (!wrapsText ||
                placedX is not { } x ||
                placedTop is not { } top ||
                extentWidth is not { } width ||
                extentHeight is not { } height)
            {
                return null;
            }

            var (effectLeft, effectTop, effectRight, effectBottom) = drawing.WrapEffectExtentPoints;
            double leftDistance = (distanceLeft ?? 0d) + effectLeft;
            double rightDistance = (distanceRight ?? 0d) + effectRight;
            double topDistance = (distanceTop ?? 0d) + effectTop;
            double bottomDistance = (distanceBottom ?? 0d) + effectBottom;
            return new DocxWrapExclusionFrame(
                x - leftDistance,
                top + topDistance,
                width + leftDistance + rightDistance,
                height + topDistance + bottomDistance);
        }
    }

    private static DocxAnchorPlacement ResolveHorizontalPlacement(
        DocxAnchorReferenceFrame? reference,
        double? extentWidth,
        string? alignValue,
        double? offset)
    {
        if (reference is null || extentWidth is null)
        {
            return new DocxAnchorPlacement(null, DocxAnchorPlacementSource.MissingReferenceOrExtent);
        }

        return alignValue switch
        {
            "left" => new DocxAnchorPlacement(reference.Start, DocxAnchorPlacementSource.Align),
            "center" => new DocxAnchorPlacement(reference.Start + Math.Max(0d, reference.Size - extentWidth.Value) / 2d, DocxAnchorPlacementSource.Align),
            "right" => new DocxAnchorPlacement(reference.End - extentWidth.Value, DocxAnchorPlacementSource.Align),
            null when offset is not null => new DocxAnchorPlacement(reference.Start + offset.Value, DocxAnchorPlacementSource.Offset),
            "" when offset is not null => new DocxAnchorPlacement(reference.Start + offset.Value, DocxAnchorPlacementSource.Offset),
            _ => new DocxAnchorPlacement(null, DocxAnchorPlacementSource.Unsupported)
        };
    }

    private static DocxAnchorPlacement ResolveVerticalPlacement(
        DocxAnchorReferenceFrame? reference,
        double? extentHeight,
        string? alignValue,
        double? offset)
    {
        if (reference is null || extentHeight is null)
        {
            return new DocxAnchorPlacement(null, DocxAnchorPlacementSource.MissingReferenceOrExtent);
        }

        return alignValue?.ToLowerInvariant() switch
        {
            "top" => new DocxAnchorPlacement(reference.Start, DocxAnchorPlacementSource.Align),
            "center" => new DocxAnchorPlacement(reference.End + (reference.Size + extentHeight.Value) / 2d, DocxAnchorPlacementSource.Align),
            "bottom" => new DocxAnchorPlacement(reference.End + extentHeight.Value, DocxAnchorPlacementSource.Align),
            null when offset is not null => new DocxAnchorPlacement(reference.Start - offset.Value, DocxAnchorPlacementSource.Offset),
            "" when offset is not null => new DocxAnchorPlacement(reference.Start - offset.Value, DocxAnchorPlacementSource.Offset),
            _ => new DocxAnchorPlacement(null, DocxAnchorPlacementSource.Unsupported)
        };
    }

    private static DocxAnchorReferenceFrame? ResolveHorizontalReferenceFrame(
        string? reference,
        DocxLayoutPage? page,
        int? pageIndex,
        int? sourceColumnIndex,
        DocxDrawingTextFrame? textFrame,
        IReadOnlyList<DocxLayoutColumnFrame>? sourceFrames = null)
    {
        if (page is null)
        {
            return null;
        }

        var frames = sourceFrames ?? page.ColumnFrames;
        return ResolveFacingMargin(reference, pageIndex, "leftmargin", "rightmargin") switch
        {
            "page" => new DocxAnchorReferenceFrame(0d, page.Width),
            "margin" => new DocxAnchorReferenceFrame(page.MarginLeft, page.Width - page.MarginRight),
            "leftmargin" => new DocxAnchorReferenceFrame(0d, page.MarginLeft),
            // The review lane reserves body width without moving the physical margin band.
            "rightmargin" => new DocxAnchorReferenceFrame(page.Width - page.MarginRight + page.MarkupMarginReservePoints, page.Width),
            "column" when frames.Count == 1 => new DocxAnchorReferenceFrame(frames[0].X, frames[0].X + frames[0].Width),
            "column" when sourceColumnIndex is { } columnIndex && columnIndex >= 0 && columnIndex < frames.Count =>
                new DocxAnchorReferenceFrame(frames[columnIndex].X, frames[columnIndex].X + frames[columnIndex].Width),
            "character" when textFrame is { } frame => new(frame.CharacterX, frame.CharacterX),
            _ => null
        };
    }

    private static DocxAnchorReferenceFrame? ResolveVerticalReferenceFrame(
        string? relativeFrom,
        DocxLayoutPage? page,
        int? pageIndex,
        DocxLayoutSourceBlockBounds? sourceBlock,
        DocxDrawingTextFrame? textFrame)
    {
        if (page is null)
        {
            return null;
        }

        return ResolveFacingMargin(relativeFrom?.ToLowerInvariant(), pageIndex, "topmargin", "bottommargin") switch
        {
            "page" => new DocxAnchorReferenceFrame(page.Height, 0d),
            "margin" => new DocxAnchorReferenceFrame(page.Height - page.MarginTop, page.MarginBottom),
            "topmargin" => new DocxAnchorReferenceFrame(page.Height, page.Height - page.MarginTop),
            "bottommargin" => new DocxAnchorReferenceFrame(page.MarginBottom, 0d),
            "paragraph" when sourceBlock is not null => new DocxAnchorReferenceFrame(sourceBlock.VerticalTop, sourceBlock.VerticalBottom),
            "line" when textFrame is { } frame => new(frame.Top, frame.Bottom),
            _ => null
        };
    }

    private static string? ResolveFacingMargin(string? reference, int? pageIndex, string first, string last)
    {
        if (pageIndex is not int index) return reference;
        bool oddPage = index % 2 == 0;
        return reference switch
        {
            "insidemargin" => oddPage ? first : last,
            "outsidemargin" => oddPage ? last : first,
            _ => reference
        };
    }

    private static Dictionary<int, DocxFloatingDrawing>? IndexHiddenBodyAnchorRectangles(DocxDocument document, CancellationToken token)
    {
        Dictionary<int, DocxFloatingDrawing>? index = null;
        foreach (var drawing in document.FloatingDrawings)
        {
            token.ThrowIfCancellationRequested();
            if (drawing.IsHiddenBodyAnchorRectangle && drawing.HasBodyParagraphOwner(document.BodyElements) &&
                (drawing.LayoutBlockIndex ?? drawing.SourceBlockIndex) is int block)
                (index ??= []).TryAdd(block, drawing);
        }
        return index;
    }

    private static Dictionary<DocxDrawingTextSource, DocxFloatingDrawing?> IndexParagraphRectangularPictures(
        DocxDocument document, CancellationToken cancellationToken)
    {
        var index = new Dictionary<DocxDrawingTextSource, DocxFloatingDrawing?>();
        foreach (var drawing in document.FloatingDrawings)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (drawing.TextSource is { } source && UsesParagraphRectangularPicture(drawing, document.BodyElements) &&
                !index.TryAdd(source, drawing))
                index[source] = null;
        }
        return index;
    }

    private bool CanRecoverParagraphPictureOnFreshPage(DocxFloatingDrawing drawing, DocxLayoutPage page,
        int pageIndex, double paragraphTop, double freshTop, double fragmentHeight, CancellationToken cancellationToken)
    {
        if (drawing.Image is not { IsCroppedOut: false, RotationDegrees: 0d, Opacity: > 0d, Bytes: { Length: > 0 } bytes } image ||
            !OoxImageDecoder.CanDecodePixels(image.ContentType, bytes) ||
            !string.IsNullOrEmpty(drawing.EffectiveVerticalAlignValue) ||
            ReadEmuPoints(drawing.VerticalOffsetValue) is not double offset || offset < fragmentHeight ||
            drawing.HasFullImageContour && !HasFullWidthContour(drawing, page, pageIndex + 1))
            return false;

        // Both placements use the same picture resolver. Consider only a
        // physical overflow that a fresh frame can recover.
        var current = Place(pageIndex, paragraphTop);
        if (current is not { PlacedTop: double top, ExtentHeightPoints: > 0d and double currentHeight } ||
            top - currentHeight >= 0d) return false;

        var fresh = Place(pageIndex + 1, freshTop);
        return fresh is { PlacedX: >= 0d and double left, PlacedTop: double ceiling,
            ExtentWidthPoints: > 0d and double width, ExtentHeightPoints: > 0d and double height } &&
            left + width <= page.Width && ceiling <= page.Height && ceiling - height >= 0d;

        DocxFloatingDrawingLayout Place(int index, double origin) =>
            CreateFloatingDrawingLayout(drawing, page, index, index, index, 0,
                new DocxLayoutSourceBlockBounds(index, index, 0, origin, origin - fragmentHeight), story: null,
                pageCount: null, textMeasurer: null, defaultTabStopPoints: 0d, paragraphSpacingScale: 1d, cancellationToken);
    }

    internal static bool UsesParagraphRectangularPicture(DocxFloatingDrawing drawing, IReadOnlyList<DocxBodyElement> body) =>
        !drawing.NeedsSourcePosition && drawing.Image is { } image &&
        (drawing.SquareWrapSide is not null || drawing.HasFullImageContour && IsUntransformedEmbeddedPicture(image)) &&
        drawing.TextBoxBodyElements.Count == 0 &&
        string.Equals(drawing.EffectiveVerticalRelativeFromValue, "paragraph", StringComparison.OrdinalIgnoreCase) &&
        drawing.HasBodyParagraphOwner(body);

    private static bool HasFullWidthContour(DocxFloatingDrawing drawing, DocxLayoutPage page, int pageIndex)
    {
        if (page.ColumnFrames.Count != 1 || !string.IsNullOrEmpty(drawing.EffectiveHorizontalAlignValue) ||
            ReadEmuPoints(drawing.HorizontalOffsetValue) is not double offset ||
            ReadEmuPoints(drawing.ExtentCxValue) is not (> 0d and double width)) return false;
        var reference = ResolveHorizontalReferenceFrame(drawing.EffectiveHorizontalRelativeFromValue?.ToLowerInvariant(),
            page, pageIndex, 0, null);
        var position = ResolveHorizontalPlacement(reference, width, null, offset);
        return position.Position is >= 0d and double left && left <= page.MarginLeft &&
            left + width >= page.Width - page.MarginRight && left + width <= page.Width;
    }

    private static double? ReadEmuPoints(string? value)
    {
        return long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long emu)
            ? OoxUnits.EmuToPoints(emu)
            : null;
    }

    private static double? ResolveAnchorOffset(DocxAnchorReferenceFrame? reference, string? emus, double? fraction) =>
        ReadEmuPoints(emus) ?? reference?.Size * fraction;

    // The drawing follows the first placed fragment. Its frame uses the
    // coordinates of that fragment's page and column. Track later pages for
    // the block's span independently of the placement frame.
    private static IReadOnlyDictionary<int, DocxLayoutSourceBlockBounds> BuildSourceBlockIndex(
        IReadOnlyList<DocxLayoutPage> pages,
        CancellationToken cancellationToken, int? continuationPageIndex = null)
    {
        var index = new Dictionary<int, DocxLayoutSourceBlockBounds>();
        int end = continuationPageIndex is int selectedPage ? selectedPage + 1 : pages.Count;
        for (int pageIndex = continuationPageIndex ?? 0; pageIndex < end; pageIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxLayoutPage page = pages[pageIndex];
            foreach (DocxLayoutItem item in page.Items)
            {
                if (item.GetSourceBlockIndex() is not { } sourceBlockIndex ||
                    GetDrawingAnchorBounds(item, continuationPageIndex.HasValue) is not { } vertical)
                {
                    continue;
                }

                index.TryGetValue(sourceBlockIndex, out DocxLayoutSourceBlockBounds? bounds);
                if (bounds is not null && bounds.FirstPageIndex != pageIndex)
                {
                    if (bounds.LastPageIndex != pageIndex)
                        index[sourceBlockIndex] = bounds with { LastPageIndex = pageIndex };
                    continue;
                }

                int? column = ResolveItemColumnIndex(page, item);
                if (bounds?.FirstColumnIndex is { } owner && column is { } candidate && owner != candidate)
                    continue;

                bounds ??= new(pageIndex, pageIndex, column, double.NegativeInfinity, double.PositiveInfinity);
                (double y, double height) = vertical;
                index[sourceBlockIndex] = bounds with
                {
                    FirstColumnIndex = bounds.FirstColumnIndex ?? column,
                    VerticalTop = Math.Max(bounds.VerticalTop, y + height),
                    VerticalBottom = Math.Min(bounds.VerticalBottom, y),
                    AnchorTextLine = y + height > bounds.VerticalTop
                        ? item is DocxTextLineLayout { IsFirstParagraphLine: true } firstLine ? firstLine : null
                        : bounds.AnchorTextLine
                };
            }
        }

        return index;
    }

    private static (double Y, double Height)? GetDrawingAnchorBounds(DocxLayoutItem item, bool continuation) => item switch
    {
        DocxTextLineLayout { BodyLineBoxBaselineInsetPoints: { } inset } line when continuation => (line.BaselineY, inset),
        _ when continuation => null,
        // Standalone equations publish a paragraph frame. Inline equation
        // fragments and inline boxes use their containing line's frame.
        DocxEquationLayout { FrameOriginOffsetX: not null } equation =>
            (equation.BaselineY + (equation.Math.BaselineInset - equation.Math.LineHeight) * equation.Scale,
             equation.Math.LineHeight * equation.Scale),
        DocxTextLineLayout or DocxInlineImageLayout or DocxTableRowLayout => GetVerticalBounds(item),
        _ => null
    };

    private static (double Y, double Height) GetVerticalBounds(DocxLayoutItem item)
    {
        return item switch
        {
            // RV05 floatbox probe: paragraph tops hang the first baseline plus the
            // first-line inset. Lines without a stored inset keep the legacy font-size
            // bound; the shared bound keeps both index builders in agreement.
            DocxTextLineLayout text => (text.BaselineY, text.IsFirstParagraphLine == true && text.FirstLineInsetPoints is double inset ? inset : text.FontSize),
            DocxInlineImageLayout image => (image.Y, image.Height),
            DocxTableRowLayout row => (row.Y, row.Height),
            _ => (0d, 0d)
        };
    }

    private static int? ResolveItemColumnIndex(DocxLayoutPage page, DocxLayoutItem item)
    {
        var frames = item is DocxTextLineLayout { OwnsHiddenAnchorRectangle: true }
            ? page.ResolveSourceColumnFrames(item.GetSourceBlockIndex()) : page.ColumnFrames;
        return ResolveItemColumnIndex(frames, item);
    }

    private static int? ResolveItemColumnIndex(IReadOnlyList<DocxLayoutColumnFrame> frames, DocxLayoutItem item)
    {
        (double x, double width) = item switch
        {
            DocxTextLineLayout text => (text.X, text.Width),
            DocxEquationLayout equation => (equation.X, equation.Math.Box.AdvanceWidth * equation.Scale),
            DocxInlineImageLayout image => (image.X, image.Width),
            DocxTableRowLayout row => (row.Table.TableX, row.Table.ResolvedTableWidth),
            _ => (0d, 0d)
        };
        return DocxLayoutColumnOwnership.ResolveColumnIndex(frames, x, width);
    }

    private sealed record DocxLayoutSourceBlockBounds(
        int FirstPageIndex,
        int LastPageIndex,
        int? FirstColumnIndex,
        double VerticalTop,
        double VerticalBottom)
    {
        public DocxTextLineLayout? AnchorTextLine { get; init; }
    }

    private sealed record DocxAnchorReferenceFrame(double Start, double End)
    {
        public double Size => Math.Abs(Start - End);
    }

    private sealed record DocxStaticStoryLayoutResult(
        IReadOnlyList<DocxTextLineLayout> TextLines,
        IReadOnlyList<DocxInlineImageLayout> InlineImages,
        IReadOnlyList<DocxTableRowLayout> TableRows,
        IReadOnlyList<DocxInlineTextBoxLayout> InlineTextBoxes,
        double EndCursorY,
        double EndPendingAfterSpacing)
    {
        public double? BodyFooterContentTop { get; init; }
        public double? PhysicalFooterFrameTop { get; init; }
        public double? PhysicalHeaderFrameBottom { get; init; }
        public (DocxTextLineLayout Line, PdfRectangle Viewport)? DetachedHeaderFrame { get; init; }
        public DocxFloatingDrawingLayout? WrappedHeaderRectangle { get; init; }
        public IReadOnlyList<DocxOccupiedLineBox>? StaticWrapLineBoxes { get; init; }
        public IReadOnlyDictionary<DocxParagraphDrawingOwner, DocxPlacedDrawingAnchor>? DrawingAnchors { get; init; }
        public bool DrawingAnchorsUseDesignY { get; init; }
    }

}
