using System.Diagnostics.CodeAnalysis;
using Lokad.OoxPdf.Imaging;

namespace Lokad.OoxPdf.Docx;

// Measurements contain no page coordinates. Containers own line admission and
// alignment; source items and their original annotation indices survive wrapping.
internal sealed record DocxMeasuredInlineFragment(DocxInlineItem Source, double Advance,
    double BaselineInset, double OccupiedHeight, IReadOnlyList<DocxTextSpan> Text,
    DocxPreparedMathParagraph? Math = null)
{
    public double LeadingAdvance { get; init; }
    public int SourceItemIndex { get; init; } = -1;
    public DocxInlineSourceExtent? VisibleSourceExtent { get; init; }
    public double? MathContinuationAdvance { get; init; }
    public IReadOnlyList<DocxTextSegmentLayout> TextSegments { get; init; } = [];
    public DocxInlineTextBoxLayout? TextBox { get; init; }
    public DocxTabLeader? TabLeader { get; init; }
    public (double Height, double BottomOffset)? PositionedPicture { get; init; }
    public DocxCounterDependencies CounterDependencies { get; init; }
}
internal sealed record DocxMeasuredInlineLine(IReadOnlyList<DocxMeasuredInlineFragment> Fragments,
    double Advance, double BaselineInset, double OccupiedHeight)
{
    public DocxMathDisplayAlignment? DisplayAlignment { get; init; }
    public double? DisplayGroupAdvance { get; init; }
    public bool IsDisplayGroup => DisplayAlignment is not null;
    public double TextBaselineInset { get; init; }
    public double LeadingTabAdvance { get; init; }
    public DocxInlineSourceCursor EndCursor { get; init; }
    public bool EndsAtExplicitBreak { get; init; }
    public bool EndsInAlignedTabField { get; init; }
    public IReadOnlyList<DocxTextSegmentLayout> ListLabelSegments { get; init; } = [];
    public ReadOnlyMemory<DocxMeasuredDrawingTextPosition> DrawingTextPositions { get; init; }
}
// A cursor commits consumed source only after its container admits the line.
// A split counter retains the value bound when its first digits were placed.
// Position Count addresses the closing paragraph mark; Count + 1 consumes it.
internal readonly record struct DocxInlineSourceCursor(int AtomIndex, int TextOffset = 0,
    string? BoundFieldValue = null, int LineIndex = 0)
{
    public bool IsComplete(DocxMeasuredInlineAtoms atoms) => AtomIndex == atoms.Fragments.Count + 1 && TextOffset == 0;
}
internal readonly record struct DocxMeasuredDrawingTextPosition(DocxDrawingTextPosition Source, int NextAtomIndex);

internal sealed record DocxMeasuredInlineAtoms(DocxParagraph Paragraph,
    IReadOnlyList<DocxMeasuredInlineFragment> Fragments, IDocxTextMeasurer? Measurer,
    double FontSize, double BaselineInset, double LineHeight, double Scale, double DefaultTabStopPoints,
    IReadOnlyList<DocxTabStop> TabStops, IReadOnlyList<int> CounterFragmentIndices)
{
    public IReadOnlyList<DocxTabStop>? FirstLineTabStops { get; init; }
    public DocxPageNumber? BoundPageNumber { get; init; }
    public int? BoundPageCount { get; init; }
    public IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? MathEquations { get; init; }
    public DocxMathDisplayAlignment? DisplayAlignment { get; init; }
    public double AutomaticSpacingPoints { get; init; }
    public bool KeepsTabbedPictureExtent { get; init; }
}

internal enum DocxInlinePicturePositionFlow
{
    Disabled,
    Automatic,
    ContentDriven
}

internal sealed partial class DocxLayoutEngine
{
    private static bool HasCapturedOrdinaryInlineContent(DocxParagraph paragraph) =>
        paragraph.InlineContent is not null && paragraph.Equations.Count == 0 && paragraph.InlineTextBoxes.Count == 0;

    private static bool HasFontlessMediaComposition(DocxParagraph paragraph, bool includeInlineTextBoxes = true) =>
        DocxInlineContent.HasStandaloneDiagramFootprint(paragraph) ||
        paragraph.InlineContent is not null && paragraph.ListLabel is null &&
        paragraph.Images.Count + (includeInlineTextBoxes ? paragraph.InlineTextBoxes.Count : 0) > 1;

    private static double ResolveOrderedInlineAlignment(DocxMeasuredInlineLine line,
        DocxTextAlignment alignment, double available) =>
        line.DisplayAlignment switch
        {
            DocxMathDisplayAlignment.CenterGroup => Math.Max(0d, available - (line.DisplayGroupAdvance ?? line.Advance)) / 2d,
            DocxMathDisplayAlignment.Center => Math.Max(0d, available - line.Advance) / 2d,
            DocxMathDisplayAlignment.Right => Math.Max(0d, available - line.Advance),
            DocxMathDisplayAlignment.Left => 0d,
            _ => alignment switch
            {
                DocxTextAlignment.Center => Math.Max(0d, available - line.Advance) / 2d,
                DocxTextAlignment.Right => Math.Max(0d, available - line.Advance),
                _ => 0d
            }
        };

    private static double ResolveOrderedBodyBaselineInset(DocxParagraph paragraph, double size,
        double lineHeight, IDocxTextMeasurer measurer) =>
        !DocxPlainBodyFrame.HasFixedLineFlow(paragraph) &&
            DocxLineMetrics.ResolveUniformBodyTypographicBaselineInset(paragraph, size, measurer) is { } typographic
            ? typographic
            : DocxLineMetrics.ResolveBodyBaselineOffset(size, lineHeight, DocxPlainBodyFrame.HasFixedLineFlow(paragraph),
            DocxLineMetrics.ResolveHheaAscenderPoints(paragraph, measurer as IDocxLineMetricsProvider),
            DocxLineMetrics.ResolveBodyTierAMaxPoints(paragraph, measurer));

    private static DocxMeasuredInlineLine AppendOrderedInlineFragment(DocxMeasuredInlineLine first,
        DocxMeasuredInlineLine second, double startAdvance, List<DocxMeasuredInlineFragment> fragments)
    {
        int right = fragments.Count;
        fragments.AddRange(second.Fragments);
        if (right < fragments.Count)
            fragments[right] = fragments[right] with
            {
                LeadingAdvance = fragments[right].LeadingAdvance + second.LeadingTabAdvance +
                    (startAdvance - first.Advance)
            };
        double inset = Math.Max(first.BaselineInset, second.BaselineInset);
        double descent = Math.Max(first.OccupiedHeight - first.BaselineInset, second.OccupiedHeight - second.BaselineInset);
        return first with
        {
            Fragments = fragments,
            Advance = second.Fragments.Count == 0 ? first.Advance : startAdvance + second.Advance,
            BaselineInset = inset,
            OccupiedHeight = inset + descent,
            TextBaselineInset = Math.Max(first.TextBaselineInset, second.TextBaselineInset),
            EndCursor = second.EndCursor with { LineIndex = first.EndCursor.LineIndex },
            EndsAtExplicitBreak = second.EndsAtExplicitBreak
        };
    }

    private static (DocxMeasuredInlineLine Line, DocxLineHeightProfile? Profile, double FontSize)
        ResolveOrderedBodyLine(DocxParagraph paragraph, DocxMeasuredInlineLine line,
            IDocxTextMeasurer? measurer, double scale, double paragraphInset)
    {
        double size = GetParagraphFontSize(paragraph);
        if (measurer is not null && line.ListLabelSegments.Count == 0 && line.Fragments.Count != 0 &&
            line.Fragments.All(fragment => fragment.Source is DocxInlineText or DocxInlineTab) &&
            GetBodyTextLineMetricParagraph(paragraph,
                line.Fragments.SelectMany(fragment => fragment.Source is DocxInlineTab tab
                    ? new[] { tab.Run } : fragment.Text.Select(span => span.StyleRun))) is { } metricSource)
        {
            // This row owns only text, even when another row of its source
            // paragraph owns a picture or equation. Reuse ordinary body metrics
            // with the actual wrapped runs, including each tab's own font strut;
            // this projection never replaces source or changes horizontal tabs.
            // A painted label keeps its first-row frame; continuations still
            // inherit paragraph-wide list spacing when resolving their profile.
            var metricParagraph = metricSource with
            {
                Images = [], Equations = [], InlineTextBoxes = [],
                // An already admitted stored result is source metadata here;
                // its wrapper cannot change a text-only row's metrics. Computed
                // and unresolved fields retain their existing eligibility.
                FieldReferences = paragraph.FieldReferences.Where(field => !field.RendersCachedResult).ToArray()
            };
            double lineSize = GetParagraphFontSize(metricParagraph);
            var profile = ResolveLineHeightProfile(metricParagraph, lineSize, measurer);
            var measuredProfile = ApplyEastAsianLineHeight(metricParagraph, profile,
                line.Fragments.SelectMany(fragment => fragment.Text), measurer);
            if (UsesBodyTextLineMetrics(metricParagraph, profile, measurer) || measuredProfile != profile)
            {
                double inset = ResolveOrderedBodyBaselineInset(metricParagraph, lineSize, measuredProfile.LineHeight, measurer) * scale;
                return (line with { OccupiedHeight = measuredProfile.LineHeight, BaselineInset = inset,
                    TextBaselineInset = inset }, measuredProfile, lineSize);
            }
        }
        // A positioned picture and its neighboring text already share the
        // physical line box computed from their measured ascent and descent.
        if (line.Fragments.Any(fragment => fragment.PositionedPicture is not null))
            return (line, null, size);

        // Intrinsic objects and authored slots retain their shared frame.
        double objectInset = 0d;
        foreach (var fragment in line.Fragments)
            if (fragment.Math is not null || fragment.Source is DocxInlinePicture or DocxInlineBox or DocxInlineDiagramFootprint)
                objectInset = Math.Max(objectInset, fragment.BaselineInset);
        double labelLeading = line.BaselineInset - Math.Max(line.TextBaselineInset, objectInset);
        return (line with
        {
            BaselineInset = Math.Max(paragraphInset * scale, objectInset) + labelLeading,
            TextBaselineInset = paragraphInset * scale
        }, null, size);
    }

    private static bool TryMeasureOrderedCellContent(DocxTableCell cell, DocxParagraph paragraph,
        IReadOnlyList<DocxParagraph> paragraphs, DocxTableCellLayoutContext context,
        double textWidth, double fontSize, double lineHeight, bool fitText,
        [NotNullWhen(true)] out IReadOnlyList<DocxMeasuredInlineLine>? lines)
    {
        lines = null;
        var standaloneFontlessPicture = context.TextMeasurer is null &&
            paragraph.InlineContent is [DocxInlinePicture { Image: var sourcePicture }] &&
            IsStandaloneAuthoredCellPicture(paragraph, sourcePicture) ? sourcePicture : null;
        if (context.TextMeasurer is null && standaloneFontlessPicture is null && !HasFontlessMediaComposition(paragraph)) return false;
        if (!DocxMathParagraphPolicy.NeedsOrderedInlineLayout(paragraph, context.MathEquations)) return false;
        double scale = context.ParagraphSpacingScale;
        double paragraphInset = context.TextMeasurer is null ? 0d : DocxLineMetrics.ResolveTableCellBodyBaselineOffset(fontSize, lineHeight,
            IsExactLineSpacing(paragraph.EffectiveProperties), paragraphs, paragraph, context.TextMeasurer);
        // Ordered measurements own a physical line frame, including its text
        // strut. The nominal first-cell inset belongs to the legacy path.
        double baselineInset = paragraphInset * scale;
        double right = GetParagraphRightInset(paragraph, scale);
        double firstFrameWidth = textWidth - right -
            GetParagraphFirstLineTextStartOffset(paragraph, fontSize, context.TextMeasurer, scale, context.DefaultTabStopPoints);
        double nextFrameWidth = textWidth - right - GetParagraphTextStartOffset(paragraph, scale);
        double? physicalBaseline = DocxPlainBodyFrame.HasFixedLineFlow(paragraph) ? baselineInset : null;
        if (!TryMeasureOrderedInlineAtoms(paragraph, context.MathEquations, context.TextMeasurer, fontSize,
            baselineInset, lineHeight, scale, context.CancellationToken, out var atoms,
            defaultTabStopPoints: context.DefaultTabStopPoints, pageNumber: context.PageNumber, pageCount: context.PageCount,
            physicalTextBaselineInset: physicalBaseline, allowStandaloneFontlessPicture: standaloneFontlessPicture is not null,
            inlinePicturePositionFlow: DocxInlinePicturePositionFlow.Automatic)) return false;

        // Fitted text can change glyph advances. An intrinsic picture or box
        // still needs a physical line slot, even when the line includes a caption.
        // Use measured items so hidden runs cannot change width admission.
        bool physicalWidth = fitText && atoms.Fragments.Any(HasMediaFrame) ||
            (cell.NoWrapSuppressesTextWrapping || fitText) && paragraph.ListLabel is null &&
            atoms.Fragments.Count != 0 && atoms.Fragments.All(fragment =>
                HasMediaFrame(fragment) || fragment.Source is DocxInlineBreak);
        double firstWidth = physicalWidth ? Math.Max(1d, firstFrameWidth) : ResolveTableCellTextWrapWidth(cell, fitText, firstFrameWidth);
        double nextWidth = physicalWidth ? Math.Max(1d, nextFrameWidth) : ResolveTableCellTextWrapWidth(cell, fitText, nextFrameWidth);
        // A cell track can clip a sole raster without changing the source
        // line advance. Leave the actual cell width in placement and paint.
        if (context.TextMeasurer is not null && DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph) &&
            atoms.Fragments is [{ Source: DocxInlinePicture { Image: var picture }, Advance: var pictureWidth }] &&
            IsPlainPngOrJpegPicture(picture) && KeepsAuthoredCellPictureExtent(cell, paragraph, picture, context))
            firstWidth = Math.Max(firstWidth, pictureWidth);

        // A fixed cell retains its authored clip while the sole picture chooses
        // a continuation row. Fit-text and changed cell ownership stay separate.
        if (scale == 1d && cell is { UsesFixedRowLayout: true, HasHorizontalTextDirection: true, HasVerticalMerge: false,
                Revisions.Count: 0 } && !fitText)
            atoms = AdmitTabbedPictureExtent(atoms, nextWidth, double.PositiveInfinity, context.CancellationToken);

        if (!TryWrapOrderedInlineAtoms(atoms, firstWidth, nextWidth, context.CancellationToken, out var measuredLines,
            physicalTextBaselineInset: physicalBaseline,
            leadingDecimalTab: context.TextMeasurer is not null &&
                ResolveImplicitCellDecimalStop(paragraph, fitText, scale, context.CancellationToken) is { } stop
                ? (stop, firstFrameWidth) : null, bindDrawingPositions: true)) return false;
        if (standaloneFontlessPicture is not null)
        {
            // A standalone image can supply an owned line if its existing
            // block extent and advance survive the ordered measurement.
            var (width, height) = ResolveCellBlockImageSize(cell, paragraph, standaloneFontlessPicture,
                Math.Max(1d, firstFrameWidth), context);
            if (measuredLines is not [var measured] || measured.Advance != width ||
                measured.BaselineInset != height || measured.OccupiedHeight != height) return false;
        }
        lines = measuredLines;
        return true;

        bool HasMediaFrame(DocxMeasuredInlineFragment fragment)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            return fragment.Source is DocxInlinePicture or DocxInlineBox;
        }
    }

    private static (DocxTextLineLayout Line, IReadOnlyList<DocxInlineImageLayout> Images,
        IReadOnlyList<DocxInlineTextBoxLayout> TextBoxes) PlaceOrderedInlineLine(
        DocxParagraph paragraph, DocxMeasuredInlineLine measured,
        double x, double frameOriginX, double top, double fontSize, double scale, int pageIndex,
        int? sourceBlock, int? sourceParagraph, int sourceLine, DocxStoryId story,
        CancellationToken token = default, bool allowExactPicturePosition = false)
    {
        var segments = new List<DocxTextSegmentLayout>();
        segments.AddRange(measured.ListLabelSegments.Select(segment => segment with { X = frameOriginX + segment.X }));
        var images = new List<DocxInlineImageLayout>();
        var boxes = new List<DocxInlineTextBoxLayout>();
        var equations = new List<DocxInlineMathPlacement>();
        List<DocxInlineSourceExtent>? sourceExtents = DocxInlineContent.RequiresMeasuredSourceRanges(paragraph) ? new() : null;
        var drawingPositions = measured.DrawingTextPositions.Span;
        List<DocxPlacedDrawingTextPosition>? placedDrawingPositions = drawingPositions.IsEmpty ? null : [];
        int nextDrawingPosition = 0;
        var text = new System.Text.StringBuilder();
        if (measured.ListLabelSegments.Count != 0 && paragraph.ListLabel is { } label)
            text.Append(label.DisplayText).Append(label.SuffixValue switch { "nothing" => string.Empty, "space" => " ", _ => "\t" });
        double offset = measured.LeadingTabAdvance;
        DocxTabLeader? leadingLeader = null;
        foreach (var fragment in measured.Fragments)
        {
            offset += fragment.LeadingAdvance;
            while (nextDrawingPosition < drawingPositions.Length &&
                drawingPositions[nextDrawingPosition].Source.InlineItemIndex <= fragment.SourceItemIndex)
            {
                token.ThrowIfCancellationRequested();
                var source = drawingPositions[nextDrawingPosition++].Source;
                placedDrawingPositions!.Add(new(source.Source, source.IsParagraphStart ? 0d : offset, measured.BaselineInset));
            }
            if (fragment.Text.Count != 0)
            {
                foreach (var segment in fragment.TextSegments)
                {
                    segments.Add(segment with { X = segment.X + x + offset,
                        BaselineOffsetY = segment.BaselineOffsetY * scale, TabLeader = leadingLeader ?? segment.TabLeader });
                    leadingLeader = null;
                }
                foreach (var segment in fragment.TextSegments) text.Append(segment.Text);
            }
            else if (fragment.Math is { } math) equations.Add(new(math, offset));
            else if (fragment.Source is DocxInlinePicture picture)
            {
                double height = fragment.PositionedPicture?.Height ?? fragment.BaselineInset;
                double bottomOffset = fragment.PositionedPicture?.BottomOffset ?? 0d;
                var placed = new DocxInlineImageLayout(picture.Image, x + offset, top - measured.BaselineInset + bottomOffset,
                    fragment.Advance, height, pageIndex, sourceBlock, sourceParagraph, story)
                {
                    SourceLineIndex = sourceLine,
                    // This is the ordered line's slot. Cell paint may also impose its outer viewport.
                    LineFrame = new(top - measured.OccupiedHeight, measured.OccupiedHeight),
                    SourceParagraph = story.Kind is (DocxStoryKind.TableCell or DocxStoryKind.TextBox) &&
                        picture.Image.InlineBaselineOffsetPoints != 0d && paragraph.ListLabel is null &&
                        DocxPlainBodyFrame.HasFixedLineFlow(paragraph) && HasCapturedOrdinaryInlineContent(paragraph)
                        ? paragraph : null
                };
                images.Add(allowExactPicturePosition ? PositionOrderedPictureInExactLine(placed) : placed);
            }
            else if (fragment.TextBox is { } frame)
                boxes.Add(ShiftInlineTextBox(frame, top - measured.BaselineInset + fragment.BaselineInset,
                    x + offset, pageIndex) with
                { SourceBlockIndex = sourceBlock, SourceParagraphIndex = sourceParagraph, SourceLineIndex = sourceLine, Story = story });
            else if (fragment.Source is DocxInlineTab) text.Append('\t');
            leadingLeader = fragment.TabLeader;
            if (sourceExtents is not null && fragment.Source is not DocxInlineDiagramFootprint)
                sourceExtents.Add(fragment.VisibleSourceExtent is { } visible
                    ? visible with { StartOffset = offset + visible.StartOffset, EndOffset = offset + visible.EndOffset }
                    : new(fragment.SourceItemIndex, offset, offset + fragment.Advance));
            offset += fragment.Advance;
        }
        while (nextDrawingPosition < drawingPositions.Length)
        {
            token.ThrowIfCancellationRequested();
            var source = drawingPositions[nextDrawingPosition++].Source;
            placedDrawingPositions!.Add(new(source.Source, source.IsParagraphStart ? 0d : offset, measured.BaselineInset));
        }
        var style = paragraph.Runs.FirstOrDefault() ?? paragraph.ParagraphMarkRun ??
            new DocxTextRun(string.Empty, fontSize, null, false, false, false, null, null);
        var line = new DocxTextLineLayout(text.ToString(), style, fontSize, x, top - measured.BaselineInset,
            measured.Advance, CoalesceOrderedTextSegments(segments), sourceBlock, sourceParagraph, sourceLine, story,
            LineHeight: measured.OccupiedHeight, AppliedBeforeSpacing: 0d, IsFirstParagraphLine: sourceLine == 0,
            EndsWithIntraTokenBreak: false, SingleLineHeight: null, ListLabelSingleLineHeight: null,
            BodyWindowsLineHeight: null, ListLabelWindowsLineHeight: null, EffectiveLineSpacingFactor: null,
            PendingAfterSpacing: null, ParagraphBeforeSpacing: null,
            ParagraphAfterSpacing: null, ContextualSpacingSuppressed: null, SourceParagraph: paragraph,
            LineHeightSource: null, EmitsTerminalParagraphMark: false)
        { FrameOriginOffsetX = frameOriginX - x, InlineMath = equations, MathScale = scale, InlineObjectEndOffsetX = measured.Advance,
            InlineFrame = new(measured.BaselineInset, measured.OccupiedHeight)
                { TextBaselineInset = measured.IsDisplayGroup ? null : measured.TextBaselineInset },
            InlineSourceExtents = sourceExtents is null ? [] : sourceExtents,
            DrawingTextPositions = placedDrawingPositions is null ? [] : placedDrawingPositions };
        return (line, images, boxes);
    }

    // Measure a boundary without adding an atom. The same source cursor that
    // admits the line determines when that boundary becomes placed.
    private static DocxMeasuredDrawingTextPosition[] MeasureDrawingTextPositions(DocxMeasuredInlineAtoms atoms,
        CancellationToken token)
    {
        var paragraph = atoms.Paragraph;
        var sources = paragraph.DrawingTextPositions;
        if (paragraph.InlineContent is null || sources.Count == 0) return [];
        var fragments = atoms.Fragments;
        var result = new List<DocxMeasuredDrawingTextPosition>(sources.Count);
        int nextAtom = 0;
        foreach (var source in sources)
        {
            token.ThrowIfCancellationRequested();
            if (source.InlineItemIndex is not int itemIndex) continue;
            while (nextAtom < fragments.Count && fragments[nextAtom].SourceItemIndex < itemIndex)
            {
                token.ThrowIfCancellationRequested();
                nextAtom++;
            }
            result.Add(new(source, nextAtom));
        }
        return result.ToArray();
    }

    private static DocxMeasuredInlineLine BindOrderedDrawingPositions(DocxMeasuredInlineLine line,
        DocxMeasuredDrawingTextPosition[] positions, ref int next,
        CancellationToken token)
    {
        int first = next;
        var end = line.EndCursor;
        int exclusiveAtom = end.AtomIndex + (end.TextOffset > 0 ? 1 : 0);
        while (next < positions.Length && positions[next].NextAtomIndex < exclusiveAtom)
        {
            token.ThrowIfCancellationRequested();
            next++;
        }
        return next == first ? line : line with { DrawingTextPositions = positions.AsMemory(first, next - first) };
    }

    // Wrapping splits a source run into word atoms. Painting retains one glyph
    // run across adjacent atoms with the same source owner and text state.
    private static IReadOnlyList<DocxTextSegmentLayout> CoalesceOrderedTextSegments(IReadOnlyList<DocxTextSegmentLayout> segments)
    {
        if (segments.Count < 2) { return segments; }
        var result = new List<DocxTextSegmentLayout>(segments.Count);
        for (int index = 0; index < segments.Count;)
        {
            var first = segments[index++];
            double width = first.Width;
            int length = first.Text.Length;
            System.Text.StringBuilder? text = null;
            while (index < segments.Count)
            {
                var next = segments[index];
                if (first.Role != DocxTextSegmentRole.Text || next.Role != first.Role || next.TabLeader is not null || first.SourceTextRunIndex < 0 ||
                    next.SourceTextRunIndex != first.SourceTextRunIndex ||
                    next.SourceTextOffsetInRun != first.SourceTextOffsetInRun + length ||
                    !ReferenceEquals(first.StyleRun, next.StyleRun) || !ReferenceEquals(first.FallbackFace, next.FallbackFace) ||
                    first.FontSize != next.FontSize || first.BaselineOffsetY != next.BaselineOffsetY ||
                    first.PdfCharacterSpacing != next.PdfCharacterSpacing || first.PdfCharacterSpacingSource != next.PdfCharacterSpacingSource ||
                    first.CompensatePdfCharacterSpacing != next.CompensatePdfCharacterSpacing ||
                    Math.Abs(first.X + width - next.X) > .000001d) { break; }
                (text ??= new System.Text.StringBuilder(first.Text)).Append(next.Text);
                length += next.Text.Length;
                width += next.Width;
                index++;
            }
            result.Add(text is null ? first : first with { Text = text.ToString(), Width = width });
        }
        return result;
    }

    private static bool HaveSameInlineMeasurementState(DocxTextRun before, DocxTextRun after) =>
        before.FieldKind is null && after.FieldKind is null &&
        !before.IsAutomaticNoteReferenceMarker && !after.IsAutomaticNoteReferenceMarker &&
        !before.IsAutomaticNoteStoryMarker && !after.IsAutomaticNoteStoryMarker &&
        before.ScriptBaseFontSize == after.ScriptBaseFontSize &&
        before.UseLogicalSizeForPdfAdvances == after.UseLogicalSizeForPdfAdvances &&
        before.EffectiveProperties == after.EffectiveProperties;

    internal static bool TryMeasureOrderedInlineContent(DocxParagraph paragraph,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? equations,
        IDocxTextMeasurer? measurer, double fontSize, double firstWidth, double nextWidth,
        double baselineInset, double lineHeight, double scale, CancellationToken token,
        [NotNullWhen(true)] out IReadOnlyList<DocxMeasuredInlineLine>? lines,
        double? physicalTextBaselineInset = null, double defaultTabStopPoints = WordDefaultTabStopPoints,
        DocxPageNumber? pageNumber = null, int? pageCount = null, bool allowStaticFallback = false,
        bool includeInlineTextBoxes = true, (double Position, double FrameWidth)? leadingDecimalTab = null,
        bool bindDrawingPositions = false, bool fitStandaloneBodyPictures = false,
        DocxInlinePicturePositionFlow inlinePicturePositionFlow = DocxInlinePicturePositionFlow.Disabled,
        double? tabbedPicturePhysicalWidth = null)
    {
        lines = null;
        return double.IsFinite(firstWidth) && double.IsFinite(nextWidth) && firstWidth > 0d && nextWidth > 0d &&
            TryMeasureOrderedInlineAtoms(paragraph, equations, measurer, fontSize, baselineInset, lineHeight, scale,
                token, out var atoms, defaultTabStopPoints, pageNumber, pageCount, allowStaticFallback, physicalTextBaselineInset,
                includeInlineTextBoxes, fitStandaloneBodyPictures ? (firstWidth, nextWidth) : null,
                inlinePicturePositionFlow: inlinePicturePositionFlow) &&
            TryWrapOrderedInlineAtoms(tabbedPicturePhysicalWidth is { } physicalWidth
                ? AdmitTabbedPictureExtent(atoms, nextWidth, physicalWidth, token) : atoms,
                firstWidth, nextWidth, token, out lines, physicalTextBaselineInset, leadingDecimalTab, bindDrawingPositions);
    }

    internal static bool TryMeasureOrderedInlineAtoms(DocxParagraph paragraph,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? equations,
        IDocxTextMeasurer? measurer, double fontSize, double baselineInset, double lineHeight, double scale,
        CancellationToken token, [NotNullWhen(true)] out DocxMeasuredInlineAtoms? atoms,
        double defaultTabStopPoints = WordDefaultTabStopPoints, DocxPageNumber? pageNumber = null, int? pageCount = null,
        bool allowStaticFallback = false, double? physicalTextBaselineInset = null, bool includeInlineTextBoxes = true,
        (double First, double Next)? standaloneBodyPictureWidths = null, bool allowStandaloneFontlessPicture = false,
        DocxInlinePicturePositionFlow inlinePicturePositionFlow = DocxInlinePicturePositionFlow.Disabled)
    {
        atoms = null;
        if (measurer is null && !allowStandaloneFontlessPicture && !HasFontlessMediaComposition(paragraph, includeInlineTextBoxes)) return false;
        bool hasActualFieldInputs = (pageNumber is not null || pageCount is not null) &&
            paragraph.FieldReferences.All(field => !field.UsesPlaceholder || !field.Kind.IsDynamic() ||
                DocxFieldText.CanResolve(field.Kind, pageNumber, pageCount)) &&
            paragraph.Runs.All(run => run.FieldKind is not { } kind || !kind.IsDynamic() ||
                DocxFieldText.CanResolve(kind, pageNumber, pageCount));
        var items = paragraph.InlineContent;
        bool measureDrawingPositions = items is not null && paragraph.DrawingTextPositions.Count != 0;
        bool standaloneDiagram = DocxInlineContent.HasStandaloneDiagramFootprint(paragraph);
        bool retainPreparedContent = allowStaticFallback;
        bool omittedInlineBox = false;
        // Captured ordinary pictures share wrapping across containers.
        // Prepared math/boxes and reconstructed owners retain their eligibility.
        bool ordinaryStaticContent = allowStaticFallback && paragraph.InlineTextBoxes.Count == 0;
        // Declared-flow admission needs the captured ordered source view.
        // Legacy reconstructed owners retain their calibrated frame.
        bool ordinaryContent = HasCapturedOrdinaryInlineContent(paragraph);
        bool fixedFlow = DocxPlainBodyFrame.HasFixedLineFlow(paragraph);
        bool fixedBoxFlow = fixedFlow && includeInlineTextBoxes && paragraph.InlineTextBoxes.Count != 0 &&
            paragraph.Equations.Count == 0;
        bool supportedOrdinaryFlow = ordinaryContent || ordinaryStaticContent
            ? DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph) || fixedFlow
            : DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph) || fixedBoxFlow;
        if (paragraph.Equations.Count != 0)
        {
            if (items is null || equations is null && !allowStaticFallback ||
                allowStaticFallback && !supportedOrdinaryFlow) return false;
            var sourceEquations = DocxMathParagraphPolicy.GetPreparationEquations(paragraph, hasActualFieldInputs, token);
            if (sourceEquations.Count == 0) return false;
            if (!retainPreparedContent && equations is not null)
                foreach (var equation in sourceEquations)
                {
                    token.ThrowIfCancellationRequested();
                    if (equations.ContainsKey(equation)) { retainPreparedContent = true; break; }
                }
        }
        else
        {
            if (!allowStaticFallback && !standaloneDiagram && paragraph.InlineTextBoxes.Count == 0 &&
                !(DocxPlainBodyFrame.IsPlainPictureOnlyParagraph(paragraph) ||
                    paragraph.Images.Count != 0 && paragraph.Images.All(image => image.SourceRunIndex >= 0)) ||
                !DocxInlineContent.HasSupportedSourceOwner(paragraph, hasActualFieldInputs, token) ||
                !supportedOrdinaryFlow ||
                !DocxMathParagraphPolicy.HasSupportedOrderedAlignment(paragraph)) return false;
            // Source-owned boxes and sibling pictures carry the parser's ordered view.
            // Ordinary static text reuses run affinity without mutating its model.
            items ??= DocxInlineContent.FromPrefix(paragraph.Runs, paragraph.Images, token);
        }
        bool hasTabs = items.Any(item => item is DocxInlineTab tab && !tab.Run.EffectiveProperties.Hidden);
        if (!double.IsFinite(scale) || scale <= 0d) return false;
        if (fixedFlow)
        {
            // Containers share the authored physical slot; measured ink may
            // overhang it without changing advance or the text baseline.
            lineHeight = paragraph.LineSpacingPoints!.Value * scale;
            baselineInset = physicalTextBaselineInset ??
                DocxLineMetrics.ResolveBodyBaselineOffset(fontSize, lineHeight, hasExplicitLineSpacing: true);
        }
        if (paragraph.LineSpacingPoints is not null && DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph))
        {
            // Measure intrinsic fragments first; the completed row owns the
            // paragraph minimum, including any empty leading before its baseline.
            lineHeight = Math.Min(lineHeight, ResolveLineHeightProfile(paragraph with { LineSpacingPoints = 0d },
                fontSize, measurer).LineHeight);
        }
        // Measure the ordinary strut without expanded spacing. The completed
        // row adds that spacing after its math/image maxima, so tall content
        // cannot consume it. Authored fixed/minimum and compressed slots keep
        // their existing contracts.
        bool automaticFlow = DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph);
        double automaticFactor = automaticFlow ? paragraph.LineSpacingFactor : 1d;
        bool measurePicturePosition = inlinePicturePositionFlow != DocxInlinePicturePositionFlow.Disabled &&
            scale == 1d && measurer is IDocxLineMetricsProvider && automaticFactor >= 1d &&
            (automaticFlow || inlinePicturePositionFlow == DocxInlinePicturePositionFlow.ContentDriven &&
                DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph)) &&
            ordinaryContent && paragraph.ListLabel is null;
        double automaticSpacing = double.IsFinite(automaticFactor) && automaticFactor > 1d
            ? lineHeight - lineHeight / automaticFactor : 0d;
        lineHeight -= automaticSpacing;
        var imageMetrics = measurer as IDocxStaticTextMetricsProvider;
        double imageTextDescender = paragraph.Images.Count == 0 || imageMetrics is null ? 0d :
            CreateTextSpans(paragraph.Runs, pageNumber, pageCount).Select(span =>
                imageMetrics.MeasureWindowsDescender(span.StyleRun, span.StyleRun.EffectiveProperties.FontSize)).DefaultIfEmpty(0d).Max();
        var runIndices = new Dictionary<DocxTextRun, int>(ReferenceEqualityComparer.Instance);
        for (int index = 0; index < paragraph.Runs.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            if (!runIndices.TryAdd(paragraph.Runs[index], index)) return false;
        }
        var measured = new List<DocxMeasuredInlineFragment>();
        bool sourceRanges = DocxInlineContent.RequiresMeasuredSourceRanges(paragraph);
        int sourceItemIndex = 0;
        foreach (DocxInlineItem item in items)
        {
            token.ThrowIfCancellationRequested();
            int firstFragment = measured.Count;
            double? literalMathSelectionAscent = null;
            switch (item)
            {
                case DocxInlineText text when text.Run.EffectiveProperties.Hidden:
                case DocxInlineTab tab when tab.Run.EffectiveProperties.Hidden:
                case DocxInlineBreak lineBreak when lineBreak.Run.EffectiveProperties.Hidden:
                    break;
                case DocxInlineText text when measurer is not null && text.Run.FieldKind is { } kind && kind.IsDynamic():
                    // The owned placeholder is atomic. Resolve only with actual
                    // page inputs; retain the original run/item for annotations.
                    if (!runIndices.TryGetValue(text.Run, out int fieldRunIndex) ||
                        !DocxFieldText.TryResolve(text.Run, text.Run.Text.Substring(text.Start, text.Length),
                            pageNumber, pageCount, out string fieldValue)) return false;
                    var fieldSpan = CreateTextSpan(fieldValue, text.Run, fieldRunIndex) with
                    { SourceTextOffsetInRun = text.Run.SourceTextOffsetInRun + text.Start, SourceInlineItemIndex = sourceItemIndex };
                    var fieldSegments = CreateTextSegments([fieldSpan], 0d, fontSize, measurer, [], 36d);
                    double fieldWidth = fieldSegments.Count == 0 ? 0d : fieldSegments[^1].X + fieldSegments[^1].Width;
                    measured.Add(new(text, fieldWidth, baselineInset, Math.Max(lineHeight, baselineInset), [fieldSpan])
                        { TextSegments = fieldSegments, CounterDependencies = DocxFieldText.Dependencies(kind) });
                    break;
                case DocxInlineText text when measurer is not null:
                    int start = text.Start, end = start + text.Length;
                    while (start < end)
                    {
                        token.ThrowIfCancellationRequested();
                        bool space = OoxTextBreakRules.IsBreakableWhitespaceChar(text.Run.Text[start]);
                        int stop = start + 1;
                        while (stop < end && OoxTextBreakRules.IsBreakableWhitespaceChar(text.Run.Text[stop]) == space)
                        {
                            if ((stop & 255) == 0) token.ThrowIfCancellationRequested();
                            stop++;
                        }
                        var source = new DocxInlineText(text.Run, start, stop - start);
                        string value = text.Run.Text.Substring(start, stop - start);
                        // Keep the shared OOXML source affinity and offsets,
                        // including runs split or filtered during reading.
                        if (!runIndices.TryGetValue(text.Run, out int runIndex)) return false;
                        var span = CreateTextSpan(value, text.Run, runIndex);
                        span = span with { SourceTextOffsetInRun = span.SourceTextOffsetInRun + start,
                            SourceInlineItemIndex = sourceItemIndex };
                        // Keep raw spans for break opportunities/source cursors;
                        // fitting text shares the ordinary nonprinting-break rule.
                        var segments = CreateTextSegments(NormalizeHiddenBreakSpans([span], false),
                            0d, fontSize, measurer, [], 36d);
                        double width = segments.Count == 0 ? 0d : segments[^1].X + segments[^1].Width;
                        if (!double.IsFinite(width) || width < 0d) return false;
                        measured.Add(new(source, width, baselineInset, Math.Max(lineHeight, baselineInset), [span])
                            { TextSegments = segments });
                        start = stop;
                    }
                    break;
                case DocxInlineEquation math when measurer is not null:
                    if (equations is null || !equations.TryGetValue(math.Equation, out var prepared))
                    {
                        // A trusted ordered paragraph keeps its prepared items
                        // when a sibling cannot be rendered. The existing
                        // unsupported diagnostic still belongs to that item;
                        // entirely unsupported body content keeps its fallback.
                        if (retainPreparedContent) break;
                        return false;
                    }
                    AddMeasuredMath(item, prepared);
                    // Literal rows have a selection strut of their own.
                    // Structured math keeps its established range profile.
                    if (paragraph.CommentRanges.Count != 0 && !prepared.UsesDisplayStyle &&
                        prepared.Equation.Content.Children.All(child => child is DocxMathRun))
                        literalMathSelectionAscent = Math.Max(prepared.BaselineInset, prepared.Box.AboveBaseline) * scale;
                    break;
                case DocxInlinePicture picture:
                    double imageWidth = picture.Image.WidthPoints * scale, imageHeight = picture.Image.HeightPoints * scale;
                    if (!double.IsFinite(imageWidth) || !double.IsFinite(imageHeight) || imageWidth < 0d || imageHeight < 0d) return false;
                    if (standaloneBodyPictureWidths is { } widths && !fixedFlow && paragraph.ListLabel is null &&
                        (sourceItemIndex == 0 || items[sourceItemIndex - 1] is DocxInlineBreak { Run.EffectiveProperties.Hidden: false }) &&
                        (sourceItemIndex == items.Count - 1 || items[sourceItemIndex + 1] is DocxInlineBreak { Run.EffectiveProperties.Hidden: false }) &&
                        IsUntransformedEmbeddedPicture(picture.Image))
                    {
                        // Use the ordinary picture fit for an authored line.
                        // A temporary wrap band can clear the fitted picture.
                        double nominalWidth = sourceItemIndex == 0 ? widths.First : widths.Next;
                        if (!FitsLineAdvance(imageWidth, nominalWidth))
                            (imageWidth, imageHeight) = ResolveInlineImageSize(picture.Image, nominalWidth, scale);
                    }
                    // A picture's source run owns its font strut even though it
                    // paints no glyphs. Reuse the ordinary row's descent growth;
                    // the picture stays at the baseline while following content
                    // clears that same occupied height.
                    double position = picture.Image.InlineBaselineOffsetPoints;
                    if (measurePicturePosition && position != 0d && imageHeight > 0d &&
                        IsUntransformedEmbeddedPicture(picture.Image))
                    {
                        double ascent = Math.Max(0d, imageHeight + position);
                        double descent = Math.Max(0d, -position);
                        // Word keeps the picture's top at the baseline when its
                        // requested lowering exceeds the painted picture height.
                        measured.Add(new(item, imageWidth, ascent, ascent + descent, [])
                        {
                            PositionedPicture = (imageHeight, ResolveInlinePictureBottomOffset(position, imageHeight))
                        });
                        break;
                    }
                    double below = ResolveInlineImageExtraBelow(picture.Image, imageTextDescender, imageMetrics);
                    measured.Add(new(item, imageWidth, imageHeight, imageHeight + below, []));
                    break;
                case DocxInlineDiagramFootprint diagram:
                    if (!standaloneDiagram || fixedFlow || standaloneBodyPictureWidths is not { } diagramWidths) return false;
                    var (diagramWidth, diagramHeight) = ResolveInlineExtentSize(
                        diagram.WidthPoints, diagram.HeightPoints, diagramWidths.First, scale);
                    measured.Add(new(item, diagramWidth, diagramHeight, diagramHeight, []));
                    break;
                case DocxInlineBox box:
                    // Textbox stories retain their ignored nested-frame policy.
                    // The skipped item owns no fabricated frame; later items
                    // still carry their original source indices and geometry.
                    if (!includeInlineTextBoxes) break;
                    if (!TryReadInlineBoxExtent(box.Box, out double boxWidth, out _))
                    {
                        omittedInlineBox = true;
                        break;
                    }
                    if (!HasUsableInlineBoxContentWidth(box.Box, boxWidth) ||
                        !double.IsFinite(boxWidth * scale)) return false;
                    var boxDependencies = DocxFieldText.GetDependencies(box.Box.BodyElements, token);
                    if (!DocxFieldText.HasInputs(boxDependencies, pageNumber, pageCount)) return false;
                    var frame = CreateInlineTextBoxLayout(box.Box, null, 0d, boxWidth * scale, 0d,
                        DocxTextAlignment.Left, measurer, defaultTabStopPoints, scale, pageNumber ?? 0, token,
                        mathEquations: equations, pageCount: pageCount);
                    if (frame is null) return false;
                    measured.Add(new(item, frame.BoxWidth, frame.BoxHeight, frame.BoxHeight, [])
                        { TextBox = frame, CounterDependencies = boxDependencies });
                    break;
                case DocxInlineTab when measurer is not null:
                case DocxInlineBreak:
                    measured.Add(new(item, 0d, baselineInset, Math.Max(lineHeight, baselineInset), []));
                    break;
                default: return false;
            }
            for (int fragmentIndex = firstFragment; (sourceRanges || measureDrawingPositions) && fragmentIndex < measured.Count; fragmentIndex++)
            {
                var fragment = measured[fragmentIndex] with { SourceItemIndex = sourceItemIndex };
                if (sourceRanges && fragment.Math is { } math)
                {
                    double left = double.PositiveInfinity, right = double.NegativeInfinity;
                    foreach (var glyph in math.Box.Glyphs)
                    {
                        token.ThrowIfCancellationRequested();
                        left = Math.Min(left, glyph.X);
                        right = Math.Max(right, glyph.X + glyph.Advance);
                    }
                    foreach (var rule in math.Box.Rules)
                    {
                        token.ThrowIfCancellationRequested();
                        left = Math.Min(left, rule.X);
                        right = Math.Max(right, rule.X + rule.Width);
                    }
                    if (double.IsFinite(left) && double.IsFinite(right))
                        fragment = fragment with { VisibleSourceExtent = new(sourceItemIndex, left * scale, right * scale,
                            math.Box.AboveBaseline * scale, math.Box.BelowBaseline * scale, IsMath: true)
                            { LiteralMathSelectionAscent = literalMathSelectionAscent,
                              ContinuesSourceItem = fragmentIndex + 1 < measured.Count } };
                }
                else if (sourceRanges && fragment.TextBox is { } box)
                    fragment = fragment with { VisibleSourceExtent = new(sourceItemIndex, 0d, box.BoxWidth, box.BoxHeight, 0d) };
                measured[fragmentIndex] = fragment;
            }
            sourceItemIndex++;
        }
        token.ThrowIfCancellationRequested();
        // Keep the established fallback when an omitted box or equation leaves
        // no supported measured neighbor to own the line.
        if (measured.Count == 0 && (omittedInlineBox || paragraph.Equations.Count != 0)) return false;
        // A fixed slot keeps its own strut. The complete box must fit before
        // its source is admitted at the inline position.
        if (fixedBoxFlow && measured.Any(fragment => fragment.Source is DocxInlineBox or DocxInlinePicture &&
            (fragment.BaselineInset > baselineInset + .001d ||
             fragment.OccupiedHeight - fragment.BaselineInset > lineHeight - baselineInset + .001d)))
            return false;
        if ((ordinaryContent || ordinaryStaticContent) && fixedFlow)
        {
            bool followingText = false;
            for (int index = measured.Count - 1; index >= 0; index--)
            {
                token.ThrowIfCancellationRequested();
                var fragment = measured[index];
                // A measured continuation can wrap away from retained picture
                // paint. Terminal overhangs still lack a qualified row contract;
                // keep their existing fallback, as the legacy wrapper does.
                if (fragment.Source is DocxInlinePicture && fragment.BaselineInset > baselineInset &&
                    (!ordinaryContent || !followingText)) return false;
                followingText |= fragment.Text.Any(span => !string.IsNullOrWhiteSpace(span.Text));
            }
        }
        if (measured.Any(fragment => !double.IsFinite(fragment.Advance) || fragment.Advance < 0d ||
            !double.IsFinite(fragment.BaselineInset) || fragment.BaselineInset < 0d ||
            !double.IsFinite(fragment.OccupiedHeight) || fragment.OccupiedHeight < fragment.BaselineInset)) return false;

        var tabStops = hasTabs ? ScaleTabStopPositions(paragraph.TabStops, scale) : [];
        atoms = new(paragraph, measured, measurer, fontSize, baselineInset, lineHeight, scale, defaultTabStopPoints, tabStops,
            measured.Select((fragment, index) => (fragment, index))
                .Where(item => item.fragment.CounterDependencies != DocxCounterDependencies.None)
                .Select(item => item.index).ToArray())
            { BoundPageNumber = pageNumber, BoundPageCount = pageCount, MathEquations = equations,
                FirstLineTabStops = hasTabs ? ResolveFirstLineHangingTabStops(paragraph, tabStops, scale) : null,
                AutomaticSpacingPoints = automaticSpacing,
                DisplayAlignment = paragraph.Equations.Count == 0 ? null :
                    DocxMathParagraphPolicy.ResolveParagraphDisplayAlignment(paragraph, token) };
        return true;

        void AddMeasuredMath(DocxInlineItem source, DocxPreparedMathParagraph prepared)
        {
            var box = prepared.Box;
            if (prepared.UsesDisplayStyle || box.InlineBreakAfterGlyphs.Count == 0)
            {
                measured.Add(new(source, box.AdvanceWidth * scale, prepared.BaselineInset * scale,
                    prepared.LineHeight * scale, [], prepared));
                return;
            }
            int start = 0;
            double previousEnd = 0d;
            // Associate each source point once. A long formula with many
            // boundaries must not rescan all of them for every wrapped piece.
            DocxMathBookmarkPoint[]? bookmarkPoints = null;
            if (box.BookmarkPoints.Count != 0)
            {
                bookmarkPoints = box.BookmarkPoints.ToArray();
                token.ThrowIfCancellationRequested();
                Array.Sort(bookmarkPoints, (left, right) => left.X.CompareTo(right.X));
                token.ThrowIfCancellationRequested();
            }
            int bookmarkIndex = 0;
            foreach (int end in box.InlineBreakAfterGlyphs.Append(box.Glyphs.Count))
            {
                token.ThrowIfCancellationRequested();
                double origin = box.Glyphs[start].X;
                double endX = end == box.Glyphs.Count ? box.AdvanceWidth :
                    box.Glyphs[end - 1].X + box.Glyphs[end - 1].Advance;
                var glyphs = new DocxMathGlyphPlacement[end - start];
                double inkRight = endX - origin;
                for (int index = start; index < end; index++)
                {
                    token.ThrowIfCancellationRequested();
                    var glyph = box.Glyphs[index] with { X = box.Glyphs[index].X - origin };
                    glyphs[index - start] = glyph;
                    var font = glyph.Font.Font.Font;
                    if (font.TryGetGlyphBounds(glyph.OriginalGlyph, out var bounds))
                        inkRight = Math.Max(inkRight, glyph.X + (bounds.XMax + glyph.TextShear * bounds.YMax) * glyph.FontSize / font.UnitsPerEm);
                }
                List<DocxMathBookmarkPoint>? partBookmarks = null;
                while (bookmarkPoints is not null && bookmarkIndex < bookmarkPoints.Length &&
                    (end == box.Glyphs.Count || bookmarkPoints[bookmarkIndex].X < box.Glyphs[end].X))
                {
                    token.ThrowIfCancellationRequested();
                    var point = bookmarkPoints[bookmarkIndex++];
                    (partBookmarks ??= []).Add(point with { X = point.X - origin });
                }
                var part = prepared with { Box = box with { Width = inkRight,
                    LogicalAdvance = endX - origin, Glyphs = glyphs, InlineBreakAfterGlyphs = [],
                    BookmarkPoints = partBookmarks is null ? [] : partBookmarks } };
                measured.Add(new(source, part.Box.AdvanceWidth * scale, prepared.BaselineInset * scale,
                    prepared.LineHeight * scale, [], part)
                    { MathContinuationAdvance = start == 0 ? null : (origin - previousEnd) * scale });
                previousEnd = endX;
                start = end;
            }
        }
    }

    private static DocxMeasuredInlineAtoms AdmitTabbedPictureExtent(DocxMeasuredInlineAtoms atoms,
        double width, double availablePhysicalWidth, CancellationToken token)
    {
        if (atoms.Paragraph is not { Alignment: DocxTextAlignment.Left, ListLabel: null, Images.Count: 1 } ||
            !DocxPlainBodyFrame.HasAutomaticLineFlow(atoms.Paragraph) || atoms.Fragments.Count < 3 ||
            atoms.Fragments[0].Source is not DocxInlineTab ||
            atoms.Fragments[1] is not { Source: DocxInlinePicture { Image: var picture }, PositionedPicture: null, Advance: var advance } ||
            FitsLineAdvance(advance, width) || advance > availablePhysicalWidth ||
            !SupportsAuthoredRasterPictureExtent(picture) ||
            atoms.Fragments[2].Source is not DocxInlineTab)
            return atoms;

        var stop = ResolveNextTabStop(0d, atoms.FirstLineTabStops ?? atoms.TabStops, atoms.DefaultTabStopPoints);
        if (stop.Kind != DocxTabStopKind.Left || !HasNoTabLeader(stop.LeaderValue)) return atoms;
        for (int i = 3; i < atoms.Fragments.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            if (atoms.Fragments[i].Source is not DocxInlineText text ||
                text.Run.Text.AsSpan(text.Start, text.Length).ContainsAnyExcept(' ')) return atoms;
        }

        return atoms with { KeepsTabbedPictureExtent = true };
    }

    internal static DocxInlineImageLayout PositionOrderedPictureInExactLine(DocxInlineImageLayout image,
        bool clipToLine = true)
    {
        double vmlOffset = image.Story?.Kind == DocxStoryKind.Body ? image.Image.VmlExactBaselineOffsetPoints : 0d;
        double offset = vmlOffset != 0d ? vmlOffset : image.Image.InlineBaselineOffsetPoints;
        bool plainRectangle = image.Image.InlineRectangleFill is not null;
        if (offset == 0d || image.Height <= 0d ||
            image.LineFrame is not { IsUsable: true } line || !plainRectangle && !IsUntransformedEmbeddedPicture(image.Image))
            return image;

        // The exact slot owns its baseline and advance. Shift only the paint.
        double y = image.Y + ResolveInlinePictureBottomOffset(offset, image.Height);
        bool usesLineViewport = clipToLine && vmlOffset == 0d && !plainRectangle;
        double pictureTop = y + image.Height;
        double lineTop = line.Bottom + line.Height;
        double clipBottom = Math.Max(y, line.Bottom);
        return image with
        {
            Y = y,
            // Whole-frame paint uses the enclosing viewport for navigation too.
            LineFrame = usesLineViewport ? line : null,
            ClipBounds = usesLineViewport && (y < line.Bottom || pictureTop > lineTop)
                ? new(image.X, clipBottom, image.Width, Math.Max(0d, Math.Min(pictureTop, lineTop) - clipBottom))
                : null
        };
    }

    private static double ResolveInlinePictureBottomOffset(double offset, double height) =>
        Math.Max(-height, offset);

    private static bool IsUntransformedEmbeddedPicture(DocxInlineImage picture) =>
        picture is { Bytes.Length: > 0, RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false,
            IsCroppedOut: false, Crop.IsEmpty: true, Fill.IsEmpty: true };

    private static bool IsPngOrJpegPicture(DocxInlineImage picture) =>
        OoxImageDecoder.IsPngContentType(picture.ContentType) || OoxImageDecoder.IsJpegContentType(picture.ContentType);

    private static bool IsPlainPngOrJpegPicture(DocxInlineImage picture) =>
        picture is { Opacity: > 0d, Revisions.Count: 0 } && IsUntransformedEmbeddedPicture(picture) &&
        IsPngOrJpegPicture(picture);

    private static bool SupportsAuthoredRasterPictureExtent(DocxInlineImage picture) =>
        picture.InlineBaselineOffsetPoints == 0d && IsPlainPngOrJpegPicture(picture);

    internal static bool TryRebindInlineCounters(DocxMeasuredInlineAtoms atoms, DocxPageNumber? pageNumber, int? pageCount,
        CancellationToken token, [NotNullWhen(true)] out DocxMeasuredInlineAtoms? rebound, int firstUnplacedFragment = 0)
    {
        rebound = null;
        token.ThrowIfCancellationRequested();
        DocxMeasuredInlineFragment[]? changed = null;
        foreach (int index in atoms.CounterFragmentIndices)
        {
            token.ThrowIfCancellationRequested();
            var fragment = atoms.Fragments[index];
            if (fragment.Source is DocxInlineBox box)
            {
                // A box is one atomic source item. Its placed predecessors keep
                // their frames; only an unplaced, newly bound child is measured.
                var dependencies = fragment.CounterDependencies;
                bool bindingChanged = (dependencies & DocxCounterDependencies.PageNumber) != 0 && atoms.BoundPageNumber != pageNumber ||
                    (dependencies & DocxCounterDependencies.PageCount) != 0 && atoms.BoundPageCount != pageCount;
                if (index < firstUnplacedFragment || !bindingChanged) continue;
                if (!DocxFieldText.HasInputs(dependencies, pageNumber, pageCount) || fragment.TextBox is null) return false;
                var frame = CreateInlineTextBoxLayout(box.Box, null, 0d, fragment.Advance, 0d,
                    DocxTextAlignment.Left, atoms.Measurer, atoms.DefaultTabStopPoints, atoms.Scale,
                    pageNumber ?? 0, token, mathEquations: atoms.MathEquations, pageCount: pageCount);
                if (frame is null) return false;
                changed ??= atoms.Fragments.ToArray();
                changed[index] = WithInlineBoxFrame(fragment, frame);
                continue;
            }
            if (fragment.Source is not DocxInlineText { Run.FieldKind: { } kind } source || !kind.IsDynamic()) continue;
            if (atoms.Measurer is null || fragment.Text.Count != 1 || !DocxFieldText.TryResolve(source.Run,
                source.Run.Text.Substring(source.Start, source.Length), pageNumber, pageCount, out string value)) return false;
            var span = fragment.Text[0];
            if (span.Text == value) continue;
            span = span with { Text = value };
            var segments = CreateTextSegments([span], 0d, atoms.FontSize, atoms.Measurer, [], 36d);
            double width = segments.Count == 0 ? 0d : segments[^1].X + segments[^1].Width;
            if (!double.IsFinite(width) || width < 0d) return false;
            changed ??= atoms.Fragments.ToArray();
            changed[index] = fragment with { Advance = width, Text = [span], TextSegments = segments };
        }
        rebound = changed is null ? atoms : atoms with { Fragments = changed, BoundPageNumber = pageNumber, BoundPageCount = pageCount };
        return true;
    }

    private static DocxMeasuredInlineFragment WithInlineBoxFrame(DocxMeasuredInlineFragment fragment, DocxInlineTextBoxLayout frame) =>
        fragment with { Advance = frame.BoxWidth, BaselineInset = frame.BoxHeight, OccupiedHeight = frame.BoxHeight,
            TextBox = frame, VisibleSourceExtent = fragment.VisibleSourceExtent is { } visible
                ? visible with { EndOffset = frame.BoxWidth, AboveBaseline = frame.BoxHeight } : null };

    internal static bool TryWrapOrderedInlineAtoms(DocxMeasuredInlineAtoms atoms, double firstWidth, double nextWidth,
        CancellationToken token, [NotNullWhen(true)] out IReadOnlyList<DocxMeasuredInlineLine>? lines,
        double? physicalTextBaselineInset = null, (double Position, double FrameWidth)? leadingDecimalTab = null,
        bool bindDrawingPositions = false)
    {
        if (!TryWrapOrderedInlineAtomsCore(atoms, firstWidth, nextWidth, token, out lines, physicalTextBaselineInset,
            default, stopAfterFirstLine: false, leadingDecimalTab)) return false;
        if (!bindDrawingPositions) return true;
        var positions = MeasureDrawingTextPositions(atoms, token);
        if (positions.Length == 0) return true;

        var placedLines = lines.ToArray();
        int next = 0;
        for (int index = 0; index < placedLines.Length && next < positions.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            placedLines[index] = BindOrderedDrawingPositions(placedLines[index], positions, ref next, token);
        }
        lines = placedLines;
        return true;
    }

    internal static bool TryGetNextOrderedInlineLine(DocxMeasuredInlineAtoms atoms, DocxInlineSourceCursor cursor,
        double firstWidth, double nextWidth, CancellationToken token,
        [NotNullWhen(true)] out DocxMeasuredInlineLine? line, double? physicalTextBaselineInset = null)
    {
        line = null;
        if (cursor.IsComplete(atoms)) return false;
        if (!TryWrapOrderedInlineAtomsCore(atoms, firstWidth, nextWidth, token, out var lines,
            physicalTextBaselineInset, cursor, stopAfterFirstLine: true)) return false;
        line = lines[0];
        return true;
    }

    private static bool TryWrapOrderedInlineAtomsCore(DocxMeasuredInlineAtoms atoms, double firstWidth, double nextWidth,
        CancellationToken token, [NotNullWhen(true)] out IReadOnlyList<DocxMeasuredInlineLine>? lines,
        double? physicalTextBaselineInset, DocxInlineSourceCursor cursor, bool stopAfterFirstLine,
        (double Position, double FrameWidth)? leadingDecimalTab = null)
    {
        lines = null;
        if (!double.IsFinite(firstWidth) || !double.IsFinite(nextWidth) || firstWidth <= 0d || nextWidth <= 0d) return false;
        var paragraph = atoms.Paragraph;
        var measured = atoms.Fragments;
        // Preparation admits text, tabs and labels only with text metrics.
        IDocxTextMeasurer RequireTextMeasurer() =>
            atoms.Measurer ?? throw new InvalidOperationException("A measured text fragment requires text metrics.");
        double fontSize = atoms.FontSize, baselineInset = atoms.BaselineInset, lineHeight = atoms.LineHeight,
            scale = atoms.Scale, defaultTabStopPoints = atoms.DefaultTabStopPoints;
        var tabStops = atoms.TabStops;
        if (cursor.AtomIndex < 0 || cursor.AtomIndex > measured.Count + 1 || cursor.TextOffset < 0 || cursor.LineIndex < 0 ||
            cursor.AtomIndex >= measured.Count && cursor.TextOffset != 0) return false;
        DocxMeasuredInlineFragment? partial = null;
        if (cursor.TextOffset != 0)
        {
            var original = measured[cursor.AtomIndex];
            if (original.Source is not DocxInlineText source || original.Text.Count != 1) return false;
            bool field = source.Run.FieldKind is { } kind && kind.IsDynamic();
            string fullValue = field ? cursor.BoundFieldValue ?? original.Text[0].Text : original.Text[0].Text;
            if (cursor.TextOffset >= fullValue.Length || !field && cursor.BoundFieldValue is not null) return false;
            var span = original.Text[0] with { Text = fullValue[cursor.TextOffset..],
                SourceTextOffsetInRun = original.Text[0].SourceTextOffsetInRun + cursor.TextOffset };
            var segments = CreateTextSegments(NormalizeHiddenBreakSpans([span], false),
                0d, fontSize, RequireTextMeasurer(), [], 36d);
            double partWidth = segments.Count == 0 ? 0d : segments[^1].X + segments[^1].Width;
            if (!double.IsFinite(partWidth) || partWidth < 0d) return false;
            partial = original with
            {
                Source = field ? source : source with { Start = source.Start + cursor.TextOffset, Length = source.Length - cursor.TextOffset },
                Advance = partWidth, Text = [span], TextSegments = segments
            };
        }
        var output = new List<DocxMeasuredInlineLine>();
        bool fitFixedPictures = HasCapturedOrdinaryInlineContent(paragraph) && DocxPlainBodyFrame.HasFixedLineFlow(paragraph);
        bool hasPlainLeaderFlow = paragraph is { Images.Count: 0, InlineTextBoxes.Count: 0, Equations.Count: 0 };
        DocxMeasuredInlineFragment Atom(int index, double? availableWidth = null)
        {
            var fragment = index == cursor.AtomIndex && partial is not null ? partial : measured[index];
            if (fitFixedPictures && fragment.Source is DocxInlinePicture picture &&
                fragment.BaselineInset > baselineInset)
            {
                // Preserve the legacy width-fitted paint of an overhanging
                // fixed-slot picture. Its source still consumes advance before
                // the next word; the declared row never grows to contain ink.
                var (width, height) = ResolveInlineImageSize(picture.Image,
                    availableWidth ?? (output.Count == 0 ? firstWidth : nextWidth), scale);
                return fragment with { Advance = width, BaselineInset = height,
                    OccupiedHeight = height + fragment.OccupiedHeight - fragment.BaselineInset };
            }
            return fragment;
        }
        var current = new List<DocxMeasuredInlineFragment>();
        double? leadingTabAdvance = null;
        if (leadingDecimalTab is { } leading && measured.Count != 0 && Atom(0).Source is not DocxInlineBreak &&
            TryFitAlignedField(new(leading.Position, DocxTabStopKind.Decimal), 0, 0d, leading.FrameWidth, out double leadingStart))
            leadingTabAdvance = leadingStart;
        double advance = leadingTabAdvance ?? 0d, above = baselineInset, below = Math.Max(0d, lineHeight - baselineInset);
        bool authoredLineStart = cursor.AtomIndex == 0 && cursor.LineIndex == 0 ||
            cursor.AtomIndex > 0 && measured[cursor.AtomIndex - 1].Source is DocxInlineBreak;
        int spaceRunStart = 0, spaceRunEnd = 0;
        bool spaceRunBreaks = true;
        bool alignedTabField = false;
        for (int index = cursor.AtomIndex; index < measured.Count;)
        {
            token.ThrowIfCancellationRequested();
            if (Atom(index).Source is DocxInlineBreak)
            {
                Flush(new(index + 1), explicitBreak: true);
                authoredLineStart = true;
                if (stopAfterFirstLine) { lines = output; return true; }
                index++; continue;
            }
            if (Atom(index).Source is DocxInlineTab tab)
            {
                double defaultStop = defaultTabStopPoints * scale;
                // Resolve only positioning stops. Bar stops are decorative, and
                // an unused stop cannot affect admission of this inline content.
                var activeStops = cursor.LineIndex == 0 && output.Count == 0 ? atoms.FirstLineTabStops ?? tabStops : tabStops;
                var tabStop = ResolveNextTabStop(advance, activeStops, defaultStop);
                if (!SupportsOrderedTabStop(tabStop)) return false;
                double available = output.Count == 0 ? firstWidth : nextWidth;
                if (!TryPlaceTab(tabStop, index + 1, advance, available, out double start))
                {
                    if (current.Count == 0) return false;
                    // The cursor resumes at the tab. Resolve it from the start
                    // of the next line just as a resumed layout would.
                    var nextStop = ResolveNextTabStop(0d, tabStops, defaultStop);
                    if (!SupportsOrderedTabStop(nextStop) ||
                        !TryPlaceTab(nextStop, index + 1, 0d, nextWidth, out start)) return false;
                    Flush(new(index));
                    if (stopAfterFirstLine) { lines = output; return true; }
                    tabStop = nextStop;
                }
                double gap = start - advance;
                current.Add(Atom(index) with { Advance = gap,
                    TabLeader = DocxTabLeader.Create(tabStop.LeaderValue, tab.Run, gap, hasPlainLeaderFlow) });
                advance = start;
                alignedTabField = tabStop.Kind != DocxTabStopKind.Left;
                index++;
                continue;
            }
            int end = index + 1;
            bool space = IsBreakableSpace(index);
            DocxInlineItem sourceItem = Atom(index).Source;
            bool text = sourceItem is DocxInlineText;
            var fontlessBox = atoms.Measurer is null ? sourceItem as DocxInlineBox : null;
            // A formatting/run boundary is not a word-break opportunity.
            if (!space && text)
                while (end < measured.Count && Atom(end).Source is DocxInlineText && !IsBreakableSpace(end)) end++;
            double groupWidth = MeasureGroup(index, end).Advance;
            double width = output.Count == 0 ? firstWidth : nextWidth;
            double remainingWidth = width - advance - BoundaryBefore(Atom(index));
            bool wraps = current.Count != 0 && !FitsLineAdvance(groupWidth, remainingWidth);
            // A moved word must fit the continuation frame. A wider first
            // line cannot make a word on a hanging continuation fit.
            double emptyLineWidth = text && (wraps || output.Count > 0) ? nextWidth : Math.Max(firstWidth, nextWidth);
            // The first tab stays on its own line when the sole picture cannot
            // follow it. The picture's physical owner can admit its full extent
            // on the continuation without widening the nominal tab stops.
            bool keepsPictureExtent = index == 1 && atoms.KeepsTabbedPictureExtent;
            bool overwide = !keepsPictureExtent && fontlessBox is null && !FitsLineAdvance(groupWidth, emptyLineWidth);
            DocxWrappedTextLine[]? wrapped = null;
            DocxTextSpan[]? spans = null;
            if (wraps && !space && remainingWidth > 0d && text &&
                HasPreferredBreak(index, end, allowEastAsianBreaks: !alignedTabField))
            {
                // Fill the rest of an occupied line only at a preferred break.
                // Emergency splitting still starts on an empty line.
                spans = ReadTextGroup(index, end);
                var preferred = WrapGroup(spans, remainingWidth, firstLineHasContent: true,
                    allowEastAsianBreaks: !alignedTabField);
                if (preferred.Length > 1 && preferred[0].EndsWithIntraTokenBreak) wrapped = preferred;
            }
            if (wrapped is not null || overwide)
            {
                if (wrapped is null)
                {
                    if (!text) return false;
                    if (current.Count != 0)
                    {
                        Flush(new(index));
                        if (stopAfterFirstLine) { lines = output; return true; }
                    }
                    wrapped = WrapGroup(spans ?? ReadTextGroup(index, end), output.Count == 0 ? firstWidth : nextWidth);
                }
                if (wrapped.Length == 0) return false;
                for (int lineIndex = 0; lineIndex < wrapped.Length; lineIndex++)
                {
                    token.ThrowIfCancellationRequested();
                    foreach (var span in wrapped[lineIndex].Spans)
                    {
                        DocxInlineText source;
                        if (span.StyleRun.FieldKind is { } fieldKind && fieldKind.IsDynamic())
                        {
                            // A resolved counter may have more digits than its
                            // canonical placeholder. Its source stays canonical;
                            // the cursor carries a partially consumed value.
                            source = measured.Skip(index).Take(end - index)
                                .Select(fragment => fragment.Source).OfType<DocxInlineText>()
                                .First(item => ReferenceEquals(item.Run, span.StyleRun));
                        }
                        else
                        {
                            int offset = span.SourceTextOffsetInRun - Math.Max(0, span.StyleRun.SourceTextOffsetInRun);
                            if (offset < 0 || offset > span.StyleRun.Text.Length) return false;
                            source = new(span.StyleRun, offset, Math.Min(span.Text.Length, span.StyleRun.Text.Length - offset));
                        }
                        var segments = CreateTextSegments([span], 0d, fontSize, RequireTextMeasurer(), [], 36d);
                        double partWidth = segments.Count == 0 ? 0d : segments[^1].X + segments[^1].Width;
                        if (!double.IsFinite(partWidth) || partWidth < 0d) return false;
                        var part = new DocxMeasuredInlineFragment(source, partWidth, baselineInset, Math.Max(lineHeight, baselineInset), [span])
                            { TextSegments = segments, SourceItemIndex = span.SourceInlineItemIndex };
                        part = part with { LeadingAdvance = BoundaryBefore(part) };
                        current.Add(part);
                        advance += part.LeadingAdvance + partWidth;
                    }
                    if (lineIndex + 1 < wrapped.Length)
                    {
                        // Painted spans omit nonprinting characters and can be
                        // empty. The next row's raw source start still records
                        // exactly what this row consumed.
                        var endCursor = CursorAtSourceOffset(wrapped[lineIndex + 1].SourceTextStart, index, end);
                        if (endCursor is null) return false;
                        Flush(endCursor.Value);
                        if (stopAfterFirstLine) { lines = output; return true; }
                    }
                }
                index = end;
                continue;
            }
            if (wraps)
            {
                if (Atom(index).Math is { Box.AllowsInlineRelocation: false }) return false;
                Flush(new(index));
                if (stopAfterFirstLine) { lines = output; return true; }
                groupWidth = MeasureGroup(index, end).Advance;
            }
            DocxMeasuredInlineFragment? fittedBox = null;
            double lineWidth = output.Count == 0 ? firstWidth : nextWidth;
            if (!keepsPictureExtent && current.Count == 0 && !FitsLineAdvance(groupWidth, lineWidth))
            {
                if (fontlessBox is not null)
                {
                    // Fit the whole box after choosing its line. A box that
                    // follows another item wraps before its children reflow.
                    var frame = CreateInlineTextBoxLayout(fontlessBox.Box, null, 0d, lineWidth, 0d,
                        DocxTextAlignment.Left, null, defaultTabStopPoints, scale, atoms.BoundPageNumber ?? 0,
                        token, mathEquations: atoms.MathEquations, pageCount: atoms.BoundPageCount);
                    if (frame is null) return false;
                    fittedBox = WithInlineBoxFrame(Atom(index), frame);
                }
                else if (output.Count == 0 && FitsLineAdvance(groupWidth, nextWidth))
                {
                    if (Atom(index).Math is { Box.AllowsInlineRelocation: false }) return false;
                    Flush(new(index));
                    if (stopAfterFirstLine) { lines = output; return true; }
                }
                else return false;
            }
            if (space && current.Count == 0 && !authoredLineStart) { index = end; continue; }
            for (; index < end; index++)
            {
                var atom = fittedBox ?? Atom(index);
                var fragment = atom with { LeadingAdvance = BoundaryBefore(atom) };
                current.Add(fragment); advance += fragment.LeadingAdvance + fragment.Advance;
                above = Math.Max(above, fragment.BaselineInset);
                below = Math.Max(below, fragment.OccupiedHeight - fragment.BaselineInset);
            }
        }
        if (current.Count != 0 || output.Count == 0 || authoredLineStart) Flush(new(measured.Count + 1));
        if (!stopAfterFirstLine && atoms.DisplayAlignment == DocxMathDisplayAlignment.CenterGroup)
        {
            // A prose/image row ends the display group. Center the widest
            // occupied row once, preserving each fraction's own internal frame.
            for (int first = 0; first < output.Count;)
            {
                token.ThrowIfCancellationRequested();
                if (!output[first].IsDisplayGroup) { first++; continue; }
                int end = first;
                double groupAdvance = 0d;
                while (end < output.Count && output[end].IsDisplayGroup)
                {
                    token.ThrowIfCancellationRequested();
                    groupAdvance = Math.Max(groupAdvance, output[end++].Advance);
                }
                for (; first < end; first++)
                {
                    token.ThrowIfCancellationRequested();
                    output[first] = output[first] with { DisplayGroupAdvance = groupAdvance };
                }
            }
        }
        lines = output; return true;

        static bool SupportsOrderedTabStop(DocxResolvedTabStop stop) =>
            (stop.Kind is DocxTabStopKind.Left or DocxTabStopKind.Center or DocxTabStopKind.Right or DocxTabStopKind.Decimal) &&
            (HasNoTabLeader(stop.LeaderValue) || DocxTabLeader.ResolveGlyph(stop.LeaderValue) is not null);

        bool TryPlaceTab(DocxResolvedTabStop stop, int fieldIndex, double lineAdvance, double available, out double start)
        {
            if (stop.Kind is DocxTabStopKind.Decimal or DocxTabStopKind.Right or DocxTabStopKind.Center)
                return TryFitAlignedField(stop, fieldIndex, lineAdvance, available, out start);
            start = stop.PositionPoints;
            return double.IsFinite(start) && start >= lineAdvance && start <= available;
        }

        bool TryFitAlignedField(DocxResolvedTabStop stop, int startIndex, double lineAdvance, double available, out double start)
        {
            int end = startIndex;
            while (end < measured.Count && Atom(end).Source is not (DocxInlineTab or DocxInlineBreak))
            {
                token.ThrowIfCancellationRequested();
                end++;
            }
            bool decimalTab = stop.Kind == DocxTabStopKind.Decimal;
            var field = MeasureGroup(startIndex, end, decimalTab, available);
            double? anchor = decimalTab ? field.DecimalOffset ?? field.Advance : null;
            return TryFitAlignedTabField(stop, field.Advance, anchor, lineAdvance, available, out start);
        }

        bool HasPreferredBreak(int begin, int end, bool allowEastAsianBreaks)
        {
            for (int i = begin; i < end; i++)
            {
                token.ThrowIfCancellationRequested();
                if (Atom(i).Text.Any(span => DocxLineBreakOpportunities.ContainsOpportunity(span.Text) ||
                    allowEastAsianBreaks && DocxLineBreakOpportunities.MayHaveEastAsianBoundary(span.Text))) return true;
            }
            return false;
        }

        DocxTextSpan[] ReadTextGroup(int begin, int end) =>
            Enumerable.Range(begin, end - begin).SelectMany(index => Atom(index).Text).ToArray();

        DocxWrappedTextLine[] WrapGroup(DocxTextSpan[] spans, double width, bool firstLineHasContent = false,
            bool allowEastAsianBreaks = true)
        {
            var wrapped = WrapTextLines(spans, width, nextWidth, fontSize, RequireTextMeasurer(), [], 36d,
                ShouldAllowCharacterLevelWordWrap(paragraph), dynamicFieldPageNumber: null,
                cancellationToken: token, firstLineHasContent: firstLineHasContent, allowEastAsianBreaks: allowEastAsianBreaks);
            // Cursor mode needs the next source offset, not every later line.
            return (stopAfterFirstLine ? wrapped.Take(2) : wrapped).ToArray();
        }

        (double Advance, double? DecimalOffset) MeasureGroup(int begin, int end, bool locateDecimal = false,
            double? availableWidth = null)
        {
            double width = 0d;
            double? decimalOffset = null;
            DocxMeasuredInlineFragment? previous = null;
            for (int index = begin; index < end; index++)
            {
                token.ThrowIfCancellationRequested();
                var fragment = Atom(index, availableWidth);
                if (previous is not null) width += InlineBoundaryAdvance(previous, fragment);
                if (locateDecimal && decimalOffset is null && fragment.Text is [var span])
                {
                    int separator = FindDecimalTabSeparator(span.Text);
                    if (separator >= 0)
                    {
                        var prefix = NormalizeHiddenBreakSpans([span with { Text = span.Text[..separator] }], false);
                        decimalOffset = width + MeasureTextFieldSpans(prefix, fontSize, RequireTextMeasurer()).Width;
                    }
                }
                width += fragment.Advance;
                if (!IsEmptyInlineText(fragment)) previous = fragment;
            }
            return (width, decimalOffset);
        }

        // A separate run containing only nonprinting break characters keeps its
        // source position, but cannot interrupt the visible glyph pair's kerning.
        static bool IsEmptyInlineText(DocxMeasuredInlineFragment fragment) =>
            fragment.Source is DocxInlineText && fragment.TextSegments.Count == 0;

        double BoundaryBefore(DocxMeasuredInlineFragment fragment)
        {
            if (IsEmptyInlineText(fragment)) return 0d;
            for (int index = current.Count - 1; index >= 0; index--)
            {
                token.ThrowIfCancellationRequested();
                if (!IsEmptyInlineText(current[index])) return InlineBoundaryAdvance(current[index], fragment);
            }
            return 0d;
        }

        DocxInlineSourceCursor? CursorAtSourceOffset(int offset, int begin, int end)
        {
            if (offset < 0) return null;
            for (int index = begin; index < end; index++)
            {
                var original = measured[index];
                var fragment = Atom(index);
                if (original.Source is not DocxInlineText source || original.Text.Count != 1 || fragment.Text.Count != 1) return null;
                if (offset >= fragment.Text[0].Text.Length)
                {
                    offset -= fragment.Text[0].Text.Length;
                    continue;
                }
                bool field = source.Run.FieldKind is { } kind && kind.IsDynamic();
                string value = field && index == cursor.AtomIndex && cursor.BoundFieldValue is { } bound
                    ? bound : original.Text[0].Text;
                int consumed = fragment.Text[0].SourceTextOffsetInRun - original.Text[0].SourceTextOffsetInRun + offset;
                if (consumed < 0 || consumed > value.Length) return null;
                return consumed >= value.Length ? new(index + 1) : new(index, consumed, field ? value : null);
            }
            return offset == 0 ? new(end) : null;
        }

        bool IsBreakableSpace(int index)
        {
            if (!IsSpace(Atom(index))) return false;
            if (index < spaceRunStart || index >= spaceRunEnd)
            {
                // Several formatted runs can contribute to the same space.
                // Inspect the following source once for the entire space run.
                spaceRunStart = index;
                spaceRunEnd = index + 1;
                while (spaceRunEnd < measured.Count && IsSpace(measured[spaceRunEnd]))
                {
                    token.ThrowIfCancellationRequested();
                    spaceRunEnd++;
                }
                spaceRunBreaks = spaceRunEnd == measured.Count ||
                    measured[spaceRunEnd].Source is not DocxInlineText { Length: > 0 } next ||
                    !OoxTextBreakRules.IsWordJoiner(next.Run.Text[next.Start]);
            }
            return spaceRunBreaks;
        }

        static bool IsSpace(DocxMeasuredInlineFragment fragment) => fragment.Source is DocxInlineText { Length: > 0 } text &&
            OoxTextBreakRules.IsBreakableWhitespaceChar(text.Run.Text[text.Start]);
        double InlineBoundaryAdvance(DocxMeasuredInlineFragment left, DocxMeasuredInlineFragment right)
        {
            if (ReferenceEquals(left.Source, right.Source) && right.MathContinuationAdvance is { } mathGap)
                return mathGap;
            // Word merges adjacent math zones. Reuse the same atom glue as a
            // structured equation row so independent fractions keep their bars.
            if (left.Math is { } beforeMath && right.Math is { } afterMath &&
                !ReferenceEquals(beforeMath.Equation, afterMath.Equation) &&
                beforeMath.Box.Edges is { } beforeEdges && afterMath.Box.Edges is { FirstNormalText: false } afterEdges)
            {
                double spacingSize = afterMath.Equation.ParentFontSize ?? afterMath.Box.ParentMetrics?.Size ?? fontSize;
                return DocxMathRowLayout.Glue(beforeEdges.Last, afterEdges.First) * spacingSize * scale / 18d;
            }
            if (left.Text.Count == 0 || right.Text.Count == 0) return 0d;
            var beforeSpans = NormalizeHiddenBreakSpans(left.Text, false);
            var afterSpans = NormalizeHiddenBreakSpans(right.Text, false);
            if (beforeSpans.Count == 0 || afterSpans.Count == 0) return 0d;
            var before = beforeSpans[^1];
            var after = afterSpans[0];
            if (!ReferenceEquals(before.StyleRun, after.StyleRun) &&
                !HaveSameInlineMeasurementState(before.StyleRun, after.StyleRun))
                return DocxTextSpacing.BoundarySpacing(before.StyleRun, before.Text, after.StyleRun, after.Text);
            // Source-run boundaries with unchanged measurement state do not
            // reset pair kerning. Keep their separate annotation/source owners.
            // Decode complete Unicode scalars, including
            // replacement scalars for malformed input, as the text measurer does.
            System.Text.Rune.DecodeLastFromUtf16(before.Text, out var last, out _);
            System.Text.Rune.DecodeFromUtf16(after.Text, out var first, out _);
            return RequireTextMeasurer().MeasureTextBoundary(
                before.StyleRun, last, after.StyleRun, first, GetTextSpanFontSize(before, fontSize));
        }
        void Flush(DocxInlineSourceCursor endCursor, bool explicitBreak = false)
        {
            // Only soft wrapping discards the next line's leading spaces.
            // Authored starts retain their spaces and the closing paragraph
            // mark owns a final text strut after a trailing hard break.
            if (endCursor.TextOffset == 0 && endCursor.AtomIndex <= measured.Count &&
                (endCursor.AtomIndex == 0 || measured[endCursor.AtomIndex - 1].Source is not DocxInlineBreak))
            {
                while (endCursor.AtomIndex < measured.Count && IsBreakableSpace(endCursor.AtomIndex))
                    endCursor = endCursor with { AtomIndex = endCursor.AtomIndex + 1 };
                if (endCursor.AtomIndex == measured.Count)
                    endCursor = endCursor with { AtomIndex = measured.Count + 1 };
            }
            authoredLineStart = false;
            while (current.Count != 0 && IsSpace(current[^1]))
            {
                var removed = current[^1];
                advance -= removed.Advance + removed.LeadingAdvance; current.RemoveAt(current.Count - 1);
            }
            bool displayGroup = current.Any(fragment => fragment.Math is not null) &&
                current.All(fragment => fragment.Math is { UsesDisplayStyle: true } ||
                    fragment.Source is DocxInlineText text &&
                    text.Run.Text.AsSpan(text.Start, text.Length).IsWhiteSpace());
            if (!displayGroup && paragraph.Alignment == DocxTextAlignment.Justified &&
                leadingTabAdvance is null && !endCursor.IsComplete(atoms) &&
                !current.Any(fragment => fragment.Source is DocxInlineTab))
            {
                double available = output.Count == 0 ? firstWidth : nextWidth;
                int spaces = 0;
                foreach (var fragment in current)
                    foreach (var span in fragment.Text)
                        foreach (char character in span.Text)
                        {
                            token.ThrowIfCancellationRequested();
                            if (IsJustificationSpace(character)) spaces++;
                        }
                if (spaces != 0 && available - advance > .001d)
                {
                    // Intrinsic boxes and run boundaries keep their advances;
                    // only retained source whitespace shares the remaining width.
                    double extraPerSpace = (available - advance) / spaces;
                    bool hasPrecedingContent = false;
                    for (int index = 0; index < current.Count; index++)
                    {
                        token.ThrowIfCancellationRequested();
                        var fragment = current[index];
                        int count = fragment.Text.Sum(span => span.Text.Count(IsJustificationSpace));
                        if (count == 0)
                        {
                            hasPrecedingContent |= fragment.TextSegments.Count != 0 || fragment.Math is not null ||
                                fragment.Source is DocxInlinePicture or DocxInlineBox;
                            continue;
                        }
                        var segments = new List<DocxTextSegmentLayout>();
                        double segmentX = 0d;
                        for (int spanIndex = 0; spanIndex < fragment.Text.Count; spanIndex++)
                        {
                            var span = fragment.Text[spanIndex];
                            segmentX = AddJustifiedSpanSegments(span, segmentX, extraPerSpace, fontSize,
                                RequireTextMeasurer(), segments, ref hasPrecedingContent);
                            if (spanIndex + 1 < fragment.Text.Count)
                                segmentX += DocxTextSpacing.BoundarySpacing(span.StyleRun, span.Text,
                                    fragment.Text[spanIndex + 1].StyleRun, fragment.Text[spanIndex + 1].Text);
                        }
                        current[index] = fragment with { Advance = fragment.Advance + count * extraPerSpace, TextSegments = segments };
                    }
                    advance = available;
                }
            }
            double textInset = baselineInset;
            if (physicalTextBaselineInset is { } physicalInset && !displayGroup &&
                current.Any(fragment => fragment.Math is not null) &&
                current.All(fragment => fragment.Math is { } math
                    ? !math.UsesDisplayStyle &&
                      math.Box.AboveBaseline * scale <= physicalInset &&
                      math.Box.BelowBaseline * scale <= lineHeight + atoms.AutomaticSpacingPoints - physicalInset
                    : fragment.Source is DocxInlineText or DocxInlineTab))
            {
                // Contained ink shares the ordinary physical text strut, but
                // its prepared occupied frame still contributes leading once.
                textInset = physicalInset;
                above = physicalInset;
                below = Math.Max(0d, lineHeight - physicalInset);
                foreach (var fragment in current)
                {
                    token.ThrowIfCancellationRequested();
                    if (fragment.Math is null) { continue; }
                    above = Math.Max(above, fragment.BaselineInset);
                    below = Math.Max(below, fragment.OccupiedHeight - fragment.BaselineInset);
                }
            }
            double frameAbove = 0d, frameBelow = 0d, imageExtraBelow = 0d;
            bool onlyFrames = current.Count != 0, hasFrame = false, hasText = false, hasMath = false;
            foreach (var fragment in current)
            {
                token.ThrowIfCancellationRequested();
                if (fragment.Source is DocxInlinePicture or DocxInlineBox or DocxInlineDiagramFootprint)
                {
                    hasFrame = true;
                    frameAbove = Math.Max(frameAbove, fragment.BaselineInset);
                    frameBelow = Math.Max(frameBelow, fragment.OccupiedHeight - fragment.BaselineInset);
                    if (fragment.Source is DocxInlinePicture && fragment.PositionedPicture is null)
                        imageExtraBelow = Math.Max(imageExtraBelow, fragment.OccupiedHeight - fragment.BaselineInset);
                }
                else
                {
                    onlyFrames = false;
                    hasText |= fragment.Source is DocxInlineText or DocxInlineTab;
                    hasMath |= fragment.Math is not null;
                }
            }
            // An intrinsic frame that owns the row also owns its lower edge.
            // A discarded trailing space must not leave an unused text descent.
            // Short frames keep the paragraph strut; authored minimum/exact slots
            // and the empty row after a hard break are resolved independently.
            if (current is [{ PositionedPicture: not null }])
            {
                // A sole picture keeps at least the font's height. Lowering
                // occupies that strut before it lengthens the line.
                above = Math.Max(frameAbove, lineHeight - frameBelow);
                below = frameBelow;
                textInset = above;
            }
            else if (onlyFrames && frameAbove >= above && frameAbove + frameBelow >= lineHeight + atoms.AutomaticSpacingPoints)
                below = frameBelow;
            // Prepared mathematical rows retain their existing shared strut.
            // Its leading/descent contract is distinct from an ordinary text
            // row wrapped away from its paragraph's equation.
            else if (hasFrame && frameAbove >= above && hasText && !hasMath &&
                physicalTextBaselineInset is { } frameTextInset)
                below = Math.Max(below, lineHeight - frameTextInset);
            // Picture owners can grow a mixed row's descent beyond the text
            // strut. Charge that growth after resolving the container's physical
            // text inset; taking the maximum against the strut would absorb it.
            if (hasText && imageExtraBelow > 0d)
                below = Math.Max(below, Math.Max(0d, lineHeight -
                    (physicalTextBaselineInset ?? baselineInset)) + imageExtraBelow);
            IReadOnlyList<DocxTextSegmentLayout> labelSegments = [];
            if (cursor.LineIndex == 0 && output.Count == 0 && paragraph.ListLabel is { } label)
            {
                var style = paragraph.Runs.FirstOrDefault() ?? paragraph.ParagraphMarkRun ??
                    new DocxTextRun(string.Empty, fontSize, null, false, false, false, null, null);
                labelSegments = CreateListLabelSegments(label, style, fontSize,
                    GetParagraphLabelStartOffset(paragraph, scale), RequireTextMeasurer(),
                    GetParagraphFirstLineTextStartOffset(paragraph, fontSize, RequireTextMeasurer(), scale, defaultTabStopPoints));
                above += ResolveListLabelFirstLineExtraLeading(paragraph, fontSize, RequireTextMeasurer());
            }
            // A prepared display row already owns its automatic expansion;
            // retain the ordinary expanded strut as a floor, without charging
            // it again. Inline rows own expansion after their intrinsic frame.
            below = displayGroup
                ? Math.Max(below, lineHeight + atoms.AutomaticSpacingPoints - baselineInset)
                : below + atoms.AutomaticSpacingPoints;
            if (paragraph.LineSpacingPoints is { } minimum && DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph))
                above += Math.Max(0d, minimum * scale - above - below);
            if (DocxPlainBodyFrame.HasFixedLineFlow(paragraph))
            {
                above = baselineInset;
                below = lineHeight - baselineInset;
                textInset = baselineInset;
            }
            output.Add(new(current.ToArray(), advance, above, above + below)
                { DisplayAlignment = displayGroup ? atoms.DisplayAlignment : null,
                    ListLabelSegments = labelSegments, TextBaselineInset = textInset,
                    LeadingTabAdvance = leadingTabAdvance ?? 0d,
                    EndsAtExplicitBreak = explicitBreak,
                    EndsInAlignedTabField = alignedTabField,
                    EndCursor = endCursor with { LineIndex = cursor.LineIndex + output.Count + 1 } });
            current.Clear(); advance = 0d; above = baselineInset; below = Math.Max(0d, lineHeight - baselineInset);
            leadingTabAdvance = null;
            alignedTabField = false;
        }
    }
}
