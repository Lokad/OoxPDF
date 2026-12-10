namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    // Both sides of the gap join only between shaded paragraphs with matching
    // background edges. Text alignment, first-line indent and colors may differ.
    private static bool CanJoinParagraphShading(DocxParagraph previous, DocxParagraph next) =>
        previous.Shading is not null && next.Shading is not null &&
        ParagraphShadingLeftInset(previous, 1d) == ParagraphShadingLeftInset(next, 1d) &&
        GetParagraphRightInset(previous, 1d) == GetParagraphRightInset(next, 1d);

    private static bool HasFollowingParagraphShading(IReadOnlyList<DocxBodyElement> elements, int index) =>
        index + 1 < elements.Count && elements[index] is DocxParagraphElement current &&
        elements[index + 1] is DocxParagraphElement next && CanJoinParagraphShading(current.Paragraph, next.Paragraph);

    private static double ParagraphShadingLeftInset(DocxParagraph paragraph, double scale) =>
        Math.Min(GetParagraphTextStartOffset(paragraph, scale), paragraph.ListLabel is null
            ? GetParagraphFirstLineIndentOffset(paragraph, scale)
            : GetParagraphLabelStartOffset(paragraph, scale));

    private static double ResolveParagraphShadingBeforeSpacing(DocxParagraph? previous, DocxParagraph paragraph,
        DocxParagraphSpacingProfile spacing)
    {
        if (previous is null || !CanJoinParagraphShading(previous, paragraph)) return 0d;
        return Math.Max(0d, spacing.AppliedBeforeSpacing - spacing.PendingAfterSpacing);
    }

    private static DocxTextLineLayout JoinPrintedParagraphShading(List<DocxLayoutItem> placed,
        DocxTextLineLayout line, DocxParagraphSpacingProfile spacing)
    {
        if (line.ParagraphShadingFrame is not { } paint || line.SourceParagraph is not { } paragraph ||
            line.SourceBlockIndex is not int block || placed.Count == 0 ||
            placed[^1] is not DocxTextLineLayout { ParagraphShadingFrame: { } previousPaint,
                SourceParagraph: { } previousParagraph, SourceBlockIndex: { } previousBlock,
                BodyLineBoxBaselineInsetPoints: not null } previous ||
            previous.LineHeightSource is not (DocxLineHeightSource.BodySingleLineAuto or DocxLineHeightSource.AtLeastLineSpacing) ||
            !DocxPlainBodyFrame.IsPlainParagraph(previousParagraph)) return line;
        bool sameParagraph = previousBlock == block;
        if (!sameParagraph && (previousBlock + 1 != block || !CanJoinParagraphShading(previousParagraph, paragraph))) return line;
        if (!ParagraphShadingEdgesAlign(previous, line)) return line;

        // The first natural box owns its top. Connected lines fill the actual
        // gap above the next box, including minimum leading. Paragraph spacing
        // already resolved contextual suppression; an authored after-value
        // cannot paint space that placement did not consume. Different colors
        // keep their respective after/before portions of the placed gap.
        double previousAfter = sameParagraph ? 0d : spacing.PendingAfterSpacing;
        double before = sameParagraph ? 0d : ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacing);
        previousPaint = previousPaint with { Height = Math.Max(0d, previousPaint.Height - previousAfter) };
        paint = paint with { BaselineInset = paint.BaselineInset - before, Height = Math.Max(0d, paint.Height - before) };
        double previousBottom = previous.BaselineY + previousPaint.BaselineInset - previousPaint.Height;
        double top = line.BaselineY + paint.BaselineInset;
        double gap = Math.Max(0d, previousBottom - top);
        double after = sameParagraph ? 0d : Math.Min(gap, Math.Min(previousAfter, spacing.AppliedBeforeSpacing));
        previousPaint = previousPaint with { Height = previousPaint.Height + after };
        paint = paint with { BaselineInset = paint.BaselineInset + gap - after, Height = paint.Height + gap - after };
        placed[^1] = previous with { ParagraphShadingFrame = previousPaint };
        return line with { ParagraphShadingFrame = paint };
    }

    internal static bool ParagraphShadingEdgesAlign(DocxTextLineLayout previous, DocxTextLineLayout line) =>
        previous.ParagraphShadingFrame is { } before && line.ParagraphShadingFrame is { } after &&
        Math.Abs(previous.X + before.OffsetX - line.X - after.OffsetX) <= .000001d &&
        Math.Abs(before.Width - after.Width) <= .000001d;

    private static DocxParagraphPaintFrame? CreateParagraphShadingFrame(
        DocxParagraph paragraph, bool continuesShading, double frameX, double frameWidth, double itemX,
        double baselineInset, double lineHeight, double scale, double afterSpacing, double beforeSpacing)
    {
        return paragraph.Shading is null ? null : CreateParagraphPaintFrame(paragraph, frameX, frameWidth, itemX,
            baselineInset + beforeSpacing, lineHeight + beforeSpacing + (continuesShading ? afterSpacing : 0d), scale);
    }

    private static DocxParagraphPaintFrame CreateParagraphTopBorderFrame(DocxParagraph paragraph,
        DocxParagraphBorder border, double frameX, double frameWidth, double lineX, double lineTopFromBaseline)
    {
        double height = DocxTableBorderGeometry.ResolveParagraphVisibleWidth(border.Edge);
        return CreateParagraphPaintFrame(paragraph, frameX, frameWidth, lineX,
            lineTopFromBaseline + border.SpacePoints + height, height, 1d);
    }

    private static DocxParagraphPaintFrame CreateParagraphHorizontalRuleFrame(DocxHorizontalRule rule,
        double frameX, double frameWidth, double lineX, double lineHeight, double scale)
    {
        double width = rule.Width == 0d ? frameWidth : Math.Min(rule.Width * scale, frameWidth);
        // A horizontal rule remains visible at its standard one-pixel minimum.
        double height = Math.Min(Math.Max(rule.Height, .75d) * scale, lineHeight);
        return new(frameX - lineX + (frameWidth - width) / 2d, height / 2d, width, height);
    }

    private static DocxParagraphPaintFrame CreateParagraphBottomBorderFrame(DocxParagraph paragraph,
        DocxParagraphBorder border, double frameX, double frameWidth, double lineX, double lineBottomFromBaseline) =>
        CreateParagraphPaintFrame(paragraph, frameX, frameWidth, lineX,
            lineBottomFromBaseline - border.SpacePoints, DocxTableBorderGeometry.ResolveParagraphVisibleWidth(border.Edge), 1d);

    private static DocxParagraphPaintFrame CreateParagraphLeftBorderFrame(DocxParagraph paragraph,
        DocxParagraphBorder border, double frameX, double frameWidth, double lineX,
        double baselineInset, double lineHeight)
    {
        var frame = CreateParagraphPaintFrame(paragraph, frameX, frameWidth, lineX, baselineInset, lineHeight, 1d);
        double band = DocxTableBorderGeometry.ResolveParagraphVisibleWidth(border.Edge);
        return frame with { OffsetX = frame.OffsetX - border.SpacePoints - band, Width = band };
    }

    private static DocxParagraphPaintFrame CreateParagraphBoxBorderFrame(DocxParagraph paragraph,
        DocxParagraphBorder border, double frameX, double frameWidth, double lineX,
        double baselineInset, double lineHeight)
    {
        double space = border.SpacePoints;
        var inner = CreateParagraphPaintFrame(paragraph, frameX, frameWidth, lineX,
            baselineInset + space, lineHeight + 2d * space, 1d);
        return inner with { OffsetX = inner.OffsetX - space, Width = inner.Width + 2d * space };
    }

    private static int ResolveFittingParagraphBorderGroup(IReadOnlyList<DocxBodyElement> elements, int start,
        DocxWrappedTextLine[] firstLines, double width, double availableHeight, DocxFontPlanTextMeasurer measurer,
        double defaultTab, DocxPageNumber pageNumber, bool compressSpaces, CancellationToken token)
    {
        if (start > 0 && elements[start - 1] is DocxParagraphElement { Paragraph.HasParagraphBorders: true } ||
            elements[start] is not DocxParagraphElement { Paragraph.UniformHorizontalBorders: { } border } first ||
            start + 1 >= elements.Count ||
            elements[start + 1] is not DocxParagraphElement { Paragraph.UniformHorizontalBorders: { } nextBorder } ||
            nextBorder != border)
            return -1;

        var owner = first.Paragraph;
        double left = ParagraphShadingLeftInset(owner, 1d);
        double right = GetParagraphRightInset(owner, 1d);
        double band = DocxTableBorderGeometry.ResolveParagraphNominalWidth(border.Edge);
        double required = band;
        int index = start;
        // Preflight the complete same-frame group through the ordinary wrapper
        // before consuming any border spacing, so rejected groups retain flow.
        for (; index < elements.Count && elements[index] is DocxParagraphElement { Paragraph.HasParagraphBorders: true } member; index++)
        {
            token.ThrowIfCancellationRequested();
            var paragraph = member.Paragraph;
            if (paragraph.UniformHorizontalBorders != border || member.Revisions.Count != 0 ||
                !IsExactLineSpacing(paragraph.EffectiveProperties) || !HasDistanceBasedParagraphSpacing(paragraph) ||
                paragraph is not { SpacingBeforePoints: 0d, SpacingAfterPoints: 0d, PageBreakBefore: false, HasStyleSeparator: false,
                    DrawingOwners.Count: 0, InlineReferences.Count: 0, Shading: null, PropertyRevision: null } ||
                paragraph.KeepRules.KeepLines == true || paragraph.KeepRules.KeepNext == true ||
                !DocxPlainBodyFrame.IsPlainParagraph(paragraph) ||
                paragraph.Runs.Any(run => run.Text.AsSpan().ContainsAny('\t', '\n', '\r')) ||
                left != ParagraphShadingLeftInset(paragraph, 1d) || right != GetParagraphRightInset(paragraph, 1d))
                return -1;

            double fontSize = GetParagraphFontSize(paragraph);
            var profile = ResolveLineHeightProfile(paragraph, fontSize, measurer);
            var lines = firstLines;
            if (index != start)
            {
                double firstWidth = Math.Max(1d, width - GetParagraphFirstLineIndentOffset(paragraph, 1d) - right);
                double continuingWidth = Math.Max(1d, width - GetParagraphTextStartOffset(paragraph, 1d) - right);
                lines = WrapBodyParagraph(paragraph, CreateTextSpans(paragraph.Runs, pageNumber, null), firstWidth,
                    continuingWidth, fontSize, measurer, paragraph.TabStops, defaultTab, pageNumber, token,
                    firstLineTabs: null, scale: 1d, sourceStartOffset: 0,
                    justifySpaces: compressSpaces, unobstructed: true);
            }
            if (lines is not [var line] || string.IsNullOrWhiteSpace(line.Text)) return -1;
            var (metricParagraph, measured, measuredSize) = ResolveWrappedBodyLineProfile(
                paragraph, profile, fontSize, line, measurer, UsesBodyTextLineMetrics(paragraph, profile, measurer));
            if (measured.Source != DocxLineHeightSource.ExactLineSpacing) return -1;
            double offset = (!ReferenceEquals(metricParagraph, paragraph)
                    ? DocxLineMetrics.ResolveUniformBodyTypographicBaselineInset(metricParagraph, measuredSize, measurer) : null)
                ?? ResolveOrderedBodyBaselineInset(metricParagraph, measuredSize, measured.LineHeight, measurer);
            foreach (var span in line.Spans)
            {
                if (string.IsNullOrWhiteSpace(span.Text)) continue;
                if (!measurer.TryMeasurePlainTextInkVerticalBounds(span, out double ascent, out double descent) ||
                    ascent >= offset + border.SpacePoints || descent >= measured.LineHeight - offset + border.SpacePoints)
                    return -1;
            }
            required += measured.LineHeight + 2d * border.SpacePoints + band;
            if (!FitsLineAdvance(required, availableHeight)) return -1;
        }
        return index - 1;
    }

    private static DocxParagraphPaintFrame CreateParagraphPaintFrame(DocxParagraph paragraph,
        double frameX, double frameWidth, double itemX, double baselineInset, double height, double scale)
    {
        // Independent Word controls: the same bleed at 8/12/18pt, in body and
        // static stories, and within cells with different margins. Containers
        // retain their existing clips; hanging first lines widen the paragraph.
        double bleed = 1.44d * scale;
        double left = ParagraphShadingLeftInset(paragraph, scale);
        double right = GetParagraphRightInset(paragraph, scale);
        return new(frameX + left - bleed - itemX, baselineInset,
            Math.Max(0d, frameWidth - left - right + 2d * bleed), Math.Max(0d, height));
    }
}
