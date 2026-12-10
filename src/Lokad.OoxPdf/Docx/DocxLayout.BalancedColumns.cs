namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private sealed record DocxBalancedColumnPlan(int EndBlockIndex, int? RightStartBlockIndex, int RightStartLineIndex,
        IReadOnlyDictionary<int, DocxWrappedTextLine[]> ParagraphLines, double BreakLineAdvance = 0d);

    private static bool IsPlainColumnParagraph(DocxBodyElement element, bool allowFootnotes = false, bool allowKeeps = false) =>
        element is DocxParagraphElement
        {
            Revisions.Count: 0,
            Paragraph: { PageBreakBefore: false, HasStyleSeparator: false, CommentRanges.Count: 0,
                Images.Count: 0, InlineTextBoxes.Count: 0,
                Equations.Count: 0, FieldReferences.Count: 0, ListLabel: null, HasDeletedParagraphMark: false } paragraph
        } && (allowKeeps || paragraph.KeepRules is { KeepLines: not true, KeepNext: not true }) &&
        (paragraph.InlineReferences.Count == 0 ||
            allowFootnotes && paragraph.InlineReferences.All(reference => reference.Kind == DocxRelatedStoryKind.Footnote)) &&
        paragraph.DeletedText.Length == 0 &&
        DocxInlineContent.HasOnlyNonRenderingRevisionMetadata(paragraph, paragraph.Revisions) &&
        !DocxInlineContent.HasContentRevisionRanges(paragraph) &&
        paragraph.Runs.All(run => run.Revision is null && run.Revisions.Count == 0);

    private static bool IsMeasuredColumnParagraph(DocxBodyElement element, bool allowFootnotes = false, bool allowKeeps = false) =>
        element is DocxParagraphElement paragraph && IsPlainColumnParagraph(paragraph, allowFootnotes, allowKeeps) &&
        !DocxMathParagraphPolicy.NeedsOrderedInlineLayout(paragraph.Paragraph, null);

    private static bool IsMeasuredColumnBreak(DocxManualBreakElement columnBreak) =>
        columnBreak.BreakParagraph is { } mark
            ? DocxPlainBodyFrame.IsPlainParagraph(mark) && mark is
                { PageBreakBefore: false, Runs: [{ Text.Length: 0, SourceRunIndex: -1 }], InlineReferences.Count: 0, Hyperlinks.Count: 0,
                    BookmarkAnchors.Count: 0, CommentRanges.Count: 0, Revisions.Count: 0, Shading: null,
                    KeepRules: { KeepNext: not true, KeepLines: not true }, HasStyleSeparator: false }
            : columnBreak.OutgoingEmptyLine is not null || columnBreak.HasTerminalColumnMark;

    private static (double Advance, double After) ResolveColumnBreakMark(
        DocxParagraph? previous, DocxParagraph mark, double pendingAfter, double scale, IDocxTextMeasurer? measurer)
    {
        var spacing = ResolveParagraphSpacingProfile(previous, mark, pendingAfter, scale);
        double extraBefore = Math.Max(0d, spacing.AppliedBeforeSpacing - spacing.PendingAfterSpacing);
        return (extraBefore + ResolveLineHeight(mark, GetParagraphFontSize(mark), measurer), spacing.ParagraphAfterSpacing);
    }

    private static DocxWrappedTextLine[] WrapBodyParagraph(
        DocxParagraph paragraph, IReadOnlyList<DocxTextSpan> spans, double firstWidth, double continuationWidth,
        double fontSize, IDocxTextMeasurer textMeasurer, IReadOnlyList<DocxTabStop> tabs, double defaultTab,
        DocxPageNumber pageNumber, CancellationToken token, IReadOnlyList<DocxTabStop>? firstLineTabs,
        double scale, int sourceStartOffset, bool justifySpaces, bool unobstructed)
    {
        return WrapTextLines(spans, firstWidth, continuationWidth, fontSize, textMeasurer, tabs, defaultTab,
            ShouldAllowCharacterLevelWordWrap(paragraph), pageNumber, token,
            inlineImageWidths: ResolveInlineImageWrapWidths(paragraph, spans, scale),
            sourceStartOffset: sourceStartOffset, sourceParagraph: paragraph, firstLineTabStops: firstLineTabs,
            allowJustifiedSpaceCompression: justifySpaces, unobstructedBodyFlow: unobstructed).ToArray();
    }

    private static DocxBalancedColumnPlan? MeasureBalancedColumnPlan(IReadOnlyList<DocxBodyElement> elements,
        int start, int end, double width, double availableDepth, IDocxTextMeasurer measurer, double defaultTabStop,
        DocxPageNumber page, bool justifySpaces, CancellationToken token, int? explicitBreakIndex,
        out bool exceedsCapacity, DocxWrappedTextLine[]? startingLines = null, int startingLineIndex = 0,
        double consumedBefore = 0d, bool terminalFootnoteBand = false, double? outgoingHiddenAnchorHeight = null,
        bool keepFirstColumn = false, bool closesWithTerminalMark = false)
    {
        exceedsCapacity = false;
        if (!(availableDepth > 0d)) return null;
        var paragraphs = new Dictionary<int, DocxWrappedTextLine[]>();
        var cuts = new List<(int Block, int Line, double LeftDepth, double RightSpacingAdjustment, double LeftAfter)>();
        double depth = consumedBefore;
        double lineDepth = 0d;
        double after = 0d;
        DocxParagraph? previous = null;
        double breakAdvance = 0d;
        double trailingBreakAdvance = 0d;
        for (int index = start; index < end; index++)
        {
            token.ThrowIfCancellationRequested();
            if (index == explicitBreakIndex && elements[index] is DocxManualBreakElement columnBreak)
            {
                if (terminalFootnoteBand)
                {
                    if (!FitsLineAdvance(depth + after, availableDepth)) return null;
                }
                else if (columnBreak.OutgoingEmptyLine is { } emptyLine)
                {
                    var breakSpacing = ResolveParagraphSpacingProfile(previous, emptyLine, after, 1d);
                    breakAdvance = breakSpacing.AppliedBeforeSpacing + ResolveLineHeight(emptyLine, GetParagraphFontSize(emptyLine), measurer);
                    if (!double.IsFinite(breakAdvance) || breakAdvance <= 0d || depth + breakAdvance > availableDepth) return null;
                }
                else
                {
                    if (!FitsLineAdvance(depth + after, availableDepth)) return null;
                    if (columnBreak.BreakParagraph is { } mark)
                    {
                        (depth, after) = ResolveColumnBreakMark(previous, mark, after, 1d, measurer);
                        if (!double.IsFinite(depth) || depth <= 0d || !FitsLineAdvance(depth, availableDepth)) return null;
                        lineDepth += depth;
                        previous = mark;
                        continue;
                    }
                    if (!columnBreak.HasTerminalColumnMark) return null;
                }
                depth = 0d;
                after = 0d;
                previous = null;
                continue;
            }
            if (elements[index] is not DocxParagraphElement element || !IsMeasuredColumnParagraph(element, terminalFootnoteBand)) return null;
            var paragraph = element.Paragraph;
            var spacing = ResolveParagraphSpacingProfile(previous, paragraph, after, 1d);
            if (outgoingHiddenAnchorHeight is double anchorHeight && index == explicitBreakIndex - 1 &&
                (!HasDistanceBasedParagraphSpacing(paragraph) || spacing.AppliedBeforeSpacing != 0d ||
                 spacing.ParagraphAfterSpacing != 0d || !FitsLineAdvance(anchorHeight, availableDepth - depth)))
                return null;
            var rightSpacing = ResolveParagraphSpacingProfile(null, paragraph, 0d, 1d);
            double size = GetParagraphFontSize(paragraph);
            double left = GetParagraphFirstLineTextStartOffset(paragraph, size, measurer, 1d, defaultTabStop);
            double continuation = GetParagraphTextStartOffset(paragraph, 1d);
            double right = GetParagraphRightInset(paragraph, 1d);
            var tabs = ResolveBodyTabStops(paragraph, 1d);
            bool resumesMeasuredParagraph = index == start && startingLines is not null;
            var lines = resumesMeasuredParagraph ? startingLines! : WrapBodyParagraph(paragraph, CreateTextSpans(paragraph.Runs, page, null),
                Math.Max(1d, width - left - right), Math.Max(1d, width - continuation - right),
                size, measurer, tabs, defaultTabStop, page, token, ResolveFirstLineHangingTabStops(paragraph, tabs, 1d),
                1d, 0, justifySpaces, unobstructed: true);
            if (lines.Length == 0 || keepFirstColumn && index == start && (lines.Length != 1 || spacing.AppliedBeforeSpacing != 0d))
                return null;
            paragraphs.Add(index, lines);
            if (explicitBreakIndex is null && index != start) cuts.Add((index, 0, depth, rightSpacing.AppliedBeforeSpacing - spacing.AppliedBeforeSpacing, after));
            int firstLine = resumesMeasuredParagraph ? startingLineIndex : 0;
            if (!resumesMeasuredParagraph) depth += spacing.AppliedBeforeSpacing;
            var profile = ResolveLineHeightProfile(paragraph, size, measurer);
            bool useLineMetrics = UsesBodyTextLineMetrics(paragraph, profile, measurer);
            bool endsWithEmptyBreakLine = closesWithTerminalMark && index == end - 1 &&
                lines.Length > 1 && lines[^1].Text.Length == 0 &&
                paragraph.Runs.LastOrDefault(run => !run.EffectiveProperties.Hidden && run.Text.Length != 0)?.Text.EndsWith('\n') == true;
            for (int line = firstLine; line < lines.Length; line++)
            {
                token.ThrowIfCancellationRequested();
                int retainedLines = line - firstLine;
                int remainingLines = lines.Length - firstLine;
                bool trailingBreakLine = endsWithEmptyBreakLine && line == lines.Length - 1;
                if (explicitBreakIndex is null && retainedLines != 0 && !trailingBreakLine &&
                    !DocxParagraphFragmentPolicy.HasOneLineHead(paragraph, remainingLines, retainedLines) &&
                    !DocxParagraphFragmentPolicy.HasOneLineTail(paragraph, remainingLines, retainedLines))
                    cuts.Add((index, line, depth, 0d, 0d));
                if ((terminalFootnoteBand || keepFirstColumn) && !FitsLineAdvance(MeasureDrawableTextSpansForLayout(lines[line].Spans, size,
                        measurer, lines[line].TabStopsOverride ?? tabs, defaultTabStop, page),
                    Math.Max(1d, width - (line == 0 ? left : continuation) - right))) return null;
                double advance = ResolveBodyGridAdvance(ResolveWrappedBodyLineProfile(paragraph, profile, size, lines[line],
                    measurer, useLineMetrics).Profile.LineHeight, paragraph.CharacterGridLinePitch);
                if (!double.IsFinite(advance) || advance <= 0d) return null;
                if (trailingBreakLine) trailingBreakAdvance = advance;
                depth += advance;
                lineDepth += advance;
                // Regardless of a column owner's leading/trailing spacing,
                // the line boxes alone must fit the two available frames.
                if (!FitsLineAdvance(lineDepth, 2d * availableDepth) || keepFirstColumn && !FitsLineAdvance(depth, availableDepth))
                {
                    exceedsCapacity = true;
                    return null;
                }
            }
            previous = paragraph;
            after = spacing.ParagraphAfterSpacing;
        }

        if (explicitBreakIndex is { } authoredBreak)
            return depth + after <= availableDepth ? new(end, authoredBreak, 0, paragraphs, breakAdvance) : null;

        if (keepFirstColumn)
            return FitsLineAdvance(depth + after, availableDepth) ? new(end, null, 0, paragraphs) : null;

        (int Block, int Line)? chosen = null;
        double lowestDepth = availableDepth;
        foreach (var cut in cuts)
        {
            token.ThrowIfCancellationRequested();
            double leftDepth = cut.LeftDepth + cut.LeftAfter;
            double rightDepth = depth - cut.LeftDepth + cut.RightSpacingAdjustment + after;
            double occupied = Math.Max(leftDepth, rightDepth);
            if (!double.IsFinite(occupied) || occupied > availableDepth) continue;
            // A terminal wrap line takes up space in its column. The split
            // balances the content before that line.
            double balancedDepth = Math.Max(leftDepth, rightDepth - trailingBreakAdvance);
            if (balancedDepth > lowestDepth) continue;
            // Fill the earlier column when two legal cuts need equal capacity.
            lowestDepth = balancedDepth;
            chosen = (cut.Block, cut.Line);
        }
        if (chosen is { } split) return new(end, split.Block, split.Line, paragraphs);
        // A fitting suffix can close the band with its right column empty.
        if (startingLines is not null && FitsLineAdvance(depth + after, availableDepth))
            return new(end, null, 0, paragraphs);
        return null;
    }
}
