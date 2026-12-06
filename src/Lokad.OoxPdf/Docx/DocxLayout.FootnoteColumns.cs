namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private sealed record DocxTwoColumnFootnotePlan(
        InFlightRelatedStory Owner, double[] Offsets, int HeadRightStart, int TailStart, int TailRightStart,
        DocxRelatedStoryLayout? Notice, double NoticeCharge);

    private static bool CanMeasureTwoColumnFootnote(DocxLayoutPage page, DocxDocument document, double printScale) =>
        page.ColumnFrames is [var left, var right] && left.Width == right.Width &&
        page.ContinuousColumnBands.Count == 0 && page.MarkupMarginReservePoints == 0d && printScale == 1d &&
        document.Settings.CompatibilityMode == 15 &&
        document.Settings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom &&
        page.PageSettings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom &&
        !HasStaticSectionContent(page.PageSettings) && page.PlacedRelatedStories.Count == 0 &&
        page.Items.Count > 0 && page.Items.All(item => item is DocxTextLineLayout line &&
            (line.Text.Length == 0 || ResolveItemColumnIndex(page, line) is not null));

    private static DocxTwoColumnFootnotePlan? TryPlanTwoColumnFootnote(
        DocxLayoutPage page, InFlightRelatedStory note, DocxRelatedStoryLayout? notice, double nextPageTop,
        IDocxTextMeasurer? separatorMeasurer, CancellationToken cancellationToken)
    {
        DocxRelatedStoryLayout story = note.StoryLayout;
        var head = note.SeparatorLayout!;
        var continuation = note.ContinuationLayout!;
        if (!story.HasResolvedCounterInputs || !HasParagraphNoteFlowStory(story, cancellationToken) ||
            story.InlineImages.Count != 0 || story.TextLines.Any(line => line.Math is not null || line.InlineMath.Count != 0) ||
            !HasEmptyNoteSeparator(head) || !HasEmptyNoteSeparator(continuation))
            return null;

        double bodyBottom = page.Items.Min(item =>
            item is DocxTextLineLayout line && DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out _)
                ? bottom : GetVerticalBounds(item).Y);
        double capacity = bodyBottom - ResolveParagraphBoundarySeparatorHeight(head, page, separatorMeasurer, [story]) -
            page.MarginBottom;
        if (!(capacity > 0d)) return null;

        double[] boxes = GetStoryTextLineBoxHeights(story);
        var offsets = new double[boxes.Length + 1];
        for (int i = 0; i < boxes.Length; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            offsets[i + 1] = offsets[i] + boxes[i];
        }
        if (!double.IsFinite(offsets[^1])) return null;

        bool AtBoundary(int index) => index == boxes.Length ||
            !ReferenceEquals(story.TextLines[index - 1].SourceParagraph, story.TextLines[index].SourceParagraph);

        int TakeWholeParagraphs(int start, DocxRelatedStoryLayout? takeNotice, out double noticeCharge)
        {
            var take = TakeRelatedStoryLinesWithNotice(story, boxes, start, capacity, trailingSpacing: null,
                hasPageContent: true, freshHead: start == 0, useParagraphFlow: false, forceProgress: false,
                takeNotice, headPushdown: 0d);
            noticeCharge = take.NoticeCharge;
            int end = start + take.Count;
            while (end > start && !AtBoundary(end))
            {
                cancellationToken.ThrowIfCancellationRequested();
                end--;
            }
            return end;
        }

        int headRight = TakeWholeParagraphs(0, null, out _);
        if (headRight == 0 || headRight == boxes.Length) return null;
        int tailStart = TakeWholeParagraphs(headRight, notice, out double noticeCharge);
        if (tailStart == headRight || tailStart == boxes.Length || notice is not null && noticeCharge <= 0d)
            return null;

        // A completed continuation balances at source paragraph boundaries.
        // Equal depths keep more source in the first column.
        int tailRight = 0;
        double tailDepth = double.PositiveInfinity;
        for (int index = tailStart + 1; index < boxes.Length; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!AtBoundary(index)) continue;
            double depth = Math.Max(offsets[index] - offsets[tailStart], offsets[^1] - offsets[index]);
            if (depth > tailDepth) continue;
            tailRight = index;
            tailDepth = depth;
        }

        double tailCapacity = nextPageTop - page.MarginBottom -
            ResolveParagraphBoundarySeparatorHeight(continuation, page, separatorMeasurer, [story]);
        if (tailRight == 0 || !FitsLineAdvance(tailDepth, tailCapacity)) return null;

        return new DocxTwoColumnFootnotePlan(note, offsets, headRight, tailStart, tailRight, notice, noticeCharge);
    }

    private static IReadOnlyList<DocxPlacedRelatedStoryLayout> PlaceTwoColumnFootnote(
        DocxLayoutPage page, int pageIndex, DocxTwoColumnFootnotePlan plan,
        IDocxTextMeasurer? separatorMeasurer, bool continuing)
    {
        int start = continuing ? plan.TailStart : 0;
        int mid = continuing ? plan.TailRightStart : plan.HeadRightStart;
        int end = continuing ? plan.Offsets.Length - 1 : plan.TailStart;
        double leftDepth = plan.Offsets[mid] - plan.Offsets[start];
        double rightDepth = plan.Offsets[end] - plan.Offsets[mid];
        double noticeDepth = continuing ? 0d : plan.NoticeCharge;
        double top = page.MarginBottom + Math.Max(leftDepth, rightDepth + noticeDepth);
        int sourceBlock = plan.Owner.SourceBlockIndex;
        DocxRelatedStoryLayout rule = (continuing ? plan.Owner.ContinuationLayout : plan.Owner.SeparatorLayout)!;
        var (markRun, size) = FindSeparatorMarkFont(rule.TextLines);
        double ruleTop = top + ResolvePlacedStoryHeight(rule, page) + ResolveSeparatorGapPoints(markRun, size, separatorMeasurer);
        var (separator, _) = PlaceSeparatorStoryWithMark(page, pageIndex, rule, sourceBlock, ruleTop, separatorMeasurer);
        var left = page.ColumnFrames[0];
        var right = page.ColumnFrames[1];

        var placed = new List<DocxPlacedRelatedStoryLayout>
        {
            separator with { Width = left.Width },
            PlaceSlice(start, mid, left, leftDepth),
            PlaceSlice(mid, end, right, rightDepth)
        };
        if (noticeDepth > 0d && plan.Notice is { } notice)
        {
            placed.Add(PlaceRelatedStoryAtTop(page, pageIndex, notice, sourceBlock, top - rightDepth, 0d,
                noticeDepth, separatorY: null, column: right));
        }
        return placed;

        DocxPlacedRelatedStoryLayout PlaceSlice(int first, int last, DocxLayoutColumnFrame column, double height) =>
            PlaceRelatedStoryAtTop(page, pageIndex, NarrowStoryTextLines(plan.Owner.StoryLayout, first, last - first),
                sourceBlock, top, plan.Offsets[first], height, separatorY: null, column);
    }
}
