namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private static (int Page, int Column, int FollowingBlock, double Top)? TryMeasureBodyWrapRectangle(
        DocxDocument document, DocxLayout layout, DocxFloatingDrawingLayout drawing, BodyWrapLineIndex lines, CancellationToken token)
    {
        if (drawing is not { AnchorPageIndex: int pageIndex, AnchorColumnIndex: int column,
            PlacedX: double left, PlacedTop: double top, ExtentWidthPoints: > 0d and double width,
            ExtentHeightPoints: > 0d and double height, AnchorTextLine: { } ownerLine } ||
            !double.IsFinite(left + top + width + height) ||
            drawing.Drawing is not { LayoutBlockIndex: int block, Revisions.Count: 0, WrapEffectExtentPoints: (0d, 0d, 0d, 0d),
                TextBoxBackingFill.Alpha: 1d } ||
            drawing.WrapExclusionTop != top || drawing.WrapExclusionHeight != height ||
            drawing.WrapExclusionX != left || drawing.WrapExclusionWidth != width ||
            (uint)(block + 1) >= (uint)document.BodyElements.Count ||
            document.BodyElements[block] is not DocxParagraphElement { Paragraph: { } owner } ||
            document.BodyElements[block + 1] is not DocxParagraphElement { Paragraph: { } following } ||
            !UsesOrdinaryRuleSpacing(owner) || !UsesOrdinaryRuleSpacing(following) ||
            (owner.SpacingAfterPoints > 0d && following.SpacingBeforePoints > 0d)) return null;

        var page = layout.Pages[pageIndex];
        if (page.ColumnFrames.Count != 1 || column != 0 || left < page.MarginLeft ||
            left + width > page.Width - page.MarginRight || top - height < page.MarginBottom ||
            ownerLine.SourceBlockIndex != block ||
            lines.Get(page, pageIndex, block, token) is not { Bottom: double ownerBottom } ||
            lines.Get(page, pageIndex, block + 1, token) is not { Top: double nextTop, Bottom: double nextBottom } ||
            top > ownerBottom + .000001d || top <= nextBottom) return null;

        // The next paragraph charges existing after-space normally. A rule in
        // its own before-space, or on its first line, restarts that before-space
        // below the rule. A rule wholly in the preceding after-space is inert.
        double bottom = top - height;
        double clearanceTop = bottom < nextTop + following.SpacingBeforePoints
            ? bottom : double.PositiveInfinity;
        return (pageIndex, column, block + 1, clearanceTop);
    }

    private static bool BodyWrapRectangleClearsFollowingParagraph(DocxLayout layout,
        DocxFloatingDrawingLayout drawing, BodyWrapLineIndex lines, CancellationToken token) =>
        drawing is { AnchorPageIndex: int page, PlacedTop: double top, ExtentHeightPoints: double height,
            Drawing.LayoutBlockIndex: int block } &&
        lines.Get(layout.Pages[page], page, block + 1, token) is { Top: double nextTop } &&
        nextTop <= top - height + .000001d;

    private static bool UsesOrdinaryRuleSpacing(DocxParagraph paragraph) =>
        paragraph is { Shading: null, PageBreakBefore: false, HasStyleSeparator: false,
            InlineReferences.Count: 0, CommentRanges.Count: 0, Spacing.ContextualSpacing: not true,
            KeepRules.KeepLines: not true, KeepRules.KeepNext: not true } &&
        paragraph.LineSpacingFactor >= 1d && DocxPlainBodyFrame.IsPlainParagraph(paragraph) &&
        DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph) &&
        DocxLayoutEngine.HasDistanceBasedParagraphSpacing(paragraph) &&
        paragraph.Runs.All(run => run.VerticalAlignment == DocxRunVerticalAlignment.Baseline);

    private sealed class BodyWrapLineIndex
    {
        private readonly Dictionary<int, Dictionary<int, (double Top, double Bottom)?>> pages = [];

        public (double Top, double Bottom)? Get(DocxLayoutPage page, int pageIndex, int block, CancellationToken token)
        {
            if (!pages.TryGetValue(pageIndex, out var blocks))
            {
                blocks = [];
                pages.Add(pageIndex, blocks);
                foreach (var item in page.Items)
                {
                    token.ThrowIfCancellationRequested();
                    if (item.GetSourceBlockIndex() is not int sourceBlock) continue;
                    if (blocks.ContainsKey(sourceBlock) || item is not DocxTextLineLayout
                        { IsFirstParagraphLine: true, Text.Length: > 0, LineHeight: > 0d and double height,
                            FirstLineInsetPoints: >= 0d and double inset } line || inset > height)
                    {
                        blocks[sourceBlock] = null;
                        continue;
                    }
                    double top = line.BaselineY + inset;
                    blocks.Add(sourceBlock, (top, top - height));
                }
            }
            return blocks.GetValueOrDefault(block);
        }
    }
}
