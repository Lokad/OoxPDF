namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private sealed record FixedBodyRectangleWrap(int SourceBlock, int OriginalPage, int OwnerPage,
        DocxSideWrapBand Band, IReadOnlyDictionary<int, DocxPageWrapBands> Bands);

    private static FixedBodyRectangleWrap? MeasureFixedBodyRectangleWrap(DocxDocument document,
        DocxLayout layout, CancellationToken token)
    {
        if (layout.FloatingDrawings is not [var drawing] || !drawing.Drawing.IsFixedBodyWrapRectangle ||
            drawing is not
            {
                AnchorPageIndex: int pageIndex, AnchorColumnIndex: 0,
                AnchorTextLine: { SourceBlockIndex: int ownerBlock },
                PlacedX: double paintX, PlacedTop: double paintTop,
                ExtentWidthPoints: > 0d and double paintWidth, ExtentHeightPoints: > 0d and double paintHeight,
                WrapExclusionX: double left, WrapExclusionWidth: > 0d and double width,
                WrapExclusionTop: double top, WrapExclusionHeight: > 0d and double height
            } ||
            drawing.PageStartIndex != pageIndex || drawing.PageEndIndex != pageIndex ||
            !drawing.Drawing.HasBodyParagraphOwner(document.BodyElements) ||
            document.BodyElements[ownerBlock] is not DocxParagraphElement { Paragraph: var owner } ||
            owner.Runs.Any(run => run.Text.Length != 0) || document.Settings.MirrorMargins == true ||
            document.FinalSectionBreak is not { Revisions.Count: 0 } ||
            document.RelatedStories.Any(story => story.IsNormalStoryType) ||
            !DocxPlainBodyFrame.HasNoSelectableStaticStories(document, token))
            return null;

        // The fresh sheet uses the same body frame. Keep complex sources on
        // their ordinary fallback while only paragraph flow proves this move.
        foreach (var element in document.BodyElements)
        {
            token.ThrowIfCancellationRequested();
            if (element is not DocxParagraphElement { Revisions.Count: 0 } paragraph ||
                !DocxPlainBodyFrame.IsPlainParagraph(paragraph.Paragraph) ||
                (!DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph.Paragraph) &&
                 !DocxPlainBodyFrame.HasFixedLineFlow(paragraph.Paragraph)) ||
                paragraph.Paragraph is { KeepRules.KeepNext: true } or { KeepRules.KeepLines: true } or
                    { PageBreakBefore: true } or { Shading: not null } ||
                paragraph.Paragraph.InlineReferences.Count != 0)
                return null;
        }

        var page = layout.Pages[pageIndex];
        double right = left + width;
        double bottom = Math.Max(top - height, page.MarginBottom);
        top = Math.Min(top, page.Height - page.MarginTop);
        if (page.ColumnFrames.Count != 1 || top <= bottom ||
            !double.IsFinite(paintX + paintTop + paintWidth + paintHeight + left + right + top + bottom) ||
            paintX < 0d || paintX + paintWidth > page.Width || paintTop > page.Height || paintTop - paintHeight < 0d ||
            left > page.MarginLeft || right < page.Width - page.MarginRight)
            return null;

        var band = new DocxSideWrapBand(top, bottom, left, right, DocxSideWrapSide.Both, ownerBlock + 1);
        bool earlierSlotIntersects = false;
        double? firstBlockedLineHeight = null;
        foreach (var item in page.Items)
        {
            token.ThrowIfCancellationRequested();
            if (item is not DocxTextLineLayout { SourceBlockIndex: int block } line) return null;
            if (block >= ownerBlock || !DocxInlineLineGeometry.HasTextOrMath(line)) continue;
            if (!TryResolveFixedRectangleLineBounds(line, out double lineBottom, out double lineTop)) return null;
            earlierSlotIntersects |= lineTop > bottom && lineBottom < top;
            if (line.BaselineY > bottom && line.BaselineY < top)
                firstBlockedLineHeight ??= line.LineHeight;
        }
        // Move the owner only when the band blocks a measured earlier text
        // line and leaves too little room for even that line below it.
        bool movesOwner = firstBlockedLineHeight is > 0d and double advance && bottom - page.MarginBottom < advance;
        if (earlierSlotIntersects && !movesOwner) return null;

        int ownerPage = movesOwner ? pageIndex + 1 : pageIndex;
        var bands = new Dictionary<int, DocxPageWrapBands>
        {
            [ownerPage] = new(page.ColumnFrames, [new DocxColumnWrapBands { Side = [band] }], null, null)
        };
        if (movesOwner)
            bands[pageIndex] = new(page.ColumnFrames, new DocxColumnWrapBands?[1], null, null)
                { PageBreakBeforeBlock = ownerBlock };
        return new(ownerBlock, pageIndex, ownerPage, band, bands);
    }

    private static DocxLayout? ConfirmFixedBodyRectangleWrap(DocxLayout original, DocxLayout proposed,
        FixedBodyRectangleWrap trial, CancellationToken token)
    {
        if (proposed.FloatingDrawings is not [var placed] ||
            placed.AnchorPageIndex != trial.OwnerPage || placed.PageStartIndex != trial.OwnerPage ||
            placed.PageEndIndex != trial.OwnerPage || placed.AnchorColumnIndex != 0 ||
            placed.AnchorTextLine?.SourceBlockIndex != trial.SourceBlock ||
            !ReferenceEquals(placed.Drawing, original.FloatingDrawings[0].Drawing) ||
            placed.PlacedX != original.FloatingDrawings[0].PlacedX ||
            placed.PlacedTop != original.FloatingDrawings[0].PlacedTop ||
            placed.ExtentWidthPoints != original.FloatingDrawings[0].ExtentWidthPoints ||
            placed.ExtentHeightPoints != original.FloatingDrawings[0].ExtentHeightPoints ||
            !proposed.Pages[trial.OwnerPage].ColumnFrames.SequenceEqual(original.Pages[trial.OriginalPage].ColumnFrames) ||
            proposed.Pages[trial.OwnerPage].Width != original.Pages[trial.OriginalPage].Width ||
            proposed.Pages[trial.OwnerPage].Height != original.Pages[trial.OriginalPage].Height)
            return null;

        var before = original.Pages[trial.OriginalPage].Items.OfType<DocxTextLineLayout>()
            .Where(line => line.SourceBlockIndex < trial.SourceBlock);
        var after = proposed.Pages[trial.OriginalPage].Items.OfType<DocxTextLineLayout>()
            .Where(line => line.SourceBlockIndex < trial.SourceBlock);
        if (!before.Select(LinePosition).SequenceEqual(after.Select(LinePosition))) return null;

        foreach (var item in proposed.Pages[trial.OwnerPage].Items)
        {
            token.ThrowIfCancellationRequested();
            if (item is not DocxTextLineLayout { SourceBlockIndex: int block } line) return null;
            if (block == trial.SourceBlock || !DocxInlineLineGeometry.HasTextOrMath(line)) continue;
            if (!TryResolveFixedRectangleLineBounds(line, out double bottom, out double top) ||
                top > trial.Band.Bottom && bottom < trial.Band.Top) return null;
        }
        return proposed with { FloatingDrawings = [placed with { AdmittedBodyWrapRectangle = true }] };

        (int?, double, double, string) LinePosition(DocxTextLineLayout line)
        {
            token.ThrowIfCancellationRequested();
            return (line.SourceBlockIndex, line.X, line.BaselineY, line.Text);
        }
    }

    private static bool TryResolveFixedRectangleLineBounds(DocxTextLineLayout line, out double bottom, out double top)
    {
        if (DocxInlineLineGeometry.TryGetOccupiedBounds(line, out bottom, out top)) return true;
        if (line.LineHeight is not (> 0d and double advance)) return false;
        // A legacy text-only slot has a baseline and an advance but no
        // occupied-line record. Bound both sides conservatively.
        bottom = line.BaselineY - advance;
        top = line.BaselineY + advance;
        return double.IsFinite(bottom + top);
    }
}
