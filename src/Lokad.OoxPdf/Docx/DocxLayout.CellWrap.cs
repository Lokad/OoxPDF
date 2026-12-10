using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal readonly record struct DocxCellWrapPicture(int SourceLineIndex, DocxVerticalWrapBand Band,
    double CharacterInset, double LineTopInset);

internal sealed record DocxCellSquareWrapRectangle(DocxFloatingDrawing Drawing, double Width, double Height,
    double ContentHeight, int PageIndex, DocxTextLineLayout SourceLine, bool CrossesPhysicalPage = false)
{
    public bool IsRightAligned => Drawing.EffectiveHorizontalAlignValue == "right";
}

internal sealed record DocxMergedCellBoxWrap(DocxFloatingDrawing Drawing, int PageIndex, int? ColumnIndex,
    double Left, double Top, double Width, double Height)
{
    public double Depth => Height - Top;
}

internal sealed record DocxCellWrapClearance(DocxTableCell Cell,
    IReadOnlyList<DocxTextLineLayout> Lines, int ImageCount, double[] LineOffsets, bool FromFragmentedRow,
    IReadOnlyDictionary<DocxFloatingDrawing, DocxCellWrapPicture> Pictures)
{
    public double Amount => LineOffsets.Length == 0 ? 0d : LineOffsets[^1];
    public DocxCellSquareWrapRectangle? SquareRectangle { get; init; }
    public DocxMergedCellBoxWrap? MergedBox { get; init; }

    public static bool MatchesSourceLine(DocxTextLineLayout source, DocxTextLineLayout line) =>
        ReferenceEquals(line.SourceParagraph, source.SourceParagraph) && line.Text == source.Text &&
        line.SourceParagraphIndex == source.SourceParagraphIndex && line.SourceLineIndex == source.SourceLineIndex;
}

internal sealed partial class DocxLayoutEngine
{
    private readonly record struct CellWrapCandidate(int DrawingIndex, DocxFloatingDrawing Drawing,
        DocxDrawingTextFrame Frame, DocxVerticalWrapBand Band, DocxMeasuredCellAnchor Anchor);

    private static DocxCellWrapClearance? ResolveMergedCellBoxWrap(DocxFloatingDrawingLayout placed,
        DocxMeasuredCellAnchor owner, DocxLayoutPage page, double scale, CancellationToken token)
    {
        if (scale != 1d || owner.Row is not { Story: null, FragmentCount: 1, IsHeader: false, RevisionCount: 0,
                Table: { SourceBlockIndex: >= 0, SeparatedBorder: null } table } ||
            !table.AdmittedMergeSpanHeights.TryGetValue(owner.Cell.Cell, out double spanHeight) ||
            Math.Abs(spanHeight - owner.Cell.Height) > .001d ||
            owner.Cell is not { VisualOwnership: DocxTableCellVisualOwnership.OwnCell, DrawingAnchors.Count: 1,
                Cell: { IsVerticalMergeRestart: true, VerticalAlignment: DocxTableCellVerticalAlignment.Top, NoWrap: false } } ||
            placed.Drawing is not { Revisions.Count: 0, SimplePositionPoints: null,
                EffectiveVerticalRelativeFromValue: "paragraph", VerticalOffsetFraction: null } ||
            placed is not { VerticalPlacementSource: DocxAnchorPlacementSource.Offset,
                PlacedX: >= 0d and double left, PlacedTop: double top, ExtentWidthPoints: > 0d and double width,
                WrapExclusionTop: double exclusionTop, WrapExclusionHeight: > 0d and double exclusionHeight })
            return null;

        double cellTop = owner.Cell.Y + owner.Cell.Height;
        double depth = cellTop - (exclusionTop - exclusionHeight);
        if (!double.IsFinite(depth) || depth <= 0d || depth >= table.PageContentHeight ||
            top > cellTop + .001d || top > page.Height || owner.Cell.Y < page.MarginBottom - .001d || left + width > page.Width ||
            left + width <= owner.Cell.X || left + width > owner.Cell.X + owner.Cell.Width + .001d)
            return null;

        if (!HasCompletePlacedMergeSpan(owner, page, token)) return null;

        var applied = owner.Cell.WrapClearance;
        var frame = new DocxMergedCellBoxWrap(placed.Drawing, owner.Bounds.FirstPageIndex,
            owner.Bounds.FirstColumnIndex, left - owner.Cell.X, exclusionTop - cellTop, width, exclusionHeight);
        if (applied is null)
            return new(owner.Cell.Cell, [], 0, [], false, new Dictionary<DocxFloatingDrawing, DocxCellWrapPicture>())
                { MergedBox = frame };

        return applied.MergedBox is { } original && ReferenceEquals(original.Drawing, placed.Drawing) &&
            frame.PageIndex == original.PageIndex && frame.ColumnIndex == original.ColumnIndex &&
            Math.Abs(frame.Left - original.Left) <= .001d && Math.Abs(frame.Top - original.Top) <= .001d &&
            Math.Abs(frame.Width - original.Width) <= .001d && Math.Abs(frame.Height - original.Height) <= .001d &&
            depth <= owner.Cell.Height + .001d ? applied : null;
    }

    private static bool HasCompletePlacedMergeSpan(DocxMeasuredCellAnchor owner, DocxLayoutPage page, CancellationToken token)
    {
        // The restart's nominal height is computed before later rows clear
        // body wrap bands. Verify the actual continuation and its bottom edge.
        int nextRow = owner.Row.RowIndex + 1;
        double previousBottom = owner.Row.Y;
        foreach (var item in page.Items)
        {
            token.ThrowIfCancellationRequested();
            if (item is not DocxTableRowLayout row || !ReferenceEquals(row.Table, owner.Row.Table) || row.RowIndex < nextRow)
                continue;
            if (row.RowIndex != nextRow || row.FragmentCount != 1 ||
                Math.Abs(row.Y + row.Height - previousBottom) > .001d ||
                ResolveItemColumnIndex(page, row) != owner.Bounds.FirstColumnIndex)
                return false;

            if (Math.Abs(row.Y - owner.Cell.Y) <= .001d)
                return row.Cells.Any(cell => cell.VerticalMergeOwner is { EndsAtRowBottom: true } merge &&
                    ReferenceEquals(merge.Cell, owner.Cell.Cell));

            previousBottom = row.Y;
            nextRow++;
        }
        return false;
    }

    private static DocxCellWrapClearance? MeasureCellSquareWrap(DocxFloatingDrawingLayout placed,
        DocxMeasuredCellAnchor owner, DocxLayoutPage page, double scale, IDocxTextMeasurer? textMeasurer,
        CancellationToken token)
    {
        if (scale != 1d || page.ColumnFrames.Count != 1 || page.PlacedRelatedStories.Count != 0 ||
            HasStaticSectionContent(page.PageSettings) || owner.Row.Table.SourceBlockIndex < 0 ||
            owner.Row is not { FragmentCount: 1, IsHeader: false, RevisionCount: 0 } ||
            !HasAutomaticTableRowHeight(owner.Row.DeclaredHeightPoints, owner.Row.HeightRuleValue) ||
            owner.Cell is not { VisualOwnership: DocxTableCellVisualOwnership.OwnCell, Cell: {
                ParticipatesInVerticalMerge: false,
                NoWrap: false, FitText: false, HasHorizontalTextDirection: true, Revisions.Count: 0 } cell } ||
            placed is not { ExtentWidthPoints: > 0d and double width, ExtentHeightPoints: > 0d and double height,
                DistanceTopPoints: null or 0d, DistanceBottomPoints: null or 0d,
                DistanceLeftPoints: null or 0d, DistanceRightPoints: null or 0d } ||
            placed.Drawing is not { Revisions.Count: 0, TextBoxBackingFill.Alpha: 1d,
                WrapEffectExtentPoints: (0d, 0d, 0d, 0d) })
            return null;

        double start = owner.Cell.X + owner.Cell.ContentPaddingLeft;
        double end = owner.Cell.X + owner.Cell.Width - owner.Cell.ContentPaddingRight;
        double contentHeight = height + owner.Cell.ContentPaddingTop + owner.Cell.ContentPaddingBottom;
        double rowTop = owner.Row.Y + owner.Row.Height;
        if (!(start + width < end)) return null;

        int anchorPage = owner.Bounds.FirstPageIndex;
        double availableHeight = Math.Min(owner.Row.Table.PageContentHeight, rowTop - page.MarginBottom);
        if (placed.Drawing.EffectiveHorizontalAlignValue == "right")
        {
            const double rounding = .000001d;
            double outerHeight = contentHeight + ResolveTableCellTopBorderContentInset(cell, scale) +
                ResolveSquareCellBottomBorderWidth(cell);
            // Only admit the measured row floor when it keeps the rectangle
            // beside existing text inside both coincident right edges.
            if (!FitsLineAdvance(outerHeight, availableHeight) || outerHeight <= owner.Row.Height + rounding ||
                placed.PlacedX is not double left || Math.Abs(left + width - end) > rounding ||
                owner.Row is not { Cells.Count: 1, FootnoteReservations.Count: 0, Table.CellSpacingPoints: null or 0d } ||
                owner.Cell is not { ContentPaddingTop: 0d, ContentPaddingBottom: 0d, DrawingAnchors.Count: 1 } ||
                cell.VerticalAlignment != DocxTableCellVerticalAlignment.Top ||
                owner.Cell.TextLines.Count == 0 || !CellTextClearsRightSquare(owner.Cell, left, textMeasurer, token))
                return null;

            return new(cell, [], 0, [], false, new Dictionary<DocxFloatingDrawing, DocxCellWrapPicture>())
            {
                SquareRectangle = new(placed.Drawing, width, height, contentHeight, anchorPage, owner.Cell.TextLines[0])
            };
        }

        if (cell.VerticalAlignment != DocxTableCellVerticalAlignment.Bottom ||
            placed is not { HorizontalOffsetPoints: 0d, VerticalOffsetPoints: 0d } ||
            owner.Cell.TextLines is not [var line] || !IsPlainSquareCellLine(line))
            return null;

        bool crossesPaper = false;
        if (!FitsLineAdvance(contentHeight, availableHeight))
        {
            // A standalone row that carries a rectangle taller than the
            // fresh physical frame owns one sheet. Preserve the unreflowed
            // cell prose under foreground paint. A body-only overflow has
            // a different placement contract and retains the old fallback.
            double freshTop = page.Height - page.MarginTop;
            double offsetFromRowTop = rowTop - owner.Bounds.VerticalTop;
            if (owner.Row.Table.RowCount != 1 || offsetFromRowTop < 0d ||
                FitsLineAdvance(height, freshTop - offsetFromRowTop) ||
                owner.Row.Cells.Any(other => other is not { VisualOwnership: DocxTableCellVisualOwnership.OwnCell,
                    TextLines.Count: 1, InlineImages.Count: 0, InlineTextBoxes.Count: 0, NestedRows.Count: 0,
                    Cell: { ParticipatesInVerticalMerge: false } } || other.DrawingAnchors.Count > (ReferenceEquals(other, owner.Cell) ? 1 : 0)))
                return null;
            crossesPaper = true;
            if (rowTop < freshTop - .000001d) anchorPage++;
        }

        return new(cell, [], 0, [], false, new Dictionary<DocxFloatingDrawing, DocxCellWrapPicture>())
        {
            SquareRectangle = new(placed.Drawing, width, height, contentHeight, anchorPage, line, crossesPaper)
        };
    }

    private static bool ConfirmCellSquareWrap(DocxFloatingDrawingLayout drawing, DocxMeasuredCellAnchor owner,
        DocxCellSquareWrapRectangle square, DocxLayoutPage page, IDocxTextMeasurer? textMeasurer, CancellationToken token,
        out PdfRectangle clip)
    {
        clip = default;
        if (owner.Row.FragmentCount != 1 || owner.Bounds.FirstPageIndex != square.PageIndex ||
            drawing is not { PlacedX: double left, PlacedTop: double top } ||
            drawing.WrapExclusionX != left || drawing.WrapExclusionTop != top ||
            drawing.WrapExclusionWidth != square.Width || drawing.WrapExclusionHeight != square.Height ||
            owner.Cell.TextLines.Count == 0) return false;

        var viewport = owner.Clip;
        double right = left + square.Width;
        double bottom = top - square.Height;
        const double rounding = .000001d;
        if (left < viewport.X - rounding || right > viewport.X + viewport.Width + rounding ||
            top > viewport.Y + viewport.Height + rounding || bottom < viewport.Y - rounding ||
            left < 0d || right > page.Width || top > page.Height)
            return false;
        if (square.IsRightAligned)
        {
            double cellTop = owner.Cell.Y + owner.Cell.Height - ResolveTableCellTopBorderContentInset(owner.Cell.Cell, 1d);
            double cellBottom = owner.Cell.Y + ResolveSquareCellBottomBorderWidth(owner.Cell.Cell);
            if (Math.Abs(right - (owner.Cell.X + owner.Cell.Width - owner.Cell.ContentPaddingRight)) > rounding ||
                Math.Abs(bottom - cellBottom) > rounding || Math.Abs(top - cellTop) > rounding ||
                bottom < page.MarginBottom - rounding || !CellTextClearsRightSquare(owner.Cell, left, textMeasurer, token))
                return false;

            clip = new(viewport.X, viewport.Y, viewport.Width, viewport.Height);
            return true;
        }
        if (left != owner.Cell.X + owner.Cell.ContentPaddingLeft) return false;
        if (square.CrossesPhysicalPage)
        {
            if (bottom >= 0d || Math.Abs(owner.Row.Y + owner.Row.Height - (page.Height - page.MarginTop)) > rounding ||
                owner.Cell.TextLines is not [var unchanged] || !DocxCellWrapClearance.MatchesSourceLine(square.SourceLine, unchanged) ||
                unchanged.X != square.SourceLine.X)
                return false;
            // The rectangle may cross the sheet, but moving its row must
            // keep every measured cell line within the physical page.
            foreach (var cell in owner.Row.Cells)
            {
                foreach (var line in cell.TextLines)
                {
                    token.ThrowIfCancellationRequested();
                    if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lineBottom, out double lineTop) ||
                        lineBottom < -rounding || lineTop > page.Height + rounding)
                        return false;
                }
            }

            var physical = DocxTableCellClipGeometry.Intersect(viewport, new(true, 0d, 0d, page.Width, page.Height));
            clip = new(physical.X, physical.Y, physical.Width, physical.Height);
            return clip.Width > 0d && clip.Height > 0d;
        }
        if (bottom < page.MarginBottom - rounding) return false;
        foreach (var line in owner.Cell.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (!ReferenceEquals(line.SourceParagraph, square.SourceLine.SourceParagraph) ||
                line.X < right - rounding || line.X + line.Width > viewport.X + viewport.Width + rounding ||
                !DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lineBottom, out _) ||
                lineBottom < bottom - rounding)
                return false;
        }
        // Width changes can move source words to another line, but the
        // admitted cell must still contain the complete original paragraph.
        if (!square.SourceLine.Text.Where(ch => !char.IsWhiteSpace(ch)).SequenceEqual(owner.Cell.TextLines
            .SelectMany(line => line.Text.Where(ch => !char.IsWhiteSpace(ch)))))
            return false;
        clip = new(viewport.X, viewport.Y, viewport.Width, viewport.Height);
        return true;
    }

    private static double ResolveSquareCellBottomBorderWidth(DocxTableCell cell) =>
        DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.Borders, "bottom"));

    private static bool IsPlainSquareCellLine(DocxTextLineLayout line) =>
        line.SourceParagraph is { SpacingBeforePoints: 0d, SpacingAfterPoints: 0d,
            Shading: null, InlineReferences.Count: 0 } paragraph &&
        DocxPlainBodyFrame.HasFixedLineFlow(paragraph) && DocxPlainBodyFrame.IsPlainParagraph(paragraph);

    private static bool CellTextClearsRightSquare(DocxTableCellLayout cell, double left,
        IDocxTextMeasurer? textMeasurer, CancellationToken token)
    {
        if (textMeasurer is not DocxFontPlanTextMeasurer fontPlan ||
            MeasureCellForeground(cell, token) is not { } foreground || foreground.X + foreground.Width >= left)
            return false;

        foreach (var line in cell.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (!IsPlainSquareCellLine(line)) return false;
            foreach (var segment in line.Segments)
            {
                if (string.IsNullOrWhiteSpace(segment.Text)) continue;
                if (segment is not { Role: DocxTextSegmentRole.Text, FallbackFace: null } ||
                    !fontPlan.TryMeasurePlainTextInkRightReach(new(segment.Text, segment.StyleRun,
                        segment.SourceTextRunIndex, segment.SourceTextOffsetInRun), out double reach) ||
                    segment.X + segment.Width + reach > left)
                    return false;
            }
        }
        return true;
    }

    private static bool CanReflowCell(DocxMeasuredCellAnchor owner) =>
        owner.Row.Table.SourceBlockIndex >= 0 && !owner.Row.IsHeader &&
        owner.Row.HeightRuleValue != "exact" && !owner.Cell.Cell.ParticipatesInVerticalMerge &&
        owner.Cell.Cell.VerticalAlignment == DocxTableCellVerticalAlignment.Top;

    private static DocxCellWrapClearance? MeasureCellWrapClearance(DocxTableCell cell,
        IReadOnlyList<CellWrapCandidate> candidates, IReadOnlyList<DocxLayoutPage> pages,
        IDocxTextMeasurer? textMeasurer, double defaultTabStopPoints, double scale, CancellationToken token)
    {
        var first = candidates[0].Anchor;
        bool fromFragmentedRow = first.Row.FragmentCount > 1;
        IReadOnlyList<DocxTextLineLayout> lines = first.Cell.TextLines;
        int imageCount = first.Cell.InlineImages.Count;
        if (fromFragmentedRow)
        {
            // Fragment clips show only their admitted lines. Measure the complete
            // source once, then express every affected band relative to its own
            // source line in that measurement, including continuation anchors.
            int page = first.Bounds.FirstPageIndex;
            double height = first.Row.FullRowHeight;
            var measured = LayoutTableCellContent(cell, first.Cell.X, -height, first.Cell.Width, height,
                first.Cell.ContentPaddingTop, textMeasurer, defaultTabStopPoints, pages[page].GetPageNumber(page + 1),
                first.Row.Table.PageCount, scale, mathEquations: first.Row.Table.MathEquations, cancellationToken: token);
            if (measured.NestedRows.Count != 0 || measured.PlacedBoxes.Count != 0) return null;
            lines = measured.Lines;
            imageCount = measured.PlacedImages.Count;
            var owners = new Dictionary<DocxDrawingTextSource, DocxTextLineLayout>();
            foreach (var line in lines)
            {
                token.ThrowIfCancellationRequested();
                foreach (var position in line.DrawingTextPositions)
                {
                    token.ThrowIfCancellationRequested();
                    owners.TryAdd(position.Source, line);
                }
            }

            var projected = new List<CellWrapCandidate>(candidates.Count);
            foreach (var candidate in candidates)
            {
                token.ThrowIfCancellationRequested();
                if (candidate.Anchor.Cell.Width != first.Cell.Width ||
                    candidate.Drawing.TextSource is not { } source ||
                    !owners.TryGetValue(source, out var line) ||
                    !DocxCellWrapClearance.MatchesSourceLine(line, candidate.Frame.Line) ||
                    line.LineHeight != candidate.Frame.Line.LineHeight ||
                    Math.Abs(line.Width - candidate.Frame.Line.Width) > .000001d)
                    return null;
                double shift = line.BaselineY - candidate.Frame.Line.BaselineY;
                projected.Add(candidate with
                {
                    Frame = candidate.Frame with { Line = line, Top = candidate.Frame.Top + shift, Bottom = candidate.Frame.Bottom + shift },
                    Band = new(candidate.Band.Top + shift, candidate.Band.Bottom + shift)
                });
            }
            candidates = projected;
        }

        var slots = new Dictionary<DocxTextLineLayout, int>(ReferenceEqualityComparer.Instance);
        foreach (var candidate in candidates)
        {
            token.ThrowIfCancellationRequested();
            slots.TryAdd(candidate.Frame.Line, -1);
        }
        var lineBands = new DocxVerticalWrapBand?[lines.Count];
        for (int index = 0; index < lines.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var line = lines[index];
            if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) continue;
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top)) return null;
            if (slots.TryGetValue(line, out var slot))
            {
                if (slot >= 0) return null;
                slots[line] = index;
            }
            lineBands[index] = new(top, bottom);
        }

        List<DocxVerticalWrapBand> bands = [];
        var pictures = new Dictionary<DocxFloatingDrawing, DocxCellWrapPicture>(ReferenceEqualityComparer.Instance);
        foreach (var candidate in candidates)
        {
            token.ThrowIfCancellationRequested();
            int index = slots[candidate.Frame.Line];
            if (index < 0) continue;
            if (!pictures.TryAdd(candidate.Drawing, new(index, candidate.Band,
                candidate.Frame.CharacterX - candidate.Anchor.Cell.X,
                candidate.Frame.Top - candidate.Frame.Line.BaselineY))) return null;
            bands.Add(candidate.Band);
        }
        if (bands.Count == 0) return null;
        DocxVerticalWrapBand.SortAndMerge(bands, token);
        double[] offsets = new double[lineBands.Length];
        double clearance = 0d;
        for (int index = 0; index < lineBands.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            if (lineBands[index] is { } line)
            {
                double top = line.Top - clearance;
                clearance += top - DocxVerticalWrapBand.ResolveCursor(bands, top, line.Top - line.Bottom, token);
            }
            offsets[index] = clearance;
        }
        return clearance > 0d ? new(cell, lines, imageCount, offsets, fromFragmentedRow, pictures) : null;
    }

    private static bool TryApplyCellWrap(DocxCellWrapClearance clearance,
        ref IReadOnlyList<DocxTextLineLayout> lines, ref IReadOnlyList<DocxInlineImageLayout> images,
        ref IReadOnlyList<DocxPlacedDrawingAnchor> anchors, double cellTop,
        ref DocxPlacedCellBookmarks? hiddenMarkBookmarks, CancellationToken token)
    {
        if (lines.Count != clearance.Lines.Count || images.Count != clearance.ImageCount) return false;
        List<(double Top, double Offset)> gaps = [];
        var imageOffsets = images.Count == 0 ? null : new Dictionary<(int Paragraph, int Line), double>();
        double last = 0d;
        for (int index = 0; index < lines.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var line = lines[index];
            if (!DocxCellWrapClearance.MatchesSourceLine(clearance.Lines[index], line)) return false;
            double offset = clearance.LineOffsets[index];
            if (offset > last)
            {
                if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out _, out double top) ||
                    gaps.Count != 0 && top > gaps[^1].Top) return false;
                gaps.Add((top, offset));
                last = offset;
            }
            if (imageOffsets is not null && line.SourceParagraphIndex is int paragraph && line.SourceLineIndex is int sourceLine &&
                !imageOffsets.TryAdd((paragraph, sourceLine), offset) && imageOffsets[(paragraph, sourceLine)] != offset) return false;
        }

        DocxInlineImageLayout[]? shiftedImages = null;
        for (int index = 0; index < images.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var image = images[index];
            if (!(image.SourceParagraphIndex is int paragraph && image.SourceLineIndex is int sourceLine &&
                imageOffsets!.TryGetValue((paragraph, sourceLine), out double offset)))
            {
                if (image.LineFrame is not null) return false;
                offset = ClearanceAt(image.Y + image.Height, includeBoundary: true);
            }
            if (offset == 0d) continue;
            shiftedImages ??= images.ToArray();
            shiftedImages[index] = image.Translate(0d, -offset);
        }

        var shiftedLines = lines.ToArray();
        for (int index = 0; index < shiftedLines.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            shiftedLines[index] = shiftedLines[index].Translate(0d, -clearance.LineOffsets[index]);
        }
        if (shiftedImages is not null) images = shiftedImages;
        lines = shiftedLines;
        var shiftedAnchors = new DocxPlacedDrawingAnchor[anchors.Count];
        for (int index = 0; index < anchors.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var anchor = anchors[index];
            shiftedAnchors[index] = anchor with
            {
                Top = anchor.Top - ClearanceAt(anchor.Top, includeBoundary: true),
                Bottom = anchor.Bottom - ClearanceAt(anchor.Bottom, includeBoundary: false)
            };
        }
        anchors = shiftedAnchors;
        if (hiddenMarkBookmarks is { } bookmarks)
            hiddenMarkBookmarks = bookmarks with
            {
                TopInset = bookmarks.TopInset + ClearanceAt(cellTop - bookmarks.TopInset, includeBoundary: true)
            };
        return true;

        double ClearanceAt(double position, bool includeBoundary)
        {
            int low = 0, high = gaps.Count;
            while (low < high)
            {
                int middle = low + (high - low) / 2;
                double top = gaps[middle].Top;
                if (position < top || includeBoundary && position == top) low = middle + 1;
                else high = middle;
            }
            return low == 0 ? 0d : gaps[low - 1].Offset;
        }
    }

    private static DocxCellWrapClearance? ApplyTableCellWrap(DocxTableLayoutContext context, DocxTableCell cell, bool fragmented,
        ref IReadOnlyList<DocxTextLineLayout> lines, ref IReadOnlyList<DocxInlineImageLayout> images,
        ref IReadOnlyList<DocxPlacedDrawingAnchor> anchors, ref double usedHeight,
        double cellTop, ref DocxPlacedCellBookmarks? hiddenMarkBookmarks)
    {
        // Only a plan normalized from fragment owners establishes clearance across page breaks.
        if (context.CellWrapClearances?.GetValueOrDefault(cell) is not { } clearance) return null;
        if (clearance.SquareRectangle is not null) return fragmented ? null : clearance;
        if (clearance.MergedBox is not null)
            return !fragmented && context.AdmittedMergeSpanHeights.ContainsKey(cell) ? clearance : null;
        if (fragmented && !clearance.FromFragmentedRow ||
            !TryApplyCellWrap(clearance, ref lines, ref images, ref anchors, cellTop, ref hiddenMarkBookmarks, context.CancellationToken))
            return null;
        usedHeight += clearance.Amount;
        return clearance;
    }

    private static bool CellLinesClearBands(DocxTableCellLayout cell, IReadOnlyList<DocxVerticalWrapBand> bands,
        CancellationToken token)
    {
        foreach (var line in cell.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) continue;
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top) || HitsBand(bottom, top)) return false;
        }
        foreach (var image in cell.InlineImages)
        {
            token.ThrowIfCancellationRequested();
            if (HitsBand(image.Y, image.Y + image.Height)) return false;
        }
        return true;

        bool HitsBand(double bottom, double top)
        {
            const double roundoff = .000001d;
            double physicalTop = top - roundoff;
            double height = top - bottom - 2d * roundoff;
            return height > 0d && DocxVerticalWrapBand.ResolveCursor(bands, physicalTop, height, token) < physicalTop;
        }
    }
}
