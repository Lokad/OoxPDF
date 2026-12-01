namespace Lokad.OoxPdf.Docx;

internal readonly record struct DocxCellWrapPicture(int SourceLineIndex, DocxVerticalWrapBand Band,
    double CharacterInset, double LineTopInset);

internal sealed record DocxCellWrapClearance(DocxTableCell Cell,
    IReadOnlyList<DocxTextLineLayout> Lines, int ImageCount, double[] LineOffsets, bool FromFragmentedRow,
    IReadOnlyDictionary<DocxFloatingDrawing, DocxCellWrapPicture> Pictures)
{
    public double Amount => LineOffsets[^1];

    public static bool MatchesSourceLine(DocxTextLineLayout source, DocxTextLineLayout line) =>
        ReferenceEquals(line.SourceParagraph, source.SourceParagraph) && line.Text == source.Text &&
        line.SourceParagraphIndex == source.SourceParagraphIndex && line.SourceLineIndex == source.SourceLineIndex;
}

internal sealed partial class DocxLayoutEngine
{
    private readonly record struct CellWrapCandidate(int DrawingIndex, DocxFloatingDrawing Drawing,
        DocxDrawingTextFrame Frame, DocxVerticalWrapBand Band, DocxMeasuredCellAnchor Anchor);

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

        var slots = new Dictionary<DocxTextLineLayout, (int Index, DocxVerticalWrapBand Earlier)>(ReferenceEqualityComparer.Instance);
        foreach (var candidate in candidates)
        {
            token.ThrowIfCancellationRequested();
            slots.TryAdd(candidate.Frame.Line, (-1, default));
        }
        var lineBands = new DocxVerticalWrapBand?[lines.Count];
        double highest = double.NegativeInfinity, lowest = double.PositiveInfinity;
        for (int index = 0; index < lines.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var line = lines[index];
            if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) continue;
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top)) return null;
            if (slots.TryGetValue(line, out var slot))
            {
                if (slot.Index >= 0) return null;
                slots[line] = (index, new(highest, lowest));
            }
            lineBands[index] = new(top, bottom);
            highest = Math.Max(highest, top);
            lowest = Math.Min(lowest, bottom);
        }

        List<DocxVerticalWrapBand> bands = [];
        var pictures = new Dictionary<DocxFloatingDrawing, DocxCellWrapPicture>(ReferenceEqualityComparer.Instance);
        foreach (var candidate in candidates)
        {
            token.ThrowIfCancellationRequested();
            var (index, earlier) = slots[candidate.Frame.Line];
            if (index < 0) continue;
            // A band that reaches preceding content needs a separate anchor
            // rule. Other bands can share the original owning cell frame.
            if (candidate.Band.Bottom < earlier.Top && candidate.Band.Top > earlier.Bottom) continue;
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
        ref IReadOnlyList<DocxPlacedDrawingAnchor> anchors, CancellationToken token)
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
        ref IReadOnlyList<DocxPlacedDrawingAnchor> anchors, ref double usedHeight)
    {
        // Only a plan normalized from fragment owners establishes clearance across page breaks.
        if (context.CellWrapClearances?.GetValueOrDefault(cell) is not { } clearance ||
            fragmented && !clearance.FromFragmentedRow ||
            !TryApplyCellWrap(clearance, ref lines, ref images, ref anchors, context.CancellationToken))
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
