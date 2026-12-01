namespace Lokad.OoxPdf.Docx;

internal readonly record struct DocxCellWrapPicture(int SourceLineIndex, DocxVerticalWrapBand Band);

internal sealed record DocxCellWrapClearance(DocxTableCell Cell, double CellTop,
    IReadOnlyList<DocxTextLineLayout> Lines, int ImageCount, double[] LineOffsets,
    IReadOnlyList<DocxVerticalWrapBand> Bands, IReadOnlyDictionary<DocxFloatingDrawing, DocxCellWrapPicture> Pictures)
{
    public double Amount => LineOffsets[^1];

    public bool MatchesLine(int index, DocxTextLineLayout line)
    {
        var source = Lines[index];
        return ReferenceEquals(line.SourceParagraph, source.SourceParagraph) && line.Text == source.Text &&
            line.SourceParagraphIndex == source.SourceParagraphIndex && line.SourceLineIndex == source.SourceLineIndex;
    }
}

internal sealed partial class DocxLayoutEngine
{
    private readonly record struct CellWrapCandidate(int DrawingIndex, DocxFloatingDrawing Drawing,
        DocxTextLineLayout SourceLine, DocxVerticalWrapBand Band);

    private static bool CanReflowCell(DocxMeasuredCellAnchor owner) =>
        owner.Row.Table.SourceBlockIndex >= 0 && owner.Row.FragmentCount == 1 && !owner.Row.IsHeader &&
        owner.Row.HeightRuleValue != "exact" && !owner.Cell.Cell.ParticipatesInVerticalMerge &&
        owner.Cell.Cell.VerticalAlignment == DocxTableCellVerticalAlignment.Top;

    private static DocxCellWrapClearance? MeasureCellWrapClearance(DocxTableCellLayout cell,
        IReadOnlyList<CellWrapCandidate> candidates, CancellationToken token)
    {
        var slots = new Dictionary<DocxTextLineLayout, (int Index, DocxVerticalWrapBand Earlier)>(ReferenceEqualityComparer.Instance);
        foreach (var candidate in candidates)
        {
            token.ThrowIfCancellationRequested();
            slots.TryAdd(candidate.SourceLine, (-1, default));
        }
        var lineBands = new DocxVerticalWrapBand?[cell.TextLines.Count];
        double highest = double.NegativeInfinity, lowest = double.PositiveInfinity;
        for (int index = 0; index < cell.TextLines.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var line = cell.TextLines[index];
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
            var (index, earlier) = slots[candidate.SourceLine];
            if (index < 0) continue;
            // A band that reaches preceding content needs a separate anchor
            // rule. Other bands can share the original owning cell frame.
            if (candidate.Band.Bottom < earlier.Top && candidate.Band.Top > earlier.Bottom) continue;
            if (!pictures.TryAdd(candidate.Drawing, new(index, candidate.Band))) return null;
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
        return clearance > 0d ? new(cell.Cell, cell.Y + cell.Height, cell.TextLines, cell.InlineImages.Count,
            offsets, bands, pictures) : null;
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
            if (!clearance.MatchesLine(index, line)) return false;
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

    private static bool CellLinesClearBands(DocxTableCellLayout cell, DocxCellWrapClearance clearance,
        CancellationToken token)
    {
        if (cell.TextLines.Count != clearance.Lines.Count || cell.InlineImages.Count != clearance.ImageCount) return false;
        double translation = cell.Y + cell.Height - clearance.CellTop;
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
            double physicalTop = top - translation - roundoff;
            double height = top - bottom - 2d * roundoff;
            return height > 0d && DocxVerticalWrapBand.ResolveCursor(clearance.Bands, physicalTop, height, token) < physicalTop;
        }
    }
}
