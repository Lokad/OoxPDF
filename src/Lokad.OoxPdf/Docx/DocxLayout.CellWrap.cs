namespace Lokad.OoxPdf.Docx;

internal sealed record DocxCellWrapClearance(DocxTableCell Cell, DocxFloatingDrawing Drawing,
    int FirstMovedIndex, int LineCount, int ImageCount, DocxTextLineLayout FirstMovedLine, double Amount, bool MovesSourceLine)
{
    public bool MatchesFirstMovedLine(DocxTextLineLayout line) =>
        ReferenceEquals(line.SourceParagraph, FirstMovedLine.SourceParagraph) && line.Text == FirstMovedLine.Text &&
        line.SourceParagraphIndex == FirstMovedLine.SourceParagraphIndex && line.SourceLineIndex == FirstMovedLine.SourceLineIndex;
}

internal sealed partial class DocxLayoutEngine
{
    private static DocxCellWrapClearance? MeasureCellWrapClearance(DocxMeasuredCellAnchor owner,
        DocxDrawingTextFrame source, DocxFloatingDrawing drawing, DocxVerticalWrapBand band, CancellationToken token)
    {
        var cell = owner.Cell;
        var row = owner.Row;
        if (row.Table.SourceBlockIndex < 0 || row.FragmentCount != 1 || row.IsHeader ||
            row.HeightRuleValue == "exact" || cell.Cell.ParticipatesInVerticalMerge ||
            cell.Cell.VerticalAlignment != DocxTableCellVerticalAlignment.Top)
            return null;

        IReadOnlyList<DocxVerticalWrapBand> bands = [band];
        bool passedSource = false;
        for (int index = 0; index < cell.TextLines.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var line = cell.TextLines[index];
            bool isSource = ReferenceEquals(line, source.Line);
            if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) continue;
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top)) return null;
            double cleared = DocxVerticalWrapBand.ResolveCursor(bands, top, top - bottom, token);
            if (cleared != top)
            {
                // A band can displace its own line or any following line.
                // Moving a preceding line would also move the band and needs a different placement rule.
                return (passedSource || isSource) && line.SourceParagraphIndex is not null && line.SourceLineIndex is not null
                    ? new(cell.Cell, drawing, index, cell.TextLines.Count, cell.InlineImages.Count, line, top - cleared, isSource) : null;
            }
            passedSource |= isSource;
        }
        return null;
    }

    private static bool TryApplyCellWrap(DocxCellWrapClearance clearance,
        ref IReadOnlyList<DocxTextLineLayout> lines, ref IReadOnlyList<DocxInlineImageLayout> images,
        ref IReadOnlyList<DocxPlacedDrawingAnchor> anchors, CancellationToken token)
    {
        if (lines.Count != clearance.LineCount || images.Count != clearance.ImageCount) return false;
        var first = lines[clearance.FirstMovedIndex];
        if (!clearance.MatchesFirstMovedLine(first) ||
            !DocxInlineLineGeometry.TryGetOccupiedBounds(first, out _, out double top)) return false;

        DocxInlineImageLayout[]? shiftedImages = null;
        for (int index = 0; index < images.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var image = images[index];
            if (image.SourceParagraphIndex is not int paragraph) return false;
            if (paragraph < first.SourceParagraphIndex) continue;
            if (paragraph == first.SourceParagraphIndex)
            {
                if (image.SourceLineIndex is not int line) return false;
                if (line < first.SourceLineIndex) continue;
            }
            shiftedImages ??= images.ToArray();
            shiftedImages[index] = image.Translate(0d, -clearance.Amount);
        }

        var shiftedLines = lines.ToArray();
        for (int index = clearance.FirstMovedIndex; index < shiftedLines.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            shiftedLines[index] = shiftedLines[index].Translate(0d, -clearance.Amount);
        }
        if (shiftedImages is not null) images = shiftedImages;
        lines = shiftedLines;
        anchors = anchors.Select(anchor => anchor with
        {
            Top = anchor.Top <= top ? anchor.Top - clearance.Amount : anchor.Top,
            Bottom = anchor.Bottom < top ? anchor.Bottom - clearance.Amount : anchor.Bottom
        }).ToArray();
        return true;
    }

    private static bool CellLinesClearBand(DocxTableCellLayout cell, DocxVerticalWrapBand band, CancellationToken token)
    {
        const double roundoff = .000001d;
        foreach (var line in cell.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) continue;
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top) ||
                top > band.Bottom + roundoff && bottom < band.Top - roundoff) return false;
        }
        foreach (var image in cell.InlineImages)
        {
            token.ThrowIfCancellationRequested();
            if (image.Y + image.Height > band.Bottom + roundoff && image.Y < band.Top - roundoff) return false;
        }
        return true;
    }
}
