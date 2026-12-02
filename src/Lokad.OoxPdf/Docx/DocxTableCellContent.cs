namespace Lokad.OoxPdf.Docx;

internal static class DocxTableCellContent
{
    public static DocxParagraph? GetHiddenEndCellMark(DocxTableCell cell, IReadOnlyList<DocxBodyElement> elements,
        CancellationToken token)
    {
        if (!cell.HideEndCellMark || cell.HasVerticalMerge || cell.GridSpan != 1 || !cell.HasHorizontalTextDirection ||
            cell.Revisions.Count != 0 || elements.Count == 0 ||
            elements[^1] is not DocxParagraphElement { Paragraph: var paragraph } ||
            paragraph.PageBreakBefore || paragraph.LineSpacingPoints is not null ||
            paragraph.DrawingOwners.Count != 0 ||
            paragraph.DrawingTextPositions.Count != 0 || paragraph.HiddenDrawingEquationSourceCount != 0 ||
            paragraph.SplitComments is not null || paragraph.PropertyRevision is not null ||
            paragraph.ConsumedParagraphMarks.Count != 0 || paragraph.DeletedText.Length != 0)
            return null;

        token.ThrowIfCancellationRequested();
        // A bookmark on a preceding paragraph keeps its original source.
        // A bookmark on the mark itself currently has a placement only in
        // the marker-only cell. Nested-table sentinels keep their own rule.
        if (elements.Count > 1 && (elements[^2] is not DocxParagraphElement || paragraph.BookmarkAnchors.Count != 0))
            return null;

        return IsUnpaintedParagraphMark(paragraph, token) ? paragraph : null;
    }

    public static DocxParagraph[] GetMetricParagraphs(DocxTableCell cell, CancellationToken token)
    {
        var elements = GetBodyElements(cell);
        return GetMetricParagraphs(elements, GetHiddenEndCellMark(cell, elements, token) is not null);
    }

    // Keep the source list intact for paragraph indices and occurrence owners.
    public static DocxParagraph[] GetMetricParagraphs(IReadOnlyList<DocxBodyElement> elements, bool omitFinalMark) =>
        DocxBlockTraversal.EnumerateDirectParagraphs(omitFinalMark ? elements.Take(elements.Count - 1) : elements).ToArray();

    // An empty terminal paragraph after a nested table is a cell-end source
    // owner, not another occupied line. Ordinary characters, references and
    // painted/revised content retain their paragraph frame. Bookmarks remain
    // attached to the source and can use its nonpainting layout carrier.
    public static bool IsTerminalNestedTableMark(IReadOnlyList<DocxBodyElement> elements,
        int index, CancellationToken token)
    {
        return index == elements.Count - 1 && index >= 1 && elements[index - 1] is DocxTableElement &&
            elements[index] is DocxParagraphElement { Paragraph: var paragraph } && IsUnpaintedParagraphMark(paragraph, token);
    }

    private static bool IsUnpaintedParagraphMark(DocxParagraph p, CancellationToken token)
    {
        if (p.ListLabel is not null || p.Images.Count != 0 || p.Equations.Count != 0 ||
            p.InlineTextBoxes.Count != 0 || p.InlineReferences.Count != 0 || p.FieldReferences.Count != 0 ||
            p.Hyperlinks.Count != 0 || p.CommentRanges.Count != 0 || p.Shading is not null ||
            p.Revisions.Count != 0 || DocxInlineContent.HasContentRevisionRanges(p) || p.HasDeletedParagraphMark)
            return false;
        foreach (var run in p.Runs)
        {
            token.ThrowIfCancellationRequested();
            if (run.Text.Length != 0 || run.FieldKind is not null || run.Revision is not null || run.Revisions.Count != 0)
                return false;
        }
        foreach (var owner in p.NonRenderingRunOwners)
        {
            token.ThrowIfCancellationRequested();
            if (owner.Revisions.Count != 0) return false;
        }
        if (p.InlineContent is { } items)
            foreach (var item in items)
            {
                token.ThrowIfCancellationRequested();
                if (item is not DocxInlineText { Length: 0 }) return false;
            }
        return true;
    }

    public static IReadOnlyList<DocxBodyElement> GetBodyElements(DocxTableCell cell)
    {
        return cell.BodyElements.Count != 0
            ? cell.BodyElements
            : cell.Paragraphs.Select(DocxBodyElementFactory.CreateParagraph).ToArray();
    }
}
