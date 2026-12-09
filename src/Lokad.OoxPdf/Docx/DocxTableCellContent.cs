namespace Lokad.OoxPdf.Docx;

internal static class DocxTableCellContent
{
    public static bool FitTextAppliesTo(DocxTableCell cell, DocxParagraph paragraph)
    {
        if (!cell.FitText) return false;
        // Word fits the first paragraph only (MS-OI29500 §17.4.67).
        // Keep the existing fallback if a projected break, merged content,
        // or a changed source boundary obscures the first authored owner.
        if (cell.TextFitScopeIsAmbiguous || cell.GridSpan != 1 || cell.ParticipatesInVerticalMerge ||
            cell.Revisions.Count != 0 || !cell.HasHorizontalTextDirection ||
            cell.BodyElements.Count < 2 || cell.BodyElements.Count != cell.Paragraphs.Count ||
            cell.BodyElements[0] is not DocxParagraphElement { Paragraph: var first } ||
            !ReferenceEquals(cell.Paragraphs[0], first) || first.PageBreakBefore ||
            first.Revisions.Count != 0 || first.HasDeletedParagraphMark || first.ConsumedParagraphMarks.Count != 0)
            return true;

        return ReferenceEquals(paragraph, first);
    }

    public static DocxParagraph? GetHiddenEndCellMark(DocxTableCell cell, IReadOnlyList<DocxBodyElement> elements,
        CancellationToken token)
    {
        if (!cell.HideEndCellMark || cell.HasVerticalMerge || !cell.HasHorizontalTextDirection ||
            cell.Revisions.Count != 0 || elements.Count == 0 ||
            elements[^1] is not DocxParagraphElement { Paragraph: var paragraph } ||
            paragraph.PageBreakBefore || paragraph.LineSpacingPoints is not null ||
            paragraph.DrawingOwners.Count != 0 ||
            paragraph.DrawingTextPositions.Count != 0 || paragraph.HiddenDrawingEquationSourceCount != 0 ||
            paragraph.SplitComments is not null || paragraph.PropertyRevision is not null ||
            paragraph.ConsumedParagraphMarks.Count != 0 || paragraph.DeletedText.Length != 0)
            return null;

        token.ThrowIfCancellationRequested();
        // Nested-table sentinels keep their separate placement rule.
        if (elements.Count > 1 && elements[^2] is not DocxParagraphElement)
            return null;

        return IsUnpaintedParagraphMark(paragraph, token) ? paragraph : null;
    }

    public static DocxParagraph[] GetMetricParagraphs(DocxTableCell cell, CancellationToken token)
    {
        var elements = GetBodyElements(cell);
        return GetMetricParagraphs(elements, GetHiddenEndCellMark(cell, elements, token) is not null,
            GetFirstFlowBlockIndex(cell, elements, token));
    }

    // Keep the source list intact for paragraph indices and occurrence owners.
    public static DocxParagraph[] GetMetricParagraphs(IReadOnlyList<DocxBodyElement> elements, bool omitFinalMark, int firstBlockIndex)
    {
        var source = firstBlockIndex == 0 ? elements : elements.Skip(firstBlockIndex);
        return DocxBlockTraversal.EnumerateDirectParagraphs(omitFinalMark
            ? source.Take(elements.Count - firstBlockIndex - 1) : source).ToArray();
    }

    public static int GetFirstFlowBlockIndex(DocxTableCell cell, IReadOnlyList<DocxBodyElement> elements, CancellationToken token)
    {
        if (cell.FitText || cell.ParticipatesInVerticalMerge || !cell.HasHorizontalTextDirection || cell.Revisions.Count != 0)
            return 0;

        // A vanished mark whose entire text is hidden has no opening line.
        // Keep the authored indices and the following paragraph's own metrics.
        int index = 0;
        while (index + 1 < elements.Count && elements[index + 1] is DocxParagraphElement &&
            elements[index] is DocxParagraphElement
            {
                Paragraph: { HasHiddenParagraphMark: true, PageBreakBefore: false, HasStyleSeparator: false,
                    HasParagraphBorders: false, Shading: null, BookmarkAnchors.Count: 0, FieldReferences.Count: 0,
                    DrawingOwners.Count: 0, DrawingTextPositions.Count: 0, HiddenDrawingEquationSourceCount: 0,
                    KeepRules.KeepNext: not true, KeepRules.KeepLines: not true } paragraph
            } && IsUnpaintedParagraphMark(paragraph, token, allowsHiddenText: true))
        {
            token.ThrowIfCancellationRequested();
            index++;
        }
        return index;
    }

    // An empty terminal paragraph after a nested table usually owns only the
    // cell end. Ordinary characters, references and
    // painted/revised content retain their paragraph frame. Bookmarks remain
    // attached to the source and can use its nonpainting layout carrier.
    public static bool IsTerminalNestedTableMark(DocxTableCell cell, IReadOnlyList<DocxBodyElement> elements,
        int index, CancellationToken token)
    {
        return index == elements.Count - 1 && index >= 1 && elements[index - 1] is DocxTableElement nested &&
            elements[index] is DocxParagraphElement { Paragraph: var paragraph } &&
            IsUnpaintedParagraphMark(paragraph, token) && !RetainsMarkBelowRaisedTable(cell, elements, index, nested, paragraph, token);
    }

    private static bool RetainsMarkBelowRaisedTable(DocxTableCell cell, IReadOnlyList<DocxBodyElement> elements,
        int index, DocxTableElement nested, DocxParagraph mark, CancellationToken token)
    {
        // Word keeps the last line when the text-relative table is raised above
        // its anchor after occupied cell lines. A table first in the cell has
        // no preceding line to rise over. Keep the existing fallback for
        // independently aligned or otherwise complex child/cell frames.
        if (index < 2 || cell.HideEndCellMark || cell.HasVerticalMerge || !cell.HasHorizontalTextDirection ||
            cell.VerticalAlignment != DocxTableCellVerticalAlignment.Top || cell.Revisions.Count != 0 ||
            nested.Revisions.Count != 0 || !IsOrdinaryLine(mark) ||
            nested.Table is not { IsRaisedTextRelativeFloat: true, Rows: [var row] } ||
            row is not { Revisions.Count: 0, IsHeader: false, PageBreakBefore: false, HasHorizontalMerge: false,
                Cells: [{ HasHorizontalTextDirection: true, HasVerticalMerge: false, Revisions.Count: 0 } child] } ||
            GetBodyElements(child) is not [DocxParagraphElement { Paragraph: var text, Revisions.Count: 0 }] ||
            !IsOrdinaryLine(text)) return false;

        for (int i = 0; i < index - 1; i++)
        {
            token.ThrowIfCancellationRequested();
            if (elements[i] is not DocxParagraphElement { Paragraph: var preceding, Revisions.Count: 0 } ||
                !IsOrdinaryLine(preceding)) return false;
        }
        return true;

        static bool IsOrdinaryLine(DocxParagraph paragraph) =>
            paragraph is { PageBreakBefore: false, HasStyleSeparator: false, PropertyRevision: null, Shading: null,
                LineSpacingFactor: 1d, DrawingOwners.Count: 0, InlineReferences.Count: 0 } &&
            DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph) && DocxPlainBodyFrame.HasPlainTextContent(paragraph);
    }

    private static bool IsUnpaintedParagraphMark(DocxParagraph p, CancellationToken token, bool allowsHiddenText = false)
    {
        if (p.ListLabel is not null || p.Images.Count != 0 || p.Equations.Count != 0 ||
            p.InlineTextBoxes.Count != 0 || p.InlineReferences.Count != 0 ||
            p.Hyperlinks.Count != 0 || p.CommentRanges.Count != 0 || p.Shading is { IsEmptyClearFill: false } ||
            p.Revisions.Count != 0 || DocxInlineContent.HasContentRevisionRanges(p) || p.HasDeletedParagraphMark)
            return false;
        foreach (var field in p.FieldReferences)
        {
            token.ThrowIfCancellationRequested();
            if (!field.HasEmptyLockedCounterResult) return false;
        }
        foreach (var run in p.Runs)
        {
            token.ThrowIfCancellationRequested();
            if ((run.Text.Length != 0 && !(allowsHiddenText && run.EffectiveProperties.Hidden)) ||
                run.FieldKind is not null || run.Revision is not null || run.Revisions.Count != 0)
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
                if (item is not DocxInlineText { Length: 0 } &&
                    !(allowsHiddenText && item is DocxInlineText { Run.EffectiveProperties.Hidden: true })) return false;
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
