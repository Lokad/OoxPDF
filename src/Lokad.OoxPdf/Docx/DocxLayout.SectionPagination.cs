namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private static bool UsesSimpleSectionFootnoteAdmission(DocxDocument document, CancellationToken cancellationToken)
    {
        if (document.FinalSectionBreak is null || document.Settings.MirrorMargins == true ||
            document.FloatingDrawings.Count != 0 || !DocxPlainBodyFrame.HasNoSelectableStaticStories(document, cancellationToken) ||
            document.BodyElements.Any(e => e.Revisions.Count != 0 ||
                e is not (DocxParagraphElement or DocxSectionBreakElement or DocxPageBreakElement or DocxManualBreakElement)) ||
            DocxBlockTraversal.EnumerateBodyParagraphs(document.BodyElements).Any(p => !IsSimpleSectionParagraph(p)))
        {
            return false;
        }

        return document.RelatedStories.All(s =>
            (s.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote) &&
            s.FloatingDrawings.Count == 0 && s.Tables.Count == 0 &&
            s.Paragraphs.All(IsSimpleSectionParagraph));
    }

    private static bool IsSimpleSectionParagraph(DocxParagraph paragraph) =>
        paragraph.Images.Count == 0 && paragraph.InlineTextBoxes.Count == 0 &&
        paragraph.FieldReferences.Count == 0 && paragraph.CommentRanges.Count == 0 &&
        paragraph.Revisions.Count == 0 && !DocxInlineContent.HasContentRevisionRanges(paragraph) &&
        !paragraph.HasDeletedParagraphMark && paragraph.DeletedText.Length == 0 && paragraph.ListLabel is null;

    private static bool CanShareSectionColumn(DocxPageGeometry current, DocxPageGeometry next,
        DocxPageNumber pageNumber, int currentSectionFirstPage) =>
        HasMatchingSectionPageBox(current, next) &&
        current.ColumnFrames.SequenceEqual(next.ColumnFrames) &&
        current.PageSettings.FootnoteReferenceSettings == next.PageSettings.FootnoteReferenceSettings &&
        current.PageSettings.EndnoteReferenceSettings == next.PageSettings.EndnoteReferenceSettings &&
        HasMatchingStaticFrames(current.PageSettings, next.PageSettings, pageNumber, currentSectionFirstPage);

    private static bool HasMatchingStaticFrames(DocxPageSettings current, DocxPageSettings next,
        DocxPageNumber pageNumber, int currentSectionFirstPage)
    {
        if (!HasStaticSectionContent(current) && !HasStaticSectionContent(next)) return true;
        // A restart can change both a static PAGE field and the selected even story.
        if (next.DecimalPageNumberStart is not null) return false;

        var existing = GetStaticFrameSources(current, GetStaticStoryVariant(current, pageNumber, currentSectionFirstPage));
        var incoming = GetStaticFrameSources(next, GetStaticStoryVariant(next, pageNumber, pageNumber.Physical));
        return SameSide(existing.Header, incoming.Header, existing.HeaderDrawings, incoming.HeaderDrawings,
                current.HeaderDistancePoints, next.HeaderDistancePoints) &&
            SameSide(existing.Footer, incoming.Footer, existing.FooterDrawings, incoming.FooterDrawings,
                current.FooterDistancePoints, next.FooterDistancePoints);

        // Inherited parts retain their source lists. An empty side needs no frame.
        static bool SameSide(IReadOnlyList<DocxBodyElement> currentBody, IReadOnlyList<DocxBodyElement> nextBody,
            IReadOnlyList<DocxFloatingDrawing> currentDrawings, IReadOnlyList<DocxFloatingDrawing> nextDrawings,
            double? currentDistance, double? nextDistance) =>
            SameSource(currentBody, nextBody) && SameSource(currentDrawings, nextDrawings) &&
            (currentBody.Count == 0 && currentDrawings.Count == 0 ||
                (currentDistance ?? DocxDefaults.HeaderFooterDistancePoints) ==
                (nextDistance ?? DocxDefaults.HeaderFooterDistancePoints));

        static bool SameSource<T>(IReadOnlyList<T> current, IReadOnlyList<T> incoming) =>
            ReferenceEquals(current, incoming) || current.Count == 0 && incoming.Count == 0;
    }

    private static bool HasMatchingSectionPageBox(DocxPageGeometry current, DocxPageGeometry next) =>
        HasMatchingSectionPaperSize(current, next) &&
        current.HasFixedTopMargin == next.HasFixedTopMargin && current.HasFixedBottomMargin == next.HasFixedBottomMargin &&
        Math.Abs(next.MarginLeft - current.MarginLeft) < 0.001d && Math.Abs(next.MarginRight - current.MarginRight) < 0.001d &&
        Math.Abs(next.MarginTop - current.MarginTop) < 0.001d && Math.Abs(next.MarginBottom - current.MarginBottom) < 0.001d;

    private static bool HasMatchingSectionPaperSize(DocxPageGeometry current, DocxPageGeometry next) =>
        Math.Abs(next.Width - current.Width) < 0.001d && Math.Abs(next.Height - current.Height) < 0.001d;

    private static bool HasStaticSectionContent(DocxPageSettings settings) =>
        settings.HeaderBodyElementsByType.Keys.Concat(settings.FooterBodyElementsByType.Keys)
            .Concat(settings.HeaderFloatingDrawingsByType.Keys).Concat(settings.FooterFloatingDrawingsByType.Keys)
            .Any(variant => !IsStaticStoryVariantKnownDisabled(settings, variant));
}
