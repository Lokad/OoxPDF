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
        paragraph.FieldReferences.All(field => field.HasEmptyLockedCounterResult) && paragraph.CommentRanges.Count == 0 &&
        paragraph.Revisions.Count == 0 && !DocxInlineContent.HasContentRevisionRanges(paragraph) &&
        !paragraph.HasDeletedParagraphMark && paragraph.DeletedText.Length == 0 && paragraph.ListLabel is null;

    private static int FirstSeparatePagePictureBoundary(DocxDocument document, CancellationToken token)
    {
        int firstPictureBlock = document.BodyElements.Count;
        foreach (var drawing in document.FloatingDrawings)
        {
            token.ThrowIfCancellationRequested();
            // The authored break separates a page-relative picture's exclusion
            // from the earlier occupied page. The later page still resolves
            // square wrapping with the picture's normal placement and frame.
            if ((drawing.WrapKind != DocxFloatingWrapKind.None && drawing.SquareWrapSide is null) || drawing.Image is null ||
                drawing.TextBoxBodyElements.Count != 0 || !drawing.HasBodyParagraphOwner(document.BodyElements) ||
                !string.Equals(drawing.EffectiveHorizontalRelativeFromValue, "page", StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(drawing.EffectiveVerticalRelativeFromValue, "page", StringComparison.OrdinalIgnoreCase) ||
                drawing.LayoutBlockIndex is not int block)
                return -1;
            firstPictureBlock = Math.Min(firstPictureBlock, block);
        }

        // A body page break separates the occupied earlier page from the
        // page-relative anchors, regardless of how the source expresses it.
        for (int index = firstPictureBlock - 1; index >= 0; index--)
        {
            token.ThrowIfCancellationRequested();
            if (document.BodyElements[index] is DocxPageBreakElement { BreakCount: > 0 })
                return index;
        }
        return -1;
    }

    private static bool HasMatchingSectionBodyFrames(DocxPageGeometry current, DocxPageGeometry next,
        DocxDocument document)
    {
        var settings = document.Settings;
        if (settings.MirrorMargins == true &&
            (!HasSymmetricMarginsWithoutGutter(document, current.PageSettings) ||
             !HasSymmetricMarginsWithoutGutter(document, next.PageSettings)))
            return false;

        return HasMatchingSectionPageBox(current, next) &&
            current.ColumnFrames.SequenceEqual(next.ColumnFrames) &&
            HasMatchingSectionNoteSettings(current.PageSettings.FootnoteReferenceSettings,
                next.PageSettings.FootnoteReferenceSettings, settings.FootnoteReferenceSettings, DocxRelatedStoryKind.Footnote) &&
            HasMatchingSectionNoteSettings(current.PageSettings.EndnoteReferenceSettings,
                next.PageSettings.EndnoteReferenceSettings, settings.EndnoteReferenceSettings, DocxRelatedStoryKind.Endnote);
    }

    private static bool HasMatchingSectionNoteSettings(DocxNoteReferenceSettings current,
        DocxNoteReferenceSettings next, DocxNoteReferenceSettings document, DocxRelatedStoryKind kind)
    {
        if (current.PositionValue != next.PositionValue)
        {
            // Endnote position is document-wide (§17.11.22). Word treats the
            // footnote sectEnd position as beneathText (MS-OI29500 §17.18.34).
            if (kind == DocxRelatedStoryKind.Footnote)
            {
                bool bothAtPageBottom = current.PlacesSectionFootnotesAtPageBottom && next.PlacesSectionFootnotesAtPageBottom;
                bool bothBeneathText = IsBeneathText(current.PositionValue) && IsBeneathText(next.PositionValue);
                if (!bothAtPageBottom && !bothBeneathText) return false;
            }
            current = current with { PositionValue = next.PositionValue };
        }

        // The spelling is retained for inspection. Section admission uses the
        // same supported starting number as note numbering.
        if (current.NumberStartValue != next.NumberStartValue &&
            current.HasSupportedNumberStart && current.NumberStart == next.NumberStart)
            current = current with { NumberStartValue = next.NumberStartValue };

        if (current.NumberFormatValue != next.NumberFormatValue)
        {
            string defaultFormat = DocxNoteReferenceSettings.DefaultNumberFormat(kind);
            string? documentFormat = document.EffectiveNumberFormat;
            // The built-in default is equivalent when the document has no distinct format.
            string? fallback = documentFormat is null || documentFormat == defaultFormat ? defaultFormat : null;
            if ((current.EffectiveNumberFormat ?? fallback) == (next.EffectiveNumberFormat ?? fallback))
                current = current with { NumberFormatValue = next.NumberFormatValue };
        }

        if (current == next) return true;
        // An omitted section restart uses the document setting. With the
        // default document restart, omission and explicit continuous agree.
        return document.NumberRestartValue is null or "continuous" &&
            current.NumberRestartValue is null or "continuous" &&
            next.NumberRestartValue is null or "continuous" &&
            (current with { NumberRestartValue = next.NumberRestartValue }) == next;

        static bool IsBeneathText(string? position) => position is "beneathText" or "sectEnd";
    }

    private static bool HasMatchingStaticFrames(DocxPageSettings current, DocxPageSettings next,
        DocxPageNumber pageNumber, int currentSectionFirstPage)
    {
        if (!HasStaticSectionContent(current) && !HasStaticSectionContent(next)) return true;
        // A restart can change both a static PAGE field and the selected even story.
        if (next.PageNumberStart is not null) return false;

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
                HasMatchingStaticDistance(currentDistance, nextDistance));

        static bool SameSource<T>(IReadOnlyList<T> current, IReadOnlyList<T> incoming) =>
            ReferenceEquals(current, incoming) || current.Count == 0 && incoming.Count == 0;
    }

    private static bool HasMatchingStaticDistances(DocxPageSettings current, DocxPageSettings next) =>
        HasMatchingStaticDistance(current.HeaderDistancePoints, next.HeaderDistancePoints) &&
        HasMatchingStaticDistance(current.FooterDistancePoints, next.FooterDistancePoints);

    private static bool HasMatchingStaticDistance(double? current, double? next) =>
        (current ?? DocxDefaults.HeaderFooterDistancePoints) == (next ?? DocxDefaults.HeaderFooterDistancePoints);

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
