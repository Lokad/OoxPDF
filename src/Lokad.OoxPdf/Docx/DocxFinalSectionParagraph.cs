namespace Lokad.OoxPdf.Docx;

internal static class DocxFinalSectionParagraph
{
    internal static DocxDocument Materialize(DocxDocument document, CancellationToken token, double printScale = 1d)
    {
        if (printScale != 1d || !DocxPlainBodyFrame.HasKnownBodyFrame(document) ||
            !DocxPlainBodyFrame.HasNoSelectableStaticStories(document, token) || document.EmptyFinalSectionParagraph is not { } paragraph ||
            !DocxPlainBodyFrame.IsPlainParagraph(paragraph) || !OwnsDocumentEndnotes(document, token)) return document;
        return document with { BodyElements = [.. document.BodyElements, new DocxParagraphElement(paragraph)] };
    }

    // Retain a pending final frame for a referenced document-end note even
    // when the default paragraph needs its existing fallback.
    internal static bool OwnsDocumentEndnotes(DocxDocument document, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (document.Settings.PlacesEndnotesAtSectionEnd ||
            document.BodyElements.LastOrDefault() is not DocxSectionBreakElement ||
            document.FinalSectionBreak is not { TypeValue: null or DocxSectionBreakType.NextPage }) return false;
        var ids = new HashSet<string>(StringComparer.Ordinal);
        foreach (var story in document.RelatedStories)
        {
            token.ThrowIfCancellationRequested();
            if (story.Kind == DocxRelatedStoryKind.Endnote && story.IsNormalStoryType && story.Id is { } id) ids.Add(id);
        }
        if (ids.Count == 0) return false;
        foreach (var element in document.BodyElements)
        {
            token.ThrowIfCancellationRequested();
            foreach (var paragraph in DocxBlockTraversal.EnumerateBodyParagraphs([element]))
            {
                token.ThrowIfCancellationRequested();
                foreach (var reference in paragraph.InlineReferences)
                {
                    token.ThrowIfCancellationRequested();
                    if (reference.Kind == DocxRelatedStoryKind.Endnote && reference.Id is { } id && ids.Contains(id)) return true;
                }
            }
        }
        return false;
    }
}
