using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private readonly record struct PlacedNoteDestination(PdfLinkDestination Target, DocxPlacedRelatedStoryLayout? UniquePlacement);

    private static IReadOnlyDictionary<(DocxRelatedStoryKind Kind, string Id), PlacedNoteDestination> CreateNoteDestinations(
        DocxLayout layout, DocxMarkupContext markupContext, CancellationToken cancellationToken)
    {
        var destinations = new Dictionary<(DocxRelatedStoryKind Kind, string Id), PlacedNoteDestination>();
        for (int pageIndex = 0; pageIndex < layout.Pages.Count; pageIndex++)
        {
            DocxLayoutPage page = layout.Pages[pageIndex];
            foreach (DocxPlacedRelatedStoryLayout placed in page.PlacedRelatedStories)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DocxRelatedStory story = placed.StoryLayout.Story;
                if (!IsNormalNoteStory(story) || story.Id is null ||
                    placed.TextLines.Count == 0 && placed.TableRows.Count == 0 && placed.InlineImages.Count == 0)
                {
                    continue;
                }

                bool mapped = FloatingTextBoxEmissionMap.TryCreate(markupContext, page.Height, out var map);
                double scale = mapped ? map.PrintScale : 1d;
                double left = (mapped ? map.MapEmissionX(placed.X) : placed.X) - 3d * scale;
                double destinationTop = placed.TopY - placed.NoteDestinationTopOffset;
                double top = mapped ? map.MapEmissionY(destinationTop) : destinationTop;
                // First placement wins when a note continues onto later pages.
                // A restored literal annotation additionally needs one complete target owner.
                var key = (story.Kind, story.Id);
                var unique = markupContext.Mode == OoxPdfDocxMarkupMode.Original ? placed : null;
                var value = new PlacedNoteDestination(new PdfLinkDestination(pageIndex, left, top, Zoom: null), unique);
                if (!destinations.TryAdd(key, value) && unique is not null)
                    destinations[key] = destinations[key] with { UniquePlacement = null };
            }
        }
        return destinations;
    }

    private static IEnumerable<PdfLinkAnnotation> CreateNoteReferenceAnnotations(
        DocxLayoutPage page, DocxPageNumber pageNumber, int pageCount, DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        IReadOnlyDictionary<(DocxRelatedStoryKind Kind, string Id), PlacedNoteDestination> destinations,
        IReadOnlyDictionary<DocxParagraph, NoteReferenceSpacing> noteSpacingParagraphs,
        CancellationToken cancellationToken)
    {
        if (destinations.Count == 0) yield break;
        // The caller supplies the owning page context used for body painting.
        DocxMarkupContext pageContext = markupContext;
        double scale = ResolveTextEmissionFontScale(pageContext);
        double yOffset = ResolveTextEmissionBaselineOffset(pageContext);
        double xOffset = ResolveTextEmissionXOffset(pageContext);
        bool wordProfile = UsesWordCompatibleAllMarkupTextProfile(pageContext);
        var paper = new PdfRectangle(0d, 0d, page.Width, page.Height);
        foreach (var (line, cellClip, _) in EnumerateLinkLinesInItems(page.Items, null, pageContext, cancellationToken,
            protectAdjacentBodyNavigation: true))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (line.SourceParagraph is not { } paragraph || paragraph.InlineReferences.Count == 0) continue;
            var references = paragraph.InlineReferences.Where(reference =>
                reference.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote &&
                reference.Id is not null && (!string.IsNullOrEmpty(reference.DisplayText) ||
                    reference.CustomMarkText is not null && (paragraph.Revisions.Count == 0 ||
                        pageContext.Mode == OoxPdfDocxMarkupMode.Original && reference.RestoresDeletedCustomMark &&
                        paragraph.Revisions.Count == 1 && ReferenceEquals(paragraph.Revisions[0], reference.Revision)) &&
                    !DocxInlineContent.HasContentRevisionRanges(paragraph) && paragraph.CommentRanges.Count == 0)).ToArray();
            if (references.Length == 0) continue;
            LinkPaintViewport? viewport = cellClip is { } clip
                ? clip with { Bounds = IntersectPaintViewports(paper, clip.Bounds) }
                : null;
            IReadOnlyList<DocxTextEmissionSegment> segments = CreateTextEmissionSegments(line, fontResources,
                pageNumber, pageCount, scale, yOffset, xOffset,
                wordProfile, cancellationToken);
            foreach (DocxInlineReference reference in references)
            {
                if (!destinations.TryGetValue((reference.Kind, reference.Id!), out var destination) ||
                    reference.RestoresDeletedCustomMark &&
                    !HasPlacedLiteralNoteMarker(destination.UniquePlacement, reference.CustomMarkText!)) continue;
                foreach (DocxTextEmissionSegment segment in segments)
                {
                    // Match actual source ownership; a custom mark covers its
                    // first character, while an automatic label covers all digits.
                    if (segment.IsTerminalLineSpace || segment.SourceTextRunIndex != reference.SourceRunIndex ||
                        segment.SourceTextOffsetInRun != reference.TextOffsetInRun ||
                        segment.Width <= 0d || segment.Resource is null && segment.FallbackFace is null)
                    {
                        continue;
                    }
                    DocxTextEmissionSegment marker = segment;
                    if (reference.DisplayText is { } automatic)
                    {
                        // Equal labels in one run can share the same text offset.
                        // Their captured generated runs remain distinct owners.
                        if (reference.DisplayRun is not null &&
                            (!segment.StyleRun.IsAutomaticNoteReferenceMarker ||
                             !ReferenceEquals(reference.DisplayRun, segment.StyleRun))) continue;
                        if (segment.Text != DocxTextRun.ResolveDisplayText(automatic, segment.StyleRun.AllCaps)) continue;
                    }
                    else if (reference.CustomMarkText is { } custom &&
                        segment.StyleRun.LiteralNoteMarkerOffset == reference.TextOffsetInRun &&
                        (!reference.RestoresDeletedCustomMark ||
                            DocxCustomNoteMarkerOwners.HasMatchingRevisionOwner(reference, segment.StyleRun)) &&
                        segment.Text.StartsWith(custom, StringComparison.Ordinal) &&
                        fontResources.TextMeasurer is { } measurer)
                    {
                        double markWidth = measurer.MeasureText(segment.StyleRun, custom, segment.FontSize);
                        if (markWidth <= 0d) continue;
                        marker = segment with { Text = custom, Width = markWidth };
                    }
                    else continue;
                    double width = ResolveHyperlinkAnnotationWidth(marker, wordProfile);
                    if (!TryResolveTextLinkClip(viewport, marker, width, cancellationToken, out _)) continue;
                    double inset = line.BodyLineBoxBaselineInsetPoints ?? line.OccupiedLineBox?.BaselineInset ??
                        DocxLineMetrics.ResolveTableCellFirstBaselineInset([paragraph], fontResources.TextMeasurer);
                    double top = line.BaselineY - yOffset + inset;
                    double height = line.BodyLineBoxHeightPoints ?? line.OccupiedLineBox?.Height ?? line.LineHeight ?? line.FontSize * 1.2d;
                    if (noteSpacingParagraphs.TryGetValue(paragraph, out NoteReferenceSpacing spacing))
                    {
                        // The predecessor owns its after-spacing. Word assigns only
                        // the remaining collapsed before-gap to this paragraph.
                        double before = line.IsFirstParagraphLine == true ? spacing.Before : 0d;
                        double after = spacing.AfterOwner is null || ReferenceEquals(spacing.AfterOwner, line) ? spacing.After : 0d;
                        if ((before == 0d || top + before <= page.Height - page.MarginTop + .000001d) &&
                            top - height - after >= page.MarginBottom)
                        {
                            top += before;
                            height += before + after;
                        }
                    }
                    if (width > 0d && height > 0d)
                    {
                        // Keep the paragraph-slot hitbox once the mark is visible.
                        double padding = 2.25d * scale;
                        double left = segment.X - padding, hitWidth = width + 2d * padding;
                        if (viewport is { } bounds && (bounds.ProtectLeft || bounds.ProtectRight))
                        {
                            (double limitedLeft, double limitedRight) = bounds.ConstrainSharedSides(left, left + hitWidth);
                            left = limitedLeft;
                            hitWidth = limitedRight - limitedLeft;
                        }
                        if (hitWidth > 0d)
                            yield return PdfLinkAnnotation.ToDestination(left, top - height, hitWidth, height, destination.Target);
                    }
                }
            }
        }
    }

    private static bool HasPlacedLiteralNoteMarker(DocxPlacedRelatedStoryLayout? placed, string mark) =>
        placed is { ContentTopOffset: 0d, Height: > 0d, TextLines.Count: > 0 } &&
        DocxCustomNoteMarkerOwners.TryGetTargetRun(placed.StoryLayout.Story, mark, out var target) &&
        target.LiteralNoteMarkerOffset == target.SourceTextOffsetInRun && !target.EffectiveProperties.Hidden &&
        placed.TextLines[0] is { Width: > 0d } line && line.Text.StartsWith(mark, StringComparison.Ordinal) &&
        line.BaselineY >= placed.TopY - placed.Height && line.BaselineY <= placed.TopY;
}
