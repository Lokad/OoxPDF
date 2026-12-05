using System.Diagnostics.CodeAnalysis;

namespace Lokad.OoxPdf.Docx;

// A source view for the migrating paragraph path. Items retain the original
// resolved objects; bookmarks, links and revision ranges remain paragraph metadata.
// Null on the paragraph means its source owner has not migrated yet.
internal abstract record DocxInlineItem;
internal sealed record DocxInlineText(DocxTextRun Run, int Start, int Length) : DocxInlineItem;
internal sealed record DocxInlineTab(DocxTextRun Run, int Offset) : DocxInlineItem;
internal sealed record DocxInlineBreak(DocxTextRun Run, int Offset) : DocxInlineItem;
internal sealed record DocxInlinePicture(DocxInlineImage Image) : DocxInlineItem;
internal sealed record DocxInlineDiagramFootprint(double WidthPoints, double HeightPoints) : DocxInlineItem;
internal sealed record DocxInlineBox(DocxInlineTextBox Box) : DocxInlineItem;
internal sealed record DocxInlineEquation(DocxEquation Equation) : DocxInlineItem;

internal static class DocxInlineContent
{
    public static bool HasStandaloneDiagramFootprint(DocxParagraph paragraph) =>
        paragraph.ListLabel is null && paragraph.InlineContent is [DocxInlineDiagramFootprint];

    // Source ownership is independent of whether a paragraph contains math.
    // Containers retain their own supported measurement and line-flow rules.
    public static bool HasSupportedSourceOwner(DocxParagraph paragraph, bool hasPageInputs = false,
        CancellationToken token = default, bool allowPartialMoveRanges = false) =>
        HasSupportedSourceMetadata(paragraph, hasPageInputs, token, allowPartialMoveRanges) &&
        (paragraph.InlineTextBoxes.Count == 0 || HasOwnedInlineBoxes(paragraph, token));

    private static bool HasOwnedInlineBoxes(DocxParagraph paragraph, CancellationToken token)
    {
        if (paragraph.InlineContent is not { } items) return false;
        var remaining = new HashSet<DocxInlineTextBox>(paragraph.InlineTextBoxes, ReferenceEqualityComparer.Instance);
        if (remaining.Count != paragraph.InlineTextBoxes.Count) return false;
        foreach (var item in items)
        {
            token.ThrowIfCancellationRequested();
            if (item is DocxInlineBox box && (box.Box.SourceRunIndex < 0 ||
                !remaining.Remove(box.Box))) return false;
        }
        return remaining.Count == 0;
    }

    // Source metadata validation is independent of measured inline-frame support.
    public static bool HasSupportedSourceMetadata(DocxParagraph paragraph, bool hasPageInputs = false,
        CancellationToken token = default, bool allowPartialMoveRanges = false) =>
        HasSupportedParagraphRevisionOwners(paragraph, token) &&
        HasSupportedReferences(paragraph.InlineReferences, paragraph.Runs, token) &&
        (hasPageInputs ? HasSourceFieldResults(paragraph.FieldReferences, paragraph.Runs)
            : HasMaterializedFieldResults(paragraph.FieldReferences, paragraph.Runs)) &&
        !paragraph.RevisionRanges.Any(range => range.HasContentSource &&
            range.InlineMoveOwnership != DocxInlineMoveOwnership.Complete &&
            !(allowPartialMoveRanges && range.InlineMoveOwnership == DocxInlineMoveOwnership.Partial));

    public static bool HasContentRevisionRanges(DocxParagraph paragraph) =>
        paragraph.RevisionRanges.Any(range => range.HasContentSource);

    public static bool RequiresMeasuredSourceRanges(DocxParagraph paragraph) =>
        paragraph.CommentRanges.Count != 0 || paragraph.SplitComments is not null ||
        paragraph.Hyperlinks.Count != 0 || paragraph.BookmarkAnchors.Count != 0;

    public static bool IsKnownEmptyCommentAnchor(DocxParagraph paragraph, DocxInlineReference reference)
    {
        // Word retains point comments in its model, but a complete endpoint
        // before any paragraph content prints no balloon. Use ordered source
        // positions: pictures/math also advance them, while empty runs do not.
        // Field codes, note markers and incomplete/legacy owners have no complete
        // source position here and retain the established fallback.
        if (paragraph.InlineContent is null || paragraph.FieldReferences.Count != 0 ||
            paragraph.InlineReferences.Any(item => item.Kind != DocxRelatedStoryKind.Comment)) return false;
        var range = paragraph.CommentRanges.FirstOrDefault(item =>
            string.Equals(item.Id, reference.Id, StringComparison.Ordinal));
        return range?.StartInlineItemIndex == 0 && range.EndInlineItemIndex == 0;
    }

    public static bool HasNonMathHyperlinks(DocxParagraph paragraph) => paragraph.Hyperlinks.Any(link => !link.IsMathContent);

    public static bool HasValidHyperlinkSourceRanges(DocxParagraph paragraph, CancellationToken token)
    {
        foreach (var link in paragraph.Hyperlinks)
        {
            token.ThrowIfCancellationRequested();
            if (paragraph.InlineContent is not { } items ||
                link.StartInlineItemIndex is not int start || link.EndInlineItemIndex is not int end ||
                start < 0 || end < start || end > items.Count ||
                link.TextRunStartIndex < 0 || link.TextRunStartIndex > paragraph.Runs.Count ||
                link.TextRunCount < 0 || link.TextRunCount > paragraph.Runs.Count - link.TextRunStartIndex)
                return false;
        }
        return true;
    }

    public static IReadOnlySet<DocxEquation>? GetHyperlinkedEquations(DocxParagraph paragraph, CancellationToken token)
    {
        if (paragraph.Hyperlinks.Count == 0 || paragraph.InlineContent is not { } items) return null;
        var linked = new HashSet<DocxEquation>(ReferenceEqualityComparer.Instance);
        int visitedThrough = 0;
        foreach (var link in paragraph.Hyperlinks.Where(link => !link.IsMathContent && link.StartInlineItemIndex is not null && link.EndInlineItemIndex is not null)
            .OrderBy(link => link.StartInlineItemIndex))
        {
            token.ThrowIfCancellationRequested();
            int start = Math.Max(visitedThrough, Math.Clamp(link.StartInlineItemIndex!.Value, 0, items.Count));
            int end = Math.Clamp(link.EndInlineItemIndex!.Value, 0, items.Count);
            for (int index = start; index < end; index++)
            {
                token.ThrowIfCancellationRequested();
                if (items[index] is DocxInlineEquation math) linked.Add(math.Equation);
            }
            visitedThrough = Math.Max(visitedThrough, end);
        }
        return linked;
    }

    public static bool TryGetAutomaticNoteRun(DocxInlineReference reference, [NotNullWhen(true)] out DocxTextRun? run)
    {
        run = reference.DisplayRun;
        return reference.Kind is (DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote) &&
            // A footnote page dependency does not change its source run owner.
            // Numbering resolves labels through complete measured page maps and
            // accepts one stable retry. Endnote page restarts remain unsupported.
            (reference.NoteNumberRestartValue is null or "continuous" or "eachSect" ||
                reference.Kind == DocxRelatedStoryKind.Footnote && reference.NoteNumberRestartValue == "eachPage") &&
            run is { IsAutomaticNoteReferenceMarker: true } && reference.DisplayText is { } label &&
            run.Text == DocxTextRun.ResolveDisplayText(label, run.AllCaps);
    }

    public static bool HasSourceFieldResults(IReadOnlyList<DocxFieldReference> fields,
        IReadOnlyList<DocxTextRun> runs) => fields.All(field =>
            field.CounterReplacedByOuterField || HasStoredFieldResult(field) ||
            field.Kind.IsDynamic() && field.UsesPlaceholder && !field.RendersCachedResult &&
                field.Placeholder == DocxFieldText.Placeholder(field.Kind)) &&
        runs.All(run => run.FieldKind is null || run.FieldKind is { } kind && kind.IsDynamic() &&
            run.Text == DocxFieldText.Placeholder(kind));

    public static bool HasCounterFieldResults(IReadOnlyList<DocxFieldReference> fields,
        IReadOnlyList<DocxTextRun> runs) =>
        fields.All(field => field.Kind.IsDynamic()) && HasSourceFieldResults(fields, runs);

    // A complete stored result may be empty. Its source flags remain empty;
    // instructions without a result boundary retain their separate fallback.
    private static bool HasStoredFieldResult(DocxFieldReference field) => !field.UsesPlaceholder &&
        (field.HasCachedResult && field.RendersCachedResult ||
            !field.HasCachedResult && !field.RendersCachedResult &&
            (field.SourceKind == DocxFieldSourceKind.Simple || field.HasSeparate));

    // Stored results already own their resolved content. Computed page/count
    // placeholders still need their separate dynamic layout path.
    public static bool HasMaterializedFieldResults(IReadOnlyList<DocxFieldReference> fields,
        IReadOnlyList<DocxTextRun> runs) => fields.All(field => field.CounterReplacedByOuterField || HasStoredFieldResult(field)) &&
        runs.All(run => run.FieldKind is null);

    public static bool HasSupportedReferences(IReadOnlyList<DocxInlineReference> references,
        IReadOnlyList<DocxTextRun> runs, CancellationToken token = default)
    {
        if (references.All(reference => reference.Kind == DocxRelatedStoryKind.Comment)) return true;
        var owners = new HashSet<DocxTextRun>(runs, ReferenceEqualityComparer.Instance);
        Dictionary<(int Run, int Offset), DocxTextRun?>? customOwners = null;
        return references.All(reference => reference.Kind == DocxRelatedStoryKind.Comment ||
            TryGetAutomaticNoteRun(reference, out var run) && owners.Contains(run) ||
            reference.CustomMarkText is not null && DocxCustomNoteMarkerOwners.TryGetSourceRun(reference,
                customOwners ??= DocxCustomNoteMarkerOwners.IndexSourceRuns(runs, token), out _));
    }

    public static List<DocxInlineItem> FromPrefix(IReadOnlyList<DocxTextRun> runs,
        IReadOnlyList<DocxInlineImage> images, CancellationToken token,
        IReadOnlyList<DocxInlineTextBox>? boxes = null)
    {
        var items = new List<DocxInlineItem>();
        var textGroups = runs.GroupBy(run => run.SourceRunIndex).ToDictionary(group => group.Key, group => group.ToArray());
        var imageGroups = images.GroupBy(image => image.SourceRunIndex).ToDictionary(group => group.Key, group => group.ToArray());
        var boxGroups = boxes is { Count: > 0 }
            ? boxes.GroupBy(box => box.SourceRunIndex).ToDictionary(group => group.Key, group => group.ToArray()) : null;
        foreach (int source in textGroups.Keys.Concat(imageGroups.Keys).Concat(boxGroups?.Keys ?? Enumerable.Empty<int>()).Distinct().Order())
        {
            token.ThrowIfCancellationRequested();
            AppendRun(items, textGroups.GetValueOrDefault(source) ?? [], imageGroups.GetValueOrDefault(source) ?? [], token,
                boxGroups?.GetValueOrDefault(source));
        }
        return items;
    }

    public static void AppendRun(List<DocxInlineItem> items, IEnumerable<DocxTextRun> runs,
        IEnumerable<DocxInlineImage> images, CancellationToken token,
        IEnumerable<DocxInlineTextBox>? boxes = null)
    {
        var drawings = images.Select(image => (Item: (DocxInlineItem)new DocxInlinePicture(image),
                SourceRun: image.SourceRunIndex, Offset: image.SourceTextOffsetInRun, Order: image.SourceOrderInRun))
            .Concat((boxes ?? []).Select(box => (Item: (DocxInlineItem)new DocxInlineBox(box),
                SourceRun: box.SourceRunIndex, Offset: box.SourceTextOffsetInRun, Order: box.SourceOrderInRun)))
            .OrderBy(item => item.SourceRun).ThenBy(item => item.Offset).ThenBy(item => item.Order).ToArray();
        int drawing = 0;
        foreach (DocxTextRun run in runs)
        {
            token.ThrowIfCancellationRequested();
            if (run.SourceDrawingIndexInRun is not null || run.IsAutomaticNoteReferenceMarker ||
                run.FieldKind is { } kind && kind.IsDynamic())
            {
                // Generated text is not a literal source-text extent. Keep
                // fields and note marks between their surrounding drawings,
                // including equal offsets from empty caches and note references.
                while (drawing < drawings.Length && (drawings[drawing].SourceRun < run.SourceRunIndex ||
                    drawings[drawing].SourceRun == run.SourceRunIndex &&
                    (drawings[drawing].Offset < run.SourceTextOffsetInRun ||
                     drawings[drawing].Offset == run.SourceTextOffsetInRun && drawings[drawing].Order < (run.SourceDrawingIndexInRun ?? 0))))
                {
                    token.ThrowIfCancellationRequested();
                    items.Add(drawings[drawing++].Item);
                }
                items.Add(new DocxInlineText(run, 0, run.Text.Length));
                continue;
            }
            int start = 0;
            while (drawing < drawings.Length && (drawings[drawing].SourceRun < run.SourceRunIndex ||
                drawings[drawing].SourceRun == run.SourceRunIndex && drawings[drawing].Offset < run.SourceTextOffsetInRun + run.Text.Length))
            {
                int end = drawings[drawing].SourceRun < run.SourceRunIndex ? start :
                    Math.Clamp(drawings[drawing].Offset - run.SourceTextOffsetInRun, start, run.Text.Length);
                AppendText(run, start, end);
                items.Add(drawings[drawing++].Item);
                start = end;
            }
            AppendText(run, start, run.Text.Length);
        }
        while (drawing < drawings.Length)
        {
            token.ThrowIfCancellationRequested();
            items.Add(drawings[drawing++].Item);
        }

        void AppendText(DocxTextRun run, int start, int end)
        {
            int textStart = start;
            for (int offset = start; offset < end; offset++)
            {
                if ((offset & 255) == 0) token.ThrowIfCancellationRequested();
                char value = run.Text[offset];
                if (value is not ('\t' or '\n')) continue;
                if (offset > textStart) items.Add(new DocxInlineText(run, textStart, offset - textStart));
                items.Add(value == '\t' ? new DocxInlineTab(run, offset) : new DocxInlineBreak(run, offset));
                textStart = offset + 1;
            }
            if (end > textStart) items.Add(new DocxInlineText(run, textStart, end - textStart));
        }
    }

    public static bool HasVisibleText(IReadOnlyList<DocxInlineItem> items) => items.Any(item =>
        item is DocxInlineText text && !text.Run.EffectiveProperties.Hidden &&
        !text.Run.Text.AsSpan(text.Start, text.Length).IsWhiteSpace());

    public static bool TryGetEquationTextOffset(IReadOnlyList<DocxInlineItem> items, DocxEquation equation,
        out int offset)
    {
        offset = 0;
        foreach (DocxInlineItem item in items)
        {
            if (item is DocxInlineEquation math && ReferenceEquals(math.Equation, equation)) return true;
            offset += item switch { DocxInlineText text => text.Length, DocxInlineTab or DocxInlineBreak => 1, _ => 0 };
        }
        return false;
    }

    internal static bool HasOnlyNonRenderingRevisionMetadata(DocxParagraph paragraph,
        IReadOnlyList<DocxRevisionInfo>? revisions = null, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        var source = revisions ?? paragraph.Revisions;
        if (source.Count == 0) return true;
        if (HasContentRevisionRanges(paragraph) ||
            paragraph.HasDeletedParagraphMark ||
            paragraph.Runs.Any(run => run.Revision is not null || run.Revisions.Count != 0) ||
            paragraph.Images.Any(image => image.Revisions.Count != 0) ||
            paragraph.InlineTextBoxes.Any(box => box.Revisions.Count != 0) ||
            paragraph.ParagraphMarkRun is { } mark && (mark.Revision is not null || mark.Revisions.Count != 0)) return false;
        foreach (var equation in paragraph.Equations)
        {
            token.ThrowIfCancellationRequested();
            // Structural paint retains authored ink. Only actual revised literal
            // sources can make this equation contribute a visible revision band.
            if ((equation.Revision is not null || equation.HasRunRevisions) &&
                (!DocxMathLayout.TryGetRuns(equation, token, out var runs) ||
                 runs.Any(source => source.Run.Text.Text.Length != 0 &&
                    (source.Run.Text.Revision is not null || source.Run.Text.Revisions.Count != 0)))) return false;
        }
        return HasSupportedRunRevisionOwners(source, [], token, nonRenderingRunOwners: paragraph.NonRenderingRunOwners,
            equations: paragraph.Equations);
    }

    public static bool HasSupportedParagraphRevisionOwners(DocxParagraph paragraph, CancellationToken token,
        IReadOnlyList<DocxRevisionInfo>? revisions = null) =>
        HasSupportedRunRevisionOwners(revisions ?? paragraph.Revisions, paragraph.Runs, token,
            paragraph.ParagraphMarkRun, paragraph.Images, paragraph.NonRenderingRunOwners, paragraph.Equations,
            paragraph.ConsumedParagraphMarks, paragraph.PropertyRevision, paragraph.InlineTextBoxes);

    // Reference identity and captured source position establish actual owners.
    // The hint avoids rediscovering unchanged math; it cannot invent ownership.
    internal static bool TryGetEquationRevisionOwners(DocxEquation equation, CancellationToken token,
        out IReadOnlyList<DocxRevisionInfo> owners)
    {
        owners = [];
        token.ThrowIfCancellationRequested();
        if (equation.Revision is null && !equation.HasRunRevisions) return true;
        if (equation.SourceRunIndex < 0) return false;
        var actual = new List<DocxRevisionInfo>();
        var seen = new HashSet<DocxRevisionInfo>(ReferenceEqualityComparer.Instance);
        if (DocxMathLayout.TryGetRuns(equation, token, out var runs))
        {
            var controls = DocxMathLayout.GetControlSources(equation, token);
            if (runs.Count == 0 && controls.Count == 0) return false;
            foreach (var control in controls)
            {
                token.ThrowIfCancellationRequested();
                if (control.ControlText is { } source)
                { if (!AddOwner(source)) return false; }
                else if (runs.Count == 0) return false;
            }
            foreach (var source in runs)
            {
                token.ThrowIfCancellationRequested();
                if (!AddOwner(source.Run.Text)) return false;
            }
        }
        else
        {
            // An omitted equation must not invalidate independently supported
            // siblings. Validate its actual retained sources without painting it;
            // an empty literal alone still cannot establish revision ownership.
            bool hasActualSource = false;
            foreach (var node in DocxMathLayout.EnumerateRetainedSources(equation.Content, token))
            {
                if (node is DocxMathRun literal)
                {
                    bool hasText = literal.Text.Text.Length != 0;
                    if (!AddOwner(literal.Text, hasText)) return false;
                    hasActualSource |= hasText;
                }
                else if (node is IDocxMathControl { ControlText: { } source })
                {
                    if (!AddOwner(source)) return false;
                    hasActualSource = true;
                }
            }
            if (!hasActualSource) return false;
        }
        if (equation.Revision is { } primary && !seen.Contains(primary)) return false;
        owners = actual;
        return true;

        bool AddOwner(DocxTextRun run, bool countsAsOwner = true)
        {
            token.ThrowIfCancellationRequested();
            if (run.SourceRunIndex != equation.SourceRunIndex ||
                equation.Revision is { } wrapper && !ReferenceEquals(run.Revision, wrapper)) return false;
            if (run.Revision is not { } revision) return run.Revisions.Count == 0;
            bool hasInnerMoveOwner = equation.Revision is null &&
                revision.Kind is DocxRevisionKind.MoveFrom or DocxRevisionKind.MoveTo;
            if ((!hasInnerMoveOwner && revision.Kind is not (DocxRevisionKind.Insertion or DocxRevisionKind.Deletion)) ||
                run.Revisions.Count == 0 || run.Revisions.Any(owner => !ReferenceEquals(owner, revision))) return false;
            if (countsAsOwner && seen.Add(revision)) actual.Add(revision);
            return true;
        }
    }

    public static bool HasSupportedRunRevisionOwners(IReadOnlyList<DocxRevisionInfo> revisions,
        IReadOnlyList<DocxTextRun> runs, CancellationToken token, DocxTextRun? paragraphMark = null, IReadOnlyList<DocxInlineImage>? images = null,
        IReadOnlyList<DocxNonRenderingRunOwner>? nonRenderingRunOwners = null, IReadOnlyList<DocxEquation>? equations = null,
        IReadOnlyList<DocxTextRun>? consumedParagraphMarks = null, DocxRevisionInfo? paragraphPropertyRevision = null,
        IReadOnlyList<DocxInlineTextBox>? inlineTextBoxes = null)
    {
        HashSet<DocxRevisionInfo>? equationOwners = null;
        if (equations is not null)
            foreach (var equation in equations)
            {
                if (!TryGetEquationRevisionOwners(equation, token, out var owners)) return false;
                if (owners.Count != 0) (equationOwners ??= new(ReferenceEqualityComparer.Instance)).UnionWith(owners);
            }
        if (revisions.Count == 0)
        {
            if (inlineTextBoxes is not null)
                foreach (var box in inlineTextBoxes)
                {
                    token.ThrowIfCancellationRequested();
                    if (box.Revisions.Count != 0) return false;
                }
            return true;
        }
        var remaining = new HashSet<DocxRevisionInfo>(ReferenceEqualityComparer.Instance);
        foreach (var revision in revisions)
        {
            token.ThrowIfCancellationRequested();
            // Paragraph properties are resolved by the reader, independently of
            // inline content. Only their actual unique source owner qualifies.
            if (revision.Kind == DocxRevisionKind.ParagraphPropertiesChange)
            {
                if (!ReferenceEquals(revision, paragraphPropertyRevision) ||
                    revision.SourceElement != "pPrChange" || revision.PropertyChangeFamily != DocxRevisionPropertyFamily.Paragraph)
                    return false;
                continue;
            }
            bool hasEquationMoveOwner = revision.Kind is DocxRevisionKind.MoveFrom or DocxRevisionKind.MoveTo &&
                equationOwners?.Contains(revision) == true;
            if (!revision.IsPairedInlineMove && !hasEquationMoveOwner &&
                revision.Kind is not (DocxRevisionKind.Insertion or DocxRevisionKind.Deletion or DocxRevisionKind.RunPropertiesChange)) return false;
            remaining.Add(revision);
        }
        // A resolved drawing owns its actual visible revision references. Validate
        // before other sources consume a shared wrapper; value-equal or
        // unlisted metadata and other box revision kinds retain their fallback.
        if (inlineTextBoxes is not null)
            foreach (var box in inlineTextBoxes)
                foreach (var revision in box.Revisions)
                {
                    token.ThrowIfCancellationRequested();
                    if (box.SourceRunIndex < 0 || revision.Kind is not (DocxRevisionKind.Insertion or DocxRevisionKind.Deletion) ||
                        !remaining.Contains(revision)) return false;
                }
        // Resolved text owns its inserted/deleted content and run formatting.
        // Formatting balloons consume the same run's metadata independently of
        // equation measurement. Paragraph marks have separate source owners below;
        // unowned and unsupported metadata retain their fallbacks.
        // Resolve actual source ownership in linear work.
        foreach (var run in runs)
        {
            token.ThrowIfCancellationRequested();
            if (run.Text.Length == 0) continue;
            if (run.Revision is { } revision) remaining.Remove(revision);
            foreach (var item in run.Revisions)
            { token.ThrowIfCancellationRequested(); remaining.Remove(item); }
        }
        if (nonRenderingRunOwners is not null)
            foreach (var owner in nonRenderingRunOwners)
            {
                token.ThrowIfCancellationRequested();
                if (owner.SourceRunIndex < 0) continue;
                foreach (var item in owner.Revisions)
                { token.ThrowIfCancellationRequested(); remaining.Remove(item); }
            }
        // A placed picture can own deleted or paired moved content without
        // emitting text. Insertions need the authored run style for Review ink.
        // The remaining set binds the picture to the actual revision reference.
        if (images is not null)
            foreach (var image in images)
            {
                token.ThrowIfCancellationRequested();
                if (image.SourceRunIndex < 0) continue;
                foreach (var revision in image.Revisions)
                {
                    token.ThrowIfCancellationRequested();
                    if (revision.Kind == DocxRevisionKind.Deletion || revision.IsPairedInlineMove ||
                        revision.Kind == DocxRevisionKind.Insertion &&
                        image.SourceRunStyle is { } owner && owner.SourceRunIndex == image.SourceRunIndex &&
                        (ReferenceEquals(owner.Revision, revision) || owner.Revisions.Any(item => ReferenceEquals(item, revision))))
                        remaining.Remove(revision);
                }
            }
        if (inlineTextBoxes is not null)
            foreach (var box in inlineTextBoxes)
                foreach (var revision in box.Revisions)
                { token.ThrowIfCancellationRequested(); remaining.Remove(revision); }
        if (equationOwners is not null)
            foreach (var owner in equationOwners)
            { token.ThrowIfCancellationRequested(); remaining.Remove(owner); }
        // A mark revision belongs to the paragraph boundary, not its inline math.
        // Active and consumed marks own their unique formatting snapshot; joining
        // remains a separate reader decision for the selected view.
        if (paragraphMark is not null)
            ConsumeMarkRevisions(paragraphMark);
        if (consumedParagraphMarks is not null)
            foreach (var mark in consumedParagraphMarks)
                if (!ConsumeMarkRevisions(mark)) return false;
        return remaining.Count == 0;

        bool ConsumeMarkRevisions(DocxTextRun mark)
        {
            token.ThrowIfCancellationRequested();
            if (mark.SourceRunIndex != -1 || !string.IsNullOrWhiteSpace(mark.Text)) return false;
            bool knownFormatting = TryGetParagraphMarkFormattingRevision(mark.Revisions, token, out var formatting);
            foreach (var revision in mark.Revisions)
            {
                token.ThrowIfCancellationRequested();
                if (revision.PropertyChangeFamily is null &&
                    (revision is { Kind: DocxRevisionKind.Deletion, SourceElement: "del" } or
                        { Kind: DocxRevisionKind.Insertion, SourceElement: "ins" }))
                    remaining.Remove(revision);
            }
            if (knownFormatting && formatting is not null)
                remaining.Remove(formatting);
            return true;
        }
    }

    // Zero or one actual run-property snapshot can accompany a mark operation.
    // Inline ownership and numbering use the same ambiguity/family rule.
    internal static bool TryGetParagraphMarkFormattingRevision(IReadOnlyList<DocxRevisionInfo> revisions,
        CancellationToken token, out DocxRevisionInfo? formatting)
    {
        formatting = null;
        foreach (var revision in revisions)
        {
            token.ThrowIfCancellationRequested();
            if (revision.Kind != DocxRevisionKind.RunPropertiesChange) continue;
            if (formatting is not null || revision.SourceElement != "rPrChange" ||
                revision.PropertyChangeFamily != DocxRevisionPropertyFamily.Run) return false;
            formatting = revision;
        }
        return true;
    }
}
