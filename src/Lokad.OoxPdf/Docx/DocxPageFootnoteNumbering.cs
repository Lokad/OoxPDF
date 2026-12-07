using System.Globalization;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Docx;

internal enum DocxFootnoteOwnerScope { SingleReferenceParagraphs, AllSourceReferences }

internal static class DocxPageFootnoteNumbering
{
    internal static bool IsEligibleDocument(DocxDocument document, bool includeContinuousRestart = false)
    {
        return DocxPlainBodyFrame.IsEligible(document) &&
            HasEligibleNoteSettings(document, includeContinuousRestart) &&
            document.RelatedStories.All(IsPlainFootnoteStory);
    }

    // Numbering owns measured marker/note pages. Font and leading purposes keep
    // their existing plain-body admission through IsEligibleDocument above.
    private static bool HasSupportedNumberingSource(DocxDocument document, CancellationToken token) =>
        // Check the content of normal footnotes when their physical owners are known.
        document.RelatedStories.All(story => story.Kind != DocxRelatedStoryKind.Footnote ||
            story.IsNormalStoryType || IsPlainFootnoteStory(story)) &&
        document.BodyElements.Count != 0 && HasNumberingSourceElements(document.BodyElements, token, body: true) &&
        DocxBlockTraversal.EnumerateBodyParagraphs(document).All(paragraph => DocxPlainBodyFrame.IsPlainParagraph(paragraph) ||
            paragraph.InlineContent is not null && DocxInlineContent.HasSupportedSourceOwner(paragraph, token: token));

    private static bool HasNumberingSourceElements(IReadOnlyList<DocxBodyElement> elements, CancellationToken token,
        bool body = false)
    {
        foreach (var element in elements)
        {
            token.ThrowIfCancellationRequested();
            if (element is DocxParagraphElement paragraph)
            {
                if (!DocxInlineContent.HasOnlyNonRenderingRevisionMetadata(paragraph.Paragraph, element.Revisions)) return false;
            }
            else if (element is DocxTableElement table)
            {
                if (element.Revisions.Count != 0 || table.Table.Revisions.Count != 0) return false;
                foreach (var row in table.Table.Rows)
                {
                    token.ThrowIfCancellationRequested();
                    if (row.Revisions.Count != 0) return false;
                    foreach (var cell in row.Cells)
                    {
                        token.ThrowIfCancellationRequested();
                        if (cell.Revisions.Count != 0 || !HasNumberingSourceElements(DocxTableCellContent.GetBodyElements(cell), token)) return false;
                    }
                }
            }
            else if (element is DocxSectionBreakElement section && body)
            {
                if (!StartsOnNextPage(section)) return false;
            }
            else if (element is not (DocxPageBreakElement or DocxImplicitParagraphElement) || element.Revisions.Count != 0) return false;
        }
        return true;
    }

    private static bool HasEligibleNoteSettings(DocxDocument document, bool includeContinuousRestart)
    {
        return document.FinalSectionBreak is { } section && document.Settings.FootnoteReferenceSettings.HasKnownNumberRestart &&
            HasEligibleNoteSettings(section.PageSettings.FootnoteReferenceSettings, includeContinuousRestart);
    }

    private static bool HasEligibleNoteSettings(DocxNoteReferenceSettings settings, bool includeContinuousRestart) =>
        (settings.NumberRestartValue == "eachPage" || includeContinuousRestart &&
                settings.NumberRestartValue is "continuous" or "eachSect") &&
            settings.EffectiveNumberFormat is null or "decimal" or "decimalZero" &&
            (settings.NumberStartValue is null || settings.HasSupportedNumberStart) &&
            settings.PlacesSectionFootnotesAtPageBottom;

    private static bool StartsOnNextPage(DocxSectionBreakElement section) =>
        section is { TypeValue: null or DocxSectionBreakType.NextPage, Revisions.Count: 0 };

    private static List<(int Start, int End, DocxNoteReferenceSettings Settings)> FindNumberingSections(
        DocxDocument source, CancellationToken token)
    {
        var sections = new List<(int Start, int End, DocxNoteReferenceSettings Settings)>();
        var elements = source.BodyElements;
        int start = 0;
        for (int end = 0; end < elements.Count; end++)
        {
            token.ThrowIfCancellationRequested();
            if (elements[end] is not DocxSectionBreakElement section) continue;
            // The closing section event follows its carrier paragraph.
            AddSection(end, section);
            start = end + 1;
        }
        var final = source.FinalSectionBreak!;
        // A terminal section's type controls how it starts after the last
        // internal boundary. Shared physical pages need a separate policy.
        if (start != 0 && !StartsOnNextPage(final)) return [];
        AddSection(elements.Count, final);
        return sections;

        void AddSection(int end, DocxSectionBreakElement section)
        {
            var settings = section.PageSettings.FootnoteReferenceSettings;
            if (end > start && HasEligibleNoteSettings(settings, includeContinuousRestart: false))
                sections.Add((start, end, settings));
        }
    }

    private static IEnumerable<DocxBodyElement> EnumerateSectionBody(IReadOnlyList<DocxBodyElement> elements, int start, int end)
    {
        for (int index = start; index < end; index++)
            yield return elements[index];
    }

    private static bool IsPlainFootnoteStory(DocxRelatedStory story) =>
        story.Kind == DocxRelatedStoryKind.Footnote && story.FloatingDrawings.Count == 0 && story.Tables.Count == 0 &&
        story.Paragraphs.All(DocxPlainBodyFrame.IsPlainParagraph);

    internal static bool TryCreateDocument(DocxDocument source, DocxLayout layout,
        out DocxDocument numbered, out IReadOnlyDictionary<string, int> referencePages, bool allowWrappedBody = false,
        DocxWrappedCalibriPolicy calibriPolicy = DocxWrappedCalibriPolicy.NormalizedNominal,
        DocxFootnoteOwnerScope ownerScope = DocxFootnoteOwnerScope.SingleReferenceParagraphs,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        numbered = source;
        referencePages = new Dictionary<string, int>();
        if (!DocxPlainBodyFrame.HasKnownBodyFrame(source) || !source.Settings.FootnoteReferenceSettings.HasKnownNumberRestart ||
            !source.RelatedStories.Any(story => story.Kind == DocxRelatedStoryKind.Footnote && story.IsNormalStoryType)) return false;
        var sections = FindNumberingSections(source, cancellationToken);
        if (sections.Count == 0 || !HasSupportedNumberingSource(source, cancellationToken) ||
            !TryMapReferencePages(source, layout, out var pages, allowWrappedBody,
            calibriPolicy: calibriPolicy, ownerScope: ownerScope, forNumbering: true, cancellationToken: cancellationToken)) return false;
        var labels = new Dictionary<string, (string Before, string After)>(StringComparer.Ordinal);
        var replacements = new Dictionary<DocxParagraph, DocxParagraph>(ReferenceEqualityComparer.Instance);
        foreach (var (start, end, settings) in sections)
        {
            var counts = new Dictionary<int, int>();
            foreach (var paragraph in DocxBlockTraversal.EnumerateBodyParagraphs(EnumerateSectionBody(source.BodyElements, start, end)))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!paragraph.InlineReferences.Any(IsFootnoteReference)) continue;
                var runLabels = new Dictionary<DocxTextRun, string>(ReferenceEqualityComparer.Instance);
                var references = new List<DocxInlineReference>();
                foreach (var reference in paragraph.InlineReferences)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    // A custom glyph owns a page and destination without
                    // consuming an automatic counter value.
                    if (!IsFootnoteReference(reference) || reference.CustomMarkText is not null)
                    {
                        references.Add(reference);
                        continue;
                    }
                    int page = pages[reference.Id!];
                    counts.TryGetValue(page, out int count);
                    int value = checked((settings.NumberStart ?? 1) + count);
                    counts[page] = count + 1;
                    string label = value.ToString(settings.EffectiveNumberFormat == "decimalZero" ? "D2" : "D", CultureInfo.InvariantCulture);
                    runLabels.Add(reference.DisplayRun!, label);
                    references.Add(reference with { DisplayText = label });
                    labels.Add(reference.Id!, (reference.DisplayText!, label));
                }
                // Only the owned generated marker changes. Several markers can
                // share an XML run; authored text keeps its original identity.
                if (!TryReplaceMarkerRuns(paragraph, runLabels, references, out var replacement)) return false;
                replacements.Add(paragraph, replacement);
            }
        }
        // Complete ownership was validated, but unchanged labels need neither
        // a replacement document nor the coordinator's font/layout retry.
        if (labels.Values.All(label => label.Before == label.After)) return false;
        foreach (var story in source.RelatedStories)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (story.Kind != DocxRelatedStoryKind.Footnote || !story.IsNormalStoryType) continue;
            if (story.Id is null) return false;
            // Complete mapping already validated custom source/target glyphs.
            // Only automatic stories appear in the replacement-label map.
            if (!labels.TryGetValue(story.Id, out var label)) continue;
            if (story.Paragraphs.Count != 1 || story.Paragraphs[0].Runs.Count == 0 ||
                story.Paragraphs[0].Runs[0] is not { IsAutomaticNoteStoryMarker: true } marker ||
                marker.Text != label.Before) return false;
            var p = story.Paragraphs[0];
            replacements.Add(p, p with { Runs = [p.Runs[0] with { Text = label.After }, .. p.Runs.Skip(1)] });
        }
        var publication = new DocxParagraphReplacements(replacements, cancellationToken);
        numbered = publication.Replace(source);
        referencePages = pages;
        return true;
    }

    private static bool IsFootnoteReference(DocxInlineReference reference) => reference.Kind == DocxRelatedStoryKind.Footnote;

    private static bool TryReplaceMarkerRuns(DocxParagraph paragraph, IReadOnlyDictionary<DocxTextRun, string> labels,
        IReadOnlyList<DocxInlineReference> references, out DocxParagraph replacement)
    {
        replacement = paragraph;
        var changed = new Dictionary<DocxTextRun, DocxTextRun>(ReferenceEqualityComparer.Instance);
        var runs = paragraph.Runs.Select(run =>
        {
            if (!labels.TryGetValue(run, out string? label) || run.Text == label) return run;
            var updated = run with { Text = label };
            changed.Add(run, updated);
            return updated;
        }).ToArray();
        if (changed.Count == 0) return true;
        List<DocxInlineItem>? items = paragraph.InlineContent is null ? null : [];
        if (items is not null)
            foreach (var item in paragraph.InlineContent!)
            {
                if (item is DocxInlineText text && changed.TryGetValue(text.Run, out var updated))
                {
                    // The complete measured marker owns one generated run.
                    // A partial source slice retains the original numbering.
                    if (text.Start != 0 || text.Length != text.Run.Text.Length) return false;
                    items.Add(text with { Run = updated, Length = updated.Text.Length });
                }
                else items.Add(item);
            }
        replacement = paragraph with {
            Runs = runs,
            InlineReferences = references.Select(reference => reference.DisplayRun is { } run &&
                changed.TryGetValue(run, out var updated) ? reference with { DisplayRun = updated } : reference).ToArray(),
            InlineContent = items?.ToArray(),
        };
        return true;
    }

    internal static bool HasStablePages(DocxDocument numbered, DocxLayout layout,
        IReadOnlyDictionary<string, int> originalPages, bool allowWrappedBody = false, DocxWrappedCalibriPolicy calibriPolicy = DocxWrappedCalibriPolicy.NormalizedNominal,
        DocxFootnoteOwnerScope ownerScope = DocxFootnoteOwnerScope.SingleReferenceParagraphs) =>
        TryMapReferencePages(numbered, layout, out var actual, allowWrappedBody,
            calibriPolicy: calibriPolicy, ownerScope: ownerScope) && HaveSameReferencePages(actual, originalPages);

    internal static bool HasStableNumberingPages(DocxDocument numbered, DocxLayout layout,
        IReadOnlyDictionary<string, int> originalPages, bool allowWrappedBody = false,
        DocxWrappedCalibriPolicy calibriPolicy = DocxWrappedCalibriPolicy.NormalizedNominal,
        DocxFootnoteOwnerScope ownerScope = DocxFootnoteOwnerScope.SingleReferenceParagraphs,
        CancellationToken cancellationToken = default) =>
        TryMapReferencePages(numbered, layout, out var actual, allowWrappedBody,
            calibriPolicy: calibriPolicy, ownerScope: ownerScope, forNumbering: true, cancellationToken: cancellationToken) &&
        HaveSameReferencePages(actual, originalPages);

    private static bool HaveSameReferencePages(IReadOnlyDictionary<string, int> actual,
        IReadOnlyDictionary<string, int> original) => actual.Count == original.Count &&
        actual.All(page => original.TryGetValue(page.Key, out int before) && before == page.Value);

    internal static bool HasCompleteNoteOwners(DocxDocument document, DocxLayout layout) =>
        TryMapReferencePages(document, layout, out _);

    // Layout and font adjustments need complete source ownership even when
    // numbering itself would leave every label unchanged. Do not clone a
    // numbered document merely to answer this independent question.
    internal static bool TryGetReferencePages(DocxDocument document, DocxLayout layout,
        out IReadOnlyDictionary<string, int> pages)
    {
        pages = new Dictionary<string, int>();
        if (!IsEligibleDocument(document) || !TryMapReferencePages(document, layout, out var mapped)) return false;
        var labels = document.Paragraphs.SelectMany(p => p.InlineReferences)
            .ToDictionary(reference => reference.Id!, reference => reference.DisplayText!, StringComparer.Ordinal);
        foreach (var story in document.RelatedStories.Where(story => story.IsNormalStoryType))
            if (story.Id is null || !labels.TryGetValue(story.Id, out var label) || story.Paragraphs.Count != 1 ||
                story.Paragraphs[0].Runs.Count == 0 || story.Paragraphs[0].Runs[0].Text != label) return false;
        pages = mapped;
        return true;
    }

    internal static bool HasCompleteWrappedNoteOwners(DocxDocument document, DocxLayout layout) =>
        IsEligibleDocument(document) &&
        DocxWrappedFootnoteFrame.IsEligible(document, DocxWrappedCalibriPolicy.NormalizedThresholds) &&
        TryMapReferencePages(document, layout, out _, allowWrappedBody: true,
            calibriPolicy: DocxWrappedCalibriPolicy.NormalizedThresholds);

    internal static bool HasStableCompleteNoteOwners(DocxDocument document, DocxLayout before, DocxLayout after) =>
        before.Pages.Count == after.Pages.Count && TryMapReferencePages(document, before, out var pages) &&
        HasStablePages(document, after, pages);

    private static bool TryMapReferencePages(DocxDocument document, DocxLayout layout, out Dictionary<string, int> pages,
        bool allowWrappedBody = false, DocxWrappedCalibriPolicy calibriPolicy = DocxWrappedCalibriPolicy.NormalizedNominal,
        DocxFootnoteOwnerScope ownerScope = DocxFootnoteOwnerScope.SingleReferenceParagraphs,
        bool forNumbering = false, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        pages = new(StringComparer.Ordinal);
        var linesByParagraph = new Dictionary<DocxParagraph, List<(int Page, DocxTextLineLayout Line, DocxTableCellClipSnapshot? Clip)>>(ReferenceEqualityComparer.Instance);
        var notes = new Dictionary<string, List<(int Page, DocxPlacedRelatedStoryLayout Note)>>(StringComparer.Ordinal);
        for (int i = 0; i < layout.Pages.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var page = layout.Pages[i];
            // Static paint does not own body note counters. Numbering uses the
            // complete marker/note page map below; font purposes retain their
            // separately qualified static-free frame.
            if (page.ColumnFrames.Count > 1 || !forNumbering &&
                (page.StaticTextLines.Count != 0 || page.StaticInlineImages.Count != 0 ||
                 page.StaticTableRows.Count != 0 || page.StaticInlineTextBoxes.Count != 0)) return false;
            // Repeated headings paint the original marker and retain its target.
            // Only the source placement can own a new page's counter.
            var owners = forNumbering ? DocxTableCellClipGeometry.EnumerateBodyLines(
                    page.Items.Where(static item => item is not DocxTableRowLayout { IsRepeatedHeader: true }), cancellationToken)
                : page.Items.OfType<DocxTextLineLayout>().Select(line => (Line: line, Clip: (DocxTableCellClipSnapshot?)null));
            foreach (var owner in owners)
            {
                var line = owner.Line;
                if (line.SourceParagraph is not { } p) continue;
                // A run page break can emit a spacing row owned by the preceding
                // paragraph. Keep that row in the layout, but do not count it as
                // another text line containing the paragraph's note reference.
                if (line.Segments.Count > 0 &&
                    line.Segments.All(s => s.Role == DocxTextSegmentRole.BreakSpill)) continue;
                if (!linesByParagraph.TryGetValue(p, out var lines)) linesByParagraph.Add(p, lines = []);
                lines.Add((i + 1, line, owner.Clip));
            }
            foreach (var note in page.PlacedRelatedStories.Where(n => n.StoryLayout.Story.IsNormalStoryType))
            {
                var story = note.StoryLayout.Story;
                if (forNumbering && story.Kind != DocxRelatedStoryKind.Footnote) continue;
                if (story.Kind != DocxRelatedStoryKind.Footnote || story.Id is not { } id ||
                    forNumbering && !IsPlainFootnoteStory(story)) return false;
                if (!notes.TryGetValue(id, out var places)) notes.Add(id, places = []);
                places.Add((i + 1, note));
            }
        }
        bool? wrappedBodyEligible = null;
        IEnumerable<DocxParagraph> sourceParagraphs = forNumbering ? DocxBlockTraversal.EnumerateBodyParagraphs(document) : document.Paragraphs;
        foreach (var p in sourceParagraphs.Where(p => p.InlineReferences.Count != 0))
        {
            cancellationToken.ThrowIfCancellationRequested();
            int referenceCount = forNumbering ? p.InlineReferences.Count(IsFootnoteReference) : p.InlineReferences.Count;
            if (referenceCount == 0) continue;
            if ((ownerScope != DocxFootnoteOwnerScope.AllSourceReferences && referenceCount != 1) ||
                !linesByParagraph.TryGetValue(p, out var lines) || lines.Count == 0) return false;
            bool wrapped = lines.Count != 1;
            // Numbering can use complete measured marker/note ownership below.
            // Paragraph page boundaries do not change marker ownership. Font
            // adjustment purposes keep their separately qualified frames.
            if (wrapped && (!allowWrappedBody || ownerScope != DocxFootnoteOwnerScope.AllSourceReferences &&
                (wrappedBodyEligible ??= DocxWrappedFootnoteFrame.IsEligible(document, calibriPolicy, ownerScope)) != true ||
                !forNumbering && lines.Any(l => l.Page != lines[0].Page))) return false;
            // Index source runs and actual text segments once per paragraph.
            // Numbering can own every marker; layout/kerning purposes retain
            // their independently qualified single-reference paragraph scope.
            var markerRuns = new HashSet<DocxTextRun>(p.Runs, ReferenceEqualityComparer.Instance);
            var markerLines = lines.SelectMany(l => l.Line.Segments.Where(s => s.Role == DocxTextSegmentRole.Text)
                .Select(s => (l.Page, Segment: s, l.Clip)))
                .GroupBy(l => (l.Segment.SourceTextRunIndex, l.Segment.SourceTextOffsetInRun))
                .ToDictionary(g => g.Key, g => g.ToArray());
            var ownedRuns = new HashSet<DocxTextRun>(ReferenceEqualityComparer.Instance);
            Dictionary<(int Run, int Offset), DocxTextRun?>? customRuns = null;
            foreach (var reference in p.InlineReferences)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (forNumbering && !IsFootnoteReference(reference)) continue;
                if (!IsFootnoteReference(reference) || string.IsNullOrEmpty(reference.Id) ||
                    reference.Revision is not null || reference.Revisions.Count != 0) return false;
                bool custom = reference.CustomMarkText is not null;
                DocxTextRun? marker;
                if (custom)
                {
                    if (!forNumbering || reference.DisplayText is not null ||
                        !DocxCustomNoteMarkerOwners.TryGetSourceRun(reference,
                            customRuns ??= DocxCustomNoteMarkerOwners.IndexSourceRuns(p.Runs, cancellationToken), out marker)) return false;
                }
                else if (string.IsNullOrEmpty(reference.DisplayText) || !reference.DisplayText.All(char.IsAsciiDigit) ||
                    !string.IsNullOrEmpty(reference.CustomMarkFollowsValue) && !OoxBoolean.IsOff(reference.CustomMarkFollowsValue) ||
                    !DocxInlineContent.TryGetAutomaticNoteRun(reference, out marker) || !markerRuns.Contains(marker) ||
                    marker.SourceRunIndex != reference.SourceRunIndex || marker.SourceTextOffsetInRun != reference.TextOffsetInRun) return false;
                if (!ownedRuns.Add(marker)) return false;
                bool completeSegmentOwner = custom || wrapped || ownerScope == DocxFootnoteOwnerScope.AllSourceReferences;
                markerLines.TryGetValue((reference.SourceRunIndex, reference.TextOffsetInRun), out var ownedLines);
                int matches = 0, measuredPage = 0;
                if (ownedLines is not null)
                    foreach (var owned in ownedLines)
                        if (ReferenceEquals(owned.Segment.StyleRun, marker) &&
                            DocxTableCellClipGeometry.ContainsSegment(owned.Clip, owned.Segment) &&
                            (custom ? owned.Segment.Text.StartsWith(reference.CustomMarkText!, StringComparison.Ordinal) &&
                                !owned.Segment.StyleRun.EffectiveProperties.Hidden
                            : owned.Segment.Text == reference.DisplayText))
                        { matches++; measuredPage = owned.Page; }
                if (completeSegmentOwner && matches != 1) return false;
                int ownerPage = completeSegmentOwner ? measuredPage : lines[0].Page;
                if (!notes.TryGetValue(reference.Id, out var places) || places.Count != 1 || places[0].Page != ownerPage ||
                    places[0].Note.ContentTopOffset != 0d || places[0].Note.TextLines.Count != 1 ||
                    places[0].Note.StoryLayout.TextLines.Count != 1 || !pages.TryAdd(reference.Id, ownerPage)) return false;
                if (custom && (!DocxCustomNoteMarkerOwners.TryGetTargetRun(places[0].Note.StoryLayout.Story,
                        reference.CustomMarkText!, out var target) ||
                    !places[0].Note.TextLines[0].Segments.Any(segment =>
                        segment.SourceTextRunIndex == target.SourceRunIndex && segment.SourceTextOffsetInRun == 0 &&
                        segment.Text.StartsWith(reference.CustomMarkText!, StringComparison.Ordinal) &&
                        !segment.StyleRun.EffectiveProperties.Hidden))) return false;
            }
        }
        if (pages.Count == 0 || pages.Count != notes.Count) return false;
        if (!forNumbering) return pages.Count == document.RelatedStories.Count(s => s.IsNormalStoryType);

        // Numbering follows the complete placed references. The reader also
        // retains inactive definitions, which cannot consume a page counter.
        // Each stored normal ID must still be valid and unambiguous.
        var definedIds = new HashSet<string>(StringComparer.Ordinal);
        int activeDefinitions = 0;
        foreach (var story in document.RelatedStories)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (story.Kind != DocxRelatedStoryKind.Footnote || !story.IsNormalStoryType) continue;
            if (string.IsNullOrEmpty(story.Id) || !definedIds.Add(story.Id)) return false;
            if (pages.ContainsKey(story.Id)) activeDefinitions++;
        }
        return activeDefinitions == pages.Count;
    }

    internal static bool TryGetWrappedCalibriPages(DocxDocument document, DocxLayout layout,
        out IReadOnlyDictionary<string, int> pages, DocxWrappedCalibriPolicy policy,
        DocxFootnoteOwnerScope ownerScope = DocxFootnoteOwnerScope.SingleReferenceParagraphs)
    {
        pages = new Dictionary<string, int>();
        string? family = document.Paragraphs.SelectMany(p => p.Runs).FirstOrDefault(r => r.Text.Length != 0)?.FontFamily;
        if (!string.Equals(family, "Calibri", StringComparison.OrdinalIgnoreCase) ||
            !IsEligibleDocument(document) || DocxPlainBodyFrame.HasSingleLineParagraphs(layout) ||
            !DocxWrappedFootnoteFrame.IsEligible(document, policy, ownerScope) ||
            !TryMapReferencePages(document, layout, out var mapped, allowWrappedBody: true, calibriPolicy: policy, ownerScope: ownerScope)) return false;
        pages = mapped;
        return true;
    }
}
