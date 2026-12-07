namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private sealed record DocxTableNoteFragmentPlan(double FirstHeight, IReadOnlyList<double> PageHeights,
        IReadOnlyList<double> SeparatorHeights, IReadOnlyDictionary<DocxInlineReference, int> Owners,
        bool UsesRegisteredSeparatorPitch)
    {
        public DocxFootnoteHeadReservation[] GetReservations(int fragment) =>
            Owners.Where(pair => pair.Value == fragment)
                .Select(pair => new DocxFootnoteHeadReservation(pair.Key, SeparatorHeights[fragment], UsesRegisteredSeparatorPitch)).ToArray();
    }

    // Index complete, placement-independent heads once. A bounded refinement
    // consumes measured source lines; unknown or continued owners keep the
    // existing conservative capacity. This state belongs to one table layout.
    private sealed class DocxTableNoteAdmission
    {
        private readonly InFlightRelatedStory[] notes;
        private readonly double? registeredSeparatorPitch;
        private readonly Dictionary<DocxParagraph, Dictionary<int, List<InFlightRelatedStory>>> bySource =
            new(ReferenceEqualityComparer.Instance);
        private readonly Dictionary<DocxTableRow, int> rowIndices = new(ReferenceEqualityComparer.Instance);
        private readonly Dictionary<DocxParagraph, int> sourceRows = new(ReferenceEqualityComparer.Instance);

        private DocxTableNoteAdmission(InFlightRelatedStory[] notes, double? registeredSeparatorPitch, CancellationToken token)
        {
            this.notes = notes;
            this.registeredSeparatorPitch = registeredSeparatorPitch;
            foreach (var note in notes)
            {
                token.ThrowIfCancellationRequested();
                var location = note.Location;
                if (!bySource.TryGetValue(location.SourceParagraph, out var runs))
                    bySource.Add(location.SourceParagraph, runs = []);
                if (!runs.TryGetValue(location.Reference.SourceRunIndex, out var references))
                    runs.Add(location.Reference.SourceRunIndex, references = []);
                references.Add(note);
            }
        }

        internal static DocxTableNoteAdmission? TryCreate(int sourceBlock, DocxTable table,
            IEnumerable<InFlightRelatedStory> pending, IReadOnlyList<DocxInlineReferenceLocation>? locations,
            bool useRegisteredSeparatorPitch, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var notes = pending.ToArray();
            if (notes.Length == 0 || locations is null || !TryCompleteFootnoteReserve(notes, out _)) return null;
            var ids = new HashSet<string>(StringComparer.Ordinal);
            foreach (var location in locations.Where(location => location.Reference.Kind == DocxRelatedStoryKind.Footnote))
            {
                token.ThrowIfCancellationRequested();
                if (location.Reference.Id is not { } id || !ids.Add(id)) return null;
            }
            if (ids.Count != notes.Length) return null;
            foreach (var note in notes)
            {
                token.ThrowIfCancellationRequested();
                if (note.SourceBlockIndex != sourceBlock || note.Location.Reference.SourceRunIndex < 0 ||
                    note.Location.Reference.TextOffsetInRun < 0 ||
                    (DocxFieldText.GetDependencies(note.StoryLayout.Story.BodyElements, token) & DocxCounterDependencies.PageNumber) != 0)
                    return null;
            }
            double? pitch = useRegisteredSeparatorPitch ? ResolveRegisteredSeparatorPitch(notes, token) : null;
            var admission = new DocxTableNoteAdmission(notes, pitch, token);
            for (int index = 0; index < table.Rows.Count; index++)
            {
                token.ThrowIfCancellationRequested();
                var row = table.Rows[index];
                if (!admission.rowIndices.TryAdd(row, index)) return null;
                foreach (var cell in row.Cells)
                foreach (var paragraph in DocxBlockTraversal.EnumerateDirectParagraphs(DocxTableCellContent.GetBodyElements(cell)))
                {
                    token.ThrowIfCancellationRequested();
                    if (admission.bySource.ContainsKey(paragraph) && !admission.sourceRows.TryAdd(paragraph, index))
                        return null;
                }
            }
            return admission.sourceRows.Count == admission.bySource.Count ? admission : null;
        }

        private static double? ResolveRegisteredSeparatorPitch(IReadOnlyList<InFlightRelatedStory> notes, CancellationToken token)
        {
            if (notes[0].SeparatorLayout is not { TextLines: [{ LineHeight: > 0d }], Story: {
                    Kind: DocxRelatedStoryKind.Footnote, Type: DocxRelatedStoryType.Separator, IsSynthetic: false,
                    BodyElements: [DocxParagraphElement { Paragraph: {
                        StyleId: null, StyleResolution: { HasDirectParagraphProperties: false, HasDocumentDefaultParagraphProperties: true },
                        SpacingBeforePoints: 0d, SpacingAfterPoints: 0d, LineSpacingPoints: > 0d and var pitch } separator }] } } head ||
                !double.IsFinite(pitch) || !IsExactLineSpacing(separator.EffectiveProperties) || !HasEmptyNoteSeparator(head))
                return null;

            // The bare registered separator and the exact note line share the
            // inherited pitch. Continuations and formatted heads use measured flow.
            foreach (var note in notes)
            {
                token.ThrowIfCancellationRequested();
                if (note.StoryLayout is not { InlineImages.Count: 0, FloatingDrawings.Count: 0, TableRows.Count: 0,
                        TextLines: [{ LineHeightSource: DocxLineHeightSource.ExactLineSpacing,
                            LineHeight: var lineHeight, AppliedBeforeSpacing: 0d, ParagraphAfterSpacing: 0d,
                            SourceParagraph: not null }] } ||
                    lineHeight != pitch)
                    return null;
            }
            return pitch;
        }

        internal bool CanFitBeforeRegisteredHeads(DocxTableRow row, double rowBottom,
            Func<double, double> frameBottom, CancellationToken token)
        {
            if (registeredSeparatorPitch is not double pitch || !rowIndices.TryGetValue(row, out int rowIndex))
                return false;
            var future = new List<InFlightRelatedStory>();
            foreach (var note in notes)
            {
                token.ThrowIfCancellationRequested();
                if (note.RemainingLineCount <= 0) continue;
                if (sourceRows[note.Location.SourceParagraph] <= rowIndex) return false;
                future.Add(note);
            }
            return future.Count != 0 && TryMeasureHeads(future, pitch, out double reserve, out _) &&
                rowBottom >= frameBottom(reserve) - .001d;
        }

        private static bool TryMeasureHeads(IReadOnlyList<InFlightRelatedStory> notes, double? pitch,
            out double reserve, out double separatorHeight)
        {
            separatorHeight = 0d;
            if (!TryCompleteFootnoteReserve(notes, out reserve)) return false;
            if (notes.Count != 0)
            {
                var separator = notes[0].SeparatorLayout!.TextLines[0];
                double measured = (separator.LineHeight ?? separator.SingleLineHeight)!.Value;
                separatorHeight = pitch ?? measured;
                reserve += separatorHeight - measured;
            }
            return true;
        }

        internal DocxTableNoteFragmentPlan? TryPlan(DocxTableRow row, IReadOnlyList<IReadOnlyList<DocxTextLineLayout>> fragments,
            Func<double, double> frameBottom, double firstTop, double pageTop, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (!rowIndices.TryGetValue(row, out int rowIndex)) return null;
            var rowNotes = new List<InFlightRelatedStory>();
            foreach (var note in notes)
            {
                token.ThrowIfCancellationRequested();
                int sourceRow = sourceRows[note.Location.SourceParagraph];
                // An unfinished earlier head can still own this page. Future
                // authored rows supply their own admission when reached.
                if (sourceRow < rowIndex && note.RemainingLineCount > 0) return null;
                if (sourceRow == rowIndex) rowNotes.Add(note);
            }
            if (!TryCompleteFootnoteReserve(rowNotes, out _)) return null;
            var owners = new Dictionary<DocxInlineReference, int>(ReferenceEqualityComparer.Instance);
            var grouped = Enumerable.Range(0, fragments.Count).Select(_ => new List<InFlightRelatedStory>()).ToArray();
            for (int index = 0; index < fragments.Count; index++)
            foreach (var line in fragments[index])
            {
                token.ThrowIfCancellationRequested();
                if (line.SourceParagraph is null || !bySource.TryGetValue(line.SourceParagraph, out var runs)) continue;
                foreach (var segment in line.Segments)
                {
                    if (!runs.TryGetValue(segment.SourceTextRunIndex, out var references)) continue;
                    foreach (var note in references)
                    {
                        int offset = note.Location.Reference.TextOffsetInRun;
                        if (offset < Math.Max(0, segment.SourceTextOffsetInRun) ||
                            offset >= (long)Math.Max(0, segment.SourceTextOffsetInRun) + segment.Text.Length) continue;
                        if (owners.TryGetValue(note.Location.Reference, out int previous))
                        { if (previous != index) return null; }
                        else
                        {
                            owners.Add(note.Location.Reference, index);
                            grouped[index].Add(note);
                        }
                    }
                }
            }
            if (owners.Count != rowNotes.Count) return null;
            var heights = new double[fragments.Count];
            var separatorHeights = new double[fragments.Count];
            double? pitch = fragments.Count == 1 && HasExactTableRowHeight(row.HeightPoints, row.HeightRuleValue)
                ? registeredSeparatorPitch : null;
            double firstHeight = 0d;
            for (int index = 0; index < grouped.Length; index++)
            {
                token.ThrowIfCancellationRequested();
                if (!TryMeasureHeads(grouped[index], pitch, out double reserve, out separatorHeights[index])) return null;
                double bottom = frameBottom(reserve);
                heights[index] = pageTop - bottom;
                if (index == 0) firstHeight = firstTop - bottom;
                if (!double.IsFinite(heights[index]) || heights[index] <= 0d) return null;
            }
            return double.IsFinite(firstHeight) && firstHeight > 0d
                ? new(firstHeight, heights, separatorHeights, owners, pitch.HasValue) : null;
        }
    }
}
