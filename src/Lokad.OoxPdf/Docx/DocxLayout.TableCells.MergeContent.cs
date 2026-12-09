namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private static bool HasAdmittedMergeSourceFrame(DocxTable table, DocxTableLayoutContext context,
        DocxTableCell source, int sourceRow, IReadOnlyList<double> rowHeights, IReadOnlyList<DocxTextLineLayout> lines,
        IEnumerable<DocxInlineImageLayout> images, double top)
    {
        double capacity = context.PageContentHeight;
        for (int index = 0; index < table.Rows.Count && table.Rows[index].IsHeader; index++)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (index == sourceRow) return false;
            capacity -= rowHeights[index];
        }
        double height = context.AdmittedMergeSpanHeights.TryGetValue(source, out double admittedHeight)
            ? admittedHeight : rowHeights[sourceRow];
        return double.IsFinite(capacity) && double.IsFinite(height) && height > 0d && height <= capacity &&
            HasContainedInlineFrames(lines, images, top - height, top, context.CancellationToken);
    }

    private static bool HasMergeContinuationContent(DocxTableCell cell) =>
        cell.BodyElements.Any(element => element is not DocxParagraphElement) ||
        cell.Paragraphs.Any(paragraph => paragraph.Runs.Any(run => run.Text.Length != 0) ||
            paragraph.Equations.Count != 0 || paragraph.Images.Count != 0 || paragraph.InlineTextBoxes.Count != 0);

    private static bool HasOnlyEmptyMergeContinuations(DocxTable table, int rowIndex, int gridColumnIndex,
        CancellationToken token)
    {
        bool hasContinuation = false;
        for (int index = rowIndex + 1; index < table.Rows.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            if (!TryGetCellAtGridColumn(table.Rows[index], gridColumnIndex, out var cell) ||
                cell is not { IsVerticalMergeContinuation: true }) break;
            if (HasMergeContinuationContent(cell)) return false;
            hasContinuation = true;
        }
        return hasContinuation;
    }

    private static bool IsStaticTopAlignedMergeSource(DocxTableCell cell) =>
        IsStaticMergeSource(cell) && (string.IsNullOrEmpty(cell.VerticalAlignmentValue) ||
            string.Equals(cell.VerticalAlignmentValue, "top", StringComparison.OrdinalIgnoreCase));

    private static bool IsStaticMergeSource(DocxTableCell cell) =>
        DocxFieldText.GetDependencies(DocxTableCellContent.GetBodyElements(cell)) == DocxCounterDependencies.None &&
        DocxTableCellContent.GetBodyElements(cell).All(element => element is DocxParagraphElement);

    private static void ProjectNestedMergeFragments(IList<DocxTableRowLayout> rows, double fragmentBottom, CancellationToken token)
    {
        const double roundoff = .001d;
        for (int index = 0; index < rows.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var row = rows[index];
            DocxTableCellLayout[]? cells = null;
            for (int col = 0; col < row.Cells.Count; col++)
            {
                token.ThrowIfCancellationRequested();
                var cell = row.Cells[col];
                if (cell.Cell.IsVerticalMergeRestart && cell.Y < fragmentBottom - roundoff)
                    cell = cell with { Y = fragmentBottom, Height = cell.Y + cell.Height - fragmentBottom };
                else if (cell.VerticalMergeOwner is { CoveredBottom: { } covered } owner)
                {
                    double bottom = Math.Max(covered, fragmentBottom);
                    // The leading continuation takes over the decoration in
                    // this window. The measured restart still owns the content.
                    if (index == 0)
                        cell = cell with
                        {
                            Y = bottom,
                            Height = cell.Y + cell.Height - bottom,
                            VerticalMergeOwner = owner with { CoveredBottom = null, EndsAtRowBottom = false },
                            TextLines = [],
                            InlineImages = []
                        };
                    else if (bottom > covered + roundoff)
                        cell = cell with { VerticalMergeOwner = owner with
                            { CoveredBottom = bottom, EndsAtRowBottom = Math.Abs(cell.Y - bottom) <= roundoff } };
                    else continue;
                }
                else continue;
                (cells ??= row.Cells.ToArray())[col] = cell;
            }
            if (cells is not null) rows[index] = row with { Cells = cells };
        }
    }

    private readonly record struct PlacedMergeRow(IList<DocxLayoutItem> Items, int Index, int Page)
    {
        public DocxTableRowLayout Row => (DocxTableRowLayout)Items[Index];
    }

    private static void ProjectCrossPageAlignedMergeText(DocxTable table, int tableIndex, int sourceBlockIndex,
        List<DocxLayoutPage> pages, int firstPage, List<DocxLayoutItem> currentItems, CancellationToken token)
    {
        var sources = new List<(int Row, int Cell)>();
        for (int i = 0; i < table.Rows.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            if (table.Rows[i].IsHeader) continue;
            for (int j = 0; j < table.Rows[i].Cells.Count; j++)
            {
                var cell = table.Rows[i].Cells[j];
                if (cell.IsVerticalMergeRestart && cell.VerticalAlignmentValue is "center" or "bottom")
                    sources.Add((i, j));
            }
        }
        if (sources.Count == 0) return;

        var rows = new PlacedMergeRow?[table.Rows.Count];
        for (int page = firstPage; page < pages.Count; page++)
        {
            // Body pagination publishes these arrays before placing the rest of the table.
            if (pages[page].Items is not DocxLayoutItem[] items || !RecordRows(items, page)) return;
        }
        if (!RecordRows(currentItems, pages.Count)) return;

        foreach (var (sourceRow, sourceCell) in sources)
        {
            token.ThrowIfCancellationRequested();
            if (rows[sourceRow] is { } first)
                ProjectAlignedMergeText(rows, first, sourceCell, token);
        }

        bool RecordRows(IList<DocxLayoutItem> items, int page)
        {
            for (int i = 0; i < items.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                if (items[i] is not DocxTableRowLayout row || row.Table.TableIndex != tableIndex ||
                    row.Table.SourceBlockIndex != sourceBlockIndex || row.IsHeader) continue;
                if (row.FragmentCount != 1 || rows[row.RowIndex] is not null) return false;
                rows[row.RowIndex] = new(items, i, page);
            }
            return true;
        }
    }

    private static void ProjectAlignedMergeText(PlacedMergeRow?[] rows, PlacedMergeRow first,
        int cellIndex, CancellationToken token)
    {
        const double tolerance = .001d;
        var source = first.Row.Cells[cellIndex];
        if (source.TextLines.Count == 0 || !HasOnlyText(source) ||
            DocxFieldText.GetDependencies(DocxTableCellContent.GetBodyElements(source.Cell)) != DocxCounterDependencies.None ||
            source.Cell.Paragraphs.Any(p => p.InlineReferences.Count != 0)) return;

        var fragments = new List<(PlacedMergeRow Place, int CellIndex, double Offset, double Height)>
            { (first, cellIndex, 0d, first.Row.Height) };
        double offset = first.Row.Height;
        for (int i = first.Row.RowIndex + 1; i < rows.Length && rows[i] is { } next; i++)
        {
            token.ThrowIfCancellationRequested();
            int index = 0;
            while (index < next.Row.Cells.Count && !ReferenceEquals(next.Row.Cells[index].VerticalMergeOwner?.Cell, source.Cell))
                index++;
            if (index == next.Row.Cells.Count) break;
            var cell = next.Row.Cells[index];
            if (!HasOnlyText(cell) || Math.Abs(cell.Width - source.Width) > tolerance) return;
            fragments.Add((next, index, offset, next.Row.Height));
            offset += next.Row.Height;
        }

        if (fragments[^1].Place.Page == first.Page || Math.Abs(offset - source.Height) > tolerance) return;
        var placements = new List<DocxTextLineLayout>?[fragments.Count];
        double sourceTop = source.Y + source.Height;
        // The restart covers adjoining rows on its own page. Later rows own
        // disjoint physical slices of the same aligned source.
        int firstPageEnd = 1;
        while (firstPageEnd < fragments.Count && fragments[firstPageEnd].Place.Page == first.Page)
        {
            var slice = fragments[firstPageEnd];
            var cell = slice.Place.Row.Cells[slice.CellIndex];
            if (cell.VerticalMergeOwner?.CoveredBottom is null ||
                Math.Abs(sourceTop - slice.Offset - (cell.Y + cell.Height)) > tolerance) return;
            firstPageEnd++;
        }
        int owner = firstPageEnd;
        foreach (var line in source.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top)) return;
            double start = sourceTop - top, end = sourceTop - bottom;
            if (start < -tolerance) return;
            if (end > fragments[firstPageEnd].Offset + tolerance)
            {
                while (owner < fragments.Count && start >= fragments[owner].Offset + fragments[owner].Height)
                    owner++;
                if (owner == fragments.Count) return;
                var slice = fragments[owner];
                var cell = slice.Place.Row.Cells[slice.CellIndex];
                if (cell.VerticalMergeOwner?.CoveredBottom is not null || start < slice.Offset - tolerance ||
                    end > slice.Offset + slice.Height + tolerance) return;
                var placed = line.Translate(cell.X - source.X, cell.Y + cell.Height + slice.Offset - sourceTop);
                var clip = DocxTableCellClipGeometry.Resolve(slice.Place.Row, cell);
                if (!DocxInlineLineGeometry.TryGetOccupiedBounds(placed, out bottom, out top) ||
                    !DocxTableCellClipGeometry.ContainsVerticalRange(clip, bottom, top)) return;
                (placements[owner] ??= []).Add(placed);
                continue;
            }
            (placements[0] ??= []).Add(line);
        }

        for (int i = 0; i < fragments.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var (place, index, _, _) = fragments[i];
            var cells = place.Row.Cells.ToArray();
            cells[index] = cells[index] with { TextLines = placements[i] ?? (IReadOnlyList<DocxTextLineLayout>)[] };
            place.Items[place.Index] = place.Row with { Cells = cells };
        }

        static bool HasOnlyText(DocxTableCellLayout cell) =>
            cell.InlineImages.Count == 0 && cell.InlineTextBoxes.Count == 0 && cell.NestedRows.Count == 0 &&
            cell.DrawingAnchors.Count == 0;
    }

    private static double? MeasureMergeCellMarkHeight(DocxTableCell cell, double topPadding,
        double scale, IDocxTextMeasurer measurer)
    {
        var terminal = cell.Paragraphs.LastOrDefault();
        if (terminal?.ParagraphMarkFontSize is not { } size || !double.IsFinite(size) || size <= 0d) return null;
        // The terminal paragraph mark owns the cell's minimum row strut.
        // Visible runs, wrapping and images retain their complete span height.
        var metrics = terminal with { ListLabel = null };
        if (terminal.ParagraphMarkRun is { } mark) metrics = metrics with { Runs = [mark] };
        var spacing = ResolveParagraphSpacingProfile(null, metrics, 0d, scale);
        double height = topPadding + ResolveTableCellVerticalPadding(cell.Margins.BottomPoints, scale) +
            spacing.AppliedBeforeSpacing + ResolveLineHeight(metrics, size, measurer) + spacing.ParagraphAfterSpacing;
        return double.IsFinite(height) && height > 0d ? height : null;
    }

    private sealed record MeasuredMergeSpan(DocxTableCell Cell, int FirstRow, int LastRow)
    {
        public double RequiredHeight { get; set; }
    }

    private static Dictionary<DocxTableCell, MeasuredMergeSpan> FindCompleteMergeSpans(
        DocxTable table, IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? math, CancellationToken token,
        bool allowCenteredSource)
    {
        var result = new Dictionary<DocxTableCell, MeasuredMergeSpan>(ReferenceEqualityComparer.Instance);
        if (!table.Rows.Any(row => row.Cells.Any(cell => cell.IsVerticalMergeRestart))) return result;
        // Fixed rows and sources whose page capacity can change during placement
        // retain the existing staged path, rather than lending unadmitted space.
        foreach (var row in table.Rows)
        {
            token.ThrowIfCancellationRequested();
            if (string.Equals(row.HeightRuleValue, "exact", StringComparison.OrdinalIgnoreCase)) return result;
            foreach (var cell in row.Cells)
                if (DocxTableCellContent.GetBodyElements(cell).Any(element => element is not DocxParagraphElement) ||
                    DocxFieldText.GetDependencies(DocxTableCellContent.GetBodyElements(cell)) != DocxCounterDependencies.None ||
                    cell.Paragraphs.Any(paragraph => paragraph.InlineReferences.Count != 0)) return result;
        }
        for (int first = 0; first < table.Rows.Count; first++)
        {
            token.ThrowIfCancellationRequested();
            // An independent header keeps its row floor. Spans that touch
            // repeated rows still use staged placement.
            var row = table.Rows[first];
            if (row.IsHeader) continue;
            int gridColumn = row.GridBefore;
            foreach (var cell in row.Cells)
            {
                bool centered = cell.IsVerticalMergeRestart && allowCenteredSource &&
                    cell.VerticalAlignment == DocxTableCellVerticalAlignment.Center &&
                    IsStaticMergeSource(cell) && cell.Paragraphs.All(DocxPlainBodyFrame.HasPlainTextContent);
                if (cell.IsVerticalMergeRestart && (centered || IsStaticTopAlignedMergeSource(cell)) &&
                    DocxMathParagraphPolicy.HasSupportedCellContentProperties(cell) &&
                    cell.Paragraphs.All(paragraph => paragraph.InlineTextBoxes.Count == 0) &&
                    cell.Paragraphs.SelectMany(p => p.Equations).All(equation => math?.ContainsKey(equation) == true))
                {
                    int last = first;
                    bool hasCoveredMinimum = false;
                    for (int next = first + 1; next < table.Rows.Count; next++)
                    {
                        token.ThrowIfCancellationRequested();
                        if (!TryGetCellAtGridColumn(table.Rows[next], gridColumn, out var continuation) ||
                            continuation is null || !continuation.IsVerticalMergeContinuation ||
                            continuation.GridSpan != cell.GridSpan) break;
                        if (table.Rows[next].IsHeader || HasMergeContinuationContent(continuation))
                        { last = first; break; }
                        last = next;
                        var covered = table.Rows[next];
                        hasCoveredMinimum |= HasMinimumTableRowHeight(covered.HeightPoints, covered.HeightRuleValue);
                    }
                    // A centered restart still borrows authored
                    // continuation height as part of its complete cell. Keep
                    // automatic-only centered spans on their existing path.
                    if (last > first && (!centered || hasCoveredMinimum)) result.Add(cell, new(cell, first, last));
                }
                gridColumn += Math.Max(1, cell.GridSpan);
            }
        }
        return result;
    }

    private static bool TryAdmitMergeSpans(IReadOnlyList<double> baseHeights,
        Dictionary<DocxTableCell, MeasuredMergeSpan> spans, double available,
        CancellationToken token, out double[] rowHeights, out IReadOnlyDictionary<DocxTableCell, double> admitted)
    {
        rowHeights = [];
        admitted = new Dictionary<DocxTableCell, double>(ReferenceEqualityComparer.Instance);
        if (spans.Count == 0 || !double.IsFinite(available) || available <= 0d) return false;
        var ending = new List<MeasuredMergeSpan>?[baseHeights.Count];
        foreach (var span in spans.Values)
        {
            token.ThrowIfCancellationRequested();
            if (!double.IsFinite(span.RequiredHeight) || span.RequiredHeight <= 0d) return false;
            (ending[span.LastRow] ??= []).Add(span);
        }
        var prefix = new double[baseHeights.Count + 1];
        var candidate = new double[baseHeights.Count];
        for (int row = 0; row < candidate.Length; row++)
        {
            token.ThrowIfCancellationRequested();
            if (!double.IsFinite(baseHeights[row]) || baseHeights[row] <= 0d) return false;
            prefix[row + 1] = prefix[row] + baseHeights[row];
            if (ending[row] is { } owners)
                foreach (var owner in owners)
                    prefix[row + 1] = Math.Max(prefix[row + 1], prefix[owner.FirstRow] + owner.RequiredHeight);
            if (!double.IsFinite(prefix[row + 1]) || prefix[row + 1] > available) return false;
            candidate[row] = prefix[row + 1] - prefix[row];
        }
        var heights = new Dictionary<DocxTableCell, double>(ReferenceEqualityComparer.Instance);
        foreach (var span in spans.Values)
        {
            token.ThrowIfCancellationRequested();
            heights.Add(span.Cell, prefix[span.LastRow + 1] - prefix[span.FirstRow]);
        }
        rowHeights = candidate;
        admitted = heights;
        return true;
    }
}
