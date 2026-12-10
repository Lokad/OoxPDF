using System.Diagnostics.CodeAnalysis;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    // MS-OI29500's declared row-height limit is 31,680 twips.
    private const double MaximumWordDeclaredRowHeight = 1584d;

    private readonly record struct DocxCellSourceWindow(double Offset, double Height, int FirstLine, int LineCount, double LeadingInset,
        int LeadingBoxIndex = -1, int TrailingBoxIndex = -1, bool CompletesContent = false, bool UsesNestedTextLines = false,
        double VerticalOffset = 0d);
    private sealed record DocxSplittableCellBox(int Index, IReadOnlyList<(double Top, double Bottom)> OccupiedChildren);
    private readonly record struct DocxCellAdmissionBand(double Top, double Bottom, int? Paragraph, int FirstLine, int LineCount,
        bool IncludesStandaloneBlock = false, DocxSplittableCellBox? SplittableBox = null, bool StartsOnFreshPage = false,
        int? FollowingParagraph = null, int? PrecedingParagraph = null, double ClosingInset = 0d);
    private sealed record DocxCellOwnedRowFragment(double Height, IReadOnlyList<DocxCellSourceWindow> Cells)
    {
        public IReadOnlyList<DocxFootnoteHeadReservation> FootnoteReservations { get; init; } = [];
    }

    private sealed record DocxTableFirstPageRows(DocxTableLayoutFrame Frame, int LastRowIndex,
        double OpeningAdjustment, double ClosingAdvance, DocxTableRow ClosingRow);

    // Return the nominal body anchor only after complete physical publication.
    // An unprojected table leaves the caller on its existing reset/fallback.
    internal static double? ApplyReviewTableBaselineGeometry(
        List<DocxLayoutItem> items,
        int firstItem,
        double? precedingBodyBaselineInset,
        IDocxTextMeasurer measurer,
        double printScale,
        ref double cursorY,
        CancellationToken cancellationToken,
        bool allowPageBoundaryFragments = false)
    {
        if (!double.IsFinite(printScale) || printScale >= 1d || printScale <= 0d || firstItem >= items.Count)
        {
            return null;
        }

        var rows = new List<(DocxTableRowLayout Row, double[] Insets)>();
        var nestedInsets = new Dictionary<DocxTableRowLayout, double[]>(ReferenceEqualityComparer.Instance);
        bool hasNestedRows = items.Skip(firstItem).OfType<DocxTableRowLayout>()
            .Any(row => row.Cells.Any(cell => cell.NestedRows.Count != 0));
        double highestBaseline = double.NegativeInfinity;
        double firstCellInset = 0d;
        bool scaleSimpleBorders = DocxTableBorderGeometry.TryResolveReviewPaintScale(printScale, out _);
        bool TryCollectRow(DocxTableRowLayout row, bool nested)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (row.FragmentCount != 1 && !(allowPageBoundaryFragments && !nested && row.FragmentReason == "PageBoundary") ||
                !HasAutomaticTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue) &&
                !HasMinimumTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue) &&
                !HasExactTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue)) return false;
            var insets = new double[row.Cells.Count];
            for (int cellIndex = 0; cellIndex < row.Cells.Count; cellIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DocxTableCellLayout cell = row.Cells[cellIndex];
                if (!TryResolveReviewCellBaselineInset(cell, measurer, printScale, hasNestedRows,
                    cancellationToken, out double inset)) return false;
                if (cell.TextLines.Count != 0)
                {
                    if (cell.TextLines[0].BaselineY > highestBaseline)
                    {
                        highestBaseline = cell.TextLines[0].BaselineY;
                        firstCellInset = inset;
                    }
                }
                insets[cellIndex] = inset;
                if (cell.VisualCell.Borders.Any(border => DocxTableBorderGeometry.ResolveVisibleWidth(border) > 0d &&
                    !string.Equals(border.Value, "single", StringComparison.OrdinalIgnoreCase))) scaleSimpleBorders = false;
                foreach (var child in cell.NestedRows)
                {
                    if (!TryCollectRow(child, true)) return false;
                }
            }
            if (hasNestedRows && !HasCompleteSourceMeasurement(row)) scaleSimpleBorders = false;
            if (nested) nestedInsets.Add(row, insets);
            else rows.Add((row, insets));
            return true;
        }
        for (int itemIndex = firstItem; itemIndex < items.Count; itemIndex++)
        {
            if (items[itemIndex] is not DocxTableRowLayout row || !TryCollectRow(row, false)) return null;
        }

        bool HasCompleteSourceMeasurement(DocxTableRowLayout row)
        {
            const double roundoff = .000001d;
            if (row.RowIndex < 0 || row.RowIndex >= row.Table.SourceMeasurements.Count ||
                row.Table.SourceMeasurements[row.RowIndex] is not { } measurement ||
                measurement.CellContentHeights.Count != row.Cells.Count) return false;
            double bottomMargin = row.RowIndex < row.Table.AlignedMinimumRowBottomMargins.Count
                ? row.Table.AlignedMinimumRowBottomMargins[row.RowIndex] : 0d;
            double measuredHeight = ResolveTableRowHeight(measurement.Source,
                measurement.CellContentHeights.DefaultIfEmpty(0d).Max(), printScale,
                row.RowIndex == row.Table.RowCount - 1, bottomMargin);
            if (!double.IsFinite(measuredHeight) || Math.Abs(measuredHeight - row.Height) > roundoff ||
                Math.Abs(row.FullRowHeight - row.Height) > roundoff) return false;
            foreach (var cell in row.Cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var elements = DocxTableCellContent.GetBodyElements(cell.VisualCell);
                if (elements.Any(element => element is not (DocxParagraphElement or DocxTableElement))) return false;
                var paragraphs = DocxBlockTraversal.EnumerateDirectParagraphs(elements).ToArray();
                if (cell.TextLines.Any(line => line.SourceParagraphIndex is not { } index || index < 0 ||
                    index >= paragraphs.Length || !ReferenceEquals(line.SourceParagraph, paragraphs[index]))) return false;
                var tables = elements.OfType<DocxTableElement>().ToArray();
                if (cell.NestedRows.Count != tables.Sum(element => element.Table.Rows.Count)) return false;
                int offset = 0;
                for (int tableIndex = 0; tableIndex < tables.Length; tableIndex++)
                for (int rowIndex = 0; rowIndex < tables[tableIndex].Table.Rows.Count; rowIndex++)
                {
                    var child = cell.NestedRows[offset++];
                    if (child.Table.TableIndex != tableIndex || child.RowIndex != rowIndex) return false;
                }
            }
            return true;
        }
        // Exact subtree clips retain the existing placement until complete
        // source-ordered nested height reclamation is qualified with them.
        if (hasNestedRows && rows.Select(pair => pair.Row).Concat(nestedInsets.Keys)
            .Any(row => HasExactTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue))) return null;

        // Validate every exact frame before translating any earlier row. Tight
        // source clips and incomplete/overflowing occupied frames keep their
        // existing path; geometry admission and painting share clip ownership.
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            DocxTableRowLayout row = rows[rowIndex].Row;
            if (!HasExactTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue)) continue;
            double borderAdvance = ResolveReviewRowBorderAdvance(row, rowIndex == rows.Count - 1, scaleSimpleBorders, printScale);
            foreach (var cell in row.Cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (DocxTableCellClipGeometry.Resolve(row, cell).Admitted ||
                    !HasContainedReviewCellFrames(cell, cell.Y + borderAdvance, cell.Y + cell.Height, cancellationToken)) return null;
            }
        }

        // Word review controls: body text already carries a scaled baseline anchor,
        // while simple table cells retain nominal insets in their layout. Move the
        // table geometry to that anchor and scale each cell inset once. Surrounding
        // paragraph anchors remain in their existing coordinates. Qualified solid
        // borders consume their printed widths in row pitch and following flow.
        double originCorrection = (precedingBodyBaselineInset ?? firstCellInset) * (1d - printScale);
        if (!double.IsFinite(originCorrection) || originCorrection <= 0d)
        {
            return null;
        }

        DocxTableRowLayout MapRow(DocxTableRowLayout row, double[] insets,
            double ownedCorrection, double borderCorrection)
        {
            cancellationToken.ThrowIfCancellationRequested();
            bool reclaimNestedBorders = hasNestedRows && scaleSimpleBorders;
            bool fragmentInsetsAlreadyPrinted = row.FragmentCount > 1 &&
                row.Cells.All(cell => HasNaturalReviewCellLineMetrics(cell.VisualCell));
            var cells = new DocxTableCellLayout[row.Cells.Count];
            double maximumContentHeight = 0d;
            for (int cellIndex = 0; cellIndex < cells.Length; cellIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DocxTableCellLayout cell = row.Cells[cellIndex];
                double precedingReduction = 0d;
                Dictionary<int, double>? paragraphReductions = null;
                var children = cell.NestedRows.Count == 0 ? null : new List<DocxTableRowLayout>(cell.NestedRows.Count);
                if (reclaimNestedBorders && children is not null)
                {
                    paragraphReductions = new();
                    int paragraphIndex = 0, nestedRowIndex = 0;
                    foreach (var element in DocxTableCellContent.GetBodyElements(cell.VisualCell))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (element is DocxParagraphElement) paragraphReductions.Add(paragraphIndex++, precedingReduction);
                        else if (element is DocxTableElement nested)
                        {
                            foreach (var _ in nested.Table.Rows)
                            {
                                var child = cell.NestedRows[nestedRowIndex++];
                                double border = ResolveReviewRowBorderAdvance(child,
                                    child.RowIndex == child.Table.RowCount - 1, true, printScale);
                                var mapped = MapRow(child, nestedInsets[child], ownedCorrection + precedingReduction, border);
                                precedingReduction += child.Height - mapped.Height;
                                children.Add(mapped);
                            }
                        }
                    }
                }
                else if (children is not null)
                {
                    foreach (var child in cell.NestedRows)
                        children.Add(MapRow(child, nestedInsets[child], ownedCorrection, 0d));
                }
                if (reclaimNestedBorders)
                    maximumContentHeight = Math.Max(maximumContentHeight,
                        row.Table.SourceMeasurements[row.RowIndex].CellContentHeights[cellIndex] - precedingReduction);
                // Legacy text converts its nominal inset once. Measured inline
                // frames already own a printed inset. Source-ordered reductions
                // from preceding child blocks apply to both, without remeasurement.
                double baselineCorrection = (fragmentInsetsAlreadyPrinted ? 0d : insets[cellIndex] * (1d - printScale)) + ownedCorrection;
                double Reduction(int? paragraph) => paragraphReductions is not null && paragraph is { } index
                    ? paragraphReductions[index] : 0d;
                cells[cellIndex] = cell with
                {
                    TextLines = cell.TextLines.Select(line => ProjectReviewCellBaseline(line,
                        baselineCorrection - ownedCorrection,
                        ownedCorrection + Reduction(line.SourceParagraphIndex))).ToArray(),
                    InlineImages = cell.InlineImages.Count == 0 ? cell.InlineImages :
                        cell.InlineImages.Select(image => image.Translate(0d, ownedCorrection + Reduction(image.SourceParagraphIndex))).ToArray(),
                    InlineTextBoxes = cell.InlineTextBoxes.Select(box =>
                        ShiftInlineTextBox(box, ownedCorrection + Reduction(box.SourceParagraphIndex), 0d)).ToArray(),
                    HiddenMarkBookmarks = cell.HiddenMarkBookmarks is { AfterContent: true } mark && precedingReduction != 0d
                        ? mark with { TopInset = mark.TopInset - precedingReduction } : cell.HiddenMarkBookmarks,
                    NestedTableRows = children is null ? cell.NestedRows : children
                };
            }
            double height = reclaimNestedBorders
                ? ResolveTableRowHeight(row.Table.SourceMeasurements[row.RowIndex].Source, maximumContentHeight,
                    printScale, row.RowIndex == row.Table.RowCount - 1,
                    row.RowIndex < row.Table.AlignedMinimumRowBottomMargins.Count ? row.Table.AlignedMinimumRowBottomMargins[row.RowIndex] : 0d) - borderCorrection
                : row.Height - borderCorrection;
            double reduction = row.Height - height;
            for (int cellIndex = 0; cellIndex < cells.Length; cellIndex++)
                cells[cellIndex] = cells[cellIndex] with
                {
                    Y = cells[cellIndex].Y + ownedCorrection + reduction,
                    Height = cells[cellIndex].Height - reduction
                };
            return row with
            {
                Y = row.Y + ownedCorrection + reduction,
                Height = height,
                FullRowHeight = row.FullRowHeight - reduction,
                Cells = cells,
                ReviewBorderPrintScale = scaleSimpleBorders ? printScale : 1d
            };
        }
        var replacements = new DocxTableRowLayout[rows.Count];
        double previousBorderAdvanceCorrection = 0d;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            (DocxTableRowLayout row, double[] insets) = rows[rowIndex];
            double borderAdvanceCorrection = ResolveReviewRowBorderAdvance(row,
                rowIndex == rows.Count - 1, scaleSimpleBorders, printScale);
            var mapped = MapRow(row, insets,
                -originCorrection + previousBorderAdvanceCorrection, borderAdvanceCorrection);
            if (hasNestedRows && DocxTableCellClipGeometry.EnumerateCellLines(mapped, null, cancellationToken).LongCount() !=
                CountPaintedLines(row)) return null;
            replacements[rowIndex] = mapped;
            previousBorderAdvanceCorrection += row.Height - mapped.Height;
        }
        for (int rowIndex = 0; rowIndex < replacements.Length; rowIndex++)
            items[firstItem + rowIndex] = replacements[rowIndex];
        cursorY += previousBorderAdvanceCorrection;
        return precedingBodyBaselineInset ?? firstCellInset;

        long CountPaintedLines(DocxTableRowLayout row)
        {
            long count = 0;
            foreach (var cell in row.Cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                count += cell.TextLines.Count(line => !DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line));
                foreach (var child in cell.NestedRows) count += CountPaintedLines(child);
            }
            return count;
        }
    }

    private static bool TryResolveReviewCellBaselineInset(DocxTableCellLayout cell,
        IDocxTextMeasurer measurer, double printScale, bool hasNestedRows,
        CancellationToken token, out double inset)
    {
        inset = 0d;
        token.ThrowIfCancellationRequested();
        IReadOnlyList<DocxParagraph> paragraphs = DocxBlockTraversal.EnumerateDirectParagraphs(DocxTableCellContent.GetBodyElements(cell.VisualCell)).ToArray();
        // Alignment translates an already measured inline frame; it does not
        // change which inset is nominal. Keep legacy-only and nested alignment
        // on their qualified fallback until their frames have the same ownership.
        bool measuredAlignment = !hasNestedRows &&
            cell.VisualCell.VerticalAlignment is DocxTableCellVerticalAlignment.Center or DocxTableCellVerticalAlignment.Bottom &&
            cell.TextLines.Any(line => line.InlineFrame is not null);
        if (cell.TextLines.Count == 0 && cell.NestedRows.Count == 0 ||
            !HasOrderedInlineObjectOwners(cell, token) || cell.Cell.ParticipatesInVerticalMerge ||
            hasNestedRows && !DocxMathParagraphPolicy.IsSupportedCellProperties(cell.VisualCell) ||
            paragraphs.Any(paragraph => paragraph.EffectiveProperties.LineSpacingPoints is not null) ||
            !string.IsNullOrEmpty(cell.VisualCell.VerticalAlignmentValue) &&
            !string.Equals(cell.VisualCell.VerticalAlignmentValue, "top", StringComparison.OrdinalIgnoreCase) && !measuredAlignment) return false;
        var metricParagraphs = cell.VisualCell.HideEndCellMark ? DocxTableCellContent.GetMetricParagraphs(cell.VisualCell, token) : paragraphs;
        inset = ResolveTableCellFirstBaselineInset(metricParagraphs, measurer);
        if (cell.TextLines.Count == 0) return true;
        if (inset == 0d && cell.TextLines[0].InlineFrame?.TextBaselineInset is { } measuredInset)
            inset = measuredInset / printScale;
        return double.IsFinite(inset) && inset > 0d;
    }

    // The container owns translations. Only legacy lines still owe the nominal
    // to printed inset conversion; ordered frames already own physical metrics.
    private static DocxTextLineLayout ProjectReviewCellBaseline(DocxTextLineLayout line,
        double insetCorrection, double ownerCorrection) => line with
    {
        BaselineY = line.BaselineY + ownerCorrection + (line.InlineFrame is null ? insetCorrection : 0d),
        SourceBaselineOffset = line.SourceBaselineOffset +
            (line.InlineFrame is not null && !DocxInlineLineGeometry.HasTextOrMath(line) ? ownerCorrection : 0d),
        FirstLineInsetPoints = line.FirstLineInsetPoints - (line.InlineFrame is null ? insetCorrection : 0d)
    };

    private static double AppendUnpagedStoryTable(
        List<DocxTableRowLayout> rows,
        DocxTable table,
        int tableIndex,
        int sourceBlockIndex,
        double x,
        double width,
        double cursorY,
        DocxStoryId? staticStory,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        double paragraphSpacingScale,
        DocxPageNumber? pageNumber,
        int? pageCount,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        bool anchorAuthoredCellText,
        CancellationToken cancellationToken,
        bool allowCenteredFooterTopBorder = false)
    {
        DocxTableLayoutFrame frame = CreateTableLayoutFrame(table, tableIndex, sourceBlockIndex,
            x, width, UnpagedRelatedStoryCanvasHeightPoints, textMeasurer, defaultTabStopPoints, cancellationToken,
            pageNumber, pageCount, paragraphSpacingScale, mathEquations: mathEquations,
            anchorAuthoredCellText: anchorAuthoredCellText);
        return AppendCompleteTableRows(rows.Add, rows.LastOrDefault(), table, frame, cursorY, staticStory,
            textMeasurer, defaultTabStopPoints, paragraphSpacingScale, pageNumber ?? new DocxPageNumber(1),
            pageCount, cancellationToken, allowCenteredFooterTopBorder);
    }

    private static double AppendCompleteTableRows(
        Action<DocxTableRowLayout> append, DocxTableRowLayout? previousRow, DocxTable table, DocxTableLayoutFrame frame,
        double cursorY, DocxStoryId? story, IDocxTextMeasurer? textMeasurer, double defaultTabStopPoints,
        double paragraphSpacingScale, DocxPageNumber pageNumber, int? pageCount, CancellationToken cancellationToken,
        bool allowCenteredFooterTopBorder = false)
    {
        var cellMemo = new DocxTableCellTextLinesMemo();
        Func<DocxPageNumber> getPageNumber = () => pageNumber;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            double rowHeight = frame.RowHeights[rowIndex];
            DocxTableRowLayout row = CreateTableRowLayout(table, frame.Context, table.Rows[rowIndex], rowIndex,
                frame.RowHeights, frame.EffectiveColumns, frame.Scale, textMeasurer, defaultTabStopPoints,
                getPageNumber, cursorY, rowHeight, cursorY, FragmentIndex: 0, FragmentCount: 1,
                FragmentReason: "None", Story: story, pageCount: pageCount,
                paragraphSpacingScale: paragraphSpacingScale, cellMemo: cellMemo, previousRow: previousRow);
            if (allowCenteredFooterTopBorder && rowIndex == 0 && table.AllowsCenteredFooterTopBorder &&
                table.Revisions.Count == 0 && row.RevisionCount == 0 && !(table.ResolveCellSpacing(table.Rows[0]) > 0d) &&
                row.Cells.All(cell => cell.VisualOwnership == DocxTableCellVisualOwnership.OwnCell &&
                    cell.Width > DocxTableBorderGeometry.ResolveLeftVerticalBorderWidth(cell) / 2d &&
                    cell.VerticalMergeOwner is null && cell.VisualCell.Revisions.Count == 0 &&
                    cell.VisualCell.Borders.All(border => DocxTableBorderGeometry.Classify(border.Value) is
                        DocxTableBorderKind.Single or DocxTableBorderKind.Suppressed)) &&
                row.Cells.Any(cell => DocxTableBorderGeometry.ResolveVisibleWidth(
                    DocxTableBorderGeometry.Find(cell.VisualCell.Borders, "top")) > 0d))
                row = row with { HasCenteredFooterTopBorder = true };
            // A related story lays out in its own frame and projects the contained baselines.
            previousRow = story is null && textMeasurer is not null
                ? ProjectContainedTableBaselines(row, textMeasurer, paragraphSpacingScale, cancellationToken)
                : row;
            append(previousRow);
            cursorY -= rowHeight;
        }
        return cursorY;
    }

    private static bool TryPlacePageTable(
        DocxTable table, int tableIndex, int sourceBlockIndex, DocxPageGeometry page, ref double cursorY,
        List<DocxLayoutItem> items, IDocxTextMeasurer? measurer, double tabStop, DocxPageNumber pageNumber,
        int? pageCount, IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token)
    {
        if (table.PagePosition is not { } position ||
            MeasurePageTable(table, tableIndex, sourceBlockIndex, page.Width, page.Height, measurer, tabStop,
                pageNumber, pageCount, mathEquations, token) is not { } measured)
            return false;

        var (frame, bounds) = measured;
        double left = bounds.X, right = bounds.X + bounds.Width;
        double bottom = bounds.Y, top = bounds.Y + bounds.Height;

        // A table wholly beside the flow needs no text wrapping. A table starting
        // above the body can clear its leading blank lines before the first ink.
        // Other intersections need wrapping and retain document-flow placement.
        bool besideBody = right + position.RightClearance <= page.MarginLeft ||
            left - position.LeftClearance >= page.Width - page.MarginRight;
        if (!besideBody &&
            (position.Y >= page.MarginTop || bottom - position.BottomClearance <= page.MarginBottom ||
             items.Any(item => item is not DocxTextLineLayout
                { InlineFrame: null, SourceParagraph: { Shading: null, Images.Count: 0, InlineTextBoxes.Count: 0 } } line ||
                DocxInlineLineGeometry.HasTextOrMath(line))))
            return false;

        foreach (DocxLayoutItem item in items)
        {
            token.ThrowIfCancellationRequested();
            if (item is DocxTableRowLayout prior && prior.Y + prior.Height > bottom - position.BottomClearance &&
                prior.Y < top + position.TopClearance &&
                prior.Table.TableX < right + position.RightClearance &&
                prior.Table.TableX + prior.Table.ResolvedTableWidth > left - position.LeftClearance)
                return false;
        }

        AppendCompleteTableRows(items.Add, null, table, frame, top, null, measurer,
            tabStop, 1d, pageNumber, pageCount, token);
        if (!besideBody) cursorY = Math.Min(cursorY, bottom - position.BottomClearance);
        return true;
    }

    private static (DocxTableLayoutFrame Frame, PdfRectangle Bounds)? MeasurePageTable(
        DocxTable table, int tableIndex, int sourceBlockIndex, double pageWidth, double pageHeight,
        IDocxTextMeasurer? measurer, double tabStop, DocxPageNumber pageNumber, int? pageCount,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token,
        double marginTop = 0d)
    {
        if (table.PagePosition is not { } position || table is not
            { Alignment: DocxTextAlignment.Left, IndentPoints: null or 0d, HasExplicitGrid: true, Revisions.Count: 0 } ||
            table.EffectivePreferredWidth.Kind == DocxTableWidthKind.Percent ||
            table.Rows.Any(row => row.PageBreakBefore) || position.X >= pageWidth)
            return null;

        double pageY = position.Y + (position.VerticalFromMargin ? marginTop : 0d);
        if (pageY >= pageHeight) return null;

        var (widthKind, preferredWidth) = table.EffectivePreferredWidth;
        double tableWidth = preferredWidth ?? table.ColumnWidthsPoints.Sum();
        if (!(tableWidth > 0d && position.X + tableWidth <= pageWidth))
            return null;

        DocxTableLayoutFrame frame = CreateTableLayoutFrame(table, tableIndex, sourceBlockIndex,
            position.X, pageWidth - position.X, pageHeight, measurer, tabStop, token,
            pageNumber, pageCount, paragraphSpacingScale: 1d, mathEquations: mathEquations,
            anchorAuthoredCellText: widthKind == DocxTableWidthKind.Dxa);
        double left = frame.TableX;
        double right = left + frame.Context.ResolvedTableWidth;
        double top = pageHeight - pageY;
        double bottom = top - frame.RowHeights.Sum();
        if (!(left >= 0d && right <= pageWidth && bottom >= 0d && bottom < top))
            return null;

        return (frame, new(left, bottom, frame.Context.ResolvedTableWidth, top - bottom));
    }

    private static DocxTableRowLayout ProjectContainedTableBaselines(DocxTableRowLayout row,
        IDocxTextMeasurer measurer, double printScale, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (!double.IsFinite(printScale) || printScale <= 0d || printScale >= 1d ||
            !HasAutomaticTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue) &&
            !HasMinimumTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue) &&
            !HasExactTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue)) return row;
        bool nested = row.Cells.Any(cell => cell.NestedRows.Count != 0);
        return row with
        {
            Cells = row.Cells.Select(cell =>
            {
                token.ThrowIfCancellationRequested();
                bool measured = TryResolveReviewCellBaselineInset(cell, measurer, printScale, nested, token, out double inset);
                return cell with
                {
                    TextLines = measured ? cell.TextLines.Select(line =>
                        ProjectReviewCellBaseline(line, inset * (1d - printScale), 0d)).ToArray() : cell.TextLines,
                    NestedTableRows = cell.NestedRows.Count == 0 ? cell.NestedRows : cell.NestedRows.Select(child =>
                        ProjectContainedTableBaselines(child, measurer, printScale, token)).ToArray()
                };
            }).ToArray()
        };
    }

    private static bool HasExactTableRowHeight(double? height, string? rule) =>
        height is double exact && double.IsFinite(exact) && exact > 0d &&
        string.Equals(rule, "exact", StringComparison.OrdinalIgnoreCase);

    private static double ResolveReviewRowBorderAdvance(DocxTableRowLayout row, bool isLastRow, bool scaleBorders, double scale)
    {
        if (!scaleBorders) return 0d;
        double Width(string edge) => row.Cells.Select(cell => DocxTableBorderGeometry.ResolveVisibleWidth(
            DocxTableBorderGeometry.Find(cell.VisualCell.Borders, edge))).DefaultIfEmpty(0d).Max();
        double bottom = Width("bottom");
        double advance = bottom > 0d ? bottom : Width("top");
        return (advance + (isLastRow ? bottom : 0d)) * (1d - scale);
    }

    private static bool HasContainedReviewCellFrames(DocxTableCellLayout cell, double bottom, double top, CancellationToken token)
        => HasContainedInlineFrames(cell.TextLines, cell.InlineImages, bottom, top, token);

    private static bool HasContainedInlineFrames(IEnumerable<DocxTextLineLayout> lines,
        IEnumerable<DocxInlineImageLayout> images, double bottom, double top, CancellationToken token)
    {
        // This only absorbs floating-point roundoff, not an Office correction.
        const double roundoff = .000001d;
        if (!double.IsFinite(bottom) || !double.IsFinite(top) || top <= bottom) return false;
        foreach (var line in lines)
        {
            token.ThrowIfCancellationRequested();
            if (line.InlineFrame is not { } frame || !double.IsFinite(frame.Height) || frame.Height <= 0d) return false;
            var extent = DocxInlineLineGeometry.VerticalExtents(line);
            double lineTop = line.BaselineY + extent.Above;
            double lineBottom = line.BaselineY - extent.Below;
            if (!double.IsFinite(lineTop) || !double.IsFinite(lineBottom) || lineBottom < bottom - roundoff || lineTop > top + roundoff) return false;
        }
        foreach (var image in images)
        {
            token.ThrowIfCancellationRequested();
            // A picture without text metrics can own a complete frame by itself.
            // Legacy rotations still need a measured line to prove containment.
            if (image.LineFrame is null && image.Image.RotationDegrees != 0d) return false;
            DocxPictureLineFrame frame = image.LineFrame ?? new(image.Y, image.Height);
            if (!frame.IsUsable || frame.Bottom < bottom - roundoff ||
                frame.Bottom + frame.Height > top + roundoff) return false;
        }
        return true;
    }

    private static bool HasOrderedInlineObjectOwners(DocxTableCellLayout cell, CancellationToken token)
    {
        if (cell.InlineImages.Count == 0 && cell.InlineTextBoxes.Count == 0) return true;
        // The measured line owns the physical frame; objects retain its source
        // key instead of publishing another copy of the same geometry.
        var owners = new HashSet<(int? Paragraph, int? Line)>();
        foreach (var line in cell.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (line.InlineFrame is not null && line.SourceParagraphIndex is >= 0 && line.SourceLineIndex is >= 0)
                owners.Add((line.SourceParagraphIndex, line.SourceLineIndex));
        }
        foreach (var image in cell.InlineImages)
        {
            token.ThrowIfCancellationRequested();
            if (image.SourceParagraphIndex is not >= 0 || image.SourceLineIndex is not >= 0 ||
                !owners.Contains((image.SourceParagraphIndex, image.SourceLineIndex))) return false;
        }
        foreach (var box in cell.InlineTextBoxes)
        {
            token.ThrowIfCancellationRequested();
            if (box.SourceParagraphIndex is not >= 0 || box.SourceLineIndex is not >= 0 ||
                !owners.Contains((box.SourceParagraphIndex, box.SourceLineIndex))) return false;
        }
        return true;
    }

    private static double ResolveInitialTableRowGroupHeight(DocxTable table,
        IReadOnlyList<double> rowHeights, double pageContentHeight, CancellationToken token)
    {
        if (table.Rows.Count == 0) return 0d;
        double first = rowHeights[0], group = 0d;
        for (int index = 0; index < table.Rows.Count && table.Rows[index].IsHeader; index++)
        {
            token.ThrowIfCancellationRequested();
            if (index != 0 && table.Rows[index].PageBreakBefore) break;
            // Authored cell breaks retain their existing fragmentation path.
            // Run breaks do not turn pages in that path either.
            foreach (var cell in table.Rows[index].Cells)
            foreach (var element in DocxTableCellContent.GetBodyElements(cell))
            {
                token.ThrowIfCancellationRequested();
                if (element is DocxPageBreakElement { SourceKind: not DocxBreakSourceKind.RunBreak }) return first;
            }
            group += rowHeights[index];
        }
        // A fitting contiguous header is one repeated source group. An unfit
        // group keeps row-by-row admission instead of inventing fragmentation.
        return group > 0d && group <= pageContentHeight ? group : first;
    }

    // Word takes a row's keep-next from its first cell's opening paragraph.
    // Automatic and content-expanded rows keep their existing fragmentation.
    private static bool DeclaredTableKeepGroupNeedsFreshFrame(
        IReadOnlyList<DocxTableRow> rows, IReadOnlyList<double> rowHeights, int startRow,
        double remainingHeight, double continuationHeight, double maximumPageHeight,
        CancellationToken token, out int endRow)
    {
        endRow = startRow;
        double height = rowHeights[startRow];
        while (endRow + 1 < rows.Count && rows[endRow].FirstCellParagraph?.EffectiveProperties.KeepRules.KeepNext == true)
        {
            token.ThrowIfCancellationRequested();
            endRow++;
            height += rowHeights[endRow];
        }

        if (endRow == startRow || !(height > remainingHeight)) return false;
        // Word starts a complete keep prefix on a fresh page when its
        // terminal follower's declared minimum exceeds the physical body.
        // The ordinary row planner still owns that follower's fragmentation.
        DocxTableRow terminalRow = rows[endRow];
        bool fittingGroup = height <= continuationHeight;
        bool oversizedFollower = endRow == rows.Count - 1 && terminalRow.HeightPoints > maximumPageHeight + .001d &&
            HasMinimumTableRowHeight(terminalRow.HeightPoints, terminalRow.HeightRuleValue) &&
            height - rowHeights[endRow] <= continuationHeight;
        if (!fittingGroup && !oversizedFollower) return false;

        for (int index = startRow; index <= endRow; index++)
        {
            token.ThrowIfCancellationRequested();
            DocxTableRow row = rows[index];
            if (!SupportsDeclaredTableKeepRow(row) ||
                row.HeightPoints is not { } declaredHeight || declaredHeight > MaximumWordDeclaredRowHeight ||
                (HasMinimumTableRowHeight(declaredHeight, row.HeightRuleValue) && rowHeights[index] > declaredHeight + .001d) ||
                (index != startRow && row.PageBreakBefore))
                return false;
        }

        return true;
    }

    private static bool SupportsDeclaredTableKeepRow(DocxTableRow row) =>
        !row.IsHeader && HasPositiveDeclaredRowHeight(row) &&
        !row.Cells.Any(cell => cell.ParticipatesInVerticalMerge ||
            cell.BodyElements.Any(element => element is not DocxParagraphElement));

    private static bool TryMeasureFullyLinkedExactTable(DocxTable table, IReadOnlyList<double> rowHeights,
        CancellationToken token, out double height)
    {
        height = 0d;
        if (table.HasFloatingPosition || table.Rows.Count < 2) return false;
        for (int index = 0; index < table.Rows.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            DocxTableRow row = table.Rows[index];
            if (!SupportsDeclaredTableKeepRow(row) || row.PageBreakBefore ||
                row.FirstCellParagraph?.EffectiveProperties.KeepRules.KeepNext != true ||
                !HasExactTableRowHeight(row.HeightPoints, row.HeightRuleValue) ||
                row.HeightPoints > MaximumWordDeclaredRowHeight)
                return false;
            height += rowHeights[index];
        }
        return true;
    }

    private static void LayoutTable(
        DocxTable table,
        Func<double> getFrameBottom,
        double continuationContentHeight,
        double maximumPageContentHeight,
        int sourceColumnCount,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        Func<DocxPageNumber> getPageNumber,
        ref List<DocxLayoutItem> currentItems,
        ref double cursorY,
        Func<DocxTableLayoutFrame> resolveFrame,
        Action<bool> advanceBoundary,
        Func<bool> hasFrameContent,
        Func<bool> hasPageContent,
        Action markBoundaryContent,
        CancellationToken cancellationToken,
        double paragraphSpacingScale,
        DocxPageNumber?[] headerSourcePages,
        DocxTableCellTextLinesMemo? cellMemo = null,
        Func<DocxTableLayoutFrame, double, double, double>? resolveWrapCursor = null,
        Func<DocxTableRow, IReadOnlyList<IReadOnlyList<DocxTextLineLayout>>, DocxTableNoteFragmentPlan?>? resolveNoteFragments = null,
        Func<DocxTableRow, double, bool>? canFitBeforeRegisteredNotes = null,
        Func<int, double>? resolveStaticContinuationCapacity = null,
        bool flowThroughLegacyKeepGroup = false)
    {
        IReadOnlyList<(DocxTableRow Row, int RowIndex)> headerRows = table.Rows
            .Select((row, rowIndex) => (row, rowIndex))
            .TakeWhile(entry => entry.row.IsHeader)
            .Select(entry => (entry.row, entry.rowIndex))
            .ToArray();
        bool frameContainsNonHeadingContent = hasFrameContent();
        // Keep the established geometry when float clearance or Review scaling
        // owns the table frame. The opening edge changes the measured cell.
        bool usePageEdges = sourceColumnCount == 1 && paragraphSpacingScale == 1d &&
            resolveWrapCursor is null && !table.HasFloatingPosition;
        bool useDeclaredKeepGroups = usePageEdges && headerRows.Count == 0 && resolveNoteFragments is null &&
            !flowThroughLegacyKeepGroup;
        int declaredKeepThroughRow = -1;
        int? previousRowPage = null;
        DocxTableFirstPageRows? firstPageRows = null;
        HashSet<DocxTableCell>? consumedMergeSources = null;
        Action advanceFrame = () => AdvanceTableFrame(physicalPage: false);
        void AdvanceTableFrame(bool physicalPage)
        {
            advanceBoundary(physicalPage);
            frameContainsNonHeadingContent = hasFrameContent();
        }
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxTableRow row = table.Rows[rowIndex];
            if (consumedMergeSources is null && !row.IsHeader && row.Cells.Any(cell => cell.IsVerticalMergeRestart))
                consumedMergeSources = new(ReferenceEqualityComparer.Instance);
            // Page break before at the row start is a physical page boundary,
            // even when ordinary table overflow would move to another column.
            bool startedPage = row.PageBreakBefore && hasPageContent();
            if (startedPage) AdvanceTableFrame(physicalPage: true);
            DocxTableLayoutFrame frame = firstPageRows?.Frame ?? resolveFrame();
            if (startedPage && !row.IsHeader)
            {
                (frame, bool repeated) = AddRepeatedTableHeaderRows(table, rowIndex, frame, headerRows, headerSourcePages,
                    textMeasurer, defaultTabStopPoints, getPageNumber, ref currentItems, ref cursorY,
                    paragraphSpacingScale, getFrameBottom, resolveFrame, advanceFrame, resolveWrapCursor);
                if (repeated) markBoundaryContent();
            }
            IReadOnlyList<double> rowHeights = frame.RowHeights;
            double rowHeight = ResolveSeparatedRowHeight(frame, rowIndex, currentItems.LastOrDefault() as DocxTableRowLayout, reserveClosing: true);
            // Use the active printed frame. Advancing can change note and footer reserves.
            double initialGroupHeight = rowIndex == 0 && hasFrameContent()
                ? ResolveInitialTableRowGroupHeight(table, rowHeights, continuationContentHeight, cancellationToken) : rowHeight;
            if (resolveWrapCursor is not null) cursorY = resolveWrapCursor(frame, cursorY, initialGroupHeight);
            double remainingPageHeight = Math.Max(0d, cursorY - getFrameBottom());
            bool keepGroupNeedsFreshFrame = false;
            if (useDeclaredKeepGroups && rowIndex > declaredKeepThroughRow && firstPageRows is null &&
                !frame.Context.HasCellLineOrSquareWrap &&
                row.FirstCellParagraph?.EffectiveProperties.KeepRules.KeepNext == true)
            {
                double freshHeight = resolveStaticContinuationCapacity is null ? continuationContentHeight
                    : Math.Min(continuationContentHeight, resolveStaticContinuationCapacity(1));
                keepGroupNeedsFreshFrame = DeclaredTableKeepGroupNeedsFreshFrame(table.Rows, rowHeights, rowIndex,
                    remainingPageHeight, freshHeight, maximumPageContentHeight, cancellationToken, out declaredKeepThroughRow) &&
                    hasFrameContent();
            }
            // Ordinary rows keep their admission below.
            if (keepGroupNeedsFreshFrame || (initialGroupHeight > rowHeight && initialGroupHeight > remainingPageHeight))
            {
                advanceFrame();
                frame = resolveFrame();
                rowHeights = frame.RowHeights;
                rowHeight = ResolveSeparatedRowHeight(frame, rowIndex, currentItems.LastOrDefault() as DocxTableRowLayout, reserveClosing: true);
                if (resolveWrapCursor is not null) cursorY = resolveWrapCursor(frame, cursorY, rowHeight);
                remainingPageHeight = Math.Max(0d, cursorY - getFrameBottom());
            }
            if (rowIndex == 0 && usePageEdges && textMeasurer is not null && !frame.Context.HasCellLineOrSquareWrap)
                firstPageRows = TryResolveTableFirstPageRows(table, frame, textMeasurer, remainingPageHeight, cancellationToken);

            if (rowIndex == table.Rows.Count - 1 && rowHeight > remainingPageHeight && hasFrameContent() &&
                frame.BoundaryMinimumRowHeights.Count == table.Rows.Count &&
                frame.BoundaryMinimumRowHeights[rowIndex] < rowHeight &&
                frame.BoundaryMinimumRowHeights[rowIndex] <= remainingPageHeight)
            {
                // All measured content fits atomically; only the last paragraph's
                // unpainted after-spacing crosses the boundary. Do not split math.
                if (rowIndex < headerSourcePages.Length) headerSourcePages[rowIndex] = getPageNumber();
                AddTableRowLayout(table, frame.Context, row, rowIndex, rowHeights, frame.EffectiveColumns,
                    frame.Scale, textMeasurer, defaultTabStopPoints, getPageNumber, ref currentItems,
                    ref cursorY, paragraphSpacingScale, cellMemo, admittedHeight: remainingPageHeight,
                    consumedMergeSources: consumedMergeSources);
                markBoundaryContent();
                previousRowPage = getPageNumber().Physical;
                frameContainsNonHeadingContent |= !row.IsHeader;
                continue;
            }

            bool fragmented = false, triedFreshPage = startedPage;
            (DocxTableRow Row, double Height)? placedRow = null;
            DocxTableRowLayout? completeNoteRow = null;
            bool closesFirstPage = firstPageRows?.LastRowIndex == rowIndex;
            if (firstPageRows is { } first)
            {
                double height = rowHeight + (rowIndex == 0 ? first.OpeningAdjustment : 0d) +
                    (closesFirstPage ? first.ClosingAdvance : 0d);
                placedRow = (closesFirstPage ? first.ClosingRow : row, height);
            }
            while (true)
            {
                if (placedRow is null && usePageEdges && !frame.Context.HasCellLineOrSquareWrap &&
                    previousRowPage is int previousPage && previousPage < getPageNumber().Physical && !hasPageContent())
                    placedRow = TryResolveTablePageOpeningRow(table, row, rowHeight, remainingPageHeight, paragraphSpacingScale);
                if (placedRow is not null || !(rowHeight > remainingPageHeight)) break;

                if (!row.IsHeader && resolveNoteFragments is not null && hasFrameContent() &&
                    !table.HasFloatingPosition && HasExactTableRowHeight(row.HeightPoints, row.HeightRuleValue) &&
                    row.Cells.All(cell => cell.HasHorizontalTextDirection && !cell.ParticipatesInVerticalMerge))
                {
                    if (canFitBeforeRegisteredNotes?.Invoke(row, cursorY - rowHeight) == true)
                        break;

                    var measured = CreateCompleteTableRowLayout(table, frame.Context, row, rowIndex, rowHeights,
                        frame.EffectiveColumns, frame.Scale, textMeasurer, defaultTabStopPoints, getPageNumber,
                        cursorY, rowHeight, paragraphSpacingScale, cellMemo, previousRow: currentItems.LastOrDefault() as DocxTableRowLayout);
                    var lines = measured.Cells.SelectMany(cell => cell.TextLines).ToArray();
                    if (resolveNoteFragments(row, [lines]) is { Owners.Count: > 0 } plan &&
                        rowHeight <= plan.FirstHeight + .001d)
                    {
                        // Carry the measured head into page finishing as well as admission.
                        completeNoteRow = measured with { FootnoteReservations = plan.GetReservations(0) };
                        break;
                    }
                }

                // A kept row first tries an empty frame. If its automatic content
                // exceeds even that capacity, the normal fragment planner owns it.
                // This table's headings reserve space on a fresh frame.
                bool ownsOversizedSquare = frame.Context.CellWrapClearances is { } cellWraps &&
                    row.Cells.Any(cell => cellWraps.GetValueOrDefault(cell)?.SquareRectangle is { CrossesPhysicalPage: true });
                bool canSplit = frame.Context.SeparatedBorder is null && !ownsOversizedSquare && (!row.CantSplit ||
                    (triedFreshPage || !frameContainsNonHeadingContent) && !row.IsHeader &&
                    HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue) &&
                    rowHeight > ResolveTableRowContinuationCapacity(row, frame, headerRows, continuationContentHeight) + .001d);
                if (canSplit && remainingPageHeight > 0.001d &&
                    (triedFreshPage || !frameContainsNonHeadingContent ||
                     !FirstSplitNeedsFreshFrame(row, rowIndex, frame, rowHeight, remainingPageHeight)) &&
                    CanSplitTableRowAtPageBoundary(row, frame, rowHeight, remainingPageHeight,
                        isTerminalSourceRow: rowIndex == table.Rows.Count - 1, out double splitPitch,
                        out IReadOnlyList<double> fragmentBoundaries, out var cellFragments))
                {
                    // Complete measured frames own explicit cuts; unknown geometry keeps
                    // the qualified median-pitch capacity and fragmentation fallback.
                    AddSplitTableRowLayout(table, row, rowIndex, frame, sourceColumnCount, headerRows, headerSourcePages, textMeasurer,
                        defaultTabStopPoints, getPageNumber, ref currentItems, ref cursorY, resolveFrame,
                        fragmentBoundaries, advanceFrame, paragraphSpacingScale, splitPitch, continuationContentHeight,
                        getFrameBottom, resolveWrapCursor, cellMemo, cellFragments, consumedMergeSources);
                    markBoundaryContent();
                    frameContainsNonHeadingContent |= !row.IsHeader;
                    fragmented = true;
                    break;
                }
                bool needsFreshPhysicalPage = ownsOversizedSquare || frame.OversizedKeptRows?.Contains(rowIndex) == true;
                if (triedFreshPage || !(needsFreshPhysicalPage ? hasPageContent() : hasFrameContent())) break;
                // A fitting first paragraph may require a fresh page before the
                // rest of its row can flow. Reconsider the same source there.
                double fittingWidth = frame.Context.ResolvedTableWidth;
                int remainingColumns = row.CantSplit && !row.IsHeader && rowHeight <= frame.PageContentHeight
                    ? sourceColumnCount - 1 : 0;
                AdvanceTableFrame(physicalPage: needsFreshPhysicalPage);
                triedFreshPage = true;
                frame = resolveFrame();
                // A responsive row can fit a fresh wide column but exceed an
                // empty narrower one. Look for its full fit before reserving
                // repeats or planning fragments against an incompatible grid.
                // Follow the authored columns for at most one source cycle.
                while (remainingColumns > 0 && frame.Context.ResolvedTableWidth < fittingWidth &&
                    frame.RowHeights[rowIndex] > cursorY - getFrameBottom())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    remainingColumns--;
                    advanceFrame();
                    frame = resolveFrame();
                }
                if (!row.IsHeader)
                {
                    (frame, bool repeated) = AddRepeatedTableHeaderRows(table, rowIndex, frame, headerRows, headerSourcePages,
                        textMeasurer, defaultTabStopPoints, getPageNumber, ref currentItems, ref cursorY,
                        paragraphSpacingScale, getFrameBottom, resolveFrame, advanceFrame, resolveWrapCursor);
                    if (repeated) markBoundaryContent();
                }
                rowHeights = frame.RowHeights;
                rowHeight = ResolveSeparatedRowHeight(frame, rowIndex, currentItems.LastOrDefault() as DocxTableRowLayout, reserveClosing: true);
                if (resolveWrapCursor is not null) cursorY = resolveWrapCursor(frame, cursorY, rowHeight);
                remainingPageHeight = Math.Max(0d, cursorY - getFrameBottom());
            }
            if (fragmented)
            {
                previousRowPage = getPageNumber().Physical;
                continue;
            }

            frame = firstPageRows?.Frame ?? resolveFrame();
            rowHeights = frame.RowHeights;
            DocxPageNumber placementPage = getPageNumber();
            if (rowIndex < headerSourcePages.Length) headerSourcePages[rowIndex] = placementPage;
            if (completeNoteRow is not null)
            {
                currentItems.Add(completeNoteRow);
                cursorY -= completeNoteRow.Height;
            }
            else
                AddTableRowLayout(table, frame.Context, placedRow?.Row ?? row, rowIndex, rowHeights, frame.EffectiveColumns, frame.Scale, textMeasurer,
                    defaultTabStopPoints, getPageNumber, ref currentItems, ref cursorY, paragraphSpacingScale, cellMemo,
                    placedRowHeight: placedRow?.Height ?? (table.Rows.Count > 1 && frame.Context.SeparatedBorder is not null
                        ? ResolveSeparatedRowHeight(frame, rowIndex, currentItems.LastOrDefault() as DocxTableRowLayout, reserveClosing: false)
                        : null), consumedMergeSources: consumedMergeSources);
            markBoundaryContent();
            previousRowPage = placementPage.Physical;
            frameContainsNonHeadingContent |= !row.IsHeader;
            if (closesFirstPage)
            {
                firstPageRows = null;
                advanceFrame();
            }
        }

        bool FirstSplitNeedsFreshFrame(DocxTableRow row, int rowIndex, DocxTableLayoutFrame frame,
            double rowHeight, double remainingHeight)
        {
            if (!usePageEdges || headerRows.Count != 0 ||
                row is not { IsHeader: false, HeightValue: not null, HeightPoints: <= MaximumWordDeclaredRowHeight } ||
                !HasMinimumTableRowHeight(row.HeightPoints, row.HeightRuleValue)) return false;

            double bottomMargin = frame.Context.AlignedMinimumRowBottomMargins.Count > rowIndex
                ? frame.Context.AlignedMinimumRowBottomMargins[rowIndex] : 0d;
            double minimum = ResolveTableRowHeight(row, 0d, paragraphSpacingScale,
                isLastRow: rowIndex == table.Rows.Count - 1, declaredBottomMarginAdvance: bottomMargin);
            // The authored floor, including the row's border advance, must
            // fit the remaining body before any cell lines can be consumed.
            bool needsMoreRoom = resolveNoteFragments is null && !flowThroughLegacyKeepGroup &&
                !frame.Context.HasCellLineOrSquareWrap &&
                minimum > remainingHeight + .001d && minimum <= continuationContentHeight + .001d;
            // Keep the existing retry for an oversized row when a taller fresh
            // frame can admit its minimum before planning fragments.
            bool needsLargerStaticFrame = resolveStaticContinuationCapacity is not null &&
                minimum > resolveStaticContinuationCapacity(0) + .001d;
            if (!needsMoreRoom && !needsLargerStaticFrame) return false;

            double freshHeight = resolveStaticContinuationCapacity?.Invoke(1) ?? continuationContentHeight;
            return minimum <= freshHeight + .001d && (needsMoreRoom || rowHeight > freshHeight + .001d);
        }

        // RV06 pagination probe (edge-page-auto, Word 16.0): split fragments pack whole
        // lines by floor capacity. The pitch is the median positive baseline gap across
        // the row's laid-out lines (robust to images shifting individual lines); unknown
        // when fewer than two lines laid out, which never needs flooring anyway.
        static double ResolveTableRowSplitPitch(List<double> baselines)
        {
            baselines.Sort();
            var gaps = new List<double>(baselines.Count);
            for (int gapIndex = 1; gapIndex < baselines.Count; gapIndex++)
            {
                double gap = baselines[gapIndex] - baselines[gapIndex - 1];
                if (gap > 0.001d)
                {
                    gaps.Add(gap);
                }
            }

            if (gaps.Count == 0)
            {
                return 0d;
            }

            gaps.Sort();
            return gaps[gaps.Count / 2];
        }

        bool CanSplitTableRowAtPageBoundary(DocxTableRow row, DocxTableLayoutFrame frame, double rowHeight, double firstFragmentHeight, bool isTerminalSourceRow,
            out double splitPitch, out IReadOnlyList<double> selectedBoundaries, out IReadOnlyList<DocxCellOwnedRowFragment>? cellFragments)
        {
            splitPitch = 0d;
            selectedBoundaries = [];
            cellFragments = null;
            // Word ignores paragraph widow control inside tables. Apply that
            // rule to natural automatic rows and retain the other rows' fallback.
            bool isAutomaticBodyRow = !row.IsHeader && HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue);
            if (textMeasurer is null && (!isAutomaticBodyRow || row.CantSplit)) return false;
            // MS-OI29500: Word ignores cell paragraph keepLines. Let a splittable
            // body row taller than a fresh page keep its existing height rule.
            bool splitsOversizedDeclaredRow = !row.IsHeader && !row.CantSplit &&
                HasPositiveDeclaredRowHeight(row) && row.HeightPoints <= MaximumWordDeclaredRowHeight &&
                rowHeight > maximumPageContentHeight + .001d;
            bool usesNaturalTextFragments = CanUseNaturalTextRowFragments(row);
            double repeatedHeaderHeight = headerRows.Sum(entry => frame.RowHeights[entry.RowIndex]);
            double[] cellWidths = GetTableRowCellWidths(row, frame.EffectiveColumns, frame.Scale);
            double rowTopPadding = ResolveTableRowTopPadding(row, paragraphSpacingScale);
            var currentPageNumber = getPageNumber();
            int? currentPageCount = frame.Context.PageCount;
            var laidOutCells = new List<(IReadOnlyList<DocxParagraph> Paragraphs, IReadOnlyList<DocxTextLineLayout> TextLines, double UsedHeight,
                IReadOnlyList<DocxInlineTextBoxLayout> Boxes, double BaselineCorrection, IReadOnlyList<DocxTableRowLayout> NestedRows,
                double VerticalAlignmentOffset)>();
            var splitLineBaselines = new List<double>();
            bool requiresMeasuredFragments = false;
            double authoredMinimum = row is { HeightValue: not null, HeightPoints: { } sourceMinimum } &&
                HasMinimumTableRowHeight(sourceMinimum, row.HeightRuleValue) ? sourceMinimum * paragraphSpacingScale : 0d;
            bool canAlignFragments = !row.IsHeader && (isAutomaticBodyRow || authoredMinimum > 0d) &&
                sourceColumnCount == 1 && textMeasurer is not null && !row.CantSplit;
            double fragmentBaselineScale = ResolveTableRowFragmentBaselineScale(row, paragraphSpacingScale, fragmentCount: 2);
            for (int cellIndex = 0; cellIndex < row.Cells.Count; cellIndex++)
            {
                DocxTableCell cell = row.Cells[cellIndex];
                if (cell.IsVerticalMergeContinuation)
                {
                    continue;
                }

                var measuredCell = LayoutTableCellContent(cell, 0d, 0d, cellWidths[cellIndex], rowHeight, rowTopPadding, textMeasurer, defaultTabStopPoints, currentPageNumber, currentPageCount, paragraphSpacingScale: paragraphSpacingScale, cellMemo: cellMemo, mathEquations: frame.Context.MathEquations, cancellationToken: cancellationToken,
                    parentCellContentWidth: frame.Context.ParentCellContentWidth, fitsNestedPictures: frame.Context.FitsNestedPictures);
                var wrap = ApplyTableCellWrap(frame.Context, cell, fragmented: true, ref measuredCell.Lines, ref measuredCell.PlacedImages,
                    ref measuredCell.DrawingAnchors, ref measuredCell.UsedHeight, rowHeight, ref measuredCell.HiddenMarkBookmarks);
                IReadOnlyList<DocxTextLineLayout> textLines = measuredCell.Lines;
                requiresMeasuredFragments |= textLines.Any(line => line.Math is not null || line.InlineMath.Count != 0);
                IReadOnlyList<DocxParagraph> cellParagraphs = DocxBlockTraversal.EnumerateDirectParagraphs(DocxTableCellContent.GetBodyElements(cell)).ToArray();
                if (textMeasurer is null)
                {
                    // This path can split only captured picture lines and
                    // empty neighbors. Text and unmeasured objects still need
                    // the existing fallback.
                    bool hasOtherContent = measuredCell.PlacedBoxes.Count != 0 || measuredCell.NestedRows.Count != 0 ||
                        measuredCell.DrawingAnchors.Count != 0 || measuredCell.PlacedImages.Any(image => image.SourceLineIndex is null) ||
                        cellParagraphs.Any(paragraph => paragraph is not { ListLabel: null, Equations.Count: 0,
                            InlineReferences.Count: 0, FieldReferences.Count: 0 } ||
                            paragraph.Runs.Any(run => run.FieldKind is not null || run.Text.Length != 0));
                    bool hasUnplacedOwners = textLines.Count == 0 && (measuredCell.HiddenMarkBookmarks is not null ||
                        cellParagraphs.Any(paragraph => paragraph is not { Images.Count: 0, Shading: null,
                            BookmarkAnchors.Count: 0, CommentRanges.Count: 0, RevisionRanges.Count: 0, Revisions.Count: 0 }));
                    if (hasOtherContent || hasUnplacedOwners) return false;
                }
                double correction = 0d;
                if (fragmentBaselineScale < 1d)
                {
                    var metricParagraphs = cell.HideEndCellMark ? DocxTableCellContent.GetMetricParagraphs(cell, cancellationToken) : cellParagraphs;
                    correction = ResolveTableCellFirstBaselineInset(metricParagraphs, textMeasurer) * (1d - fragmentBaselineScale);
                    textLines = textLines.Select(line => line with { BaselineY = line.BaselineY + correction }).ToArray();
                }
                if (canAlignFragments && cell.VerticalAlignment != DocxTableCellVerticalAlignment.Top)
                {
                    // For a non-top cell, only line-owned content has a fragment placement.
                    canAlignFragments = !cell.HideEndCellMark && wrap is null && measuredCell.PlacedImages.Count == 0 &&
                        measuredCell.PlacedBoxes.Count == 0 && measuredCell.NestedRows.Count == 0 &&
                        measuredCell.DrawingAnchors.Count == 0 && cellParagraphs.All(paragraph =>
                            paragraph is { InlineReferences.Count: 0, DrawingOwners.Count: 0, Images.Count: 0,
                                InlineTextBoxes.Count: 0, Equations.Count: 0 });
                }
                laidOutCells.Add((cellParagraphs, textLines, measuredCell.UsedHeight, measuredCell.PlacedBoxes, correction,
                    measuredCell.NestedRows, measuredCell.VerticalAlignmentOffset));
                splitLineBaselines.AddRange(textLines.Select(line => line.BaselineY));
            }

            if (!row.IsHeader && TryResolveOwnedRowFragments(firstFragmentHeight, out cellFragments))
            {
                return true;
            }
            if (textMeasurer is null) return false;
            // Measured fragments keep each complete equation in its line's own
            // source window. A baseline cut alone cannot establish that the box fits.
            if (requiresMeasuredFragments || HasPreparedNestedTableMath(row, frame.Context.MathEquations, cancellationToken)) return false;

            // RV06 pagination probe (edge-page-ex48-r550, Word 16.0): test the floored
            // capacity the execution packs, not the raw remainder. A boundary landing
            // below the last baseline but above the row bottom still keeps whole lines.
            splitPitch = ResolveTableRowSplitPitch(splitLineBaselines);
            double flooredFirstFragmentHeight = FloorTableRowFragmentHeightToPitch(firstFragmentHeight, splitPitch);
            // One earlier boundary can leave two continuation lines. Recheck
            // every cell after choosing it; otherwise retain the whole-row fallback.
            for (int attempt = 0; attempt < 2; attempt++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                double fragmentBottomY = rowHeight - flooredFirstFragmentHeight;
                double earlierHeight = flooredFirstFragmentHeight;
                bool hasContentOnBothSides = false;
                foreach (var (paragraphs, textLines, _, _, _, _, _) in laidOutCells)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    foreach (IGrouping<int?, DocxTextLineLayout> group in textLines.GroupBy(line => line.SourceParagraphIndex))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (group.Key is not { } paragraphIndex || paragraphIndex < 0 || paragraphIndex >= paragraphs.Count) continue;
                        DocxParagraphKeepRules keepRules = paragraphs[paragraphIndex].EffectiveProperties.KeepRules;
                        int firstCount = group.Count(line => line.BaselineY >= fragmentBottomY);
                        int continuationCount = group.Count(line => line.BaselineY < fragmentBottomY);
                        if (firstCount != 0 && continuationCount != 0)
                        {
                            if (RequiresAtomicParagraphKeep(keepRules, group)) return false;
                            bool widow = UsesCellWidowControl(keepRules);
                            if (widow && firstCount == 1) return false;
                            if (widow && continuationCount == 1)
                            {
                                if (attempt != 0 || firstCount < 2) return false;
                                double lastBaseline = double.PositiveInfinity, secondLastBaseline = double.PositiveInfinity;
                                foreach (var line in group)
                                {
                                    cancellationToken.ThrowIfCancellationRequested();
                                    if (line.BaselineY < lastBaseline)
                                    { secondLastBaseline = lastBaseline; lastBaseline = line.BaselineY; }
                                    else secondLastBaseline = Math.Min(secondLastBaseline, line.BaselineY);
                                }
                                earlierHeight = Math.Min(earlierHeight,
                                    FloorTableRowFragmentHeightToPitch(rowHeight - secondLastBaseline - .001d, splitPitch));
                            }
                        }
                        if (keepRules.KeepNext == true && firstCount != 0 && continuationCount == 0 &&
                            textLines.Any(line => line.SourceParagraphIndex == paragraphIndex + 1) &&
                            textLines.Where(line => line.SourceParagraphIndex == paragraphIndex + 1)
                                .All(line => line.BaselineY < fragmentBottomY)) return false;
                    }
                    hasContentOnBothSides |=
                        textLines.Any(line => flooredFirstFragmentHeight >= line.LineHeight && line.BaselineY >= fragmentBottomY) &&
                        textLines.Any(line => line.BaselineY < fragmentBottomY);
                }
                if (earlierHeight < flooredFirstFragmentHeight)
                {
                    if (!double.IsFinite(earlierHeight) || earlierHeight <= 0d) return false;
                    flooredFirstFragmentHeight = earlierHeight;
                    continue;
                }
                selectedBoundaries = [flooredFirstFragmentHeight];
                if (hasContentOnBothSides)
                {
                    double continuationHeight = ResolveTableRowContinuationCapacity(row, frame, headerRows, continuationContentHeight);
                    double firstCapacity = flooredFirstFragmentHeight + firstFragmentHeight -
                        FloorTableRowFragmentHeightToPitch(firstFragmentHeight, splitPitch);
                    if (TryResolveOwnedRowFragments(firstCapacity, out cellFragments))
                    {
                        splitPitch = 0d;
                        return true;
                    }
                    if (TryResolveMeasuredBoundaries(flooredFirstFragmentHeight, continuationHeight, splitPitch, out var measured))
                    {
                        selectedBoundaries = measured;
                        splitPitch = 0d; // Explicit measured cuts must not be floored a second time.
                    }
                }
                return hasContentOnBothSides;
            }

            return false;

            bool TryResolveOwnedRowFragments(double firstCapacity, out IReadOnlyList<DocxCellOwnedRowFragment>? fragments)
            {
                fragments = null;
                double pageCapacity = Math.Min(frame.PageContentHeight, continuationContentHeight);
                double headerHeight = repeatedHeaderHeight;
                double continuationHeight = row.IsHeader ? pageCapacity : Math.Max(1d, pageCapacity - headerHeight);
                if (!TryResolveCellOwnedFragments(firstCapacity, continuationHeight, out var owned)) return false;
                // One source-owner refinement can reclaim future-head reserve.
                // Confirm the same owners and fragment count before publishing.
                if (!row.IsHeader && resolveNoteFragments is not null)
                {
                    var plan = resolveNoteFragments(row, ProjectLines(owned));
                    if (plan is not null && TryResolveCellOwnedFragments(plan.FirstHeight, continuationHeight,
                        out var refined, plan.PageHeights.Select(height => Math.Max(1d, height - headerHeight)).ToArray()) &&
                        refined.Count == owned.Count)
                    {
                        var confirmation = resolveNoteFragments(row, ProjectLines(refined));
                        if (confirmation is not null && plan.Owners.Count == confirmation.Owners.Count &&
                            plan.Owners.All(pair => confirmation.Owners.TryGetValue(pair.Key, out int owner) && owner == pair.Value))
                            owned = refined.Select((fragment, index) => fragment with {
                                FootnoteReservations = plan.GetReservations(index)
                            }).ToArray();
                    }
                }
                fragments = owned;
                return true;
            }

            IReadOnlyList<IReadOnlyList<DocxTextLineLayout>> ProjectLines(IReadOnlyList<DocxCellOwnedRowFragment> fragments)
            {
                var result = new List<IReadOnlyList<DocxTextLineLayout>>(fragments.Count);
                foreach (var fragment in fragments)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var lines = new List<DocxTextLineLayout>();
                    for (int cellIndex = 0; cellIndex < fragment.Cells.Count; cellIndex++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var window = fragment.Cells[cellIndex];
                        var cell = laidOutCells[cellIndex];
                        var sourceLines = window.UsesNestedTextLines ? cell.NestedRows[0].Cells[0].TextLines : cell.TextLines;
                        lines.AddRange(sourceLines.Skip(window.FirstLine).Take(window.LineCount));
                    }
                    result.Add(lines);
                }
                return result;
            }

            int ResolveKeepBoundary(IReadOnlyList<DocxParagraph> paragraphs, IReadOnlyList<DocxTextLineLayout> lines,
                int first, int end, double? maximumContentHeight = null, IReadOnlySet<int>? keepsToChildren = null,
                bool naturalNestedRow = false, int? firstParagraphOnFreshPage = null)
            {
                // Work backwards so moving a target also reconsiders its kept
                // predecessor. Stop at a legal source boundary, not a partial
                // paragraph that forces the whole row into an overflowing fallback.
                foreach (var group in lines.Select((line, index) => (Line: line, Index: index))
                    .GroupBy(item => item.Line.SourceParagraphIndex).Reverse())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (group.Key is not { } index || index < 0 || index >= paragraphs.Count) continue;
                    var rules = paragraphs[index].EffectiveProperties.KeepRules;
                    int before = group.Count(item => item.Index >= first && item.Index < end);
                    int after = group.Count(item => item.Index >= end);
                    if (before == 0) continue;
                    if (after != 0)
                    {
                        bool widow = !naturalNestedRow && UsesCellWidowControl(rules);
                        bool startsFresh = firstParagraphOnFreshPage == index;
                        bool keepsOrphan = widow && before == 1 && !startsFresh;
                        bool keepsWidow = widow && after == 1 && (!startsFresh || before > 2);
                        if (RequiresAtomicParagraphKeep(rules, group.Select(item => item.Line), maximumContentHeight) ||
                            keepsOrphan || keepsWidow && before == 2)
                            end = Math.Max(first, group.First().Index);
                        else if (keepsWidow)
                            end = group.Last().Index - 1;
                    }
                    if (after == 0 && KeepsNextParagraph(paragraphs, index, keepsToChildren) &&
                        lines.Any(line => line.SourceParagraphIndex == index + 1) &&
                        lines.Select((line, position) => (Line: line, Position: position))
                            .Where(item => item.Line.SourceParagraphIndex == index + 1).All(item => item.Position >= end) &&
                        (maximumContentHeight is null ||
                            RequiresAtomicNextGroup(paragraphs, lines, index, maximumContentHeight.Value, keepsToChildren)))
                        end = Math.Max(first, group.First().Index);
                }
                return end;
            }

            bool UsesCellWidowControl(DocxParagraphKeepRules rules) =>
                !usesNaturalTextFragments && rules.WidowControl != false;

            bool RequiresAtomicParagraphKeep(DocxParagraphKeepRules rules, IEnumerable<DocxTextLineLayout> lines,
                double? maximumContentHeight = null) =>
                (rules.KeepNext == true || !isAutomaticBodyRow && !splitsOversizedDeclaredRow && rules.KeepLines == true) &&
                !CanRelaxMeasuredKeep(lines, maximumContentHeight ?? maximumPageContentHeight);

            bool RequiresAtomicNextGroup(IReadOnlyList<DocxParagraph> paragraphs, IReadOnlyList<DocxTextLineLayout> lines,
                int paragraphIndex, double maximumContentHeight, IReadOnlySet<int>? keepsToChildren)
            {
                // The original connected group has one admission decision. A
                // consumed prefix must not turn an impossible group into a new
                // atomic tail on every following page.
                int first = paragraphIndex, last = paragraphIndex + 1;
                while (first > 0 && KeepsNextParagraph(paragraphs, first - 1, keepsToChildren))
                { cancellationToken.ThrowIfCancellationRequested(); first--; }
                while (last + 1 < paragraphs.Count && KeepsNextParagraph(paragraphs, last, keepsToChildren))
                { cancellationToken.ThrowIfCancellationRequested(); last++; }
                foreach (var line in lines)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (line.SourceParagraphIndex is not { } owner || owner < 0 || owner >= paragraphs.Count ||
                        !ReferenceEquals(line.SourceParagraph, paragraphs[owner])) return true;
                }
                return !CanRelaxMeasuredKeep(lines.Where(line => line.SourceParagraphIndex >= first &&
                    line.SourceParagraphIndex <= last), maximumContentHeight);
            }

            static bool KeepsNextParagraph(IReadOnlyList<DocxParagraph> paragraphs, int index, IReadOnlySet<int>? keepsToChildren) =>
                paragraphs[index].EffectiveProperties.KeepRules.KeepNext == true && keepsToChildren?.Contains(index) != true;

            bool CanRelaxMeasuredKeep(IEnumerable<DocxTextLineLayout> lines, double maximumContentHeight)
            {
                if (!isAutomaticBodyRow ||
                    !double.IsFinite(maximumContentHeight) || maximumContentHeight <= 0d) return false;
                double lower = double.PositiveInfinity, upper = double.NegativeInfinity;
                foreach (var line in lines)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top)) return false;
                    lower = Math.Min(lower, bottom); upper = Math.Max(upper, top);
                }
                // An impossible keep uses ordinary source flow; fitting and
                // unknown measured groups retain their existing constraint.
                return double.IsFinite(upper - lower) && upper - lower > maximumContentHeight + .001d;
            }

            // Cells consume natural source frames independently. Exposed solid
            // page edges reserve space on each continuation; a final shared edge
            // keeps its collapsed ownership. Unknown structural geometry and
            // changing per-page inputs retain their common-boundary fallback.
            bool TryResolveCellOwnedFragments(double firstCapacity, double pageHeight,
                out IReadOnlyList<DocxCellOwnedRowFragment> fragments, IReadOnlyList<double>? pageHeights = null)
            {
                fragments = [];
                bool hasAlignedCells = row.Cells.Any(cell => cell.VerticalAlignment != DocxTableCellVerticalAlignment.Top);
                bool alignsMinimum = authoredMinimum > 0d && hasAlignedCells && canAlignFragments;
                if ((!isAutomaticBodyRow && !alignsMinimum) ||
                    laidOutCells.Count != row.Cells.Count || row.Cells.Any(cell =>
                        !DocxMathParagraphPolicy.IsSupportedCellProperties(cell) ||
                        cell.VerticalAlignmentValue is not (null or "top" or "center" or "bottom") ||
                        cell.Borders.Any(border => DocxTableBorderGeometry.ResolveVisibleWidth(border) > 0d && border.Value != "single") ||
                        DocxTableCellContent.GetBodyElements(cell).Any(element => element is not (DocxParagraphElement or DocxTableElement)) ||
                        (DocxFieldText.GetDependencies(DocxTableCellContent.GetBodyElements(cell), cancellationToken) & DocxCounterDependencies.PageNumber) != 0))
                    return false;
                if (hasAlignedCells && !canAlignFragments) return false;
                var topInsets = row.Cells.Select(cell => rowTopPadding + ResolveTableCellTopBorderContentInset(cell, paragraphSpacingScale)).ToArray();
                double BottomInset(DocxTableCell cell, bool exposed) => ResolveTableCellVerticalPadding(cell.Margins.BottomPoints, paragraphSpacingScale) +
                    (exposed ? DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.Borders, "bottom")) * paragraphSpacingScale : 0d);
                double continuationBottomInset = row.Cells.Max(cell => BottomInset(cell, exposed: true));
                double finalBottomInset = row.Cells.Max(cell => BottomInset(cell, exposed: isTerminalSourceRow));
                double firstFragmentMinimum = alignsMinimum ? authoredMinimum + topInsets.Max() + continuationBottomInset : 0d;
                if (firstFragmentMinimum > firstCapacity + .001d) return false;
                // Validate complete natural source frames, including their solid edges.
                // Shared fragment reservation may exceed a cell's own source end.
                // Unmatched collapsed/compound geometry keeps the prior fallback.
                double naturalHeight = laidOutCells.Select((cell, index) => cell.UsedHeight + topInsets[index] + BottomInset(row.Cells[index], exposed: isTerminalSourceRow)).Max();
                if (hasAlignedCells)
                {
                    // Match the source row's collapsed and terminal border advance.
                    double contentHeight = laidOutCells.Select((cell, index) =>
                        cell.UsedHeight + rowTopPadding + BottomInset(row.Cells[index], exposed: false)).Max();
                    naturalHeight = ResolveTableRowHeight(row, contentHeight, paragraphSpacingScale, isTerminalSourceRow);
                }
                if (Math.Abs(naturalHeight - rowHeight) > .001d) return false;
                double emptyFrameHeight = maximumPageContentHeight - repeatedHeaderHeight - finalBottomInset;
                var bounds = new List<DocxCellAdmissionBand>[laidOutCells.Count];
                HashSet<int>?[]? keepsToChildren = null;
                DocxTableCellLayout?[]? nestedTextSources = null;
                for (int cellIndex = 0; cellIndex < laidOutCells.Count; cellIndex++)
                {
                    var cell = laidOutCells[cellIndex];
                    if (!double.IsFinite(cell.UsedHeight) || cell.UsedHeight < 0d) return false;
                    if (textMeasurer is null && cell.TextLines.Count == 0)
                    {
                        // Paintless neighbors need an empty source window.
                        // The row still supplies their grid and borders.
                        bounds[cellIndex] = [];
                        continue;
                    }
                    if (cell.UsedHeight == 0d) return false;
                    DocxTableCellLayout? nestedText = null;
                    if (cell.Boxes.Count == 0 && cell.TextLines.All(DocxInlineLineGeometry.IsNonPaintingSourceCarrier) &&
                        cell.NestedRows is [var childRow] && childRow.Height <= pageHeight - topInsets[cellIndex] - finalBottomInset + .001d &&
                        TryUseNestedTextLines(row.Cells[cellIndex], childRow) is { } sourceCell)
                    {
                        nestedText = sourceCell;
                        (nestedTextSources ??= new DocxTableCellLayout?[laidOutCells.Count])[cellIndex] = sourceCell;
                    }
                    var sourceLines = nestedText?.TextLines ?? cell.TextLines;
                    // A plain terminal mark owns no height or navigation. The
                    // complete child rows can supply this cell's admission bands.
                    double childClosingInset = nestedText is null && cell.NestedRows.Count > 1 &&
                        sourceLines is [var terminalLine] && DocxInlineLineGeometry.IsNonPaintingSourceCarrier(terminalLine) &&
                        DocxTableCellContent.GetBodyElements(row.Cells[cellIndex]) is [DocxTableElement, DocxParagraphElement terminal] &&
                        terminal.Paragraph.BookmarkAnchors.Count == 0
                        ? ResolveUniformChildClosingInset(cell.NestedRows) : 0d;
                    if (childClosingInset > 0d) sourceLines = [];
                    var sourceParagraphs = nestedText?.Cell.Paragraphs ?? cell.Paragraphs;
                    var bands = new List<DocxCellAdmissionBand>(sourceLines.Count);
                    for (int lineIndex = 0; lineIndex < sourceLines.Count; lineIndex++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var line = sourceLines[lineIndex];
                        if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lower, out double upper)) return false;
                        // Remove whole-row alignment from the source windows before admission.
                        bands.Add(new(rowHeight - upper - cell.VerticalAlignmentOffset, rowHeight - lower - cell.VerticalAlignmentOffset,
                            line.SourceParagraphIndex, lineIndex, 1));
                    }
                    if (cell.Boxes.Count != 0)
                    {
                        // Ordered boxes name their line. A stacked box follows the
                        // last measured line of its paragraph in the source flow.
                        var lineIndices = new Dictionary<(int Paragraph, int? Line), int>();
                        for (int lineIndex = 0; lineIndex < cell.TextLines.Count; lineIndex++)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            var line = cell.TextLines[lineIndex];
                            if (line.SourceParagraphIndex is not { } paragraph) continue;
                            lineIndices[(paragraph, line.SourceLineIndex)] = lineIndex;
                            lineIndices[(paragraph, null)] = lineIndex;
                        }
                        for (int boxIndex = 0; boxIndex < cell.Boxes.Count; boxIndex++)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            var box = cell.Boxes[boxIndex];
                            if (box.SourceParagraphIndex is not { } paragraph || (uint)paragraph >= (uint)cell.Paragraphs.Count) return false;
                            double top = rowHeight - box.BoxTop - cell.BaselineCorrection;
                            double bottom = top + box.BoxHeight;
                            double boxCapacity = pageHeight - topInsets[cellIndex] - continuationBottomInset;
                            bool oversized = !row.IsHeader && box.BoxHeight + topInsets[cellIndex] + continuationBottomInset > pageHeight + .001d;
                            DocxSplittableCellBox? splittable;
                            if (lineIndices.TryGetValue((paragraph, box.SourceLineIndex), out int lineIndex))
                            {
                                var line = bands[lineIndex];
                                // The fallback places a tall stacked box below
                                // the paragraph's last line. Admit their measured
                                // frames independently when the box must continue.
                                bool separateStack = box.SourceLineIndex is null && top >= line.Bottom - .001d;
                                // An ordered paragraph can carry one drawing in an
                                // otherwise empty line whose frame is the box itself.
                                var owner = cell.TextLines[lineIndex];
                                bool fillsDrawingLine = Math.Abs(line.Top - top) <= .001d && Math.Abs(line.Bottom - bottom) <= .001d &&
                                    owner.SourceParagraph is { Images.Count: 0, InlineTextBoxes.Count: 1, DrawingOwners.Count: 0 } &&
                                    !DocxInlineLineGeometry.HasTextOrMath(owner);
                                splittable = oversized && (separateStack || fillsDrawingLine)
                                    ? MeasureOversizedBoxBreaks(box, boxIndex, rowHeight - cell.BaselineCorrection, boxCapacity) : null;
                                if (!separateStack || splittable is null)
                                {
                                    bands[lineIndex] = line with { Top = Math.Min(line.Top, top), Bottom = Math.Max(line.Bottom, bottom),
                                        IncludesStandaloneBlock = splittable is not null, SplittableBox = splittable };
                                    continue;
                                }
                            }
                            else
                            {
                                if (box.SourceLineIndex is not null ||
                                    row.IsHeader && (cell.Paragraphs[paragraph].EffectiveProperties.KeepRules.KeepNext == true ||
                                        paragraph > 0 && cell.Paragraphs[paragraph - 1].EffectiveProperties.KeepRules.KeepNext == true))
                                    return false;
                                splittable = oversized
                                    ? MeasureOversizedBoxBreaks(box, boxIndex, rowHeight - cell.BaselineCorrection, boxCapacity)
                                    : null;
                            }
                            bands.Add(new(top, bottom, paragraph, 0, 0, IncludesStandaloneBlock: true, SplittableBox: splittable));
                        }
                    }
                    if (cell.NestedRows.Count != 0 && nestedText is null)
                    {
                        // The planner can move a complete child table through the same
                        // source window as a line or box. Notes and unresolved drawing
                        // owners require a separate placement decision.
                        var sourceBlocks = DocxTableCellContent.GetBodyElements(row.Cells[cellIndex]);
                        if (sourceBlocks is [.., DocxParagraphElement { Paragraph.EffectiveProperties.KeepRules.KeepNext: true }])
                            return false;
                        if (!HasCompleteMeasuredChildRows(cell.NestedRows)) return false;
                        double cellTop = rowHeight - topInsets[cellIndex];
                        double cellBottom = cellTop - cell.UsedHeight;
                        int sourceBlock = 0, sourceParagraph = 0;
                        int nextRow = 0;
                        while (nextRow < cell.NestedRows.Count)
                        {
                            while (sourceBlock < sourceBlocks.Count && sourceBlocks[sourceBlock] is DocxParagraphElement)
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                sourceBlock++;
                                sourceParagraph++;
                            }
                            if (sourceBlock >= sourceBlocks.Count || sourceBlocks[sourceBlock] is not DocxTableElement childTable) return false;
                            int? precedingParagraph = null;
                            if (sourceBlock > 0 && sourceBlocks[sourceBlock - 1] is DocxParagraphElement
                                { Paragraph.EffectiveProperties.KeepRules.KeepNext: true })
                            {
                                // The next direct paragraph is beyond this child
                                // table. Its lines must not satisfy this keep.
                                precedingParagraph = sourceParagraph - 1;
                                keepsToChildren ??= new HashSet<int>?[laidOutCells.Count];
                                (keepsToChildren[cellIndex] ??= []).Add(precedingParagraph.Value);
                            }
                            sourceBlock++;
                            int? followingParagraph = sourceBlock < sourceBlocks.Count && sourceBlocks[sourceBlock] is DocxParagraphElement
                                ? sourceParagraph : null;
                            int firstRow = nextRow;
                            // A lone declared-height row already reserves its solid edges.
                            // Reuse that extent at the boundary with following prose.
                            bool useMeasuredEdges = followingParagraph.HasValue && childTable.Table.Rows is [var declaredRow] &&
                                HasPositiveDeclaredRowHeight(declaredRow);
                            if (!TryMeasureChildRows(cell.NestedRows, ref nextRow, cellBottom, cellTop,
                                out double bottom, out double top, shareRowEdges: useMeasuredEdges || childClosingInset > 0d)) return false;
                            double childCapacity = pageHeight - topInsets[cellIndex] - finalBottomInset;
                            if (childClosingInset == 0d && top - bottom <= childCapacity + .001d)
                            {
                                AddChildBand();
                                continue;
                            }
                            // Nested headings keep their source position. The outer
                            // table owns header repetition on continuation pages.
                            while (firstRow < nextRow)
                            {
                                int groupStart = firstRow;
                                if (!TryMeasureChildRows(cell.NestedRows, ref firstRow, cellBottom, cellTop,
                                    out bottom, out top, splitTable: true, allowTrailingKeep: followingParagraph.HasValue)) return false;
                                int? joinedParagraph = firstRow == nextRow && HasTrailingChildKeep(cell.NestedRows[firstRow - 1])
                                    ? followingParagraph : null;
                                if (top - bottom <= childCapacity + .001d)
                                {
                                    AddChildBand(following: joinedParagraph, closingInset: firstRow < nextRow ? childClosingInset : 0d);
                                    continue;
                                }
                                // An oversized group starts on a fresh page. Fitting
                                // merges within the group still stay together. The
                                // last measured part owns the terminal keep.
                                bool firstPart = true;
                                if (!TryMeasureOversizedChildGroup(cell.NestedRows, groupStart, firstRow,
                                    cellBottom, cellTop, childCapacity, (lower, upper, last) =>
                                    {
                                        bottom = lower;
                                        top = upper;
                                        AddChildBand(following: last ? joinedParagraph : null, startsOnFreshPage: firstPart);
                                        firstPart = false;
                                    })) return false;
                            }

                            void AddChildBand(int? following = null, bool startsOnFreshPage = false, double closingInset = 0d)
                            {
                                bands.Add(new(rowHeight - top, rowHeight - bottom, null, 0, 0,
                                    IncludesStandaloneBlock: true, StartsOnFreshPage: startsOnFreshPage,
                                    FollowingParagraph: following, PrecedingParagraph: precedingParagraph, ClosingInset: closingInset));
                                precedingParagraph = null;
                            }
                        }
                    }
                    bool hasStandaloneBlocks = bands.Count > sourceLines.Count;
                    if (hasStandaloneBlocks) bands.Sort(static (a, b) => a.Top.CompareTo(b.Top));
                    if (bands.Count == 0) return false;
                    int nextLine = 0;
                    int previousParagraph = -1;
                    for (int bandIndex = 0; bandIndex < bands.Count; bandIndex++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var span = bands[bandIndex];
                        if (!double.IsFinite(span.Top) || !double.IsFinite(span.Bottom) ||
                            span.Bottom > cell.UsedHeight + topInsets[cellIndex] + .001d) return false;
                        if (hasStandaloneBlocks && span.Paragraph is { } paragraph)
                        {
                            if (paragraph < previousParagraph || paragraph >= sourceParagraphs.Count) return false;
                            previousParagraph = paragraph;
                        }
                        if (span.LineCount == 0) bands[bandIndex] = span with { FirstLine = nextLine };
                        else if (span.FirstLine != nextLine) return false;
                        nextLine += span.LineCount;
                    }
                    if (hasStandaloneBlocks && !row.IsHeader &&
                        !TryJoinDrawingKeepGroups(sourceParagraphs, bands, emptyFrameHeight - topInsets[cellIndex],
                            keepsToChildren?[cellIndex])) return false;
                    double previousBottom = 0d;
                    foreach (var span in bands)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (span.Top < previousBottom - .001d) return false;
                        previousBottom = span.Bottom;
                    }
                    bounds[cellIndex] = bands;
                }
                var result = new List<DocxCellOwnedRowFragment>();
                var starts = new double[laidOutCells.Count];
                var nextBands = new int[laidOutCells.Count];
                var continuingBoxTops = new double?[laidOutCells.Count];
                double capacity = firstCapacity;
                while (true)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (result.Count >= MaxTableRowFragments) return false;
                    double remainingContentHeight = 0d;
                    for (int cellIndex = 0; cellIndex < laidOutCells.Count; cellIndex++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var cell = laidOutCells[cellIndex];
                        if (nextBands[cellIndex] < bounds[cellIndex].Count)
                            remainingContentHeight = Math.Max(remainingContentHeight, cell.UsedHeight + topInsets[cellIndex] - starts[cellIndex]);
                    }
                    // A complete final fragment shares the following row's edge.
                    // Earlier page fragments still own the full exposed bottom band.
                    double rowBottomPadding = remainingContentHeight + finalBottomInset <= capacity + .001d
                        ? finalBottomInset : continuationBottomInset;
                    double height = 0d;
                    bool more = false;
                    var windows = new DocxCellSourceWindow[laidOutCells.Count];
                    for (int cellIndex = 0; cellIndex < laidOutCells.Count; cellIndex++)
                    {
                        var cell = laidOutCells[cellIndex];
                        var bands = bounds[cellIndex];
                        var nestedText = nestedTextSources?[cellIndex];
                        var sourceLines = nestedText?.TextLines ?? cell.TextLines;
                        var sourceParagraphs = nestedText?.Cell.Paragraphs ?? cell.Paragraphs;
                        int sourceLineCount = bands.Count == 0 ? 0 : bands[^1].FirstLine + bands[^1].LineCount;
                        int first = nextBands[cellIndex], end = first;
                        if (first == bands.Count)
                        {
                            windows[cellIndex] = new(starts[cellIndex], 0d, sourceLineCount, 0, 0d, UsesNestedTextLines: nestedText is not null);
                            continue;
                        }
                        while (end < bands.Count && bands[end].Bottom - starts[cellIndex] + rowBottomPadding + bands[end].ClosingInset <= capacity + .001d)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (bands[end].StartsOnFreshPage && (end > first || result.Count == 0 && capacity < pageHeight - .001d)) break;
                            end++;
                        }
                        double emptyContentHeight = emptyFrameHeight - topInsets[cellIndex];
                        int firstLine = bands[first].FirstLine;
                        int endLine = end == bands.Count ? sourceLineCount : bands[end].FirstLine;
                        // Word permits progress when moving the opening
                        // paragraph would retry the same split on another page.
                        // Earlier cell or body content can justify moving it.
                        int? firstParagraphOnFreshPage = !row.CantSplit && sourceColumnCount == 1 &&
                            (result.Count > 0 || !frameContainsNonHeadingContent) && bands[first].LineCount > 0
                            ? bands[first].Paragraph : null;
                        int keptEnd = ResolveKeepBoundary(sourceParagraphs, sourceLines, firstLine, endLine, emptyContentHeight,
                            keepsToChildren?[cellIndex], naturalNestedRow: nestedText is not null,
                            firstParagraphOnFreshPage: firstParagraphOnFreshPage);
                        double ownedTop = continuingBoxTops[cellIndex] ?? bands[first].Top;
                        double? insideBoxCut = null;
                        if (keptEnd != endLine)
                        {
                            if (row.IsHeader) return false;
                            while (end > first &&
                                (bands[end - 1].FirstLine >= keptEnd || bands[end - 1].FirstLine + bands[end - 1].LineCount > keptEnd))
                                end--;
                            endLine = end == bands.Count ? sourceLineCount : bands[end].FirstLine;
                        }
                        else if (end < bands.Count && bands[end].SplittableBox is { } box)
                        {
                            double limit = starts[cellIndex] + capacity - rowBottomPadding;
                            double minimum = end == first ? ownedTop : bands[end].Top;
                            foreach (var child in box.OccupiedChildren)
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                if (limit <= child.Top + .001d) break;
                                if (limit >= child.Bottom - .001d) continue;
                                limit = child.Top;
                                break;
                            }
                            if (limit > minimum + .001d) insideBoxCut = limit;
                        }
                        if (end == first && insideBoxCut is null)
                        {
                            double firstBandHeight = bands[first].Bottom - starts[cellIndex];
                            // A complete drawing can wait while another cell advances.
                            // A fragment with no progress in any cell still falls back.
                            if (row.IsHeader || !bands[first].IncludesStandaloneBlock ||
                                bands[first].SplittableBox is null && firstBandHeight + continuationBottomInset > pageHeight + .001d)
                                return false;
                            windows[cellIndex] = new(starts[cellIndex], 0d, firstLine, 0, 0d);
                            more = true;
                            continue;
                        }
                        bool complete = end == bands.Count;
                        double cut = complete ? cell.UsedHeight + topInsets[cellIndex] : (insideBoxCut ?? bands[end].Top) - topInsets[cellIndex];
                        double contentHeight = (complete ? cell.UsedHeight + topInsets[cellIndex] : insideBoxCut ?? bands[end - 1].Bottom) - starts[cellIndex];
                        // The child table closes inside the outer row's own bottom band.
                        double closingInset = end > first && insideBoxCut is null ? bands[end - 1].ClosingInset : 0d;
                        double occupied = contentHeight + rowBottomPadding + closingInset;
                        if (!double.IsFinite(occupied) || occupied <= 0d || occupied > capacity + .001d) return false;
                        height = Math.Max(height, occupied);
                        // Source visibility excludes padding: a taller neighbor cannot expose
                        // the next object through the reserved bottom inset.
                        int leadingBoxIndex = continuingBoxTops[cellIndex] is null ? -1 : bands[first].SplittableBox!.Index;
                        int trailingBoxIndex = insideBoxCut is null ? -1 : bands[end].SplittableBox!.Index;
                        windows[cellIndex] = new(starts[cellIndex], contentHeight, firstLine, endLine - firstLine,
                            ownedTop - starts[cellIndex], leadingBoxIndex, trailingBoxIndex, CompletesContent: complete,
                            UsesNestedTextLines: nestedText is not null);
                        starts[cellIndex] = cut;
                        nextBands[cellIndex] = end;
                        continuingBoxTops[cellIndex] = insideBoxCut;
                        more |= !complete;
                    }
                    if (height <= 0d) return false;
                    if (hasAlignedCells && result.Count == 0)
                    {
                        // The first fragment aligns admitted lines within its physical height,
                        // including any authored minimum. Continued cells start at the top.
                        height = Math.Max(height, firstFragmentMinimum);
                        for (int cellIndex = 0; cellIndex < windows.Length; cellIndex++)
                        {
                            var window = windows[cellIndex];
                            double extra = Math.Max(0d, height - rowBottomPadding - window.Height);
                            windows[cellIndex] = window with { VerticalOffset = ResolveVerticalContentOffset(row.Cells[cellIndex], extra) };
                        }
                    }
                    result.Add(new(height, windows));
                    if (!more) break;
                    capacity = pageHeights is not null && result.Count < pageHeights.Count ? pageHeights[result.Count] :
                        resolveStaticContinuationCapacity is null ? pageHeight : Math.Min(pageHeight,
                            resolveStaticContinuationCapacity(result.Count) - repeatedHeaderHeight);
                }
                fragments = result;
                return result.Count > 1;
            }

            double ResolveUniformChildClosingInset(IReadOnlyList<DocxTableRowLayout> rows)
            {
                double? width = null;
                foreach (var child in rows)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (child.IsHeader) return 0d;
                    foreach (var cell in child.Cells)
                    {
                        if (cell.Cell.ParticipatesInVerticalMerge) return 0d;
                        var bottom = DocxTableBorderGeometry.Find(cell.VisualCell.Borders, "bottom");
                        if (DocxTableBorderGeometry.Classify(bottom?.Value) != DocxTableBorderKind.Single) return 0d;
                        double edge = DocxTableBorderGeometry.ResolveVisibleWidth(bottom);
                        if (width is { } known && edge != known) return 0d;
                        width = edge;
                    }
                }
                return width.GetValueOrDefault() * paragraphSpacingScale;
            }

            DocxTableCellLayout? TryUseNestedTextLines(DocxTableCell outerCell, DocxTableRowLayout child)
            {
                // A sole plain-text child can consume the parent cell's existing
                // line windows. Keep independent child blocks, merged cells and
                // paint which requires more than a line window on the row path.
                var blocks = DocxTableCellContent.GetBodyElements(outerCell);
                if (blocks.Count == 0 || blocks[0] is not DocxTableElement ||
                    blocks.Count != 1 && (blocks.Count != 2 || !DocxTableCellContent.IsTerminalNestedTableMark(outerCell, blocks, 1, cancellationToken)) ||
                    child.CantSplit || child.IsHeader || child.RevisionCount != 0 || child.BookmarkAnchors is { Count: > 0 } ||
                    !HasAutomaticTableRowHeight(child.DeclaredHeightPoints, child.HeightRuleValue) ||
                    child.Cells is not [var cell] || !DocxMathParagraphPolicy.IsSupportedCellProperties(cell.Cell) ||
                    cell.Cell.VerticalAlignment != DocxTableCellVerticalAlignment.Top ||
                    cell.InlineImages.Count != 0 || cell.InlineTextBoxes.Count != 0 || cell.NestedRows.Count != 0 ||
                    cell.DrawingAnchors.Count != 0 || cell.HiddenMarkBookmarks is not null ||
                    cell.Cell.Borders.Any(border => DocxTableBorderGeometry.ResolveVisibleWidth(border) > 0d) ||
                    cell.Cell.Paragraphs.Any(paragraph => paragraph is { InlineReferences.Count: > 0 } or { Equations.Count: > 0 } or
                        { Hyperlinks.Count: > 0 } or { CommentRanges.Count: > 0 } or
                        { BookmarkAnchors.Count: > 0 } or { EffectiveProperties.KeepRules.KeepLines: true }) ||
                    cell.TextLines.Count < 2 || !HasCompleteMeasuredChildRows([child])) return null;
                return cell;
            }

            bool HasCompleteMeasuredChildRows(IReadOnlyList<DocxTableRowLayout> rows) =>
                DocxTableCellClipGeometry.HasCompleteMeasuredRows(rows, cancellationToken,
                    inspectCell: static child => child.InlineTextBoxes.Count == 0 && child.DrawingAnchors.Count == 0 &&
                        child.Cell.Paragraphs.All(paragraph => paragraph.InlineReferences.Count == 0));

            DocxSplittableCellBox? MeasureOversizedBoxBreaks(DocxInlineTextBoxLayout box, int index, double rowTop, double capacity)
            {
                var occupied = MeasureBoxBands(box, rowTop, capacity, allowTableCuts: false);
                if (occupied is null) return null;
                // A whole table or touching child envelopes can fill an
                // impossible window. Retry using the measured shared row edges
                // when the child's content was inside the authored box.
                if (box.TableRows.Count != 0 && double.IsFinite(capacity) && capacity > 0d &&
                    occupied.Any(band => band.Bottom - band.Top > capacity + .001d) &&
                    TryReadInlineBoxExtent(box.TextBox, out _, out double authoredHeight) &&
                    box.BoxHeight <= authoredHeight * box.PrintScale + .001d &&
                    HasCompleteMeasuredChildRows(box.TableRows) &&
                    MeasureBoxBands(box, rowTop, capacity, allowTableCuts: true) is { } divided &&
                    divided.All(band => band.Bottom - band.Top <= capacity + .001d))
                    occupied = divided;
                return new(index, occupied);
            }

            List<(double Top, double Bottom)>? MeasureBoxBands(DocxInlineTextBoxLayout box, double rowTop, double capacity,
                bool allowTableCuts)
            {
                var occupied = new List<(double Top, double Bottom)>(box.TextLines.Count + box.InlineImages.Count + box.TableRows.Count);
                foreach (var line in box.TextLines)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lower, out double upper) || !InsideBox(lower, upper)) return null;
                    double top = rowTop - upper;
                    if (occupied.Count != 0 && top < occupied[^1].Top - .001d) return null;
                    occupied.Add((top, rowTop - lower));
                }
                foreach (var image in box.InlineImages)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    double upper = image.Y + image.Height;
                    if (!InsideBox(image.Y, upper)) return null;
                    occupied.Add((rowTop - upper, rowTop - image.Y));
                }
                int nextRow = 0;
                while (nextRow < box.TableRows.Count)
                {
                    int firstRow = nextRow;
                    if (!TryMeasureChildRows(box.TableRows, ref nextRow, box.BoxTop - box.BoxHeight, box.BoxTop,
                        out double bottom, out double top, shareRowEdges: allowTableCuts)) return null;
                    if (!allowTableCuts || top - bottom <= capacity + .001d)
                    {
                        occupied.Add((rowTop - top, rowTop - bottom));
                        continue;
                    }
                    while (firstRow < nextRow)
                    {
                        int groupStart = firstRow;
                        if (!TryMeasureChildRows(box.TableRows, ref firstRow, box.BoxTop - box.BoxHeight, box.BoxTop,
                            out bottom, out top, splitTable: true)) return null;
                        if (top - bottom <= capacity + .001d)
                            occupied.Add((rowTop - top, rowTop - bottom));
                        else if (!TryMeasureOversizedChildGroup(box.TableRows, groupStart, firstRow,
                            box.BoxTop - box.BoxHeight, box.BoxTop, capacity,
                            (lower, upper, _) => occupied.Add((rowTop - upper, rowTop - lower)))) return null;
                    }
                }
                if (occupied.Count == 0) return null;
                if (box.InlineImages.Count != 0 || box.TableRows.Count != 0)
                    occupied.Sort(static (a, b) => a.Top.CompareTo(b.Top));

                // Intersecting children share the same continuation window.
                int merged = 1;
                for (int i = 1; i < occupied.Count; i++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var next = occupied[i];
                    var previous = occupied[merged - 1];
                    if (next.Top < previous.Bottom - .001d)
                        occupied[merged - 1] = (previous.Top, Math.Max(previous.Bottom, next.Bottom));
                    else
                        occupied[merged++] = next;
                }
                occupied.RemoveRange(merged, occupied.Count - merged);
                return occupied;

                bool InsideBox(double lower, double upper) => double.IsFinite(lower) && double.IsFinite(upper) &&
                    upper > lower && upper <= box.BoxTop + .001d && lower >= box.BoxTop - box.BoxHeight - .001d;
            }

            bool TryMeasureOversizedChildGroup(IReadOnlyList<DocxTableRowLayout> rows, int first, int end,
                double containerBottom, double containerTop, double capacity, Action<double, double, bool> addPart)
            {
                while (first < end)
                {
                    int partStart = first;
                    if (!TryMeasureChildRows(rows, ref first, containerBottom, containerTop,
                        out double bottom, out double top, splitTable: true, joinKeptRows: false)) return false;
                    if (top - bottom <= capacity + .001d)
                    {
                        addPart(bottom, top, first == end);
                        continue;
                    }
                    // Slice only the overheight connected merge. The restart
                    // owns whole content, and its decoration follows the cut.
                    while (partStart < first)
                    {
                        if (!TryMeasureChildRows(rows, ref partStart, containerBottom, containerTop,
                            out bottom, out top, splitTable: true, joinKeptRows: false, sliceMerges: true) ||
                            top - bottom > capacity + .001d) return false;
                        addPart(bottom, top, partStart == end);
                    }
                }
                return true;
            }

            bool TryMeasureChildRows(IReadOnlyList<DocxTableRowLayout> rows, ref int nextRow,
                double containerBottom, double containerTop, out double bottom, out double top,
                bool splitTable = false, bool joinKeptRows = true, bool allowTrailingKeep = false, bool sliceMerges = false,
                bool shareRowEdges = false)
            {
                int table = rows[nextRow].Table.TableIndex;
                bottom = double.PositiveInfinity;
                top = double.NegativeInfinity;
                double mergeBottom = double.PositiveInfinity;
                bool needsFollowingRow;
                do
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var childRow = rows[nextRow++];
                    double rowTop = childRow.Y + childRow.Height;
                    if (!double.IsFinite(childRow.Y) || !double.IsFinite(rowTop) || rowTop <= childRow.Y ||
                        childRow.Y < containerBottom - .001d || rowTop > containerTop + .001d) return false;
                    bottom = Math.Min(bottom, childRow.Y);
                    top = Math.Max(top, rowTop);
                    foreach (var childCell in childRow.Cells)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (splitTable && childCell.IsVerticalMergeContinuation &&
                            (childCell.VerticalMergeOwner?.CoveredBottom is not { } coveredBottom ||
                             !sliceMerges && coveredBottom < mergeBottom - .001d)) return false;
                        bool restart = splitTable && childCell.Cell.IsVerticalMergeRestart;
                        var borders = childCell.VisualCell.Borders;
                        // Solid borders share the cut between complete rows. The
                        // painter resolves the exposed edges on each page.
                        bool sharedEdge = (splitTable || shareRowEdges) && borders.All(border => DocxTableBorderGeometry.Classify(border.Value)
                            is DocxTableBorderKind.Single or DocxTableBorderKind.Suppressed);
                        if (sliceMerges && (restart || childCell.IsVerticalMergeContinuation) && !sharedEdge) return false;
                        if (sliceMerges && restart)
                        {
                            if (!IsStaticTopAlignedMergeSource(childCell.Cell) ||
                                !HasContainedInlineFrames([], childCell.InlineImages, childRow.Y, rowTop, cancellationToken)) return false;
                            foreach (var line in childCell.TextLines)
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) continue;
                                if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lower, out double upper) ||
                                    lower < childRow.Y - .001d || upper > rowTop + .001d) return false;
                            }
                            continue;
                        }
                        if (restart) mergeBottom = Math.Min(mergeBottom, childCell.Y);
                        double edge = sharedEdge ? 0d : borders.Select(DocxTableBorderGeometry.ResolveVisibleWidth).DefaultIfEmpty().Max();
                        bottom = Math.Min(bottom, childCell.Y - edge);
                        top = Math.Max(top, childCell.Y + childCell.Height + edge);
                    }
                    // A merge must reach its measured bottom before a cut. A
                    // trailing keep joins the following row in the same table.
                    needsFollowingRow = splitTable && (mergeBottom < childRow.Y - .001d || joinKeptRows && HasTrailingChildKeep(childRow));
                }
                while ((!splitTable || needsFollowingRow) && nextRow < rows.Count && rows[nextRow].Table.TableIndex == table);
                if (needsFollowingRow && (!allowTrailingKeep || mergeBottom < rows[nextRow - 1].Y - .001d)) return false;
                bottom = Math.Max(bottom, containerBottom);
                top = Math.Min(top, containerTop);
                return double.IsFinite(bottom) && double.IsFinite(top) && top > bottom;
            }

            static bool HasTrailingChildKeep(DocxTableRowLayout row) => row.Cells.Any(cell =>
                cell.Cell.Paragraphs is [.., { EffectiveProperties.KeepRules.KeepNext: true }]);

            bool TryJoinDrawingKeepGroups(IReadOnlyList<DocxParagraph> paragraphs, List<DocxCellAdmissionBand> bands, double capacity,
                IReadOnlySet<int>? keepsToChildren)
            {
                int write = 0;
                for (int first = 0; first < bands.Count;)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var group = bands[first];
                    bool hasOversizedBox = group.SplittableBox is not null;
                    int end = first + 1;
                    if (group.FollowingParagraph is { } following &&
                        (end >= bands.Count || bands[end].Paragraph != following)) return false;
                    int? paragraph = group.FollowingParagraph ?? group.Paragraph;
                    while (paragraph is { } owner && end < bands.Count && bands[end].Paragraph is { } next &&
                        (next == owner || next == owner + 1 && KeepsNextParagraph(paragraphs, owner, keepsToChildren)))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var band = bands[end++];
                        hasOversizedBox |= band.SplittableBox is not null;
                        group = group with { Bottom = Math.Max(group.Bottom, band.Bottom), LineCount = group.LineCount + band.LineCount,
                            IncludesStandaloneBlock = group.IncludesStandaloneBlock || band.IncludesStandaloneBlock };
                        paragraph = next;
                    }
                    // A tall child's first measured group can keep its own
                    // page boundary if it cannot share a fitted source window.
                    bool joinsChild = paragraph is { } predecessor && end < bands.Count && !hasOversizedBox &&
                        bands[end] is { PrecedingParagraph: { } source, FollowingParagraph: null, StartsOnFreshPage: false } child &&
                        source == predecessor && child.Top >= group.Bottom - .001d && child.Bottom - group.Top <= capacity + .001d;
                    if (joinsChild)
                    {
                        group = group with { Bottom = Math.Max(group.Bottom, bands[end].Bottom), IncludesStandaloneBlock = true };
                        end++;
                    }
                    // Plain text uses its established keep and widow rules. A
                    // fitting chain with a drawing also owns its complete frame.
                    double groupHeight = group.Bottom - group.Top;
                    if ((paragraph != group.Paragraph || joinsChild) && group.IncludesStandaloneBlock && !hasOversizedBox &&
                        groupHeight <= capacity + .001d)
                        bands[write++] = group;
                    else
                    {
                        // When both sides are measured but cannot fit together
                        // on an empty page, retain their original source bands.
                        // The normal keep-lines and widow rules still apply.
                        if (group.FollowingParagraph.HasValue && (hasOversizedBox || !double.IsFinite(capacity) ||
                            capacity <= 0d || !double.IsFinite(groupHeight) || groupHeight <= capacity + .001d))
                            return false;
                        for (int index = first; index < end; index++) bands[write++] = bands[index];
                    }
                    first = end;
                }
                bands.RemoveRange(write, bands.Count - write);
                return true;
            }

            // A median pitch describes capacity, not the origin of every line.
            // Prefix objects and paragraph metrics can change that origin. Consume
            // source only up to a complete measured continuation frame. Unknown or
            // incompatible parallel frames retain the existing fragmentation policy.
            bool TryResolveMeasuredBoundaries(double firstHeight, double pageHeight, double pitch,
                out IReadOnlyList<double> boundaries)
            {
                boundaries = [];
                var cuts = new List<double>();
                double consumed = 0d;
                double capacity = firstHeight + firstFragmentHeight - FloorTableRowFragmentHeightToPitch(firstFragmentHeight, pitch);
                while (rowHeight - consumed > capacity + .001d)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cuts.Count >= MaxTableRowFragments - 1) return false;
                    double raw = consumed + FloorTableRowFragmentHeightToPitch(capacity, pitch);
                    double oldBottom = rowHeight - raw, cut = double.PositiveInfinity;
                    foreach (var (_, lines, _, _, _, _, _) in laidOutCells)
                    {
                        foreach (var line in lines)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (line.BaselineY >= oldBottom) continue;
                            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out _, out double top)) return false;
                            cut = Math.Min(cut, rowHeight - top);
                        }
                    }
                    if (Math.Abs(raw - cut) < .001d) cut = raw;
                    if (!double.IsFinite(cut) || cut <= consumed + .001d || cut > consumed + capacity + .001d) return false;
                    double bottom = rowHeight - cut, start = rowHeight - consumed;
                    bool hasEarlier = false, hasLater = false;
                    foreach (var (paragraphs, lines, _, _, _, _, _) in laidOutCells)
                    {
                        foreach (var line in lines)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (line.BaselineY >= start + .001d) continue;
                            if (!DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lower, out double upper)) return false;
                            if (line.BaselineY >= oldBottom)
                            {
                                if (lower < bottom - .001d) return false;
                                hasEarlier = true;
                            }
                            else
                            {
                                if (upper > bottom + .001d) return false;
                                hasLater = true;
                            }
                        }
                        int first = 0, end = 0;
                        while (first < lines.Count && lines[first].BaselineY >= start + .001d) first++;
                        end = first;
                        while (end < lines.Count && lines[end].BaselineY >= bottom) end++;
                        if (ResolveKeepBoundary(paragraphs, lines, first, end) != end) return false;
                    }
                    if (!hasEarlier || !hasLater) return false;
                    cuts.Add(cut);
                    consumed = cut;
                    capacity = pageHeight;
                }
                boundaries = cuts;
                return cuts.Count != 0;
            }
        }
    }

    private static bool CanUsePrintedReviewTextTableFrame(DocxTable table) =>
        table.Rows.All(row => !row.CantSplit && CanUseNaturalTextRowFragments(row));

    private static bool CanUseNaturalTextRowFragments(DocxTableRow row)
    {
        if (row.IsHeader || !HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue))
            return false;
        foreach (DocxTableCell cell in row.Cells)
        {
            if (!HasNaturalReviewCellLineMetrics(cell)) return false;
            DocxParagraph paragraph = ((DocxParagraphElement)DocxTableCellContent.GetBodyElements(cell)[0]).Paragraph;
            if (paragraph.Equations.Count != 0 || paragraph.KeepRules.KeepNext == true) return false;
        }
        return true;
    }

    private static DocxPageNumber? ResolveTableHeaderPageNumber(int rowIndex, DocxPageNumber? pageNumber,
        IReadOnlyList<DocxPageNumber?>? headerSourcePages) =>
        headerSourcePages is not null && rowIndex < headerSourcePages.Count && headerSourcePages[rowIndex] is { } headerPage
            ? headerPage : pageNumber;

    private static DocxTableLayoutFrame CreateTableLayoutFrame(
        DocxTable table,
        int tableIndex,
        int sourceBlockIndex,
        double x,
        double availableWidth,
        double pageContentHeight,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        CancellationToken cancellationToken,
        DocxPageNumber? pageNumber,
        int? pageCount,
        double paragraphSpacingScale,
        IReadOnlyDictionary<string, string>? commentMarkerLabels = null,
        bool adjustAlignedMinimumMargins = false,
        double? alignedMinimumAvailableHeight = null,
        bool allowAutomaticMinimumGridPlacement = false,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null,
        bool anchorAuthoredCellText = true,
        IReadOnlyList<DocxPageNumber?>? headerSourcePages = null,
        IReadOnlyDictionary<DocxTableCell, DocxCellWrapClearance>? cellWrapClearances = null,
        double? physicalPageWidth = null, bool fitLaterColumnToPaper = false, double? physicalBodyHeight = null,
        bool isNestedInCell = false, bool fitStandalonePictures = false, bool separateNestedBorders = false,
        bool separateBodyRows = false, bool isBodyTable = false)
    {
        DocxResolvedTableGrid ordinaryGrid = ResolveTableGrid(table, x, availableWidth, paragraphSpacingScale,
            textMeasurer, defaultTabStopPoints, pageNumber, pageCount, commentMarkerLabels, mathEquations,
            cancellationToken, anchorAuthoredCellText, headerSourcePages, physicalPageWidth, fitLaterColumnToPaper,
            isNestedInCell, fitStandalonePictures, isBodyTable);
        DocxSeparatedTableBorder? separatedBorder = null;
        DocxResolvedTableGrid grid = ordinaryGrid;
        bool separateBorders = isNestedInCell ? separateNestedBorders :
            adjustAlignedMinimumMargins && allowAutomaticMinimumGridPlacement && (table.Rows.Count == 1 || separateBodyRows);
        if (separateBorders && !ordinaryGrid.PlacesCellsRightToLeft && paragraphSpacingScale == 1d &&
            ResolveSeparatedTableGrid(table, ordinaryGrid, x, availableWidth, isNestedInCell, cancellationToken, out var border) is { } separatedGrid)
        {
            separatedBorder = border;
            grid = separatedGrid;
        }
        double? parentCellContentWidth = isNestedInCell && table.EffectivePreferredWidth.Kind == DocxTableWidthKind.Percent
            ? availableWidth : null;
        var sourceMeasurements = paragraphSpacingScale is > 0d and < 1d
            ? new DocxTableRowMeasurement[table.Rows.Count] : [];
        var tableContext = new DocxTableLayoutContext(
            tableIndex,
            sourceBlockIndex,
            table.Rows.Count,
            table.ColumnWidthsPoints.Count,
            table.ColumnWidthsPoints.Sum() * paragraphSpacingScale,
            table.HasExplicitGrid,
            grid.ResolvedColumnWidths,
            grid.TargetTableWidth,
            grid.TableX,
            table.PreferredWidthPoints,
            table.PreferredWidthValue,
            table.PreferredWidthType,
            table.IndentPoints,
            table.CellSpacingPoints,
            table.LayoutValue,
            table.Revisions) { PageCount = pageCount, PageContentHeight = pageContentHeight, MathEquations = mathEquations, CancellationToken = cancellationToken,
                SourceMeasurements = sourceMeasurements, CellWrapClearances = cellWrapClearances,
                HasCellLineOrSquareWrap = cellWrapClearances?.Values.Any(clearance => clearance.MergedBox is null) == true,
                ParentCellContentWidth = parentCellContentWidth, FitsNestedPictures = grid.FitsNestedPictures,
                SeparatedBorder = separatedBorder, PlacesCellsRightToLeft = grid.PlacesCellsRightToLeft };
        var rowHeights = new double[table.Rows.Count];
        var rowBottomMargins = new double[table.Rows.Count];
        var boundaryMinimumRowHeights = new double[table.Rows.Count];
        bool nestedSeparationDeclined = false;
        HashSet<int>? oversizedKeptRows = null;
        var mergeSpans = adjustAlignedMinimumMargins && alignedMinimumAvailableHeight is not null && textMeasurer is not null
            ? FindCompleteMergeSpans(table, mathEquations, cancellationToken,
                allowCenteredSource: allowAutomaticMinimumGridPlacement && paragraphSpacingScale == 1d && !table.HasFloatingPosition) : [];
        var unexpandedRowHeights = mergeSpans.Count == 0 ? [] : new double[table.Rows.Count];
        bool allowDeclaredTopMargins = allowAutomaticMinimumGridPlacement &&
            IsEligibleDeclaredTopContentTable(table, textMeasurer, paragraphSpacingScale);
        bool[] declaredTopContentClips = allowDeclaredTopMargins ? new bool[table.Rows.Count] : [];
        double MeasureTableRowHeight(DocxTableRow row, IReadOnlyList<double> effectiveColumns, double scale, bool isLastRow, int rowIndex)
        {
            var rowPageNumber = ResolveTableHeaderPageNumber(rowIndex, pageNumber, headerSourcePages);
            double[] cellWidths = GetTableRowCellWidths(row, effectiveColumns, scale);
            double rowTopPadding = ResolveTableRowTopPadding(row, paragraphSpacingScale);
            bool canDiscardAfter = CanDiscardTableRowAfterSpacing(row);
            bool containsMath = false;
            double minimumContentHeight = 0d;
            double unexpandedContentHeight = 0d;
            double independentContentHeight = 0d;
            bool hasIndependentRowFloor = false;
            var cellContentHeights = sourceMeasurements.Length == 0 ? [] : new double[row.Cells.Count];
            double contentHeight = row.Cells
                .Select((cell, columnIndex) =>
                {
                    DocxTableCellContentHeight measured = MeasureTableCellContentHeight(cell, cellWidths[columnIndex], textMeasurer, defaultTabStopPoints, rowTopPadding, rowPageNumber, pageCount, paragraphSpacingScale, mathEquations, cancellationToken, parentCellContentWidth, grid.FitsNestedPictures,
                        separatesNestedBorders: tableContext.SeparatedBorder is not null);
                    nestedSeparationDeclined |= measured.NestedSeparationDeclined;
                    double full = measured.Resolve(adjustAlignedMinimumMargins && paragraphSpacingScale == 1d &&
                        IsEligibleTableMinimumCell(table, row, cell, textMeasurer));
                    if (cellWrapClearances?.GetValueOrDefault(cell) is { } clearance)
                        full = clearance.SquareRectangle is { } square ? Math.Max(full, square.ContentHeight) : full + clearance.Amount;
                    if (cellContentHeights.Length != 0) cellContentHeights[columnIndex] = full;
                    double unexpanded = full;
                    if (textMeasurer is not null && mergeSpans.TryGetValue(cell, out var span))
                    {
                        span.RequiredHeight = full;
                        if (cellWrapClearances?.GetValueOrDefault(cell)?.MergedBox is { } box &&
                            tableContext.SeparatedBorder is null)
                        {
                            var terminal = table.Rows[span.LastRow];
                            // The positioned exclusion supplies the span floor. Only the
                            // terminal row contributes the clearance below that exclusion.
                            double boxContentHeight = box.Depth + ResolveTableRowBottomPadding(terminal, paragraphSpacingScale);
                            double boxHeight = ResolveTableRowHeight(terminal, boxContentHeight,
                                paragraphSpacingScale, span.LastRow == table.Rows.Count - 1);
                            span.RequiredHeight = Math.Max(full, boxHeight);
                        }
                        unexpanded = MeasureMergeCellMarkHeight(cell, rowTopPadding, paragraphSpacingScale, textMeasurer) ??
                            MeasureTableCellContentHeight(cell, cellWidths[columnIndex], textMeasurer,
                                defaultTabStopPoints, rowTopPadding, rowPageNumber, pageCount, paragraphSpacingScale,
                                mathEquations: null, cancellationToken, parentCellContentWidth, grid.FitsNestedPictures).Resolve(false);
                    }
                    else
                    {
                        // A non-spanning source owns this row's floor.
                        // Complete merged content belongs to the span,
                        // including wrapped prose and pictures, not row1.
                        independentContentHeight = Math.Max(independentContentHeight, full);
                        hasIndependentRowFloor = true;
                    }
                    unexpandedContentHeight = Math.Max(unexpandedContentHeight, unexpanded);
                    minimumContentHeight = Math.Max(minimumContentHeight,
                        Math.Max(0d, full - (canDiscardAfter ? measured.TrailingAfterSpacing : 0d)));
                    containsMath |= measured.ContainsMath;
                    return full;
                })
                .DefaultIfEmpty(0d)
                .Max();
            bool eligibleTopRow = adjustAlignedMinimumMargins && allowDeclaredTopMargins &&
                !HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue) &&
                (string.Equals(row.HeightRuleValue, "exact", StringComparison.OrdinalIgnoreCase) ||
                    contentHeight <= row.HeightPoints!.Value + rowTopPadding);
            if (allowDeclaredTopMargins) declaredTopContentClips[rowIndex] = eligibleTopRow;
            double bottomMargin = adjustAlignedMinimumMargins
                ? ResolveAlignedMinimumRowBottomMargin(table, row, textMeasurer, paragraphSpacingScale, contentHeight,
                    allowTopRow: eligibleTopRow) : 0d;
            rowBottomMargins[rowIndex] = bottomMargin;
            if (sourceMeasurements.Length != 0) sourceMeasurements[rowIndex] = new(row, cellContentHeights);
            double fullHeight = ResolveTableRowHeight(row, contentHeight, paragraphSpacingScale, isLastRow, bottomMargin);
            if (tableContext.SeparatedBorder is { } separation)
            {
                fullHeight += separation.RowTopInset(rowIndex, continuesOnPage: true);
                // The ordinary intermediate row includes one shared rule.
                // Separate cells own both rules, including at a page break.
                fullHeight += isLastRow ? separation.CellGap : separation.Width;
            }
            // A declared kept row and its overflowing content cannot fit even
            // on a fresh page. Word starts it on a physical page and clips it.
            if (physicalBodyHeight is { } bodyHeight && row.CantSplit && !row.IsHeader &&
                HasPositiveDeclaredRowHeight(row) && row.HeightPoints <= MaximumWordDeclaredRowHeight &&
                row.HeightPoints > bodyHeight + .001d && fullHeight > bodyHeight + .001d &&
                contentHeight > bodyHeight + .001d)
                (oversizedKeptRows ??= []).Add(rowIndex);
            if (unexpandedRowHeights.Length != 0)
                // Independent cells own row floors. Otherwise use the parsed
                // terminal mark, with the prior estimate for unknown markers.
                unexpandedRowHeights[rowIndex] = ResolveTableRowHeight(row,
                    hasIndependentRowFloor ? independentContentHeight : unexpandedContentHeight,
                    paragraphSpacingScale, isLastRow, bottomMargin);
            boundaryMinimumRowHeights[rowIndex] = canDiscardAfter && containsMath
                ? ResolveTableRowHeight(row, minimumContentHeight, paragraphSpacingScale, isLastRow, bottomMargin)
                : fullHeight;
            return fullHeight;
        }

        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            rowHeights[rowIndex] = MeasureTableRowHeight(table.Rows[rowIndex], grid.EffectiveColumns, grid.Scale,
                isLastRow: rowIndex == table.Rows.Count - 1, rowIndex: rowIndex);
        }

        if (separatedBorder is { } existing && (nestedSeparationDeclined ||
            rowHeights.Take(rowHeights.Length - 1).Any(height => !FitsLineAdvance(height + existing.ContinuationGap, pageContentHeight)) ||
            !FitsLineAdvance(rowHeights[^1], pageContentHeight)))
        {
            grid = ordinaryGrid;
            tableContext = tableContext with
            {
                ResolvedColumnWidths = grid.ResolvedColumnWidths, ResolvedTableWidth = grid.TargetTableWidth,
                TableX = grid.TableX, SeparatedBorder = null
            };
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                rowHeights[rowIndex] = MeasureTableRowHeight(table.Rows[rowIndex], grid.EffectiveColumns, grid.Scale,
                    isLastRow: rowIndex == table.Rows.Count - 1, rowIndex: rowIndex);
        }

        if (alignedMinimumAvailableHeight is { } mergeAvailable &&
            TryAdmitMergeSpans(unexpandedRowHeights, mergeSpans, Math.Min(mergeAvailable, pageContentHeight),
                cancellationToken, out var admittedRows, out var admittedSpans))
        {
            rowHeights = admittedRows;
            tableContext = tableContext with { AdmittedMergeSpanHeights = admittedSpans };
            Array.Copy(rowHeights, boundaryMinimumRowHeights, rowHeights.Length);
        }

        // Admit the new declared-margin geometry only when the complete table
        // fits the current body frame; page-boundary fragmentation keeps fallback.
        if (adjustAlignedMinimumMargins && alignedMinimumAvailableHeight is { } availableHeight &&
            rowHeights.Sum() > availableHeight)
        {
            adjustAlignedMinimumMargins = false;
            oversizedKeptRows = null;
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
                rowHeights[rowIndex] = MeasureTableRowHeight(table.Rows[rowIndex], grid.EffectiveColumns, grid.Scale,
                    isLastRow: rowIndex == table.Rows.Count - 1, rowIndex: rowIndex);
        }
        bool completeBodyFrame = adjustAlignedMinimumMargins &&
            alignedMinimumAvailableHeight is { } available && rowHeights.Sum() <= available;
        tableContext = tableContext with {
            AlignedMinimumRowBottomMargins = rowBottomMargins,
            AutomaticMinimumRowPlacement = completeBodyFrame &&
                IsEligibleAutomaticMinimumTable(table, textMeasurer, paragraphSpacingScale, allowAutomaticMinimumGridPlacement),
            AutomaticTopRowContentClip = completeBodyFrame && allowAutomaticMinimumGridPlacement &&
                IsEligibleAutomaticTopContentTable(table, textMeasurer, paragraphSpacingScale),
            DeclaredTopRowContentClips = completeBodyFrame ? declaredTopContentClips : []
        };

        return new DocxTableLayoutFrame(tableContext, grid.EffectiveColumns, grid.Scale, rowHeights, grid.TableX)
        { BoundaryMinimumRowHeights = boundaryMinimumRowHeights, OversizedKeptRows = oversizedKeptRows };
    }

    private static DocxResolvedTableGrid? ResolveSeparatedTableGrid(DocxTable table, DocxResolvedTableGrid grid,
        double frameX, double frameWidth, bool isNestedInCell, CancellationToken token, out DocxSeparatedTableBorder border)
    {
        border = default;
        if (ResolveSeparatedTableBorder(table, isNestedInCell, token) is not { } separation ||
            table.Rows[0].Cells.Count != grid.ResolvedColumnWidths.Count)
            return null;

        // Auto adds a gap at each edge and between tracks. A preferred
        // outer width instead reserves those gaps within the tracks.
        double ordinaryWidth = grid.ResolvedColumnWidths.Sum();
        int cellCount = grid.ResolvedColumnWidths.Count;
        double outerWidth = table.EffectivePreferredWidth.Kind == DocxTableWidthKind.Auto
            ? ordinaryWidth + 2d * separation.CellSpacing * (cellCount + 1) : grid.TargetTableWidth;
        double width = separation.Width;
        double tableX = grid.TableX;
        double left = width / 2d;
        double right = frameX + frameWidth - width / 2d;
        if (isNestedInCell)
        {
            if (tableX < frameX - .001d) return null;
            // Both half-strokes must fit inside the parent's content box.
            left = frameX + width / 2d;
            tableX = Math.Max(tableX, left);
            if (table.EffectivePreferredWidth.Kind == DocxTableWidthKind.Percent &&
                DocxTable.TryReadPercentWidth(table.PreferredWidthValue, out int percent) && percent is > 0 and <= 5000)
                outerWidth = Math.Min(frameWidth * percent / 5000d, right - tableX);
        }
        double usableWidth = outerWidth - 2d * separation.SideInset - (cellCount - 1) * separation.CellGap;
        if (ordinaryWidth <= 0d || usableWidth <= 0d || tableX < left ||
            tableX + outerWidth > right + .001d)
            return null;

        var innerColumns = grid.ResolvedColumnWidths.Select(column => column * usableWidth / ordinaryWidth).ToArray();
        if (innerColumns.Any(column => column <= width)) return null;
        border = separation;
        return grid with { TableX = tableX, TargetTableWidth = outerWidth, EffectiveColumns = innerColumns, Scale = 1d, ResolvedColumnWidths = innerColumns };
    }

    private static DocxSeparatedTableBorder? ResolveSeparatedTableBorder(DocxTable table, bool isNestedInCell, CancellationToken token)
    {
        if (table is not { UniformOuterBorder: { } rule, Rows: [var first, ..], HasExplicitGrid: true,
                HasFloatingPosition: false, Alignment: DocxTextAlignment.Left, Revisions.Count: 0 } ||
            isNestedInCell && table.Rows.Count != 1 ||
            table.ResolveCellSpacing(first) is not (> 0d and double spacing) ||
            DocxTableBorderGeometry.ResolveVisibleWidth(rule) is not (> 0d and double width))
            return null;

        bool singleRow = table.Rows.Count == 1;
        if (singleRow && first.Cells.Any(cell => cell.HasVerticalMerge)) return null;
        for (int index = 0; index < table.Rows.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var row = table.Rows[index];
            if (row is not { GridBefore: 0, HasHorizontalMerge: false, IsHeader: false, Revisions.Count: 0,
                    TablePropertyExceptionCellMargins: null, CellSpacingOverridePoints: null } ||
                row.PageBreakBefore || row.Cells.Count != first.Cells.Count ||
                !HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue))
                return null;
            for (int column = 0; column < row.Cells.Count; column++)
            {
                var cell = row.Cells[column];
                bool continuation = index > 0 && first.Cells[column].IsVerticalMergeRestart;
                if (cell is not { GridSpan: 1, Revisions.Count: 0, NoWrap: false,
                        FitText: false, VerticalAlignment: DocxTableCellVerticalAlignment.Top, TextDirectionValue: null or "lrTb" } ||
                    cell.HasVerticalMerge != (continuation || index == 0 && cell.IsVerticalMergeRestart) ||
                    cell.IsVerticalMergeContinuation != continuation || continuation && HasMergeContinuationContent(cell) ||
                    cell.Borders.Count != 4 || cell.Borders.Any(edge => !rule.HasSameStroke(edge)) ||
                    !CanSeparateCellContent(cell, rule, width, canContainTable: singleRow && !isNestedInCell, token) ||
                    !singleRow && cell.Paragraphs.Any(paragraph =>
                        paragraph.PageBreakBefore || paragraph.EffectiveProperties.KeepRules.KeepNext == true))
                    return null;
            }
        }

        return new(rule, width, spacing);
    }

    private static bool CanSeparateCellContent(DocxTableCell cell, DocxTableCellBorder rule,
        double borderWidth, bool canContainTable, CancellationToken token)
    {
        var content = DocxTableCellContent.GetBodyElements(cell);
        if (content.Count == 0 || content[0] is not DocxParagraphElement) return false;
        bool containsTable = false;
        foreach (var element in content)
        {
            if (element is DocxParagraphElement { Paragraph: { InlineReferences.Count: 0, DrawingOwners.Count: 0 } paragraph } &&
                DocxPlainBodyFrame.HasFixedLineFlow(paragraph) && DocxPlainBodyFrame.IsPlainParagraph(paragraph))
                continue;

            if (!canContainTable || containsTable || element is not DocxTableElement { Table: { } child } ||
                child.EffectivePreferredWidth.Kind != DocxTableWidthKind.Percent ||
                child.IndentPoints is not (null or 0d) ||
                !DocxTable.TryReadPercentWidth(child.PreferredWidthValue, out int percent) || percent is not (> 0 and <= 5000) ||
                ResolveSeparatedTableBorder(child, isNestedInCell: true, token) is not { } nested || !rule.HasSameStroke(nested.Rule) ||
                ResolveTableCellHorizontalEdgeInset(cell, "left", cell.Margins.LeftPoints, 1d) < borderWidth ||
                ResolveTableCellHorizontalEdgeInset(cell, "right", cell.Margins.RightPoints, 1d) < borderWidth)
                return false;

            containsTable = true;
        }
        return containsTable || content.Count == 1;
    }

    private static bool IsPrecededByTableRow(DocxTableLayoutContext table, int rowIndex, DocxTableRowLayout? previous) =>
        previous is not null && previous.RowIndex + 1 == rowIndex &&
        previous.Table.TableIndex == table.TableIndex && previous.Table.SourceBlockIndex == table.SourceBlockIndex;

    private static double ResolveSeparatedRowHeight(DocxTableLayoutFrame frame, int rowIndex,
        DocxTableRowLayout? previous, bool reserveClosing)
    {
        double height = frame.RowHeights[rowIndex];
        if (frame.Context.RowCount == 1 || frame.Context.SeparatedBorder is not { } border) return height;
        if (rowIndex > 0 && !IsPrecededByTableRow(frame.Context, rowIndex, previous))
            height += border.ContinuationGap - border.RowGap;
        // The intermediate closing rule is only painted if this page ends
        // here. Reserve its room without charging it to the next row.
        return height + (reserveClosing && rowIndex < frame.Context.RowCount - 1 ? border.ContinuationGap : 0d);
    }

    private static double ResolveLeadingTableGridX(DocxTable table, double tableX, double scale,
        bool hasAuthoredIndent, bool anchorAuthoredCellText)
    {
        if (table.Rows.FirstOrDefault()?.Cells.FirstOrDefault() is not { } firstCell) return tableX;
        if (table.UseLegacyTableGrid)
        {
            DocxTableCellBorder? outerLeft = DocxTableBorderGeometry.Find(firstCell.Borders, "left") ??
                DocxTableBorderGeometry.Find(firstCell.Borders, "start");
            return tableX + DocxTableBorderGeometry.ResolveVisibleWidth(outerLeft) / 2d * scale;
        }

        if (firstCell.GridAnchorMargins?.LeftPoints is { } gridAnchor) return tableX - gridAnchor * scale;
        // An authored zero indent still places text at the leading anchor.
        if (hasAuthoredIndent || anchorAuthoredCellText && firstCell.Margins.LeftPoints is not null)
            return tableX - ResolveTableCellHorizontalEdgeInset(firstCell, "left", firstCell.Margins.LeftPoints, scale);
        return tableX;
    }

    private static DocxResolvedTableGrid ResolveTableGrid(DocxTable table, double x, double availableWidth,
        double fixedScale, IDocxTextMeasurer? textMeasurer, double defaultTabStopPoints, DocxPageNumber? pageNumber,
        int? pageCount, IReadOnlyDictionary<string, string>? commentMarkerLabels,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        CancellationToken cancellationToken, bool anchorAuthoredCellText,
        IReadOnlyList<DocxPageNumber?>? headerSourcePages, double? physicalPageWidth, bool fitLaterColumnToPaper,
        bool isNestedInCell, bool fitStandalonePictures, bool isBodyTable)
    {
        // W6-a1: fixed table geometry joins scaled space (fixed lengths times the layout
        // scale) so the uniform shift-composition maps frames like body text. Percent and
        // auto widths key off the already-scaled available width and need no change.
        // fixedScale reuses the layout spacing scale: identical in every mode (WC: s, else 1).
        bool alignToLeading = table.Alignment is not (DocxTextAlignment.Center or DocxTextAlignment.Right);
        double? leadingIndent = alignToLeading ? table.IndentPoints : null;
        // An ordinary nested autofit table starts within its containing cell.
        // A negative indent on this path must not pull the first glyph through the cell clip.
        if (isNestedInCell && leadingIndent is < 0d && table is
            { LayoutValue: null or "autofit", HasFloatingPosition: false, VisualRightToLeft: false,
                EffectivePreferredWidth: (DocxTableWidthKind.Auto, not > 0d) })
            leadingIndent = null;

        double indentPoints = (leadingIndent ?? 0d) * fixedScale;
        double tableX = x + indentPoints;
        // Grid origin by regime (Office A/B w62-w72/m1-m14 probes; reader notes on
        // UseLegacyTableGrid/PinTextToMargin): compat aligns the outer border edge at
        // the origin (m13/ladder, indent or not per M14); modern pins text at an indent
        // origin (w66); pin-regime pins text at the margin via style margins (w72/m12).
        // Flowing authored indentation and margins own the first-text anchor,
        // including zero and visible borders. The same grid shift owns all cells.
        // A shared grid shift keeps rows, images and annotations in one frame.
        // Bare tables with unset margins retain their existing fallback.
        double gridX = alignToLeading
            ? ResolveLeadingTableGridX(table, tableX, fixedScale, leadingIndent is not null, anchorAuthoredCellText)
            : tableX;
        // A hanging table moves into the margin without enlarging the container
        // basis for percentage widths. Positive indentation still consumes it.
        double tableAvailableWidth = Math.Max(1d, availableWidth - Math.Max(0d, indentPoints));
        IReadOnlyList<double> gridPoints = table.ColumnWidthsPoints.Select(width => width * fixedScale).ToArray();
        double gridTableWidth = gridPoints.Sum();
        // Word keeps the authored fixed tracks when the last track extends
        // through the parent cell's clip. Measurement and paint use the same grid.
        if (isNestedInCell && alignToLeading && !table.HasFloatingPosition && indentPoints == 0d &&
            table is { LayoutValue: "fixed", HasExplicitGrid: true, EffectivePreferredWidth: (DocxTableWidthKind.Auto, not > 0d) } &&
            gridPoints.Count > 1 && gridTableWidth > tableAvailableWidth &&
            gridTableWidth - gridPoints[^1] < tableAvailableWidth && gridPoints.All(width => width > 0d) &&
            HasConsistentFixedTracks(table))
            return new DocxResolvedTableGrid(gridX, gridTableWidth, gridPoints, 1d, gridPoints);

        bool HasConsistentFixedTracks(DocxTable fixedTable)
        {
            foreach (DocxTableRow row in fixedTable.Rows)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (row.GridBefore != 0 || row.Cells.Count != fixedTable.ColumnWidthsPoints.Count ||
                    fixedTable.ResolveCellSpacing(row) is > 0d)
                    return false;
                for (int column = 0; column < row.Cells.Count; column++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (row.Cells[column] is not { GridSpan: 1, HasVerticalMerge: false, PreferredWidthKind: DocxTableWidthKind.Dxa } cell ||
                        cell.PreferredWidthPoints != fixedTable.ColumnWidthsPoints[column])
                        return false;
                }
            }
            return true;
        }

        double fallbackTableWidth = table.HasExplicitGrid && gridTableWidth > 0d ? gridTableWidth : tableAvailableWidth;
        double ResolveTargetTableWidth()
        {
            var (widthKind, widthPoints) = table.EffectivePreferredWidth;
            double? ResolvePreferredTableWidth()
            {
                if (widthPoints is { } points)
                {
                    return points * fixedScale;
                }
        
                double ResolveOuterTableCellContentInset()
                {
                    DocxTableRow? firstRow = table.Rows.FirstOrDefault();
                    if (firstRow is null || firstRow.Cells.Count == 0)
                    {
                        return 0d;
                    }
            
                    DocxTableCell firstCell = firstRow.Cells[0];
                    DocxTableCell lastCell = firstRow.Cells[^1];
                    return ResolveTableCellHorizontalPadding(firstCell.Margins.LeftPoints, fixedScale) +
                        ResolveTableCellBorderContentInset(firstCell, "left", fixedScale) +
                        ResolveTableCellHorizontalPadding(lastCell.Margins.RightPoints, fixedScale) +
                        ResolveTableCellBorderContentInset(lastCell, "right", fixedScale);
                }
        
                if (widthKind == DocxTableWidthKind.Percent &&
                    DocxTable.TryReadPercentWidth(table.PreferredWidthValue, out int fiftiethsPercent))
                {
                    double normalPercentageWidth = tableAvailableWidth * fiftiethsPercent / 5000d;
                    double explicitGridWidth = table.HasExplicitGrid ? gridTableWidth : 0d;
                    // Reserve room for outer cell insets when the grid fits the
                    // requested percentage width, including an exact match.
                    double percentageBasis = explicitGridWidth > 0d && explicitGridWidth <= normalPercentageWidth + 0.001d
                        ? tableAvailableWidth + ResolveOuterTableCellContentInset()
                        : tableAvailableWidth;
                    return Math.Max(0d, percentageBasis * fiftiethsPercent / 5000d);
                }
        
                return null;
            }

            double preferredWidth = ResolvePreferredTableWidth() ?? fallbackTableWidth;
            return widthKind is DocxTableWidthKind.Dxa or DocxTableWidthKind.Percent
                ? Math.Max(1d, preferredWidth)
                : Math.Min(tableAvailableWidth, preferredWidth);
        }

        double targetTableWidth = ResolveTargetTableWidth();
        if (fitStandalonePictures && TryMeasureNestedPercentagePictures(table, fixedScale, cancellationToken) is { } pictureWidth)
            targetTableWidth = Math.Max(targetTableWidth, Math.Min(pictureWidth, tableAvailableWidth));
        bool fitsNestedPictures = false;
        bool canMirrorAutoFit = isBodyTable && table.HasMirrorableTableProperties;
        bool mirrorAutoFit = false;
        IReadOnlyList<double> effectiveColumns = GetEffectiveTableColumnWidths(targetTableWidth);
        if (mirrorAutoFit)
        {
            double leadingInset = gridX - tableX;
            double left = x + availableWidth - leadingInset - targetTableWidth;
            return new DocxResolvedTableGrid(left, targetTableWidth, effectiveColumns, 1d, effectiveColumns)
                { PlacesCellsRightToLeft = true };
        }
        // AutoFit can replace the preferred width while resolving the tracks.
        // Alignment places the resulting grid in the owning container.
        gridX = table.Alignment switch
        {
            DocxTextAlignment.Center => x + (availableWidth - targetTableWidth) / 2d,
            DocxTextAlignment.Right => x + availableWidth - targetTableWidth,
            _ => gridX
        };
        double rawTableWidth = effectiveColumns.Sum();
        double scale = rawTableWidth <= 0d ? 1d : targetTableWidth / rawTableWidth;
        double[] resolvedColumns = effectiveColumns.Select(width => width * scale).ToArray();
        if (resolvedColumns.Length > 1 && TryHonorNoWrapWidthFloors(resolvedColumns, textMeasurer))
            return new DocxResolvedTableGrid(gridX, targetTableWidth, resolvedColumns, 1d, resolvedColumns)
            { FitsNestedPictures = fitsNestedPictures };
        if (fitLaterColumnToPaper && physicalPageWidth is { } right &&
            alignToLeading && gridX >= 0d && gridX + targetTableWidth > right + 0.001d &&
            table.LayoutValue is null or "autofit" && !table.HasFloatingPosition &&
            table.EffectivePreferredWidth.Kind == DocxTableWidthKind.Dxa && textMeasurer is { } measurer &&
            TryFitColumnGrid(right - gridX, measurer) is { } fitted)
            return fitted;
        if (resolvedColumns.Length > 1 && TryFitExplicitAutoFitContent(resolvedColumns))
            return new DocxResolvedTableGrid(gridX, targetTableWidth, resolvedColumns, 1d, resolvedColumns)
            { FitsNestedPictures = fitsNestedPictures };

        return new DocxResolvedTableGrid(gridX, targetTableWidth, effectiveColumns, scale, resolvedColumns)
        { FitsNestedPictures = fitsNestedPictures };

        DocxResolvedTableGrid? TryFitColumnGrid(double paperWidth, IDocxTextMeasurer measurer)
        {
            // An AutoFit preference can run off the sheet in a later body
            // column. Keep the aligned origin and track proportions. Allow
            // enough margin for complete lines so the keep estimate stays valid.
            double fittingWidth = Math.Min(tableAvailableWidth, paperWidth);
            if (fittingWidth < 1d || rawTableWidth <= 0d) return null;
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                DocxTableRow row = table.Rows[rowIndex];
                if (table.ResolveCellSpacing(row) is > 0d || row.GridBefore < 0 ||
                    row.GridBefore + row.Cells.Sum(cell => (long)Math.Max(1, cell.GridSpan)) > resolvedColumns.Length)
                    return null;
                double[] widths = GetTableRowCellWidths(row, resolvedColumns, 1d);
                DocxPageNumber? rowPage = ResolveTableHeaderPageNumber(rowIndex, pageNumber, headerSourcePages);
                for (int index = 0; index < row.Cells.Count; index++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    DocxTableCell cell = row.Cells[index];
                    if (!cell.HasHorizontalTextDirection || cell.UsesFixedRowLayout || cell.FitText ||
                        cell.NoWrapSuppressesTextWrapping || widths[index] <= 0d) return null;
                    if (MeasureTableCellMaxContentWidth(cell, measurer, defaultTabStopPoints, rowPage, pageCount,
                        fixedScale, commentMarkerLabels, mathEquations, cancellationToken, requireComplete: true) is not { } content)
                        return null;
                    double required = content + ResolveTableCellHorizontalEdgeInset(cell, "left", cell.Margins.LeftPoints, fixedScale) +
                        ResolveTableCellHorizontalEdgeInset(cell, "right", cell.Margins.RightPoints, fixedScale);
                    fittingWidth = Math.Max(fittingWidth, (required + 0.001d) / widths[index] * targetTableWidth);
                    if (!double.IsFinite(fittingWidth) || fittingWidth > paperWidth) return null;
                }
            }
            double[] fitted = resolvedColumns.Select(width => width * (fittingWidth / targetTableWidth)).ToArray();
            return new DocxResolvedTableGrid(gridX, fittingWidth, fitted, 1d, fitted);
        }

        bool TryHonorNoWrapWidthFloors(double[] widths, IDocxTextMeasurer? measurer)
        {
            double[]? floors = null;
            foreach (DocxTableRow row in table.Rows)
            {
                int column = row.GridBefore;
                foreach (DocxTableCell cell in row.Cells)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int span = Math.Max(1, cell.GridSpan);
                    if (cell.NoWrapWidthFloorPoints is { } floor)
                    {
                        if (span != 1 || column < 0 || column >= widths.Length) return false;
                        floors ??= new double[widths.Length];
                        floors[column] = Math.Max(floors[column], floor * fixedScale);
                    }
                    column += span;
                }
            }
            if (floors is null) return false;

            double required = 0d;
            for (int column = 0; column < widths.Length; column++)
                required += Math.Max(0d, floors[column] - widths[column]);
            if (required <= 0d) return false;

            // Only shrink a column by the space above its content minimum in
            // every row. Keep the current width of columns that belong to a
            // partial span, which may have a coupled content minimum.
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                DocxTableRow row = table.Rows[rowIndex];
                int column = row.GridBefore;
                foreach (DocxTableCell cell in row.Cells)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    int span = Math.Max(1, cell.GridSpan);
                    if (column == 0 && span == widths.Length) break;
                    if (column < 0 || span > widths.Length - column) return false;
                    if (span > 1)
                    {
                        for (int index = column; index < column + span; index++)
                        {
                            if (floors[index] > widths[index]) return false;
                            floors[index] = widths[index];
                        }
                    }
                    else if (floors[column] < widths[column])
                    {
                        double? minimum = MeasureDonorWidth(cell,
                            ResolveTableHeaderPageNumber(rowIndex, pageNumber, headerSourcePages), measurer);
                        floors[column] = Math.Max(floors[column], Math.Min(widths[column], minimum ?? widths[column]));
                    }
                    column += span;
                }
            }

            return TryTransferColumnSlack(widths, floors, required);
        }

        bool TryTransferColumnSlack(double[] widths, double[] floors, double required)
        {
            double available = 0d;
            for (int column = 0; column < widths.Length; column++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                available += Math.Max(0d, widths[column] - floors[column]);
            }
            if (available < required) return false;

            double remainingShare = available > 0d ? (available - required) / available : 0d;
            for (int column = 0; column < widths.Length; column++)
                widths[column] = floors[column] + Math.Max(0d, widths[column] - floors[column]) * remainingShare;
            return true;
        }

        bool TryFitExplicitAutoFitContent(double[] columns)
        {
            if (physicalPageWidth is not { } paperWidth || gridX < 0d || gridX + targetTableWidth > paperWidth + .001d ||
                table is not { LayoutValue: null or "autofit", HasExplicitGrid: true, HasFloatingPosition: false,
                    EffectivePreferredWidth: (DocxTableWidthKind.Dxa, > 0d) } ||
                Math.Abs(rawTableWidth - targetTableWidth) > .001d ||
                Math.Abs(gridTableWidth - targetTableWidth) > .001d || textMeasurer is null)
                return false;

            var floors = new double[columns.Length];
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                var row = table.Rows[rowIndex];
                if (!IsRegularAutoFitWidthRow(row, columns.Length)) return false;
                var rowPage = ResolveTableHeaderPageNumber(rowIndex, pageNumber, headerSourcePages);
                for (int column = 0; column < columns.Length; column++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (row.Cells[column] is not { GridSpan: 1, HasVerticalMerge: false, NoWrapAffectsLayout: false,
                            PreferredWidthKind: DocxTableWidthKind.Dxa, PreferredWidthPoints: > 0d and double preferred } cell ||
                        Math.Abs(preferred * fixedScale - columns[column]) > .001d ||
                        MeasureDonorWidth(cell, rowPage, textMeasurer) is not double width)
                        return false;
                    floors[column] = Math.Max(floors[column], width);
                }
            }

            // Transfer only the space needed by unbreakable content. The
            // explicit total stays fixed and neighboring tracks keep their floors.
            double required = 0d;
            for (int column = 0; column < columns.Length; column++)
                required += Math.Max(0d, floors[column] - columns[column]);
            return required > .001d && TryTransferColumnSlack(columns, floors, required);
        }

        double? MeasureDonorWidth(DocxTableCell cell, DocxPageNumber? rowPageNumber, IDocxTextMeasurer? measurer,
            bool allowFixedNestedTables = false)
        {
            // The intrinsic text minimum assumes ordinary horizontal wrapping.
            if (!cell.HasHorizontalTextDirection || cell.FitText || cell.NoWrapSuppressesTextWrapping || cell.UsesFixedRowLayout)
                return null;

            double paragraphInsets = 0d;
            double nestedMinimum = 0d;
            foreach (DocxBodyElement element in DocxTableCellContent.GetBodyElements(cell))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (allowFixedNestedTables && element is DocxTableElement nested &&
                    MeasureFixedNestedWidth(nested.Table) is double nestedWidth)
                {
                    nestedMinimum = Math.Max(nestedMinimum, nestedWidth);
                    continue;
                }
                if (element is not DocxParagraphElement { Paragraph: { ListLabel: null } paragraph }) return null;
                double start = Math.Max(GetParagraphTextStartOffset(paragraph, fixedScale),
                    GetParagraphFirstLineIndentOffset(paragraph, fixedScale));
                paragraphInsets = Math.Max(paragraphInsets, start + Math.Max(0d, GetParagraphRightInset(paragraph, fixedScale)));
            }

            if (MeasureTableCellMinContentWidth(cell, measurer, rowPageNumber, pageCount,
                fixedScale, commentMarkerLabels, mathEquations, cancellationToken) is not double content) return null;

            double minimum = Math.Max(content + paragraphInsets, nestedMinimum);
            // Cell layout reserves at least one point for the content frame.
            if (allowFixedNestedTables) minimum = Math.Max(1d, minimum);
            return minimum +
                ResolveTableCellHorizontalEdgeInset(cell, "left", cell.Margins.LeftPoints, fixedScale) +
                ResolveTableCellHorizontalEdgeInset(cell, "right", cell.Margins.RightPoints, fixedScale);
        }

        double? MeasureFixedNestedWidth(DocxTable nested)
        {
            if (nested is not { LayoutValue: "fixed", HasExplicitGrid: true, HasFloatingPosition: false,
                    Alignment: not (DocxTextAlignment.Center or DocxTextAlignment.Right), IndentPoints: null or 0d,
                    EffectivePreferredWidth: (DocxTableWidthKind.Dxa, > 0d and double width) } ||
                nested.ColumnWidthsPoints.Any(track => track <= 0d) ||
                Math.Abs(nested.ColumnWidthsPoints.Sum() - width) > .001d || !HasConsistentFixedTracks(nested))
                return null;

            double origin = ResolveLeadingTableGridX(nested, 0d, fixedScale,
                hasAuthoredIndent: nested.IndentPoints is not null, anchorAuthoredCellText: false);
            return width * fixedScale + Math.Max(0d, origin);
        }

        bool IsRegularAutoFitWidthRow(DocxTableRow row, int columnCount) =>
            row.GridBefore == 0 && !row.HasHorizontalMerge && row.Cells.Count == columnCount &&
            table.ResolveCellSpacing(row) is not > 0d;

        bool UsesSavedOverwideAutoFitGrid(int columnCount, double preferredTableWidth)
        {
            if (physicalPageWidth is not { } paperWidth || preferredTableWidth <= paperWidth ||
                table is not { LayoutValue: null or "autofit", HasExplicitGrid: true, HasFloatingPosition: false,
                    EffectivePreferredWidth: (DocxTableWidthKind.Dxa, > 0d) } ||
                Math.Abs(gridTableWidth - preferredTableWidth) > .001d || gridPoints.Any(width => width <= 0d))
                return false;

            foreach (var row in table.Rows)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsRegularAutoFitWidthRow(row, columnCount)) return false;
                foreach (var cell in row.Cells)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cell is not { GridSpan: 1, HasVerticalMerge: false, NoWrapAffectsLayout: false,
                            PreferredWidthKind: DocxTableWidthKind.Dxa, PreferredWidthPoints: > 0d }) return false;
                }
            }

            return table.Rows.Count > 0;
        }

        double[]? ResolveAutoFitWidthsFromCells(int columnCount, out bool compress)
        {
            compress = false;
            if (table is not { LayoutValue: null or "autofit", HasExplicitGrid: true, HasFloatingPosition: false,
                    EffectivePreferredWidth: (DocxTableWidthKind.Auto, not > 0d) } ||
                !string.Equals(table.PreferredWidthType, "auto", StringComparison.OrdinalIgnoreCase))
                return null;

            var widths = new double[columnCount];
            Dictionary<int, (double Preferred, double Minimum)>?[]? spansByEnd = null;
            bool hasIndependentCells = false;
            bool hasPartialSpans = false;
            int skippedColumns = 0;
            foreach (var row in table.Rows)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int start = row.GridBefore;
                if (start < 0 || start >= columnCount || row.HasHorizontalMerge ||
                    table.ResolveCellSpacing(row) is > 0d || table.VisualRightToLeft && start != 0) return null;
                skippedColumns = Math.Max(skippedColumns, start);

                foreach (var cell in row.Cells)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (cell is not { GridSpan: > 0, HasVerticalMerge: false, NoWrapAffectsLayout: false,
                            PreferredWidthKind: DocxTableWidthKind.Dxa or DocxTableWidthKind.Auto } ||
                        cell.GridSpan > columnCount - start) return null;

                    int end = start + cell.GridSpan;
                    double preferred = cell.PreferredWidthKind == DocxTableWidthKind.Dxa && cell.PreferredWidthPoints is > 0d and double points
                        ? points * fixedScale : 0d;
                    if (cell.GridSpan == 1)
                    {
                        hasIndependentCells = true;
                        widths[start] = Math.Max(widths[start], preferred);
                    }
                    else
                    {
                        if (table.VisualRightToLeft && !canMirrorAutoFit) return null;
                        hasPartialSpans |= cell.GridSpan < columnCount;
                        spansByEnd ??= new Dictionary<int, (double Preferred, double Minimum)>?[columnCount + 1];
                        var spans = spansByEnd[end] ??= new Dictionary<int, (double Preferred, double Minimum)>();
                        spans[start] = (Math.Max(preferred, spans.GetValueOrDefault(start).Preferred), 0d);
                    }
                    start = end;
                }
                if (start != columnCount) return null;
            }

            double fullSpanPreference = spansByEnd?[columnCount]?.GetValueOrDefault(0).Preferred ?? 0d;
            if (fullSpanPreference > tableAvailableWidth ||
                !hasPartialSpans && (skippedColumns != 0 || hasIndependentCells && widths.Any(width => width <= 0d)))
                return null;

            // A skipped leading track can have a saved width without a cell
            // of its own to supply a preferred width.
            for (int column = 0; column < skippedColumns; column++)
                if (widths[column] <= 0d) widths[column] = gridPoints[column];

            compress = widths.Sum() > tableAvailableWidth;
            if (compress && hasPartialSpans) return null;
            double[]? floors = compress ? new double[columnCount] : null;

            // Grow tracks for unbreakable content and the actual edge insets.
            // When the preferences exceed the frame, shrink only the space
            // above those same minima.
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                var row = table.Rows[rowIndex];
                var rowPage = ResolveTableHeaderPageNumber(rowIndex, pageNumber, headerSourcePages);
                int start = row.GridBefore;
                foreach (var cell in row.Cells)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (MeasureDonorWidth(cell, rowPage, textMeasurer, allowFixedNestedTables: compress) is not double minimum)
                        return null;
                    int end = start + cell.GridSpan;
                    if (cell.GridSpan == 1)
                    {
                        widths[start] = Math.Max(widths[start], minimum);
                        if (floors is not null) floors[start] = Math.Max(floors[start], minimum);
                    }
                    else
                    {
                        var spans = spansByEnd![end]!;
                        var interval = spans[start];
                        spans[start] = (interval.Preferred, Math.Max(interval.Minimum, minimum));
                    }
                    start = end;
                }
            }

            if (hasPartialSpans)
            {
                var boundaries = new double[columnCount + 1];
                for (int end = 1; end <= columnCount; end++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    double boundary = boundaries[end - 1] + widths[end - 1];
                    if (spansByEnd![end] is { } spans)
                    {
                        // All spans ending here share the same grid edge.
                        // A wider earlier span can already satisfy part of
                        // another span without widening both independently.
                        foreach (var (start, interval) in spans)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            boundary = Math.Max(boundary, boundaries[start] + interval.Preferred);
                        }
                        foreach (var (start, interval) in spans)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (interval.Minimum > boundary - boundaries[start] + .001d) return null;
                        }
                    }
                    if (boundary <= boundaries[end - 1] || boundary > tableAvailableWidth) return null;
                    boundaries[end] = boundary;
                    widths[end - 1] = boundary - boundaries[end - 1];
                }
                return widths;
            }

            double fullSpanMinimum = spansByEnd?[columnCount]?.GetValueOrDefault(0).Minimum ?? 0d;
            if (!hasIndependentCells)
            {
                double occupiedWidth = Math.Max(fullSpanPreference, fullSpanMinimum);
                if (occupiedWidth <= 0d || occupiedWidth > tableAvailableWidth || gridPoints.Any(width => width <= 0d))
                    return null;

                // Every row occupies the complete table. The saved grid only
                // divides that width into tracks with no separate cell edges.
                double spanScale = occupiedWidth / gridTableWidth;
                return gridPoints.Select(width => width * spanScale).ToArray();
            }

            double ordinaryWidth = widths.Sum();
            double tableWidth = Math.Max(ordinaryWidth, fullSpanPreference);
            if (fullSpanMinimum > Math.Min(tableWidth, tableAvailableWidth) + .001d)
            {
                // A fitting intrinsic span shares its extra width across equal ordinary tracks.
                // Keep the saved geometry when the floors or authored preferences compete.
                if (table.VisualRightToLeft || fullSpanPreference > ordinaryWidth ||
                    fullSpanMinimum > Math.Min(gridTableWidth, tableAvailableWidth) ||
                    widths.Any(width => width != widths[0]))
                    return null;

                Array.Fill(widths, fullSpanMinimum / columnCount);
                return widths;
            }
            // An authored whole-table span widens the trailing track while
            // keeping the measured seams between ordinary cells in place.
            widths[^1] += tableWidth - ordinaryWidth;
            double excess = tableWidth - tableAvailableWidth;
            return excess <= 0d || floors is not null && TryTransferColumnSlack(widths, floors, excess) ? widths : null;
        }

        IReadOnlyList<double> GetEffectiveTableColumnWidths(double preferredTableWidth)
        {
            int columnCount = table.ColumnWidthsPoints.Count;
            if (columnCount == 0)
            {
                int inferredColumnCount = GetMaxGridColumnCount(table);
                return inferredColumnCount > 0
                    ? Enumerable.Repeat(preferredTableWidth / inferredColumnCount, inferredColumnCount).ToArray()
                    : gridPoints;
            }

            // Word can retain saved content-fitted tracks when an absolute
            // AutoFit table exceeds the entire sheet. Fitting tables can
            // recompute their tracks even if the grid and width agree.
            if (UsesSavedOverwideAutoFitGrid(columnCount, preferredTableWidth))
                return gridPoints;

            if (ResolveAutoFitWidthsFromCells(columnCount, out bool compress) is { } authoredWidths)
            {
                targetTableWidth = authoredWidths.Sum();
                mirrorAutoFit = canMirrorAutoFit && !compress;
                return authoredWidths;
            }

            double?[] preferredWidths = new double?[columnCount];
            foreach (DocxTableRow row in table.Rows)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int gridColumnIndex = row.GridBefore;
                foreach (DocxTableCell cell in row.Cells)
                {
                    int span = Math.Max(1, cell.GridSpan);
                    double? ResolvePreferredCellWidth()
                    {
                        if (cell.PreferredWidthPoints is { } points)
                        {
                            return points * fixedScale;
                        }
                
                        if (cell.PreferredWidthKind == DocxTableWidthKind.Percent &&
                            DocxTable.TryReadPercentWidth(cell.PreferredWidthValue, out int fiftiethsPercent))
                        {
                            return Math.Max(0d, preferredTableWidth * fiftiethsPercent / 5000d);
                        }
                
                        return null;
                    }

                    double? cellPreferredWidth = ResolvePreferredCellWidth();
                    if (span == 1 &&
                        gridColumnIndex < columnCount &&
                        cellPreferredWidth is > 0d)
                    {
                        preferredWidths[gridColumnIndex] = cellPreferredWidth.Value;
                    }

                    gridColumnIndex += span;
                }

                if (preferredWidths.All(width => width is > 0d))
                {
                    return preferredWidths.Select(width => width ?? 0d).ToArray();
                }
            }

            // Content sizing examines the entire table and declines any positive
            // preferred cell width. Resolve the authored tracks first, then
            // measure content once if they did not provide a complete grid.
            IReadOnlyList<double>? autoContentColumns = TryResolveAutoLayoutContentColumns(
                table,
                preferredTableWidth,
                tableAvailableWidth,
                textMeasurer,
                defaultTabStopPoints,
                pageNumber,
                pageCount,
                fixedScale,
                commentMarkerLabels,
                mathEquations,
                cancellationToken,
                headerSourcePages,
                out fitsNestedPictures);
            if (autoContentColumns is not null)
            {
                targetTableWidth = autoContentColumns.Sum();
                return autoContentColumns;
            }

            if (!table.HasExplicitGrid)
            {
                return Enumerable.Repeat(preferredTableWidth / columnCount, columnCount).ToArray();
            }

            return gridPoints;
        }
    }

    private static double? TryMeasureNestedPercentagePictures(DocxTable table, double scale, CancellationToken cancellationToken)
    {
        if (table.EffectivePreferredWidth.Kind != DocxTableWidthKind.Percent || table.ColumnWidthsPoints.Count != 1 ||
            table.HasFloatingPosition || table.IndentPoints is not (null or 0d)) return null;

        double width = 0d;
        foreach (DocxTableRow row in table.Rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (row.GridBefore != 0 || row.Cells.Count != 1 || table.ResolveCellSpacing(row) is > 0d ||
                row.Cells[0] is not { GridSpan: 1, ParticipatesInVerticalMerge: false, HasHorizontalTextDirection: true } cell)
                return null;

            double cellInsets = ResolveTableCellHorizontalEdgeInset(cell, "left", cell.Margins.LeftPoints, scale) +
                ResolveTableCellHorizontalEdgeInset(cell, "right", cell.Margins.RightPoints, scale);
            foreach (DocxBodyElement block in DocxTableCellContent.GetBodyElements(cell))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (block is not DocxParagraphElement { Paragraph: var paragraph } || paragraph.Images.Count != 1 ||
                    !IsStandaloneAuthoredCellPicture(paragraph, paragraph.Images[0])) return null;
                double paragraphInsets = GetParagraphStartOffset(paragraph, scale) + GetParagraphRightInset(paragraph, scale);
                width = Math.Max(width, paragraph.Images[0].WidthPoints * scale + paragraphInsets + cellInsets);
            }
        }
        return width > 0d ? width : null;
    }

    // Office A/B (comment-table autofit probes: baseline/long/short/words plus comment
    // permutation renders, Word-COM rendered): tables without a fixed layout distribute
    // width by each column's widest cell instead of the grid, so skewed content
    // yields skewed columns even when the maxima occur in different rows.
    // Fixed layout and explicit per-column preferred widths keep the legacy
    // path; content measurement mirrors cell layout inputs (single source with
    // LayoutTableCellTextLines for text, design extents for drawings).
    private static IReadOnlyList<double>? TryResolveAutoLayoutContentColumns(
        DocxTable table,
        double targetTableWidth,
        double availableTableWidth,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        DocxPageNumber? pageNumber,
        int? pageCount,
        double fixedScale,
        IReadOnlyDictionary<string, string>? commentMarkerLabels,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        CancellationToken cancellationToken,
        IReadOnlyList<DocxPageNumber?>? headerSourcePages,
        out bool fitsNestedPictures)
    {
        fitsNestedPictures = false;
        if (textMeasurer is null)
        {
            return null;
        }

        if (table.LayoutValue is not null &&
            !string.Equals(table.LayoutValue, "autofit", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        int columnCount = table.ColumnWidthsPoints.Count;
        if (table.Rows.Count == 0)
        {
            return null;
        }

        // The placement grid can contain subdivisions introduced by intersecting
        // cell spans. Measure the smallest independently occupied intervals:
        // a partially intersected interval is owned by its own cell, not twice
        // by a neighboring span. Word's declared/joined and asymmetric controls
        // agree, including removal of an unoccupied subdivision.
        int[] shortestEnds = Enumerable.Repeat(columnCount + 1, columnCount).ToArray();
        foreach (DocxTableRow row in table.Rows)
        {
            if (row.GridBefore != 0) return null; // Authored leading gaps retain their width policy.
            int start = 0;
            foreach (DocxTableCell cell in row.Cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int end = start + Math.Max(1, cell.GridSpan);
                if (end > columnCount || HasPreferredCellWidth(cell)) return null;
                shortestEnds[start] = Math.Min(shortestEnds[start], end);
                start = end;
            }
        }
        var intervals = new List<(int Start, int End)>();
        int nextEnd = columnCount + 1;
        for (int start = columnCount - 1; start >= 0; start--)
        {
            int end = shortestEnds[start];
            if (end < nextEnd) intervals.Add((start, end));
            nextEnd = Math.Min(nextEnd, end);
        }
        intervals.Reverse();
        if (intervals.Count == 0) return null;
        for (int index = 1; index < intervals.Count; index++)
            if (intervals[index - 1].End > intervals[index].Start)
                return null; // No independent partition for these crossing spans yet.
        int[] starts = intervals.Select(interval => interval.Start).ToArray();
        int[] ends = intervals.Select(interval => interval.End).ToArray();
        int contentColumnCount = intervals.Count;

        (int First, int Count, bool SinglesOnly) ContentColumns(int start, int end)
        {
            int first = Array.BinarySearch(starts, start);
            if (first < 0) first = ~first;
            int last = Array.BinarySearch(ends, end);
            if (last < 0) last = ~last - 1;
            int singles = 0, singleIndex = first;
            for (int index = first; index <= last; index++)
                if (ends[index] == starts[index] + 1) { singles++; singleIndex = index; }
            // Word's single-grid columns own ordinary min/max constraints. A
            // full-width cell enlarges those first, leaving a spanned interior
            // interval's independently measured width in place (bridge control).
            return singles == 1 ? (singleIndex, 1, false) : (first, last - first + 1, singles > 1);
        }

        double[] ProjectColumns(IReadOnlyList<double> widths)
        {
            var result = new double[columnCount];
            for (int index = 0; index < intervals.Count; index++)
            {
                var (start, end) = intervals[index];
                if (end == start + 1) { result[start] = widths[index]; continue; }
                double hint = 0d;
                for (int column = start; column < end; column++) hint += column < table.ColumnWidthsPoints.Count ? table.ColumnWidthsPoints[column] : 1d;
                for (int column = start; column < end; column++)
                    result[column] = hint > 0d ? widths[index] * (column < table.ColumnWidthsPoints.Count ? table.ColumnWidthsPoints[column] : 1d) / hint : widths[index] / (end - start);
            }
            return result;
        }

        // Natural columns use content rather than the grid hints. Only the
        // placement of a subdivision within a measured interval uses its ratio.
        double[] pads = new double[contentColumnCount];
        double[] contentInsets = new double[contentColumnCount];
        double[] columnMaxima = new double[contentColumnCount];
        var spanningMaxima = new List<(int First, int Count, bool SinglesOnly, double Width, double Inset)>();

        bool hasDeletedContent = false;
        bool hasUnmeasuredBlocks = false;
        bool automaticWidth = table.EffectivePreferredWidth is (DocxTableWidthKind.Auto, not > 0d);
        List<(int Column, double Width)>? nestedPictureWidths = null;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            DocxTableRow row = table.Rows[rowIndex];
            var rowPageNumber = ResolveTableHeaderPageNumber(rowIndex, pageNumber, headerSourcePages);
            int start = 0;
            foreach (DocxTableCell cell in row.Cells)
            {
                int end = start + Math.Max(1, cell.GridSpan);
                var (first, count, singlesOnly) = ContentColumns(start, end);
                if (count <= 0) return null;
                start = end;
                foreach (DocxBodyElement block in DocxTableCellContent.GetBodyElements(cell))
                {
                    if (block is not DocxTableElement nested) continue;
                    if (!automaticWidth || count != 1 ||
                        TryMeasureNestedPercentagePictures(nested.Table, fixedScale, cancellationToken) is not { } width)
                        hasUnmeasuredBlocks = true;
                    else
                        (nestedPictureWidths ??= []).Add((first, width));
                }
                double cellVisibleMax = MeasureTableCellMaxContentWidth(cell, textMeasurer, defaultTabStopPoints,
                    rowPageNumber, pageCount, fixedScale, commentMarkerLabels, mathEquations, cancellationToken).GetValueOrDefault();
                double cellDeletedTotal = MeasureTableCellDeletedTextWidth(cell, textMeasurer);
                hasDeletedContent |= cellDeletedTotal > 0d;

                double cellPad = ResolveTableCellHorizontalPadding(cell.Margins.LeftPoints, fixedScale) +
                    ResolveTableCellHorizontalPadding(cell.Margins.RightPoints, fixedScale) +
                    ResolveTableCellBorderContentInset(cell, "left", fixedScale) +
                    ResolveTableCellBorderContentInset(cell, "right", fixedScale);
                double inset =
                    ResolveTableCellHorizontalEdgeInset(cell, "left", cell.Margins.LeftPoints, fixedScale) +
                    ResolveTableCellHorizontalEdgeInset(cell, "right", cell.Margins.RightPoints, fixedScale);
                if (count == 1)
                {
                    columnMaxima[first] = Math.Max(columnMaxima[first], cellVisibleMax + cellDeletedTotal);
                    pads[first] = Math.Max(pads[first], cellPad);
                    contentInsets[first] = Math.Max(contentInsets[first], inset);
                }
                else spanningMaxima.Add((first, count, singlesOnly, cellVisibleMax + cellDeletedTotal, inset));
            }
        }
        if (!hasUnmeasuredBlocks && nestedPictureWidths is not null)
        {
            // Fit only when the parent can pay for every measured column's
            // natural extent. A nested percentage is otherwise a track limit.
            double[] natural = (double[])columnMaxima.Clone();
            foreach (var (column, width) in nestedPictureWidths)
                natural[column] = Math.Max(natural[column], width);
            ExtendSpans(natural, spanningMaxima);
            for (int column = 0; column < natural.Length; column++) natural[column] += contentInsets[column];
            if (natural.Sum() <= availableTableWidth)
            {
                fitsNestedPictures = true;
                return ProjectColumns(natural);
            }
            hasUnmeasuredBlocks = true;
        }
        if (hasUnmeasuredBlocks && table.Rows.Any(row => row.Cells.Any(cell => cell.GridSpan > 1))) return null;
        ExtendSpans(columnMaxima, spanningMaxima);

        void ExtendSpans(double[] widths, List<(int First, int Count, bool SinglesOnly, double Width, double Inset)> spans)
        {
            // Smaller constraints first, independent of row order. A merged cell
            // pays its own edge insets once, not one inset per underlying column.
            spans.Sort((a, b) => a.Count != b.Count ? a.Count.CompareTo(b.Count) :
                a.First != b.First ? a.First.CompareTo(b.First) :
                a.Width != b.Width ? a.Width.CompareTo(b.Width) : a.Inset.CompareTo(b.Inset));
            foreach (var span in spans)
            {
                cancellationToken.ThrowIfCancellationRequested();
                double current = 0d, insets = 0d;
                int included = 0;
                for (int index = span.First; index < span.First + span.Count; index++)
                {
                    if (span.SinglesOnly && ends[index] != starts[index] + 1) continue;
                    current += widths[index]; insets += contentInsets[index]; included++;
                }
                double extra = span.Width + span.Inset - current - insets;
                if (extra <= 0d) continue;
                for (int index = span.First; index < span.First + span.Count; index++)
                {
                    if (span.SinglesOnly && ends[index] != starts[index] + 1) continue;
                    widths[index] += extra * (current > 0d ? widths[index] / current : 1d / included);
                }
            }
        }

        double totalContent = columnMaxima.Sum();
        if (totalContent <= 0d)
        {
            return null;
        }

        double totalPad = pads.Sum();
        double totalContentInset = contentInsets.Sum();
        // Nested blocks do not yet expose intrinsic width here. Preserve their
        // existing width floor rather than shrinking around unmeasured content.
        if (!hasUnmeasuredBlocks && automaticWidth)
        {
            if (totalContent + totalContentInset <= availableTableWidth)
            {
                // Natural width must fund each column's actual layout insets;
                // proportional expansion can leave a short column under-sized.
                return ProjectColumns(columnMaxima.Select((maximum, index) => maximum + contentInsets[index]).ToArray());
            }
            targetTableWidth = availableTableWidth;
        }
        double contentTarget = targetTableWidth - totalPad;
        if (contentTarget <= 0d)
        {
            return null;
        }

        double compressedContentTarget = targetTableWidth - totalContentInset;
        // Word width/word-boundary controls: compression distributes only the
        // flexible width above each column's minimum, preserving whole words.
        // Reuse the actual layout insets, including unset cell margins.
        if (!hasDeletedContent && compressedContentTarget < totalContent)
        {
            double[] columnMinima = new double[contentColumnCount];
            var spanningMinima = new List<(int First, int Count, bool SinglesOnly, double Width, double Inset)>();
            bool qualified = true;
            for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
            {
                DocxTableRow row = table.Rows[rowIndex];
                var rowPageNumber = ResolveTableHeaderPageNumber(rowIndex, pageNumber, headerSourcePages);
                int start = 0;
                foreach (DocxTableCell cell in row.Cells)
                {
                    int end = start + Math.Max(1, cell.GridSpan);
                    var (first, count, singlesOnly) = ContentColumns(start, end);
                    start = end;
                    double? minimum = MeasureTableCellMinContentWidth(cell, textMeasurer, rowPageNumber, pageCount, fixedScale, commentMarkerLabels, mathEquations, cancellationToken);
                    if (minimum is null || count == 1 && minimum.Value > columnMaxima[first] + 0.000001d)
                    {
                        qualified = false;
                        break;
                    }
                    if (count == 1) columnMinima[first] = Math.Max(columnMinima[first], minimum.Value);
                    else spanningMinima.Add((first, count, singlesOnly, minimum.Value,
                        ResolveTableCellHorizontalEdgeInset(cell, "left", cell.Margins.LeftPoints, fixedScale) +
                        ResolveTableCellHorizontalEdgeInset(cell, "right", cell.Margins.RightPoints, fixedScale)));
                }
                if (!qualified)
                {
                    break;
                }
            }
            ExtendSpans(columnMinima, spanningMinima);
            qualified &= columnMinima.Zip(columnMaxima).All(pair => pair.First <= pair.Second + 0.000001d);
            double totalMinimum = columnMinima.Sum();
            if (qualified && totalMinimum + totalContentInset <= availableTableWidth)
            {
                double expansion = totalContent > totalMinimum
                    ? Math.Max(0d, compressedContentTarget - totalMinimum) / (totalContent - totalMinimum)
                    : 0d;
                return ProjectColumns(columnMaxima
                    .Select((maximum, index) => contentInsets[index] + columnMinima[index] + expansion * (maximum - columnMinima[index]))
                    .ToArray());
            }
        }

        return ProjectColumns(columnMaxima
            .Select((columnMaximum, index) => pads[index] + contentTarget * columnMaximum / totalContent)
            .ToArray());
    }

    private static bool HasPreferredCellWidth(DocxTableCell cell)
    {
        if (cell.PreferredWidthPoints is > 0d)
        {
            return true;
        }

        return cell.PreferredWidthKind == DocxTableWidthKind.Percent &&
            DocxTable.TryReadPercentWidth(cell.PreferredWidthValue, out int fiftiethsPercent) &&
            fiftiethsPercent > 0;
    }

    private static double? MeasureTableCellMinContentWidth(
        DocxTableCell cell,
        IDocxTextMeasurer? measurer,
        DocxPageNumber? pageNumber,
        int? pageCount,
        double fixedScale,
        IReadOnlyDictionary<string, string>? markerLabels,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        CancellationToken cancellationToken)
    {
        double minimum = 0d;
        foreach (DocxBodyElement element in DocxTableCellContent.GetBodyElements(cell))
        {
            if (element is not DocxParagraphElement paragraphElement)
            {
                continue;
            }
            DocxParagraph paragraph = paragraphElement.Paragraph;
            double fontSize = GetParagraphFontSize(paragraph);
            var spans = NormalizeDynamicFieldMeasurementSpans(CreateTextSpans(paragraph.Runs, pageNumber, pageCount), pageNumber).ToList();
            foreach (DocxInlineReference reference in paragraph.InlineReferences)
            {
                if (reference.Kind == DocxRelatedStoryKind.Comment && reference.Id is { } id &&
                    markerLabels?.TryGetValue(id, out string? label) == true)
                {
                    if ((paragraph.ParagraphMarkRun ?? paragraph.Runs.FirstOrDefault()) is { } markRun)
                    {
                        spans.Add(new DocxTextSpan(label, markRun, -1, 0));
                    }
                }
            }
            string text = string.Concat(spans.Select(span => span.Text));
            // Positioned tabs and explicit breaks have their own width rules.
            if (text.IndexOfAny(['\t', '\r', '\n']) >= 0) return null;
            if (text.Any(static value => !OoxTextBreakRules.IsBreakableWhitespaceChar(value)))
            {
                // Text needs metrics. Picture and text-box extents can be
                // measured independently in cells with no text to lay out.
                if (measurer is not { } textMetrics) return null;

                var spanStarts = new int[spans.Count + 1];
                for (int index = 0; index < spans.Count; index++)
                    spanStarts[index + 1] = spanStarts[index] + spans[index].Text.Length;

                int start = 0;
                for (int index = 0; index < text.Length; index++)
                {
                    if (OoxTextBreakRules.IsBreakableWhitespaceChar(text[index]))
                    {
                        int afterSpaces = OoxTextBreakRules.EndOfBreakableSpaces(text, index, text.Length);
                        if (afterSpaces == text.Length || !OoxTextBreakRules.IsWordJoiner(text[afterSpaces]))
                        {
                            MeasureWord(index, false);
                            start = afterSpaces;
                        }
                        index = afterSpaces - 1;
                    }
                    else if (DocxLineBreakOpportunities.IsOpportunityAt(text, index + 1))
                    {
                        MeasureWord(index + 1, true);
                        start = index + 1;
                    }
                }
                MeasureWord(text.Length, false);

                void MeasureWord(int end, bool preserveTerminalSoftHyphen)
                {
                    if (end <= start) return;
                    IReadOnlyList<DocxTextSpan> word = SliceTextSpans(spans, start, end - start, spanStarts);
                    minimum = Math.Max(minimum, MeasureTextSpansForWrapping(word, fontSize, textMetrics, [], 0d, preserveTerminalSoftHyphen, pageNumber));
                }
            }
            foreach (DocxEquation equation in paragraph.Equations)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (mathEquations is not null && mathEquations.TryGetValue(equation, out var math))
                    minimum = Math.Max(minimum, math.Box.AdvanceWidth * fixedScale);
                else if (measurer is null)
                    return null;
            }
            foreach (DocxInlineImage image in paragraph.Images)
            {
                minimum = Math.Max(minimum, Math.Max(0d, image.WidthPoints) * fixedScale);
            }
            foreach (DocxInlineTextBox box in paragraph.InlineTextBoxes)
            {
                minimum = Math.Max(minimum, Math.Max(0d, ReadEmuPoints(box.ExtentCxValue) ?? 0d) * fixedScale);
            }
        }
        return minimum;
    }

    private static double? MeasureTableCellMaxContentWidth(
        DocxTableCell cell,
        IDocxTextMeasurer textMeasurer,
        double defaultTabStopPoints,
        DocxPageNumber? pageNumber,
        int? pageCount,
        double fixedScale,
        IReadOnlyDictionary<string, string>? commentMarkerLabels,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        CancellationToken cancellationToken,
        bool requireComplete = false)
    {
        double maxWidth = 0d;
        foreach (DocxBodyElement bodyElement in DocxTableCellContent.GetBodyElements(cell))
        {
            if (requireComplete) cancellationToken.ThrowIfCancellationRequested();
            if (bodyElement is not DocxParagraphElement paragraphElement)
            {
                if (requireComplete) return null;
                continue;
            }

            DocxParagraph paragraph = paragraphElement.Paragraph;
            if (requireComplete && (paragraph.ListLabel is not null || paragraph.InlineReferences.Count != 0 ||
                paragraph.DrawingOwners.Count != 0 || paragraph.InlineTextBoxes.Count != 0))
                return null;
            double fontSize = GetParagraphFontSize(paragraph);
            double paragraphWidth = 0d;
            // Intrinsic width and placement own the same source insets. Without
            // them an autofit cell can end before its first visible character.
            double paragraphInsets = GetParagraphFirstLineTextStartOffset(paragraph, fontSize,
                textMeasurer, fixedScale, defaultTabStopPoints) + Math.Max(0d, GetParagraphRightInset(paragraph, fixedScale));
            if (requireComplete)
                paragraphInsets = Math.Max(paragraphInsets, GetParagraphTextStartOffset(paragraph, fixedScale) +
                    Math.Max(0d, GetParagraphRightInset(paragraph, fixedScale)));
            if (paragraph.Equations.Count != 0 && mathEquations is not null)
            {
                if (requireComplete && !paragraph.Equations.All(mathEquations.ContainsKey)) return null;
                // Intrinsic maxima consume the same ordered advances as wrapping,
                // including mixed text, pictures and equations at authored breaks.
                if (TryMeasureOrderedInlineContent(paragraph, mathEquations, textMeasurer, fontSize,
                    double.MaxValue / 4d, double.MaxValue / 4d, 0d, Math.Max(1d, fontSize * fixedScale),
                    fixedScale, cancellationToken, out var lines, defaultTabStopPoints: defaultTabStopPoints,
                    pageNumber: requireComplete ? pageNumber : null, pageCount: requireComplete ? pageCount : null))
                {
                    if (requireComplete && !AllEquationsMeasured(lines, paragraph.Equations)) return null;
                    double advance = requireComplete ? lines.Max(MeasureMathExtent) : lines.Max(line => line.Advance);
                    maxWidth = Math.Max(maxWidth, advance > 0d ? advance + paragraphInsets : 0d);
                    continue;
                }
            }
            if (requireComplete && paragraph.Equations.Count != 0) return null;
            IReadOnlyList<DocxTextSpan> textSpans = CreateTextSpans(paragraph.Runs, pageNumber, pageCount);
            if (requireComplete && (textSpans.Any(span => span.Text.Contains('\t')) ||
                paragraph.Runs.Any(run => run.FieldKind is { } kind && kind.IsDynamic() &&
                    !DocxFieldText.CanResolve(kind, pageNumber, pageCount))))
                return null;
            if (textSpans.Count != 0)
            {
                double markerWidth = 0d;
                foreach (DocxInlineReference reference in paragraph.InlineReferences)
                {
                    if (reference.Kind == DocxRelatedStoryKind.Comment && reference.Id is { } id &&
                        commentMarkerLabels?.TryGetValue(id, out string? label) == true)
                    {
                        DocxTextRun? markRun = paragraph.ParagraphMarkRun ?? paragraph.Runs.FirstOrDefault();
                        markerWidth += textMeasurer.MeasureText(markRun, label,
                            paragraph.ParagraphMarkFontSize ?? fontSize);
                    }
                }
                // Empty source runs acquire a space for line-height/painting.
                // That paragraph mark is not intrinsic content width.
                var tabStops = ScaleTabStopPositions(paragraph.EffectiveProperties.TabStops, fixedScale);
                tabStops = ResolveFirstLineHangingTabStops(paragraph, tabStops, fixedScale) ?? tabStops;
                double textWidth = paragraph.Runs.Any(run => run.Text.Length != 0 || run.FieldKind is not null)
                    ? MeasureTextSpansForLayout(textSpans, fontSize, textMeasurer, tabStops, defaultTabStopPoints * fixedScale, pageNumber)
                    : 0d;
                // Affined pictures consume width beside text, just as in the
                // live cell wrapper; separate block pictures keep the maximum.
                textWidth += ResolveInlineImageWrapWidths(paragraph, textSpans, fixedScale).Sum(image => image.Width);
                paragraphWidth = markerWidth + textWidth;
            }

            foreach (DocxInlineImage image in paragraph.Images)
            {
                paragraphWidth = Math.Max(paragraphWidth, Math.Max(0d, image.WidthPoints) * fixedScale);
            }

            foreach (DocxInlineTextBox textBox in paragraph.InlineTextBoxes)
            {
                double boxWidth = ReadEmuPoints(textBox.ExtentCxValue) ?? 0d;
                paragraphWidth = Math.Max(paragraphWidth, Math.Max(0d, boxWidth) * fixedScale);
            }
            if (paragraphWidth > 0d) maxWidth = Math.Max(maxWidth, paragraphWidth + paragraphInsets);
        }

        return maxWidth;

        static bool AllEquationsMeasured(IReadOnlyList<DocxMeasuredInlineLine> lines, IReadOnlyList<DocxEquation> equations)
        {
            var measured = new HashSet<DocxEquation>(ReferenceEqualityComparer.Instance);
            foreach (DocxMeasuredInlineLine line in lines)
                foreach (DocxMeasuredInlineFragment fragment in line.Fragments)
                    if (fragment is { Source: DocxInlineEquation source, Math: not null }) measured.Add(source.Equation);
            return equations.All(measured.Contains);
        }

        double MeasureMathExtent(DocxMeasuredInlineLine line)
        {
            double extent = line.Advance;
            double offset = line.LeadingTabAdvance;
            foreach (DocxMeasuredInlineFragment fragment in line.Fragments)
            {
                offset += fragment.LeadingAdvance;
                if (fragment.Math is { } math) extent = Math.Max(extent, offset + math.Box.Width * fixedScale);
                offset += fragment.Advance;
            }
            return extent;
        }
    }
    // RV06: deleted/moveFrom text excluded from Runs by the markup view still sizes
    // columns in Office autofit, so the reader preserves it per paragraph and it is
    // measured here at the paragraph max font size.
    private static double MeasureTableCellDeletedTextWidth(DocxTableCell cell, IDocxTextMeasurer textMeasurer)
    {
        double total = 0d;
        foreach (DocxBodyElement bodyElement in DocxTableCellContent.GetBodyElements(cell))
        {
            if (bodyElement is not DocxParagraphElement paragraphElement)
            {
                continue;
            }

            DocxParagraph paragraph = paragraphElement.Paragraph;

            if (paragraph.DeletedText.Length == 0)
            {
                continue;
            }

            DocxTextRun? contextRun = null;
            foreach (DocxTextRun candidate in paragraph.Runs)
            {
                if (candidate.Text.Length != 0)
                {
                    contextRun = candidate;
                    break;
                }
            }
            total += textMeasurer.MeasureText(contextRun ?? paragraph.Runs.FirstOrDefault(), paragraph.DeletedText, GetParagraphFontSize(paragraph));
        }

        return total;
    }

    internal const int MaxLayoutGridColumns = 1024;

    private static int GetMaxGridColumnCount(DocxTable table)
    {
        int max = 0;
        foreach (DocxTableRow row in table.Rows)
        {
            long total = row.GridBefore;
            foreach (DocxTableCell cell in row.Cells)
            {
                total = checked(total + Math.Max(1, cell.GridSpan));
                if (total > MaxLayoutGridColumns)
                {
                    throw new OoxPdfLimitExceededException(
                        "DOCX table layout grid exceeds the maximum supported column count of " + MaxLayoutGridColumns + ".");
                }
            }

            max = Math.Max(max, (int)total);
        }

        return max;
    }

    // W6-a1: fixed table geometry joins scaled space; fixedScale reuses the layout
    // spacing scale (identical in every mode).
    private static double ResolveTableRowHeight(DocxTableRow row, double contentHeight, double fixedScale, bool isLastRow, double declaredBottomMarginAdvance = 0d)
    {
        double MaxBottomBorderWidth()
        {
            return row.Cells
                .Select(cell => DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.Borders, "bottom")))
                .DefaultIfEmpty(0d)
                .Max();
        }

        if (string.Equals(row.HeightRuleValue, "exact", StringComparison.OrdinalIgnoreCase) &&
            row.HeightPoints is { } exactHeight && exactHeight != 0d)
        {
            // MS-OI29500 §17.4.80(d): Word adds the largest resolved bottom
            // cell padding to the declared exact height, independently of clipping.
            double exact = Math.Max(1d, exactHeight * fixedScale) + ResolveTableRowBottomPadding(row, fixedScale);
            if (isLastRow)
            {
                // Office A/B (w8 exact-row probe, Word-COM rendered plus PdfInspect
                // border rects): an exact-36 bordered row renders 36.5 tall with cell
                // content top-anchored exactly like atLeast, so the exact height pins
                // the content box and the last-row bottom border still hangs below it.
                exact += MaxBottomBorderWidth();
            }

            return exact;
        }

        double declaredHeight = 0d;
        if (row.HeightPoints is { } sourceHeight &&
            !HasAutomaticTableRowHeight(sourceHeight, row.HeightRuleValue))
        {
            // A declared minimum uses the source-to-print scale. Measured
            // child frames already carry their physical dimensions.
            declaredHeight = HasMinimumTableRowHeight(sourceHeight, row.HeightRuleValue)
                ? sourceHeight * fixedScale : sourceHeight;
            declaredHeight += ResolveTableRowTopPadding(row, fixedScale) + declaredBottomMarginAdvance;
        }

        double height = Math.Max(declaredHeight, contentHeight);
        double ResolveTableRowCollapsedHorizontalBorderAdvance()
        {
            double maxBottom = MaxBottomBorderWidth();
            if (maxBottom > 0d)
            {
                return maxBottom;
            }
    
            return row.Cells
                .Select(cell => DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.Borders, "top")))
                .DefaultIfEmpty(0d)
                .Max();
        }

        height += ResolveTableRowCollapsedHorizontalBorderAdvance();
        if (isLastRow)
        {
            // Office A/B (w7 doc-start table probe, Word-COM rendered plus PdfInspect
            // border rects): Word hangs the last row bottom border BELOW cell content
            // (outside: 689.14 to 689.62 under content ending 689.62), while shared
            // interior borders straddle boundaries pitch-neutrally, so the table
            // terminus consumes one extra bottom width and following flow rides lower.
            // Unbordered last rows resolve zero width and stay bit-identical.
            height += MaxBottomBorderWidth();
        }

        return Math.Max(1d, height);
    }

    // Keep unmeasured rows with nested math out of the baseline-only fallback.
    private static bool HasPreparedNestedTableMath(DocxTableRow row,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token)
    {
        if (mathEquations is null || mathEquations.Count == 0) return false;
        foreach (var cell in row.Cells)
        foreach (var nested in DocxTableCellContent.GetBodyElements(cell).OfType<DocxTableElement>())
        foreach (var paragraph in DocxBlockTraversal.EnumerateTableParagraphs(nested.Table))
        {
            token.ThrowIfCancellationRequested();
            foreach (var equation in paragraph.Equations)
                if (mathEquations.ContainsKey(equation)) return true;
        }
        return false;
    }

    // Authored row heights, keeps, merges and positioned content retain their tail spacing.
    private static bool CanDiscardTableRowAfterSpacing(DocxTableRow row)
    {
        if (row.IsHeader || row.CantSplit || !HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue))
            return false;
        foreach (var cell in row.Cells)
        {
            if (cell.ParticipatesInVerticalMerge || cell.FitText || cell.GridSpan > 1 ||
                !cell.HasHorizontalTextDirection ||
                cell.VerticalAlignmentValue is not (null or "top")) return false;
            var elements = DocxTableCellContent.GetBodyElements(cell);
            if (elements.Count != 1 || elements[0] is not DocxParagraphElement element) return false;
            var paragraph = element.Paragraph;
            if (paragraph.Images.Count != 0 || paragraph.InlineTextBoxes.Count != 0 ||
                paragraph.InlineReferences.Count != 0 || paragraph.FieldReferences.Count != 0 ||
                paragraph.KeepRules.KeepNext == true ||
                paragraph.Spacing.LineRuleValue is not (null or "auto") ||
                paragraph.Runs.Any(run => run.VerticalAlignment != DocxRunVerticalAlignment.Baseline)) return false;
        }
        return true;
    }

    private static DocxTableFirstPageRows? TryResolveTableFirstPageRows(
        DocxTable table, DocxTableLayoutFrame frame, IDocxTextMeasurer measurer, double capacity, CancellationToken token)
    {
        if (table.Rows.Count < 2 || frame.RowHeights.Sum() <= capacity + .001d) return null;

        double openingAdjustment = 0d, insideWidth = 0d, closingWidth = 0d;
        double consumed = 0d;
        int lastFittingRow = -1;
        for (int i = 0; i < table.Rows.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            DocxTableRow row = table.Rows[i];
            bool terminal = i + 1 == table.Rows.Count;
            if (row.GridBefore != 0 || row.PageBreakBefore || table.ResolveCellSpacing(row) is > 0d ||
                row.Cells.Count != table.Rows[0].Cells.Count || row.Cells.Count == 0 || !CanDiscardTableRowAfterSpacing(row)) return null;

            (double Top, double Bottom, double Closing)? edges = null;
            double rowHeight = frame.RowHeights[i];
            double rowTopPadding = ResolveTableRowTopPadding(row, 1d);
            foreach (var cell in row.Cells)
            {
                token.ThrowIfCancellationRequested();
                var paragraph = ((DocxParagraphElement)DocxTableCellContent.GetBodyElements(cell)[0]).Paragraph;
                if (cell.HideEndCellMark || paragraph.PageBreakBefore || paragraph.ListLabel is not null ||
                    paragraph.Equations.Count != 0 || paragraph.DrawingOwners.Count != 0 ||
                    paragraph.InlineContent?.Any(item => item is DocxInlineBreak) == true) return null;

                var top = DocxTableBorderGeometry.Find(cell.Borders, "top");
                var bottom = DocxTableBorderGeometry.Find(cell.Borders, "bottom");
                var closing = terminal ? bottom : cell.PageClosingBottomBorder;
                if (!terminal && closing is null ||
                    !IsSimpleTableHorizontalEdge(top) || !IsSimpleTableHorizontalEdge(bottom) || !IsSimpleTableHorizontalEdge(closing)) return null;
                var widths = (Top: DocxTableBorderGeometry.ResolveVisibleWidth(top),
                    Bottom: DocxTableBorderGeometry.ResolveVisibleWidth(bottom),
                    Closing: DocxTableBorderGeometry.ResolveVisibleWidth(closing));
                if (edges is { } known && widths != known) return null;
                edges = widths;

                // Check the existing measured advance against an ordinary line.
                // A wrapped or independently sized row must keep its split policy.
                var spacing = ResolveTableCellParagraphSpacingProfile(cell, null, paragraph, 0d, 1d, first: true, last: true);
                double lineHeight = QuantizeTableCellWrappedLineHeight(ResolveLineHeight(paragraph,
                    GetParagraphFontSize(paragraph), measurer), 1);
                double expected = rowTopPadding + ResolveTableCellVerticalPadding(cell.Margins.BottomPoints, 1d) +
                    spacing.AppliedBeforeSpacing + lineHeight + spacing.ParagraphAfterSpacing +
                    (widths.Bottom > 0d ? widths.Bottom : widths.Top) + (terminal ? widths.Bottom : 0d);
                if (!double.IsFinite(rowHeight) || Math.Abs(rowHeight - expected) > .001d) return null;
            }

            var (topWidth, bottomWidth, exteriorWidth) = edges!.Value;
            if (i == 0)
            {
                insideWidth = bottomWidth;
                closingWidth = exteriorWidth;
                // Place each shared band above the text of the row it insets.
                // The first row needs its exterior top in place of that band.
                if (insideWidth == 0d && closingWidth == 0d) return null;
                openingAdjustment = insideWidth > 0d ? topWidth - insideWidth : 0d;
            }
            else if (topWidth != insideWidth || (!terminal && bottomWidth != insideWidth) || exteriorWidth != closingWidth)
                return null;

            consumed += rowHeight;
            if (!terminal && openingAdjustment + consumed + closingWidth <= capacity + .001d)
                lastFittingRow = i;
        }

        if (lastFittingRow < 0) return null;
        var source = table.Rows[lastFittingRow];
        var projected = source with { Cells = source.Cells.Select(cell => cell with {
            Borders = [cell.PageClosingBottomBorder!, .. cell.Borders.Where(border =>
                !string.Equals(border.Edge, "bottom", StringComparison.OrdinalIgnoreCase))]
        }).ToArray() };
        return new(frame, lastFittingRow, openingAdjustment, closingWidth, projected);
    }

    private static (DocxTableRow Row, double Height)? TryResolveTablePageOpeningRow(
        DocxTable table, DocxTableRow row, double rowHeight, double capacity, double scale)
    {
        if (row.IsHeader || !HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue) ||
            table.ResolveCellSpacing(row) is > 0d || !row.Cells.Any(cell => cell.PageOpeningTopBorder is not null) ||
            row.Cells.Any(cell => cell.ParticipatesInVerticalMerge || !cell.HasHorizontalTextDirection ||
                cell.VerticalAlignment != DocxTableCellVerticalAlignment.Top)) return null;

        double heightDelta = double.NegativeInfinity;
        var cells = new DocxTableCell[row.Cells.Count];
        for (int i = 0; i < cells.Length; i++)
        {
            DocxTableCell cell = row.Cells[i];
            if (cell.PageOpeningTopBorder is not { } opening)
            {
                heightDelta = Math.Max(heightDelta, 0d);
                cells[i] = cell;
                continue;
            }
            var shared = DocxTableBorderGeometry.Find(cell.Borders, "top");
            if (!IsSimpleTableHorizontalEdge(opening) || !IsSimpleTableHorizontalEdge(shared)) return null;
            var placed = cell with { Borders = [opening, .. cell.Borders.Where(border =>
                !string.Equals(border.Edge, "top", StringComparison.OrdinalIgnoreCase))] };
            heightDelta = Math.Max(heightDelta,
                ResolveTableCellTopBorderContentInset(placed, scale) - ResolveTableCellTopBorderContentInset(cell, scale));
            cells[i] = placed;
        }

        // The placed edge and its inset move together. Reserve the largest
        // change across the cells so none loses previously admitted space.
        double height = rowHeight + heightDelta;
        return double.IsFinite(height) && height > 0d && height <= capacity + .001d
            ? (row with { Cells = cells }, height) : null;
    }

    private static bool IsSimpleTableHorizontalEdge(DocxTableCellBorder? edge) => edge is null ||
        DocxTableBorderGeometry.Classify(edge.Value) is DocxTableBorderKind.Single or DocxTableBorderKind.Suppressed;

    private static void AddTableRowLayout(
        DocxTable table,
        DocxTableLayoutContext tableContext,
        DocxTableRow row,
        int rowIndex,
        IReadOnlyList<double> rowHeights,
        IReadOnlyList<double> effectiveColumns,
        double scale,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        Func<DocxPageNumber> getPageNumber,
        ref List<DocxLayoutItem> currentItems,
        ref double cursorY,
        double paragraphSpacingScale,
        DocxTableCellTextLinesMemo? cellMemo = null,
        double? admittedHeight = null,
        DocxPageNumber? fieldPageNumber = null,
        bool isRepeatedHeader = false,
        double? placedRowHeight = null,
        HashSet<DocxTableCell>? consumedMergeSources = null)
    {
        double rowHeight = admittedHeight ?? placedRowHeight ?? rowHeights[rowIndex];
        var placed = CreateCompleteTableRowLayout(table, tableContext, row, rowIndex, rowHeights, effectiveColumns, scale,
            textMeasurer, defaultTabStopPoints, getPageNumber, cursorY, rowHeight, paragraphSpacingScale, cellMemo,
            fieldPageNumber, currentItems.LastOrDefault() as DocxTableRowLayout, placedRowHeight, consumedMergeSources);
        currentItems.Add(isRepeatedHeader ? placed with { IsRepeatedHeader = true } : placed);
        cursorY -= rowHeight;
    }

    private static DocxTableRowLayout CreateCompleteTableRowLayout(
        DocxTable table,
        DocxTableLayoutContext tableContext,
        DocxTableRow row,
        int rowIndex,
        IReadOnlyList<double> rowHeights,
        IReadOnlyList<double> effectiveColumns,
        double scale,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        Func<DocxPageNumber> getPageNumber,
        double cursorY,
        double rowHeight,
        double paragraphSpacingScale,
        DocxTableCellTextLinesMemo? cellMemo,
        DocxPageNumber? fieldPageNumber = null,
        DocxTableRowLayout? previousRow = null,
        double? fullSourceRowHeight = null,
        HashSet<DocxTableCell>? consumedMergeSources = null) =>
        CreateTableRowLayout(
            table,
            tableContext,
            row,
            rowIndex,
            rowHeights,
            effectiveColumns,
            scale,
            textMeasurer,
            defaultTabStopPoints,
            getPageNumber,
            cursorY,
            rowHeight,
            logicalRowTopY: cursorY,
            FragmentIndex: 0,
            FragmentCount: 1,
            FragmentReason: "None",
            Story: null,
            pageCount: tableContext.PageCount,
            paragraphSpacingScale: paragraphSpacingScale,
            cellMemo: cellMemo,
            adjustAtLeastBodySpacing: true,
            fieldPageNumber: fieldPageNumber,
            previousRow: previousRow,
            fullSourceRowHeight: fullSourceRowHeight,
            consumedMergeSources: consumedMergeSources);

    private static double ResolveTableRowContinuationCapacity(DocxTableRow row, DocxTableLayoutFrame frame,
        IReadOnlyList<(DocxTableRow Row, int RowIndex)> headerRows, double continuationPageHeight)
    {
        double pageCapacity = Math.Min(frame.PageContentHeight, continuationPageHeight);
        return row.IsHeader ? pageCapacity : Math.Max(1d, pageCapacity -
            headerRows.Sum(entry => frame.RowHeights[entry.RowIndex]));
    }

    private static void AddSplitTableRowLayout(
        DocxTable table,
        DocxTableRow row,
        int rowIndex,
        DocxTableLayoutFrame initialFrame,
        int sourceColumnCount,
        IReadOnlyList<(DocxTableRow Row, int RowIndex)> headerRows,
        IReadOnlyList<DocxPageNumber?> headerSourcePages,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        Func<DocxPageNumber> getPageNumber,
        ref List<DocxLayoutItem> currentItems,
        ref double cursorY,
        Func<DocxTableLayoutFrame> resolveFrame,
        IReadOnlyList<double> fragmentBoundariesFromRowTop,
        Action advanceFrame,
        double paragraphSpacingScale,
        double splitPitch,
        double continuationPageHeight,
        Func<double> getFrameBottom,
        Func<DocxTableLayoutFrame, double, double, double>? resolveWrapCursor,
        DocxTableCellTextLinesMemo? cellMemo,
        IReadOnlyList<DocxCellOwnedRowFragment>? cellFragments,
        HashSet<DocxTableCell>? consumedMergeSources)
    {
        double rowHeight = initialFrame.RowHeights[rowIndex];
        double continuationContentHeight = ResolveTableRowContinuationCapacity(row, initialFrame, headerRows, continuationPageHeight);
        IReadOnlyList<double> fragmentHeights = cellFragments is null
            ? ComputeTableRowFragmentHeights(rowHeight, fragmentBoundariesFromRowTop, continuationContentHeight, splitPitch)
            : cellFragments.Select(fragment => fragment.Height).ToArray();
        double minimumContinuationHeight = 0d;
        // A measured height without an authored value has no continuation floor.
        if (row is { HeightValue: not null, HeightPoints: { } sourceMinimum } &&
            HasMinimumTableRowHeight(sourceMinimum, row.HeightRuleValue) &&
            sourceColumnCount == 1 && !row.IsHeader && !row.Cells.Any(cell => cell.ParticipatesInVerticalMerge))
        {
            minimumContinuationHeight = sourceMinimum * paragraphSpacingScale +
                ResolveTableRowTopPadding(row, paragraphSpacingScale) + ResolveTableRowBottomPadding(row, paragraphSpacingScale) +
                BorderBand(table.Rows[0], "top");
            if (rowIndex == table.Rows.Count - 1) minimumContinuationHeight += BorderBand(row, "bottom");
        }
        double consumedHeight = 0d;
        DocxTableLayoutFrame frame = initialFrame;
        for (int fragmentIndex = 0; fragmentIndex < fragmentHeights.Count; fragmentIndex++)
        {
            // A continuing minimum row can reserve padding below its source
            // slice. Keep row geometry and the consumed source height separate.
            double sourceFragmentHeight = fragmentHeights[fragmentIndex];
            double fragmentHeight = sourceFragmentHeight;
            if (fragmentIndex != 0 && minimumContinuationHeight > sourceFragmentHeight)
                fragmentHeight = Math.Max(sourceFragmentHeight, Math.Min(minimumContinuationHeight, cursorY - getFrameBottom()));
            currentItems.Add(CreateTableRowLayout(
                table,
                frame.Context,
                row,
                rowIndex,
                frame.RowHeights,
                frame.EffectiveColumns,
                frame.Scale,
                textMeasurer,
                defaultTabStopPoints,
                getPageNumber,
                cursorY,
                fragmentHeight,
                logicalRowTopY: cursorY + consumedHeight,
                FragmentIndex: fragmentIndex,
                FragmentCount: fragmentHeights.Count,
                FragmentReason: "PageBoundary",
                Story: null,
                pageCount: frame.Context.PageCount,
                paragraphSpacingScale: paragraphSpacingScale,
                cellMemo: cellMemo,
                adjustAtLeastBodySpacing: true,
                cellSources: cellFragments?[fragmentIndex].Cells,
                previousRow: currentItems.LastOrDefault() as DocxTableRowLayout,
                sourceFragmentHeight: sourceFragmentHeight != fragmentHeight ? sourceFragmentHeight : null,
                consumedMergeSources: consumedMergeSources) with {
                    FootnoteReservations = cellFragments?[fragmentIndex].FootnoteReservations ?? []
                });
            cursorY -= fragmentHeight;
            consumedHeight += sourceFragmentHeight;

            if (fragmentIndex + 1 < fragmentHeights.Count)
            {
                AdvanceFragmentFrame();
                if (!row.IsHeader)
                {
                    var (repeatedFrame, repeated) = AddRepeatedTableHeaderRows(table, rowIndex, frame, headerRows, headerSourcePages,
                        textMeasurer, defaultTabStopPoints, getPageNumber, ref currentItems, ref cursorY,
                        paragraphSpacingScale, getFrameBottom, () => frame, AdvanceFragmentFrame, resolveWrapCursor,
                        followingFragmentHeight: fragmentHeights[fragmentIndex + 1]);
                    frame = repeated ? resolveFrame() : repeatedFrame;
                    if (!HasCompatibleGrid())
                        throw new NotSupportedException("DOCX table row continuation requires a compatible column grid.");
                }
            }
        }

        static double BorderBand(DocxTableRow edgeRow, string edge) => edgeRow.Cells
            .Select(cell => DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.Borders, edge)))
            .DefaultIfEmpty(0d).Max();

        bool HasCompatibleGrid() => sourceColumnCount == 1 ||
            frame.Context.ResolvedColumnWidths.SequenceEqual(initialFrame.Context.ResolvedColumnWidths);

        void AdvanceFragmentFrame()
        {
            // Both ordinal line windows and legacy height cuts refer to ink
            // measured at the initial grid. Keep the destination's live origin,
            // but advance past columns that would wrap that source differently.
            for (int column = 0; column < sourceColumnCount; column++)
            {
                initialFrame.Context.CancellationToken.ThrowIfCancellationRequested();
                advanceFrame();
                frame = resolveFrame();
                if (HasCompatibleGrid()) return;
            }
            throw new NotSupportedException("DOCX table row continuation requires a compatible column grid.");
        }
    }

    private static (DocxTableLayoutFrame Frame, bool Repeated) AddRepeatedTableHeaderRows(
        DocxTable table,
        int bodyRowIndex,
        DocxTableLayoutFrame frame,
        IReadOnlyList<(DocxTableRow Row, int RowIndex)> headerRows,
        IReadOnlyList<DocxPageNumber?> headerSourcePages,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        Func<DocxPageNumber> getPageNumber,
        ref List<DocxLayoutItem> currentItems,
        ref double cursorY,
        double paragraphSpacingScale,
        Func<double> getFrameBottom,
        Func<DocxTableLayoutFrame> resolveFrame,
        Action advanceFrame,
        Func<DocxTableLayoutFrame, double, double, double>? resolveWrapCursor,
        double? followingFragmentHeight = null)
    {
        CancellationToken cancellationToken = frame.Context.CancellationToken;
        bool repeat = headerRows.Count != 0;
        bool keepCompleteRow = followingFragmentHeight is null && table.Rows[bodyRowIndex].CantSplit;
        if (repeat && (resolveWrapCursor is not null || keepCompleteRow))
        {
            while (true)
            {
                cancellationToken.ThrowIfCancellationRequested();
                double headerHeight = headerRows.Sum(entry => frame.RowHeights[entry.RowIndex]);
                double bodyHeight = followingFragmentHeight ?? frame.RowHeights[bodyRowIndex];
                double groupHeight = headerHeight + bodyHeight;
                double bottom = getFrameBottom();
                double available = cursorY - bottom;
                // A generated heading must leave room for a complete row that
                // can fit in the active frame on its own. Planned continuations
                // already accounted for their repeated headings.
                if (keepCompleteRow && groupHeight > frame.PageContentHeight &&
                    groupHeight > available && bodyHeight <= available &&
                    (resolveWrapCursor is null || resolveWrapCursor(frame, cursorY, bodyHeight) - bottom >= bodyHeight))
                {
                    repeat = false;
                    break;
                }
                if (resolveWrapCursor is null) break;
                double top = resolveWrapCursor(frame, cursorY, groupHeight);
                // Oversized source rows retain the existing fragmentation
                // policy. A repeat still needs room for its complete headings.
                double required = groupHeight <= frame.PageContentHeight ? groupHeight : headerHeight;
                double unwrappedTop = bottom + frame.PageContentHeight;
                if (required <= frame.PageContentHeight && top - required < bottom &&
                    (top < cursorY || cursorY < unwrappedTop &&
                        resolveWrapCursor(frame, unwrappedTop, groupHeight) < unwrappedTop))
                {
                    // This frame lost usable height to a drawing. Defer the
                    // whole group before painting any of its source rows.
                    advanceFrame();
                    frame = resolveFrame();
                    continue;
                }
                cursorY = top;
                break;
            }
        }
        cancellationToken.ThrowIfCancellationRequested();
        OoxConversionBudget.Current?.AdmitDocxLayoutPages(getPageNumber().Physical);
        cancellationToken.ThrowIfCancellationRequested();
        if (!repeat) return (frame, false);
        foreach ((DocxTableRow headerRow, int headerRowIndex) in headerRows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            AddTableRowLayout(table, frame.Context, headerRow, headerRowIndex, frame.RowHeights, frame.EffectiveColumns,
                frame.Scale, textMeasurer, defaultTabStopPoints, getPageNumber, ref currentItems, ref cursorY, paragraphSpacingScale,
                fieldPageNumber: ResolveTableHeaderPageNumber(headerRowIndex, null, headerSourcePages),
                isRepeatedHeader: true);
        }
        return (frame, true);
    }

    internal const int MaxTableRowFragments = 1000;

    // RV06 pagination probe (edge-page-auto, Word 16.0): split fragments pack whole
    // lines by floor capacity. Flooring a fragment height to whole line pitches keeps
    // exact fits bit-identical while fractional remainders stop squeezing an extra
    // line in. Non-positive pitches (unknown) leave heights untouched.
    private static double FloorTableRowFragmentHeightToPitch(double height, double pitch)
    {
        if (!(pitch > 0d) || !double.IsFinite(height) || !double.IsFinite(pitch))
        {
            return height;
        }

        double floored = Math.Floor(height / pitch) * pitch;
        return floored >= pitch ? floored : height;
    }

    private static IReadOnlyList<double> ComputeTableRowFragmentHeights(double rowHeight, IReadOnlyList<double> fragmentBoundariesFromRowTop, double pageContentHeight, double splitPitch = 0d)
    {
        // validate geometry before fragment expansion and require numeric
        // progress so extreme authored heights cannot append unbounded fragments.
        if (!double.IsFinite(rowHeight) || !double.IsFinite(pageContentHeight))
        {
            throw new OoxPdfLimitExceededException("DOCX table row geometry is not finite.");
        }

        if (rowHeight <= 0d || rowHeight > 100000d)
        {
            throw new OoxPdfLimitExceededException("DOCX table row height exceeds the maximum supported height.");
        }

        var fragments = new List<double>();
        double consumedHeight = 0d;
        double fullPageHeight = Math.Max(1d, pageContentHeight);
        if (!double.IsFinite(fullPageHeight) || fullPageHeight < 1d)
        {
            throw new OoxPdfLimitExceededException("DOCX table continuation height is invalid.");
        }

        foreach (double boundary in fragmentBoundariesFromRowTop.Order())
        {
            if (!double.IsFinite(boundary))
            {
                throw new OoxPdfLimitExceededException("DOCX table fragment boundary is not finite.");
            }

            double clampedBoundary = Math.Min(rowHeight, Math.Max(0d, boundary));
            if (clampedBoundary <= consumedHeight + 0.001d)
            {
                continue;
            }

            AddTableRowFragmentSegmentHeights(fragments, clampedBoundary - consumedHeight, fullPageHeight, splitPitch);
            consumedHeight = clampedBoundary;
        }

        AddTableRowFragmentSegmentHeights(fragments, rowHeight - consumedHeight, fullPageHeight, splitPitch);
        return fragments.Count == 0 ? [Math.Max(1d, rowHeight)] : fragments;
    }

    private static void AddTableRowFragmentSegmentHeights(List<double> fragments, double segmentHeight, double fullPageHeight, double splitPitch = 0d)
    {
        if (!double.IsFinite(segmentHeight) || !double.IsFinite(fullPageHeight))
        {
            throw new OoxPdfLimitExceededException("DOCX table fragment geometry is not finite.");
        }

        if (fullPageHeight < 1d)
        {
            throw new OoxPdfLimitExceededException("DOCX table continuation height is invalid.");
        }

        // Require numeric progress: extreme doubles can make subtraction stop
        // changing the value and loop without bound (M06).
        double remainingHeight = segmentHeight;
        double pageChunkHeight = FloorTableRowFragmentHeightToPitch(fullPageHeight, splitPitch);
        double lastRemaining = double.PositiveInfinity;
        while (remainingHeight > pageChunkHeight + 0.001d)
        {
            if (fragments.Count >= MaxTableRowFragments)
            {
                throw new OoxPdfLimitExceededException(
                    "DOCX table row exceeds the maximum supported fragment count of " + MaxTableRowFragments + ".");
            }

            if (!(remainingHeight < lastRemaining))
            {
                throw new OoxPdfLimitExceededException("DOCX table row fragmentation cannot progress.");
            }

            lastRemaining = remainingHeight;
            fragments.Add(pageChunkHeight);
            double next = remainingHeight - pageChunkHeight;
            if (!(next < remainingHeight))
            {
                throw new OoxPdfLimitExceededException("DOCX table row fragmentation cannot progress.");
            }

            remainingHeight = next;
        }

        if (remainingHeight > 0.001d)
        {
            if (fragments.Count >= MaxTableRowFragments)
            {
                throw new OoxPdfLimitExceededException(
                    "DOCX table row exceeds the maximum supported fragment count of " + MaxTableRowFragments + ".");
            }

            fragments.Add(remainingHeight);
        }
    }

    private static DocxTableRowLayout CreateTableRowLayout(
        DocxTable table,
        DocxTableLayoutContext tableContext,
        DocxTableRow row,
        int rowIndex,
        IReadOnlyList<double> rowHeights,
        IReadOnlyList<double> effectiveColumns,
        double scale,
        IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints,
        Func<DocxPageNumber> getPageNumber,
        double cursorY,
        double rowHeight,
        double logicalRowTopY,
        int FragmentIndex,
        int FragmentCount,
        string FragmentReason,
        DocxStoryId? Story,
        int? pageCount,
        double paragraphSpacingScale,
        DocxTableCellTextLinesMemo? cellMemo = null,
        bool adjustAtLeastBodySpacing = false,
        IReadOnlyList<DocxCellSourceWindow>? cellSources = null,
        DocxPageNumber? fieldPageNumber = null,
        DocxTableRowLayout? previousRow = null,
        double? sourceFragmentHeight = null,
        double? fullSourceRowHeight = null,
        HashSet<DocxTableCell>? consumedMergeSources = null)
    {
        double[] cellWidths = GetTableRowCellWidths(row, effectiveColumns, scale);
        double rowTopPadding = ResolveTableRowTopPadding(row, paragraphSpacingScale);
        double fullRowHeight = fullSourceRowHeight ?? rowHeights[rowIndex];
        double fragmentOffsetFromRowTop = logicalRowTopY - cursorY;
        bool placeFromRight = tableContext.PlacesCellsRightToLeft;
        double cellX = placeFromRight ? tableContext.TableX + tableContext.ResolvedTableWidth
            : tableContext.TableX + effectiveColumns.Take(row.GridBefore).Sum() * scale;
        double cellSpacing = (table.ResolveCellSpacing(row) ?? 0d) * paragraphSpacingScale;
        double cellY = cursorY - rowHeight;
        double topInset = 0d, bottomInset = 0d;
        if (tableContext.SeparatedBorder is { } separation)
        {
            cellX += separation.SideInset;
            cellSpacing = separation.CellGap;
            topInset = separation.RowTopInset(rowIndex, IsPrecededByTableRow(tableContext, rowIndex, previousRow));
            bottomInset = rowIndex == table.Rows.Count - 1 ? separation.CellGap : 0d;
        }
        var cells = new List<DocxTableCellLayout>(row.Cells.Count);
        int gridColumnIndex = row.GridBefore;
        for (int columnIndex = 0; columnIndex < row.Cells.Count; columnIndex++)
        {
            double cellWidth = cellWidths[columnIndex];
            if (placeFromRight) cellX -= cellWidth;
            DocxTableCell cell = row.Cells[columnIndex];
            DocxCellSourceWindow? sourceWindow = cellSources?[columnIndex];
            double fullCellY = (sourceWindow is { } source ? cursorY + source.Offset : logicalRowTopY) - fullRowHeight + bottomInset;
            bool isVerticalMergeContinuation = cell.IsVerticalMergeContinuation;
            DocxVerticalMergeOwner? verticalMergeOwner = isVerticalMergeContinuation
                ? FindVerticalMergeRestartOwner(table, rowIndex, gridColumnIndex)
                : null;
            DocxTableCellVisualOwnership visualOwnership = isVerticalMergeContinuation
                ? verticalMergeOwner is null
                    ? DocxTableCellVisualOwnership.MissingVerticalMergeOwner
                    : DocxTableCellVisualOwnership.VerticalMergeOwner
                : DocxTableCellVisualOwnership.OwnCell;
            double visualHeight = rowHeight - topInset - bottomInset;
            double visualY = cellY + bottomInset;
            double fullVisualHeight = fullRowHeight - topInset - bottomInset;
            double fullVisualY = fullCellY;
            if (cell.IsVerticalMergeRestart)
            {
                fullVisualHeight = GetVerticalMergeSpanHeight(table, rowIndex, gridColumnIndex, rowHeights) - topInset -
                    (tableContext.SeparatedBorder?.CellGap ?? 0d);
                fullVisualY = cursorY - topInset - fullVisualHeight;
                if (FragmentCount == 1)
                {
                    visualHeight = fullVisualHeight;
                    visualY = fullVisualY;
                }
            }

            if (verticalMergeOwner is { } merge &&
                CoveringMergeBottom(merge, previousRow, tableContext, rowIndex, cellX, cellWidth, visualY, visualHeight) is { } bottom)
                verticalMergeOwner = merge with {
                    CoveredBottom = bottom,
                    EndsAtRowBottom = Math.Abs(visualY - bottom) <= .001d
                };

            var currentPageNumber = getPageNumber();
            int currentPageIndex = Math.Max(0, currentPageNumber.Physical - 1);
            var counterPageNumber = fieldPageNumber ?? currentPageNumber;

            DocxTableCell contentCell = verticalMergeOwner?.Cell ?? cell;
            bool sourceConsumed = sourceWindow is null && (verticalMergeOwner is not null || cell.IsVerticalMergeRestart) &&
                consumedMergeSources?.Contains(contentCell) == true;
            double contentY = isVerticalMergeContinuation ? visualY : fullVisualY;
            double contentHeight = isVerticalMergeContinuation ? visualHeight : fullVisualHeight;
            double contentPaddingLeft = ResolveTableCellHorizontalEdgeInset(contentCell, "left", contentCell.Margins.LeftPoints, paragraphSpacingScale);
            double contentPaddingTop = rowTopPadding;
            double contentPaddingRight = ResolveTableCellHorizontalEdgeInset(contentCell, "right", contentCell.Margins.RightPoints, paragraphSpacingScale);
            double contentPaddingBottom = ResolveTableCellVerticalPadding(contentCell.Margins.BottomPoints, paragraphSpacingScale);
            var (cellTextLines, cellPlacedImages, cellPlacedBoxes, cellNestedRows, cellUsedHeight, drawingAnchors, hiddenMarkBookmarks, _) =
                sourceConsumed || visualOwnership == DocxTableCellVisualOwnership.MissingVerticalMergeOwner
                ? (Array.Empty<DocxTextLineLayout>(), Array.Empty<DocxInlineImageLayout>(), Array.Empty<DocxInlineTextBoxLayout>(), Array.Empty<DocxTableRowLayout>(), 0d, Array.Empty<DocxPlacedDrawingAnchor>(), null, 0d)
                : LayoutTableCellContent(contentCell, cellX, contentY, cellWidth, contentHeight, rowTopPadding, textMeasurer,
                    defaultTabStopPoints, counterPageNumber, pageCount, paragraphSpacingScale, cellMemo, currentPageIndex,
                    tableContext.MathEquations, tableContext.CancellationToken, tableContext.ParentCellContentWidth,
                    tableContext.FitsNestedPictures, alignContent: sourceWindow is null,
                    squareWrap: FragmentCount == 1 && visualOwnership == DocxTableCellVisualOwnership.OwnCell
                        ? tableContext.CellWrapClearances?.GetValueOrDefault(contentCell)?.SquareRectangle
                        : null,
                    separatesNestedBorders: tableContext.SeparatedBorder is not null);
            DocxCellWrapClearance? appliedWrap = !sourceConsumed && visualOwnership == DocxTableCellVisualOwnership.OwnCell
                ? ApplyTableCellWrap(tableContext, contentCell, FragmentCount > 1,
                    ref cellTextLines, ref cellPlacedImages, ref drawingAnchors, ref cellUsedHeight,
                    contentY + contentHeight, ref hiddenMarkBookmarks)
                : null;
            if (!sourceConsumed && adjustAtLeastBodySpacing && FragmentCount == 1 && paragraphSpacingScale == 1d)
                (cellTextLines, cellPlacedImages) = AdjustTableMinimumLinePlacement(table, row, contentCell, cellTextLines, cellPlacedImages, textMeasurer,
                    contentHeight, rowTopPadding, cellUsedHeight, rowIndex == table.Rows.Count - 1,
                    rowIndex < tableContext.AlignedMinimumRowBottomMargins.Count ? tableContext.AlignedMinimumRowBottomMargins[rowIndex] : 0d,
                    tableContext.AutomaticMinimumRowPlacement && HasAutomaticTableRowHeight(row.HeightPoints, row.HeightRuleValue),
                    tableContext.CancellationToken, ref hiddenMarkBookmarks);
            // Publish the printed baseline before fragment membership, so the
            // admitted line is painted at the same position inside its clip.
            double fragmentBaselineScale = ResolveTableRowFragmentBaselineScale(row, paragraphSpacingScale, FragmentCount);
            double fragmentBaselineCorrection = !sourceConsumed && fragmentBaselineScale < 1d && textMeasurer is not null
                ? ResolveTableCellFirstBaselineInset(DocxTableCellContent.GetMetricParagraphs(contentCell, tableContext.CancellationToken),
                    textMeasurer) * (1d - fragmentBaselineScale) : 0d;
            if (fragmentBaselineCorrection != 0d)
            {
                cellTextLines = cellTextLines.Select(line => line with
                    { BaselineY = line.BaselineY + fragmentBaselineCorrection }).ToArray();
                cellPlacedBoxes = cellPlacedBoxes.Select(box => ShiftInlineTextBox(box, fragmentBaselineCorrection, 0d)).ToArray();
            }
            // The physical row is shared, but each cell admits its own complete
            // source lines. A taller neighbor must not expose an unconsumed line
            // or object through the larger row clip.
            IReadOnlyList<DocxTextLineLayout> ownedLines = cellTextLines;
            double fragmentContentY = sourceFragmentHeight is { } sourceHeight ? cursorY - sourceHeight : visualY;
            double fragmentContentHeight = sourceFragmentHeight ?? visualHeight;
            if (sourceWindow is { } window)
            {
                if (!window.UsesNestedTextLines)
                {
                    if (window.FirstLine > cellTextLines.Count - window.LineCount)
                        throw new InvalidOperationException("DOCX cell source lines changed during fragment placement.");
                    ownedLines = cellTextLines.Skip(window.FirstLine).Take(window.LineCount).ToArray();
                }
                fragmentContentY = Math.Max(visualY, cursorY - window.Height);
                fragmentContentHeight = Math.Max(0d, Math.Min(visualY + visualHeight, cursorY) - fragmentContentY);
            }
            IReadOnlyList<DocxTextLineLayout> textLines = ownedLines
                .Where(line => IsTextLineVisibleInCellFragmentGeometry(line, fragmentContentY, fragmentContentHeight, FragmentIndex, FragmentCount))
                .ToArray();
            if (sourceWindow is { VerticalOffset: > 0d } alignedWindow)
                textLines = ShiftTextLines(textLines, -alignedWindow.VerticalOffset, 0d);
            bool hasDrawingAnchors = drawingAnchors.Count != 0;
            if (FragmentCount > 1 && hasDrawingAnchors)
            {
                // The first admitted line owns the drawing, even when the
                // paragraph itself continues in another physical fragment.
                var owners = new HashSet<DocxParagraphDrawingOwner>();
                HashSet<int>? successorParagraphs = drawingAnchors.Any(anchor => anchor.FollowingParagraphIndex is not null) ? [] : null;
                foreach (var line in textLines)
                {
                    tableContext.CancellationToken.ThrowIfCancellationRequested();
                    if (line is not { IsFirstParagraphLine: true, SourceParagraph: { } paragraph }) continue;
                    owners.UnionWith(paragraph.DrawingOwners);
                    if (line.SourceParagraphIndex is { } successor) successorParagraphs?.Add(successor);
                }
                drawingAnchors = drawingAnchors.Where(anchor => anchor.FollowingParagraphIndex is { } following
                    ? successorParagraphs!.Contains(following) : owners.Contains(anchor.Owner)).Select(anchor =>
                {
                    var placed = anchor.TranslateY(fragmentBaselineCorrection);
                    return placed with { Bottom = Math.Max(fragmentContentY, placed.Bottom) };
                }).ToArray();
            }
            // Keep the original frame for row fragmentation and source membership.
            bool positionExactCellPictures = Story is null && tableContext.SourceBlockIndex >= 0 &&
                !table.HasFloatingPosition && !row.IsHeader && FragmentCount == 1 && paragraphSpacingScale == 1d &&
                visualOwnership == DocxTableCellVisualOwnership.OwnCell && cell.HasHorizontalTextDirection &&
                !cell.ParticipatesInVerticalMerge && appliedWrap is null;
            IReadOnlyList<DocxInlineImageLayout> inlineImages = cellPlacedImages
                .Where(image => VerticalOverlap(image.Y, image.Height, fragmentContentY, fragmentContentHeight) > 0.001d)
                .Select(image => positionExactCellPictures && image.Story?.Kind == DocxStoryKind.TableCell &&
                    image.SourceParagraph is { } owner && !DocxTableCellContent.FitTextAppliesTo(cell, owner)
                    ? PositionOrderedPictureInExactLine(image) : image)
                .ToArray();
            // The leading inset preserves the frame's printed padding. A box
            // from the preceding source window may intersect that padding.
            double boxTopLimit = sourceWindow is { } sourceFrame ? cursorY - sourceFrame.LeadingInset : double.PositiveInfinity;
            int leadingBoxIndex = sourceWindow?.LeadingBoxIndex ?? -1;
            int trailingBoxIndex = sourceWindow?.TrailingBoxIndex ?? -1;
            var inlineTextBoxes = new List<DocxInlineTextBoxLayout>(cellPlacedBoxes.Count);
            for (int boxIndex = 0; boxIndex < cellPlacedBoxes.Count; boxIndex++)
            {
                var box = cellPlacedBoxes[boxIndex];
                if (boxIndex == leadingBoxIndex || boxIndex == trailingBoxIndex)
                {
                    double sliceTop = boxIndex == leadingBoxIndex ? boxTopLimit : box.BoxTop;
                    double sliceBottom = boxIndex == trailingBoxIndex ? fragmentContentY : box.BoxTop - box.BoxHeight;
                    inlineTextBoxes.Add(SliceInlineTextBox(box, sliceTop, sliceBottom, tableContext.CancellationToken));
                }
                else if (box.BoxTop <= boxTopLimit + .001d &&
                    VerticalOverlap(box.BoxTop - box.BoxHeight, box.BoxHeight, fragmentContentY, fragmentContentHeight) > .001d)
                    inlineTextBoxes.Add(box);
            }
            var nestedTableRows = sourceWindow is { UsesNestedTextLines: true } childWindow
                ? SliceNestedTextRow(cellNestedRows, childWindow, fragmentContentY, fragmentContentHeight, FragmentIndex, FragmentCount)
                : cellNestedRows.Where(nestedRow => sourceWindow is null
                    ? VerticalOverlap(nestedRow.Y, nestedRow.Height, visualY, visualHeight) > 0.001d
                    : nestedRow.Y >= fragmentContentY - .001d &&
                        nestedRow.Y + nestedRow.Height <= fragmentContentY + fragmentContentHeight + .001d).ToArray();
            if (sourceWindow is not null)
                ProjectNestedMergeFragments(nestedTableRows, fragmentContentY, tableContext.CancellationToken);
            // The restart's first placed row or fragment can consume the complete
            // top-aligned text source. Empty continuation cells still own decoration.
            // A whole-row fallback box may omit unmeasured math. Its inline frame
            // still owns math admission through the existing span path.
            double firstContentBottom = FragmentCount == 1 ? Math.Max(0d, cursorY - rowHeight) : fragmentContentY;
            if (consumedMergeSources is not null && !row.IsHeader && cell.IsVerticalMergeRestart &&
                FragmentIndex == 0 && sourceWindow is null && cell.HasHorizontalTextDirection &&
                cellTextLines.Count > 0 && textLines.Count == cellTextLines.Count &&
                cellPlacedImages.Count == 0 && cellPlacedBoxes.Count == 0 && cellNestedRows.Count == 0 &&
                !hasDrawingAnchors && hiddenMarkBookmarks is null && IsStaticTopAlignedMergeSource(cell) &&
                cell.Paragraphs.All(paragraph => paragraph.InlineReferences.Count == 0) &&
                cellTextLines.All(line => DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out double top) &&
                    bottom >= firstContentBottom - .000001d && top <= fragmentContentY + fragmentContentHeight + .000001d) &&
                (FragmentCount > 1 || cell.Paragraphs.All(paragraph => paragraph.Equations.Count == 0) &&
                    HasOnlyEmptyMergeContinuations(table, rowIndex, gridColumnIndex, tableContext.CancellationToken)))
                consumedMergeSources.Add(cell);
            // Complete measured source content already admitted by its restart
            // row is consumed once. Continuations retain the visual cell for
            // shading/borders, without resetting that source at another origin.
            bool ownsMergeSource = cell.IsVerticalMergeRestart && FragmentCount == 1;
            bool usesCenteredSpan = FragmentCount == 1 && contentCell.VerticalAlignment == DocxTableCellVerticalAlignment.Center &&
                tableContext.AdmittedMergeSpanHeights.ContainsKey(contentCell) &&
                (ownsMergeSource || verticalMergeOwner is { CoveredBottom: not null });
            bool admittedMergeSource = (verticalMergeOwner is not null || ownsMergeSource) &&
                (cellTextLines.Count != 0 || cellPlacedImages.Count != 0) &&
                (usesCenteredSpan || IsStaticTopAlignedMergeSource(contentCell)) &&
                cellPlacedBoxes.Count == 0 &&
                HasAdmittedMergeSourceFrame(table, tableContext, contentCell, verticalMergeOwner?.RowIndex ?? rowIndex,
                    rowHeights, cellTextLines, cellPlacedImages, contentY + contentHeight);
            if (isVerticalMergeContinuation && admittedMergeSource)
            {
                textLines = [];
                inlineImages = [];
                inlineTextBoxes.Clear();
                nestedTableRows = [];
            }
            if (hiddenMarkBookmarks is { } bookmarks)
            {
                double bookmarkY = contentY + contentHeight - bookmarks.TopInset;
                // A line-free cell owns its entry on the first fragment.
                // A terminal point follows the window that finishes its own
                // cell, which may finish before a taller neighbor.
                bool ownsBookmark = sourceWindow is not { } bookmarkWindow || (bookmarks.AfterContent
                    ? bookmarkWindow.CompletesContent && bookmarkY >= fragmentContentY - .000001d &&
                        bookmarkY <= fragmentContentY + fragmentContentHeight + .000001d
                    : FragmentIndex == 0);
                hiddenMarkBookmarks = ownsBookmark
                    ? bookmarks with { TopInset = visualY + visualHeight - bookmarkY }
                    : null;
            }
            cells.Add(new DocxTableCellLayout(
                cell,
                cellX,
                visualY,
                cellWidth,
                visualHeight,
                contentPaddingLeft,
                contentPaddingTop,
                contentPaddingRight,
                contentPaddingBottom,
                textLines,
                inlineImages,
                isVerticalMergeContinuation,
                verticalMergeOwner,
                visualOwnership,
                nestedTableRows)
            {
                InlineTextBoxes = inlineTextBoxes,
                DrawingAnchors = drawingAnchors,
                HiddenMarkBookmarks = hiddenMarkBookmarks,
                OwnsAdmittedMergeSource = ownsMergeSource && admittedMergeSource,
                OwnsCompleteNestedRows = sourceWindow is { UsesNestedTextLines: false } && nestedTableRows.Length != 0,
                WrapClearance = appliedWrap,
                WrapSourceTopOffset = appliedWrap?.FromFragmentedRow == true
                    ? contentY + contentHeight - cursorY + fragmentBaselineCorrection : 0d
            });
            if (!placeFromRight) cellX += cellWidth + cellSpacing;
            gridColumnIndex += Math.Max(1, cell.GridSpan);
        }

        return new DocxTableRowLayout(
            tableContext,
            rowIndex,
            FragmentIndex,
            FragmentCount,
            FragmentReason,
            fullRowHeight,
            fragmentOffsetFromRowTop,
            cells.ToArray(),
            cellY,
            rowHeight,
            row.HeightPoints,
            row.HeightValue,
            row.HeightRuleValue,
            row.IsHeader,
            row.HeaderValue,
            row.TablePropertyExceptionCellMargins is not null,
            row.CantSplit,
            row.CantSplitValue,
            RevisionCount: CountTableRowSourceRevisions(row),
            Revisions: CollectTableRowSourceRevisions(row),
            Story: Story) { BookmarkAnchors = row.BookmarkAnchors };
    }

    private static DocxTableRowLayout[] SliceNestedTextRow(IReadOnlyList<DocxTableRowLayout> rows, DocxCellSourceWindow window,
        double fragmentBottom, double fragmentHeight, int fragmentIndex, int fragmentCount)
    {
        if (window.LineCount == 0) return [];
        if (rows is not [var row] || row.Cells is not [var cell] || window.FirstLine > cell.TextLines.Count - window.LineCount)
            throw new InvalidOperationException("DOCX nested cell source lines changed during fragment placement.");
        double top = Math.Min(row.Y + row.Height, fragmentBottom + fragmentHeight);
        double bottom = Math.Max(row.Y, fragmentBottom);
        return [row with
        {
            Y = bottom,
            Height = top - bottom,
            FragmentIndex = fragmentIndex,
            FragmentCount = fragmentCount,
            FragmentReason = "PageBoundary",
            FragmentOffsetFromRowTop = row.Y + row.Height - top,
            Cells = [cell with { Y = bottom, Height = top - bottom,
                TextLines = cell.TextLines.Skip(window.FirstLine).Take(window.LineCount).ToArray() }]
        }];
    }

    private static DocxInlineTextBoxLayout SliceInlineTextBox(DocxInlineTextBoxLayout box, double top, double bottom, CancellationToken token)
    {
        var lines = new List<DocxTextLineLayout>();
        foreach (var line in box.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lower, out double upper) && Contains(lower, upper))
                lines.Add(line);
        }
        var images = new List<DocxInlineImageLayout>();
        foreach (var image in box.InlineImages)
        {
            token.ThrowIfCancellationRequested();
            if (Contains(image.Y, image.Y + image.Height))
                images.Add(image);
        }
        var rows = new List<DocxTableRowLayout>();
        foreach (var row in box.TableRows)
        {
            token.ThrowIfCancellationRequested();
            if (Contains(row.Y, row.Y + row.Height)) rows.Add(row);
        }
        ProjectNestedMergeFragments(rows, bottom, token);
        return box with { TextLines = lines, InlineImages = images, TableRows = rows, FragmentSlice = (box.BoxTop - top, box.BoxTop - bottom) };

        bool Contains(double lower, double upper) => upper <= top + .001d && lower >= bottom - .001d;
    }
}
