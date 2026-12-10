using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed record DocxLayout(
    IReadOnlyList<DocxLayoutPage> Pages,
    IReadOnlyList<DocxFloatingDrawingLayout> FloatingDrawings,
    IReadOnlyList<DocxFloatingDrawingLayout> StaticFloatingDrawings,
    IReadOnlyList<DocxRelatedStoryLayout> RelatedStories,
    IReadOnlyDictionary<int, double> HeaderContentBottomByPage,
    IReadOnlyDictionary<int, double> FooterContentTopByPage)
{
    internal bool UsesSourceOwnedFootnoteReserve { get; init; }
    internal int AdmittedContinuousSectionBreaks { get; init; }
    internal bool UsesFloatingTableFlowFallback { get; init; }
    internal bool AdmittedLegacyParagraphFrames { get; init; }
    internal bool HasUnverifiedParagraphWraps { get; init; }

    internal (double Header, double Footer) GetBodyStaticClearances(int pageIndex)
    {
        DocxLayoutPage page = Pages[pageIndex];
        return (page.BodyHeaderDisplacement(HeaderContentBottomByPage.GetValueOrDefault(pageIndex, double.PositiveInfinity)),
            page.BodyFooterDisplacement(FooterContentTopByPage.GetValueOrDefault(pageIndex, double.NegativeInfinity)));
    }
}

internal sealed record DocxRelatedStoryLayout(
    DocxRelatedStory Story,
    int StoryIndex,
    IReadOnlyList<DocxTextLineLayout> TextLines,
    IReadOnlyList<DocxInlineImageLayout> InlineImages,
    IReadOnlyList<DocxFloatingDrawingLayout> FloatingDrawings,
    IReadOnlyList<DocxTableRowLayout> TableRows,
    double ContentHeight)
{
    // Emission can resolve a counter later; that does not authorize placement
    // based on a paragraph measured with an unresolved placeholder.
    public bool HasResolvedCounterInputs { get; init; } = true;
}

internal sealed record DocxPlacedRelatedStoryLayout(
    DocxRelatedStoryLayout StoryLayout,
    int StoryIndex,
    int SourceBlockIndex,
    double X,
    double TopY,
    double Width,
    double Height,
    double ContentTopOffset,
    double ContentHeight,
    double? SeparatorY,
    double SeparatorWidth,
    double SeparatorThickness,
    IReadOnlyList<DocxTextLineLayout> TextLines,
    IReadOnlyList<DocxInlineImageLayout> InlineImages,
    IReadOnlyList<DocxFloatingDrawingLayout> FloatingDrawings,
    IReadOnlyList<DocxTableRowLayout> TableRows)
{
    // A collapsed boundary belongs to both paragraphs' flow, but the note's
    // navigation target starts below the shared overlap. Layout owns admission.
    internal double NoteDestinationTopOffset { get; init; }
    internal bool UsesCompleteDocumentEndnoteFlow { get; init; }
    // Layout admits source-owned content typography separately from placement.
    internal bool UsesPlainDocumentEndnoteTypography { get; init; }
    // Layout owns admission; typography reuses that purpose instead of rebuilding
    // static-frame eligibility or coupling it to numbering mode.
    internal bool UsesPlainFootnoteFrame { get; init; }
}

internal sealed record DocxFloatingDrawingLayout(
    DocxFloatingDrawing Drawing,
    int? PageStartIndex,
    int? PageEndIndex,
    int? AnchorPageIndex,
    int? AnchorColumnIndex,
    double? AnchorBlockVerticalTop,
    double? AnchorBlockVerticalBottom,
    double? ExtentWidthPoints,
    double? ExtentHeightPoints,
    double? HorizontalOffsetPoints,
    double? VerticalOffsetPoints,
    double? DistanceTopPoints,
    double? DistanceBottomPoints,
    double? DistanceLeftPoints,
    double? DistanceRightPoints,
    double? HorizontalReferenceX,
    double? HorizontalReferenceWidth,
    double? VerticalReferenceTop,
    double? VerticalReferenceBottom,
    double? PlacedX,
    double? PlacedTop,
    DocxAnchorPlacementSource? HorizontalPlacementSource,
    DocxAnchorPlacementSource? VerticalPlacementSource,
    double? WrapExclusionX,
    double? WrapExclusionTop,
    double? WrapExclusionWidth,
    double? WrapExclusionHeight,
    DocxStoryId? Story,
    DocxRelatedStoryLayout? TextBoxLayout)
{
    // The measured body line owning a paragraph-top reference, when resolved.
    public DocxTextLineLayout? AnchorTextLine { get; init; }
    public bool AdmittedBodyRectangle { get; init; }
    public bool AdmittedCellSquareWrapRectangle { get; init; }
    public DocxTextLineLayout? SourcePositionLine { get; init; }
    public bool ApproximatesCellWrap { get; init; }
    public DocxCellWrapClearance? CellWrapClearance { get; init; }
    // Paragraph-relative static drawings can come from either static text path.
    public DocxStaticAnchorY? StaticAnchorY { get; init; }
    public PdfRectangle? CellClip { get; init; }
}

internal enum DocxStaticAnchorY { Design, Text, Physical }

internal sealed record DocxWrapExclusionFrame(
    double X,
    double Top,
    double Width,
    double Height);

internal sealed record DocxPageWrapBands(
    IReadOnlyList<DocxLayoutColumnFrame> Columns,
    DocxColumnWrapBands?[] ColumnBands,
    (double? BaselineY, double SourceBaselineOffset)? BodyPrintOrigin,
    (double X, double Y, double StaticY)? PrintOffsets)
{
    internal int? PageBreakBeforeBlock { get; init; }
}

internal sealed class DocxColumnWrapBands
{
    public List<DocxVerticalWrapBand>? Vertical { get; set; }
    public HashSet<int>? FixedBodyDrawingOwners { get; set; }
    public DocxFloatingDrawingLayout? OpeningHangingTextBox { get; set; }
    public List<DocxSideWrapBand>? Side { get; set; }
    public Dictionary<int, double>? ParagraphClearanceTops { get; set; }

    public static DocxBodySideFrame ResolveSideFrame(IReadOnlyList<DocxSideWrapBand> bands,
        IReadOnlyList<DocxVerticalWrapBand>? vertical, double x, double width, double top, double height,
        double minimumWidth, int sourceBlockIndex, CancellationToken token, double? continuationMinimumWidth = null)
    {
        while (true)
        {
            double left = x, right = x + width;
            bool hasGaps = false, softBreaksUseFollowingInterval = false;
            int activeBands = 0;
            double? clear = null;
            foreach (var band in bands)
            {
                token.ThrowIfCancellationRequested();
                if (!band.AppliesToLine(top, height, sourceBlockIndex)) continue;
                activeBands++;
                softBreaksUseFollowingInterval |= band.OwnerSoftBreaksUseFollowingInterval && sourceBlockIndex == band.FirstSourceBlockIndex;
                if (band.Side == DocxSideWrapSide.Right) left = Math.Max(left, band.Right);
                else if (band.Side == DocxSideWrapSide.Left) right = Math.Min(right, band.Left);
                else hasGaps = true;
                clear = clear is double earlier ? Math.Max(earlier, band.Bottom) : band.Bottom;
            }
            if (!hasGaps)
            {
                if (right - left >= minimumWidth || clear is null)
                    return new(left, right - left, top, clear);
            }
            else
            {
                (double X, double Width)? first = null;
                (double X, double Width) widest = (left, 0d);
                List<(double X, double Width)>? following = null;
                // The bands are already sorted by left edge. Subtract the
                // union of active gaps while retaining every clear interval.
                double start = left;
                foreach (var band in bands)
                {
                    token.ThrowIfCancellationRequested();
                    if (band.Side != DocxSideWrapSide.Both || band.Right <= start ||
                        !band.AppliesToLine(top, height, sourceBlockIndex)) continue;
                    if (band.Left >= right) break;
                    RetainInterval(start, band.Left - start);
                    start = Math.Max(start, band.Right);
                    if (start >= right) break;
                }
                RetainInterval(start, right - start);
                if (first is { } interval)
                    return following is null ? new(widest.X, widest.Width, top, clear) :
                        new(interval.X, interval.Width, top, clear, following, activeBands == 1 && softBreaksUseFollowingInterval);

                void RetainInterval(double origin, double available)
                {
                    if (available > widest.Width) widest = (origin, available);
                    if (first is null)
                    {
                        if (available >= minimumWidth) first = (origin, available);
                    }
                    else if (continuationMinimumWidth is double minimum && available >= minimum)
                        (following ??= []).Add((origin, available));
                }
            }
            top = vertical is null ? clear!.Value : DocxVerticalWrapBand.ResolveCursor(vertical, clear!.Value, height, token);
        }
    }

    public double ResolveTableCursor(double top, double height, double left, double width, int sourceBlockIndex,
        CancellationToken token)
    {
        double right = left + width;
        // A table keeps its authored grid. Clear a band when that grid
        // cannot occupy one continuous interval at its current position.
        while (true)
        {
            if (Vertical is { } vertical) top = DocxVerticalWrapBand.ResolveCursor(vertical, top, height, token);
            if (Side is not { } sides) return top;
            double next = top;
            foreach (var band in sides)
            {
                token.ThrowIfCancellationRequested();
                if (band.Intersects(top, height, sourceBlockIndex) && band.BlocksRange(left, right))
                    next = Math.Min(next, band.Bottom);
            }
            if (next == top) return top;
            top = next;
        }
    }
}

internal readonly record struct DocxSideWrapBand(double Top, double Bottom, double Left, double Right,
    DocxSideWrapSide Side, int FirstSourceBlockIndex = 0, bool OwnerSoftBreaksUseFollowingInterval = false,
    bool WrapsTopTouchingLines = false)
{
    public bool AppliesToLine(double top, double height, int sourceBlockIndex) =>
        Intersects(top, height, sourceBlockIndex, WrapsTopTouchingLines ? .000001d : 0d);

    public bool Intersects(double top, double height, int sourceBlockIndex, double topTolerance = 0d) =>
        sourceBlockIndex >= FirstSourceBlockIndex && top > Bottom && top - height < Top + topTolerance;

    public bool BlocksRange(double left, double right) => Side switch
    {
        DocxSideWrapSide.Left => right > Left,
        DocxSideWrapSide.Right => left < Right,
        _ => left < Right && right > Left
    };
}
internal enum DocxSideWrapSide { Left, Right, Both }
internal readonly record struct DocxBodySideFrame(double X, double Width, double Top, double? ClearTop,
    IReadOnlyList<(double X, double Width)>? FollowingIntervals = null, bool SoftBreaksUseFollowingInterval = false)
{
    public int IntervalCount => 1 + (FollowingIntervals?.Count ?? 0);

    public (double X, double Width) GetInterval(int index) =>
        index == 0 ? (X, Width) : FollowingIntervals![index - 1];

    public bool HasSameIntervals(DocxBodySideFrame other, bool matchOrigins)
    {
        if (IntervalCount != other.IntervalCount || SoftBreaksUseFollowingInterval != other.SoftBreaksUseFollowingInterval) return false;
        for (int index = 0; index < IntervalCount; index++)
        {
            var candidate = GetInterval(index);
            var previous = other.GetInterval(index);
            if (candidate.Width != previous.Width || matchOrigins && candidate.X != previous.X) return false;
        }
        return true;
    }

    public double[] MeasureGapOffsets(double origin)
    {
        if (FollowingIntervals is null) return [];
        var offsets = new double[FollowingIntervals.Count];
        for (int index = 0; index < offsets.Length; index++)
        {
            var before = GetInterval(index);
            var after = GetInterval(index + 1);
            offsets[index] = (before.X + before.Width + after.X) / 2d - origin;
        }
        return offsets;
    }
}

internal readonly record struct DocxVerticalWrapBand(double Top, double Bottom)
{
    public static void SortAndMerge(List<DocxVerticalWrapBand> bands, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        bands.Sort(static (left, right) => right.Top.CompareTo(left.Top));
        int kept = 0;
        for (int i = 1; i < bands.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var next = bands[i];
            if (bands[kept].Bottom <= next.Top)
                bands[kept] = bands[kept] with { Bottom = Math.Min(next.Bottom, bands[kept].Bottom) };
            else bands[++kept] = next;
        }
        if (bands.Count != 0) bands.RemoveRange(kept + 1, bands.Count - kept - 1);
    }

    public static double ResolveCursor(IReadOnlyList<DocxVerticalWrapBand> bands, double top, double height,
        CancellationToken cancellationToken, double carriedBefore = 0d)
    {
        // Merged, descending bands let admission start at the first lower
        // obstruction, even on a page with many independent drawings.
        int low = 0, high = bands.Count;
        while (low < high)
        {
            int middle = low + (high - low) / 2;
            if (top > bands[middle].Bottom) high = middle;
            else low = middle + 1;
        }
        double before = 0d;
        for (int i = low; i < bands.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var band = bands[i];
            if (height == 0d ? top > band.Top : top - height - before >= band.Top) break;
            top = band.Bottom;
            // Restart the paragraph's own before-space in the next clear interval.
            before = carriedBefore;
        }
        return top - before;
    }
}

internal enum DocxAnchorPlacementSource
{
    Align,
    Offset,
    Unsupported,
    MissingReferenceOrExtent
}

internal sealed record DocxAnchorPlacement(double? Position, DocxAnchorPlacementSource Source);

internal sealed record DocxLineHeightProfile(
    double LineHeight,
    double? SingleLineHeight,
    double? ListLabelSingleLineHeight,
    double? BodyWindowsLineHeight,
    double? ListLabelWindowsLineHeight,
    double? EffectiveLineSpacingFactor,
    DocxLineHeightSource Source);

internal enum DocxLineHeightSource
{
    ExactLineSpacing,
    AtLeastLineSpacing,
    BodySingleLineAuto,
    StaticWindowsExtents,
    TerminalParagraphMark
}

internal sealed record DocxParagraphLineShape(
    string Text,
    double X,
    double Width,
    IReadOnlyList<DocxTextSegmentLayout> Segments);

internal sealed record DocxParagraphSpacingProfile(
    double PendingAfterSpacing,
    double ParagraphBeforeSpacing,
    double ParagraphAfterSpacing,
    double AppliedBeforeSpacing,
    bool ContextualSpacingSuppressed);

internal sealed record DocxSectionLayoutProperties(
    string? BreakTypeValue,
    string? ColumnCountValue,
    string? ColumnEqualWidthValue,
    string? ColumnSpaceValue,
    int? ColumnCount,
    double? ColumnSpacePoints,
    IReadOnlyList<DocxSectionColumnLayoutProperties> ColumnDefinitions)
{
    public int? EffectiveColumnCount => DocxSectionBreakElement.ResolveColumnCount(
        ColumnCount, ColumnEqualWidthValue, ColumnDefinitions.Count);
}

internal sealed record DocxSectionColumnLayoutProperties(
    string? WidthValue,
    string? SpaceValue,
    double? WidthPoints,
    double? SpacePoints);

internal sealed record DocxLayoutColumnFrame(
    int Index,
    double X,
    double Width,
    double? GutterAfterPoints);

internal static class DocxLayoutColumnOwnership
{
    public static int? ResolveColumnIndex(IReadOnlyList<DocxLayoutColumnFrame> frames, double x, double width)
    {
        if (frames.Count == 0)
        {
            return null;
        }

        double center = x + Math.Max(0d, width) / 2d;
        DocxLayoutColumnFrame? containingFrame = frames.FirstOrDefault(frame => center >= frame.X && center <= frame.X + frame.Width);
        if (containingFrame is not null)
        {
            return containingFrame.Index;
        }

        return frames
            .OrderBy(frame => Math.Abs(center - (frame.X + frame.Width / 2d)))
            .First()
            .Index;
    }
}

internal sealed partial class DocxLayoutEngine
{
    private const double WordDefaultTabStopPoints = 36d;
    private const double InlineImageParagraphGapPoints = 6d;
    private const double FootnoteSeparatorGapPoints = 3d;
    // Word draws the footnote separator rule 144 points wide regardless of page width or separator story content
    // (footnote Office probes 2026-09-07: identical rects with pBdr, borderless, thick-pBdr, absent-story, and narrow-page variants).
    private const double FootnoteSeparatorWidthPoints = 144d;
    // Word rule thickness measures 0.72 to 0.84 across probes (likely export-grid snapping around 0.75); midpoint taken.
    private const double FootnoteSeparatorThicknessPoints = 0.75d;
    // Word rule bottom sits this far above the separator space baseline (2.04 and 2.16 across probes).
    private const double FootnoteSeparatorRuleBottomOffsetPoints = 2.1d;
    // RV06 endnote probes (3.76 and 3.72 across two probes): the endnote separator
    // rule sits ~3.74 above the mark baseline versus 2.1 for footnotes.
    private const double EndnoteSeparatorRuleBottomOffsetPoints = 3.74d;
    private const double UnpagedRelatedStoryCanvasHeightPoints = 100000d;
    private const double PreferredMarkupMarginPoints = 207d;
    private const double MinimumMarkupBodyWidthPoints = 216d;
    private const double WordCompatibleAllMarkupParagraphSpacingScale = 0.842391d;
    private const double TableCellNoWrapLineWidthPoints = 1_000_000d;
    private const double UntokenedParagraphBaselineExtraPoints = 0.12d;

    // RV06: break-adjacent spacing rows spill from the paragraph's last non-empty
    // body line. Comment-range paragraphs may carry trailing marker lines, so scan
    // back for the last non-empty line owned by the paragraph itself.
    private static int FindBreakSpillLineIndex(IReadOnlyList<DocxLayoutItem> currentItems, DocxParagraph paragraph)
    {
        for (int itemIndex = currentItems.Count - 1; itemIndex >= 0; itemIndex--)
        {
            if (currentItems[itemIndex] is DocxTextLineLayout candidate &&
                ReferenceEquals(candidate.SourceParagraph, paragraph) &&
                candidate.Text.Length > 0)
            {
                return itemIndex;
            }
        }

        return -1;
    }

    private static bool HasNoSpacingElement(DocxEffectiveParagraphProperties effective)
    {
        return !DocxParagraphSpacing.HasBeforeSpacingSide(effective.Spacing) &&
            !DocxParagraphSpacing.HasAfterSpacingSide(effective.Spacing) &&
            effective.Spacing.LineValue is null &&
            effective.Spacing.LineRuleValue is null &&
            effective.LineSpacingPoints is null;
    }
    private readonly OoxPdfDocxMarkupGeometryMode requestedGeometryMode;
    private readonly bool reserveMarkupMargin;
    private readonly double paragraphSpacingScale;
    private readonly bool scaleBaselineOffsetTransitions;
    private readonly bool retuneReserveToPrintScale;
    private readonly double reservePrintScale;
    private readonly IReadOnlyDictionary<string, string>? commentMarkerLabels;
    private readonly bool useCompleteFootnoteReserve;
    private readonly int? knownPageCount;

    // Owned by one placement-only retry scope with the same document, measurers,
    // math plan and geometry. Never shared with another conversion/font retry.
    internal Dictionary<double, IReadOnlyList<DocxRelatedStoryLayout>>? PlacementRelatedStoryMeasurements { private get; init; }

    private sealed record DocxPageGeometry(
        double Width,
        double Height,
        double MarginLeft,
        double MarginRight,
        double MarkupMarginReservePoints,
        double MarginTop,
        double MarginBottom,
        DocxPageSettings PageSettings,
        DocxSectionLayoutProperties SectionProperties,
        IReadOnlyList<DocxLayoutColumnFrame> ColumnFrames)
    {
        public double BodyWidth => Math.Max(1d, Width - MarginLeft - MarginRight);
        public bool HasFixedTopMargin { get; init; }
        public bool HasFixedBottomMargin { get; init; }
        public double? MarkupLaneDesignBodyEnd { get; init; }
    }

    internal sealed record DocxEffectiveSectionSettings(
        DocxPageSettings PageSettings,
        DocxSectionLayoutProperties SectionProperties);

    private sealed record DocxTableLayoutFrame(
        DocxTableLayoutContext Context,
        IReadOnlyList<double> EffectiveColumns,
        double Scale,
        IReadOnlyList<double> RowHeights,
        double TableX)
    {
        public double PageContentHeight => Context.PageContentHeight;
        public IReadOnlyList<double> BoundaryMinimumRowHeights { get; init; } = [];
        public IReadOnlySet<int>? OversizedKeptRows { get; init; }
    }

    private sealed record DocxResolvedTableGrid(
        double TableX,
        double TargetTableWidth,
        IReadOnlyList<double> EffectiveColumns,
        double Scale,
        IReadOnlyList<double> ResolvedColumnWidths)
    {
        public bool FitsNestedPictures { get; init; }
        public bool PlacesCellsRightToLeft { get; init; }
    }

    public DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode markupGeometryMode, double wordCompatiblePrintScale = WordCompatibleAllMarkupParagraphSpacingScale, IReadOnlyDictionary<string, string>? commentMarkerLabels = null, bool useCompleteFootnoteReserve = false, OoxPdfDocxMarkupGeometryMode? requestedGeometryMode = null, int? knownPageCount = null)
    {
        this.requestedGeometryMode = requestedGeometryMode ?? markupGeometryMode;
        reserveMarkupMargin = markupGeometryMode is OoxPdfDocxMarkupGeometryMode.ReserveMarkupMargin or OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
        paragraphSpacingScale = markupGeometryMode == OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
            ? wordCompatiblePrintScale
            : 1d;
        retuneReserveToPrintScale = markupGeometryMode == OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
        scaleBaselineOffsetTransitions = markupGeometryMode == OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
        reservePrintScale = wordCompatiblePrintScale;
        this.commentMarkerLabels = commentMarkerLabels;
        this.useCompleteFootnoteReserve = useCompleteFootnoteReserve;
        this.knownPageCount = knownPageCount;
    }

    public DocxLayout Create(DocxDocument document, PdfEmbeddedFont? embedded, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        IDocxTextMeasurer? textMeasurer = embedded is null ? null : new DocxEmbeddedTextMeasurer(embedded);
        return Create(document, textMeasurer, cancellationToken);
    }

    internal DocxLayout Create(DocxDocument document, IDocxTextMeasurer? textMeasurer, CancellationToken cancellationToken,
        IDocxTextMeasurer? unscaledTextMeasurer = null, DocxLayout? previousStaticLayout = null,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null,
        IReadOnlyDictionary<int, DocxPageWrapBands>? floatingWrapBandsByPage = null,
        IReadOnlyDictionary<DocxTableCell, DocxCellWrapClearance>? cellWrapClearances = null) =>
        CreateWithParagraphWraps(document, textMeasurer, cancellationToken, unscaledTextMeasurer,
            previousStaticLayout, mathEquations, floatingWrapBandsByPage, cellWrapClearances, null);

    internal DocxLayout CreateWithParagraphWraps(DocxDocument document, IDocxTextMeasurer? textMeasurer,
        CancellationToken cancellationToken, IDocxTextMeasurer? unscaledTextMeasurer, DocxLayout? previousStaticLayout,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        IReadOnlyDictionary<int, DocxPageWrapBands>? floatingWrapBandsByPage,
        IReadOnlyDictionary<DocxTableCell, DocxCellWrapClearance>? cellWrapClearances,
        IReadOnlyDictionary<int, List<DocxFloatingDrawingLayout>>? paragraphWraps)
    {
        cancellationToken.ThrowIfCancellationRequested();
        document = DocxFinalSectionParagraph.Materialize(document, cancellationToken, paragraphSpacingScale);
        DocxLayout first = CreateLayout(document, textMeasurer, cancellationToken, unscaledTextMeasurer,
            previousStaticLayout, mathEquations,
            floatingWrapBandsByPage, cellWrapClearances, paragraphWraps, null, allowKeptFollowingWrap: true,
            out var notePageShifts, out bool usedKeptFollowingWrap);
        if (usedKeptFollowingWrap && first.HasUnverifiedParagraphWraps)
        {
            // A failed kept chain must not revoke independently admitted
            // paragraph bands. Retry the existing wrap path once.
            first = CreateLayout(document, textMeasurer, cancellationToken, unscaledTextMeasurer,
                previousStaticLayout, mathEquations, floatingWrapBandsByPage, cellWrapClearances, paragraphWraps, null,
                allowKeptFollowingWrap: false, out notePageShifts, out _);
        }
        if (notePageShifts is null ||
            (!first.Pages.Any(page => page.PageSettings.PageNumberStart is not null ||
                page.SectionProperties.BreakTypeValue is "oddPage" or "evenPage") &&
                !HasPageField(document.BodyElements) &&
                !document.RelatedStories.Any(story => story.IsNormalStoryType && HasPageField(story.BodyElements))))
            return first;

        // Late note pages can change PAGE, a section's origin or its starting
        // parity. Confirm the note shifts after remeasuring, since counter
        // widths or the added space can change how many pages fit.
        DocxLayout adjusted = CreateLayout(document, textMeasurer, cancellationToken, unscaledTextMeasurer,
            previousStaticLayout, mathEquations,
            floatingWrapBandsByPage, cellWrapClearances, paragraphWraps, notePageShifts,
            allowKeptFollowingWrap: false, out var confirmedShifts, out _);
        return confirmedShifts is not null && notePageShifts.AsSpan().SequenceEqual(confirmedShifts) ? adjusted : first;

        bool HasPageField(IReadOnlyList<DocxBodyElement> elements) =>
            (DocxFieldText.GetDependencies(elements, cancellationToken) & DocxCounterDependencies.PageNumber) != 0;
    }

    private DocxLayout CreateLayout(DocxDocument document, IDocxTextMeasurer? textMeasurer, CancellationToken cancellationToken,
        IDocxTextMeasurer? unscaledTextMeasurer, DocxLayout? previousStaticLayout,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        IReadOnlyDictionary<int, DocxPageWrapBands>? floatingWrapBandsByPage,
        IReadOnlyDictionary<DocxTableCell, DocxCellWrapClearance>? cellWrapClearances,
        IReadOnlyDictionary<int, List<DocxFloatingDrawingLayout>>? paragraphWraps, int[]? projectedNotePageShifts,
        bool allowKeptFollowingWrap, out int[]? actualNotePageShifts, out bool usedKeptFollowingWrap)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var pages = new List<DocxLayoutPage>();
        var currentItems = new List<DocxLayoutItem>();
        (int Page, int SectionStart, DocxPageGeometry Geometry, DocxColumnWrapBands Bands)? paragraphWrapFrame = null;
        Dictionary<DocxFloatingDrawing, DocxParagraphWrapPlacement>? appliedParagraphBands = null;
        bool failedOwnerWrapAdmission = false;
        usedKeptFollowingWrap = false;
        var inFlightNotes = new Dictionary<(DocxRelatedStoryKind Kind, string Id), InFlightRelatedStory>();
        var placedStoryKeys = new HashSet<(DocxRelatedStoryKind Kind, string Id)>();
        Dictionary<int, List<DocxInlineReferenceLocation>> locationsByBlock = BuildInlineReferenceLocationsByBlock(document, cancellationToken);
        var footnoteLookupByWidth = new Dictionary<double, (
            Dictionary<(DocxRelatedStoryKind Kind, string Id), DocxRelatedStoryLayout> Stories,
            DocxRelatedStoryLayout? Separator, DocxRelatedStoryLayout? Continuation, DocxRelatedStoryLayout? Notice)>();
        var keepLookaheadYielded = new HashSet<(DocxRelatedStoryKind Kind, string Id)>();
        var footnotePlacedLinesAtLastYield = new Dictionary<(DocxRelatedStoryKind Kind, string Id), int>();
        var continuationHeaderByPage = new Dictionary<(DocxPageSettings, double, DocxPageNumber, int, int), DocxStaticStoryLayoutResult?>();
        var continuationFooterTopByPage = new Dictionary<(DocxPageSettings, double, DocxPageNumber, int, int), (double Body, double Note, double? Physical, bool CompleteContent)>();
        var plainFootnoteFooterFrames = new Dictionary<(DocxPageSettings, double, double, double, double, double, double, int, int), DocxLayoutPage?>();
        bool hasFloatingDrawings = document.FloatingDrawings.Count != 0;
        var hiddenBodyAnchorRectangles = IndexHiddenBodyAnchorRectangles(document, cancellationToken);
        Dictionary<DocxDrawingTextSource, DocxFloatingDrawing?>? paragraphRectangularPictures = null;
        Dictionary<int, DocxFloatingDrawing>? columnLegacyFrames = null;
        Dictionary<int, DocxFloatingDrawing>? legacyPictureCaptionFrames = null;
        Dictionary<DocxFloatingDrawing, (int Page, DocxRelatedStoryLayout Story)>? measuredLegacyPictureFrames = null;
        foreach (var drawing in document.FloatingDrawings)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (drawing is { IsColumnRelativeLegacyFrame: true, WrapKind: DocxFloatingWrapKind.Square, LayoutBlockIndex: int owner })
                (columnLegacyFrames ??= []).TryAdd(owner, drawing);
            if (drawing is { KeepsLegacyPictureWithCaption: true, LayoutBlockIndex: int follower })
                (legacyPictureCaptionFrames ??= []).TryAdd(follower, drawing);
        }
        Dictionary<int, DocxFloatingDrawing>? openingColumnLegacyFrames = null;
        if (columnLegacyFrames is not null)
        {
            foreach (var frame in document.LegacyParagraphFrames)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (frame.Drawing.IsColumnRelativeLegacyFrame &&
                    document.BodyElements[frame.FirstMemberBlock] is DocxFramedParagraphSlot)
                    (openingColumnLegacyFrames ??= []).TryAdd(frame.FirstMemberBlock, frame.Drawing);
            }
        }
        bool hasSourceSectionStarts = document.FinalSectionBreak is not null && document.Settings.MirrorMargins != true;
        bool useSourceSectionStarts = hasSourceSectionStarts && !hasFloatingDrawings;
        bool? hasOnlyUnwrappedPageRelativeBodyDrawings = null;
        int admittedContinuousSectionBreaks = 0;
        bool usesFloatingTableFlowFallback = false;
        bool hasNormalNotes = document.RelatedStories.Any(story =>
            story.IsNormalStoryType && story.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote);
        int separateLaterContentBoundary = hasSourceSectionStarts && hasFloatingDrawings && hasNormalNotes
            ? FindPageBoundaryBeforeContentOwners(document, locationsByBlock, cancellationToken) : -1;
        int nextColumnPictureBoundary = hasSourceSectionStarts && hasFloatingDrawings
            ? FirstSeparatePagePictureBoundary(document, cancellationToken) : -1;
        bool useSimpleSectionFootnoteAdmission = useSourceSectionStarts &&
            UsesSimpleSectionFootnoteAdmission(document, cancellationToken) &&
            (Math.Abs(paragraphSpacingScale - 1d) < 0.000001d ||
             Math.Abs(paragraphSpacingScale - WordCompatibleAllMarkupParagraphSpacingScale) < 0.000001d);
        int currentSectionStartIndex = 0;
        bool pendingContinuousContentStart = false;
        DocxBodyColumnBand? continuousColumnBand = null;
        List<DocxBodyColumnBand>? completedColumnBands = null;
        DocxBalancedColumnPlan? balancedColumnPlan = null;
        (DocxFloatingDrawing Drawing, int Start, int Page, double Top, DocxBalancedColumnPlan Plan)? terminalWrappedBand = null;
        int? streamedColumnEnd = null;
        int lastStreamBalancePage = -1;
        double? firstBalancedColumnBottom = null;
        int sectionFirstPageNumber = 1;
        int pageSectionFirstPageNumber = 1;
        int bodyFlowPageCount = 0;
        Dictionary<int, DocxSectionLayoutProperties>? bodySectionTotalOwners = null;

        IReadOnlyDictionary<int, DocxEffectiveSectionSettings> sectionSettingsByElementIndex = BuildEffectiveSectionSettings(document, out DocxEffectiveSectionSettings finalSectionSettings, cancellationToken);
        if (OoxConversionBudget.Current is { Memory: not null } budget)
        {
            long repeatedHeaders = EstimateRepeatedTableHeaderCapacity(document, cancellationToken);
            long pageCapacity = EstimatePagePlacementCapacity(finalSectionSettings, repeatedHeaders, cancellationToken);
            foreach (var settings in sectionSettingsByElementIndex.Values)
                pageCapacity = Math.Max(pageCapacity, EstimatePagePlacementCapacity(settings, repeatedHeaders, cancellationToken));
            budget.AdmitDocxLayoutPages(1, pageCapacity);
            cancellationToken.ThrowIfCancellationRequested();
        }
        DocxEffectiveSectionSettings activeSectionSettings = FindSectionSettingsAtOrAfter(document.BodyElements, 0, sectionSettingsByElementIndex) ?? finalSectionSettings;
        long pageNumberOffset = (activeSectionSettings.PageSettings.PageNumberStart ?? 1) - 1;
        int CurrentNotePageShift() => projectedNotePageShifts is not null && bodyFlowPageCount < projectedNotePageShifts.Length
            ? projectedNotePageShifts[bodyFlowPageCount] : 0;
        int ProjectCurrentPageNumber() => pages.Count + 1 + CurrentNotePageShift();
        DocxPageGeometry page = ResolveSectionGeometry(document, activeSectionSettings, reserveMarkupMargin, retuneReserveToPrintScale, reservePrintScale, pageNumber: 1);
        DocxPageNumber CurrentPageNumber() => new(pages.Count + 1, (long)CurrentNotePageShift() + pageNumberOffset, page.PageSettings.PageNumberFormat);
        int activeColumnIndex = 0;
        double x = ResolveActiveColumnFrame(page, activeColumnIndex).X;
        double width = ResolveActiveColumnFrame(page, activeColumnIndex).Width;
        double defaultTabStopPoints = document.Settings.DefaultTabStopPoints ?? WordDefaultTabStopPoints;
        (DocxPageGeometry Geometry, int Number, long NumberOffset, int SectionStart)? staticPage = null;
        (double Header, double Footer) staticClearances = default;
        var staticTextMetrics = textMeasurer as IDocxStaticTextMetricsProvider;
        bool usePositionedStaticTables = paragraphSpacingScale == 1d && staticTextMetrics is not null &&
            !hasNormalNotes && !hasFloatingDrawings && floatingWrapBandsByPage is null && paragraphWraps is null &&
            (HasPositionedStaticTableSources(finalSectionSettings) ||
                sectionSettingsByElementIndex.Values.Any(HasPositionedStaticTableSources));
        DocxPositionedStaticStory? positionedHeader = null, positionedFooter = null;
        DocxColumnWrapBands?[]? staticTableBands = null;
        Dictionary<(int Page, bool Header), DocxStaticStoryLayoutResult>? placedPositionedStories = null;
        double cursorY = ResolvePageStartCursor();
        double pendingSpacingAfter = 0d;
        DocxParagraph? previousParagraph = null;
        double? firstBodyLineBaselineOffset = null;
        double? firstDocumentBodyBaselineOffset = null;
        bool activeColumnHasContent = false;
        int tableIndex = 0;
        bool UsesPrintedBodyFrame() => scaleBaselineOffsetTransitions &&
            paragraphSpacingScale < 1d;
        IReadOnlyDictionary<DocxRelatedStory, DocxTextRun>? customNoteTargets = null;
        var relatedStoryLayoutsByBodyWidth = PlacementRelatedStoryMeasurements ??
            new Dictionary<double, IReadOnlyList<DocxRelatedStoryLayout>>();

        (Dictionary<(DocxRelatedStoryKind Kind, string Id), DocxRelatedStoryLayout> Stories,
            DocxRelatedStoryLayout? Separator, DocxRelatedStoryLayout? Continuation, DocxRelatedStoryLayout? Notice) GetFootnoteStoryLookup()
        {
            // A fixed review lane can give different note widths the same
            // body width. Match the width used by the measurement memo.
            double key = Math.Round(Math.Max(1d, FootnoteStoryLayoutWidth(page)), 3);
            if (!footnoteLookupByWidth.TryGetValue(key, out var lookup))
            {
                var layouts = GetRelatedStoryLayouts(key);
                var separator = FindSpecialRelatedStoryLayout(layouts, DocxRelatedStoryKind.Footnote, DocxRelatedStoryType.Separator);
                var continuation = FindSpecialRelatedStoryLayout(layouts, DocxRelatedStoryKind.Footnote, DocxRelatedStoryType.ContinuationSeparator) ?? separator;
                lookup = (CreateRelatedStoryLookup(layouts), separator, continuation, FindPlainFootnoteContinuationNotice(layouts, document));
                footnoteLookupByWidth[key] = lookup;
            }
            return lookup;
        }

        // RV06 interleaving (Word 16.0, edge-footlong-mixed WC): Office keeps normal-note
        // text at the full section width while the review lane narrows body flow.
        // Footnote reserves and endnote placement share that design width.

        static double FootnoteStoryLayoutWidth(DocxPageGeometry geometry)
        {
            return ResolveNoteTextWidth(geometry.BodyWidth, geometry.MarkupMarginReservePoints);
        }

        IReadOnlyList<DocxRelatedStoryLayout> GetRelatedStoryLayouts(double bodyWidth)
        {
            double key = Math.Round(Math.Max(1d, bodyWidth), 3);
            if (!relatedStoryLayoutsByBodyWidth.TryGetValue(key, out IReadOnlyList<DocxRelatedStoryLayout>? layouts))
            {
                // The source-model grant covers ordinary placement, including the
                // first family. Distinct widths retain additional measured lines.
                long capacity = 0;
                IMemoryReservation? storage = null;
                if (textMeasurer is not null && relatedStoryLayoutsByBodyWidth.Count > 0 &&
                    OoxConversionBudget.Current?.Models is { } owner)
                {
                    foreach (var story in document.RelatedStories)
                        capacity = checked(capacity + EstimateBlockPlacementCapacity(story.BodyElements, cancellationToken));
                    storage = OoxMemory.Reserve(owner, checked(2 * capacity));
                }
                try
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    customNoteTargets ??= DocxCustomNoteMarkerOwners.ResolveTargets(document, cancellationToken);
                    layouts = CreateRelatedStoryLayouts(document.RelatedStories, key, textMeasurer, defaultTabStopPoints,
                        paragraphSpacingScale, cancellationToken, unscaledTextMeasurer, customNoteTargets, mathEquations,
                        pageCount: knownPageCount);
                    OoxMemory.Resize(storage, capacity);
                    relatedStoryLayoutsByBodyWidth[key] = layouts;
                    // The model group retains successful capacity through the final
                    // layout/paint user. Construction scratch and failures refund here.
                    storage = null;
                }
                finally { storage?.Dispose(); }
            }

            return layouts;
        }

        DocxRelatedStoryLayout BindRelatedStoryPage(DocxRelatedStoryLayout layout, double bodyWidth, DocxPageNumber pageNumber)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (textMeasurer is null || layout.HasResolvedCounterInputs ||
                (DocxFieldText.GetDependencies(layout.Story.BodyElements, cancellationToken) & DocxCounterDependencies.PageNumber) == 0)
                return layout;
            // This candidate is placement-local, never published in the width memo.
            // Its caller owns the rendered reference page before note admission.
            return CreateRelatedStoryLayout(layout.Story, layout.StoryIndex, bodyWidth, textMeasurer,
                defaultTabStopPoints, paragraphSpacingScale, pageNumber, knownPageCount, cancellationToken,
                unscaledTextMeasurer, customNoteTargets?.GetValueOrDefault(layout.Story), mathEquations);
        }

        IReadOnlyList<DocxRelatedStoryLayout> relatedStoryLayouts = GetRelatedStoryLayouts(page.BodyWidth);
        double currentPageFootnoteReserveHeight = 0d;
        CompleteFootnoteAdmission? completeFootnoteAdmission = textMeasurer is null ? null :
            CreateCompleteFootnoteAdmission(document, relatedStoryLayouts, locationsByBlock, cancellationToken);

        void ApplyActiveColumnFrame()
        {
            var frame = continuousColumnBand is { } band ? band.Columns[activeColumnIndex] : ResolveActiveColumnFrame(page, activeColumnIndex);
            x = frame.X;
            width = frame.Width;
        }

        void ResolveActiveSectionPage()
        {
            page = ResolveSectionGeometry(document, activeSectionSettings, reserveMarkupMargin, retuneReserveToPrintScale, reservePrintScale, pages.Count + 1);
            pageSectionFirstPageNumber = sectionFirstPageNumber;
        }

        DocxLayoutPage CreatePageFrame(IReadOnlyList<DocxLayoutItem> items, int flowPageNumber = 0,
            int projectedPageNumber = 0, bool isSectionParityFiller = false, DocxPageGeometry? owner = null)
        {
            owner ??= page;
            return new(
                owner.Width, owner.Height, owner.MarginLeft, owner.MarginRight, owner.MarkupMarginReservePoints,
                owner.MarginTop, owner.MarginBottom, owner.PageSettings, owner.SectionProperties, owner.ColumnFrames,
                [], [], [], [], items)
            {
                ContinuousColumnBands = continuousColumnBand is { } band && items.Any(item => band.Contains(item.GetSourceBlockIndex()))
                    ? [.. completedColumnBands ?? [], band] : completedColumnBands?.ToArray() ?? [],
                HasFixedTopMargin = owner.HasFixedTopMargin,
                HasFixedBottomMargin = owner.HasFixedBottomMargin,
                MarkupLaneDesignBodyEnd = owner.MarkupLaneDesignBodyEnd,
                SectionFirstPageNumber = pageSectionFirstPageNumber,
                PageNumberOffset = pageNumberOffset,
                BodyFlowPageNumber = flowPageNumber,
                BodyPrintOrigin = flowPageNumber == 0 ? null :
                    floatingWrapBandsByPage?.GetValueOrDefault(projectedPageNumber - 1)?.BodyPrintOrigin,
                IsSectionParityFiller = isSectionParityFiller
            };
        }

        DocxTwoColumnFootnotePlan? outgoingColumnNote = null;

        void FinishPage(bool isSectionParityFiller = false, bool prepareNextPage = true,
            (int SectionEnd, DocxEffectiveSectionSettings Incoming)? ordinarySectionStart = null)
        {
            OoxConversionBudget.Current?.AdmitDocxLayoutPages(pages.Count + 1);
            cancellationToken.ThrowIfCancellationRequested();
            KeepCompressedMathInsideBodyCells(currentItems, cancellationToken);
            int projectedPageNumber = ProjectCurrentPageNumber();
            if (!isSectionParityFiller && usePositionedStaticTables)
            {
                ResolveCurrentStaticClearances();
                if (positionedHeader is { } header)
                    (placedPositionedStories ??= []).Add((projectedPageNumber, true), header.Layout);
                if (positionedFooter is { } footer)
                    (placedPositionedStories ??= []).Add((projectedPageNumber, false), footer.Layout);
            }
            int flowPageNumber = isSectionParityFiller ? 0 : ++bodyFlowPageCount;
            pages.Add(CreatePageFrame(currentItems.ToArray(), flowPageNumber, projectedPageNumber, isSectionParityFiller));
            if (!isSectionParityFiller)
                PlaceInFlightFootnotesOnCompletingPage(projectedPageNumber, ordinarySectionStart);
            if (completeFootnoteAdmission is not null)
                foreach (var key in inFlightNotes.Where(note => note.Value.RemainingLineCount == 0).Select(note => note.Key).ToArray())
                    inFlightNotes.Remove(key);
            // RV12: guard the page budget while paginating without consuming it, so
            // a tiny budget trips before the full layout is retained; emission still
            // charges once per final page and repagination never double-charges.
            OoxConversionBudget.Current?.ThrowIfLayoutPagesExceedBudget(pages.Count);
            if (!prepareNextPage) return;
            if (pendingContinuousContentStart)
            {
                pendingContinuousContentStart = false;
                // The outgoing page is published with its original stories.
                // Rebind only if the first incoming block placed nothing here.
                if (!isSectionParityFiller && !currentItems.Any(item => item.GetSourceBlockIndex() >= currentSectionStartIndex))
                    BindSectionPageStart(applyPageNumberStart: true);
            }
            currentItems = [];
            paragraphWrapFrame = null;
            continuousColumnBand = null;
            completedColumnBands = null;
            balancedColumnPlan = null;
            firstBalancedColumnBottom = null;
            activeColumnIndex = 0;
            ResolveActiveSectionPage();
            ApplyActiveColumnFrame();
            cursorY = ResolvePageStartCursor();
            pendingSpacingAfter = 0d;
            previousParagraph = null;
            firstBodyLineBaselineOffset = null;
            activeColumnHasContent = false;
            currentPageFootnoteReserveHeight = FootnoteRemainderTotal();
        }

        double CurrentFrameBottom() => FrameBottom(currentPageFootnoteReserveHeight);

        double FrameBottom(double noteReserve)
        {
            if ((!page.HasFixedBottomMargin || noteReserve > 0d) && GetCurrentPlainFootnoteFooterFrame() is { } footerFrame)
            {
                // Footnote content is seated above this selected footer edge;
                // its body reserve occupies the same frame, rather than overlapping it.
                int pageNumber = ProjectCurrentPageNumber();
                return ResolveFooterKeepOut(footerFrame, pageNumber, pageNumber) + noteReserve;
            }
            // Office A/B (w48 multi-line footer plus long body, Word-COM rendered): body
            // breaks before footer content instead of overlapping it, so an overflowing
            // footer top raises the body frame just like a footnote reserve does; the
            // higher of the two keep-out zones binds.
            return page.MarginBottom + Math.Max(noteReserve, ResolveBodyFooterDisplacement());
        }

        double ResolveBodyFooterDisplacement() => page.HasFixedBottomMargin
            ? 0d : ResolveCurrentStaticClearances().Footer;

        double CurrentParagraphFrameBottom(double finalAfterSpacing = 0d) =>
            ParagraphFrameBottom(currentPageFootnoteReserveHeight, finalAfterSpacing);

        double ParagraphFrameBottom(double noteReserve, double finalAfterSpacing = 0d)
        {
            double bottom = FrameBottom(noteReserve);
            // A complete note can surrender its final trailing space, but the
            // body's final line must still clear its own paragraph boundary.
            // This is an admission charge; the next paragraph consumes it once.
            double requiredAfter = completeFootnoteAdmission is not null && noteReserve > 0d
                ? Math.Max(0d, finalAfterSpacing) : 0d;
            if (!UsesPrintedBodyFrame()) return bottom + requiredAfter;
            return PrintedParagraphFrameBottom(bottom, ResolveBodyFooterDisplacement()) + requiredAfter;
        }

        double PrintedParagraphFrameBottom(double bottom, double footerDisplacement)
        {
            // Paragraph advances already occupy printed points below the source
            // top. Static stories cannot enlarge paragraph capacity.
            // Tables use this same body capacity. Their fragment-baseline
            // projection is a separate measurement decision.
            double printedBottom = page.Height - page.MarginTop -
                (page.Height - page.MarginTop - page.MarginBottom) * paragraphSpacingScale;
            // Notes retain their source-space reserve. Footer displacement
            // already includes the static story's measured print scale, so it
            // remains a lower bound instead of being scaled a second time.
            double occupiedReserve = Math.Max(0d, bottom - page.MarginBottom);
            double printedReserve = Math.Max(occupiedReserve * paragraphSpacingScale,
                footerDisplacement);
            return Math.Max(bottom, printedBottom + printedReserve);
        }

        DocxLayoutPage? GetCurrentPlainFootnoteFooterFrame()
        {
            var key = (page.PageSettings, page.Width, page.Height, page.MarginLeft, page.MarginRight,
                page.MarginTop, page.MarginBottom, page.ColumnFrames.Count, pageSectionFirstPageNumber);
            if (!plainFootnoteFooterFrames.TryGetValue(key, out DocxLayoutPage? frame))
            {
                var candidate = CreatePageFrame([]);
                frame = CanUsePlainFootnoteStaticFrame(document, candidate, unscaledTextMeasurer ?? textMeasurer,
                    paragraphSpacingScale, cancellationToken) ? candidate : null;
                plainFootnoteFooterFrames[key] = frame;
            }
            return frame;
        }

        double ResolveUnwrappedPageStart()
        {
            double displacement = page.HasFixedTopMargin ? 0d :
                ResolveCurrentStaticClearances().Header;
            return page.Height - page.MarginTop - displacement;
        }

        double ResolvePageStartCursor() => ResolveBodyWrapCursor(ResolveUnwrappedPageStart(), 0d);

        DocxColumnWrapBands? ResolveParagraphWrapBands() => paragraphWrapFrame is { } placed &&
            activeColumnIndex == 0 && placed.Page == ProjectCurrentPageNumber() &&
            placed.SectionStart == currentSectionStartIndex && ReferenceEquals(placed.Geometry, page) ? placed.Bands : null;

        DocxColumnWrapBands? ResolveBodyWrapBands()
        {
            if (ResolveParagraphWrapBands() is { } paragraphBands) return paragraphBands;
            if (usePositionedStaticTables && continuousColumnBand is null)
            {
                ResolveCurrentStaticClearances();
                if (staticTableBands is { } bands) return bands[activeColumnIndex];
            }
            if (floatingWrapBandsByPage is null ||
                !floatingWrapBandsByPage.TryGetValue(ProjectCurrentPageNumber() - 1, out var frame) ||
                frame.Columns.Count != page.ColumnFrames.Count ||
                (uint)activeColumnIndex >= (uint)frame.ColumnBands.Length ||
                frame.Columns.Count > 1 && frame.Columns[activeColumnIndex] != page.ColumnFrames[activeColumnIndex])
                return null;
            return frame.ColumnBands[activeColumnIndex];
        }

        void PlaceFollowingParagraphWrapBands(int ownerIndex, IReadOnlyList<DocxFloatingDrawingLayout> boxes,
            bool canPlaceAfterOwner)
        {
            if (currentItems.Count == 0 || currentItems[^1] is not DocxTextLineLayout
                    { IsFirstParagraphLine: true, FirstLineInsetPoints: double inset } owner ||
                owner.SourceBlockIndex != ownerIndex || (currentItems.Count > 1 && currentItems[^2].GetSourceBlockIndex() == ownerIndex))
                return;

            foreach (var box in boxes)
            {
                cancellationToken.ThrowIfCancellationRequested();
                bool followsWithSideWrap = box.Drawing.IsBelowOwnerSquareWrapRectangle;
                bool followsOwner = box.Drawing.IsBodyFollowingWrapRectangle || followsWithSideWrap;
                if (box.Drawing.Image is not null || box.Drawing.IsBodyOwnerWrapRectangle && !followsOwner ||
                    appliedParagraphBands?.ContainsKey(box.Drawing) == true ||
                    ResolveParagraphWrapBand(box, owner.BaselineY + inset, allowBeyondFrame: followsOwner) is not { } band ||
                    band.Top > cursorY + .000001d)
                    continue;
                if (followsOwner && (!canPlaceAfterOwner || boxes.Count != 1 ||
                    !CanPlaceRectangleAfterOwner(owner, band, followsWithSideWrap)))
                    continue;
                if (followsWithSideWrap)
                {
                    double left = box.WrapExclusionX!.Value;
                    AddParagraphWrapBand(box, band, side: new(band.Top, band.Bottom,
                        left, left + box.WrapExclusionWidth!.Value, DocxSideWrapSide.Both, ownerIndex + 1));
                }
                else AddParagraphWrapBand(box, band);
            }
        }

        bool CanPlaceRectangleAfterOwner(DocxTextLineLayout owner, DocxVerticalWrapBand band, bool sideWrap)
        {
            if (owner is not { Segments.Count: > 0,
                    SourceParagraph: { Shading: null, InlineReferences.Count: 0, KeepRules.KeepLines: not true } paragraph } ||
                !DocxPlainBodyFrame.IsPlainParagraph(paragraph) || !sideWrap &&
                    (owner.LineHeightSource != DocxLineHeightSource.ExactLineSpacing || Math.Abs(band.Top - cursorY) > .000001d) ||
                !FitsLineAdvance(band.Top - band.Bottom, band.Top - CurrentParagraphFrameBottom()) ||
                ResolveBodyWrapBands()?.Side is not null ||
                ResolveBodyWrapCursor(band.Top, band.Top - band.Bottom) != band.Top) return false;

            return PlainLineInkClearsRectangle(owner, band.Top, above: true);
        }

        bool PlainLineInkClearsRectangle(DocxTextLineLayout line, double edge, bool above)
        {
            if (textMeasurer is not DocxFontPlanTextMeasurer fontPlan) return false;
            // Exact slots can be shorter than their glyphs; compare the
            // actual text ink with the foreground rectangle's nearest edge.
            foreach (var segment in line.Segments)
            {
                if (segment is not { Role: DocxTextSegmentRole.Text, FallbackFace: null } ||
                    !fontPlan.TryMeasurePlainTextInkVerticalBounds(new(segment.Text, segment.StyleRun,
                        segment.SourceTextRunIndex, segment.SourceTextOffsetInRun), out double ascent, out double descent))
                    return false;
                double baseline = line.BaselineY + segment.BaselineOffsetY;
                if (above ? baseline - descent <= edge + .001d : baseline + ascent >= edge - .001d)
                    return false;
            }
            return true;
        }

        double ClearOwnParagraphWrap(int ownerIndex, double ownerTop, double height, double frameBottom, bool glyphless,
            bool canRehomeRectangle = false, double? unspacedParagraphTop = null)
        {
            if (paragraphWraps?.GetValueOrDefault(ownerIndex) is not [var drawing])
                return ownerTop;
            bool rectangle = drawing.Drawing.IsBodyOwnerWrapRectangle;
            if (drawing.Drawing.WrapKind != DocxFloatingWrapKind.TopAndBottom || drawing.Drawing.IsBodyFollowingWrapRectangle ||
                drawing.Drawing.IsColumnOpeningWrapRectangle &&
                    (terminalWrappedBand is not { } terminal || terminal.Start != ownerIndex || terminal.Page != ProjectCurrentPageNumber() - 1) ||
                (drawing.Drawing.Image is null && !rectangle ? !glyphless :
                    glyphless || !rectangle && drawing.AnchorPageIndex != ProjectCurrentPageNumber() - 1) ||
                ResolveParagraphWrapBand(drawing, ownerTop, allowBeyondFrame: rectangle) is not { } band ||
                band.Top > ownerTop || ownerTop - height >= band.Top)
                return ownerTop;
            double cleared = ResolveBodyWrapCursor(band.Bottom, height);
            if (rectangle ? !FitsLineAdvance(height, cleared - frameBottom) : cleared - height < frameBottom)
            {
                double required = ownerTop - band.Bottom + height;
                if (!rectangle || !canRehomeRectangle ||
                    !TryRehomeOwnWrapRectangle(drawing, ownerIndex, required, frameBottom, ref ownerTop, out band))
                    return ownerTop;
                cleared = band.Bottom;
            }

            double anchorTop = ownerTop;
            // A coincident picture anchors before the paragraph's own before-space.
            // The text still consumes that space below its picture clearance.
            if (unspacedParagraphTop is double unspacedTop &&
                drawing is { Drawing.Image: not null, VerticalOffsetPoints: 0d } &&
                band.Top == ownerTop && drawing.WrapExclusionTop == drawing.PlacedTop &&
                ResolveBodyWrapCursor(unspacedTop, band.Top - band.Bottom) == unspacedTop &&
                ResolveParagraphWrapBand(drawing, unspacedTop) is { } unspacedBand)
            {
                band = unspacedBand;
                anchorTop = unspacedTop;
            }
            AddParagraphWrapBand(drawing, band, anchorTop);
            return cleared;
        }

        void PlaceOwnSideWrap(DocxFloatingDrawingLayout drawing, int ownerIndex, double height, double frameBottom,
            double minimumWidth, bool canRehomeRectangle)
        {
            if (ResolveBodyWrapBands() is not null || appliedParagraphBands?.ContainsKey(drawing.Drawing) == true)
                return;

            double ownerTop = cursorY;
            if (ResolveParagraphWrapBand(drawing, ownerTop, allowBeyondFrame: true) is not { } band)
                return;
            double left = drawing.WrapExclusionX!.Value;
            double right = left + drawing.WrapExclusionWidth!.Value;
            // Each owner consumes one continuous side interval. Following
            // paragraphs use the regular band resolver for the rest of the box.
            if (Math.Max(left - x, x + width - right) < minimumWidth) return;

            double required = Math.Max(height, band.Top - band.Bottom);
            if (!FitsLineAdvance(required, ownerTop - frameBottom) &&
                (!canRehomeRectangle || !TryRehomeOwnWrapRectangle(drawing, ownerIndex, required, frameBottom, ref ownerTop, out band)))
                return;
            AddParagraphWrapBand(drawing, band, anchorTop: ownerTop, side: new(band.Top, band.Bottom, left, right,
                DocxSideWrapSide.Both, ownerIndex));
        }

        void PlaceOpeningSquareWrapPair(DocxFloatingDrawingLayout first, DocxFloatingDrawingLayout second,
            int ownerIndex, double minimumWidth)
        {
            double ownerTop = cursorY;
            var existing = ResolveBodyWrapBands();
            if (existing?.Side?.Any(earlier => earlier.Bottom < ownerTop) == true ||
                existing?.Vertical?.Any(earlier => earlier.Bottom < ownerTop) == true ||
                ResolveParagraphWrapBand(first, ownerTop) is not { } band ||
                ResolveParagraphWrapBand(second, ownerTop) != band || band.Top != ownerTop)
                return;

            var (left, right) = first.WrapExclusionX <= second.WrapExclusionX ? (first, second) : (second, first);
            double leftEdge = left.WrapExclusionX!.Value;
            double leftEnd = leftEdge + left.WrapExclusionWidth!.Value;
            double rightEdge = right.WrapExclusionX!.Value;
            double rightEnd = rightEdge + right.WrapExclusionWidth!.Value;
            // The authored pair leaves one continuous interval between the
            // body edges. Reject the pair before installing either band if
            // it would need another frame or cannot offer that interval.
            if (Math.Abs(leftEdge - x) > .000001d || Math.Abs(rightEnd - (x + width)) > .000001d ||
                rightEdge - leftEnd < minimumWidth) return;

            // The earlier bands end above this cursor. Start a new local
            // band set without altering the measured bands used by a retry.
            if (existing is not null)
                paragraphWrapFrame = (ProjectCurrentPageNumber(), currentSectionStartIndex, page,
                    new() { ParagraphClearanceTops = existing.ParagraphClearanceTops });
            AddParagraphWrapBand(left, band, ownerTop,
                new(band.Top, band.Bottom, leftEdge, leftEnd, DocxSideWrapSide.Both, ownerIndex));
            AddParagraphWrapBand(right, band, ownerTop,
                new(band.Top, band.Bottom, rightEdge, rightEnd, DocxSideWrapSide.Both, ownerIndex));
        }

        bool TryRehomeOwnWrapRectangle(DocxFloatingDrawingLayout drawing, int ownerIndex, double required,
            double frameBottom, ref double ownerTop, out DocxVerticalWrapBand band)
        {
            band = default;
            if (!CanRehomeOwnWrapRectangle(required, frameBottom)) return false;
            int previousPage = ProjectCurrentPageNumber();
            cursorY = ownerTop;
            AdvanceForOverflowingItem(required, ownerIndex, () => CurrentParagraphFrameBottom());
            ownerTop = cursorY;
            if (ProjectCurrentPageNumber() != previousPage + 1 || ResolveBodyWrapBands() is not null ||
                ResolveParagraphWrapBand(drawing, ownerTop) is not { } freshBand ||
                !FitsLineAdvance(required, ownerTop - CurrentParagraphFrameBottom()))
            {
                failedOwnerWrapAdmission = true;
                return false;
            }
            band = freshBand;
            return true;
        }

        bool CanRehomeOwnWrapRectangle(double required, double frameBottom) =>
            HasCurrentColumnContent() && continuousColumnBand is null && ResolveBodyWrapBands() is null &&
            currentPageFootnoteReserveHeight == 0d && projectedNotePageShifts is null &&
            !HasStaticSectionContent(page.PageSettings) &&
            FitsLineAdvance(required, page.Height - page.MarginTop - frameBottom) &&
            HasMatchingFreshBodyFrame();

        bool HasMatchingFreshBodyFrame()
        {
            var fresh = ResolveSectionGeometry(document, activeSectionSettings, reserveMarkupMargin,
                retuneReserveToPrintScale, reservePrintScale, pageNumber: pages.Count + 2);
            return !HasStaticSectionContent(fresh.PageSettings) && HasMatchingSectionPageBox(page, fresh) &&
                page.ColumnFrames.SequenceEqual(fresh.ColumnFrames);
        }

        DocxVerticalWrapBand? ResolveParagraphWrapBand(DocxFloatingDrawingLayout box, double ownerTop, bool allowBeyondFrame = false)
        {
            if (page.ColumnFrames.Count != 1 || activeColumnIndex != 0) return null;
            var measuredPage = previousStaticLayout!.Pages[box.AnchorPageIndex!.Value];
            if (measuredPage.Width != page.Width || measuredPage.MarginLeft != page.MarginLeft ||
                measuredPage.MarginRight != page.MarginRight || measuredPage.Height != page.Height ||
                box.Drawing.IsBodyOwnerWrapRectangle &&
                (measuredPage.MarginTop != page.MarginTop || measuredPage.MarginBottom != page.MarginBottom)) return null;
            double top = ownerTop + (box.WrapExclusionTop!.Value - box.AnchorBlockVerticalTop!.Value);
            double bottom = top - box.WrapExclusionHeight!.Value;
            return allowBeyondFrame || bottom >= CurrentParagraphFrameBottom() ? new(top, bottom) : null;
        }

        void PlaceOpeningHangingTextBox(int block, DocxParagraphSpacingProfile spacing, DocxColumnWrapBands? bands)
        {
            if (bands is not { OpeningHangingTextBox: { } box } ||
                box.Drawing.LayoutBlockIndex != block) return;

            double anchorTop = ResolveUnwrappedPageStart();
            if (HasPageContent() || activeColumnIndex != 0 || continuousColumnBand is not null ||
                hasNormalNotes || spacing.AppliedBeforeSpacing != 0d || spacing.ParagraphAfterSpacing != 0d ||
                box.AnchorBlockVerticalTop != anchorTop ||
                bands is not { Side: null, ParagraphClearanceTops: null, Vertical: [var fixedBand] } ||
                fixedBand.Top != anchorTop || fixedBand.Bottom != cursorY ||
                box.PlacedX >= page.Width - page.MarginRight ||
                box.PlacedX + box.ExtentWidthPoints <= page.MarginLeft ||
                box.PlacedX + box.ExtentWidthPoints > page.Width ||
                ResolveParagraphWrapBand(box, anchorTop) is not { } band || band.Top > cursorY)
            {
                failedOwnerWrapAdmission = true;
                return;
            }

            // The fixed box displaced the opening text. The paragraph-relative
            // box still uses the original source top, and its span can displace
            // the owner and followers before anything is painted.
            AddParagraphWrapBand(box, band, anchorTop);
        }

        void AddParagraphWrapBand(DocxFloatingDrawingLayout box, DocxVerticalWrapBand band, double? anchorTop = null,
            DocxSideWrapBand? side = null)
        {
            int physicalPage = ProjectCurrentPageNumber();
            var paragraphBands = ResolveParagraphWrapBands();
            if (paragraphBands is null)
            {
                var existing = ResolveBodyWrapBands();
                paragraphBands = new() { Side = existing?.Side, ParagraphClearanceTops = existing?.ParagraphClearanceTops };
                if (existing?.Vertical is { } vertical) paragraphBands.Vertical = [.. vertical];
                paragraphWrapFrame = (physicalPage, currentSectionStartIndex, page, paragraphBands);
            }
            if (side is { } sideBand)
            {
                // Opening pairs register both bands in left-to-right order.
                (paragraphBands.Side ??= []).Add(sideBand);
            }
            else
            {
                var bands = paragraphBands.Vertical ??= [];
                bands.RemoveAll(existing => existing.Bottom >= cursorY);
                bands.Add(band);
                if (bands.Count > 1) DocxVerticalWrapBand.SortAndMerge(bands, cancellationToken);
            }
            (appliedParagraphBands ??= new(ReferenceEqualityComparer.Instance)).Add(box.Drawing,
                new(physicalPage - 1, band.Top, box.WrapExclusionHeight!.Value, box.WrapExclusionX!.Value, box.WrapExclusionWidth!.Value, anchorTop));
        }

        double ResolveBodyWrapCursor(double top, double height)
        {
            return ResolveBodyWrapBands()?.Vertical is { } bands
                ? DocxVerticalWrapBand.ResolveCursor(bands, top, height, cancellationToken) : top;
        }

        double ResolveBreakSpacingCursor(double top, double height, double bottom)
        {
            double wrappedTop = ResolveBodyWrapCursor(top, height);
            // The break-only paragraph and its spill spaces can stay in the
            // current frame when a drawing alone would force an extra frame.
            return top - height >= bottom && wrappedTop - height < bottom ? top : wrappedTop;
        }

        DocxBodySideFrame ResolveBodySideFrame(IReadOnlyList<DocxSideWrapBand> bands, double top,
            double height, double minimumWidth, int sourceBlockIndex, double? continuationMinimumWidth = null) =>
            DocxColumnWrapBands.ResolveSideFrame(bands, ResolveBodyWrapBands()?.Vertical, x, width, top, height,
                minimumWidth, sourceBlockIndex, cancellationToken, continuationMinimumWidth);

        (double Header, double Footer) ResolveCurrentStaticClearances()
        {
            if (previousStaticLayout is null && !usePositionedStaticTables) return default;
            int number = ProjectCurrentPageNumber();
            var key = (page, number, pageNumberOffset, pageSectionFirstPageNumber);
            if (staticPage != key)
            {
                DocxLayoutPage frame = CreatePageFrame([]);
                positionedHeader = usePositionedStaticTables ? MeasurePositionedStoryForPage(frame, number, header: true) : null;
                positionedFooter = usePositionedStaticTables
                    ? MeasurePositionedStoryForPage(frame, number, header: false, positionedHeader?.TableBounds) : null;
                staticTableBands = MergeStaticTableBands(positionedHeader?.Bands, positionedFooter?.Bands, cancellationToken);
                double header = positionedHeader is { } measured
                    ? frame.BodyHeaderDisplacement(ResolveStaticHeaderContentBottom(measured.Layout))
                    : ResolveStaticDisplacement(frame, number, header: true);
                double footer = positionedFooter?.Layout.BodyFooterContentTop is { } footerTop
                    ? frame.BodyFooterDisplacement(footerTop)
                    : ResolveStaticDisplacement(frame, number, header: false);
                staticClearances = (header, footer);
                staticPage = key;
            }
            return staticClearances;
        }

        static bool HasPositionedStaticTableSources(DocxEffectiveSectionSettings section)
        {
            var settings = section.PageSettings;
            return settings.HeaderBodyElementsByType.Any(HasPositionedVariant) ||
                settings.FooterBodyElementsByType.Any(HasPositionedVariant);

            bool HasPositionedVariant(KeyValuePair<string, IReadOnlyList<DocxBodyElement>> pair) =>
                IsStaticStoryVariantEnabled(settings, pair.Key) && HasPositionedStaticTables(pair.Value);
        }

        DocxPositionedStaticStory? MeasurePositionedStoryForPage(DocxLayoutPage frame, int number, bool header,
            IReadOnlyList<PdfRectangle>? otherStoryTables = null) =>
            MeasurePositionedStaticStory(frame, header, frame.GetPageNumber(number), knownPageCount ?? number,
                textMeasurer!, staticTextMetrics!, defaultTabStopPoints, unscaledTextMeasurer, mathEquations,
                cancellationToken, otherStoryTables);

        double ResolveStaticDisplacement(DocxLayoutPage frame, int number, bool header)
        {
            if (previousStaticLayout is null || (header ? frame.HasFixedTopMargin : frame.HasFixedBottomMargin)) return 0d;
            int index = number - 1;
            if (index < previousStaticLayout.Pages.Count &&
                SharesStaticStoryMeasurement(frame, previousStaticLayout.Pages[index], number, header))
            {
                var (previousHeader, previousFooter) = previousStaticLayout.GetBodyStaticClearances(index);
                return header ? previousHeader : previousFooter;
            }

            // A new or reassigned page needs the actual owner's story edge.
            int count = knownPageCount ?? Math.Max(number, previousStaticLayout.Pages.Count);
            var story = LayoutContinuationStaticStory(frame, number, count, textMeasurer, defaultTabStopPoints,
                paragraphSpacingScale, unscaledTextMeasurer, cancellationToken, header, mathEquations);
            if (story is null) return 0d;
            return header ? frame.BodyHeaderDisplacement(ResolveStaticHeaderContentBottom(story)) :
                frame.BodyFooterDisplacement(ResolveStaticFooterContentTop(story,
                    (unscaledTextMeasurer as IDocxLineMetricsProvider) ?? (textMeasurer as IDocxLineMetricsProvider)));
        }

        Func<int, double>? ResolveTableContinuationStaticCapacity(int sourceBlockIndex, double noteReserve)
        {
            // These source choices make each continuation's physical page
            // predictable. Note shifts, wrap and nonuniform column frames
            // already have separate admission policies.
            if (previousStaticLayout is null || page.ColumnFrames.Count != 1 || projectedNotePageShifts is not null ||
                document.Settings.MirrorMargins == true ||
                floatingWrapBandsByPage is { Count: > 0 } || cellWrapClearances is { Count: > 0 } ||
                page.PageSettings != activeSectionSettings.PageSettings || page.SectionProperties != activeSectionSettings.SectionProperties ||
                page.HasFixedTopMargin && page.HasFixedBottomMargin) return null;
            var settings = page.PageSettings;
            if (settings.TitlePage != true && settings.EvenAndOddHeaders != true) return null;
            if (settings.HeaderFloatingDrawingsByType.Values.Concat(settings.FooterFloatingDrawingsByType.Values)
                .Any(drawings => drawings.Count != 0)) return null;
            if (noteReserve > 0d || currentPageFootnoteReserveHeight > 0d ||
                locationsByBlock.GetValueOrDefault(sourceBlockIndex)?.Any(location =>
                    location.Reference.Kind == DocxRelatedStoryKind.Footnote) == true ||
                GetCurrentPlainFootnoteFooterFrame() is not null) return null;
            var stories = settings.HeaderBodyElementsByType.Values.Concat(settings.FooterBodyElementsByType.Values);
            if (!stories.Any(story => story.Count != 0) || stories.Any(story =>
                DocxFieldText.GetDependencies(story, cancellationToken) != DocxCounterDependencies.None)) return null;

            var template = CreatePageFrame([]);
            return fragmentIndex =>
            {
                cancellationToken.ThrowIfCancellationRequested();
                int pageNumber = ProjectCurrentPageNumber() + fragmentIndex;
                double header = ResolveStaticDisplacement(template, pageNumber, header: true);
                double footer = ResolveStaticDisplacement(template, pageNumber, header: false);
                double bottom = page.MarginBottom + footer;
                if (UsesPrintedBodyFrame()) bottom = PrintedParagraphFrameBottom(bottom, footer);
                return page.Height - page.MarginTop - header - bottom;
            };
        }

        IDocxTextMeasurer? separatorMeasurerForNotes = unscaledTextMeasurer ?? textMeasurer;

        bool CanDrainFootnoteReserve()
        {
            if (HasCurrentColumnContent() || currentPageFootnoteReserveHeight <= 0d)
            {
                return false;
            }

            bool drainableProgress = false;
            foreach (InFlightRelatedStory inFlight in inFlightNotes.Values)
            {
                if (inFlight.RemainingLineCount <= 0 || inFlight.StoryLayout.TextLines.Count == 0)
                {
                    continue;
                }

                if (inFlight.Location.Reference.Id is null)
                {
                    continue;
                }

                var drainableKey = (inFlight.Location.Reference.Kind, inFlight.Location.Reference.Id);
                if (!placedStoryKeys.Contains(drainableKey))
                {
                    continue;
                }

                int placedBefore = footnotePlacedLinesAtLastYield.TryGetValue(drainableKey, out int before) ? before : -1;
                if (inFlight.PlacedLineCount > placedBefore)
                {
                    drainableProgress = true;
                    footnotePlacedLinesAtLastYield[drainableKey] = inFlight.PlacedLineCount;
                }
            }

            return drainableProgress;
        }

        int NextStaticTableColumnWithRoom(int firstColumn, double advance, double bottom)
        {
            if (continuousColumnBand is not null || staticTableBands is not { } columns) return firstColumn;
            double top = page.Height - page.MarginTop - staticClearances.Header;
            if (!FitsLineAdvance(advance, top - bottom)) return firstColumn;
            for (int column = firstColumn; column < columns.Length; column++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                double availableTop = columns[column]?.Vertical is { } bands
                    ? DocxVerticalWrapBand.ResolveCursor(bands, top, advance, cancellationToken) : top;
                if (FitsLineAdvance(advance, availableTop - bottom)) return column;
            }
            return columns.Length;
        }

        bool CanSkipEmptyStaticTableColumn(double advance, double bottom) =>
            !HasCurrentColumnContent() && continuousColumnBand is null && staticTableBands is { } columns &&
            columns[activeColumnIndex]?.Vertical is not null &&
            !FitsLineAdvance(advance, cursorY - bottom) &&
            NextStaticTableColumnWithRoom(activeColumnIndex + 1, advance, bottom) < columns.Length;

        void AdvanceForOverflowingItem(double itemHeight, int sourceBlockIndex, Func<double>? admissionBottom = null,
            double paragraphBefore = 0d)
        {
            // Retry the same container capacity that rejected this item. Printed
            // paragraph admission can be stricter than the legacy body frame.
            Func<double> frameBottom = admissionBottom ?? CurrentFrameBottom;
            // Skip blocked columns when another column on the sheet has room.
            // If all nominal columns are exhausted, the fresh sheet still
            // admits its first item in the first column.
            AdvanceColumnOrPage(staticTableBands is null ? null :
                NextStaticTableColumnWithRoom(activeColumnIndex + 1, itemHeight, frameBottom()), paragraphBefore);
            RegisterInFlightFootnotesForSourceBlock(sourceBlockIndex);
            cursorY = ResolveBodyWrapCursor(cursorY, itemHeight);
            if (staticTableBands is not null && CanSkipEmptyStaticTableColumn(itemHeight, frameBottom()))
            {
                AdvanceColumnOrPage(NextStaticTableColumnWithRoom(activeColumnIndex + 1, itemHeight, frameBottom()));
                cursorY = ResolveBodyWrapCursor(cursorY, itemHeight);
            }
            while (!HasCurrentColumnContent() && !FitsLineAdvance(itemHeight, cursorY - frameBottom()) &&
                (continuousColumnBand is not null || CanDrainFootnoteReserve()))
            {
                cancellationToken.ThrowIfCancellationRequested();
                AdvanceColumnOrPage();
                RegisterInFlightFootnotesForSourceBlock(sourceBlockIndex);
                cursorY = ResolveBodyWrapCursor(cursorY, itemHeight);
            }
        }

        // Keep decisions look ahead: the chain about to move must reserve the notes
        // its not-yet-laid follower blocks will register, measured exactly like the
        // body reserve. Measured notes are consumed from future lookahead so follower
        // checks on later pages do not re-advance the same chain. A kept block
        // must also clear its own complete note heads; the legacy self-exemption
        // remains for notes whose continuation/occupied frame is not complete.
        double KeepChainFootnoteReserve(int sourceBlockIndex, IReadOnlyList<int> chainBlocks)
        {
            double reserve = TryCompleteFootnoteReserve(inFlightNotes.Values.Where(note =>
                note.SourceBlockIndex == sourceBlockIndex), out double ownReserve) ? ownReserve : 0d;
            foreach (int chainBlock in chainBlocks)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (chainBlock == sourceBlockIndex)
                {
                    continue;
                }

                if (!locationsByBlock.TryGetValue(chainBlock, out List<DocxInlineReferenceLocation>? blockLocations))
                {
                    continue;
                }

                foreach (DocxInlineReferenceLocation location in blockLocations)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    DocxInlineReference reference = location.Reference;
                    if (reference.Kind != DocxRelatedStoryKind.Footnote || reference.Id is null)
                    {
                        continue;
                    }

                    var key = (reference.Kind, reference.Id);
                    if (placedStoryKeys.Contains(key) || keepLookaheadYielded.Contains(key))
                    {
                        continue;
                    }

                    // Endnotes and already consumed references do not need a
                    // footnote measurement at this body's width.
                    var (storyByKey, separatorLayout, continuationLayout, _) = GetFootnoteStoryLookup();
                    if (!storyByKey.TryGetValue(key, out DocxRelatedStoryLayout? storyLayout) || storyLayout.ContentHeight <= 0d)
                    {
                        continue;
                    }

                    if (storyLayout.TextLines.Count == 0)
                    {
                        continue;
                    }

                    keepLookaheadYielded.Add(key);
                    var transient = new InFlightRelatedStory(storyLayout, separatorLayout, continuationLayout, chainBlock, location);
                    reserve += FootnoteRemainderHeight(transient, GetStoryTextLineBoxHeights(storyLayout), separatorMeasurerForNotes);
                }
            }

            return Math.Max(0d, reserve);
        }

        double FootnoteRemainderTotal()
        {
            // Complete source owners already define their minimum shared head.
            // A selected static frame supplies its origin, not a second reserve.
            if (completeFootnoteAdmission is not null &&
                TryCompleteFootnoteReserve(inFlightNotes.Values, out double ownedReserve,
                    excludeFinalAfterSpacing: true)) return ownedReserve;
            if (GetCurrentPlainFootnoteFooterFrame() is { } frame &&
                TrySharedFootnoteFrameReserve(inFlightNotes.Values, frame with { Items = currentItems.ToArray() },
                    separatorMeasurerForNotes, cancellationToken, out double sharedReserve)) return sharedReserve;
            if (useCompleteFootnoteReserve &&
                TryCompleteFootnoteReserve(inFlightNotes.Values, out double completeReserve))
            {
                return completeReserve;
            }
            double total = 0d;
            foreach (InFlightRelatedStory inFlight in inFlightNotes.Values)
            {
                total += FootnoteRemainderHeight(inFlight, GetStoryTextLineBoxHeights(inFlight.StoryLayout), separatorMeasurerForNotes);
            }

            return Math.Max(0d, total);
        }

        void RegisterInFlightFootnotesForSourceBlock(int sourceBlockIndex, IEnumerable<DocxTextSpan>? sourceSpans = null)
        {
            IReadOnlyList<DocxInlineReferenceLocation>? blockLocations = completeFootnoteAdmission is null
                ? locationsByBlock.GetValueOrDefault(sourceBlockIndex)
                : completeFootnoteAdmission.Select(sourceBlockIndex, sourceSpans, cancellationToken);
            if (blockLocations is null || blockLocations.Count == 0)
            {
                currentPageFootnoteReserveHeight = completeFootnoteAdmission is not null ? FootnoteRemainderTotal()
                    : Math.Max(currentPageFootnoteReserveHeight, FootnoteRemainderTotal());
                return;
            }
            // A block with page content already placed never reserves against notes
            // it registers itself, so the ref-bearing paragraph shares its page with
            // the note head instead of evicting itself; later blocks see the full
            // remainder below. Blocks starting a fresh page keep the full bump, so
            // small-note marker pagination is unchanged.

            foreach (DocxInlineReferenceLocation location in blockLocations)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DocxInlineReference reference = location.Reference;
                if (reference.Kind != DocxRelatedStoryKind.Footnote || reference.Id is null)
                {
                    continue;
                }

                var key = (reference.Kind, reference.Id);
                if (placedStoryKeys.Contains(key) || inFlightNotes.ContainsKey(key))
                {
                    continue;
                }

                var (storyByKey, separatorLayout, continuationLayout, _) = GetFootnoteStoryLookup();
                if (!storyByKey.TryGetValue(key, out DocxRelatedStoryLayout? storyLayout) || storyLayout.ContentHeight <= 0d)
                {
                    continue;
                }

                inFlightNotes[key] = new InFlightRelatedStory(storyLayout, separatorLayout, continuationLayout, sourceBlockIndex, location);
            }

            if (completeFootnoteAdmission is not null)
            {
                currentPageFootnoteReserveHeight = FootnoteRemainderTotal();
                return;
            }
            double registeringBlockRemainder = 0d;
            // A newly referenced note may split beside an earlier continuation;
            // its own complete height cannot evict that reference from a usable
            // plain footer frame. Earlier note remainders still constrain it.
            bool sharesFooterContinuation = false;
            if (!HasCurrentColumnContent() && inFlightNotes.Values.Any(n => n.SourceBlockIndex < sourceBlockIndex &&
                n.PlacedLineCount > 0 && n.RemainingLineCount > 0 &&
                !document.BodyElements.Skip(n.SourceBlockIndex + 1).Take(sourceBlockIndex - n.SourceBlockIndex - 1)
                    .Any(e => e is DocxPageBreakElement)))
            {
                sharesFooterContinuation = GetCurrentPlainFootnoteFooterFrame() is not null;
            }
            if (HasCurrentColumnContent() || sharesFooterContinuation)
            {
                foreach (InFlightRelatedStory inFlight in inFlightNotes.Values)
                {
                    if (inFlight.SourceBlockIndex != sourceBlockIndex)
                    {
                        continue;
                    }

                    registeringBlockRemainder += FootnoteRemainderHeight(inFlight, GetStoryTextLineBoxHeights(inFlight.StoryLayout), separatorMeasurerForNotes);
                }
            }

            if (GetCurrentPlainFootnoteFooterFrame() is { } frame &&
                TrySharedFootnoteFrameReserve(inFlightNotes.Values.Where(n =>
                    !HasCurrentColumnContent() && !sharesFooterContinuation || n.SourceBlockIndex != sourceBlockIndex),
                    frame with { Items = currentItems.ToArray() }, separatorMeasurerForNotes, cancellationToken, out double sharedRetained))
            {
                currentPageFootnoteReserveHeight = sharedRetained;
                return;
            }
            double retainedReserve = FootnoteRemainderTotal() - registeringBlockRemainder;
            if (useCompleteFootnoteReserve && HasCurrentColumnContent() &&
                TryCompleteFootnoteReserve(inFlightNotes.Values.Where(n => n.SourceBlockIndex != sourceBlockIndex), out double completeRetainedReserve))
            {
                retainedReserve = completeRetainedReserve;
            }
            currentPageFootnoteReserveHeight = sharesFooterContinuation
                ? Math.Max(0d, retainedReserve)
                : Math.Max(currentPageFootnoteReserveHeight, Math.Max(0d, retainedReserve));
        }

        void PlaceInFlightFootnotesOnCompletingPage(int projectedTemplatePageNumber,
            (int SectionEnd, DocxEffectiveSectionSettings Incoming)? ordinarySectionStart)
        {
            if (inFlightNotes.Count == 0)
            {
                return;
            }

            var blocksOnPage = new HashSet<int>();
            var pageSegments = new List<(DocxTextLineLayout Line, int RunIndex, int Start, int End)>();
            foreach (DocxLayoutItem item in currentItems)
            {
                foreach (DocxPageTextLineOwner owner in EnumerateTextLineOwners(item, null))
                {
                    DocxTextLineLayout line = owner.Line;
                    if (owner.SourceBlockIndex is { } blockIndex)
                    {
                        blocksOnPage.Add(blockIndex);
                    }

                    foreach (DocxTextSegmentLayout segment in line.Segments)
                    {
                        int start = Math.Max(0, segment.SourceTextOffsetInRun);
                        pageSegments.Add((line, segment.SourceTextRunIndex, start, start + segment.Text.Length));
                    }
                }
            }

            var pageFootnoteStories = new List<DocxReferencedRelatedStoryLayout>();
            foreach (int blockIndex in blocksOnPage.OrderBy(index => index))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (blockIndex < 0 || blockIndex >= document.BodyElements.Count)
                {
                    continue;
                }

                if (!locationsByBlock.TryGetValue(blockIndex, out List<DocxInlineReferenceLocation>? blockLocations))
                {
                    continue;
                }

                foreach (DocxInlineReferenceLocation location in blockLocations)
                {
                    DocxInlineReference reference = location.Reference;
                    if (reference.Kind != DocxRelatedStoryKind.Footnote || reference.Id is null)
                    {
                        continue;
                    }

                    var key = (reference.Kind, reference.Id);
                    if (placedStoryKeys.Contains(key))
                    {
                        continue;
                    }

                    if (location.Reference.SourceRunIndex < 0)
                    {
                        continue;
                    }

                    bool matched = false;
                    foreach ((DocxTextLineLayout segmentLine, int runIndex, int start, int end) in pageSegments)
                    {
                        if (runIndex == location.Reference.SourceRunIndex &&
                            start <= location.Reference.TextOffsetInRun &&
                            location.Reference.TextOffsetInRun < end &&
                            (segmentLine.SourceParagraph is null || ReferenceEquals(segmentLine.SourceParagraph, location.SourceParagraph)))
                        {
                            matched = true;
                            break;
                        }
                    }

                    if (!matched)
                    {
                        continue;
                    }

                    var storyByKey = GetFootnoteStoryLookup().Stories;
                    if (!storyByKey.TryGetValue(key, out DocxRelatedStoryLayout? storyLayout) ||
                        storyLayout.ContentHeight <= 0d || storyLayout.TextLines.Count == 0)
                    {
                        continue;
                    }

                    // The body reference is now placed. Measure counters and all
                    // inline content together before slicing the note; keep this
                    // page-bound result out of the shared width-only memo.
                    var referencePage = new DocxPageNumber(pages.Count, (long)projectedTemplatePageNumber - pages.Count + pageNumberOffset,
                        pages[^1].PageSettings.PageNumberFormat);
                    DocxRelatedStoryLayout boundLayout = BindRelatedStoryPage(storyLayout, FootnoteStoryLayoutWidth(page), referencePage);
                    if (!ReferenceEquals(boundLayout, storyLayout))
                    {
                        if (inFlightNotes.TryGetValue(key, out InFlightRelatedStory? pending) &&
                            pending.PlacedLineCount == 0 && !pending.SeparatorPlaced)
                            inFlightNotes[key] = new InFlightRelatedStory(boundLayout, pending.SeparatorLayout,
                                pending.ContinuationLayout, pending.SourceBlockIndex, pending.Location);
                        storyLayout = boundLayout;
                    }

                    pageFootnoteStories.Add(new DocxReferencedRelatedStoryLayout(location, storyLayout));
                }
            }

            var freshKeys = new HashSet<(DocxRelatedStoryKind Kind, string Id)>();
            foreach (DocxReferencedRelatedStoryLayout fresh in pageFootnoteStories)
            {
                if (fresh.Location.Reference.Id is not null)
                {
                    freshKeys.Add((fresh.Location.Reference.Kind, fresh.Location.Reference.Id));
                }
            }

            var continuedStories = new List<DocxReferencedRelatedStoryLayout>();
            foreach (InFlightRelatedStory inFlight in inFlightNotes.Values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (inFlight.RemainingLineCount <= 0 || inFlight.StoryLayout.TextLines.Count == 0)
                {
                    continue;
                }

                var continuedKey = (inFlight.Location.Reference.Kind, inFlight.Location.Reference.Id ?? string.Empty);
                if (freshKeys.Contains(continuedKey))
                {
                    continue;
                }

                if (!placedStoryKeys.Contains(continuedKey))
                {
                    continue;
                }

                DocxRelatedStoryLayout narrowedLayout = NarrowStoryTextLinesForOffset(inFlight.StoryLayout, inFlight.PlacedLineCount);
                continuedStories.Add(new DocxReferencedRelatedStoryLayout(inFlight.Location, narrowedLayout));
            }

            if (pageFootnoteStories.Count == 0 && continuedStories.Count == 0)
            {
                return;
            }

            DocxLayoutPage templatePage = pages[^1];
            int templatePageNumber = pages.Count;
            if (ordinarySectionStart is { } boundary && continuedStories.Count == 0 &&
                pageFootnoteStories is [var columnStory] && columnStory.Location.SourceBlockIndex >= currentSectionStartIndex &&
                columnStory.Location.SourceBlockIndex < boundary.SectionEnd && columnStory.Location.Reference.Id is { } columnNoteId)
            {
                var columnKey = (DocxRelatedStoryKind.Footnote, columnNoteId);
                if (inFlightNotes.TryGetValue(columnKey, out var flight) &&
                    flight is { PlacedLineCount: 0, SeparatorPlaced: false } &&
                    !inFlightNotes.Values.Any(n => !ReferenceEquals(n, flight) && n.RemainingLineCount > 0) &&
                    CanMeasureTwoColumnFootnote(templatePage, document, paragraphSpacingScale) &&
                    ChangesFootnoteGridToSingleColumn(boundary.Incoming))
                {
                    double width = templatePage.ColumnFrames[0].Width;
                    var layouts = GetRelatedStoryLayouts(width);
                    var narrow = layouts.FirstOrDefault(l => ReferenceEquals(l.Story, flight.StoryLayout.Story));
                    if (narrow is not null)
                    {
                        var bound = BindRelatedStoryPage(narrow, width, templatePage.GetPageNumber(projectedTemplatePageNumber));
                        var head = FindSpecialRelatedStoryLayout(layouts, DocxRelatedStoryKind.Footnote, DocxRelatedStoryType.Separator);
                        var continuation = FindSpecialRelatedStoryLayout(layouts, DocxRelatedStoryKind.Footnote, DocxRelatedStoryType.ContinuationSeparator);
                        var notice = FindPlainFootnoteContinuationNotice(layouts, document);
                        double nextPageTop = Math.Min(templatePage.Height - templatePage.MarginTop,
                            ResolveHeaderKeepOut(templatePage, templatePageNumber + 1, templatePageNumber + 1));
                        if (head is not null && continuation is not null &&
                            TryPlanTwoColumnFootnote(templatePage, new InFlightRelatedStory(bound, head, continuation,
                                flight.SourceBlockIndex, flight.Location), notice, nextPageTop, separatorMeasurerForNotes,
                                cancellationToken) is { } measured)
                        {
                            pages[^1] = templatePage with
                            {
                                PlacedRelatedStories = PlaceTwoColumnFootnote(templatePage, templatePageNumber - 1,
                                    measured, separatorMeasurerForNotes, continuing: false)
                            };
                            measured.Owner.PlacedLineCount = measured.TailStart;
                            measured.Owner.SeparatorPlaced = true;
                            inFlightNotes[columnKey] = measured.Owner;
                            placedStoryKeys.Add(columnKey);
                            outgoingColumnNote = measured;
                            return;
                        }
                    }
                }
            }

            var sharedBatch = new List<DocxReferencedRelatedStoryLayout>(continuedStories.Count + pageFootnoteStories.Count);
            sharedBatch.AddRange(continuedStories);
            sharedBatch.AddRange(pageFootnoteStories);
            var sharedPlacedBefore = new Dictionary<(DocxRelatedStoryKind Kind, string Id), int>();
            foreach (DocxReferencedRelatedStoryLayout batched in sharedBatch)
            {
                if (batched.Location.Reference.Id is not null)
                {
                    var batchedKey = (batched.Location.Reference.Kind, batched.Location.Reference.Id);
                    if (inFlightNotes.TryGetValue(batchedKey, out InFlightRelatedStory? batchedFlight))
                    {
                        sharedPlacedBefore[batchedKey] = batchedFlight.PlacedLineCount;
                    }
                }
            }

            var headScratchPages = new List<DocxLayoutPage> { templatePage };
            var (_, separatorLayout, continuationLayout, noticeLayout) = GetFootnoteStoryLookup();
            IDocxTextMeasurer? separatorMeasurer = unscaledTextMeasurer ?? textMeasurer;
            Func<DocxLayoutPage, int, int, double> availableFootnoteFrameBottom =
                (p, _, _) => ResolveNoteFooterKeepOut(p, projectedTemplatePageNumber, projectedTemplatePageNumber);
            Func<DocxLayoutPage, int, int, double>? footnoteFrameBottom =
                CanUsePlainFootnoteStaticFrame(document, templatePage, separatorMeasurer, paragraphSpacingScale, cancellationToken)
                    ? availableFootnoteFrameBottom : null;
            double? sourceSeparatorHeight = completeFootnoteAdmission?.SeparatorHeight;
            double? registeredTableSeparatorPitch = null;
            if (sourceSeparatorHeight is null && sharedBatch.Count != 0 && continuedStories.Count == 0 &&
                separatorLayout?.TextLines is [{ LineHeight: > 0d and var headHeight }])
            {
                var reservations = new Dictionary<DocxInlineReference, DocxFootnoteHeadReservation>(ReferenceEqualityComparer.Instance);
                foreach (var row in currentItems.OfType<DocxTableRowLayout>())
                foreach (var reservation in row.FootnoteReservations)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    reservations[reservation.Reference] = reservation;
                }
                if (reservations.TryGetValue(sharedBatch[0].Location.Reference, out var firstReservation) &&
                    (firstReservation.UsesRegisteredSeparatorPitch || firstReservation.SeparatorHeight == headHeight) &&
                    sharedBatch.All(story => reservations.TryGetValue(story.Location.Reference, out var reservation) &&
                        reservation.SeparatorHeight == firstReservation.SeparatorHeight &&
                        reservation.UsesRegisteredSeparatorPitch == firstReservation.UsesRegisteredSeparatorPitch))
                {
                    sourceSeparatorHeight = firstReservation.SeparatorHeight;
                    if (firstReservation.UsesRegisteredSeparatorPitch)
                        registeredTableSeparatorPitch = sourceSeparatorHeight;
                }
            }
            if (sourceSeparatorHeight is double separatorReserve)
            {
                double bottom = footnoteFrameBottom?.Invoke(templatePage, templatePageNumber, templatePageNumber) ?? templatePage.MarginBottom;
                FitCompleteFootnoteTrailingSpacing(sharedBatch, cursorY - Math.Max(0d, pendingSpacingAfter) - separatorReserve - bottom);
            }
            if (pageFootnoteStories.Count == 0 && templatePage.Items.Count == 0 &&
                !TryResolveOwnedInlineFootnoteTop(templatePage, sharedBatch, paragraphSpacingScale, null, out _))
            {
                DocxLayoutPage slicePage = headScratchPages[0];
                int slicePageIndex = 0;
                var slicePlacedStories = templatePage.PlacedRelatedStories.ToList();
                double sliceCursorTop = Math.Min(templatePage.Height - templatePage.MarginTop,
                    ResolveHeaderKeepOut(templatePage, projectedTemplatePageNumber, projectedTemplatePageNumber));
                foreach (DocxReferencedRelatedStoryLayout continuedStory in sharedBatch)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    slicePage = headScratchPages[slicePageIndex];
                    InFlightRelatedStory? continuedFlight = continuedStory.Location.Reference.Id is not null && inFlightNotes.TryGetValue((continuedStory.Location.Reference.Kind, continuedStory.Location.Reference.Id), out InFlightRelatedStory? continuedTracked) ? continuedTracked : null;
                    sliceCursorTop = PlaceContinuationSeparatorIfNeeded(headScratchPages, ref slicePageIndex, ref slicePage, ref slicePlacedStories, sliceCursorTop, continuedStory.Location.SourceBlockIndex, continuedStory.StoryLayout, 0, GetStoryTextLineBoxHeights(continuedStory.StoryLayout), continuationLayout, separatorMeasurer, paragraphSpacingScale, frameBottom: footnoteFrameBottom, hasPlacedSource: continuedFlight?.PlacedLineCount > 0);
                    PlaceRelatedStorySlices(headScratchPages, ref slicePageIndex, ref slicePage, ref slicePlacedStories, ref sliceCursorTop, continuedStory.StoryLayout, continuedStory.Location.SourceBlockIndex, insertContinuationAfterActivePage: true, continuationLayout, separatorMeasurer, paragraphSpacingScale, ResolveHeaderKeepOut, stopAfterCurrentPage: true, inFlight: continuedFlight,
                        frameBottom: footnoteFrameBottom);
                }
            }
            else
            {
                // The default separator path applies its own line charge.
                double? authoredSeparatorHeight = separatorLayout is not null ? sourceSeparatorHeight : null;
                PlaceFootnoteStories(
                    headScratchPages,
                    0,
                    templatePage,
                    sharedBatch,
                    separatorLayout,
                    continuationLayout,
                    separatorMeasurer,
                    paragraphSpacingScale,
                    ResolveHeaderKeepOut,
                    sharedSlicePlacement: true,
                    inFlightNotes: inFlightNotes,
                    pageNumberOverride: templatePageNumber,
                    pageCountOverride: templatePageNumber,
                    sharedContentTop: cursorY - Math.Max(0d, pendingSpacingAfter) -
                        (authoredSeparatorHeight ?? 0d), footerKeepOut: footnoteFrameBottom,
                        availableFooterKeepOut: availableFootnoteFrameBottom,
                    hasSourceOwnedReserve: authoredSeparatorHeight is not null,
                    cancellationToken: cancellationToken, footnoteNoticeLayout: noticeLayout,
                    registeredTableSeparatorPitch: registeredTableSeparatorPitch);
            }

            var harvestedStories = new List<DocxPlacedRelatedStoryLayout>();
            foreach (DocxPlacedRelatedStoryLayout placed in headScratchPages[0].PlacedRelatedStories)
            {
                harvestedStories.Add(placed);
            }

            if (harvestedStories.Count != 0)
            {
                pages[^1] = templatePage with { PlacedRelatedStories = harvestedStories.ToArray() };
            }

            if (ResolveFootnotePlacementFooter(templatePage, templatePageNumber, templatePageNumber,
                footnoteFrameBottom, availableFootnoteFrameBottom) is not null)
            {
                // The drain owns a rendered source reference even when its head
                // cannot fit this page. The postpass must not insert a second owner.
                foreach (var key in freshKeys) placedStoryKeys.Add(key);
            }
            foreach (KeyValuePair<(DocxRelatedStoryKind Kind, string Id), int> placedBefore in sharedPlacedBefore)
            {
                if (inFlightNotes.TryGetValue(placedBefore.Key, out InFlightRelatedStory? placedFlight) && placedFlight.PlacedLineCount > placedBefore.Value)
                {
                    placedStoryKeys.Add(placedBefore.Key);
                }
            }
        }

        bool HasOutgoingFootnoteContinuation(int sectionEndIndex)
        {
            bool found = false;
            foreach (InFlightRelatedStory note in inFlightNotes.Values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (note.RemainingLineCount <= 0 || note.Location.Reference.Id is not { } id ||
                    !placedStoryKeys.Contains((note.Location.Reference.Kind, id))) continue;
                // The shared drain operates on all placed remainders. Do not
                // transfer a different section's story to this page template.
                if (note.PlacedLineCount == 0 || note.SourceBlockIndex < currentSectionStartIndex ||
                    note.SourceBlockIndex >= sectionEndIndex) return false;
                found = true;
            }
            return found;
        }

        bool ChangesFootnoteGridToSingleColumn(DocxEffectiveSectionSettings incoming)
        {
            DocxLayoutPage outgoing = pages[^1];
            if (!ReferenceEquals(outgoing.SectionProperties, activeSectionSettings.SectionProperties) ||
                outgoing.ColumnFrames.Count != 2 || outgoing.PageSettings.FootnoteColumnCount is not (0 or 2) ||
                incoming.PageSettings.FootnoteColumnCount is not (0 or 1))
            {
                return false;
            }

            return ResolveSectionGeometry(document, incoming, reserveMarkupMargin, retuneReserveToPrintScale,
                reservePrintScale, pages.Count + 1).ColumnFrames.Count == 1;
        }

        void DrainRemainingInFlightFootnotes()
        {
            if (inFlightNotes.Count == 0 || pages.Count == 0)
            {
                return;
            }

            bool drainStarted = false;
            double ResolveDrainHeaderKeepOut(DocxLayoutPage page, int pageNumber, int pageCount)
            {
                // This is a real page in body placement, including when a
                // section boundary drains it before deciding parity.
                OoxConversionBudget.Current?.ThrowIfLayoutPagesExceedBudget(pageCount);
                return ResolveHeaderKeepOut(page, pageNumber, pageCount);
            }
            int tailPageIndex = pages.Count - 1;
            DocxLayoutPage tailPage = pages[^1];
            var tailPlacedStories = new List<DocxPlacedRelatedStoryLayout>();
            double tailCursorTop = 0d;
            if (outgoingColumnNote is { } measured)
            {
                cancellationToken.ThrowIfCancellationRequested();
                MoveToRelatedStoryContinuationPage(pages, ref tailPageIndex, ref tailPage, ref tailPlacedStories,
                    ref tailCursorTop, insertContinuationAfterActivePage: false, ResolveDrainHeaderKeepOut);
                pages[tailPageIndex] = tailPage with
                {
                    PlacedRelatedStories = PlaceTwoColumnFootnote(tailPage, tailPageIndex, measured,
                        separatorMeasurerForNotes, continuing: true)
                };
                measured.Owner.PlacedLineCount = measured.Owner.StoryLayout.TextLines.Count;
                outgoingColumnNote = null;
                return;
            }

            var ownedTail = inFlightNotes.Values.Where(note => note.RemainingLineCount > 0 &&
                note.Location.Reference.Id is { } id && placedStoryKeys.Contains((note.Location.Reference.Kind, id))).ToArray();
            if (tailPage.ColumnFrames.Count <= 1 && ownedTail.Length != 0 &&
                ownedTail.All(note => HasOwnedInlineNoteFlowStory(note.StoryLayout) ||
                    HasParagraphNoteFlowStory(note.StoryLayout, cancellationToken)))
            {
                // Dedicated continuations are footnote containers too. Reuse
                // the same bottom-anchored batch and source paragraph slicing.
                while (ownedTail.Any(note => note.RemainingLineCount > 0))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    MoveToRelatedStoryContinuationPage(pages, ref tailPageIndex, ref tailPage, ref tailPlacedStories,
                        ref tailCursorTop, insertContinuationAfterActivePage: false, ResolveDrainHeaderKeepOut);
                    drainStarted = true;
                    var pending = ownedTail.Where(note => note.RemainingLineCount > 0).ToArray();
                    long remaining = pending.Sum(note => (long)note.RemainingLineCount);
                    var stories = pending.Select(note => new DocxReferencedRelatedStoryLayout(note.Location,
                        NarrowStoryTextLinesForOffset(note.StoryLayout, note.PlacedLineCount))).ToArray();
                    bool qualifiedTypography = pending.All(note => HasOwnedInlineNoteFlowStory(note.StoryLayout)) ||
                        CanUsePlainFootnoteStaticFrame(document, tailPage, separatorMeasurerForNotes,
                            paragraphSpacingScale, cancellationToken);
                    PlaceFootnoteStories(pages, tailPageIndex, tailPage, stories, pending[0].SeparatorLayout,
                        pending[0].ContinuationLayout, separatorMeasurerForNotes, paragraphSpacingScale, ResolveDrainHeaderKeepOut,
                        sharedSlicePlacement: true, inFlightNotes: inFlightNotes,
                        footerKeepOut: qualifiedTypography ? ResolveNoteFooterKeepOut : null,
                        availableFooterKeepOut: ResolveNoteFooterKeepOut, cancellationToken: cancellationToken);
                    tailPage = pages[tailPageIndex];
                    tailPlacedStories = tailPage.PlacedRelatedStories.ToList();
                    // An unusable static frame retains the existing progress
                    // fallback instead of retrying an empty page indefinitely.
                    if (pending.Sum(note => (long)note.RemainingLineCount) == remaining) break;
                }
                if (ownedTail.All(note => note.RemainingLineCount <= 0)) return;
            }
            foreach (InFlightRelatedStory inFlight in inFlightNotes.Values)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (inFlight.RemainingLineCount <= 0 || inFlight.StoryLayout.TextLines.Count == 0)
                {
                    continue;
                }

                if (inFlight.Location.Reference.Id is null || !placedStoryKeys.Contains((inFlight.Location.Reference.Kind, inFlight.Location.Reference.Id)))
                {
                    continue;
                }

                if (!drainStarted)
                {
                    drainStarted = true;
                    MoveToRelatedStoryContinuationPage(pages, ref tailPageIndex, ref tailPage, ref tailPlacedStories, ref tailCursorTop, insertContinuationAfterActivePage: false, ResolveDrainHeaderKeepOut);
                }

                DocxRelatedStoryLayout narrowedLayout = NarrowStoryTextLinesForOffset(inFlight.StoryLayout, inFlight.PlacedLineCount);
                double[] narrowedLineBoxes = GetStoryTextLineBoxHeights(narrowedLayout);
                Func<DocxLayoutPage, int, int, double>? qualifiedTailFrameBottom =
                    CanUsePlainFootnoteStaticFrame(document, tailPage, separatorMeasurerForNotes, paragraphSpacingScale, cancellationToken)
                        ? ResolveFooterKeepOut : null;
                var tailFrameBottom = ResolveFootnotePlacementFooter(tailPage, tailPageIndex + 1, pages.Count,
                    qualifiedTailFrameBottom, ResolveNoteFooterKeepOut);
                tailCursorTop = PlaceContinuationSeparatorIfNeeded(pages, ref tailPageIndex, ref tailPage, ref tailPlacedStories, tailCursorTop, inFlight.SourceBlockIndex, narrowedLayout, 0, narrowedLineBoxes, inFlight.ContinuationLayout, separatorMeasurerForNotes, paragraphSpacingScale, frameBottom: tailFrameBottom, hasPlacedSource: inFlight.PlacedLineCount > 0);
                PlaceRelatedStorySlices(pages, ref tailPageIndex, ref tailPage, ref tailPlacedStories, ref tailCursorTop, narrowedLayout, inFlight.SourceBlockIndex, insertContinuationAfterActivePage: true, inFlight.ContinuationLayout, separatorMeasurerForNotes, paragraphSpacingScale, ResolveDrainHeaderKeepOut, stopAfterCurrentPage: false, inFlight: inFlight, frameBottom: tailFrameBottom, usesPlainFootnoteFrame: qualifiedTailFrameBottom is not null);
            }
        }

        bool TryAdvanceColumnForLegacyFrame(int sourceBlockIndex, DocxParagraph paragraph, double beforeSpacing)
        {
            if (columnLegacyFrames is null || !columnLegacyFrames.TryGetValue(sourceBlockIndex, out var drawing) ||
                !HasCurrentColumnContent() || continuousColumnBand is not null || balancedColumnPlan is not null ||
                paragraphSpacingScale != 1d || hasNormalNotes || HasStaticSectionContent(page.PageSettings) ||
                activeColumnIndex + 1 >= page.ColumnFrames.Count || !DocxPlainBodyFrame.IsPlainParagraph(paragraph) ||
                paragraph.PageBreakBefore || paragraph.KeepRules is { KeepLines: true } or { KeepNext: true } ||
                ReadEmuPoints(drawing.ExtentCxValue) is not double width ||
                ReadEmuPoints(drawing.ExtentCyValue) is not double height ||
                ReadEmuPoints(drawing.VerticalOffsetValue) is not double offset ||
                ReadEmuPoints(drawing.DistanceTopValue) > offset ||
                ReadEmuPoints(drawing.DistanceLeftValue) != 0d)
                return false;

            double required = offset + height + (ReadEmuPoints(drawing.DistanceBottomValue) ?? 0d);
            double frameBottom = CurrentParagraphFrameBottom();
            if (FitsLineAdvance(required, cursorY - beforeSpacing - frameBottom)) return false;

            var next = page.ColumnFrames[activeColumnIndex + 1];
            double clearWidth = next.Width - width - (ReadEmuPoints(drawing.DistanceRightValue) ?? 0d);
            double top = page.Height - page.MarginTop;
            double nextBefore = ResolveParagraphSpacingProfile(null, paragraph, 0d, paragraphSpacingScale).AppliedBeforeSpacing;
            if (clearWidth <= 0d || !FitsLineAdvance(required, top - nextBefore - frameBottom)) return false;

            // Reserve the fixed frame with its owner before any of the latter's
            // lines are wrapped. Both passes then bind the same column.
            AdvanceColumnOrPage();
            return true;
        }

        bool AdvanceForLegacyPictureCaptionFrame(int sourceBlockIndex, DocxParagraph follower, double beforeSpacing)
        {
            if (legacyPictureCaptionFrames is null || !legacyPictureCaptionFrames.TryGetValue(sourceBlockIndex, out var drawing) ||
                textMeasurer is null || paragraphSpacingScale != 1d || page.ColumnFrames.Count != 1 ||
                continuousColumnBand is not null || balancedColumnPlan is not null || hasNormalNotes ||
                HasStaticSectionContent(page.PageSettings) || !DocxPlainBodyFrame.IsPlainParagraph(follower) ||
                follower is not { PageBreakBefore: false, KeepRules.KeepLines: not true, KeepRules.KeepNext: not true } ||
                beforeSpacing != 0d || follower.SpacingBeforePoints != 0d ||
                ReadEmuPoints(drawing.ExtentCxValue) is not (> 0d and double frameWidth) || frameWidth >= width)
                return false;

            var source = new DocxRelatedStory(DocxRelatedStoryKind.TextBox, "floating-drawing", null,
                drawing.TextBoxBodyElements, null);
            var story = CreateTextBoxStoryLayout(source, frameWidth, textMeasurer, defaultTabStopPoints, paragraphSpacingScale,
                pageNumber: null, pageCount: null, cancellationToken, mathEquations: null);
            if (story is not { HasResolvedCounterInputs: true, ContentHeight: > 0d, InlineImages: [var picture] } ||
                picture.Width != picture.Image.WidthPoints || picture.Height != picture.Image.HeightPoints ||
                picture.ClipBounds is not null || picture.X < 0d || picture.X + picture.Width > frameWidth ||
                picture.Y < -story.ContentHeight || picture.Y + picture.Height > .000001d)
                return false;

            double bottom = CurrentParagraphFrameBottom();
            bool advance = !FitsLineAdvance(story.ContentHeight, cursorY - bottom);
            if (advance && !CanRehomeOwnWrapRectangle(story.ContentHeight, bottom)) return false;
            if (advance) AdvanceColumnOrPage();

            // The first body line after the frame supplies its source anchor.
            // Keep the frame's measured story with that page through wrapping.
            (measuredLegacyPictureFrames ??= new(ReferenceEqualityComparer.Instance))
                [drawing] = (pages.Count, story);
            return advance;
        }

        void AdvanceColumnOrPage(int? nextColumn = null, double paragraphBefore = 0d)
        {
            int targetColumn = nextColumn ?? activeColumnIndex + 1;
            if (targetColumn < (continuousColumnBand?.Columns.Count ?? page.ColumnFrames.Count))
            {
                if (balancedColumnPlan is not null && activeColumnIndex == 0)
                    firstBalancedColumnBottom = cursorY - pendingSpacingAfter;
                activeColumnIndex = targetColumn;
                ApplyActiveColumnFrame();
                cursorY = continuousColumnBand?.Top ?? ResolvePageStartCursor();
                if (continuousColumnBand?.IsSequentialBeforeNextPage == true) cursorY -= paragraphBefore;
                pendingSpacingAfter = 0d;
                previousParagraph = null;
                firstBodyLineBaselineOffset = null;
                activeColumnHasContent = false;
                currentPageFootnoteReserveHeight = FootnoteRemainderTotal();
                return;
            }

            FinishPage();
        }

        void BindSectionPageStart(bool applyPageNumberStart)
        {
            sectionFirstPageNumber = ProjectCurrentPageNumber();
            if (applyPageNumberStart && activeSectionSettings.PageSettings.PageNumberStart is { } start)
                pageNumberOffset = start - sectionFirstPageNumber;
        }

        void ApplySectionAfterBreak(DocxEffectiveSectionSettings section, bool applyPageNumberStart)
        {
            activeSectionSettings = section;
            BindSectionPageStart(applyPageNumberStart);
            ResolveActiveSectionPage();
            activeColumnIndex = 0;
            ApplyActiveColumnFrame();
            activeColumnHasContent = false;
            if (!HasPageContent())
            {
                cursorY = ResolvePageStartCursor();
            }
        }

        bool HasPageContent() => currentItems.Count > 0;
        bool HasCurrentColumnContent() => activeColumnHasContent;

        bool HasCompatibleColumnBandFrame(DocxPageGeometry incoming) =>
            hasSourceSectionStarts && HasPageContent() && paragraphSpacingScale == 1d &&
            page.ColumnFrames.Count == 1 && incoming.ColumnFrames.Count > 1 &&
            HasMatchingSectionPageBox(page, incoming) && incoming.PageSettings.PageNumberStart is null &&
            page.PageSettings.PageNumberFormat == incoming.PageSettings.PageNumberFormat;

        bool CanStartColumnBand(DocxPageGeometry incoming) =>
            useSourceSectionStarts && HasCompatibleColumnBandFrame(incoming) && !HasStaticSectionContent(page.PageSettings) &&
            !HasStaticSectionContent(incoming.PageSettings);

        bool CanOpenTerminalBandBeforePositionedHeader(DocxPageGeometry incoming, int firstSourceBlockIndex)
        {
            if (!usePositionedStaticTables || !useSourceSectionStarts || !HasCompatibleColumnBandFrame(incoming) ||
                ResolveBodyWrapBands() is not null) return false;

            int current = ProjectCurrentPageNumber();
            var next = CreatePageFrame([], owner: incoming) with { SectionFirstPageNumber = current };
            return MeasurePositionedStoryForPage(next, current + 1, header: true) is not null &&
                CanStreamPlainColumnSections(firstSourceBlockIndex, document.BodyElements.Count);
        }

        bool CanStartSequentialColumnBand(DocxPageGeometry incoming, int firstSourceBlockIndex, out bool streamsTerminalText)
        {
            streamsTerminalText = false;
            if (incoming.ColumnFrames is not [var left, var right] || left.Width != right.Width ||
                ResolveBodyWrapBands() is not null || firstSourceBlockIndex >= document.BodyElements.Count)
                return false;

            // Terminal text and text before a next-page section can use the
            // current sheet's remaining depth, then continue on fresh columns.
            for (int index = firstSourceBlockIndex; index < document.BodyElements.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var block = document.BodyElements[index];
                if (block is DocxSectionBreakElement { Revisions.Count: 0 })
                    return index > firstSourceBlockIndex && ResolveFollowingSectionSettings(index) is
                        { SectionProperties.BreakTypeValue: null or "nextPage" };
                if (!IsMeasuredColumnParagraph(block, allowKeeps: true)) return false;
            }
            // A shorter terminal section can require balancing on this sheet.
            // Stream only when the line boxes alone exceed both live columns.
            if (textMeasurer is null) return false;
            _ = MeasureBalancedColumnPlan(document.BodyElements, firstSourceBlockIndex, document.BodyElements.Count,
                left.Width, cursorY - pendingSpacingAfter - CurrentParagraphFrameBottom(), textMeasurer,
                defaultTabStopPoints, CurrentPageNumber(), document.Settings.CompatibilityMode == 15,
                cancellationToken, null, out streamsTerminalText);
            return streamsTerminalText;
        }

        bool ContinuousOpeningCannotFit(int firstBlock)
        {
            if (paragraphSpacingScale != 1d || hasNormalNotes || ResolveBodyWrapBands() is not null)
                return false;

            double available = cursorY - CurrentParagraphFrameBottom();
            if (openingColumnLegacyFrames?.GetValueOrDefault(firstBlock) is { } frame &&
                ReadEmuPoints(frame.ExtentCyValue) is > 0d and double height &&
                ReadEmuPoints(frame.VerticalOffsetValue) is >= 0d and double offset)
                return !FitsLineAdvance(height + offset, available);

            if (document.BodyElements[firstBlock] is not DocxParagraphElement
                { Revisions.Count: 0, Paragraph: { LineSpacingPoints: > 0d and double lineHeight,
                    KeepRules.KeepLines: true } paragraph } ||
                !DocxPlainBodyFrame.HasFixedLineFlow(paragraph) || !DocxPlainBodyFrame.IsPlainParagraph(paragraph))
                return false;

            // Hard line breaks and exact leading prove a lower bound before
            // wrapping. Font substitution cannot shorten the kept paragraph.
            double required = lineHeight;
            foreach (var run in paragraph.Runs)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!run.EffectiveProperties.Hidden)
                    required += run.Text.AsSpan().Count('\n') * lineHeight;
            }
            return !FitsLineAdvance(required, available);
        }

        bool CanStartTerminalColumnBand(DocxPageGeometry incoming, int firstSourceBlockIndex)
        {
            // Authored breaks assign every column in this terminal section.
            // Automatic balancing and resuming a later section need more geometry.
            int remainingBreaks = incoming.ColumnFrames.Count - 1;
            for (int index = firstSourceBlockIndex; index < document.BodyElements.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                switch (document.BodyElements[index])
                {
                    case DocxManualBreakElement { SourceKind: DocxBreakSourceKind.RunBreak, Value: "column", BreakParagraph: null } columnBreak:
                        if (columnBreak.BreakCount > remainingBreaks) return false;
                        remainingBreaks -= columnBreak.BreakCount;
                        break;
                    case DocxParagraphElement paragraph when IsPlainColumnParagraph(paragraph) &&
                        DocxPlainBodyFrame.HasPlainTextContent(paragraph.Paragraph):
                        break;
                    default:
                        return false;
                }
            }

            return remainingBreaks == 0;
        }

        DocxTextLineLayout? FindInklessSectionCarrier(int boundaryIndex)
        {
            if (currentItems.Count < 2 || currentItems[^2] is not DocxTextLineLayout outgoing ||
                !DocxInlineLineGeometry.HasTextOrMath(outgoing) ||
                currentItems[^1] is not DocxTextLineLayout
                {
                    SourceBlockIndex: int carrierIndex, IsFirstParagraphLine: true,
                    AppliedBeforeSpacing: 0d, ParagraphAfterSpacing: 0d, LineHeight: > 0d,
                    SourceParagraph:
                    {
                        Shading: null, Revisions.Count: 0, PropertyRevision: null, ListLabel: null,
                        BookmarkAnchors.Count: 0, CommentRanges.Count: 0, InlineReferences.Count: 0, DrawingOwners.Count: 0
                    }
                } carrier ||
                carrierIndex != boundaryIndex - 1 || DocxInlineLineGeometry.HasTextOrMath(carrier))
                return null;

            return carrier;
        }

        DocxTextLineLayout? FindBareSectionCarrierOnManualPage(DocxSectionBreakElement sectionBreak, int boundaryIndex) =>
            sectionBreak.HasBareParagraphMark && boundaryIndex >= 2 &&
            document.BodyElements[boundaryIndex - 2] is DocxPageBreakElement { SourceKind: DocxBreakSourceKind.RunBreak } &&
            currentItems is [DocxTextLineLayout
            {
                Text: "" or " ", SourceBlockIndex: int sourceBlock,
                SourceParagraph: { BookmarkAnchors.Count: 0, CommentRanges.Count: 0, Shading: null }
            } carrier] && sourceBlock == boundaryIndex - 1 ? carrier : null;

        double? FindBareSectionCarrierHeight(DocxSectionBreakElement sectionBreak, int boundaryIndex) =>
            sectionBreak.HasBareParagraphMark && FindInklessSectionCarrier(boundaryIndex) is
                { Text: "" or " ", EmitsTerminalParagraphMark: false, LineHeight: double height } ? height : null;

        DocxBalancedColumnPlan? PlanTerminalColumnPrefixBeforeKeptBreak(DocxSectionBreakElement sectionBreak,
            DocxPageGeometry incoming, int start, out double? replacesCarrierAt)
        {
            replacesCarrierAt = null;
            if (!useSourceSectionStarts || textMeasurer is null || hasNormalNotes || usePositionedStaticTables ||
                paragraphSpacingScale != 1d || page.ColumnFrames.Count != 1 ||
                !HasMatchingSectionPageBox(page, incoming) ||
                !HasMatchingStaticDistances(page.PageSettings, incoming.PageSettings) ||
                page.PageSettings.PageNumberFormat != incoming.PageSettings.PageNumberFormat ||
                incoming.PageSettings.PageNumberStart is { } restart && restart != CurrentPageNumber().Displayed ||
                incoming.ColumnFrames is not [var left, var right] || left.Width != right.Width ||
                ResolveBodyWrapBands() is not null || !sectionBreak.HasPropertyOnlyParagraphCarrier ||
                FindInklessSectionCarrier(start - 1) is not
                    { LineHeightSource: DocxLineHeightSource.ExactLineSpacing, LineHeight: double carrierHeight })
                return null;

            int end = start;
            while (end < document.BodyElements.Count && IsMeasuredColumnParagraph(document.BodyElements[end]))
            {
                cancellationToken.ThrowIfCancellationRequested();
                end++;
            }

            // The outgoing sheet must actually admit the prefix. The authored
            // column break then owns the next frame and the usual KeepLines
            // admission can defer that whole paragraph to the fresh sheet.
            if (end == start || end + 1 >= document.BodyElements.Count ||
                document.BodyElements[end] is not DocxManualBreakElement
                    { SourceKind: DocxBreakSourceKind.RunBreak, Value: "column", BreakCount: 1, Revisions.Count: 0,
                        BreakParagraph: null, OutgoingEmptyLine: null } ||
                document.BodyElements[end + 1] is not DocxParagraphElement
                    { Paragraph: { KeepRules.KeepLines: true, KeepRules.KeepNext: not true } kept } ||
                !IsMeasuredColumnParagraph(document.BodyElements[end + 1], allowKeeps: true))
                return null;
            for (int index = end + 2; index < document.BodyElements.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsMeasuredColumnParagraph(document.BodyElements[index])) return null;
            }

            // The inkless section mark and the first visible incoming line
            // share the final outgoing slot in this admitted composition.
            double prefixTop = cursorY + carrierHeight;
            double remaining = prefixTop - CurrentParagraphFrameBottom();
            int number = ProjectCurrentPageNumber();
            var fresh = CreatePageFrame([], owner: incoming) with { SectionFirstPageNumber = number };
            double freshHeight = incoming.Height - incoming.MarginTop - incoming.MarginBottom -
                ResolveStaticDisplacement(fresh, number + 1, header: true) -
                ResolveStaticDisplacement(fresh, number + 1, header: false);
            double keptBefore = ResolveParagraphSpacingProfile(null, kept, 0d, 1d).AppliedBeforeSpacing;
            double keptHeight = keptBefore + EstimateKeepChainHeight(document.BodyElements, [end + 1], kept,
                right.Width, textMeasurer, defaultTabStopPoints, CurrentPageNumber(), 1d, scaleExactBodyAdvances: false,
                remaining, freshHeight, allowAutomaticMinimumGridPlacement: false, cancellationToken, false, out _,
                physicalPageWidth: incoming.Width);
            if (FitsLineAdvance(keptHeight, remaining) || !FitsLineAdvance(keptHeight, freshHeight))
                return null;

            var plan = MeasureBalancedColumnPlan(document.BodyElements, start, end, left.Width, remaining, textMeasurer,
                defaultTabStopPoints, CurrentPageNumber(), document.Settings.CompatibilityMode == 15, cancellationToken,
                null, out _, keepFirstColumn: true);
            if (plan is not null) replacesCarrierAt = prefixTop;
            return plan;
        }

        DocxBalancedColumnPlan? PlanTerminalWrappedColumnBand(DocxPageGeometry incoming, int start, double top)
        {
            if (textMeasurer is null || hasNormalNotes || !HasCompatibleColumnBandFrame(incoming) ||
                HasStaticSectionContent(page.PageSettings) || HasStaticSectionContent(incoming.PageSettings) ||
                incoming.ColumnFrames is not [var left, var right] || left.Width != right.Width ||
                paragraphWraps?.GetValueOrDefault(start) is not
                    [{ Drawing.IsColumnOpeningWrapRectangle: true, AnchorPageIndex: int measuredPage,
                        WrapExclusionHeight: double height } box] ||
                previousStaticLayout is null ||
                !incoming.ColumnFrames.SequenceEqual(previousStaticLayout.Pages[measuredPage].ResolveSourceColumnFrames(start)) ||
                currentItems[^1] is not DocxTextLineLayout outgoing ||
                !PlainLineInkClearsRectangle(outgoing, top, above: true))
                return null;

            double bottom = CurrentFrameBottom();
            if (ResolveBodyWrapBands() is { } bands &&
                (bands.Vertical?.Any(band => band.Bottom < top && band.Top > bottom) == true ||
                 bands.Side?.Any(band => band.Bottom < top && band.Top > bottom) == true))
                return null;

            foreach (var drawing in document.FloatingDrawings)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (drawing != box.Drawing && (drawing.LayoutBlockIndex ?? drawing.SourceBlockIndex) is int owner && owner >= start)
                    return null;
            }

            // This terminal band stays in the first column only if its complete
            // measured text and the owner's actual wrap height fit that frame.
            var plan = MeasureBalancedColumnPlan(document.BodyElements, start, document.BodyElements.Count, left.Width,
                top - bottom, textMeasurer, defaultTabStopPoints, CurrentPageNumber(),
                document.Settings.CompatibilityMode == 15, cancellationToken, null, out _,
                consumedBefore: height, keepFirstColumn: true);
            if (plan is not null)
                terminalWrappedBand = (box.Drawing, start, ProjectCurrentPageNumber() - 1, top, plan);
            return plan;
        }

        DocxBalancedColumnPlan? PlanTerminalFootnoteColumnBand(DocxPageGeometry incoming, int start, double top)
        {
            if (textMeasurer is null || ResolveBodyWrapBands() is not null ||
                incoming.ColumnFrames is not [var left, var right] || left.Width != right.Width ||
                page.PageSettings.FootnoteColumnCount is not (0 or 1) ||
                incoming.PageSettings.FootnoteColumnCount is not (0 or 1) ||
                !page.PageSettings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom ||
                !incoming.PageSettings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom ||
                !document.Settings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom)
                return null;

            var pendingNotes = inFlightNotes.Values.Where(note => note.RemainingLineCount > 0).ToList();
            int retainedCount = pendingNotes.Count;
            int? breakIndex = null;
            var (stories, separator, continuation, _) = GetFootnoteStoryLookup();
            var newNoteKeys = new HashSet<(DocxRelatedStoryKind, string)>();
            for (int index = start; index < document.BodyElements.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (document.BodyElements[index] is DocxManualBreakElement { SourceKind: DocxBreakSourceKind.RunBreak,
                        Value: "column", BreakCount: 1, BreakParagraph: null, Revisions.Count: 0 } &&
                    breakIndex is null && index > start && index + 1 < document.BodyElements.Count)
                {
                    breakIndex = index;
                    continue;
                }

                if (document.BodyElements[index] is not DocxParagraphElement { Paragraph: var paragraph } element ||
                    !IsMeasuredColumnParagraph(element, allowFootnotes: true) || !DocxPlainBodyFrame.HasPlainTextContent(paragraph))
                    return null;
                if (paragraph.InlineReferences.Count == 0) continue;
                if (!locationsByBlock.TryGetValue(index, out var references) ||
                    references.Count != paragraph.InlineReferences.Count) return null;
                foreach (var location in references)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var reference = location.Reference;
                    if (!ReferenceEquals(location.SourceParagraph, paragraph) || reference.SourceRunIndex < 0 ||
                        reference.Kind != DocxRelatedStoryKind.Footnote || reference.Id is not { } id) return null;
                    var key = (reference.Kind, id);
                    if (placedStoryKeys.Contains(key) || inFlightNotes.ContainsKey(key) || !newNoteKeys.Add(key) ||
                        !stories.TryGetValue(key, out var story)) return null;
                    pendingNotes.Add(new InFlightRelatedStory(story, separator, continuation, index, location));
                }
            }

            // The body band belongs to the incoming section. Its complete
            // page-bottom notes still use the full width of the open sheet.
            if (breakIndex is null || pendingNotes.Count == retainedCount ||
                !TryCompleteFootnoteReserve(pendingNotes, out double reserve)) return null;
            double legacyReserve = 0d;
            foreach (var note in pendingNotes)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!HasPlainNoteFlowStory(note.StoryLayout)) return null;
                legacyReserve += FootnoteRemainderHeight(note, GetStoryTextLineBoxHeights(note.StoryLayout), separatorMeasurerForNotes);
            }
            double bottom = FrameBottom(Math.Max(currentPageFootnoteReserveHeight, Math.Max(reserve, legacyReserve)));
            return MeasureBalancedColumnPlan(document.BodyElements, start, document.BodyElements.Count, left.Width,
                top - bottom, textMeasurer, defaultTabStopPoints, CurrentPageNumber(),
                document.Settings.CompatibilityMode == 15, cancellationToken, breakIndex, out _, terminalFootnoteBand: true);
        }

        DocxBalancedColumnPlan? PlanBalancedColumnBand(DocxPageGeometry incoming, int firstSourceBlockIndex, double top,
            out int? streamedEnd)
        {
            streamedEnd = null;
            if (document.Settings.NoColumnBalance || textMeasurer is null || ResolveBodyWrapBands() is not null ||
                incoming.ColumnFrames is not [var left, var right] || left.Width != right.Width ||
                FindContinuousColumnEnd(firstSourceBlockIndex) is not { } closing ||
                !ResolveBalancedColumnClose(closing.Following, keepsStaticStories: false).IsSupported)
                return null;

            double available = top - CurrentFrameBottom();
            var plan = MeasureBalancedColumnPlan(document.BodyElements, firstSourceBlockIndex, closing.End, left.Width,
                available, textMeasurer, defaultTabStopPoints, CurrentPageNumber(),
                document.Settings.CompatibilityMode == 15, cancellationToken, closing.ExplicitBreak, out bool exceedsCapacity);
            if (exceedsCapacity && closing.ExplicitBreak is null && !hasFloatingDrawings &&
                document.Settings.MirrorMargins != true && CanStreamPlainColumnSections(firstSourceBlockIndex, closing.End))
                streamedEnd = closing.End;
            return plan;
        }

        DocxBalancedColumnPlan? PlanHiddenAnchorColumnBand(DocxPageGeometry incoming, int firstSourceBlockIndex, double top)
        {
            if (hiddenBodyAnchorRectangles is null || hasNormalNotes || document.Settings.NoColumnBalance ||
                !HasCompatibleColumnBandFrame(incoming) || HasStaticSectionContent(page.PageSettings) ||
                HasStaticSectionContent(incoming.PageSettings) || ResolveBodyWrapBands() is not null ||
                textMeasurer is null || incoming.ColumnFrames is not [var left, var right] || left.Width != right.Width ||
                FindContinuousColumnEnd(firstSourceBlockIndex, beforeNextPage: true) is not { ExplicitBreak: int columnBreak } closing ||
                document.BodyElements[columnBreak] is not DocxManualBreakElement { OutgoingEmptyLine: not null } ||
                hiddenBodyAnchorRectangles.GetValueOrDefault(columnBreak - 1) is not { Revisions.Count: 0 } rectangle ||
                rectangle.EffectiveHorizontalRelativeFromValue != "column" ||
                ReadEmuPoints(rectangle.HorizontalOffsetValue) is not (>= 0d and double offset) ||
                ReadEmuPoints(rectangle.ExtentCxValue) is not (> 0d and double extent) ||
                ReadEmuPoints(rectangle.ExtentCyValue) is not (> 0d and double height) ||
                columnBreak <= firstSourceBlockIndex + 1 || offset + extent > left.Width)
                return null;

            double rectangleLeft = left.X + offset;
            foreach (DocxLayoutItem item in currentItems)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (item is not DocxTextLineLayout line) return null;
                if (line.X < rectangleLeft + extent && line.X + line.Width > rectangleLeft &&
                    !PlainLineInkClearsRectangle(line, top, above: true)) return null;
                if (line.SourceParagraph is not { DrawingOwners.Count: > 0 }) continue;
                if (line is not { OwnsHiddenAnchorRectangle: true, SourceBlockIndex: int block, FirstLineInsetPoints: double inset } ||
                    hiddenBodyAnchorRectangles.GetValueOrDefault(block) is not { } placedAbove ||
                    ReadEmuPoints(placedAbove.ExtentCyValue) is not (> 0d and double placedHeight) ||
                    line.BaselineY + inset - placedHeight < top)
                    return null;
            }

            for (int index = firstSourceBlockIndex; index < closing.End; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (index != columnBreak - 1 && document.BodyElements[index] is DocxParagraphElement
                    { Paragraph.DrawingOwners.Count: > 0 })
                    return null;
            }

            // Budget the existing empty slot in the fit. An admitted no-wrap
            // rectangle can suppress that slot when its outgoing frame is live.
            return MeasureBalancedColumnPlan(document.BodyElements, firstSourceBlockIndex, closing.End, left.Width,
                top - CurrentFrameBottom(), textMeasurer, defaultTabStopPoints, CurrentPageNumber(),
                document.Settings.CompatibilityMode == 15, cancellationToken, columnBreak, out _,
                outgoingHiddenAnchorHeight: height);
        }

        (int End, DocxEffectiveSectionSettings Following, int? ExplicitBreak)? FindContinuousColumnEnd(int start, bool beforeNextPage = false)
        {
            int? explicitBreakIndex = null;
            for (int end = start; end < document.BodyElements.Count; end++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var block = document.BodyElements[end];
                if (block is DocxParagraphElement) continue;
                if (block is DocxManualBreakElement { SourceKind: DocxBreakSourceKind.RunBreak, Value: "column",
                    BreakCount: 1, Revisions.Count: 0 } columnBreak && IsMeasuredColumnBreak(columnBreak) &&
                    explicitBreakIndex is null && end > start &&
                    end + 1 < document.BodyElements.Count && document.BodyElements[end + 1] is DocxParagraphElement)
                {
                    explicitBreakIndex = end;
                    continue;
                }
                if (block is not DocxSectionBreakElement { Revisions.Count: 0 } ||
                    ResolveFollowingSectionSettings(end) is not { } following ||
                    (beforeNextPage ? following.SectionProperties.BreakTypeValue is not (null or "nextPage")
                        : following.SectionProperties.BreakTypeValue != "continuous"))
                    return null;
                return (end, following, explicitBreakIndex);
            }
            return null;
        }

        bool CanKeepTerminalColumnMark(int boundaryIndex, DocxPageGeometry next) =>
            useSourceSectionStarts && paragraphSpacingScale == 1d && !hasNormalNotes && page.ColumnFrames.Count > 1 &&
            boundaryIndex == document.BodyElements.Count - 2 &&
            document.BodyElements[boundaryIndex] is DocxSectionBreakElement
                { Revisions.Count: 0, TypeValue: null or DocxSectionBreakType.NextPage or DocxSectionBreakType.Continuous } &&
            document.BodyElements[boundaryIndex + 1] is DocxParagraphElement
                { Paragraph: { Hyperlinks.Count: 0, BookmarkAnchors.Count: 0, DrawingOwners.Count: 0,
                    Shading: null, HasParagraphBorders: false, PropertyRevision: null } mark } terminal &&
            IsMeasuredColumnParagraph(terminal) && DocxInlineLineGeometry.HasOnlyUnpaintedSpaces(mark) &&
            next.PageSettings is { PageNumberStart: null, TitlePage: not true } &&
            page.PageSettings.PageNumberFormat == next.PageSettings.PageNumberFormat &&
            !HasStaticSectionContent(page.PageSettings) && !HasStaticSectionContent(next.PageSettings) &&
            HasMatchingSectionBodyFrames(page, next, document);

        (bool IsSupported, bool KeepsTerminalMark) ResolveBalancedColumnClose(DocxEffectiveSectionSettings following,
            bool keepsStaticStories, int? end = null)
        {
            var next = ResolveSectionGeometry(document, following, reserveMarkupMargin,
                retuneReserveToPrintScale, reservePrintScale, pages.Count + 1);
            if (end is int boundary && CanKeepTerminalColumnMark(boundary, next)) return (true, true);
            return (next.ColumnFrames.Count == 1 && HasMatchingSectionPageBox(page, next) &&
                next.PageSettings.PageNumberStart is null && page.PageSettings.PageNumberFormat == next.PageSettings.PageNumberFormat &&
                (keepsStaticStories ? HasMatchingStaticFrames(page.PageSettings, next.PageSettings,
                    CurrentPageNumber(), pageSectionFirstPageNumber) : !HasStaticSectionContent(next.PageSettings)), false);
        }

        bool CanStreamPlainColumnSections(int start, int end)
        {
            for (int index = start; index < document.BodyElements.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (index == end) continue;
                var element = document.BodyElements[index];
                // The following live full-width frame currently owns plain
                // paragraphs. Other owners keep their original page behavior.
                if (index > end && element is DocxSectionBreakElement) return true;
                if (!IsMeasuredColumnParagraph(element)) return false;
            }
            return true;
        }

        void TryBalanceStreamedColumnSuffix(int sourceBlockIndex, int lineIndex, DocxWrappedTextLine[] lines)
        {
            if (streamedColumnEnd is not { } end || sourceBlockIndex >= end || lastStreamBalancePage == pages.Count ||
                continuousColumnBand is not null || activeColumnIndex != 0 || HasPageContent() || ResolveBodyWrapBands() is not null ||
                page.ColumnFrames is not [var left, var right] || left.Width != right.Width || textMeasurer is null)
                return;

            lastStreamBalancePage = pages.Count;
            if (ResolveFollowingSectionSettings(end) is not { } following) return;
            var close = ResolveBalancedColumnClose(following, keepsStaticStories: true, end);
            if (!close.IsSupported) return;

            double top = ResolvePageStartCursor();
            // The body loop already wrapped the current paragraph and applied any
            // before-spacing. The new sheet owns only the still unconsumed lines.
            var plan = MeasureBalancedColumnPlan(document.BodyElements, sourceBlockIndex, end, left.Width,
                top - CurrentFrameBottom(), textMeasurer, defaultTabStopPoints, CurrentPageNumber(),
                document.Settings.CompatibilityMode == 15, cancellationToken, null, out _, lines, lineIndex, top - cursorY,
                closesWithTerminalMark: close.KeepsTerminalMark);
            if (plan is null) return;

            balancedColumnPlan = plan;
            continuousColumnBand = new(sourceBlockIndex, top, page.ColumnFrames, end);
        }

        DocxEffectiveSectionSettings? ResolveFollowingSectionSettings(int sectionBreakIndex) =>
            document.FinalSectionBreak is not null &&
            document.BodyElements.Skip(sectionBreakIndex + 1).Any(e => e is not DocxSectionBreakElement)
                ? FindSectionSettingsAtOrAfter(document.BodyElements, sectionBreakIndex + 1, sectionSettingsByElementIndex)
                    ?? finalSectionSettings
                : null;

        bool CanKeepOverflowingSectionCarrier(DocxParagraph paragraph, int paragraphIndex)
        {
            if (!HasCurrentColumnContent() || activeColumnIndex + 1 != page.ColumnFrames.Count ||
                paragraphIndex + 1 >= document.BodyElements.Count ||
                document.BodyElements[paragraphIndex + 1] is not DocxSectionBreakElement { HasPropertyOnlyParagraphCarrier: true } ||
                paragraph is not { ListLabel: null, Shading: null, PageBreakBefore: false, HasStyleSeparator: false,
                    Revisions.Count: 0, PropertyRevision: null, HasDeletedParagraphMark: false })
                return false;

            return ResolveFollowingSectionSettings(paragraphIndex + 1) is { } following &&
                DocxSectionBreakTypeExtensions.FromValue(following.SectionProperties.BreakTypeValue)
                    is null or DocxSectionBreakType.NextPage;
        }

        bool CanSaturateStackedContinuousSectionCarrier(DocxParagraph paragraph, int paragraphIndex, double lineHeight)
        {
            if (!HasCurrentColumnContent() || paragraphIndex < 2 || paragraphIndex + 1 >= document.BodyElements.Count ||
                document.BodyElements[paragraphIndex - 1] is not DocxSectionBreakElement
                    { HasBareParagraphMark: true, TypeValue: DocxSectionBreakType.Continuous } ||
                document.BodyElements[paragraphIndex + 1] is not DocxSectionBreakElement
                    { HasBareParagraphMark: true, TypeValue: DocxSectionBreakType.Continuous } section ||
                paragraph is not { ListLabel: null, Shading: null, PageBreakBefore: false, HasStyleSeparator: false,
                    Revisions.Count: 0, PropertyRevision: null, HasDeletedParagraphMark: false, BookmarkAnchors.Count: 0,
                    CommentRanges.Count: 0, InlineReferences.Count: 0, DrawingOwners.Count: 0 } ||
                paragraph.EffectiveProperties.KeepRules is { KeepLines: true } or { KeepNext: true } ||
                cursorY - lineHeight >= CurrentParagraphFrameBottom() || ResolveBodyWrapBands() is not null ||
                ResolveFollowingSectionSettings(paragraphIndex + 1) is not { } following ||
                DocxSectionBreakTypeExtensions.FromValue(following.SectionProperties.BreakTypeValue) != DocxSectionBreakType.Continuous)
                return false;

            DocxPageGeometry incoming = ResolveSectionGeometry(document, following, reserveMarkupMargin,
                retuneReserveToPrintScale, reservePrintScale, pages.Count + 1);
            return incoming.PageSettings.PageNumberStart is null &&
                incoming.PageSettings.PageNumberFormat == page.PageSettings.PageNumberFormat &&
                HasCompleteContinuousBodyFrame(section, following, incoming);
        }

        bool HasCurrentSectionFootnoteMarkers(int sectionEndIndex)
        {
            if (inFlightNotes.Count == 0 || FootnoteRemainderTotal() + FootnoteSeparatorGapPoints > cursorY - page.MarginBottom)
            {
                return false;
            }
            foreach ((int blockIndex, List<DocxInlineReferenceLocation> locations) in locationsByBlock)
            {
                if (blockIndex < currentSectionStartIndex || blockIndex >= sectionEndIndex) continue;
                foreach (DocxInlineReferenceLocation location in locations)
                {
                    DocxInlineReference reference = location.Reference;
                    if (reference.Kind != DocxRelatedStoryKind.Footnote || reference.Id is null ||
                        !inFlightNotes.TryGetValue((reference.Kind, reference.Id), out InFlightRelatedStory? note) ||
                        note.PlacedLineCount != 0 || note.RemainingLineCount <= 0)
                    {
                        continue;
                    }
                    foreach (DocxLayoutItem item in currentItems)
                    foreach (DocxPageTextLineOwner owner in EnumerateTextLineOwners(item, null))
                    {
                        if (owner.SourceBlockIndex != blockIndex ||
                            (owner.Line.SourceParagraph is not null && !ReferenceEquals(owner.Line.SourceParagraph, location.SourceParagraph))) continue;
                        foreach (DocxTextSegmentLayout segment in owner.Line.Segments)
                        {
                            int start = Math.Max(0, segment.SourceTextOffsetInRun);
                            if (segment.SourceTextRunIndex == reference.SourceRunIndex &&
                                start <= reference.TextOffsetInRun && reference.TextOffsetInRun < start + segment.Text.Length)
                            {
                                return true;
                            }
                        }
                    }
                }
            }
            return false;
        }

        // Admit a source keep-with-next group once, including when it starts on an
        // empty page. An oversized group may flow across pages; its suffixes must
        // not each request another fresh page. Keep-lines remains paragraph-owned.
        int keepChainEndIndex = -1;
        int groupedParagraphBorderEnd = -1;
        (DocxFloatingDrawing Drawing, int Follower, int Page)? keptFollowingWrap = null;

        DocxFloatingDrawingLayout? FindKeptFollowingRectangle(IReadOnlyList<int> chain)
        {
            if (!allowKeptFollowingWrap || paragraphWraps is null || chain.Count < 2 || chain[^1] - chain[0] + 1 != chain.Count ||
                paragraphWraps.GetValueOrDefault(chain[^2]) is not
                    [{ Drawing: { IsBodyFollowingWrapRectangle: true, EffectiveHorizontalRelativeFromValue: "column" },
                        WrapExclusionHeight: > 0d } rectangle] ||
                hasNormalNotes || paragraphSpacingScale != 1d || page.ColumnFrames.Count != 1)
                return null;
            foreach (int block in chain)
            {
                if (block != chain[^2] && paragraphWraps.ContainsKey(block) ||
                    document.BodyElements[block] is not DocxParagraphElement { Paragraph: {
                        PageBreakBefore: false, HasStyleSeparator: false, InlineReferences.Count: 0, Shading: null,
                        KeepRules.KeepLines: not true, Spacing.ContextualSpacing: not true,
                        SpacingBeforePoints: 0d, SpacingAfterPoints: 0d } source } ||
                    !DocxPlainBodyFrame.HasFixedLineFlow(source) || !DocxPlainBodyFrame.IsPlainParagraph(source))
                    return null;
            }
            return rectangle;
        }

        void ConfirmKeptFollowingRectangle(int nextBlock)
        {
            if (keptFollowingWrap is not { } kept || nextBlock != kept.Follower + 1) return;
            keptFollowingWrap = null;
            if (ProjectCurrentPageNumber() != kept.Page ||
                appliedParagraphBands?.TryGetValue(kept.Drawing, out var band) != true || band.Page != kept.Page - 1)
            {
                failedOwnerWrapAdmission = true;
                return;
            }

            // The kept follower must actually land below the same band's paint
            // on the target page. A different owner or an ink collision rolls
            // back the entire trial, including the keep-height decision.
            for (int item = currentItems.Count - 1;
                 item >= 0 && currentItems[item].GetSourceBlockIndex() == kept.Follower; item--)
            {
                if (currentItems[item] is not DocxTextLineLayout line ||
                    !PlainLineInkClearsRectangle(line, band.Top - band.Height, above: false))
                    break;
                if (line.IsFirstParagraphLine == true && line.Segments.Count != 0) return;
            }
            failedOwnerWrapAdmission = true;
        }
        (int TableBlockIndex, int OpeningPageIndex)? legacyTableKeepFlow = null;
        int legacyKeepContinuationIndex = -1;

        bool CanResolveBodyTableContextualSpacing(DocxParagraph paragraph, int sourceIndex) =>
            sourceIndex > keepChainEndIndex && paragraphSpacingScale == 1d && page.ColumnFrames.Count == 1 &&
            !hasNormalNotes && ResolveBodyWrapBands() is null && paragraph is
            {
                Spacing.ContextualSpacing: true, Shading: null, PageBreakBefore: false, HasStyleSeparator: false,
                EffectiveProperties.KeepRules: { KeepLines: not true, KeepNext: not true },
                InlineReferences.Count: 0, DrawingOwners.Count: 0, Equations.Count: 0, FieldReferences.Count: 0,
            } && IsPlainContextualSpacingParagraph(paragraph);

        double ResolveDeferredTableLeadingAfter(DocxTable table, int sourceIndex)
        {
            if (!(pendingSpacingAfter > 0d) || table.ContextualRowMarkStyleId is not { } rowMark ||
                previousParagraph is not { } previous || !CanResolveBodyTableContextualSpacing(previous, sourceIndex - 1) ||
                currentItems.LastOrDefault() is not DocxTextLineLayout { SourceBlockIndex: int owner } preceding ||
                owner != sourceIndex - 1 || !ReferenceEquals(preceding.SourceParagraph, previous) ||
                table.Rows.FirstOrDefault() is not { HasContextualSpacingBoundaries: true, Cells: [var cell, ..] } ||
                ResolveContextualCellBoundaryParagraph(cell, first: true) is not { SpacingBeforePoints: 0d } first ||
                first.EffectiveProperties.KeepRules.KeepNext == true ||
                !string.Equals(ResolveTableContextualStyle(previous, rowMark), ResolveTableContextualStyle(first, rowMark),
                    StringComparison.Ordinal)) return 0d;
            return pendingSpacingAfter - ResolveParagraphSpacingProfile(previous, first, pendingSpacingAfter,
                paragraphSpacingScale, sharesTableBoundaryStyle: true).AppliedBeforeSpacing;
        }

        bool HasTrailingTableContextualOwner(DocxParagraph paragraph, int sourceIndex) =>
            sourceIndex > 0 && CanResolveBodyTableContextualSpacing(paragraph, sourceIndex) &&
            document.BodyElements[sourceIndex - 1] is DocxTableElement { Table: { ContextualRowMarkStyleId: { } rowMark } table } &&
            table.Rows.LastOrDefault() is { HasContextualSpacingBoundaries: true } &&
            currentItems.LastOrDefault() is DocxTableRowLayout { IsRepeatedHeader: false } row &&
            row.Table.SourceBlockIndex == sourceIndex - 1 && row.RowIndex == table.Rows.Count - 1 &&
            row.FragmentIndex + 1 == row.FragmentCount &&
            string.Equals(ResolveTableContextualStyle(paragraph, rowMark), rowMark, StringComparison.Ordinal);

        bool HasAdjacentTableClearance(DocxParagraph paragraph, int elementIndex) => paragraph is {
            CommentRanges.Count: 0, InlineReferences.Count: 0, BookmarkAnchors.Count: 0, Hyperlinks.Count: 0, FieldReferences.Count: 0,
            Revisions.Count: 0, RevisionRanges.Count: 0, HasDeletedParagraphMark: false, HasStyleSeparator: false,
            PageBreakBefore: false, Shading: null, ListLabel: null } &&
            paragraph.Runs.All(run => !run.EffectiveProperties.Hidden) &&
            paragraph.EffectiveProperties.KeepRules.KeepLines != true && elementIndex > keepChainEndIndex &&
            elementIndex > 0 && document.BodyElements[elementIndex - 1] is DocxTableElement { Table.HasFloatingPosition: true } &&
            currentItems.LastOrDefault() is DocxTableRowLayout precedingRow &&
            precedingRow.Table.SourceBlockIndex == elementIndex - 1 &&
            page.ColumnFrames.Count == 1 && precedingRow.Table.ResolvedTableWidth < width &&
            (paragraph.LeadingTableClearance.SourceLength != 2 ||
                x + width - (precedingRow.Table.TableX + precedingRow.Table.ResolvedTableWidth) >=
                    (paragraph.LeadingTableClearance.RightFromTable + defaultTabStopPoints) * paragraphSpacingScale) &&
            ResolveBodyWrapBands() is null;

        bool CanOmitPositionedTableClearSectionCarrier(DocxParagraph paragraph, int elementIndex)
        {
            int boundaryIndex = elementIndex + 1;
            if (boundaryIndex >= document.BodyElements.Count ||
                document.BodyElements[boundaryIndex] is not DocxSectionBreakElement
                    { HasClearOnlyParagraphCarrier: true, TypeValue: null or DocxSectionBreakType.NextPage or DocxSectionBreakType.Continuous } section ||
                paragraph is not { Runs: [{ Text: "\n" }], PropertyRevision: null, DeletedText.Length: 0 } ||
                paragraph.EffectiveProperties.KeepRules.KeepNext == true ||
                !useSourceSectionStarts || hasNormalNotes || !HasAdjacentTableClearance(paragraph, elementIndex) ||
                ResolveFollowingSectionSettings(boundaryIndex) is not { } following ||
                DocxSectionBreakTypeExtensions.FromValue(following.SectionProperties.BreakTypeValue) != DocxSectionBreakType.Continuous)
                return false;

            DocxPageGeometry incoming = ResolveSectionGeometry(document, following, reserveMarkupMargin,
                retuneReserveToPrintScale, reservePrintScale, pages.Count + 1);
            return incoming.PageSettings.PageNumberStart is null &&
                incoming.PageSettings.PageNumberFormat == page.PageSettings.PageNumberFormat &&
                HasCompleteContinuousBodyFrame(section, following, incoming);
        }

        bool HasCompleteContinuousBodyFrame(DocxSectionBreakElement sectionBreak,
            DocxEffectiveSectionSettings following, DocxPageGeometry incoming) =>
            useSourceSectionStarts && !hasNormalNotes && page.ColumnFrames.Count == 1 && incoming.ColumnFrames.Count == 1 &&
            !HasStaticSectionContent(sectionBreak.PageSettings) && !HasStaticSectionContent(following.PageSettings) &&
            !HasStaticSectionContent(page.PageSettings) && !HasStaticSectionContent(incoming.PageSettings) &&
            HasMatchingSectionBodyFrames(page, incoming, document);

        void PlaceContinuousSectionCarrierFrame(DocxSectionCarrierFrame frame, int boundaryIndex)
        {
            if (paragraphSpacingScale != 1d || reservePrintScale != 1d || ResolveBodyWrapBands() is not null ||
                boundaryIndex < 2 || boundaryIndex + 1 >= document.BodyElements.Count ||
                boundaryIndex - 1 <= keepChainEndIndex || pendingSpacingAfter != 0d ||
                textMeasurer is not DocxFontPlanTextMeasurer fontPlan || currentItems.Count < 2 ||
                document.BodyElements[boundaryIndex - 2] is not DocxTableElement { Table.HasFloatingPosition: false } ||
                currentItems[^2] is not DocxTableRowLayout { IsRepeatedHeader: false } row ||
                row.Table.SourceBlockIndex != boundaryIndex - 2 ||
                currentItems[^1] is not DocxTextLineLayout
                {
                    IsFirstParagraphLine: true, AppliedBeforeSpacing: 0d, FirstLineInsetPoints: double inset,
                    LineHeight: > 0d and double height, SourceBaselineOffset: 0d, LineEndTabLeaders.Count: 0,
                    SourceParagraph: { HasParagraphBorders: false, Shading: null, CommentRanges.Count: 0,
                        DrawingOwners.Count: 0, InlineReferences.Count: 0, KeepRules.KeepLines: not true } carrier
                } line || line.SourceBlockIndex != boundaryIndex - 1 || !IsPlainKeepChainParagraph(carrier) ||
                frame.Left != x || frame.Width > width ||
                document.BodyElements[boundaryIndex + 1] is not DocxParagraphElement
                    { Paragraph: { KeepRules.KeepNext: not true, HasParagraphBorders: false } follower } ||
                !IsPlainKeepChainParagraph(follower) || follower.Runs.FirstOrDefault(run =>
                    run.Text.Length != 0 && !run.EffectiveProperties.Hidden) is not { } leading ||
                !char.IsLetterOrDigit(leading.Text[0])) return;

            // The outgoing line still owns its measured bearing from the table
            // edge. Use the fixed frame only when no text can start beside it.
            double originalTop = line.BaselineY + inset;
            double top = originalTop - frame.Offset;
            double bottom = top - frame.Height;
            double firstLineInset = GetParagraphFirstLineTextStartOffset(follower, GetParagraphFontSize(follower),
                fontPlan, 1d, defaultTabStopPoints);
            double rightInset = GetParagraphRightInset(follower, 1d);
            double firstGlyphWidth = fontPlan.MeasureText(leading, leading.Text[..1], leading.EffectiveProperties.FontSize);
            if (Math.Abs(originalTop - row.Y) > .000001d || Math.Abs(originalTop - height - cursorY) > .000001d ||
                firstLineInset < 0d || rightInset < 0d || firstGlyphWidth <= width - frame.Width ||
                !FitsSectionCarrierFrameInk(line, frame, fontPlan, top, bottom, cancellationToken)) return;

            // Keep the entire successor on the shared sheet. An estimate of
            // its first line alone would miss a widow or kept-paragraph turn.
            var spacing = ResolveParagraphSpacingProfile(null, follower, 0d, 1d);
            double followerHeight = EstimateParagraphContentHeight(follower, width, fontPlan, defaultTabStopPoints,
                CurrentPageNumber(), 1d, scaleExactBodyAdvances: false, cancellationToken: cancellationToken,
                wrapDefaultTabsAtEdge: true);
            if (!FitsLineAdvance(followerHeight + spacing.AppliedBeforeSpacing,
                bottom - CurrentParagraphFrameBottom(spacing.ParagraphAfterSpacing))) return;

            currentItems[^1] = line.Translate(0d, -frame.Offset) with
            {
                LineHeight = frame.Height,
                BodyLineBoxHeightPoints = frame.Height
            };
            cursorY = bottom;
        }

        // A page can begin in columns at the document start as well as after
        // a section turn. Measure a compatible terminal close on that page.
        if (page.ColumnFrames is [var initialLeft, var initialRight] && initialLeft.Width == initialRight.Width &&
            paragraphSpacingScale == 1d && useSourceSectionStarts && !hasNormalNotes &&
            !document.Settings.NoColumnBalance && textMeasurer is not null &&
            FindContinuousColumnEnd(0) is { ExplicitBreak: null } terminalClose &&
            CanKeepTerminalColumnMark(terminalClose.End, ResolveSectionGeometry(document, terminalClose.Following,
                reserveMarkupMargin, retuneReserveToPrintScale, reservePrintScale, 1)) &&
            CanStreamPlainColumnSections(0, terminalClose.End))
            streamedColumnEnd = terminalClose.End;

        for (int elementIndex = 0; elementIndex < document.BodyElements.Count; elementIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ConfirmKeptFollowingRectangle(elementIndex);
            if (floatingWrapBandsByPage?.GetValueOrDefault(ProjectCurrentPageNumber() - 1)?
                    .PageBreakBeforeBlock == elementIndex && HasCurrentColumnContent())
                FinishPage();
            if (paragraphWraps?.TryGetValue(elementIndex - 1, out var boxes) == true)
                PlaceFollowingParagraphWrapBands(elementIndex - 1, boxes, canPlaceAfterOwner: pendingSpacingAfter == 0d &&
                    (elementIndex - 1 > keepChainEndIndex ||
                        keptFollowingWrap is { } kept && kept.Follower == elementIndex &&
                        kept.Page == ProjectCurrentPageNumber() && boxes is [var box] && ReferenceEquals(box.Drawing, kept.Drawing)));
            DocxBodyElement element = document.BodyElements[elementIndex];
            if (element is DocxPageBreakElement pageBreak)
            {
                if (pageBreak.BreakParagraph is { } breakParagraph)
                {
                    DocxParagraphSpacingProfile breakSpacingProfile = ResolveParagraphSpacingProfile(previousParagraph, breakParagraph, pendingSpacingAfter, paragraphSpacingScale);
                    double breakFontSize = GetParagraphFontSize(breakParagraph);
                    double breakLineHeight = ResolveLineHeight(breakParagraph, breakFontSize, textMeasurer);
                    double paragraphAdvance = breakSpacingProfile.AppliedBeforeSpacing + breakLineHeight;
                    double frameBottom = CurrentFrameBottom();
                    cursorY = ResolveBreakSpacingCursor(cursorY, paragraphAdvance, frameBottom);
                    if (cursorY - paragraphAdvance < frameBottom && (HasCurrentColumnContent() || CanDrainFootnoteReserve()))
                    {
                        AdvanceForOverflowingItem(paragraphAdvance, elementIndex);
                    }

                    cursorY -= paragraphAdvance;
                    activeColumnHasContent = true;
                }

                // Explicit characters also end empty frames. Paragraph-level
                // page-break-before remains an admission rule and can coalesce.
                for (int breakIndex = 0; breakIndex < pageBreak.BreakCount; breakIndex++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (HasPageContent() || pageBreak.BreakParagraph is not null ||
                        pageBreak.SourceKind == DocxBreakSourceKind.RunBreak)
                    {
                        FinishPage();
                    }
                }

                pendingSpacingAfter = 0d;
                previousParagraph = null;
                firstBodyLineBaselineOffset = null;
                continue;
            }

            if (element is DocxManualBreakElement manualBreak)
            {
                if (manualBreak.Value?.Equals("column", StringComparison.OrdinalIgnoreCase) == true)
                {
                    if (balancedColumnPlan is { BreakLineAdvance: > 0d } split &&
                        split.RightStartBlockIndex == elementIndex && activeColumnIndex == 0)
                    {
                        cursorY -= split.BreakLineAdvance;
                        pendingSpacingAfter = 0d;
                    }
                    DocxParagraph? breakParagraph = manualBreak.BreakParagraph;
                    var breakMark = breakParagraph is null ? default
                        : ResolveColumnBreakMark(previousParagraph, breakParagraph, pendingSpacingAfter, paragraphSpacingScale, textMeasurer);
                    for (int breakIndex = 0; breakIndex < manualBreak.BreakCount; breakIndex++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        AdvanceColumnOrPage();
                    }
                    if (breakParagraph is not null)
                    {
                        // Word 16 column controls: the paragraph mark resumes in the
                        // next frame, carrying only before-spacing beyond the old after-gap.
                        cursorY -= breakMark.Advance;
                        pendingSpacingAfter = breakMark.After;
                        previousParagraph = breakParagraph;
                        activeColumnHasContent = true;
                    }
                    continue;
                }

                pendingSpacingAfter = 0d;
                previousParagraph = null;
                firstBodyLineBaselineOffset = null;
                continue;
            }

            if (element is DocxSectionBreakElement sectionBreak)
            {
                DocxSectionBreakType? boundaryType = sectionBreak.TypeValue;
                bool admitBoundary = false;
                bool confirmContinuousForWarning = false;
                bool advanceSectionColumn = false;
                bool matchingContinuousStoryFrame = false;
                bool opensSequentialColumnBand = false;
                DocxBodyColumnBand? incomingColumnBand = null;
                DocxBalancedColumnPlan? incomingBalance = null;
                int? incomingStreamEnd = null;
                DocxEffectiveSectionSettings? following = ResolveFollowingSectionSettings(elementIndex);
                // Following-section source ownership does not depend on the
                // paragraph's inline content. The extra continuous-footnote
                // admission below retains its separately qualified eligibility.
                if (following is not null)
                {
                    DocxSectionBreakType? followingType = DocxSectionBreakTypeExtensions.FromValue(following.SectionProperties.BreakTypeValue);
                    if (followingType == DocxSectionBreakType.NextColumn)
                    {
                        boundaryType = followingType;
                        if ((!hasFloatingDrawings || elementIndex < nextColumnPictureBoundary && HasPageContent()) &&
                            activeColumnIndex + 1 < page.ColumnFrames.Count)
                        {
                            DocxPageGeometry nextGeometry = ResolveSectionGeometry(document, following, reserveMarkupMargin,
                                retuneReserveToPrintScale, reservePrintScale, pages.Count + 1);
                            advanceSectionColumn = HasMatchingSectionBodyFrames(page, nextGeometry, document) &&
                                HasMatchingStaticFrames(page.PageSettings, nextGeometry.PageSettings,
                                    CurrentPageNumber(), pageSectionFirstPageNumber);
                        }
                    }
                    else if (followingType != DocxSectionBreakType.Continuous)
                    {
                        boundaryType = followingType;
                    }
                    else
                    {
                        DocxPageGeometry nextGeometry = ResolveSectionGeometry(document, following, reserveMarkupMargin,
                            retuneReserveToPrintScale, reservePrintScale, pages.Count + 1);
                        bool opensBeforePositionedHeader;
                        bool streamsTerminalText = false;
                        double? replacesCarrierAt = null;
                        if (!HasMatchingSectionPaperSize(page, nextGeometry))
                        {
                            // Each physical page has one paper size.
                            boundaryType = DocxSectionBreakType.NextPage;
                        }
                        else if (balancedColumnPlan?.EndBlockIndex == elementIndex ||
                            continuousColumnBand is null && activeColumnIndex == 0 && HasPageContent() &&
                            ResolveBodyWrapBands() is null && CanKeepTerminalColumnMark(elementIndex, nextGeometry))
                        {
                            boundaryType = followingType;
                            admitBoundary = true;
                        }
                        else if ((opensBeforePositionedHeader = CanOpenTerminalBandBeforePositionedHeader(nextGeometry, elementIndex + 1)) ||
                            CanStartColumnBand(nextGeometry) &&
                            (hasNormalNotes
                                ? (incomingBalance = PlanTerminalFootnoteColumnBand(nextGeometry, elementIndex + 1,
                                    cursorY - pendingSpacingAfter)) is not null
                                : CanStartTerminalColumnBand(nextGeometry, elementIndex + 1) ||
                                  (opensSequentialColumnBand = CanStartSequentialColumnBand(nextGeometry, elementIndex + 1, out streamsTerminalText)) ||
                                  (incomingBalance = PlanBalancedColumnBand(nextGeometry, elementIndex + 1, cursorY - pendingSpacingAfter,
                                      out incomingStreamEnd)) is not null || incomingStreamEnd is not null) ||
                            (incomingBalance = PlanHiddenAnchorColumnBand(nextGeometry, elementIndex + 1,
                                cursorY - pendingSpacingAfter)) is not null ||
                            (incomingBalance = PlanTerminalWrappedColumnBand(nextGeometry, elementIndex + 1,
                                cursorY - pendingSpacingAfter)) is not null ||
                            (incomingBalance = PlanTerminalColumnPrefixBeforeKeptBreak(sectionBreak, nextGeometry, elementIndex + 1,
                                out replacesCarrierAt)) is not null)
                        {
                            // The incoming continuous section owns these live
                            // column origins. The preceding section owns the sheet.
                            // Its bare closing mark can share the incoming line slot.
                            if (streamsTerminalText && sectionBreak.Revisions.Count == 0 &&
                                FindBareSectionCarrierHeight(sectionBreak, elementIndex) is double carrierHeight)
                                replacesCarrierAt = cursorY - pendingSpacingAfter + carrierHeight;
                            double top = replacesCarrierAt ?? (opensBeforePositionedHeader ? cursorY : cursorY - pendingSpacingAfter);
                            if (replacesCarrierAt is not null)
                                currentItems.RemoveAt(currentItems.Count - 1);
                            incomingColumnBand = new(elementIndex + 1, top, nextGeometry.ColumnFrames)
                            { IsSequentialBeforeNextPage = opensSequentialColumnBand };
                            boundaryType = followingType;
                            admitBoundary = true;
                        }
                        else if (sectionBreak.TypeValue == DocxSectionBreakType.NextColumn)
                        {
                            boundaryType = followingType;
                        }
                        else if (sectionBreak.TypeValue is DocxSectionBreakType.OddPage or DocxSectionBreakType.EvenPage)
                        {
                            boundaryType = null;
                        }
                        else if (hasSourceSectionStarts && page.ColumnFrames.Count == 1)
                        {
                            bool withoutStaticStories = !HasStaticSectionContent(sectionBreak.PageSettings) &&
                                !HasStaticSectionContent(following.PageSettings);
                            // Floating drawings do not by themselves require a physical break.
                            bool supportsContinuousBoundary = useSourceSectionStarts ||
                                withoutStaticStories && !HasStaticSectionContent(page.PageSettings) &&
                                (!hasNormalNotes || elementIndex < separateLaterContentBoundary);
                            // An occupied page keeps its static stories. An incoming title
                            // story cannot take over that page or replay on a later page.
                            bool retainsOpenPageStories = HasPageContent() &&
                                document.BodyElements[elementIndex + 1] is not DocxPageBreakElement { SourceKind: DocxBreakSourceKind.PageBreakBefore } &&
                                nextGeometry.PageSettings.PageNumberStart is null &&
                                HasMatchingStaticDistances(page.PageSettings, nextGeometry.PageSettings);
                            matchingContinuousStoryFrame = !withoutStaticStories && !hasNormalNotes &&
                                page.PageSettings.PageNumberFormat == nextGeometry.PageSettings.PageNumberFormat &&
                                HasMatchingSectionBodyFrames(page, nextGeometry, document);
                            if (nextGeometry.ColumnFrames.Count == 1)
                            {
                                admitBoundary = supportsContinuousBoundary &&
                                    (withoutStaticStories ? HasMatchingSectionPageBox(page, nextGeometry) :
                                        matchingContinuousStoryFrame &&
                                        (retainsOpenPageStories || nextGeometry.PageSettings.TitlePage != true &&
                                            HasMatchingStaticFrames(page.PageSettings, nextGeometry.PageSettings,
                                                CurrentPageNumber(), pageSectionFirstPageNumber)));
                                // The section that opened this page still owns its
                                // static stories. Future pages use the incoming ones.
                                admitBoundary = admitBoundary ||
                                    matchingContinuousStoryFrame &&
                                    HasMatchingStaticDistance(page.PageSettings.HeaderDistancePoints,
                                        nextGeometry.PageSettings.HeaderDistancePoints) &&
                                    document.BodyElements[elementIndex + 1] is not DocxPageBreakElement &&
                                    (nextGeometry.PageSettings.PageNumberStart is not { } start || start == CurrentPageNumber().Displayed) &&
                                    currentItems.Any(item => item is not DocxTextLineLayout line || DocxInlineLineGeometry.HasTextOrMath(line)) &&
                                    (!hasFloatingDrawings || (hasOnlyUnwrappedPageRelativeBodyDrawings ??=
                                        HasOnlyUnwrappedPageRelativeBodyDrawings(document, cancellationToken)));
                            }
                            if (admitBoundary)
                            {
                                boundaryType = followingType;
                                if ((document.DeferredContinuousSectionBreaks != 0 || sectionBreak.CarrierFrame is not null) &&
                                    HasCompleteContinuousBodyFrame(sectionBreak, following, nextGeometry))
                                {
                                    confirmContinuousForWarning = document.DeferredContinuousSectionBreaks != 0;
                                    if (sectionBreak.CarrierFrame is { } carrierFrame &&
                                        nextGeometry.PageSettings is { PageNumberStart: null, BodyLineGridPitch: null or <= 0d })
                                        PlaceContinuousSectionCarrierFrame(carrierFrame, elementIndex);
                                }
                                // An explicit break has already opened this page. A bare
                                // section carrier alone does not give it to the old section.
                                if (retainsOpenPageStories && !withoutStaticStories &&
                                    FindBareSectionCarrierOnManualPage(sectionBreak, elementIndex) is not null)
                                {
                                    currentItems.Clear();
                                }
                                else if (retainsOpenPageStories && matchingContinuousStoryFrame &&
                                    paragraphSpacingScale == 1d &&
                                    !usePositionedStaticTables && ResolveBodyWrapBands() is null &&
                                    FindBareSectionCarrierHeight(sectionBreak, elementIndex) is double carrierHeight)
                                {
                                    // The bare section mark shares the incoming line's slot.
                                    // The outgoing page still owns its existing footer.
                                    cursorY += carrierHeight;
                                    currentItems.RemoveAt(currentItems.Count - 1);
                                }
                            }
                        }
                    }
                }

                bool columnStartsNewPage = following is not null && boundaryType == DocxSectionBreakType.NextColumn && !advanceSectionColumn;
                bool continuous = boundaryType == DocxSectionBreakType.Continuous;
                bool startsNewPage = boundaryType is null or DocxSectionBreakType.NextPage or DocxSectionBreakType.OddPage or DocxSectionBreakType.EvenPage ||
                    columnStartsNewPage ||
                    (useSimpleSectionFootnoteAdmission && admitBoundary && continuous && incomingColumnBand is null &&
                     sectionBreak.PageSettings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom &&
                     HasCurrentSectionFootnoteMarkers(elementIndex));
                if (confirmContinuousForWarning && !startsNewPage)
                    admittedContinuousSectionBreaks++;
                if (following is not null && boundaryType is null or DocxSectionBreakType.NextPage &&
                    sectionBreak.Revisions.Count == 0 && inFlightNotes.Count == 0 && currentPageFootnoteReserveHeight == 0d &&
                    ResolveBodyWrapBands() is null &&
                    FindBareSectionCarrierOnManualPage(sectionBreak, elementIndex) is
                    {
                        EmitsTerminalParagraphMark: false,
                        SourceParagraph:
                        {
                            Revisions.Count: 0, RevisionRanges.Count: 0, PropertyRevision: null, Hyperlinks.Count: 0,
                            InlineReferences.Count: 0, FieldReferences.Count: 0, DrawingOwners.Count: 0
                        }
                    } &&
                    document.BodyElements[elementIndex - 2] is DocxPageBreakElement { BreakCount: 1, BreakParagraph: not null })
                {
                    // The explicit break has opened the incoming sheet. Its
                    // bare section mark does not need a page of its own.
                    currentItems.Clear();
                }
                bool finishedOutgoingPage = startsNewPage && HasPageContent();
                // A fallback turn alone cannot prove that the incoming first
                // source starts a sheet. Keep the outgoing folio when a source
                // could still share its page, even if substituted text wraps.
                bool continuousTitleStart = finishedOutgoingPage &&
                    following is { PageSettings: { TitlePage: true, PageNumberStart: not null } } &&
                    (matchingContinuousStoryFrame ||
                     following.SectionProperties.BreakTypeValue == "continuous" &&
                     ContinuousOpeningCannotFit(elementIndex + 1));
                (int SectionEnd, DocxEffectiveSectionSettings Incoming)? ordinarySectionStart =
                    finishedOutgoingPage && following is not null && boundaryType is null or DocxSectionBreakType.NextPage &&
                    DocxSectionBreakTypeExtensions.FromValue(following.SectionProperties.BreakTypeValue) is null or DocxSectionBreakType.NextPage
                        ? (elementIndex, following) : null;
                if (finishedOutgoingPage)
                {
                    FinishPage(ordinarySectionStart: ordinarySectionStart);
                }

                bool requiresParity = boundaryType is DocxSectionBreakType.OddPage or DocxSectionBreakType.EvenPage;
                bool incompatibleFootnoteGrid = ordinarySectionStart is { } boundary &&
                    HasOutgoingFootnoteContinuation(elementIndex) && ChangesFootnoteGridToSingleColumn(boundary.Incoming);
                if (requiresParity || outgoingColumnNote is not null || incompatibleFootnoteGrid)
                {
                    // The outgoing references own their pending footnote
                    // continuations. Admit those pages before binding the
                    // incoming section and its physical page.
                    int beforeContinuations = pages.Count;
                    DrainRemainingInFlightFootnotes();
                    if (pages.Count != beforeContinuations)
                    {
                        ResolveActiveSectionPage();
                        ApplyActiveColumnFrame();
                        currentPageFootnoteReserveHeight = FootnoteRemainderTotal();
                    }
                }
                if (requiresParity && ShouldInsertParityBlankPage(boundaryType, ProjectCurrentPageNumber()))
                    FinishPage(isSectionParityFiller: true);

                if (advanceSectionColumn)
                {
                    AdvanceColumnOrPage();
                }

                if (startsNewPage || (continuous && !HasPageContent()))
                {
                    var section = following ?? FindSectionSettingsAtOrAfter(document.BodyElements,
                        elementIndex + 1, sectionSettingsByElementIndex) ?? finalSectionSettings;
                    bool ordinaryPageStart = boundaryType is null or DocxSectionBreakType.NextPage &&
                        DocxSectionBreakTypeExtensions.FromValue(section.SectionProperties.BreakTypeValue) is null or DocxSectionBreakType.NextPage;
                    // Bind the displayed restart after the physical filler decision.
                    bool incomingParityStart = following is not null &&
                        boundaryType is DocxSectionBreakType.OddPage or DocxSectionBreakType.EvenPage;

                    ApplySectionAfterBreak(section, ordinaryPageStart || incomingParityStart || columnStartsNewPage || continuousTitleStart);
                    if (ordinaryPageStart && !HasPageContent() && paragraphSpacingScale == 1d && useSourceSectionStarts &&
                        !hasNormalNotes && !document.Settings.NoColumnBalance && textMeasurer is not null &&
                        page.ColumnFrames is [var first, var second] && first.Width == second.Width &&
                        FindContinuousColumnEnd(elementIndex + 1) is { ExplicitBreak: null } closing &&
                        ResolveBalancedColumnClose(closing.Following, keepsStaticStories: true, closing.End).IsSupported &&
                        CanStreamPlainColumnSections(elementIndex + 1, closing.End))
                        streamedColumnEnd = closing.End;
                }
                else if (following is not null && (continuous || advanceSectionColumn))
                {
                    // Keep the open page's frame and static story selection.
                    // New pages use the section now supplying body content.
                    activeSectionSettings = following;
                    BindSectionPageStart(applyPageNumberStart: false);
                    if (continuousColumnBand is { } closing && balancedColumnPlan?.EndBlockIndex == elementIndex)
                    {
                        (completedColumnBands ??= []).Add(closing with { EndSourceBlockIndex = elementIndex });
                        cursorY = Math.Min(cursorY - pendingSpacingAfter, firstBalancedColumnBottom ?? cursorY);
                        continuousColumnBand = page.ColumnFrames.Count == 1 ? null : new(elementIndex + 1, cursorY,
                            ResolveSectionGeometry(document, following, reserveMarkupMargin, retuneReserveToPrintScale,
                                reservePrintScale, pages.Count + 1).ColumnFrames);
                        balancedColumnPlan = null;
                        firstBalancedColumnBottom = null;
                        activeColumnIndex = 0;
                        ApplyActiveColumnFrame();
                        activeColumnHasContent = true;
                    }
                    if (incomingColumnBand is not null)
                    {
                        continuousColumnBand = incomingColumnBand;
                        balancedColumnPlan = incomingBalance;
                        streamedColumnEnd = incomingStreamEnd;
                        // Collapse the outgoing after-space with the first
                        // paragraph before-space in the first column only.
                        cursorY = incomingColumnBand.Top + (opensSequentialColumnBand ? pendingSpacingAfter : 0d);
                        activeColumnIndex = 0;
                        ApplyActiveColumnFrame();
                        activeColumnHasContent = false;
                    }
                    pendingContinuousContentStart = admitBoundary && continuous && !hasNormalNotes && !hasFloatingDrawings &&
                        following.PageSettings is { TitlePage: true, PageNumberStart: not null } &&
                        document.BodyElements[elementIndex + 1] switch
                        {
                            DocxTableElement { Table: { HasTextRelativeVerticalPosition: true, Revisions.Count: 0 } table } =>
                                !table.Rows.Any(row => row.PageBreakBefore),
                            DocxParagraphElement { Revisions.Count: 0, Paragraph: { PageBreakBefore: false, Images: [var picture] } openingParagraph } =>
                                DocxPlainBodyFrame.IsPlainPictureOnlyParagraph(openingParagraph) && IsUntransformedEmbeddedPicture(picture),
                            _ => false
                        };
                }

                if (!opensSequentialColumnBand) pendingSpacingAfter = 0d;
                previousParagraph = null;
                firstBodyLineBaselineOffset = null;
                currentSectionStartIndex = elementIndex + 1;
                if (streamedColumnEnd == elementIndex) streamedColumnEnd = null;
                continue;
            }

            if (element is DocxTableElement tableElement)
            {
                DocxTable bodyTable = page.ColumnFrames.Count <= 1
                    ? DocxTableBorderGeometry.ResolveUniformDoubleBodyTable(tableElement.Table, paragraphSpacingScale, width)
                    : tableElement.Table;
                int currentTableIndex = tableIndex++;
                if (bodyTable.PagePosition is not null && paragraphSpacingScale == 1d && !hasNormalNotes &&
                    page.ColumnFrames.Count == 1 && ResolveBodyWrapBands() is null &&
                    TryPlacePageTable(bodyTable, currentTableIndex, elementIndex, page, ref cursorY, currentItems,
                        textMeasurer, defaultTabStopPoints, CurrentPageNumber(), knownPageCount, mathEquations, cancellationToken))
                    continue;

                usesFloatingTableFlowFallback |= bodyTable.ReportsFloatingFlowFallback;
                double? precedingBodyBaselineInset = firstBodyLineBaselineOffset;
                int completedPagesBeforeTable = pages.Count;
                int columnBeforeTable = activeColumnIndex;
                // Register live source owners once. A second whole-story reserve
                // would make a splittable note evict its own table and marker.
                RegisterInFlightFootnotesForSourceBlock(elementIndex);
                double deferredTableLeadingAfter = ResolveDeferredTableLeadingAfter(bodyTable, elementIndex);
                cursorY -= pendingSpacingAfter - deferredTableLeadingAfter;
                pendingSpacingAfter = 0d;
                previousParagraph = null;
                firstBodyLineBaselineOffset = null;
                int itemCountBeforeTable = currentItems.Count;
                bool tableActiveFrameHasContent = false;
                bool projectsReviewTableFrames = scaleBaselineOffsetTransitions && page.ColumnFrames.Count <= 1;
                bool projectsReviewTableFragments = projectsReviewTableFrames && paragraphSpacingScale < 1d && CanUsePrintedReviewTextTableFrame(bodyTable);
                bool tableHasInternalPageBreak = bodyTable.Rows.Skip(1).Any(row =>
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    return row.PageBreakBefore;
                });
                // Row content/keep policies can change fragmentation, but cannot
                // grant additional space beyond the containing printed body.
                double CurrentTableFrameBottom() => CurrentParagraphFrameBottom();
                // A continuation starts after FinishPage restores the pending-note
                // reserve. Its capacity cannot reuse this registering block's
                // temporarily uncharged first-page frame.
                // Complete heads share their measured separator line. Continued
                // or incomplete stories retain the conservative remainder policy.
                double continuationNoteReserve = TryCompleteFootnoteReserve(inFlightNotes.Values, out double completeTableReserve)
                    ? completeTableReserve : FootnoteRemainderTotal();
                double continuationBottom = ParagraphFrameBottom(continuationNoteReserve);
                double continuationTableHeight = Math.Max(1d, page.Height - page.MarginTop - continuationBottom);
                var noteAdmission = page.ColumnFrames.Count == 1 &&
                    page.PageSettings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom
                    ? DocxTableNoteAdmission.TryCreate(elementIndex, bodyTable, inFlightNotes.Values,
                        locationsByBlock.GetValueOrDefault(elementIndex), paragraphSpacingScale == 1d, cancellationToken) : null;
                double NoteFrameBottom(double reserve) => ParagraphFrameBottom(reserve);
                void MarkTableBoundaryContent()
                {
                    tableActiveFrameHasContent = true;
                    activeColumnHasContent = true;
                }

                // Complete rows own the same printed frame on every page.
                // Text-only fragment admission is a separate eligibility policy.
                DocxTableLayoutFrame? admittedCompleteTableFrame = null;
                bool hasTableWrap = floatingWrapBandsByPage is not null ||
                    ResolveParagraphWrapBands()?.Vertical is { Count: > 0 } paragraphBands && paragraphBands[^1].Bottom < cursorY;
                void AdvanceTableBoundary(bool physicalPage)
                {
                    if (deferredTableLeadingAfter > 0d)
                    {
                        // The outgoing paragraph still owns its after-space
                        // if this frame never admitted the table's first row.
                        if (currentItems.LastOrDefault()?.GetSourceBlockIndex() != elementIndex)
                            cursorY -= deferredTableLeadingAfter;
                        deferredTableLeadingAfter = 0d;
                    }
                    if (projectsReviewTableFrames && textMeasurer is { } measurer)
                    {
                        ApplyReviewTableBaselineGeometry(currentItems, itemCountBeforeTable, precedingBodyBaselineInset,
                            measurer, paragraphSpacingScale, ref cursorY, cancellationToken,
                            allowPageBoundaryFragments: projectsReviewTableFragments);
                        itemCountBeforeTable = 0;
                    }
                    if (physicalPage) FinishPage();
                    else AdvanceColumnOrPage();
                    tableActiveFrameHasContent = false;
                    admittedCompleteTableFrame = null;
                }
                Func<bool> hasTableBoundaryContent = page.ColumnFrames.Count > 1
                    ? () => HasCurrentColumnContent() || tableActiveFrameHasContent
                    : HasPageContent;
                // A repeated table header paints the same source row again.
                // Its fields retain the page where that row was first admitted;
                // physical page indices still belong to the current placement.
                var headerSourcePages = new DocxPageNumber?[bodyTable.Rows.TakeWhile(row => row.IsHeader).Count()];
                DocxTableLayoutFrame ResolveCurrentTableFrame()
                {
                    if (admittedCompleteTableFrame is not null) return admittedCompleteTableFrame;
                    var frame = CreateTableLayoutFrame(
                        bodyTable,
                        currentTableIndex,
                        elementIndex,
                        x,
                        width,
                        page.Height - page.MarginTop - CurrentTableFrameBottom(),
                        textMeasurer,
                        defaultTabStopPoints,
                        cancellationToken,
                        pageNumber: CurrentPageNumber(),
                        pageCount: knownPageCount,
                        paragraphSpacingScale: paragraphSpacingScale,
                        commentMarkerLabels: commentMarkerLabels,
                        adjustAlignedMinimumMargins: true,
                        alignedMinimumAvailableHeight: tableHasInternalPageBreak ? null : cursorY - CurrentTableFrameBottom(),
                        allowAutomaticMinimumGridPlacement: page.ColumnFrames.Count <= 1,
                        mathEquations: mathEquations,
                        headerSourcePages: headerSourcePages, cellWrapClearances: cellWrapClearances,
                        physicalPageWidth: page.Width, fitLaterColumnToPaper: activeColumnIndex > 0,
                        physicalBodyHeight: page.ColumnFrames.Count > 1 ? page.Height - page.MarginTop - page.MarginBottom : null,
                        isBodyTable: true,
                        separateBodyRows: !hasTableWrap && noteAdmission is null &&
                            inFlightNotes.Count == 0 && !HasStaticSectionContent(page.PageSettings));
                    // Reuse a complete table admission while placing rows in
                    // this frame. A page or column turn remeasures at its new origin.
                    if (frame.Context.AdmittedMergeSpanHeights.Count != 0 ||
                        bodyTable.Rows.Count > 1 && frame.Context.SeparatedBorder is not null ||
                        bodyTable.Rows.Count == 3 && (frame.Context.AutomaticTopRowContentClip ||
                            frame.Context.DeclaredTopRowContentClips.Any(admitted => admitted)))
                        admittedCompleteTableFrame = frame;
                    return frame;
                }

                bool flowsThroughLegacyKeepGroup = legacyTableKeepFlow is { } keepFlow &&
                    keepFlow == (elementIndex, completedPagesBeforeTable) &&
                    !hasTableWrap && noteAdmission is null;
                LayoutTable(bodyTable, CurrentTableFrameBottom, continuationTableHeight, page.Height - page.MarginTop - page.MarginBottom,
                    page.ColumnFrames.Count,
                    textMeasurer, defaultTabStopPoints, CurrentPageNumber, ref currentItems, ref cursorY, ResolveCurrentTableFrame, AdvanceTableBoundary, hasTableBoundaryContent, HasPageContent, MarkTableBoundaryContent, cancellationToken, paragraphSpacingScale, headerSourcePages, new DocxTableCellTextLinesMemo(),
                    resolveWrapCursor: !hasTableWrap ? null : (tableFrame, top, height) =>
                        ResolveBodyWrapBands()?.ResolveTableCursor(top, height, tableFrame.TableX,
                            tableFrame.Context.ResolvedTableWidth, elementIndex, cancellationToken) ?? top,
                    resolveNoteFragments: noteAdmission is null ? null : (row, fragments) => noteAdmission.TryPlan(row, fragments,
                        NoteFrameBottom, cursorY, page.Height - page.MarginTop, cancellationToken),
                    canFitBeforeRegisteredNotes: noteAdmission is null ? null : (row, bottom) =>
                        noteAdmission.CanFitBeforeRegisteredHeads(row, bottom, NoteFrameBottom, cancellationToken),
                    resolveStaticContinuationCapacity: ResolveTableContinuationStaticCapacity(elementIndex, continuationNoteReserve),
                    flowThroughLegacyKeepGroup: flowsThroughLegacyKeepGroup);
                if (flowsThroughLegacyKeepGroup && completedPagesBeforeTable < pages.Count &&
                    pages[completedPagesBeforeTable].Items.Skip(itemCountBeforeTable).FirstOrDefault() is
                        DocxTableRowLayout { RowIndex: 0 } firstRow && firstRow.Table.SourceBlockIndex == elementIndex)
                    legacyKeepContinuationIndex = elementIndex + 1;
                pendingContinuousContentStart = false;
                if (scaleBaselineOffsetTransitions &&
                    (completedPagesBeforeTable == pages.Count || projectsReviewTableFrames) && textMeasurer is not null)
                {
                    double? tableBodyAnchor = ApplyReviewTableBaselineGeometry(currentItems, itemCountBeforeTable, precedingBodyBaselineInset,
                        textMeasurer, paragraphSpacingScale, ref cursorY, cancellationToken,
                        allowPageBoundaryFragments: projectsReviewTableFragments);
                    // A complete table consumes printed height in the current
                    // body frame; it does not start a new font-baseline origin.
                    // Page/column transitions and unprojected tables keep their
                    // existing reset rather than inheriting an unproven frame.
                    if (completedPagesBeforeTable == pages.Count && columnBeforeTable == activeColumnIndex)
                        firstBodyLineBaselineOffset = tableBodyAnchor;
                }
                if (completedPagesBeforeTable < pages.Count)
                    ProjectCrossPageAlignedMergeText(bodyTable, currentTableIndex, elementIndex,
                        pages, completedPagesBeforeTable, currentItems, cancellationToken);
                continue;
            }

            if (element is DocxImplicitParagraphElement implicitParagraph &&
                implicitParagraph.SourceKind == DocxBreakSourceKind.TerminalTable)
            {
                DocxTextRun markRun = DocxImplicitParagraphElement.CreateParagraphMarkRun(implicitParagraph.MarkFontSizePoints);
                double markFontSize = markRun.EffectiveProperties.FontSize;
                double baselineOffset = DocxLineMetrics.ResolveBodyBaselineOffset(markFontSize, markFontSize, hasExplicitLineSpacing: false);
                cursorY = ResolveBodyWrapCursor(cursorY, markFontSize);
                currentItems.Add(new DocxTextLineLayout(
                    string.Empty,
                    markRun,
                    markFontSize,
                    x,
                    cursorY - baselineOffset,
                    0d,
                    [new DocxTextSegmentLayout(string.Empty, markRun, x, 0d, null, 0d, 0d, DocxTextStateCharacterSpacingSource.None, true, -1, 0, DocxTextSegmentRole.Text)],
                    SourceBlockIndex: elementIndex,
                    SourceParagraphIndex: 0,
                    SourceLineIndex: 0,
                    Story: DocxStoryId.Body(),
                    LineHeight: markFontSize,
                    IsFirstParagraphLine: true,
                    AppliedBeforeSpacing: null, EndsWithIntraTokenBreak: false, SingleLineHeight: null, ListLabelSingleLineHeight: null, BodyWindowsLineHeight: null, ListLabelWindowsLineHeight: null, EffectiveLineSpacingFactor: null, PendingAfterSpacing: null, ParagraphBeforeSpacing: null, ParagraphAfterSpacing: null, ContextualSpacingSuppressed: null, SourceParagraph: null, LineHeightSource: DocxLineHeightSource.TerminalParagraphMark,
                    EmitsTerminalParagraphMark: true));
                activeColumnHasContent = true;
                previousParagraph = null;
                firstBodyLineBaselineOffset = null;
                pendingSpacingAfter = 0d;
                continue;
            }

            if (element is not DocxParagraphElement paragraphElement)
            {
                continue;
            }

            DocxParagraph paragraph = paragraphElement.Paragraph;
            if (paragraphSpacingScale == 1d && textMeasurer is not null &&
                paragraph.FieldReferences.Any(static field => field.CanUpdateSectionPages))
            {
                // A shared page keeps its outgoing static stories, while this
                // paragraph already belongs to the incoming source section.
                (bodySectionTotalOwners ??= [])[elementIndex] = activeSectionSettings.SectionProperties;
            }
            DocxEffectiveParagraphProperties effective = paragraph.EffectiveProperties;
            if (balancedColumnPlan is { RightStartLineIndex: 0 } transition && transition.RightStartBlockIndex == elementIndex &&
                activeColumnIndex == 0)
                AdvanceColumnOrPage();
            RegisterInFlightFootnotesForSourceBlock(elementIndex);
            DocxParagraphSpacingProfile spacingProfile = ResolveParagraphSpacingProfile(previousParagraph, paragraph,
                pendingSpacingAfter, paragraphSpacingScale,
                atFrameStart: !HasPageContent() && paragraph.InlineReferences.Count == 0);
            if (AdvanceForLegacyPictureCaptionFrame(elementIndex, paragraph, spacingProfile.AppliedBeforeSpacing) ||
                TryAdvanceColumnForLegacyFrame(elementIndex, paragraph, spacingProfile.AppliedBeforeSpacing))
                spacingProfile = ResolveParagraphSpacingProfile(previousParagraph, paragraph, pendingSpacingAfter, paragraphSpacingScale,
                    atFrameStart: !HasPageContent() && paragraph.InlineReferences.Count == 0);
            // The laid-in-flow table has already consumed the clearance. A
            // textless owner at an admitted continuous boundary has no further
            // paragraph slot; the next block still processes the section event.
            if (spacingProfile.AppliedBeforeSpacing == 0d && spacingProfile.ParagraphAfterSpacing == 0d &&
                CanOmitPositionedTableClearSectionCarrier(paragraph, elementIndex))
                continue;
            if (reservePrintScale == 1d && pages.Count != 0 &&
                !HasCurrentColumnContent() && elementIndex > 0 &&
                document.BodyElements[elementIndex - 1] is DocxPageBreakElement explicitBreak &&
                HasDistanceBasedParagraphSpacing(paragraph) && paragraph.Spacing.ContextualSpacing != true)
            {
                DocxParagraph? predecessor = elementIndex > 1 &&
                    document.BodyElements[elementIndex - 2] is DocxParagraphElement preceding ? preceding.Paragraph : null;
                if (explicitBreak.FollowingParagraphBeforeSpacingPoints.HasValue || predecessor is null ||
                    HasDistanceBasedParagraphSpacing(predecessor) && predecessor.Spacing.ContextualSpacing != true)
                {
                    bool modernPageStartInSameSection = document.Settings.CompatibilityMode == 15 &&
                        predecessor is not null && elementIndex - 2 >= currentSectionStartIndex;
                    spacingProfile = ResolveExplicitPageStartSpacing(spacingProfile, explicitBreak.SourceKind,
                        (predecessor?.SpacingAfterPoints ?? 0d) * paragraphSpacingScale, modernPageStartInSameSection,
                        explicitBreak.FollowingParagraphBeforeSpacingPoints * paragraphSpacingScale);
                }
            }
            var openingBands = ResolveBodyWrapBands();
            PlaceOpeningHangingTextBox(elementIndex, spacingProfile, openingBands);
            double paragraphTop = cursorY;
            if (openingBands?.ParagraphClearanceTops?.TryGetValue(elementIndex, out double clearanceTop) == true)
                cursorY = Math.Min(cursorY, clearanceTop);
            cursorY -= spacingProfile.AppliedBeforeSpacing;
            pendingSpacingAfter = 0d;
            double paragraphFontSize = GetParagraphFontSize(paragraph);
            DocxParagraphKeepRules keepRules = paragraph.EffectiveProperties.KeepRules;
            double? bodyGridPitch = paragraphSpacingScale == 1d && page.ColumnFrames.Count == 1 &&
                continuousColumnBand is null && textMeasurer is IDocxLineMetricsProvider &&
                activeSectionSettings.PageSettings.BodyLineGridPitch is > 0d and var pitch &&
                paragraph.EffectiveProperties.SnapToGrid != false && paragraph.EffectiveProperties.LineSpacingFactor == 1d &&
                DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph) && DocxPlainBodyFrame.HasPlainTextContent(paragraph) &&
                paragraph.InlineReferences.Count == 0 && !paragraph.HasStyleSeparator && keepRules.KeepLines != true &&
                keepRules.KeepNext != true && elementIndex > keepChainEndIndex ? pitch : null;
            if (paragraphSpacingScale == 1d)
                bodyGridPitch ??= paragraph.CharacterGridLinePitch;

            bool scalesMinimumBodyAdvance = UsesPrintedBodyFrame() && unscaledTextMeasurer is IDocxLineMetricsProvider &&
                DocxMinimumBodyLineLeading.HasSupportedPrintedSource(paragraph, cancellationToken);
            DocxLineHeightProfile lineHeightProfile = ResolveLineHeightProfile(paragraph, paragraphFontSize, textMeasurer,
                minimumScale: scalesMinimumBodyAdvance ? paragraphSpacingScale : 1d);
            double baselineLineHeight = lineHeightProfile.LineHeight;
            bool scalesExactBodyAdvance = scaleBaselineOffsetTransitions && page.ColumnFrames.Count <= 1 &&
                ShouldScaleExactBodyAdvance(paragraph, lineHeightProfile, paragraphFontSize);
            // The authored exact box already receives its baseline-offset scale below.
            // Consume its printed height independently; scaling that baseline box again
            // would displace the exact paragraph while fixing its following text.
            double lineHeight = scalesExactBodyAdvance ? baselineLineHeight * paragraphSpacingScale :
                ResolveBodyGridAdvance(baselineLineHeight, bodyGridPitch);
            // Word retains an inkless closing mark on the occupied page
            // without moving its footnotes or creating a page for the mark.
            if (CanKeepOverflowingSectionCarrier(paragraph, elementIndex) &&
                ResolveBodyWrapCursor(cursorY, lineHeight) - lineHeight < CurrentParagraphFrameBottom(spacingProfile.ParagraphAfterSpacing))
            {
                cursorY = paragraphTop;
                continue;
            }
            // Bare continuous-section marks use the space left on this page.
            // Once it is full, keep processing their section events. The next
            // real paragraph owns the turn to a fresh page.
            if (CanSaturateStackedContinuousSectionCarrier(paragraph, elementIndex, lineHeight))
            {
                cursorY = CurrentParagraphFrameBottom();
                continue;
            }
            bool startsKeepChain = elementIndex > keepChainEndIndex;
            if (keepRules.KeepLines == true || startsKeepChain && keepRules.KeepNext == true)
            {
                IReadOnlyList<int> keepBlocks = startsKeepChain
                    ? KeepChainBlockIndexes(document.BodyElements, elementIndex, cancellationToken) : [elementIndex];
                if (keepRules.KeepNext == true && startsKeepChain) keepChainEndIndex = keepBlocks[^1];
                // A proven split belongs to the same oversized legacy chain.
                // Only its following prose loses a new keep admission; its
                // paragraph-local keepLines and widow rules still apply.
                if (elementIndex == legacyKeepContinuationIndex && keepRules.KeepNext == true &&
                    keepBlocks[^1] - elementIndex + 1 == keepBlocks.Count &&
                    keepBlocks.All(index => document.BodyElements[index] is DocxParagraphElement next &&
                        IsPlainKeepChainParagraph(next.Paragraph)))
                    keepBlocks = keepRules.KeepLines == true ? [elementIndex] : [];

                bool allowLegacyTableKeepFlow = startsKeepChain && keepRules.KeepNext == true &&
                    keepBlocks.Count > 1 &&
                    document.Settings.CompatibilityMode == 11 &&
                    keepBlocks[^1] - elementIndex + 1 == keepBlocks.Count &&
                    document.BodyElements[keepBlocks[^1]] is DocxTableElement &&
                    paragraphSpacingScale == 1d && page.ColumnFrames.Count == 1 && continuousColumnBand is null &&
                    !hasNormalNotes && !hasFloatingDrawings && document.Settings.MirrorMargins != true &&
                    !HasStaticSectionContent(page.PageSettings);
                bool hasKeepAdmissionContent = HasPageContent();
                if (textMeasurer is not null && keepBlocks.Count != 0 && (hasKeepAdmissionContent || allowLegacyTableKeepFlow))
                {
                    double keepBottom = Math.Max(CurrentParagraphFrameBottom(), page.MarginBottom + KeepChainFootnoteReserve(elementIndex, keepBlocks));
                    double keepHeight = EstimateKeepChainHeight(document.BodyElements, keepBlocks, paragraph,
                        width, textMeasurer, defaultTabStopPoints, CurrentPageNumber(), paragraphSpacingScale,
                        scaleBaselineOffsetTransitions && page.ColumnFrames.Count <= 1,
                        availableHeight: cursorY - keepBottom, pageContentHeight: page.Height - page.MarginTop - keepBottom,
                        allowAutomaticMinimumGridPlacement: page.ColumnFrames.Count <= 1,
                        cancellationToken, allowLegacyTableKeepFlow, out bool flowsThroughLegacyTable,
                        mathEquations, knownPageCount,
                        scaleMinimumBodyAdvances: UsesPrintedBodyFrame() && unscaledTextMeasurer is IDocxLineMetricsProvider,
                        fitStandaloneBodyPictures: page.ColumnFrames.Count == 1,
                        allowJustifiedSpaceCompression: document.Settings.CompatibilityMode == 15,
                        unobstructedBodyFlow: ResolveBodyWrapBands() is null,
                        allowSpacedDisplayWrap: AllowsSpacedDisplayWrap(),
                        physicalPageWidth: page.Width,
                        allowSplitKeepFollower: paragraphSpacingScale == 1d &&
                            page.ColumnFrames.Count == 1 && continuousColumnBand is null);
                    if (startsKeepChain && FindKeptFollowingRectangle(keepBlocks) is
                            { WrapExclusionHeight: double rectangleHeight } followingRectangle &&
                        CanRehomeOwnWrapRectangle(keepHeight + rectangleHeight, keepBottom))
                    {
                        keepHeight += rectangleHeight;
                        int targetPage = ProjectCurrentPageNumber() + (cursorY - keepHeight < keepBottom ? 1 : 0);
                        keptFollowingWrap = (followingRectangle.Drawing, keepBlocks[^1], targetPage);
                        usedKeptFollowingWrap = true;
                    }
                    double keptTop = ResolveBodyWrapCursor(cursorY, keepHeight);
                    if (flowsThroughLegacyTable)
                        legacyTableKeepFlow = (keepBlocks[^1], pages.Count);
                    if (keptTop - keepHeight < keepBottom && hasKeepAdmissionContent)
                    {
                        AdvanceColumnOrPage(paragraphBefore: spacingProfile.ParagraphBeforeSpacing);
                        RegisterInFlightFootnotesForSourceBlock(elementIndex);
                    }
                    else cursorY = keptTop;
                }
            }

            if (TryGetSinglePreparedMath(paragraph, mathEquations, out var standaloneMath) &&
                DocxMathParagraphPolicy.GetStandaloneRow(paragraph) is not null &&
                TryFitBodyDisplayMath(paragraph, standaloneMath, width, paragraphSpacingScale,
                    page.Height - page.MarginTop - page.MarginBottom, AllowsSpacedDisplayWrap(), cancellationToken, out var math) &&
                math.LineHeight * paragraphSpacingScale <= page.Height - page.MarginTop - page.MarginBottom)
            {
                double advance = math.LineHeight * paragraphSpacingScale;
                double leftInset = GetParagraphTextStartOffset(paragraph, paragraphSpacingScale);
                double rightInset = GetParagraphRightInset(paragraph, paragraphSpacingScale);
                double boxWidth = math.Box.AdvanceWidth * paragraphSpacingScale;
                var frame = ResolveDisplayFrame();
                cursorY = frame.Top;
                if (cursorY - advance < CurrentParagraphFrameBottom() && (HasCurrentColumnContent() || CanDrainFootnoteReserve()))
                {
                    AdvanceForOverflowingItem(advance, elementIndex, () => CurrentParagraphFrameBottom());
                    frame = ResolveDisplayFrame();
                    cursorY = frame.Top;
                }
                if (cursorY - advance >= CurrentParagraphFrameBottom())
                {
                    double areaWidth = frame.Width - leftInset - rightInset;
                    double alignment = math.Equation.EffectiveAlignmentValue switch
                    { "left" => 0d, "right" => areaWidth - boxWidth, _ => (areaWidth - boxWidth) / 2d };
                    double mathX = frame.X + leftInset + alignment;
                    currentItems.Add(new DocxEquationLayout(math, mathX,
                        cursorY - math.BaselineInset * paragraphSpacingScale, paragraphSpacingScale, elementIndex, paragraph)
                        { FrameOriginOffsetX = -leftInset - alignment,
                            ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, HasFollowingParagraphShading(document.BodyElements, elementIndex), frame.X, frame.Width, mathX,
                                math.BaselineInset * paragraphSpacingScale, math.LineHeight * paragraphSpacingScale,
                                paragraphSpacingScale, spacingProfile.ParagraphAfterSpacing,
                                ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile)) });
                    activeColumnHasContent = true;
                    cursorY -= advance;
                    pendingSpacingAfter = spacingProfile.ParagraphAfterSpacing;
                    previousParagraph = paragraph;
                    continue;
                }

                DocxBodySideFrame ResolveDisplayFrame()
                {
                    double top = ResolveBodyWrapCursor(cursorY, advance);
                    var fullFrame = new DocxBodySideFrame(x, width, top, null);
                    if (ResolveBodyWrapBands()?.Side is not { } bands) return fullFrame;

                    // Seat the complete display item in the clear body interval.
                    double requiredWidth = leftInset + Math.Max(boxWidth, math.Box.Width * paragraphSpacingScale) + rightInset;
                    return ResolveBodySideFrame(bands, top, advance, requiredWidth, elementIndex);
                }
            }

            bool AllowsSpacedDisplayWrap() => page.ColumnFrames.Count == 1 && continuousColumnBand is null &&
                ResolveBodyWrapBands() is null;

            if ((textMeasurer is not null || HasFontlessMediaComposition(paragraph)) &&
                DocxMathParagraphPolicy.NeedsOrderedInlineLayout(paragraph, mathEquations))
            {
                double firstInset = GetParagraphFirstLineTextStartOffset(paragraph, paragraphFontSize, textMeasurer, paragraphSpacingScale, defaultTabStopPoints);
                double nextInset = GetParagraphTextStartOffset(paragraph, paragraphSpacingScale);
                double rightInset = GetParagraphRightInset(paragraph, paragraphSpacingScale);
                double nominalFirstWidth = Math.Max(1d, width - firstInset - rightInset);
                double nominalNextWidth = Math.Max(1d, width - nextInset - rightInset);
                double baseInset = textMeasurer is null ? 0d :
                    ResolveOrderedBodyBaselineInset(paragraph, paragraphFontSize, baselineLineHeight, textMeasurer);
                double anchorInset = 0d;
                if (scaleBaselineOffsetTransitions)
                {
                    anchorInset = (firstBodyLineBaselineOffset ?? baseInset) * (1d - paragraphSpacingScale);
                }
                bool CanAdmitOrderedBodyLine(DocxMeasuredInlineLine line)
                {
                    double bodyHeight = page.Height - page.MarginTop - page.MarginBottom;
                    if (ResolveOrderedBodyLine(paragraph, line, textMeasurer, paragraphSpacingScale, baseInset)
                        .Line.OccupiedHeight <= bodyHeight) return true;

                    // A standalone image can outgrow the body frame and still fit on fresh paper.
                    // Its layout frame is independent of the image encoding.
                    // Let the existing overflow path advance and place that line without losing its siblings.
                    return page.ColumnFrames.Count == 1 && paragraphSpacingScale == 1d && line.ListLabelSegments.Count == 0 &&
                        line.Fragments is [{ Source: DocxInlinePicture { Image: var picture }, BaselineInset: var imageHeight, PositionedPicture: null }] &&
                        IsUntransformedEmbeddedPicture(picture) &&
                        imageHeight > bodyHeight && imageHeight <= ResolvePageStartCursor();
                }

                bool TryWrapBodyAtoms(ref DocxMeasuredInlineAtoms atoms,
                    [NotNullWhen(true)] out IReadOnlyList<DocxMeasuredInlineLine>? lines)
                {
                    if (page.ColumnFrames.Count == 1 && paragraphSpacingScale == 1d && x >= 0d &&
                        document.Settings.MirrorMargins != true && floatingWrapBandsByPage is null && ResolveBodyWrapBands() is null)
                        atoms = AdmitTabbedPictureExtent(atoms, nominalNextWidth, page.Width - x - nextInset, cancellationToken);
                    return TryWrapOrderedInlineAtoms(atoms, nominalFirstWidth, nominalNextWidth, cancellationToken, out lines,
                        physicalTextBaselineInset: baseInset * paragraphSpacingScale);
                }

                if (TryMeasureOrderedInlineAtoms(paragraph, mathEquations, textMeasurer, paragraphFontSize,
                    baseInset, lineHeight, paragraphSpacingScale, cancellationToken, out var atoms,
                    defaultTabStopPoints: defaultTabStopPoints, pageNumber: CurrentPageNumber(), pageCount: knownPageCount,
                    physicalTextBaselineInset: baseInset * paragraphSpacingScale,
                    standaloneBodyPictureWidths: page.ColumnFrames.Count == 1 ? (nominalFirstWidth, nominalNextWidth) : null,
                    inlinePicturePositionFlow: ResolveBodyWrapBands() is null
                        ? DocxInlinePicturePositionFlow.ContentDriven : DocxInlinePicturePositionFlow.Disabled) &&
                    TryWrapBodyAtoms(ref atoms, out var measured) &&
                    measured.All(CanAdmitOrderedBodyLine))
                {
                    bool positionExactPictures = paragraphSpacingScale == 1d &&
                        HasCapturedOrdinaryInlineContent(paragraph) && DocxPlainBodyFrame.HasFixedLineFlow(paragraph) &&
                        paragraph.ListLabel is null;
                    firstBodyLineBaselineOffset ??= baseInset;
                    firstDocumentBodyBaselineOffset ??= baseInset;
                    var sourceCursor = new DocxInlineSourceCursor();
                    var orderedDrawingPositions = MeasureDrawingTextPositions(atoms, cancellationToken);
                    int nextDrawingPosition = 0;
                    var bound = atoms;
                    var boundPage = CurrentPageNumber();
                    int referenceLine = 0;
                    double measuredWidth = width;
                    int? admittedLineCount = null;

                    (DocxMeasuredInlineLine Line, DocxLineHeightProfile? Profile, double FontSize,
                        DocxBodySideFrame Frame, double? SplitTextX)? MeasureLine(
                        DocxInlineSourceCursor from, double top, IReadOnlyList<DocxSideWrapBand>? sideBands)
                    {
                        double inset = from.LineIndex == 0 ? firstInset : nextInset;
                        var currentFrame = new DocxBodySideFrame(x, width, top, null);
                        double slotHeight = 0d;
                        while (true)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            double lineWidth = Math.Max(1d, currentFrame.Width - inset - rightInset);
                            var widerContinuations = MeasureRemainingWidths(currentFrame);
                            double nextWidth = widerContinuations is null ? ContinuationWidth(currentFrame, 0) : widerContinuations[0];
                            if (!TryGetNextOrderedInlineLine(bound, from, lineWidth, nextWidth, cancellationToken, out var next,
                                    physicalTextBaselineInset: baseInset * paragraphSpacingScale) ||
                                currentFrame.ClearTop is not null && !FitsLineAdvance(next.Advance, lineWidth))
                            {
                                if (!TryClear()) return null;
                                continue;
                            }
                            double? splitTextX = null;
                            List<DocxMeasuredInlineFragment>? joined = null;
                            for (int interval = 1; interval < currentFrame.IntervalCount && !next.IsDisplayGroup &&
                                !next.EndsAtExplicitBreak && !next.EndCursor.IsComplete(bound); interval++)
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                double available = ContinuationWidth(currentFrame, interval);
                                double following = interval + 1 < currentFrame.IntervalCount
                                    ? widerContinuations![interval] : lineWidth;
                                if (!TryGetNextOrderedInlineLine(bound, next.EndCursor, available, following, cancellationToken,
                                        out var fragment, physicalTextBaselineInset: baseInset * paragraphSpacingScale) ||
                                    fragment.IsDisplayGroup || !FitsLineAdvance(fragment.Advance, available) ||
                                    !ConsumedSource(next.EndCursor, fragment.EndCursor))
                                    continue;

                                // The intervening advance is geometry. It never
                                // enters the source cursor or the emitted text.
                                splitTextX ??= currentFrame.X + inset + ResolveOrderedInlineAlignment(next, effective.Alignment, lineWidth);
                                double fragmentX = currentFrame.GetInterval(interval).X + nextInset +
                                    ResolveOrderedInlineAlignment(fragment, effective.Alignment, available);
                                joined ??= [.. next.Fragments];
                                next = AppendOrderedInlineFragment(next, fragment, fragmentX - splitTextX.Value, joined);
                            }
                            if (currentFrame.IntervalCount > 1 && !ConsumedSource(from, next.EndCursor))
                            {
                                if (!TryClear()) return null;
                                continue;
                            }
                            var shaped = ResolveOrderedBodyLine(paragraph, next, textMeasurer, paragraphSpacingScale, baseInset);
                            if (sideBands is null)
                                return (shaped.Line, shaped.Profile, shaped.FontSize, currentFrame, splitTextX);
                            slotHeight = Math.Max(slotHeight, shaped.Line.OccupiedHeight);
                            var frame = ResolveBodySideFrame(sideBands, ResolveBodyWrapCursor(currentFrame.Top, slotHeight),
                                slotHeight, inset + rightInset + 1d, elementIndex,
                                bound.DisplayAlignment is null ? nextInset + rightInset + 1d : null);
                            if (frame.HasSameIntervals(currentFrame, matchOrigins: true))
                                return (shaped.Line, shaped.Profile, shaped.FontSize, frame, splitTextX);
                            currentFrame = frame;
                        }

                        double ContinuationWidth(DocxBodySideFrame frame, int interval) =>
                            Math.Max(1d, frame.GetInterval(interval).Width - nextInset - rightInset);

                        double[]? MeasureRemainingWidths(DocxBodySideFrame frame)
                        {
                            if (frame.FollowingIntervals is null) return null;
                            var widths = new double[frame.FollowingIntervals.Count];
                            double widest = 0d;
                            // A later slot can admit an indivisible object
                            // even when one or more nearer slots cannot.
                            for (int index = widths.Length - 1; index >= 0; index--)
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                widest = Math.Max(widest, ContinuationWidth(frame, index + 1));
                                widths[index] = widest;
                            }
                            return widths;
                        }

                        bool TryClear()
                        {
                            // Keep the entire atom unconsumed and try the first
                            // lower frame before advancing to another page.
                            if (currentFrame.ClearTop is not double clearTop) return false;
                            currentFrame = new(x, width, clearTop, null);
                            slotHeight = 0d;
                            return true;
                        }

                        static bool ConsumedSource(DocxInlineSourceCursor start, DocxInlineSourceCursor end) =>
                            (start.AtomIndex, start.TextOffset) != (end.AtomIndex, end.TextOffset);
                    }

                    while (!sourceCursor.IsComplete(atoms))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (admittedLineCount == 0)
                        {
                            AdvanceColumnOrPage();
                            RegisterInFlightFootnotesForSourceBlock(elementIndex);
                            admittedLineCount = null;
                            continue;
                        }
                        int index = sourceCursor.LineIndex;
                        var sideBands = ResolveBodyWrapBands()?.Side;
                        // Preparation admitted only fields whose inputs are
                        // available here. Losing one is an internal invariant.
                        if (boundPage != CurrentPageNumber())
                        {
                            if (!TryRebindInlineCounters(atoms, CurrentPageNumber(), knownPageCount, cancellationToken, out var rebound,
                                firstUnplacedFragment: sourceCursor.AtomIndex))
                                throw new InvalidOperationException("An admitted body counter has no page input.");
                            bound = rebound;
                            boundPage = CurrentPageNumber();
                        }
                        if (admittedLineCount is null && DocxParagraphFragmentPolicy.HasWidowControl(paragraph))
                        {
                            // Only the fitting fragment and up to two following
                            // lines can affect head/tail admission. Do not wrap
                            // the entire remaining paragraph after every frame.
                            bool initialWrap = sideBands is null && index == 0 && width == measuredWidth && ReferenceEquals(bound, atoms);
                            var previewCursor = sourceCursor;
                            double bottom = cursorY;
                            int remaining = 0, fitting = 0;
                            bool full = false, supportedPreview = true;
                            while (!previewCursor.IsComplete(atoms))
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                DocxMeasuredInlineLine pending;
                                if (initialWrap)
                                    pending = ResolveOrderedBodyLine(paragraph, measured[remaining], textMeasurer,
                                        paragraphSpacingScale, baseInset).Line;
                                else if (MeasureLine(previewCursor, bottom, sideBands) is { } preview)
                                {
                                    pending = preview.Line;
                                    if (!full) bottom = preview.Frame.Top;
                                }
                                else
                                {
                                    supportedPreview = false;
                                    break; // An unfit atomic item retains its existing placement fallback.
                                }
                                remaining++;
                                double previewFrameBottom = CurrentParagraphFrameBottom(
                                    pending.EndCursor.IsComplete(atoms) ? spacingProfile.ParagraphAfterSpacing : 0d);
                                full |= !FitsLineAdvance(pending.OccupiedHeight, bottom - previewFrameBottom);
                                if (!full) { bottom -= pending.OccupiedHeight; fitting++; }
                                previewCursor = pending.EndCursor;
                                if (remaining >= fitting + 2) break;
                            }
                            if (supportedPreview)
                            {
                                int selected = DocxParagraphFragmentPolicy.ResolveLineCount(paragraph,
                                    remaining, fitting, deferSingleHead: index == 0 && HasCurrentColumnContent());
                                // A line that fits no frame retains the existing
                                // overflow/progress path, including note drainage.
                                if (selected > 0 || fitting > 0 && HasCurrentColumnContent()) admittedLineCount = selected;
                                if (admittedLineCount == 0) continue;
                            }
                        }
                        if (MeasureLine(sourceCursor, cursorY, sideBands) is not { } bodyLine)
                        {
                            // An atomic item may fit the paragraph's initial
                            // column but not a narrower continuation column.
                            // Keep its source unconsumed and seek the next frame.
                            AdvanceColumnOrPage();
                            RegisterInFlightFootnotesForSourceBlock(elementIndex);
                            admittedLineCount = null;
                            continue;
                        }
                        var line = bodyLine.Line;
                        if (line.DisplayAlignment == DocxMathDisplayAlignment.CenterGroup)
                        {
                            // Resumed wrapping can change line counts, but pure math
                            // retains its source cursor and measured group frame.
                            // Walk the existing wrap once instead of remeasuring it.
                            while (referenceLine < measured.Count && measured[referenceLine].EndCursor.AtomIndex < line.EndCursor.AtomIndex)
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                referenceLine++;
                            }
                            if (referenceLine < measured.Count && measured[referenceLine].EndCursor.AtomIndex == line.EndCursor.AtomIndex)
                                line = line with { DisplayGroupAdvance = measured[referenceLine].DisplayGroupAdvance };
                        }
                        var bodyLineProfile = bodyLine.Profile ?? lineHeightProfile;
                        if (completeFootnoteAdmission is not null)
                            RegisterInFlightFootnotesForSourceBlock(elementIndex, line.Fragments.SelectMany(fragment => fragment.Text));
                        var lineFrame = bodyLine.Frame;
                        cursorY = ResolveBodyWrapCursor(lineFrame.Top, line.OccupiedHeight);
                        double orderedAdmissionBottom = CurrentParagraphFrameBottom(
                            line.EndCursor.IsComplete(atoms) ? spacingProfile.ParagraphAfterSpacing : 0d);
                        if (!FitsLineAdvance(line.OccupiedHeight, cursorY - orderedAdmissionBottom) &&
                            (HasCurrentColumnContent() || CanDrainFootnoteReserve()))
                        {
                            AdvanceForOverflowingItem(line.OccupiedHeight, elementIndex, () => CurrentParagraphFrameBottom(
                                line.EndCursor.IsComplete(atoms) ? spacingProfile.ParagraphAfterSpacing : 0d));
                            admittedLineCount = null;
                            continue; // Admission did not consume any source or bind its counters.
                        }
                        double inset = index == 0 ? firstInset : nextInset;
                        double textX = bodyLine.SplitTextX ?? lineFrame.X + inset + ResolveOrderedInlineAlignment(line,
                            effective.Alignment, Math.Max(1d, lineFrame.Width - inset - rightInset));
                        line = BindOrderedDrawingPositions(line, orderedDrawingPositions, ref nextDrawingPosition,
                            cancellationToken);
                        var placed = PlaceOrderedInlineLine(paragraph, line, textX, lineFrame.X, cursorY - anchorInset,
                            bodyLine.FontSize, paragraphSpacingScale, pages.Count + 1, elementIndex, 0, index,
                            DocxStoryId.Body(), cancellationToken,
                            allowExactPicturePosition: positionExactPictures && ResolveBodyWrapBands() is null);
                        currentItems.Add(placed.Line with
                        {
                            // Text-bearing rows retain their typographic origin.
                            // An object-only row uses its occupied top instead;
                            // undo this container's baseline shift in that map.
                            SourceBaselineOffset = DocxInlineLineGeometry.HasTextOrMath(placed.Line) ? 0d : -anchorInset,
                            WrapGapOffsetsX = bodyLine.SplitTextX is not null ? lineFrame.MeasureGapOffsets(textX) : [],
                            ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, HasFollowingParagraphShading(document.BodyElements, elementIndex), lineFrame.X, lineFrame.Width, placed.Line.X,
                                line.BaselineInset, line.OccupiedHeight, paragraphSpacingScale,
                                line.EndCursor.IsComplete(atoms) ? spacingProfile.ParagraphAfterSpacing : 0d,
                                index == 0 ? ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile) : 0d),
                            AppliedBeforeSpacing = index == 0 ? spacingProfile.AppliedBeforeSpacing : 0d,
                            PendingAfterSpacing = index == 0 ? spacingProfile.PendingAfterSpacing : null,
                            ParagraphBeforeSpacing = index == 0 ? spacingProfile.ParagraphBeforeSpacing : null,
                            ContextualSpacingSuppressed = index == 0 ? spacingProfile.ContextualSpacingSuppressed : null,
                            ParagraphAfterSpacing = line.EndCursor.IsComplete(atoms) ? spacingProfile.ParagraphAfterSpacing : 0d,
                            SingleLineHeight = bodyLineProfile.SingleLineHeight,
                            EffectiveLineSpacingFactor = bodyLineProfile.EffectiveLineSpacingFactor,
                            LineHeightSource = bodyLineProfile.Source,
                            FirstLineInsetPoints = index == 0 ? line.BaselineInset : null,
                            BodyLineBoxBaselineInsetPoints = line.BaselineInset,
                            BodyLineBoxHeightPoints = line.OccupiedHeight
                        });
                        currentItems.AddRange(placed.Images);
                        currentItems.AddRange(placed.TextBoxes);
                        sourceCursor = line.EndCursor;
                        if (admittedLineCount is int admitted) admittedLineCount = admitted - 1;
                        cursorY -= line.OccupiedHeight;
                        activeColumnHasContent = true;
                    }
                    pendingSpacingAfter = spacingProfile.ParagraphAfterSpacing;
                    previousParagraph = paragraph;
                    continue;
                }
            }

            // The fallback already reserved the table's height. The directly
            // adjacent clear-all break can use the slot beside it. Keep every
            // subsequent break and the terminal paragraph mark.
            int consumedTableClearance = paragraph.LeadingTableClearance.SourceLength;
            bool beginsWithClearance = consumedTableClearance switch
            {
                1 => paragraph.Runs is [var first, ..] && first.Text.StartsWith('\n'),
                2 => paragraph.Runs is [var first, ..] && (first.Text.StartsWith("\t\n", StringComparison.Ordinal) ||
                    first.Text == "\t" && paragraph.Runs is [_, var next, ..] && next.Text.StartsWith('\n')),
                _ => false
            };
            if (!beginsWithClearance || !HasAdjacentTableClearance(paragraph, elementIndex))
                consumedTableClearance = 0;
            DocxPageNumber wrappedPage = CurrentPageNumber();
            IReadOnlyList<DocxTextSpan> textSpans = textMeasurer is null || consumedTableClearance == 1 && paragraph.Runs is [{ Text: "\n" }]
                ? [] : CreateTextSpans(paragraph.Runs, wrappedPage, null);
            DocxMidLinePlan? midLinePlan = null;
            if (textMeasurer is not null && textSpans.Count > 0)
            {
                var (textStartOffset, labelStartOffset) = ResolveParagraphFirstLineOffsets(paragraph, paragraphFontSize,
                    textMeasurer, paragraphSpacingScale, defaultTabStopPoints, alignBodyListMarker: true);
                double continuationTextStartOffset = GetParagraphTextStartOffset(paragraph, paragraphSpacingScale);
                if (consumedTableClearance != 0) textStartOffset = continuationTextStartOffset;
                double rightInset = GetParagraphRightInset(paragraph, paragraphSpacingScale);
                double paragraphWidth = Math.Max(1d, width - textStartOffset - rightInset);
                DocxBodySideFrame FullFrame() => new(x, width, 0d, null);
                var wrappedFrame = FullFrame();
                var paragraphTabs = ResolveBodyTabStops(paragraph, paragraphSpacingScale);
                var firstLineTabs = ResolveFirstLineHangingTabStops(paragraph, paragraphTabs, paragraphSpacingScale);
                double defaultParagraphTab = defaultTabStopPoints * paragraphSpacingScale;
                DocxTextRun firstRun = paragraph.Runs[0];
                bool firstLine = true;
                double continuationParagraphWidth = Math.Max(1d, width - continuationTextStartOffset - rightInset);
                DocxWrappedTextLine[] lines = balancedColumnPlan?.ParagraphLines.GetValueOrDefault(elementIndex) ??
                    WrapBodyParagraph(paragraph, textSpans, paragraphWidth, continuationParagraphWidth, paragraphFontSize,
                        textMeasurer, paragraphTabs, defaultParagraphTab, CurrentPageNumber(), cancellationToken, firstLineTabs,
                        paragraphSpacingScale, consumedTableClearance, document.Settings.CompatibilityMode == 15, ResolveBodyWrapBands() is null);
                DocxMidLineMath? inlineMath = TryGetSinglePreparedMath(paragraph, mathEquations, out var preparedMath) &&
                    !preparedMath.Equation.Display
                    ? WrapInlineMath(paragraph, preparedMath, textSpans, ref lines, paragraphWidth, continuationParagraphWidth,
                        paragraphFontSize, textMeasurer, paragraphSpacingScale, defaultTabStopPoints, CurrentPageNumber(), cancellationToken)
                    : null;
                bool startsBorderGroup = false;
                if (elementIndex > groupedParagraphBorderEnd && elementIndex > keepChainEndIndex &&
                    paragraph.UniformHorizontalBorders is not null && textMeasurer is DocxFontPlanTextMeasurer borderFontPlan &&
                    paragraphSpacingScale == 1d && page.ColumnFrames.Count == 1 && continuousColumnBand is null &&
                    !hasNormalNotes && ResolveBodyWrapBands() is null)
                {
                    groupedParagraphBorderEnd = ResolveFittingParagraphBorderGroup(document.BodyElements, elementIndex,
                        lines, width, cursorY - CurrentParagraphFrameBottom(), borderFontPlan,
                        defaultTabStopPoints, CurrentPageNumber(), document.Settings.CompatibilityMode == 15, cancellationToken);
                    startsBorderGroup = groupedParagraphBorderEnd >= elementIndex;
                }
                var groupedBorder = elementIndex <= groupedParagraphBorderEnd ? paragraph.UniformHorizontalBorders : null;
                bool canResumeText = paragraph.Equations.Count == 0 && paragraph.Images.Count == 0 && paragraph.InlineTextBoxes.Count == 0;
                var drawingPositions = ProjectDrawingTextPositions(paragraph, textSpans, cancellationToken);
                int nextDrawingPosition = 0;
                bool HasMovedPageCounter(int index) => index == 0 && wrappedPage != CurrentPageNumber() &&
                    paragraph.Runs.Any(run => run.FieldKind == DocxFieldKind.Page);
                bool NeedsRewrap(int index, DocxBodySideFrame frame) => canResumeText &&
                    (!frame.HasSameIntervals(wrappedFrame, matchOrigins: false) || HasMovedPageCounter(index));
                void RewrapRemainingText(int index, DocxBodySideFrame frame)
                {
                    int sourceStart = lines[index].SourceTextStart;
                    if (HasMovedPageCounter(index))
                    {
                        // Admission can advance through note-only pages before
                        // consuming the first line. Start from the source run
                        // so a changed page number can also change line breaks.
                        wrappedPage = CurrentPageNumber();
                        textSpans = CreateTextSpans(paragraph.Runs, wrappedPage, null);
                        if (drawingPositions.Count != 0)
                            drawingPositions = ProjectDrawingTextPositions(paragraph, textSpans, cancellationToken);
                        sourceStart = 0;
                    }
                    double firstWidth = Math.Max(1d, frame.Width - (index == 0 ? textStartOffset : continuationTextStartOffset) - rightInset);
                    double nextWidth = Math.Max(1d, frame.Width - continuationTextStartOffset - rightInset);
                    var followingWidths = frame.FollowingIntervals?.Select(interval =>
                        interval.Width - continuationTextStartOffset - rightInset).ToArray();
                    var remaining = WrapTextLines(textSpans, firstWidth, nextWidth, paragraphFontSize, textMeasurer,
                        paragraphTabs, defaultParagraphTab,
                        ShouldAllowCharacterLevelWordWrap(paragraph), CurrentPageNumber(), cancellationToken,
                        sourceStartOffset: sourceStart, sourceParagraph: paragraph, followingIntervalWidths: followingWidths,
                        firstLineTabStops: index == 0 ? firstLineTabs : null,
                        allowJustifiedSpaceCompression: document.Settings.CompatibilityMode == 15,
                        unobstructedBodyFlow: ResolveBodyWrapBands() is null,
                        softBreaksUseFollowingInterval: frame.SoftBreaksUseFollowingInterval);
                    lines = lines.Take(index).Concat(remaining).ToArray();
                    wrappedFrame = frame;
                }
                double DrawableAdvance(DocxWrappedTextLine fragment) => MeasureDrawableTextSpansForLayout(
                    fragment.Spans, paragraphFontSize, textMeasurer, fragment.TabStopsOverride ?? paragraphTabs,
                    defaultParagraphTab, CurrentPageNumber());
                bool FitsSideFrame(DocxWrappedTextLine line, DocxBodySideFrame frame, double inset, double continuationInset)
                {
                    if (DrawableAdvance(line) > frame.Width - inset) return false;
                    for (int fragment = 0; fragment < line.FollowingFragments.Count; fragment++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (DrawableAdvance(line.FollowingFragments[fragment]) >
                            frame.GetInterval(fragment + 1).Width - continuationInset) return false;
                    }
                    return true;
                }
                bool? isPlainTabOwner = null;
                (DocxParagraphLineShape Shape, double X, double Width, (double EndOffset, DocxTabLeader? Leader)? TerminalTab)
                    ShapeFragment(DocxWrappedTextLine fragment,
                        double frameX, double frameWidth, bool first, bool final, double inlineWidth, bool ordinaryBodyLine = false)
                {
                    double textInset = first ? textStartOffset : continuationTextStartOffset;
                    double available = Math.Max(1d, frameWidth - textInset - rightInset);
                    var terminalTab = ordinaryBodyLine && inlineWidth == 0d && fragment.Text.EndsWith('\t') &&
                        (isPlainTabOwner ??= paragraph is { InlineReferences.Count: 0, DrawingOwners.Count: 0 } &&
                            DocxPlainBodyFrame.HasPlainTextContent(paragraph))
                        ? ResolveTerminalBodyTab(fragment, available, paragraphFontSize, textMeasurer, paragraphTabs)
                        : null;
                    // A fitting terminal tab takes part in alignment. Ordinary
                    // trailing spaces leave the prior drawable advance in place.
                    bool center = effective.Alignment == DocxTextAlignment.Center ||
                        terminalTab is not null && effective.AlignmentValue == "distribute";
                    double alignmentShift = center || effective.Alignment == DocxTextAlignment.Right
                        ? Math.Max(0d, available - (terminalTab?.EndOffset ?? DrawableAdvance(fragment) + inlineWidth)) : 0d;
                    if (center) alignmentShift /= 2d;
                    double textX = frameX + textInset + alignmentShift;
                    double labelX = frameX + labelStartOffset;
                    // A plain aligned list line moves its first-line indent with the
                    // text. A tab in that line keeps the marker at the paragraph origin.
                    if (first && effective.Alignment == DocxTextAlignment.Center && paragraph.ListLabel is not null &&
                        !string.IsNullOrWhiteSpace(fragment.Text) && !fragment.Text.Contains('\t'))
                    {
                        labelX += alignmentShift;
                    }
                    var shape = CreateParagraphLineShape(paragraph, fragment, firstRun, first, final,
                        labelX, textX, available, paragraphFontSize, textMeasurer,
                        paragraphTabs, defaultParagraphTab, CurrentPageNumber(), inlineWidth);
                    return (shape, textX, available, terminalTab);
                }
                DocxParagraph? followingBreakSpillParagraph = elementIndex + 1 < document.BodyElements.Count &&
                    document.BodyElements[elementIndex + 1] is DocxPageBreakElement { BreakParagraph: { } breakParagraph } &&
                    breakParagraph.Images.Count == 0 && breakParagraph.InlineTextBoxes.Count == 0 &&
                    breakParagraph.Runs.All(static run => run.Text.Length == 0) ? breakParagraph : null;
                bool useLineMetrics = UsesBodyTextLineMetrics(paragraph, lineHeightProfile, textMeasurer);
                if (ShouldMoveLeadingPictureOwner() ||
                    ShouldMoveParagraphForWidowControl(paragraph, lines, cursorY, useLineMetrics, lineHeightProfile,
                        paragraphFontSize, lineHeight, textMeasurer, CurrentParagraphFrameBottom(),
                        HasCurrentColumnContent(), cancellationToken, canSplitTail: canResumeText, bodyGridPitch: bodyGridPitch))
                {
                    AdvanceColumnOrPage(paragraphBefore: spacingProfile.ParagraphBeforeSpacing);
                    RegisterInFlightFootnotesForSourceBlock(elementIndex);
                }

                bool ShouldMoveLeadingPictureOwner()
                {
                    if (!HasPageContent() || !HasCurrentColumnContent() ||
                        drawingPositions is not [({ IsParagraphStart: true } leading, 0)] ||
                        spacingProfile.AppliedBeforeSpacing != 0d || !DocxPlainBodyFrame.HasPlainTextContent(paragraph) ||
                        !lines.Any(line => !string.IsNullOrWhiteSpace(line.Text)) ||
                        FindRecoverableParagraphPicture(leading.Source) is not { } drawing)
                        return false;

                    // Measure every unconsumed line using the same advances as
                    // the plain paragraph loop before moving its opening anchor.
                    double height = 0d;
                    foreach (var line in lines)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        height += ResolveWrappedAdvance(line);
                    }
                    return CanDeferParagraphPicture(drawing, cursorY, height, CurrentParagraphFrameBottom(), wholeOwner: true);
                }

                DocxFloatingDrawing? FindRecoverableParagraphPicture(DocxDrawingTextSource source)
                {
                    // A fresh page must offer the same frame and an unscaled
                    // physical origin. Other exclusions and reserves cannot be
                    // predicted by this local paragraph admission.
                    if (keepRules.KeepLines == true || elementIndex <= keepChainEndIndex ||
                        lineHeightProfile.Source is not (DocxLineHeightSource.ExactLineSpacing or DocxLineHeightSource.BodySingleLineAuto) ||
                        paragraphSpacingScale != 1d || page.ColumnFrames.Count != 1 ||
                        ResolveBodyWrapBands() is not null ||
                        currentPageFootnoteReserveHeight != 0d || projectedNotePageShifts is not null ||
                        locationsByBlock.ContainsKey(elementIndex) || HasStaticSectionContent(page.PageSettings) ||
                        paragraph.Runs.Any(run => run.FieldKind == DocxFieldKind.Page))
                        return null;

                    paragraphRectangularPictures ??= IndexParagraphRectangularPictures(document, cancellationToken);
                    return paragraphRectangularPictures.TryGetValue(source, out var drawing) && drawing is not null &&
                        (drawing.LayoutBlockIndex ?? drawing.SourceBlockIndex) == elementIndex ? drawing : null;
                }

                bool CanDeferParagraphPicture(DocxFloatingDrawing drawing, double top, double height, double frameBottom,
                    bool wholeOwner = false)
                {
                    double freshTop = page.Height - page.MarginTop;
                    double ownerBottom = freshTop - height;
                    if (ownerBottom < frameBottom) return false;

                    if (!HasMatchingFreshBodyFrame()) return false;

                    // A retry can add the recovered picture's own side band.
                    // Exclusions strictly below the full owner cannot change
                    // its measured frame, even when they clear following text.
                    if (floatingWrapBandsByPage?.GetValueOrDefault(ProjectCurrentPageNumber()) is { } bands &&
                        (!wholeOwner || !bands.Columns.SequenceEqual(page.ColumnFrames) ||
                         bands.ColumnBands[0] is { } column &&
                         (column.Vertical is { Count: > 0 } || column.ParagraphClearanceTops is { Count: > 0 } ||
                          column.Side?.Any(band => band.Top > ownerBottom) == true)))
                        return false;

                    return CanRecoverParagraphPictureOnFreshPage(drawing, CreatePageFrame([]), pages.Count,
                        top, freshTop, height, cancellationToken);
                }

                // RV05: ordered inline atoms (body path). Affined images in text-mixed
                // paragraphs attach to wrapped lines at run position; wrapping is untouched.
                midLinePlan = CreateMidLinePlan(paragraph, textSpans, lines, paragraphWidth, continuationParagraphWidth, DocxLineMetrics.ResolveBodyBaselineOffset(paragraphFontSize, baselineLineHeight, IsExactLineSpacing(effective)), paragraphSpacingScale, textMeasurer);
                double? typographicBaselineInset = lineHeightProfile.Source == DocxLineHeightSource.BodySingleLineAuto
                    ? DocxLineMetrics.ResolveUniformBodyTypographicBaselineInset(paragraph, paragraphFontSize, textMeasurer) : null;
                var leftBorder = paragraph.LeftBorder is { } sideBorder && paragraphSpacingScale == 1d &&
                    DocxPlainBodyFrame.HasPlainTextContent(paragraph, requireSimpleScript: false) &&
                    !HasMatchingLeftBorder(elementIndex - 1) && !HasMatchingLeftBorder(elementIndex + 1)
                    ? sideBorder : null;
                bool HasMatchingLeftBorder(int neighbor) => neighbor >= 0 && neighbor < document.BodyElements.Count &&
                    document.BodyElements[neighbor] is DocxParagraphElement other &&
                    other.Paragraph.LeftBorder == paragraph.LeftBorder;
                double ResolveWrappedAdvance(DocxWrappedTextLine line) => scalesExactBodyAdvance ? lineHeight :
                    ResolveBodyGridAdvance(ResolveWrappedBodyLineProfile(paragraph, lineHeightProfile, paragraphFontSize,
                        line, textMeasurer, useLineMetrics).Profile.LineHeight, bodyGridPitch);
                double sideSlotHeight = 0d;
                double sideRetryTop = double.PositiveInfinity;
                for (int lineIndex = 0; lineIndex < lines.Length; lineIndex++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    TryBalanceStreamedColumnSuffix(elementIndex, lineIndex, lines);
                    if (balancedColumnPlan is { } cut && cut.RightStartBlockIndex == elementIndex && cut.RightStartLineIndex == lineIndex &&
                        activeColumnIndex == 0)
                        AdvanceColumnOrPage();
                    var sideBands = canResumeText ? ResolveBodyWrapBands()?.Side : null;
                    var lineFrame = FullFrame();
                    if (sideBands is null && NeedsRewrap(lineIndex, lineFrame)) RewrapRemainingText(lineIndex, lineFrame);
                    DocxWrappedTextLine line = lines[lineIndex];
                    var (metricParagraph, lineProfile, lineFontSize) = ResolveWrappedBodyLineProfile(
                        paragraph, lineHeightProfile, paragraphFontSize, line, textMeasurer, useLineMetrics);
                    double lineBaselineHeight = lineProfile.LineHeight;
                    double lineAdvance = scalesExactBodyAdvance ? lineHeight : ResolveBodyGridAdvance(lineBaselineHeight, bodyGridPitch);
                    double sourceMinimumLeading = scalesMinimumBodyAdvance && lineHeightProfile.SingleLineHeight is { } naturalHeight
                        ? Math.Max(0d, baselineLineHeight - naturalHeight) / paragraphSpacingScale : 0d;
                    double? lineTypographicInset = ReferenceEquals(metricParagraph, paragraph) ? typographicBaselineInset :
                        DocxLineMetrics.ResolveUniformBodyTypographicBaselineInset(metricParagraph, lineFontSize, textMeasurer);
                    // RV05 calibration (Word 16.0): the image top pins to the natural line top,
                    // so an auto-spaced line shifts down by image height minus ascent here; the
                    // advance below never grows. Exact spacing stays rigid (no shift).
                    double extraAbove = IsExactLineSpacing(effective) ? 0d : (midLinePlan?.ShiftAboveHeights[lineIndex] ?? 0d);
                    double extraBelow = IsExactLineSpacing(effective) ? 0d : midLinePlan?.ExtraBelow(lineIndex) ?? 0d;
                    if (inlineMath?.LineIndex == lineIndex && !IsExactLineSpacing(effective))
                    {
                        var expansion = ResolveInlineMathExpansion(inlineMath.Math, paragraphFontSize, baselineLineHeight,
                            lineHeight, paragraphSpacingScale, exact: false,
                            placementBaselineInset: (typographicBaselineInset ?? ResolveOrderedBodyBaselineInset(
                                paragraph, paragraphFontSize, baselineLineHeight, textMeasurer)) * paragraphSpacingScale);
                        extraAbove = Math.Max(extraAbove, expansion.Above);
                        extraBelow = Math.Max(extraBelow, expansion.Below);
                    }
                    double firstLeading = firstLine ? ResolveListLabelFirstLineExtraLeading(paragraph, paragraphFontSize, textMeasurer) : 0d;
                    bool reserveTail = canResumeText && lineIndex > 0 &&
                        DocxParagraphFragmentPolicy.HasOneLineTail(paragraph, lines.Length, lineIndex + 1);
                    double tailAdvance = reserveTail ? ResolveWrappedAdvance(lines[lineIndex + 1]) : 0d;
                    double admissionAdvance = lineAdvance + tailAdvance;
                    if (groupedBorder is not null)
                        extraAbove += groupedBorder.SpacePoints + (startsBorderGroup
                            ? DocxTableBorderGeometry.ResolveParagraphNominalWidth(groupedBorder.Edge) : 0d);
                    var boxBorder = ResolveBodyParagraphBoxBorder();
                    var paintedBoxBorder = groupedBorder is { EnclosesGroup: true } ? groupedBorder : boxBorder;
                    double boxAdvance = boxBorder is null ? 0d :
                        boxBorder.SpacePoints + DocxTableBorderGeometry.ResolveParagraphNominalWidth(boxBorder.Edge);
                    var bottomBorder = groupedBorder ?? ResolveBodyParagraphBottomBorder();
                    double borderAdvance = bottomBorder is null ? boxAdvance :
                        bottomBorder.SpacePoints + DocxTableBorderGeometry.ResolveParagraphNominalWidth(bottomBorder.Edge);
                    extraAbove += boxAdvance;
                    if (bottomBorder is not null && !FitsLineAdvance(extraAbove + lineAdvance + extraBelow + borderAdvance,
                        page.Height - page.MarginTop - ResolveCurrentStaticClearances().Header - CurrentParagraphFrameBottom()))
                    {
                        bottomBorder = null;
                        borderAdvance = 0d;
                    }
                    double admissionAfter = lineIndex == lines.Length - 1 || reserveTail ? spacingProfile.ParagraphAfterSpacing : 0d;

                    DocxParagraphBorder? ResolveBodyParagraphBottomBorder()
                    {
                        // Adjoining declarations can form a shared border, including
                        // declarations supplied by paragraph styles. This path owns
                        // only an isolated terminal edge in an ordinary body slot.
                        if (paragraph.BottomBorder is not { } border ||
                            lineProfile.Source is not (DocxLineHeightSource.BodySingleLineAuto or
                                DocxLineHeightSource.ExactLineSpacing or DocxLineHeightSource.AtLeastLineSpacing) ||
                            !CanUseIsolatedBorder())
                            return null;

                        // Exact spacing can leave descenders below the line box.
                        if (lineProfile.Source == DocxLineHeightSource.ExactLineSpacing &&
                            (textMeasurer is not DocxFontPlanTextMeasurer fontPlan ||
                             !LineInkClearsBorder(fontPlan, double.PositiveInfinity,
                                 lineAdvance + extraBelow + border.SpacePoints - ResolveRawBaselineOffset())))
                            return null;
                        return border;
                    }

                    DocxParagraphBorder? ResolveBodyParagraphBoxBorder()
                    {
                        if (paragraph.IsolatedBoxBorder is not { } border ||
                            lineProfile.Source != DocxLineHeightSource.ExactLineSpacing ||
                            !HasDistanceBasedParagraphSpacing(paragraph) || !CanUseIsolatedBorder() ||
                            textMeasurer is not DocxFontPlanTextMeasurer borderFontPlan)
                            return null;
                        double band = border.SpacePoints + DocxTableBorderGeometry.ResolveParagraphNominalWidth(border.Edge);
                        double frameHeight = page.Height - page.MarginTop - ResolveCurrentStaticClearances().Header -
                            CurrentParagraphFrameBottom();
                        if (!FitsLineAdvance(lineAdvance + 2d * band, frameHeight))
                            return null;

                        double inset = lineTypographicInset ??
                            ResolveOrderedBodyBaselineInset(metricParagraph, lineFontSize, lineBaselineHeight, borderFontPlan);
                        return LineInkClearsBorder(borderFontPlan, inset + border.SpacePoints,
                            lineAdvance - inset + border.SpacePoints) ? border : null;
                    }

                    bool LineInkClearsBorder(DocxFontPlanTextMeasurer fontPlan, double above, double below)
                    {
                        foreach (var span in line.Spans)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (string.IsNullOrWhiteSpace(span.Text)) continue;
                            if (!fontPlan.TryMeasurePlainTextInkVerticalBounds(span, out double ascent, out double descent) ||
                                ascent >= above || descent >= below)
                                return false;
                        }
                        return true;
                    }

                    bool CanUseIsolatedBorder() => lines.Length == 1 && paragraphSpacingScale == 1d &&
                        page.ColumnFrames.Count == 1 && ResolveBodyWrapBands() is null &&
                        paragraph.DrawingOwners.Count == 0 && drawingPositions.Count == 0 &&
                        keepRules.KeepLines != true && elementIndex > keepChainEndIndex && !hasNormalNotes &&
                        DocxPlainBodyFrame.HasPlainTextContent(paragraph, requireSimpleScript: false) &&
                        paragraph.InlineReferences.Count == 0 && paragraph.Shading is null && paragraph.PropertyRevision is null &&
                        !string.IsNullOrWhiteSpace(line.Text) &&
                        (elementIndex == 0 || document.BodyElements[elementIndex - 1] is not DocxParagraphElement { Paragraph.HasParagraphBorders: true }) &&
                        (elementIndex + 1 == document.BodyElements.Count ||
                         document.BodyElements[elementIndex + 1] is not DocxParagraphElement { Paragraph.HasParagraphBorders: true });
                    var ownWraps = lineIndex == 0 ? paragraphWraps?.GetValueOrDefault(elementIndex) : null;
                    // A top-and-bottom picture clears the first line of its
                    // owner. The measured band then governs all later lines.
                    bool ownWrapLine = canResumeText && ownWraps is not null &&
                        paragraph is { ListLabel: null, InlineReferences.Count: 0, FieldReferences.Count: 0 } &&
                        (lines.Length == 1 ||
                            ownWraps is [{ Drawing: { Image: not null, WrapKind: DocxFloatingWrapKind.TopAndBottom } }]);
                    bool canRehomeRectangle = sideBands is null && keepRules.KeepLines != true && elementIndex > keepChainEndIndex &&
                        spacingProfile.AppliedBeforeSpacing == 0d && admissionAfter == 0d;
                    if (ownWrapLine && sideBands is null && ownWraps is
                            [{ Drawing: { IsBodyOwnerWrapRectangle: true, IsBelowOwnerSquareWrapRectangle: false,
                                FollowsOpeningBodySquareWrapRectangle: false,
                                WrapKind: DocxFloatingWrapKind.Square or DocxFloatingWrapKind.Tight } } sideRectangle] &&
                        !string.IsNullOrWhiteSpace(line.Text) && DocxPlainBodyFrame.HasPlainTextContent(paragraph))
                    {
                        PlaceOwnSideWrap(sideRectangle, elementIndex, admissionAdvance, CurrentParagraphFrameBottom(admissionAfter),
                            DrawableAdvance(line) + textStartOffset + rightInset, canRehomeRectangle);
                        sideBands = ResolveBodyWrapBands()?.Side;
                    }
                    if (lineIndex == 0 && canResumeText &&
                        lineProfile.Source == DocxLineHeightSource.ExactLineSpacing &&
                        paragraph is { InlineReferences.Count: 0, FieldReferences.Count: 0, Shading: null } &&
                        paragraphWraps?.GetValueOrDefault(elementIndex) is
                            [{ Drawing: { IsBodyOwnerWrapRectangle: true, WrapKind: DocxFloatingWrapKind.Square } } firstRectangle,
                             { Drawing.FollowsOpeningBodySquareWrapRectangle: true } secondRectangle] &&
                        !string.IsNullOrWhiteSpace(line.Text) && DocxPlainBodyFrame.IsPlainParagraph(paragraph))
                    {
                        PlaceOpeningSquareWrapPair(firstRectangle, secondRectangle, elementIndex,
                            Math.Max(textStartOffset, continuationTextStartOffset) + rightInset + 1d);
                        sideBands = ResolveBodyWrapBands()?.Side;
                    }
                    // A vertical wrap gap can separate lines on the same page.
                    // Reserve the widow tail for physical admission, and let each
                    // line clear the band using its own measured slot.
                    var wrapBands = ResolveBodyWrapBands();
                    var widowWrapBands = reserveTail ? wrapBands?.Vertical : null;
                    double occupiedLineHeight = extraAbove + extraBelow + lineAdvance + borderAdvance;
                    double admissionHeight = extraAbove + extraBelow + admissionAdvance + borderAdvance;
                    double wrapStart = Math.Min(cursorY - firstLeading, sideRetryTop);
                    double candidateTop = wrapStart;
                    if (wrapBands?.Vertical is { } verticalBands)
                    {
                        double wrapHeight = widowWrapBands is null ? admissionHeight : occupiedLineHeight;
                        double carriedBefore = 0d;
                        if (wrapBands is { FixedBodyDrawingOwners: { } fixedOwners, ParagraphClearanceTops: null } &&
                            !fixedOwners.Contains(elementIndex) && sideBands is null && firstLine && lines.Length == 1 &&
                            (admissionAfter > 0d || spacingProfile.AppliedBeforeSpacing > 0d) &&
                            continuousColumnBand is null && currentPageFootnoteReserveHeight == 0d && !ownWrapLine &&
                            paragraph is { DrawingOwners.Count: 0, InlineReferences.Count: 0, HasParagraphBorders: false, Shading: null } &&
                            keepRules.KeepLines != true && elementIndex > keepChainEndIndex &&
                            !spacingProfile.ContextualSpacingSuppressed && paragraph.Spacing.ContextualSpacing != true &&
                            HasDistanceBasedParagraphSpacing(paragraph) &&
                            !string.IsNullOrWhiteSpace(line.Text) && DocxPlainBodyFrame.HasPlainTextContent(paragraph))
                        {
                            wrapHeight += admissionAfter;
                            carriedBefore = Math.Max(0d, spacingProfile.AppliedBeforeSpacing - spacingProfile.PendingAfterSpacing);
                        }
                        candidateTop = DocxVerticalWrapBand.ResolveCursor(verticalBands, wrapStart, wrapHeight,
                            cancellationToken, carriedBefore);
                    }
                    double? tailWrapTop = widowWrapBands is null ? null : DocxVerticalWrapBand.ResolveCursor(
                        widowWrapBands, candidateTop - occupiedLineHeight, tailAdvance, cancellationToken);
                    if (tailWrapTop is double tailTop && sideBands?.Any(band =>
                        band.AppliesToLine(candidateTop, Math.Max(sideSlotHeight, occupiedLineHeight), elementIndex) ||
                        band.AppliesToLine(tailTop, tailAdvance, elementIndex)) == true)
                    {
                        // Horizontal rewrap can change the projected tail slot.
                        candidateTop = ResolveBodyWrapCursor(wrapStart, admissionHeight);
                        tailWrapTop = null;
                    }
                    if (sideBands is not null)
                    {
                        // Remeasuring a mixed-metric line can grow its slot. Keep
                        // the tallest measurement of the unconsumed source so a
                        // width change cannot oscillate across a band's edge.
                        sideSlotHeight = Math.Max(sideSlotHeight, extraAbove + extraBelow + lineAdvance);
                        double inset = (firstLine ? textStartOffset : continuationTextStartOffset) + rightInset;
                        double continuationInset = continuationTextStartOffset + rightInset;
                        var frame = ResolveBodySideFrame(sideBands, candidateTop, sideSlotHeight, inset + 1d, elementIndex,
                            continuationInset + 1d);
                        sideRetryTop = frame.Top;
                        if (NeedsRewrap(lineIndex, frame))
                        {
                            RewrapRemainingText(lineIndex, frame);
                            lineIndex--;
                            continue;
                        }
                        if (frame.ClearTop is double clearTop && !FitsSideFrame(line, frame, inset, continuationInset))
                        {
                            // An indivisible token gets the next available frame
                            // without consuming its source inside the exclusion.
                            sideRetryTop = clearTop;
                            sideSlotHeight = 0d;
                            lineIndex--;
                            continue;
                        }
                        lineFrame = frame;
                        candidateTop = frame.Top;
                    }
                    if (ownWrapLine)
                    {
                        double beforeSpacing = spacingProfile.AppliedBeforeSpacing;
                        double? unspacedTop = beforeSpacing > 0d && paragraphSpacingScale == 1d && sideBands is null &&
                            spacingProfile.PendingAfterSpacing == 0d && beforeSpacing == spacingProfile.ParagraphBeforeSpacing &&
                            Math.Abs(candidateTop + beforeSpacing - paragraphTop) <= .000001d &&
                            DocxPlainBodyFrame.HasPlainTextContent(paragraph) ? paragraphTop : null;
                        candidateTop = ClearOwnParagraphWrap(elementIndex, candidateTop, admissionAdvance,
                            CurrentParagraphFrameBottom(admissionAfter), glyphless: string.IsNullOrWhiteSpace(line.Text),
                            canRehomeRectangle, unspacedTop);
                    }
                    if (completeFootnoteAdmission is not null)
                        RegisterInFlightFootnotesForSourceBlock(elementIndex, line.RowSpans);
                    cursorY = candidateTop;
                    double frameBottom = CurrentParagraphFrameBottom(admissionAfter);
                    bool lastLine = lineIndex == lines.Length - 1;
                    double? measuredBaselineOffset = null;
                    if (firstLine && lastLine && spacingProfile.AppliedBeforeSpacing > 0d &&
                        HasTrailingTableContextualOwner(paragraph, elementIndex))
                    {
                        var withTableMark = ResolveParagraphSpacingProfile(null, paragraph, spacingProfile.PendingAfterSpacing,
                            paragraphSpacingScale, sharesTableBoundaryStyle: true);
                        double beforeCredit = spacingProfile.AppliedBeforeSpacing - withTableMark.AppliedBeforeSpacing;
                        // Use the ordinary measured line admission before committing
                        // its shared boundary. A line still moving to a fresh frame
                        // retains the existing fresh-page spacing path.
                        if (FitsLineAdvance(admissionHeight, cursorY + beforeCredit - frameBottom))
                        {
                            cursorY += beforeCredit;
                            spacingProfile = withTableMark;
                        }
                    }
                    bool fitsFrame = (FitsLineAdvance(admissionHeight, cursorY - frameBottom) &&
                        (tailWrapTop is not double projectedTail || FitsLineAdvance(tailAdvance, projectedTail - frameBottom))) ||
                        CanKeepBareGridMark();
                    if ((!fitsFrame && (HasCurrentColumnContent() || continuousColumnBand is not null ||
                         CanDrainFootnoteReserve() || CanSkipEmptyStaticTableColumn(admissionHeight, frameBottom)) &&
                         !CanFitWithoutTrailingAutoLeading()) ||
                        (reserveTail && ShouldMoveTerminalPictureTail()))
                    {
                        AdvanceForOverflowingItem(admissionHeight, elementIndex, () => CurrentParagraphFrameBottom(admissionAfter),
                            firstLine ? spacingProfile.ParagraphBeforeSpacing : 0d);
                        TryBalanceStreamedColumnSuffix(elementIndex, lineIndex, lines);
                        if (bottomBorder is not null || boxBorder is not null || sideBands is not null ||
                            canResumeText && ResolveBodyWrapBands()?.Side is not null ||
                            NeedsRewrap(lineIndex, FullFrame()))
                        {
                            // The rejected line consumed no source. Measure it in
                            // the admitted frame before committing its metrics.
                            sideSlotHeight = 0d;
                            sideRetryTop = double.PositiveInfinity;
                            lineIndex--;
                            continue;
                        }
                        lineFrame = FullFrame();
                    }

                    bool CanKeepBareGridMark()
                    {
                        if (bodyGridPitch is null || !firstLine || !lastLine || paragraph is not
                            { DrawingOwners.Count: 0, CommentRanges.Count: 0, RevisionRanges.Count: 0,
                                Hyperlinks.Count: 0, Shading: null, HasParagraphBorders: false, HasClearTextWrappingBreak: false } ||
                            !DocxInlineLineGeometry.HasOnlyUnpaintedSpaces(paragraph)) return false;

                        // Leave the full grid advance in flow after admitting the inkless mark.
                        double offset = ResolveRawBaselineOffset();
                        double markAdvance = Math.Min(lineAdvance, Math.Max(lineBaselineHeight, offset));
                        if (!FitsLineAdvance(admissionHeight - lineAdvance + markAdvance, cursorY - frameBottom)) return false;
                        measuredBaselineOffset = offset;
                        return true;
                    }

                    bool ShouldMoveTerminalPictureTail()
                    {
                        if (drawingPositions is not [var terminal] || terminal.Source.IsParagraphStart ||
                            terminal.Offset < lines[^1].SourceTextStart || lineIndex < 2 ||
                            FindRecoverableParagraphPicture(terminal.Source.Source) is not { } drawing)
                            return false;

                        // Defer a measured widow tail only before its paragraph
                        // has crossed a physical page.
                        var first = currentItems.OfType<DocxTextLineLayout>().FirstOrDefault(item =>
                            item.SourceBlockIndex == elementIndex && item.IsFirstParagraphLine == true);
                        if (first is not { BodyLineBoxBaselineInsetPoints: not null }) return false;

                        var (baseline, inset) = GetVerticalBounds(first);
                        return CanDeferParagraphPicture(drawing, baseline + inset, admissionHeight, frameBottom);
                    }

                    bool CanFitWithoutTrailingAutoLeading()
                    {
                        if (bottomBorder is not null || line.Spans.Count == 0 || reserveTail || midLinePlan is not null || inlineMath is not null ||
                            paragraphSpacingScale != 1d || ResolveBodyWrapBands() is not null || drawingPositions.Count != 0 ||
                            currentPageFootnoteReserveHeight != 0d ||
                            lineProfile is not { Source: DocxLineHeightSource.BodySingleLineAuto, EffectiveLineSpacingFactor: double factor } ||
                            !(factor > 1d) ||
                            !DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph) || !DocxPlainBodyFrame.IsPlainParagraph(paragraph) ||
                            paragraph is not { PageBreakBefore: false, HasStyleSeparator: false, InlineReferences.Count: 0, Shading: null } ||
                            keepRules.KeepLines == true || elementIndex <= keepChainEndIndex ||
                            textMeasurer is not DocxFontPlanTextMeasurer fontPlan) return false;

                        double footerDisplacement = ResolveBodyFooterDisplacement();
                        if (frameBottom != page.MarginBottom + footerDisplacement) return false;

                        if (footerDisplacement == 0d && page.ColumnFrames.Count > 1)
                        {
                            // A natural column break can end the current fragment
                            // without charging leading intended for the next line.
                            if (OoxBoolean.IsOff(page.SectionProperties.ColumnEqualWidthValue) || bodyGridPitch is not null ||
                                paragraph.HasParagraphBorders || paragraph.HasClearTextWrappingBreak ||
                                string.IsNullOrWhiteSpace(line.Text) || line.Text.Contains('\t')) return false;
                        }
                        else if (!lastLine || paragraph.Runs.Any(run => run.Text.AsSpan().ContainsAny('\t', '\n', '\r')))
                            return false;

                        if (footerDisplacement == 0d && (page.HasFixedBottomMargin || continuousColumnBand is not null || hasNormalNotes ||
                            !FitsLineAdvance(lineProfile.LineHeight / factor, cursorY - frameBottom))) return false;

                        // Keep the full flow advance for following content and
                        // also verify that the final emitted glyphs clear the edge.
                        double offset = ResolveRawBaselineOffset();
                        double baseline = cursorY - offset;
                        const double emissionRounding = .001d;
                        if (!(baseline > frameBottom + emissionRounding)) return false;
                        foreach (var span in line.Spans)
                        {
                            if (!fontPlan.TryMeasurePlainTextInkDescent(span, out double descent) ||
                                baseline - descent <= frameBottom + emissionRounding) return false;
                        }
                        measuredBaselineOffset = offset;
                        return true;
                    }

                    double ResolveRawBaselineOffset()
                    {
                        // Minimum slots retain their source baseline bearing
                        // while their occupied advance uses the printed frame.
                        IDocxTextMeasurer? baselineMeasurer = scalesMinimumBodyAdvance ? unscaledTextMeasurer : textMeasurer;
                        double? bodyHheaAscender = DocxLineMetrics.ResolveHheaAscenderPoints(metricParagraph, baselineMeasurer as IDocxLineMetricsProvider);
                        double? bodyTierAMax = DocxLineMetrics.ResolveBodyTierAMaxPoints(metricParagraph, baselineMeasurer);
                        double offset = lineTypographicInset ?? DocxLineMetrics.ResolveBodyBaselineOffset(
                            lineFontSize, lineBaselineHeight, IsExactLineSpacing(effective), bodyHheaAscender, bodyTierAMax);
                        offset += sourceMinimumLeading;
                        if (bodyGridPitch is not null) offset += (lineAdvance - lineBaselineHeight) / 2d;
                        if (HasNoSpacingElement(effective) && Math.Abs(paragraphFontSize - 11d) < 0.000000001d)
                        {
                            // Office A/B (w18/w20/w21/w26/w29/w32 untokened probes, Word-COM
                            // rendered): bare 11pt paragraphs (no w:spacing element, max
                            // nominal size 11 including footnote marks) place baselines 0.12
                            // deeper with identical boxes (doc-start first baselines minus
                            // 0.12 at top 72 and 144; mixed mid-doc edges plus 0.09 and
                            // minus 0.09 with page totals preserved; phantom-before refuted
                            // by the shrunken following gap). Other sizes keep legacy
                            // placement (10/12/14/20pt bare match the tokened model to
                            // 0.06); w:line-only paragraphs keep legacy placement
                            // (explicit-rule first-gap anomaly persists); serif residuals
                            // (Times exact, Georgia minus 0.24) await the font-by-size
                            // inset matrix program.
                            offset += UntokenedParagraphBaselineExtraPoints;
                        }
                        return offset;
                    }

                    cursorY -= extraAbove;
                    double rawBaselineOffset = measuredBaselineOffset ?? ResolveRawBaselineOffset();
                    double baselineOffset = rawBaselineOffset;
                    // An exact paragraph starting a printed continuation page
                    // retains the document's body origin; choosing its tall box
                    // as a new anchor would leave the first line too low.
                    firstBodyLineBaselineOffset ??= UsesPrintedBodyFrame() && scalesExactBodyAdvance
                        ? firstDocumentBodyBaselineOffset ?? rawBaselineOffset : rawBaselineOffset;
                    firstDocumentBodyBaselineOffset ??= rawBaselineOffset;
                    if (scaleBaselineOffsetTransitions && firstBodyLineBaselineOffset is { } firstOffset)
                    {
                        // RV06 pagination probe (edge-mixed15, Word 16.0): under a
                        // word-compatible print scale, Office scales whole pitches
                        // including the font-size offset transition, while the
                        // renderer leaves transitions unscaled (12->15 exceeds by
                        // 0.75, 15->12 undershoots by 0.76 at scale 0.758). The
                        // block-first inset stays unscaled on both sides, so each
                        // line corrects against the block-first offset; per-line
                        // chaining would leak second differences across runs.
                        // Same-size lines self-zero and other modes keep legacy.
                        baselineOffset -= (baselineOffset - firstOffset) * (1d - paragraphSpacingScale);
                    }
                    double inlineWidth = (midLinePlan?.LineImageWidths[lineIndex] ?? 0d) +
                        (inlineMath?.LineIndex == lineIndex ? inlineMath.Width : 0d);
                    var followingFragments = line.FollowingFragments;
                    var (lineShape, lineX, availableWidth, terminalTab) = ShapeFragment(line, lineFrame.X, lineFrame.Width,
                        firstLine, lastLine && followingFragments.Count == 0, inlineWidth,
                        ordinaryBodyLine: wrapBands is null && followingFragments.Count == 0);
                    paragraphWidth = availableWidth;
                    if (followingFragments.Count != 0)
                    {
                        var text = new System.Text.StringBuilder(lineShape.Text);
                        var segments = new List<DocxTextSegmentLayout>(lineShape.Segments);
                        double endX = lineShape.X + lineShape.Width;
                        for (int fragment = 0; fragment < followingFragments.Count; fragment++)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            var interval = lineFrame.GetInterval(fragment + 1);
                            var shape = ShapeFragment(followingFragments[fragment], interval.X, interval.Width,
                                false, lastLine && fragment == followingFragments.Count - 1, 0d).Shape;
                            text.Append(shape.Text);
                            segments.AddRange(shape.Segments);
                            endX = shape.X + shape.Width;
                        }
                        lineShape = lineShape with
                        {
                            Text = text.ToString(),
                            Width = endX - lineShape.X,
                            Segments = segments
                        };
                    }
                    IReadOnlyList<DocxTextSegmentLayout> emissionSegments = lineShape.Segments;
                    DocxEquationLayout? lineMath = null;
                    if (inlineMath?.LineIndex == lineIndex)
                    {
                        double before = MeasureMidLineBeforeWidth(line.Spans, inlineMath.LineCharOffset, paragraph,
                            firstLine, lineIndex == lines.Length - 1, paragraphWidth, paragraphFontSize, textMeasurer,
                            line.TabStopsOverride ?? paragraphTabs, defaultParagraphTab,
                            CurrentPageNumber(), inlineMath.Width);
                        emissionSegments = ShiftSegmentsPastMidLineImages(emissionSegments, line.Spans, paragraph, firstLine,
                            lineX, [(before, inlineMath.Width)]);
                        lineMath = new DocxEquationLayout(inlineMath.Math, lineX + before, cursorY - baselineOffset,
                            paragraphSpacingScale, elementIndex, paragraph);
                    }
                    List<DocxInlineImageLayout>? lineImages = null;
                    List<(double BoundaryX, double Shift)>? imageShifts = null;
                    if (midLinePlan is not null && midLinePlan.ImagesByLine[lineIndex].Count != 0)
                    {
                        double textBaselineY = cursorY - baselineOffset;
                        imageShifts = new List<(double BoundaryX, double Shift)>();
                        lineImages = new List<DocxInlineImageLayout>();
                        foreach (DocxMidLineImage placed in midLinePlan.ImagesByLine[lineIndex])
                        {
                            double beforeWidth = MeasureMidLineBeforeWidth(line.Spans, placed.LineCharOffset, paragraph,
                                firstLine, lastLine, paragraphWidth, paragraphFontSize, textMeasurer,
                                line.TabStopsOverride ?? paragraphTabs, defaultParagraphTab, CurrentPageNumber(), midLinePlan.LineImageWidths[lineIndex]);
                            imageShifts.Add((beforeWidth, placed.Width));
                            // RV05 calibration (Word 16.0 fnimg probe): Office image bottoms sit
                            // at the text baseline, so midline images anchor by the line baseline
                            // instead of hanging a full height below it (cell path precedent).
                            lineImages.Add(new DocxInlineImageLayout(
                                placed.Image,
                                lineX + beforeWidth + placed.AdvanceBefore,
                                textBaselineY,
                                placed.Width,
                                placed.Height,
                                pages.Count + 1,
                                SourceBlockIndex: elementIndex,
                                SourceParagraphIndex: 0, Story: null)
                            { LineFrame = DocxPictureLineFrame.FromLine(cursorY, lineHeight, extraAbove, lineIndex == lines.Length - 1 ? spacingProfile.ParagraphAfterSpacing : 0d) });
                        }

                        emissionSegments = ShiftSegmentsPastMidLineImages(lineShape.Segments, line.Spans, paragraph, firstLine, lineX, imageShifts);
                    }

                    bool usesPrintedNaturalPaint = UsesPrintedBodyFrame() &&
                        (scalesMinimumBodyAdvance || lineHeightProfile.Source == DocxLineHeightSource.BodySingleLineAuto &&
                            DocxPlainBodyFrame.IsPlainParagraph(paragraph));
                    var placedLine = new DocxTextLineLayout(
                        lineShape.Text,
                        firstRun,
                        lineFontSize,
                        lineShape.X,
                        cursorY - baselineOffset,
                        lineShape.Width + (inlineMath?.LineIndex == lineIndex ? inlineMath.Width : 0d),
                        emissionSegments,
                        SourceBlockIndex: elementIndex,
                        SourceParagraphIndex: 0,
                        SourceLineIndex: lineIndex,
                        LineHeight: lineAdvance,
                        AppliedBeforeSpacing: firstLine ? spacingProfile.AppliedBeforeSpacing : 0d,
                        IsFirstParagraphLine: firstLine,
                        EndsWithIntraTokenBreak: (followingFragments.Count == 0 ? line : followingFragments[^1]).EndsWithIntraTokenBreak,
                        SingleLineHeight: lineProfile.SingleLineHeight,
                        ListLabelSingleLineHeight: lineProfile.ListLabelSingleLineHeight,
                        BodyWindowsLineHeight: lineProfile.BodyWindowsLineHeight,
                        ListLabelWindowsLineHeight: lineProfile.ListLabelWindowsLineHeight,
                        EffectiveLineSpacingFactor: lineProfile.EffectiveLineSpacingFactor,
                        LineHeightSource: lineProfile.Source,
                        PendingAfterSpacing: firstLine ? spacingProfile.PendingAfterSpacing : null,
                        ParagraphBeforeSpacing: firstLine ? spacingProfile.ParagraphBeforeSpacing : null,
                        ParagraphAfterSpacing: firstLine ? spacingProfile.ParagraphAfterSpacing : null,
                        ContextualSpacingSuppressed: firstLine ? spacingProfile.ContextualSpacingSuppressed : null,
                        SourceParagraph: paragraph,
                        Story: DocxStoryId.Body(), EmitsTerminalParagraphMark: false,
                        // RV05 floatbox probe (Word COM reference edge-floatbox):
                        // paragraph-relative boxes anchor to the paragraph top, which is
                        // the first baseline plus the first-line inset, not plus the font
                        // size. Only body first lines carry it; other paths keep legacy
                        // bounds until separately probed.
                        FirstLineInsetPoints: firstLine ? (double?)baselineOffset : null)
                    {
                        FrameOriginOffsetX = lineFrame.X - lineShape.X,
                        LineEndTabLeaders = terminalTab is { Leader: { } leader } tab ? [(tab.EndOffset, leader)] :
                            firstLine && lastLine && followingFragments.Count == 0
                                ? ResolveBlankTabLeaders(paragraph, line, availableWidth, paragraphTabs, defaultParagraphTab, cancellationToken) : [],
                        WrapGapOffsetsX = followingFragments.Count == 0 ? [] : lineFrame.MeasureGapOffsets(lineShape.X),
                        HorizontalRuleFrame = firstLine && paragraph.HorizontalRule is { } rule && lineFrame.Width > 0d
                            ? CreateParagraphHorizontalRuleFrame(rule, lineFrame.X, lineFrame.Width, lineShape.X,
                                lineAdvance, paragraphSpacingScale)
                            : null,
                        ParagraphTopBorderFrame = !startsBorderGroup || groupedBorder is null ? null :
                            CreateParagraphTopBorderFrame(paragraph, groupedBorder, lineFrame.X, lineFrame.Width, lineShape.X, baselineOffset),
                        ParagraphBottomBorderFrame = bottomBorder is null ? null : CreateParagraphBottomBorderFrame(
                            paragraph, bottomBorder, lineFrame.X, lineFrame.Width, lineShape.X,
                            baselineOffset - lineAdvance - extraBelow),
                        ParagraphLeftBorderFrame = leftBorder is null || wrapBands is not null ||
                            lineProfile.Source != DocxLineHeightSource.ExactLineSpacing
                            ? null : CreateParagraphLeftBorderFrame(paragraph, leftBorder, lineFrame.X, lineFrame.Width,
                                lineShape.X, baselineOffset, lineAdvance),
                        ParagraphBoxBorderFrame = paintedBoxBorder is null ? null : CreateParagraphBoxBorderFrame(
                            paragraph, paintedBoxBorder, lineFrame.X, lineFrame.Width, lineShape.X, baselineOffset, lineAdvance),
                        ClosesParagraphBoxBorderGroup = groupedBorder is { EnclosesGroup: true } &&
                            elementIndex == groupedParagraphBorderEnd,
                        DrawingTextPositions = PlaceDrawingTextPositions(drawingPositions, ref nextDrawingPosition,
                            lineIndex + 1 < lines.Length ? lines[lineIndex + 1].SourceTextStart : int.MaxValue,
                            lineShape.X, lineShape.Width, baselineOffset, emissionSegments, cancellationToken),
                        ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, HasFollowingParagraphShading(document.BodyElements, elementIndex), lineFrame.X, lineFrame.Width, lineShape.X,
                            (usesPrintedNaturalPaint ? (rawBaselineOffset - sourceMinimumLeading) * paragraphSpacingScale
                                : baselineOffset - sourceMinimumLeading) + extraAbove,
                            lineAdvance - sourceMinimumLeading * paragraphSpacingScale + extraAbove + extraBelow, paragraphSpacingScale,
                            lineIndex == lines.Length - 1 ? spacingProfile.ParagraphAfterSpacing : 0d,
                            firstLine ? ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile) : 0d),
                        InlineObjectEndOffsetX = lineMath is null ? null : lineMath.X + inlineMath!.Width - lineShape.X,
                        // Baseline transitions already consume printed spacing.
                        // Retain their source-frame displacement so the page
                        // origin does not scale an exact/kept slot a second time.
                        SourceBaselineOffset = rawBaselineOffset - baselineOffset +
                            (scalesMinimumBodyAdvance && firstLine ? spacingProfile.AppliedBeforeSpacing * (1d / paragraphSpacingScale - 1d) : 0d) +
                            (IsExactLineSpacing(effective) || midLinePlan is null ? 0d :
                                Math.Max(0d, midLinePlan.SourceShiftAboveHeights[lineIndex] - extraAbove)),
                        UsesUniformBodyTypographicBaseline = lineTypographicInset is not null,
                        BodyLineBoxBaselineInsetPoints = scalesMinimumBodyAdvance || lineHeightProfile.Source is DocxLineHeightSource.ExactLineSpacing or DocxLineHeightSource.BodySingleLineAuto
                            ? rawBaselineOffset * paragraphSpacingScale : null,
                        BodyLineBoxHeightPoints = lineHeightProfile.Source switch
                        {
                            DocxLineHeightSource.ExactLineSpacing => baselineLineHeight * paragraphSpacingScale,
                            DocxLineHeightSource.BodySingleLineAuto => lineAdvance,
                            DocxLineHeightSource.AtLeastLineSpacing when scalesMinimumBodyAdvance => lineHeight,
                            _ => null
                        }
                    };
                    if (firstLine && lastLine && lineImages is null && lineMath is null &&
                        ShouldMoveReferenceWithFootnoteHead(placedLine, cursorY - lineAdvance - admissionAfter))
                    {
                        AdvanceColumnOrPage();
                        RegisterInFlightFootnotesForSourceBlock(elementIndex);
                        lineIndex--;
                        continue;
                    }

                    bool ShouldMoveReferenceWithFootnoteHead(DocxTextLineLayout owner, double bodyFlowBottom)
                    {
                        if (paragraph.InlineReferences.Count != 1 || completeFootnoteAdmission is not null ||
                            paragraphSpacingScale != 1d || page.ColumnFrames.Count != 1 || !HasCurrentColumnContent() ||
                            !page.PageSettings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom ||
                            !document.Settings.FootnoteReferenceSettings.PlacesSectionFootnotesAtPageBottom ||
                            HasStaticSectionContent(page.PageSettings) || ResolveBodyWrapBands() is not null ||
                            drawingPositions.Count != 0 || currentPageFootnoteReserveHeight != 0d ||
                            projectedNotePageShifts is not null || paragraph.Shading is not null ||
                            followingBreakSpillParagraph is not null || !DocxPlainBodyFrame.HasPlainTextContent(paragraph) ||
                            keepRules.KeepLines == true || elementIndex <= keepChainEndIndex ||
                            inFlightNotes.Count != 1 || paragraph.InlineReferences[0] is not
                                { Kind: DocxRelatedStoryKind.Footnote, Id: { } noteId, SourceRunIndex: >= 0,
                                    CustomMarkText: null, RestoresDeletedCustomMark: false, Revision: null, Revisions.Count: 0 } reference ||
                            !inFlightNotes.TryGetValue((reference.Kind, noteId), out var note) ||
                            note is not { PlacedLineCount: 0, SeparatorPlaced: false, SeparatorLayout: { } separator } ||
                            note.SourceBlockIndex != elementIndex || !ReferenceEquals(note.Location.SourceParagraph, paragraph) ||
                            !owner.Segments.Any(segment => segment.SourceTextRunIndex == reference.SourceRunIndex &&
                                reference.TextOffsetInRun >= Math.Max(0, segment.SourceTextOffsetInRun) &&
                                reference.TextOffsetInRun - Math.Max(0, segment.SourceTextOffsetInRun) < segment.Text.Length))
                            return false;

                        // The measured line and note head can be translated only
                        // into the same usable frame with no fresh-page exclusions.
                        var fresh = ResolveSectionGeometry(document, activeSectionSettings, reserveMarkupMargin,
                            retuneReserveToPrintScale, reservePrintScale, pageNumber: pages.Count + 2);
                        if (!HasMatchingSectionPageBox(page, fresh) || !page.ColumnFrames.SequenceEqual(fresh.ColumnFrames) ||
                            FootnoteStoryLayoutWidth(page) != FootnoteStoryLayoutWidth(fresh) ||
                            HasStaticSectionContent(fresh.PageSettings) ||
                            floatingWrapBandsByPage?.GetValueOrDefault(ProjectCurrentPageNumber())?.ColumnBands is [not null, ..])
                            return false;

                        // Only the measured line being admitted owns this note.
                        // Preview its existing placement frame before consuming it.
                        currentItems.Add(owner);
                        bool move = ShouldKeepFreshFootnoteHeadWithReference(CreatePageFrame(currentItems), bodyFlowBottom,
                            fresh.Height - fresh.MarginTop - cursorY, note, separator, separatorMeasurerForNotes, cancellationToken);
                        currentItems.RemoveAt(currentItems.Count - 1);
                        return move;
                    }

                    if (usesPrintedNaturalPaint)
                        placedLine = JoinPrintedParagraphShading(currentItems, placedLine, spacingProfile);
                    currentItems.Add(placedLine);
                    if (lineImages is not null)
                    {
                        currentItems.AddRange(lineImages);
                    }
                    if (lineMath is not null) { currentItems.Add(lineMath); }
                    activeColumnHasContent = true;
                    firstLine = false;
                    sideSlotHeight = 0d;
                    sideRetryTop = double.PositiveInfinity;
                    cursorY -= lineAdvance + extraBelow + borderAdvance;
                }

                // RV06: break-adjacent spacing rows (Word 16.0 spill-matrix and
                // trailing-space probes, plus the row-end matrix): every non-empty
                // text-only body paragraph keeps exactly one row-end space beyond
                // authored trailing on its last wrapped line (clean-ending lines
                // already carry it from the wrap pipeline, break or not), and a
                // paragraph immediately followed by a break-only page-break
                // paragraph additionally carries a two-space spill row on the same
                // page past the after-spacing gap (second space at body-left plus
                // 144 design points). Content-independent across clean, trailing
                // (one or three spaces) and comment-range paragraphs. Scoped to
                // text-only body paragraphs (hand-built null breaks and inline
                // splits stay open for spill, as do centered/right and table-cell
                // patterns).
                int breakSpillLineIndex = FindBreakSpillLineIndex(currentItems, paragraph);
                bool breakParagraphHasVisibleText = textSpans.Any(static span => span.Text.Any(static character => !char.IsWhiteSpace(character)));
                // Spill sizing probes (Word COM references edge-spillsrc-break14/docdef16):
                // row-end and spill spaces resolve at pilcrow size through the style cascade
                // (a 9pt marker carries 12pt spills; the tabbed second spill space follows
                // the break pilcrow at 14), not at direct run size. Null pilcrows keep the
                // legacy run sizes (synthetic paragraphs).
                double markerPilcrowSize = paragraph.ParagraphMarkFontSize ?? paragraphFontSize;
                double markerSpaceWidth = textMeasurer.MeasureText(firstRun, " ", markerPilcrowSize);
                if (paragraph.Images.Count == 0 &&
                    paragraph.InlineTextBoxes.Count == 0 &&
                    lines.Length > 0 &&
                    lines[^1].Text.EndsWith(' ') &&
                    breakParagraphHasVisibleText &&
                    breakSpillLineIndex >= 0)
                {
                    DocxTextLineLayout breakLastLine = (DocxTextLineLayout)currentItems[breakSpillLineIndex];
                    var breakRowEndSegment = new DocxTextSegmentLayout(
                        " ",
                        firstRun,
                        breakLastLine.X + breakLastLine.Width,
                        markerSpaceWidth,
                        markerPilcrowSize,
                        0d,
                        0d,
                        DocxTextStateCharacterSpacingSource.None,
                        true,
                        -1,
                        0,
                        DocxTextSegmentRole.BreakSpill);
                    currentItems[breakSpillLineIndex] = breakLastLine with
                    {
                        Text = breakLastLine.Text + " ",
                        Width = breakLastLine.Width + markerSpaceWidth,
                        Segments = [.. breakLastLine.Segments, breakRowEndSegment],
                    };
                }

                if (paragraph.Images.Count == 0 &&
                    paragraph.InlineTextBoxes.Count == 0 &&
                    lines.Length > 0 &&
                    followingBreakSpillParagraph is { } nextBreakParagraph && breakSpillLineIndex >= 0)
                {
                    // Office sets the spill row past the paragraph after-spacing gap,
                    // not on the immediate next line slot.
                    double breakSpillAfterSpacing = spacingProfile.ParagraphAfterSpacing;
                    double breakSpillX = x + continuationTextStartOffset;
                    double breakSpillTabX = breakSpillX + 144d * paragraphSpacingScale;
                    double breakPilcrowSize = nextBreakParagraph.ParagraphMarkFontSize ?? GetParagraphFontSize(nextBreakParagraph);
                    double breakSpaceWidth = textMeasurer.MeasureText(firstRun, " ", breakPilcrowSize);
                    double breakSpillBaseline = DocxLineMetrics.ResolveBodyBaselineOffset(breakPilcrowSize, lineHeight, IsExactLineSpacing(effective));
                    if (HasNoSpacingElement(effective) && Math.Abs(breakPilcrowSize - 11d) < 0.000000001d)
                    {
                        breakSpillBaseline += UntokenedParagraphBaselineExtraPoints;
                    }

                    // Fragment-threshold case (Word COM reference on
                    // docx-ladder-03-table-row-fragment-threshold): markerB spill paints
                    // below the bottom margin on our p2 while Office carries it to the
                    // p3 fragment top. An overflowing spill turns the page like any
                    // other overflowing item instead of painting below the margin; fit
                    // accounting stays zero-consumption so the following break still
                    // fits on the fresh page.
                    double spillHeight = breakSpillAfterSpacing + lineHeight;
                    double spillBottom = CurrentParagraphFrameBottom();
                    cursorY = ResolveBreakSpacingCursor(cursorY, spillHeight, spillBottom);
                    bool breakSpillTurnedPage = cursorY - spillHeight < spillBottom &&
                        (HasCurrentColumnContent() || CanDrainFootnoteReserve());
                    if (breakSpillTurnedPage)
                    {
                        AdvanceForOverflowingItem(lineHeight, elementIndex, () => CurrentParagraphFrameBottom());
                    }
                    // Turned spills open the fresh page with a plain first-line inset:
                    // uniform 11.3pt at 12pt across auto/exact probes and Aptos/Arial faces
                    // (face-independent 0.94em: both spill spaces share one Y across faces with
                    // different hhea ascenders, and exact-24 continuations would sit 7.9 deeper).
                    double breakSpillBaselineY = breakSpillTurnedPage
                        ? cursorY - breakPilcrowSize * DocxLineMetrics.WordAutoLineBaselineOffsetEm
                        : cursorY - breakSpillAfterSpacing - breakSpillBaseline;

                    currentItems.Add(new DocxTextLineLayout(
                        "  ",
                        firstRun,
                        breakPilcrowSize,
                        breakSpillX,
                        breakSpillBaselineY,
                        (breakSpillTabX - breakSpillX) + breakSpaceWidth,
                        [
                            new DocxTextSegmentLayout(
                                " ",
                                firstRun,
                                breakSpillX,
                                markerSpaceWidth,
                                markerPilcrowSize,
                                0d,
                                0d,
                                DocxTextStateCharacterSpacingSource.None,
                                true,
                                -1,
                                0,
                                DocxTextSegmentRole.BreakSpill),
                            new DocxTextSegmentLayout(
                                " ",
                                firstRun,
                                breakSpillTabX,
                                breakSpaceWidth,
                                breakPilcrowSize,
                                0d,
                                0d,
                                DocxTextStateCharacterSpacingSource.None,
                                true,
                                -1,
                                0,
                                DocxTextSegmentRole.BreakSpill),
                        ],
                        SourceBlockIndex: elementIndex,
                        SourceParagraphIndex: 0,
                        SourceLineIndex: lines.Length,
                        LineHeight: lineHeight,
                        AppliedBeforeSpacing: 0d,
                        IsFirstParagraphLine: false,
                        EndsWithIntraTokenBreak: lines[^1].EndsWithIntraTokenBreak,
                        SingleLineHeight: lineHeightProfile.SingleLineHeight,
                        ListLabelSingleLineHeight: lineHeightProfile.ListLabelSingleLineHeight,
                        BodyWindowsLineHeight: lineHeightProfile.BodyWindowsLineHeight,
                        ListLabelWindowsLineHeight: lineHeightProfile.ListLabelWindowsLineHeight,
                        EffectiveLineSpacingFactor: lineHeightProfile.EffectiveLineSpacingFactor,
                        LineHeightSource: lineHeightProfile.Source,
                        PendingAfterSpacing: null,
                        ParagraphBeforeSpacing: null,
                        ParagraphAfterSpacing: null,
                        ContextualSpacingSuppressed: null,
                        SourceParagraph: paragraph,
                        Story: DocxStoryId.Body(), EmitsTerminalParagraphMark: false));
                    // Ladder-03 row-fragment case (Word COM reference): break-adjacent
                    // spacing rows emit without consuming page fit. Consuming a line box
                    // here shrinks the sliver below the following break advance and turns
                    // a phantom empty page, while Office absorbs the spill row (probe B
                    // starts p2 with no phantom). The row is already placed above, so
                    // only the cursor advance is skipped.
                }
            }
            else if (paragraph.Images.Count == 0 && paragraph.InlineTextBoxes.Count == 0)
            {
                bool ownsRectangle = CanPlaceHiddenBodyAnchor(out bool moveWithKeptSuccessor);
                if (moveWithKeptSuccessor) AdvanceColumnOrPage();
                double advance = ownsRectangle ? 0d : lineHeight;
                cursorY = ResolveBodyWrapCursor(cursorY, advance);
                if (paragraphWraps is not null && paragraph is { ListLabel: null, InlineReferences.Count: 0, FieldReferences.Count: 0 })
                    cursorY = ClearOwnParagraphWrap(elementIndex, cursorY, lineHeight, CurrentParagraphFrameBottom(), glyphless: true);
                if (cursorY - advance < CurrentParagraphFrameBottom() &&
                    (HasCurrentColumnContent() || continuousColumnBand is not null || CanDrainFootnoteReserve()))
                {
                    AdvanceForOverflowingItem(advance, elementIndex, () => CurrentParagraphFrameBottom(), spacingProfile.ParagraphBeforeSpacing);
                }

                cursorY -= ResolveListLabelFirstLineExtraLeading(paragraph, paragraphFontSize, textMeasurer);
                // A consumed paragraph slot owns geometry even when no glyphs
                // can be measured. Floating drawings and other source anchors
                // must still find its page and bounds without acquiring a font.
                double baselineOffset = DocxLineMetrics.ResolveBodyBaselineOffset(paragraphFontSize, baselineLineHeight, IsExactLineSpacing(effective));
                if (bodyGridPitch is not null)
                {
                    baselineOffset = DocxLineMetrics.ResolveBodyBaselineOffset(paragraphFontSize, baselineLineHeight, false,
                        DocxLineMetrics.ResolveHheaAscenderPoints(paragraph, textMeasurer as IDocxLineMetricsProvider),
                        DocxLineMetrics.ResolveBodyTierAMaxPoints(paragraph, textMeasurer)) + (lineHeight - baselineLineHeight) / 2d;
                }
                DocxTextRun styleRun = paragraph.Runs.FirstOrDefault() ?? DocxImplicitParagraphElement.CreateParagraphMarkRun(paragraphFontSize);
                currentItems.Add(new DocxTextLineLayout(
                    string.Empty, styleRun, paragraphFontSize, x, cursorY - baselineOffset, 0d, [],
                    SourceBlockIndex: elementIndex, SourceParagraphIndex: 0, SourceLineIndex: 0, Story: DocxStoryId.Body(),
                    LineHeight: advance, AppliedBeforeSpacing: spacingProfile.AppliedBeforeSpacing, IsFirstParagraphLine: true,
                    EndsWithIntraTokenBreak: false, SingleLineHeight: null, ListLabelSingleLineHeight: null,
                    BodyWindowsLineHeight: null, ListLabelWindowsLineHeight: null, EffectiveLineSpacingFactor: null,
                    PendingAfterSpacing: null,
                    ParagraphBeforeSpacing: spacingProfile.ParagraphBeforeSpacing, ParagraphAfterSpacing: spacingProfile.ParagraphAfterSpacing,
                    ContextualSpacingSuppressed: spacingProfile.ContextualSpacingSuppressed,
                    SourceParagraph: paragraph, LineHeightSource: lineHeightProfile.Source,
                    EmitsTerminalParagraphMark: false, FirstLineInsetPoints: baselineOffset)
                { OwnsHiddenAnchorRectangle = ownsRectangle });
                cursorY -= advance;
                activeColumnHasContent = true;

                bool CanPlaceHiddenBodyAnchor(out bool moveWithKeptSuccessor)
                {
                    moveWithKeptSuccessor = false;
                    if (hiddenBodyAnchorRectangles?.GetValueOrDefault(elementIndex) is not { Revisions.Count: 0 } rectangle ||
                        paragraphSpacingScale != 1d ||
                        !HasCurrentColumnContent() || hasNormalNotes || ResolveBodyWrapBands() is not null ||
                        !HasDistanceBasedParagraphSpacing(paragraph) || spacingProfile.AppliedBeforeSpacing != 0d ||
                        spacingProfile.ParagraphAfterSpacing != 0d || elementIndex <= keepChainEndIndex || keepRules.KeepLines == true || elementIndex + 1 >= document.BodyElements.Count ||
                        ReadEmuPoints(rectangle.ExtentCyValue) is not (> 0d and double height) ||
                        ReadEmuPoints(rectangle.ExtentCxValue) is not (> 0d and double extentWidth) ||
                        ReadEmuPoints(rectangle.HorizontalOffsetValue) is not (>= 0d and double offset) ||
                        cursorY > page.Height)
                        return false;

                    DocxBodyElement following = document.BodyElements[elementIndex + 1];
                    bool columnOwner = rectangle.EffectiveHorizontalRelativeFromValue == "column";
                    if (columnOwner)
                    {
                        if (continuousColumnBand is not { Columns.Count: 2 } band || activeColumnIndex != 0 ||
                            balancedColumnPlan?.RightStartBlockIndex != elementIndex + 1 ||
                            following is not DocxManualBreakElement { SourceKind: DocxBreakSourceKind.RunBreak,
                                Value: "column", BreakCount: 1, OutgoingEmptyLine: not null } ||
                            offset + extentWidth > band.Columns[0].Width)
                            return false;
                    }
                    else if (page.ColumnFrames.Count != 1 || continuousColumnBand is not null) return false;

                    var reference = columnOwner ? new DocxAnchorReferenceFrame(x, x + width)
                        : new DocxAnchorReferenceFrame(page.MarginLeft, page.Width - page.MarginRight);
                    if (ResolveHorizontalPlacement(reference, extentWidth, null, offset).Position is not double left ||
                        left < 0d || left + extentWidth > page.Width) return false;

                    double frameBottom = CurrentParagraphFrameBottom();
                    bool fitsHere = cursorY - height >= frameBottom &&
                        currentItems.LastOrDefault() is DocxTextLineLayout previous &&
                        (previous.X + previous.Width <= left || PlainLineInkClearsRectangle(previous, cursorY, above: true));

                    if (columnOwner)
                    {
                        if (!fitsHere) return false;
                        foreach (DocxTextLineLayout line in currentItems.OfType<DocxTextLineLayout>())
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (line.X < left + extentWidth && line.X + line.Width > left &&
                                !PlainLineInkClearsRectangle(line, cursorY, above: true)) return false;
                        }
                        return true;
                    }
                    // An explicit following break belongs to the next text
                    // paragraph; the glyphless owner stays on its current sheet.
                    if (following is DocxPageBreakElement { SourceKind: DocxBreakSourceKind.PageBreakBefore }) return fitsHere;
                    if (following is not DocxParagraphElement { Revisions.Count: 0, Paragraph: { } next } ||
                        textMeasurer is null || !IsPlainKeepChainParagraph(next) ||
                        next is not { SpacingBeforePoints: 0d, SpacingAfterPoints: 0d, DrawingOwners.Count: 0,
                            InlineReferences.Count: 0, Shading: null, HasParagraphBorders: false, FieldReferences.Count: 0,
                            KeepRules.KeepNext: not true } ||
                        !HasDistanceBasedParagraphSpacing(next) || !IsExactLineSpacing(next.EffectiveProperties))
                        return false;

                    bool kept = next.KeepRules.KeepLines == true;
                    if (kept
                        ? !CanRehomeOwnWrapRectangle(height, frameBottom) ||
                            floatingWrapBandsByPage?.GetValueOrDefault(ProjectCurrentPageNumber())?.ColumnBands is [not null, ..] ||
                            next.Runs.Any(run => run.Text.Contains('\t')) ||
                            !next.Runs.Any(run => !run.EffectiveProperties.Hidden && !string.IsNullOrWhiteSpace(run.Text))
                        : !fitsHere || left < x + width - GetParagraphRightInset(next, 1d))
                        return false;

                    double required = EstimateParagraphContentHeight(next, width, textMeasurer, defaultTabStopPoints,
                        CurrentPageNumber(), 1d, scaleExactBodyAdvances: false, cancellationToken: cancellationToken,
                        allowJustifiedSpaceCompression: document.Settings.CompatibilityMode == 15, wrapDefaultTabsAtEdge: true,
                        requireCompleteTextWidth: true, rightInkLimit: kept ? left - x : null);
                    bool successorFitsHere = FitsLineAdvance(required, cursorY - frameBottom);
                    if (!kept) return successorFitsHere;

                    // Ignore the hidden mark when testing the need to move.
                    // If the complete kept paragraph fits here, or cannot fit
                    // the matching fresh frame, retain the earlier fallback.
                    moveWithKeptSuccessor = !successorFitsHere &&
                        FitsLineAdvance(required, page.Height - page.MarginTop - frameBottom);
                    return moveWithKeptSuccessor;
                }
            }

            for (int imageIndex = 0; imageIndex < paragraph.Images.Count; imageIndex++)
            {
                DocxInlineImage image = paragraph.Images[imageIndex];
                if (midLinePlan?.PlacedMask[imageIndex] == true)
                {
                    continue;
                }
                cancellationToken.ThrowIfCancellationRequested();
                var (imageWidth, imageHeight) = ResolveInlineImageSize(image, width, paragraphSpacingScale);
                cursorY = ResolveBodyWrapCursor(cursorY, imageHeight);

                if (cursorY - imageHeight < CurrentFrameBottom() && (HasCurrentColumnContent() || CanDrainFootnoteReserve()))
                {
                    AdvanceForOverflowingItem(imageHeight, elementIndex);
                }

                double imageX = effective.Alignment switch
                {
                    DocxTextAlignment.Center => x + Math.Max(0, width - imageWidth) / 2d,
                    DocxTextAlignment.Right => x + Math.Max(0, width - imageWidth),
                    _ => x
                };
                currentItems.Add(new DocxInlineImageLayout(
                    image,
                    imageX,
                    cursorY - imageHeight,
                    imageWidth,
                    imageHeight,
                    pages.Count + 1,
                    SourceBlockIndex: elementIndex,
                    SourceParagraphIndex: 0, Story: null)
                { SourceParagraph = paragraph,
                    ParagraphShadingFrame = CreateParagraphShadingFrame(paragraph, HasFollowingParagraphShading(document.BodyElements, elementIndex), x, width, imageX,
                        imageHeight, imageHeight, paragraphSpacingScale, spacingProfile.ParagraphAfterSpacing,
                        textSpans.Count == 0 && imageIndex == 0 ? ResolveParagraphShadingBeforeSpacing(previousParagraph, paragraph, spacingProfile) : 0d) });
                activeColumnHasContent = true;
                // Paragraph spacing owns the gap after an inline picture line.
                cursorY -= imageHeight;
            }

            foreach (DocxInlineTextBox textBox in paragraph.InlineTextBoxes)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DocxInlineTextBoxLayout? PlaceTextBox()
                {
                    var box = CreateInlineTextBoxLayout(
                        textBox,
                        elementIndex,
                        x,
                        width,
                        cursorY,
                        effective.Alignment,
                        textMeasurer,
                        defaultTabStopPoints,
                        paragraphSpacingScale,
                        CurrentPageNumber(),
                        cancellationToken,
                        mathEquations: mathEquations, pageCount: knownPageCount);
                    if (box is null) return null;
                    double top = ResolveBodyWrapCursor(cursorY, box.BoxHeight);
                    double delta = top - cursorY;
                    cursorY = top;
                    return delta == 0d ? box : ShiftInlineTextBox(box, delta, 0d);
                }
                DocxInlineTextBoxLayout? textBoxLayout = PlaceTextBox();
                while (textBoxLayout is not null && cursorY - textBoxLayout.BoxHeight < CurrentFrameBottom() &&
                    (HasCurrentColumnContent() || CanDrainFootnoteReserve()))
                {
                    AdvanceForOverflowingItem(textBoxLayout.BoxHeight, elementIndex);
                    // The admitted column/page owns width, origin and PAGE fields.
                    textBoxLayout = PlaceTextBox();
                }
                if (textBoxLayout is null)
                {
                    continue;
                }

                currentItems.Add(textBoxLayout);
                activeColumnHasContent = true;
                // Paragraph spacing owns separation after the complete frame.
                cursorY -= textBoxLayout.BoxHeight;
            }

            pendingSpacingAfter = spacingProfile.ParagraphAfterSpacing;
            previousParagraph = paragraph;
        }

        ConfirmKeptFollowingRectangle(document.BodyElements.Count);
        if (HasPageContent() || pages.Count == 0 ||
            currentSectionStartIndex == document.BodyElements.Count && DocxFinalSectionParagraph.OwnsDocumentEndnotes(document, cancellationToken))
        {
            FinishPage(prepareNextPage: false);
        }

        DrainRemainingInFlightFootnotes();

        DocxStaticStoryLayoutResult? GetContinuationHeader(DocxLayoutPage templatePage, int pageNumber, int pageCount)
        {
            pageCount = knownPageCount ?? pageCount;
            OoxConversionBudget.Current?.AdmitDocxLayoutPages(pageNumber);
            cancellationToken.ThrowIfCancellationRequested();
            var headerKey = (templatePage.PageSettings, Math.Max(1d, templatePage.Width - templatePage.MarginLeft - templatePage.MarginRight), templatePage.GetPageNumber(pageNumber), pageCount, templatePage.SectionFirstPageNumber);
            if (!continuationHeaderByPage.TryGetValue(headerKey, out DocxStaticStoryLayoutResult? headerLayout))
            {
                headerLayout = LayoutContinuationStaticStory(templatePage, pageNumber, pageCount, textMeasurer, defaultTabStopPoints, paragraphSpacingScale, unscaledTextMeasurer, cancellationToken, header: true, mathEquations: mathEquations);
                continuationHeaderByPage[headerKey] = headerLayout;
            }

            return headerLayout;
        }

        double ResolveHeaderKeepOut(DocxLayoutPage templatePage, int pageNumber, int pageCount)
        {
            DocxStaticStoryLayoutResult? headerLayout = GetContinuationHeader(templatePage, pageNumber, pageCount);
            if (headerLayout is null)
            {
                return double.PositiveInfinity;
            }

            double keepOutLayout = headerLayout.EndCursorY - headerLayout.EndPendingAfterSpacing;
            if (headerLayout.PhysicalHeaderFrameBottom is { } physicalBottom)
            {
                // Mapped static stories already own a physical page boundary.
                // Notes consume design boxes, just as at the footer boundary;
                // the legacy first-pin transform would map this frame twice.
                double center = templatePage.Height / 2d;
                return center + (physicalBottom - center) / paragraphSpacingScale;
            }
            // The take loop consumes design line boxes while static layout stacks scaled
            // advances, so the keep-out crosses into take space through the same maps as
            // emission: static lines shift by the first-pin offset while footnote stories
            // map uniformly about the page center. The page height cancels, leaving the
            // owning page's origin and print scale (identity at unit scale).
            var (firstPinBaseline, firstPinSourceOffset) = DocxRenderer.ResolveBodyPrintOrigin(templatePage);
            if (headerLayout.TextLines.Count != 0)
            {
                double headerBaseline = headerLayout.TextLines.Max(staticLine => staticLine.BaselineY);
                if (firstPinBaseline is null || headerBaseline > firstPinBaseline.Value)
                    (firstPinBaseline, firstPinSourceOffset) = (headerBaseline, 0d);
            }

            if (firstPinBaseline is null)
            {
                return keepOutLayout;
            }

            double takeScale = paragraphSpacingScale;
            return (keepOutLayout - firstPinBaseline.Value * (1d - takeScale) - firstPinSourceOffset * takeScale) / takeScale;
        }
        (double Body, double Note, double? Physical, bool CompleteContent) ResolveFooterBounds(DocxLayoutPage templatePage, int pageNumber, int pageCount)
        {
            pageCount = knownPageCount ?? pageCount;
            cancellationToken.ThrowIfCancellationRequested();
            OoxConversionBudget.Current?.AdmitDocxLayoutPages(pageNumber);
            cancellationToken.ThrowIfCancellationRequested();
            var key = (templatePage.PageSettings, Math.Max(1d, templatePage.Width - templatePage.MarginLeft - templatePage.MarginRight), templatePage.GetPageNumber(pageNumber), pageCount, templatePage.SectionFirstPageNumber);
            if (!continuationFooterTopByPage.TryGetValue(key, out var bounds))
            {
                var footer = LayoutContinuationStaticStory(templatePage, pageNumber, pageCount, textMeasurer,
                    defaultTabStopPoints, paragraphSpacingScale, unscaledTextMeasurer, cancellationToken, header: false, mathEquations: mathEquations);
                double top = footer is null ? double.NegativeInfinity : ResolveStaticFooterContentTop(footer,
                    (unscaledTextMeasurer as IDocxLineMetricsProvider) ?? (textMeasurer as IDocxLineMetricsProvider));
                // Body admission uses the margin-anchored boundary. Note boxes
                // remain in design coordinates until their common print map.
                double noteTop = footer?.PhysicalFooterFrameTop is { } physicalTop
                    ? new DocxPrintedPageFrame(templatePage.Height, paragraphSpacingScale).UnmapY(physicalTop) : top;
                string variant = GetStaticStoryVariant(templatePage.PageSettings, templatePage.GetPageNumber(pageNumber), templatePage.SectionFirstPageNumber);
                var footerSource = SelectStaticHeaderFooter(templatePage.PageSettings, header: false, variant);
                bounds = (top, noteTop, footer?.PhysicalFooterFrameTop,
                    HasCompleteStaticContent(footer, footerSource.BodyElements, templatePage,
                        ResolveFooterDistance(templatePage), top, cancellationToken));
                continuationFooterTopByPage[key] = bounds;
            }
            return bounds;
        }
        double ResolveFooterKeepOut(DocxLayoutPage templatePage, int pageNumber, int pageCount) =>
            Math.Max(templatePage.MarginBottom, ResolveFooterBounds(templatePage, pageNumber, pageCount).Body);
        double ResolveNoteFooterKeepOut(DocxLayoutPage templatePage, int pageNumber, int pageCount) =>
            Math.Max(templatePage.MarginBottom, ResolveFooterBounds(templatePage, pageNumber, pageCount).Note);
        double ResolveSectionEndnoteFooterKeepOut(DocxLayoutPage templatePage, int pageNumber, int pageCount)
        {
            if (templatePage.ColumnFrames.Count > 1) return templatePage.MarginBottom;
            var footer = ResolveFooterBounds(templatePage, pageNumber, pageCount);
            return footer.CompleteContent ? Math.Max(templatePage.MarginBottom, footer.Body) : templatePage.MarginBottom;
        }
        bool HasCompleteEndnoteFrame(DocxLayoutPage page, int pageNumber, int pageCount)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var settings = page.PageSettings;
            string variant = GetStaticStoryVariant(settings, page.GetPageNumber(pageNumber), page.SectionFirstPageNumber);
            var (header, footer, headerDrawings, footerDrawings) = GetStaticFrameSources(settings, variant);
            if (!DocxPlainBodyFrame.HasPlainStaticSource(header, headerDrawings, cancellationToken, mathEquations) ||
                !DocxPlainBodyFrame.HasPlainStaticSource(footer, footerDrawings, cancellationToken, mathEquations)) return false;
            if (header.Count == 0 && footer.Count == 0) return true;
            if (paragraphSpacingScale != 1d || textMeasurer is not IDocxStaticTextMetricsProvider) return false;
            // Selected complete source and page-contained occupied frames own
            // note space. Body metrics keep their independent-margin policy.
            // Reuse the footer proof bit and existing story caches.
            return HasCompleteStaticContent(GetContinuationHeader(page, pageNumber, pageCount), header, page,
                    ResolveHeaderKeepOut(page, pageNumber, pageCount), page.Height - ResolveHeaderDistance(page), cancellationToken) &&
                ResolveFooterBounds(page, pageNumber, pageCount).CompleteContent;
        }
        double? MapBodyBoundaryToNoteDesign(DocxLayoutPage targetPage, int pageIndex, double bodyY)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (paragraphSpacingScale is not (> 0d and < 1d) || pages.Count == 0 ||
                targetPage.ColumnFrames.Count > 1) return null;
            var header = GetContinuationHeader(targetPage, pageIndex + 1, pages.Count);
            if (header?.PhysicalHeaderFrameBottom is null &&
                ResolveFooterBounds(targetPage, pageIndex + 1, pages.Count).Physical is null) return null;
            var (bodyBaseline, sourceOffset) = DocxRenderer.ResolveBodyPrintOrigin(targetPage);
            if (bodyBaseline is not { } baseline) return null;
            // Body paint and following note boxes share this page's source
            // origin. A heading on another page cannot translate this boundary.
            double displacement = ResolveStaticDisplacement(targetPage, pageIndex + 1, header: true);
            double offset = new DocxPrintedPageFrame(targetPage.Height, paragraphSpacingScale)
                .BodyYOffset(baseline + displacement, sourceOffset);
            double result = new DocxPrintedPageFrame(targetPage.Height, paragraphSpacingScale).UnmapY(bodyY - offset);
            return double.IsFinite(result) ? result : null;
        }
        DocxLayoutPage[] pagesWithRelatedStories = AddPlacedRelatedStories(document, pages, locationsByBlock,
            GetRelatedStoryLayouts, BindRelatedStoryPage, HasCompleteEndnoteFrame, cancellationToken,
            paragraphSpacingScale, unscaledTextMeasurer ?? textMeasurer, ResolveHeaderKeepOut, placedStoryKeys,
            ResolveFooterKeepOut, ResolveNoteFooterKeepOut, MapBodyBoundaryToNoteDesign,
            paragraphSpacingScale == 1d && textMeasurer is IDocxStaticTextMetricsProvider ? ResolveSectionEndnoteFooterKeepOut : null).ToArray();
        actualNotePageShifts = null;
        if (pagesWithRelatedStories.Length != pages.Count)
        {
            int originalIndex = 0;
            for (int placedIndex = 0; placedIndex < pagesWithRelatedStories.Length; placedIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                int ordinal = pagesWithRelatedStories[placedIndex].BodyFlowPageNumber;
                if (ordinal == 0) continue;
                // Early continuations and parity fillers are already in the
                // body placement. Compare the same owner before and after the
                // late note pass so only newly inserted pages are projected.
                while (pages[originalIndex].BodyFlowPageNumber != ordinal)
                    originalIndex++;
                int lateShift = placedIndex - originalIndex++;
                if (lateShift != 0)
                    (actualNotePageShifts ??= new int[bodyFlowPageCount])[ordinal - 1] = lateShift;
            }
        }
        OoxConversionBudget.Current?.AdmitDocxLayoutPages(pagesWithRelatedStories.Length);
        cancellationToken.ThrowIfCancellationRequested();
        Dictionary<DocxSectionLayoutProperties, (int First, int Last)>? sectionPageSpans = null;
        if (bodySectionTotalOwners is not null && textMeasurer is not null)
            BindBodySectionPageTotals(document.BodyElements, pagesWithRelatedStories, bodySectionTotalOwners,
                textMeasurer, cancellationToken, ref sectionPageSpans);
        var staticContent = AddStaticContent(pagesWithRelatedStories, knownPageCount ?? pagesWithRelatedStories.Length,
            textMeasurer, defaultTabStopPoints, paragraphSpacingScale, unscaledTextMeasurer, cancellationToken, mathEquations,
            placedPositionedStories, allowClearBodyFooterFramePaint: document.FloatingDrawings.Count == 0,
            sectionPageSpans: sectionPageSpans);
        DocxLayoutPage[] pagesWithStaticText = staticContent.Pages.ToArray();
        IReadOnlyDictionary<int, double> footerContentTopByPage = staticContent.FooterContentTopByPage;
        var floatingDrawings = CreateFloatingDrawingLayouts(document, pagesWithStaticText, textMeasurer, defaultTabStopPoints,
            paragraphSpacingScale, cancellationToken, unscaledTextMeasurer, mathEquations, appliedParagraphBands,
            measuredLegacyPictureFrames);
        DocxFloatingDrawingLayout[]? confirmedRectangles = null;
        if (appliedParagraphBands is not null)
            for (int index = 0; index < floatingDrawings.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var drawing = floatingDrawings[index];
                bool ownerRectangle = drawing.Drawing.IsBodyOwnerWrapRectangle && drawing.Drawing.TextBoxBackingFill is { Alpha: 1d } &&
                    drawing.WrapExclusionTop == drawing.PlacedTop && drawing.WrapExclusionX == drawing.PlacedX;
                if (appliedParagraphBands.TryGetValue(drawing.Drawing, out var band) && drawing.AnchorPageIndex == band.Page &&
                    drawing.WrapExclusionTop is { } top && Math.Abs(top - band.Top) <= .000001d && drawing.WrapExclusionHeight == band.Height &&
                    drawing.WrapExclusionX == band.Left && drawing.WrapExclusionWidth == band.Width &&
                    (!ownerRectangle || drawing.Drawing.WrapKind == DocxFloatingWrapKind.TopAndBottom ||
                     drawing.PageStartIndex == band.Page && drawing.PageEndIndex == band.Page &&
                     drawing.AnchorTextLine is { Segments.Count: > 0 } ownerLine &&
                        (!drawing.Drawing.FollowsOpeningBodySquareWrapRectangle ||
                         ownerLine.FirstLineInsetPoints is double ownerInset && Math.Abs(top - ownerLine.BaselineY - ownerInset) <= .000001d) &&
                        (drawing.Drawing.IsBelowOwnerSquareWrapRectangle
                            ? ownerLine.FirstLineInsetPoints is double inset && ownerLine.LineHeight is double height &&
                                top <= ownerLine.BaselineY + inset - height + .000001d &&
                                PlainLineInkClearsRectangle(ownerLine, top, above: true)
                            : ownerLine.Segments.All(segment => segment.Role == DocxTextSegmentRole.JustificationSpace ||
                                segment.X >= band.Left + band.Width - .000001d || segment.X + segment.Width <= band.Left + .000001d))) &&
                    (ownerRectangle || drawing.TextBoxLayout is { TextLines.Count: > 0 } ||
                     drawing is { Drawing.Image: not null, PlacedX: not null, PlacedTop: not null, ExtentHeightPoints: > 0d, ExtentWidthPoints: > 0d }))
                {
                    appliedParagraphBands.Remove(drawing.Drawing);
                    if (ownerRectangle)
                    {
                        confirmedRectangles ??= floatingDrawings.ToArray();
                        confirmedRectangles[index] = drawing with { AdmittedBodyRectangle = true };
                    }
                }
            }
        if (terminalWrappedBand is { } terminalBand)
        {
            // The section and its foreground wrap commit together. Reject a
            // moved, missing or clipping owner before publishing the trial.
            var placed = confirmedRectangles?.SingleOrDefault(box => box.Drawing == terminalBand.Drawing);
            if (placed is not { AdmittedBodyRectangle: true, PlacedTop: double top,
                    ExtentHeightPoints: double height, AnchorColumnIndex: 0 } ||
                placed.AnchorPageIndex != terminalBand.Page || Math.Abs(top - terminalBand.Top) > .000001d ||
                terminalBand.Page != pagesWithStaticText.Length - 1)
                failedOwnerWrapAdmission = true;
            else
            {
                var terminalPage = pagesWithStaticText[terminalBand.Page];
                var columns = terminalPage.ResolveSourceColumnFrames(terminalBand.Start);
                failedOwnerWrapAdmission |= columns.Count != 2 || !MatchesTerminalColumnLines();

                bool MatchesTerminalColumnLines()
                {
                    using var items = terminalPage.Items.Where(item => item.GetSourceBlockIndex() >= terminalBand.Start).GetEnumerator();
                    for (int block = terminalBand.Start; block < terminalBand.Plan.EndBlockIndex; block++)
                    {
                        var expected = terminalBand.Plan.ParagraphLines[block];
                        for (int index = 0; index < expected.Length; index++)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (!items.MoveNext() || items.Current is not DocxTextLineLayout line ||
                                line.SourceBlockIndex != block || line.SourceLineIndex != index ||
                                line.Text.TrimEnd() != expected[index].Text.TrimEnd() ||
                                DocxLayoutColumnOwnership.ResolveColumnIndex(columns, line.X, line.Width) != 0 ||
                                !PlainLineInkClearsRectangle(line, top - height, above: false) ||
                                !PlainLineInkClearsRectangle(line, terminalPage.MarginBottom, above: true))
                                return false;
                        }
                    }
                    return !items.MoveNext();
                }
            }
        }
        return new DocxLayout(
            pagesWithStaticText,
            confirmedRectangles ?? floatingDrawings,
            staticContent.Drawings,
            relatedStoryLayouts,
            staticContent.HeaderContentBottomByPage,
            footerContentTopByPage)
        {
            UsesSourceOwnedFootnoteReserve = completeFootnoteAdmission is not null,
            AdmittedContinuousSectionBreaks = admittedContinuousSectionBreaks,
            UsesFloatingTableFlowFallback = usesFloatingTableFlowFallback,
            HasUnverifiedParagraphWraps = failedOwnerWrapAdmission || appliedParagraphBands is { Count: > 0 }
        };
    }

    private readonly record struct DocxParagraphWrapPlacement(int Page, double Top, double Height,
        double Left, double Width, double? AnchorTop);

    private static IReadOnlyList<DocxTextLineLayout> ShiftTextLines(IReadOnlyList<DocxTextLineLayout> lines, double deltaY, double deltaX)
    {
        return lines.Select(line => line.Translate(deltaX, deltaY)).ToArray();
    }

    private static IReadOnlyList<DocxInlineImageLayout> ShiftInlineImages(IReadOnlyList<DocxInlineImageLayout> images,
        double deltaY, double deltaX, int? pageIndex = null)
    {
        return images.Select(image => image.Translate(deltaX, deltaY, pageIndex)).ToArray();
    }

    private static IReadOnlyList<DocxFloatingDrawingLayout> ShiftFloatingDrawings(
        IReadOnlyList<DocxFloatingDrawingLayout> drawings,
        int? pageIndex,
        double deltaY,
        double deltaX)
    {
        return drawings
            .Select(drawing => drawing with
            {
                PageStartIndex = pageIndex ?? drawing.PageStartIndex,
                PageEndIndex = pageIndex ?? drawing.PageEndIndex,
                AnchorPageIndex = pageIndex ?? drawing.AnchorPageIndex,
                HorizontalReferenceX = ShiftNullable(drawing.HorizontalReferenceX, deltaX),
                AnchorBlockVerticalTop = ShiftNullable(drawing.AnchorBlockVerticalTop, deltaY),
                AnchorBlockVerticalBottom = ShiftNullable(drawing.AnchorBlockVerticalBottom, deltaY),
                VerticalReferenceTop = ShiftNullable(drawing.VerticalReferenceTop, deltaY),
                VerticalReferenceBottom = ShiftNullable(drawing.VerticalReferenceBottom, deltaY),
                PlacedX = ShiftNullable(drawing.PlacedX, deltaX),
                PlacedTop = ShiftNullable(drawing.PlacedTop, deltaY),
                WrapExclusionX = ShiftNullable(drawing.WrapExclusionX, deltaX),
                WrapExclusionTop = ShiftNullable(drawing.WrapExclusionTop, deltaY)
            })
            .ToArray();
    }

    private static double? ShiftNullable(double? value, double delta)
    {
        return value is null ? null : value.Value + delta;
    }

    private static DocxInlineTextBoxLayout ShiftInlineTextBox(DocxInlineTextBoxLayout box,
        double deltaY, double deltaX, int? pageIndex = null)
    {
        return box with
        {
            BoxX = box.BoxX + deltaX,
            BoxTop = box.BoxTop + deltaY,
            TextLines = ShiftTextLines(box.TextLines, deltaY, deltaX),
            InlineImages = ShiftInlineImages(box.InlineImages, deltaY, deltaX, pageIndex),
            TableRows = ShiftTableRows(box.TableRows, deltaY, deltaX, pageIndex)
        };
    }

    private static IReadOnlyList<DocxTableRowLayout> ShiftTableRows(IReadOnlyList<DocxTableRowLayout> rows,
        double deltaY, double deltaX, int? pageIndex = null)
    {
        return rows.Select(row => ShiftTableRow(row, deltaY, deltaX, pageIndex)).ToArray();
    }

    internal static DocxTableRowLayout ShiftTableRow(DocxTableRowLayout row,
        double deltaY, double deltaX, int? pageIndex = null)
    {
        return row with
        {
            Table = row.Table with { TableX = row.Table.TableX + deltaX },
            Y = row.Y + deltaY,
            Cells = row.Cells.Select(cell => ShiftTableCell(cell, deltaY, deltaX, pageIndex)).ToArray()
        };
    }

    private static DocxTableCellLayout ShiftTableCell(DocxTableCellLayout cell,
        double deltaY, double deltaX, int? pageIndex = null)
    {
        return cell with
        {
            X = cell.X + deltaX,
            Y = cell.Y + deltaY,
            VerticalMergeOwner = deltaY != 0d && cell.VerticalMergeOwner is { CoveredBottom: { } bottom } owner
                ? owner with { CoveredBottom = bottom + deltaY }
                : cell.VerticalMergeOwner,
            TextLines = ShiftTextLines(cell.TextLines, deltaY, deltaX),
            DrawingAnchors = DocxPlacedDrawingAnchor.TranslateY(cell.DrawingAnchors, deltaY),
            InlineImages = ShiftInlineImages(cell.InlineImages, deltaY, deltaX, pageIndex),
            InlineTextBoxes = cell.InlineTextBoxes.Select(box => ShiftInlineTextBox(box, deltaY, deltaX, pageIndex)).ToArray(),
            NestedTableRows = ShiftTableRows(cell.NestedRows, deltaY, deltaX, pageIndex)
        };
    }

    // W6-a1: fixed table geometry joins scaled space; fixedScale reuses the layout
    // spacing scale (identical in every mode).
    private static double ResolveTableCellHorizontalPadding(double? points, double fixedScale)
    {
        return Math.Max(0d, points ?? 0d) * fixedScale;
    }

    // Office A/B (w63-w68 table border/margin probes, Word-COM rendered plus
    // PdfInspect): cell text starts at the grid plus max(borderHalf, margin).
    // Unset margins default to 0.48pt (nil-border text sits at grid + 0.48);
    // explicit margins replace the default and swallow border halves; explicit-0
    // restores content anchoring. W6-a1: the default joins scaled space through
    // fixedScale like the other fixed table insets.
    private const double DefaultTableCellHorizontalMarginPoints = 0.48d;

    private static double ResolveTableCellHorizontalEdgeInset(DocxTableCell cell, string edge, double? marginPoints, double fixedScale)
    {
        double borderHalf = DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.Borders, edge)) / 2d;
        double margin = Math.Max(0d, marginPoints ?? DefaultTableCellHorizontalMarginPoints);
        if (!cell.PinTextToMargin)
        {
            return Math.Max(borderHalf, margin) * fixedScale;
        }

        // Office A/B (w72/m12 pin probes): pinned text clears the style margin box
        // (borders swallowed); direct margins still apply by cascade (w74).
        double style = string.Equals(edge, "left", StringComparison.OrdinalIgnoreCase)
            ? cell.GridAnchorMargins?.LeftPoints ?? 0d
            : cell.GridAnchorMargins?.RightPoints ?? 0d;
        return Math.Max(style, margin) * fixedScale;
    }

    private static double ResolveTableCellBorderContentInset(DocxTableCell cell, string edge, double fixedScale)
    {
        return DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.Borders, edge)) / 2d * fixedScale;
    }

    private static double ResolveTableCellVerticalPadding(double? points, double fixedScale)
    {
        return Math.Max(0d, points ?? 0d) * fixedScale;
    }

    private static double ResolveTableRowTopPadding(DocxTableRow row, double fixedScale)
    {
        return row.Cells
            .Select(cell => ResolveTableCellVerticalPadding(cell.Margins.TopPoints, fixedScale))
            .DefaultIfEmpty(0d)
            .Max();
    }

    private static double ResolveTableRowBottomPadding(DocxTableRow row, double fixedScale)
    {
        return row.Cells
            .Select(cell => ResolveTableCellVerticalPadding(cell.Margins.BottomPoints, fixedScale))
            .DefaultIfEmpty(0d)
            .Max();
    }

    private static double ResolveTableCellFirstBaselineInset(IReadOnlyList<DocxParagraph> paragraphs, IDocxTextMeasurer? measurer = null)
    {
        return DocxLineMetrics.ResolveTableCellFirstBaselineInset(paragraphs, measurer);
    }

}
