using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed record DocxLayoutPage(
    double Width,
    double Height,
    double MarginLeft,
    double MarginRight,
    double MarkupMarginReservePoints,
    double MarginTop,
    double MarginBottom,
    DocxPageSettings PageSettings,
    DocxSectionLayoutProperties SectionProperties,
    IReadOnlyList<DocxLayoutColumnFrame> ColumnFrames,
    IReadOnlyList<DocxTextLineLayout> StaticTextLines,
    IReadOnlyList<DocxInlineImageLayout> StaticInlineImages,
    IReadOnlyList<DocxTableRowLayout> StaticTableRows,
    IReadOnlyList<DocxPlacedRelatedStoryLayout> PlacedRelatedStories,
    IReadOnlyList<DocxLayoutItem> Items)
{
    internal IReadOnlyList<DocxBodyColumnBand> ContinuousColumnBands { get; init; } = [];
    internal IReadOnlyList<DocxLayoutColumnFrame> ResolveSourceColumnFrames(int? sourceBlockIndex) =>
        ContinuousColumnBands.FirstOrDefault(band => band.Contains(sourceBlockIndex))?.Columns ?? ColumnFrames;
    public bool HasFixedTopMargin { get; init; }
    public bool HasFixedBottomMargin { get; init; }
    // A physical wrap band consumes space after this source origin is measured.
    internal (double? BaselineY, double SourceBaselineOffset)? BodyPrintOrigin { get; init; }

    public double BodyHeaderDisplacement(double headerBottom)
    {
        double bodyTop = Height - MarginTop;
        return !HasFixedTopMargin && headerBottom < bodyTop ? bodyTop - headerBottom : 0d;
    }

    public double BodyFooterDisplacement(double footerTop) =>
        !HasFixedBottomMargin && footerTop > MarginBottom ? footerTop - MarginBottom : 0d;

    // Physical page on which this section begins; continuation templates retain it.
    public int SectionFirstPageNumber { get; init; } = 1;
    // Ordinal among body pages, before late notes and excluding parity fillers.
    public int BodyFlowPageNumber { get; init; }
    public bool IsSectionParityFiller { get; init; }
    public bool IsBlankParityPage => IsSectionParityFiller && Items.Count == 0 && PlacedRelatedStories.Count == 0;
    public long PageNumberOffset { get; init; }
    public DocxPageNumber GetPageNumber(int physicalPageNumber) => new(physicalPageNumber, PageNumberOffset, PageSettings.PageNumberFormat);
    public IReadOnlyList<DocxInlineTextBoxLayout> StaticInlineTextBoxes { get; init; } = [];
    // The scaled review lane keeps this authored edge when the body mirrors.
    public double? MarkupLaneDesignBodyEnd { get; init; }
    // Occupied footer frame in physical page coordinates, before emission offset.
    // Unlike the body keep-out edge, this maps about the page center.
    public double? StaticFooterFrameTop { get; init; }
}

internal sealed record DocxBodyColumnBand(int FirstSourceBlockIndex, double Top, IReadOnlyList<DocxLayoutColumnFrame> Columns,
    int? EndSourceBlockIndex = null)
{
    public bool IsSequentialBeforeNextPage { get; init; }

    public bool Contains(int? sourceBlockIndex) => sourceBlockIndex >= FirstSourceBlockIndex &&
        (EndSourceBlockIndex is null || sourceBlockIndex < EndSourceBlockIndex);
}

// One positioned content item on a laid-out page, emitted in the order the
// renderer draws it. Implementors (text line, inline image, table row fragment)
// carry page-space coordinates plus source/story provenance; layout owns
// fragmentation (wrapped lines, row fragments), never the renderer.
internal abstract record DocxLayoutItem
{
    // Relative to the item's X: translations preserve its containing content
    // frame, independently of indentation and mathematical/text alignment.
    public double? FrameOriginOffsetX { get; init; }
    // One shared vertical-frame owner for all items in a mapped static story.
    public bool StaticStoryUsesPhysicalY { get; init; }
    public bool UsesHeaderMarginTab { get; init; }
    public DocxParagraphPaintFrame? ParagraphShadingFrame { get; init; }

    public int? GetSourceBlockIndex() => this switch
    {
        DocxTextLineLayout text => text.SourceBlockIndex,
        DocxEquationLayout equation => equation.SourceBlockIndex,
        DocxInlineImageLayout image => image.SourceBlockIndex,
        DocxTableRowLayout row => row.Table.SourceBlockIndex,
        DocxInlineTextBoxLayout box => box.SourceBlockIndex,
        _ => null
    };
}

// Relative to the positioned item's X/baseline so ordinary translations retain
// the source paragraph's paint extent. Explicit frame scaling scales all distances.
internal readonly record struct DocxParagraphPaintFrame(double OffsetX, double BaselineInset, double Width, double Height)
{
    public DocxParagraphPaintFrame Scale(double scale) =>
        new(OffsetX * scale, BaselineInset * scale, Width * scale, Height * scale);
}

internal sealed record DocxEquationLayout(DocxPreparedMathParagraph Math, double X, double BaselineY,
    double Scale, int SourceBlockIndex, DocxParagraph SourceParagraph) : DocxLayoutItem;
internal sealed record DocxInlineMathPlacement(DocxPreparedMathParagraph Math, double OffsetX);
internal readonly record struct DocxInlineLineFrame(double BaselineInset, double Height)
{
    public double? TextBaselineInset { get; init; }

    public DocxInlineLineFrame Scale(double scale) => new(BaselineInset * scale, Height * scale)
        { TextBaselineInset = TextBaselineInset * scale };
}
internal readonly record struct DocxInlineSourceExtent(int ItemIndex, double StartOffset, double EndOffset,
    double AboveBaseline = 0d, double BelowBaseline = 0d, bool IsMath = false)
{
    public double? LiteralMathSelectionAscent { get; init; }
    public bool ContinuesSourceItem { get; init; }

    public DocxInlineSourceExtent Scale(double scale) => this with
    {
        StartOffset = StartOffset * scale, EndOffset = EndOffset * scale,
        AboveBaseline = AboveBaseline * scale, BelowBaseline = BelowBaseline * scale,
        LiteralMathSelectionAscent = LiteralMathSelectionAscent * scale
    };
}

internal sealed record DocxTextLineLayout(
    string Text,
    DocxTextRun StyleRun,
    double FontSize,
    double X,
    double BaselineY,
    double Width,
    IReadOnlyList<DocxTextSegmentLayout> Segments,
    int? SourceBlockIndex,
    int? SourceParagraphIndex,
    int? SourceLineIndex,
    DocxStoryId? Story,
    double? LineHeight,
    double? AppliedBeforeSpacing,
    bool? IsFirstParagraphLine,
    bool EndsWithIntraTokenBreak,
    double? SingleLineHeight,
    double? ListLabelSingleLineHeight,
    double? BodyWindowsLineHeight,
    double? ListLabelWindowsLineHeight,
    double? EffectiveLineSpacingFactor,
    double? PendingAfterSpacing,
    double? ParagraphBeforeSpacing,
    double? ParagraphAfterSpacing,
    bool? ContextualSpacingSuppressed,
    DocxParagraph? SourceParagraph,
    DocxLineHeightSource? LineHeightSource,
    bool EmitsTerminalParagraphMark,
    double? FirstLineInsetPoints = null) : DocxLayoutItem
{
    // Printed line-box geometry relative to the emitted body baseline. Exact
    // heights are authored distances; automatic heights already contain metric scaling.
    public double? BodyLineBoxBaselineInsetPoints { get; init; }
    public double? BodyLineBoxHeightPoints { get; init; }
    public IReadOnlyList<(double EndOffset, DocxTabLeader Leader)> LineEndTabLeaders { get; init; } = [];
    public bool OwnsHiddenAnchorRectangle { get; init; }
    public DocxParagraphPaintFrame? HorizontalRuleFrame { get; init; }
    public DocxParagraphPaintFrame? ParagraphTopBorderFrame { get; init; }
    public DocxParagraphPaintFrame? ParagraphBottomBorderFrame { get; init; }
    public DocxParagraphPaintFrame? ParagraphLeftBorderFrame { get; init; }
    public DocxParagraphPaintFrame? ParagraphBoxBorderFrame { get; init; }
    public bool ClosesParagraphBoxBorderGroup { get; init; }
    // Measurement alone does not opt a cell into body hyperlink painting or a
    // qualified minimum-leading correction. Translations preserve this slot.
    public DocxOccupiedLineBox? OccupiedLineBox { get; init; }
    // A related paragraph charges its after-space on its final measured line.
    public double? RelatedStoryAfterSpacing { get; init; }
    public bool UsesUniformBodyTypographicBaseline { get; init; }
    public double? InlineObjectEndOffsetX { get; init; }
    // Both fragments share a baseline, but their links cannot bridge the picture.
    public double[] WrapGapOffsetsX { get; init; } = [];
    public IReadOnlyList<DocxInlineSourceExtent> InlineSourceExtents { get; init; } = [];
    public IReadOnlyList<DocxPlacedDrawingTextPosition> DrawingTextPositions { get; init; } = [];
    public DocxPreparedMathParagraph? Math { get; init; }
    public double MathScale { get; init; } = 1d;
    public bool IsInlineMath { get; init; }
    public double InlineMathOffsetX { get; init; }
    public IReadOnlyList<DocxInlineMathPlacement> InlineMath { get; init; } = [];
    public DocxInlineLineFrame? InlineFrame { get; init; }
    // Relative source-frame geometry survives translations. The first print
    // origin maps the source baseline while subsequent flow uses printed sizes.
    public double SourceBaselineOffset { get; init; }

    public DocxTextLineLayout Translate(double deltaX, double deltaY)
    {
        if (deltaX == 0d && deltaY == 0d) return this;

        return this with
        {
            X = X + deltaX,
            BaselineY = BaselineY + deltaY,
            Segments = deltaX == 0d
                ? Segments
                : Segments.Select(segment => segment with { X = segment.X + deltaX }).ToArray()
        };
    }
}

internal readonly record struct DocxOccupiedLineBox(double Height, double BaselineInset);

internal readonly record struct DocxPlacedDrawingTextPosition(
    DocxDrawingTextSource Source, double OffsetX, double BaselineInset);

internal sealed record DocxTextSegmentLayout(
    string Text,
    DocxTextRun StyleRun,
    double X,
    double Width,
    double? FontSize,
    double BaselineOffsetY,
    double PdfCharacterSpacing,
    DocxTextStateCharacterSpacingSource PdfCharacterSpacingSource,
    bool CompensatePdfCharacterSpacing,
    int SourceTextRunIndex,
    int SourceTextOffsetInRun,
    DocxTextSegmentRole Role,
    PdfFallbackFontResource? FallbackFace = null)
{
    public DocxTabLeader? TabLeader { get; init; }
}

internal sealed record DocxTabLeader(DocxTextRun Run, double Width, char Glyph)
{
    public static char? ResolveGlyph(string? leader) => leader switch
    {
        "dot" => '.',
        "hyphen" => '-',
        "underscore" or "heavy" => '_',
        "middleDot" => '·',
        _ => null
    };

    public static DocxTabLeader? Create(string? leader, DocxTextRun run, double width, bool plainText = true) =>
        width > 0d && ResolveGlyph(leader) is char glyph && (plainText || glyph == '.') ? new(run, width, glyph) : null;

    public DocxTabLeader Scale(double scale) => this with { Width = Width * scale };
}

internal enum DocxTextSegmentRole
{
    Text,
    ListLabel,
    ListSeparator,
    // Derived original/current counter ink, not an authored text revision.
    NumberingChange,
    // Break-adjacent spacing rows retain their placement identity.
    BreakSpill,
    // Logical text in an already measured gap. It carries no layout width.
    JustificationSpace
}

internal sealed record DocxTextSpan(
    string Text,
    DocxTextRun StyleRun,
    int SourceTextRunIndex,
    int SourceTextOffsetInRun)
{
    // Layout-only marker; never part of the source prose or emitted text.
    public bool IsInlineObjectMarker { get; init; }
    public bool IsCollapsedTab { get; init; }
    public int SourceInlineItemIndex { get; init; } = -1;
    public double SpaceAdvanceAdjustment { get; init; }
}

internal sealed record DocxWrappedTextLine(
    string Text,
    IReadOnlyList<DocxTextSpan> Spans,
    bool EndsWithIntraTokenBreak)
{
    public int? InlineObjectCharOffset { get; init; }
    public int SourceTextStart { get; init; }
    public IReadOnlyList<DocxTabStop>? TabStopsOverride { get; init; }
    public IReadOnlyList<DocxWrappedTextLine> FollowingFragments { get; init; } = [];
    public IEnumerable<DocxTextSpan> RowSpans => FollowingFragments.Count == 0 ? Spans :
        Spans.Concat(FollowingFragments.SelectMany(fragment => fragment.Spans));
}

internal sealed record DocxInlineImageLayout(
    DocxInlineImage Image,
    double X,
    double Y,
    double Width,
    double Height,
    int PageIndex,
    int? SourceBlockIndex,
    int? SourceParagraphIndex,
    DocxStoryId? Story) : DocxLayoutItem
{
    public int? SourceLineIndex { get; init; }
    public DocxParagraph? SourceParagraph { get; init; }
    public PdfRectangle? ClipBounds { get; init; }
    public DocxPictureLineFrame? LineFrame { get; init; }

    public DocxInlineImageLayout WithBaselineClip(double aboveBaseline) => this with
    {
        ClipBounds = new(X, Y, Width, Math.Min(Height, Math.Max(0d, aboveBaseline)))
    };

    public DocxInlineImageLayout Translate(double deltaX, double deltaY, int? pageIndex = null) => this with
    {
        X = X + deltaX, Y = Y + deltaY,
        PageIndex = pageIndex ?? PageIndex,
        ClipBounds = ClipBounds is { } clip ? clip with { X = clip.X + deltaX, Y = clip.Y + deltaY } : null,
        LineFrame = LineFrame is { } line ? line with { Bottom = line.Bottom + deltaY } : null
    };

    public DocxInlineImageLayout Relocate(double x, double y, int? pageIndex = null) =>
        Translate(x - X, y - Y, pageIndex);
}

internal readonly record struct DocxPictureLineFrame(double Bottom, double Height)
{
    // Measured extra advance, separate from paragraph after-space included in
    // Height. Slicing must consume each contribution once even when paragraph
    // spacing metadata is stored on another line of the same paragraph.
    public double ImageGrowth { get; init; }
    public bool IsUsable => double.IsFinite(Bottom) && double.IsFinite(Height) && Height > 0d &&
        double.IsFinite(Bottom + Height) && double.IsFinite(ImageGrowth) && ImageGrowth >= 0d;

    public static DocxPictureLineFrame FromLine(double cursorY, double lineHeight, double imageGrowth, double afterSpacing) =>
        new(cursorY - lineHeight - afterSpacing, lineHeight + imageGrowth + afterSpacing) { ImageGrowth = imageGrowth };
}

// A measured inline textbox frame. Placement publishes flow coordinates or the
// complete static-story physical frame; painting consumes the resulting geometry.
internal sealed record DocxInlineTextBoxLayout(
    DocxInlineTextBox TextBox,
    double BoxX,
    double BoxTop,
    double BoxWidth,
    double BoxHeight,
    IReadOnlyList<DocxTextLineLayout> TextLines,
    IReadOnlyList<DocxInlineImageLayout> InlineImages,
    IReadOnlyList<DocxTableRowLayout> TableRows,
    int? SourceBlockIndex,
    int? SourceParagraphIndex,
    DocxStoryId? Story) : DocxLayoutItem
{
    // Geometry is already placed; authored outline widths still need this scale.
    public double PrintScale { get; init; } = 1d;
    // Physical page boundary for an outline's containing drawing viewport.
    // Child text retains its own content-box clip.
    public double? OutlineViewportBottom { get; init; }
    public int? SourceLineIndex { get; init; }
    public bool PositionsExactPicturesInViewport { get; init; }
    // Both offsets are measured down from BoxTop in the placed frame.
    public (double Start, double End)? FragmentSlice { get; init; }
}

internal sealed record DocxFootnoteHeadReservation(DocxInlineReference Reference, double SeparatorHeight,
    bool UsesRegisteredSeparatorPitch);

internal sealed record DocxTableRowLayout(
    DocxTableLayoutContext Table,
    int RowIndex,
    int FragmentIndex,
    int FragmentCount,
    string FragmentReason,
    double FullRowHeight,
    double FragmentOffsetFromRowTop,
    IReadOnlyList<DocxTableCellLayout> Cells,
    double Y,
    double Height,
    double? DeclaredHeightPoints,
    string? HeightValue,
    string? HeightRuleValue,
    bool IsHeader,
    string? HeaderValue,
    bool HasTablePropertyExceptionCellMargins,
    bool CantSplit,
    string? CantSplitValue,
    int RevisionCount,
    IReadOnlyList<DocxRevisionInfo>? Revisions,
    DocxStoryId? Story) : DocxLayoutItem
{
    // Set only by the complete, simple review-table projection. Positions are
    // already in printed coordinates; border widths still need this scale.
    public double ReviewBorderPrintScale { get; init; } = 1d;
    public bool HasCenteredFooterTopBorder { get; init; }
    public bool IsRepeatedHeader { get; init; }
    public IReadOnlyList<DocxFootnoteHeadReservation> FootnoteReservations { get; init; } = [];
    public IReadOnlyList<DocxBookmarkAnchor>? BookmarkAnchors { get; init; }

    public DocxTableCellLayout CellFromLeft(int index) =>
        Cells[Table.PlacesCellsRightToLeft ? Cells.Count - 1 - index : index];
}

// Cell content measurements are retained from the existing row-height pass;
// later physical projections reuse them rather than measuring source blocks again.
internal sealed record DocxTableRowMeasurement(DocxTableRow Source, IReadOnlyList<double> CellContentHeights);

internal readonly record struct DocxSeparatedTableBorder(DocxTableCellBorder Rule, double Width, double CellSpacing)
{
    public double SideInset => 2d * CellSpacing + Width / 2d;
    public double CellGap => 2d * CellSpacing + Width;
    public double RowGap => 2d * CellSpacing;
    public double ContinuationGap => CellSpacing + Width;

    public double RowTopInset(int rowIndex, bool continuesOnPage) =>
        rowIndex == 0 ? CellGap : continuesOnPage ? RowGap : ContinuationGap;
}

internal sealed record DocxTableLayoutContext(
    int TableIndex,
    int SourceBlockIndex,
    int RowCount,
    int GridColumnCount,
    double GridColumnsWidthSum,
    bool HasExplicitGrid,
    IReadOnlyList<double> ResolvedColumnWidths,
    double ResolvedTableWidth,
    double TableX,
    double? PreferredWidthPoints,
    string? PreferredWidthValue,
    string? PreferredWidthType,
    double? IndentPoints,
    double? CellSpacingPoints,
    string? LayoutValue,
    IReadOnlyList<DocxRevisionInfo>? Revisions)
{
    public int? PageCount { get; init; }
    public double PageContentHeight { get; init; }
    public double? ParentCellContentWidth { get; init; }
    public bool FitsNestedPictures { get; init; }
    public bool PlacesCellsRightToLeft { get; init; }
    public IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? MathEquations { get; init; }
    public CancellationToken CancellationToken { get; init; }
    public IReadOnlyList<DocxTableRowMeasurement> SourceMeasurements { get; init; } = [];
    public IReadOnlyList<double> AlignedMinimumRowBottomMargins { get; init; } = [];
    public bool AutomaticMinimumRowPlacement { get; init; }
    public bool AutomaticTopRowContentClip { get; init; }
    public IReadOnlyList<bool> DeclaredTopRowContentClips { get; init; } = [];
    public IReadOnlyDictionary<DocxTableCell, double> AdmittedMergeSpanHeights { get; init; } =
        new Dictionary<DocxTableCell, double>(ReferenceEqualityComparer.Instance);
    public IReadOnlyDictionary<DocxTableCell, DocxCellWrapClearance>? CellWrapClearances { get; init; }
    public bool HasCellLineOrSquareWrap { get; init; }
    public DocxSeparatedTableBorder? SeparatedBorder { get; init; }
}

internal sealed record DocxTableCellLayout(
    DocxTableCell Cell,
    double X,
    double Y,
    double Width,
    double Height,
    double ContentPaddingLeft,
    double ContentPaddingTop,
    double ContentPaddingRight,
    double ContentPaddingBottom,
    IReadOnlyList<DocxTextLineLayout> TextLines,
    IReadOnlyList<DocxInlineImageLayout> InlineImages,
    bool IsVerticalMergeContinuation,
    DocxVerticalMergeOwner? VerticalMergeOwner,
    DocxTableCellVisualOwnership VisualOwnership,
    IReadOnlyList<DocxTableRowLayout>? NestedTableRows)
{
    public IReadOnlyList<DocxInlineTextBoxLayout> InlineTextBoxes { get; init; } = [];
    public IReadOnlyList<DocxPlacedDrawingAnchor> DrawingAnchors { get; init; } = [];
    public DocxPlacedCellBookmarks? HiddenMarkBookmarks { get; init; }
    public bool OwnsAdmittedMergeSource { get; init; }
    public bool OwnsCompleteNestedRows { get; init; }
    public DocxCellWrapClearance? WrapClearance { get; init; }
    public double WrapSourceTopOffset { get; init; }
    public IReadOnlyList<DocxTableRowLayout> NestedRows => NestedTableRows ?? [];

    public DocxTableCell VisualCell =>
        VisualOwnership == DocxTableCellVisualOwnership.VerticalMergeOwner && VerticalMergeOwner is not null
            ? VerticalMergeOwner.Cell
            : Cell;
}

// Offsets are relative to the cell's left and top edges, so destinations
// follow physical placement without contributing a text line.
internal sealed record DocxPlacedCellBookmarks(
    IReadOnlyList<DocxBookmarkAnchor> Anchors, double LeftInset, double TopInset, bool AfterContent = false)
{
    public DocxPlacedCellBookmarks Scale(double scale) => scale == 1d ? this :
        this with { LeftInset = LeftInset * scale, TopInset = TopInset * scale };
}

internal readonly record struct DocxPlacedDrawingAnchor(DocxParagraphDrawingOwner Owner, double Top, double Bottom,
    double? DrawingOnlyAlignmentOffset = null)
{
    public double OpeningBeforeSpacing { get; init; }
    public int? FollowingParagraphIndex { get; init; }

    public DocxPlacedDrawingAnchor TranslateY(double delta) => this with { Top = Top + delta, Bottom = Bottom + delta };

    public static IReadOnlyList<DocxPlacedDrawingAnchor> TranslateY(IReadOnlyList<DocxPlacedDrawingAnchor> anchors, double delta) =>
        anchors.Count == 0 || delta == 0d ? anchors : anchors.Select(anchor => anchor.TranslateY(delta)).ToArray();
}

internal sealed record DocxVerticalMergeOwner(DocxTableCell Cell, int RowIndex, int GridColumnIndex)
{
    // Set only when the previously placed restart frame covers this cell.
    public double? CoveredBottom { get; init; }
    // Whether this row reaches that frame's bottom, before print transforms.
    public bool EndsAtRowBottom { get; init; }
}

internal enum DocxTableCellVisualOwnership
{
    OwnCell,
    VerticalMergeOwner,
    MissingVerticalMergeOwner
}

internal sealed record DocxRunFontResource(string Name, PdfEmbeddedFont Embedded, FontFaceResolution Resolution);

internal sealed record DocxFallbackFontEntry(OpenTypeFont Font, DocxRunFontResource Resource);

internal sealed record DocxFontResources(
    DocxFontPlan Plan,
    IDocxTextMeasurer? TextMeasurer,
    IReadOnlyList<PdfFontResource> Resources,
    IReadOnlyDictionary<DocxTextRun, DocxRunFontResource> RunResources,
    DocxRunFontResource? Fallback,
    IReadOnlyDictionary<DocxTextRun, IReadOnlyList<DocxFallbackFontEntry>> FallbackChains,
    IReadOnlyDictionary<DocxTextRun, PdfFallbackFontResource> FallbackFaces,
    IReadOnlyList<PdfFallbackFontResource> FallbackFontResources)
{
    public IReadOnlyDictionary<FontRequest, PptxRenderer.SvgTextFont?>? SvgTextFonts { get; init; }
    public IReadOnlyList<DocxEquation> DeferredPageCountEquations { get; init; } = [];
    public IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph> MathEquations { get; init; } =
        new Dictionary<DocxEquation, DocxPreparedMathParagraph>();
}

internal sealed record DocxTextEmissionSegment(
    string Text,
    DocxTextRun StyleRun,
    DocxRunFontResource? Resource,
    RgbColor Color,
    double X,
    double BaselineY,
    double Width,
    double FontSize,
    double PdfCharacterSpacing,
    DocxTextStateCharacterSpacingSource PdfCharacterSpacingSource,
    bool CompensatePdfCharacterSpacing,
    bool SyntheticBold,
    bool SyntheticItalic,
    bool IsTerminalLineSpace,
    int SourceTextRunIndex,
    int SourceTextOffsetInRun,
    DocxTextSegmentRole Role,
    PdfFallbackFontResource? FallbackFace = null,
    double FontScale = 1d)
{
    public DocxTabLeaderPaint? TabLeader { get; init; }
}

internal sealed record DocxTabLeaderPaint(
    DocxTabLeader Leader, OpenTypeFont? Font, double Baseline, RgbColor Color);
