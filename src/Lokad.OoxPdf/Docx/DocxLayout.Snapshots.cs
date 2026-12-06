using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

// Private-safe layout telemetry snapshots. Split from the layout file:
// pure data records describing pages, tables, stories, and text emission.

internal sealed record DocxLayoutPageSnapshot(
    double Width,
    double Height,
    double MarginLeft,
    double MarginRight,
    double MarkupMarginReservePoints,
    double MarginTop,
    double MarginBottom,
    string? SectionBreakTypeValue,
    string? SectionColumnCountValue,
    string? SectionColumnEqualWidthValue,
    string? SectionColumnSpaceValue,
    int? SectionColumnCount,
    double? SectionColumnSpacePoints,
    int SectionColumnDefinitionCount,
    double SectionColumnDefinitionWidthSum,
    double SectionColumnDefinitionSpaceSum,
    string? SectionFootnotePositionValue,
    string? SectionFootnoteNumberRestartValue,
    string? SectionEndnotePositionValue,
    string? SectionEndnoteNumberRestartValue,
    int ColumnFrameCount,
    double ColumnFrameWidthSum,
    double ColumnGutterWidthSum,
    IReadOnlyList<DocxLayoutColumnFrameSnapshot> ColumnFrames,
    int ItemCount,
    int StaticTextLineCount,
    int StaticInlineImageCount,
    int StaticTableRowCount,
    int PlacedRelatedStoryCount,
    int PlacedFootnoteStoryCount,
    int PlacedEndnoteStoryCount,
    int PlacedRelatedStoryTextLineCount,
    int PlacedRelatedStoryInlineImageCount,
    int PlacedRelatedStoryTableRowCount,
    int TextLineCount,
    int InlineImageCount,
    int TableRowCount,
    int RevisionItemCount,
    int RevisionCount,
    int InsertionRevisionCount,
    int DeletionRevisionCount,
    int MoveFromRevisionCount,
    int MoveToRevisionCount,
    int OtherRevisionCount,
    int CommentReferenceItemCount,
    int CommentReferenceCount,
    int SourceBlockCount,
    int? FirstSourceBlockIndex,
    int? LastSourceBlockIndex,
    double VerticalUsed,
    double TextLineHeightSum,
    double InlineImageHeightSum,
    double TableRowHeightSum,
    IReadOnlyList<DocxStaticStoryLayoutSnapshot> StaticStories,
    IReadOnlyList<DocxLayoutItemSnapshot> StaticItems,
    IReadOnlyList<DocxPlacedRelatedStoryLayoutSnapshot> PlacedRelatedStories,
    IReadOnlyList<DocxLayoutItemSnapshot> PlacedRelatedItems,
    IReadOnlyList<DocxLayoutItemSnapshot> Items,
    IReadOnlyList<DocxTableRowSnapshot> TableRows)
{
    [System.Text.Json.Serialization.JsonIgnore(Condition = System.Text.Json.Serialization.JsonIgnoreCondition.WhenWritingNull)]
    public IReadOnlyList<DocxBodyColumnBandSnapshot>? ContinuousColumnBands { get; init; }
}

internal sealed record DocxBodyColumnBandSnapshot(int FirstSourceBlockIndex, int? EndSourceBlockIndex, double Top,
    IReadOnlyList<DocxLayoutColumnFrameSnapshot> Columns);

internal sealed record DocxPlacedRelatedStoryLayoutSnapshot(
    string Kind,
    string PartName,
    string? Id,
    string? Type,
    int SourceBlockIndex,
    double LeftX,
    double TopY,
    double Width,
    double Height,
    double ContentTopOffset,
    double ContentHeight,
    double? SeparatorY,
    double SeparatorWidth,
    double SeparatorThickness,
    int TextLineCount,
    int InlineImageCount,
    int FloatingDrawingCount,
    int TableRowCount);

internal sealed record DocxLayoutColumnFrameSnapshot(
    int Index,
    double X,
    double Width,
    double? GutterAfterPoints);

internal sealed record DocxFloatingDrawingLayoutSnapshot(
    int Index,
    int? SourceBlockIndex,
    int? SourceParagraphIndex,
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
    string? HorizontalPlacementSource,
    string? VerticalPlacementSource,
    double? WrapExclusionX,
    double? WrapExclusionTop,
    double? WrapExclusionWidth,
    double? WrapExclusionHeight,
    string? WrapKind,
    string? WrapTextValue,
    string? HorizontalRelativeFromValue,
    string? HorizontalAlignValue,
    string? HorizontalOffsetValue,
    string? VerticalRelativeFromValue,
    string? VerticalAlignValue,
    string? VerticalOffsetValue,
    string? ImageRelationshipId,
    string? ImagePartName,
    string? ImageContentType,
    double? ImageWidthPoints,
    double? ImageHeightPoints,
    int TextBoxTextLineCount,
    int TextBoxInlineImageCount,
    int TextBoxTableRowCount,
    double TextBoxContentHeight,
    string? StoryKind,
    string? StoryVariantType);

internal sealed record DocxStaticStoryLayoutSnapshot(
    string Kind,
    string? VariantType,
    int TextLineCount,
    int InlineImageCount,
    int TableRowCount,
    int ParagraphCount,
    int SourceLineCount,
    int TextLength,
    int FirstParagraphLineCount,
    double VerticalTop,
    double VerticalBottom,
    int? FirstSourceParagraphIndex,
    int? LastSourceParagraphIndex,
    int? FirstSourceLineIndex,
    int? LastSourceLineIndex,
    IReadOnlyList<DocxLayoutItemSnapshot> Items);

internal sealed record DocxRelatedStoryLayoutSnapshot(
    int StoryIndex,
    string Kind,
    string PartName,
    string? Id,
    string? Type,
    int BlockCount,
    int ParagraphCount,
    int TableCount,
    int TextLineCount,
    int TableCellTextLineCount,
    int TableRowCount,
    int InlineImageCount,
    int FloatingDrawingCount,
    int TextLength,
    double ContentHeight,
    IReadOnlyList<DocxLayoutItemSnapshot> Items,
    IReadOnlyList<DocxRelatedStorySourceBlockSnapshot> SourceBlocks,
    IReadOnlyList<DocxTableRowSnapshot> TableRows);

internal sealed record DocxRelatedStorySourceBlockSnapshot(
    int SourceBlockIndex,
    string Kind,
    int ItemCount,
    int TextLineCount,
    int InlineImageCount,
    int TableRowCount,
    int TextLength,
    double VerticalTop,
    double VerticalBottom,
    double ConsumedHeight,
    double AppliedBeforeSpacingSum);

internal sealed record DocxLayoutSourceBlockSnapshot(
    int SourceBlockIndex,
    string Kind,
    int FirstPageIndex,
    int LastPageIndex,
    int? FirstColumnIndex,
    int? LastColumnIndex,
    double VerticalTop,
    double VerticalBottom,
    int ItemCount,
    int TextLineCount,
    int TableRowCount,
    int InlineImageCount,
    int TextLength,
    double ConsumedHeightSum,
    double AppliedBeforeSpacingSum);

internal sealed record DocxLayoutItemSnapshot(string Kind, double X, double Y, double Width, double Height)
{
    public int TextLength { get; init; }
    public int CellCount { get; init; }
    public int? ColumnIndex { get; init; }
    public int? SourceBlockIndex { get; init; }
    public int? SourceParagraphIndex { get; init; }
    public int? SourceLineIndex { get; init; }
    public double? LineHeightPoints { get; init; }
    public double? AppliedBeforeSpacingPoints { get; init; }
    public double? SingleLineHeightPoints { get; init; }
    public double? ListLabelSingleLineHeightPoints { get; init; }
    public double? BodyWindowsLineHeightPoints { get; init; }
    public double? ListLabelWindowsLineHeightPoints { get; init; }
    public double? EffectiveLineSpacingFactor { get; init; }
    public bool? IsFirstParagraphLine { get; init; }
    public double? PendingAfterSpacingPoints { get; init; }
    public double? ParagraphBeforeSpacingPoints { get; init; }
    public double? ParagraphAfterSpacingPoints { get; init; }
    public bool? ContextualSpacingSuppressed { get; init; }
    public string? StoryVariantType { get; init; }
    public IReadOnlyList<DocxLayoutItemSnapshot>? TextLines { get; init; }
    public string? ParagraphStyleId { get; init; }
    public bool? ParagraphStyleFound { get; init; }
    public int? ParagraphStyleDepth { get; init; }
    public bool? HasDocumentDefaultParagraphProperties { get; init; }
    public bool? HasDirectParagraphProperties { get; init; }
    public bool? HasTableStyleParagraphProperties { get; init; }
    public int? CharacterStyleTextSegmentCount { get; init; }
    public int? DirectRunPropertyTextSegmentCount { get; init; }
    public int? ParagraphStyleRunPropertyTextSegmentCount { get; init; }
    public int? TableStyleRunPropertyTextSegmentCount { get; init; }
    public int? DocumentDefaultRunPropertyTextSegmentCount { get; init; }
    public string? LineHeightSource { get; init; }
    public int RevisionCount { get; init; }
    public int InsertionRevisionCount { get; init; }
    public int DeletionRevisionCount { get; init; }
    public int MoveFromRevisionCount { get; init; }
    public int MoveToRevisionCount { get; init; }
    public int OtherRevisionCount { get; init; }
    public int CommentReferenceCount { get; init; }

    // Present for standalone equation frames; X/Y/Width/Height bound the structural box.
    public double? BaselineYPoints { get; init; }
}

internal sealed record DocxTableRowSnapshot(
    int TableIndex,
    int SourceBlockIndex,
    int PageRowIndex,
    int RowIndex,
    int TableRowCount,
    int GridColumnCount,
    double GridColumnsWidthSum,
    bool HasExplicitGrid,
    IReadOnlyList<double> ResolvedColumnWidths,
    double ResolvedTableWidth,
    double TableX,
    double? PreferredTableWidthPoints,
    string? PreferredTableWidthValue,
    string? PreferredTableWidthType,
    double? IndentPoints,
    double? CellSpacingPoints,
    string? LayoutValue,
    string? HeightValue,
    string? HeightRuleValue,
    double? DeclaredHeightPoints,
    int FragmentIndex,
    int FragmentCount,
    string FragmentReason,
    double FullRowHeight,
    double FragmentOffsetFromRowTop,
    double X,
    double Y,
    double Width,
    double Height,
    double BottomOverflowPoints,
    double? FirstBaselineY,
    double? LastBaselineY,
    int CellCount,
    int TextLineCount,
    int TextLength,
    double MaxFontSize,
    bool IsHeader,
    string? HeaderValue,
    bool HasTablePropertyExceptionCellMargins,
    bool CantSplit,
    string? CantSplitValue,
    string? StoryKind,
    string? StoryVariantType,
    IReadOnlyList<DocxTableCellSnapshot> Cells);

internal sealed record DocxTableSnapshot(
    int TableIndex,
    int SourceBlockIndex,
    int PageStartIndex,
    int PageEndIndex,
    int RowCount,
    int LaidOutRowCount,
    int HeaderRowLayoutCount,
    int AuthoredHeaderRowCount,
    int GridColumnCount,
    double GridColumnsWidthSum,
    bool HasExplicitGrid,
    IReadOnlyList<double> ResolvedColumnWidths,
    double ResolvedTableWidth,
    double X,
    double? PreferredWidthPoints,
    string? PreferredWidthValue,
    string? PreferredWidthType,
    double? IndentPoints,
    double? CellSpacingPoints,
    string? LayoutValue,
    int DeclaredHeightRowCount,
    int ExactHeightRowCount,
    int AtLeastHeightRowCount,
    int CantSplitRowCount,
    int FragmentedRowCount,
    int FragmentedRowLayoutCount,
    int MaxRowFragmentCount,
    bool HasVerticalMerge,
    int AuthoredVerticalMergeCellCount,
    int AuthoredVerticalMergeRestartCellCount,
    int AuthoredVerticalMergeContinuationCellCount,
    int LaidOutVerticalMergeContinuationCellCount,
    int MissingVerticalMergeOwnerCellCount,
    string? StoryKind,
    string? StoryVariantType);

internal sealed record DocxTableCellSnapshot(
    int CellIndex,
    double X,
    double Y,
    double Width,
    double Height,
    double ContentBoxX,
    double ContentBoxY,
    double ContentBoxWidth,
    double ContentBoxHeight,
    double ResolvedPaddingLeftPoints,
    double ResolvedPaddingTopPoints,
    double ResolvedPaddingRightPoints,
    double ResolvedPaddingBottomPoints,
    int TextLineCount,
    int TextLength,
    double MaxFontSize,
    double? FirstTextLineX,
    double? FirstBaselineY,
    double FirstBaselineInset,
    double? LastBaselineY,
    int InlineImageCount,
    int ParagraphCount,
    int ParagraphsWithBeforeSpacingToken,
    int ParagraphsWithAfterSpacingToken,
    int ParagraphsWithZeroBeforeSpacing,
    int ParagraphsWithZeroAfterSpacing,
    double? MinSpacingBeforePoints,
    double? MaxSpacingBeforePoints,
    double? MinSpacingAfterPoints,
    double? MaxSpacingAfterPoints,
    int GridSpan,
    string? GridSpanValue,
    double? PreferredWidthPoints,
    string? PreferredWidthValue,
    string? PreferredWidthType,
    string? VerticalAlignmentValue,
    bool NoWrap,
    string? NoWrapValue,
    bool FitText,
    string? FitTextValue,
    string? TextDirectionValue,
    double? MarginTopPoints,
    double? MarginRightPoints,
    double? MarginBottomPoints,
    double? MarginLeftPoints,
    int BorderCount,
    bool HasFill,
    bool HasShadingValue,
    bool HasConditionalFormat,
    bool HasVerticalMerge,
    string? VerticalMergeValue,
    bool IsVerticalMergeContinuation,
    string VisualOwnership,
    int? VerticalMergeOwnerRowIndex,
    int? VerticalMergeOwnerGridColumnIndex,
    int VisualParagraphCount,
    int VisualTextLength,
    int VisualInlineImageCount,
    int SpaceCharacterCount,
    int NonAsciiCharacterCount,
    int PunctuationCharacterCount,
    int DigitCharacterCount,
    int UppercaseCharacterCount,
    int LowercaseCharacterCount,
    int LongestBreakableTokenLength,
    int BodyElementCount,
    int ManualBreakElementCount,
    int PageBreakElementCount,
    int NestedTableElementCount)
{
    public DocxTableCellClipSnapshot? ContentClip { get; init; }
}

internal sealed record DocxTableCellClipSnapshot(bool Admitted, double X, double Y, double Width, double Height);

internal sealed record DocxTextEmissionSnapshot(
    string MarkupMode,
    int LineCount,
    int SegmentCount,
    int TerminalSpaceSegmentCount,
    int NonzeroPdfCharacterSpacingSegmentCount,
    int CompensatedCharacterSpacingSegmentCount,
    int RevisionSegmentCount,
    int InsertionRevisionSegmentCount,
    int DeletionRevisionSegmentCount,
    int MoveFromRevisionSegmentCount,
    int MoveToRevisionSegmentCount,
    int OtherRevisionSegmentCount,
    int CommentReferenceLineCount,
    int CommentReferenceCount,
    IReadOnlyList<DocxTextEmissionLineSnapshot> Lines);

internal sealed record DocxTextEmissionLineSnapshot(
    int PageIndex,
    bool IsStaticStory,
    string StoryKind,
    string? StoryVariantType,
    string? ContainerStoryKind,
    string? ContainerStoryVariantType,
    int? SourceBlockIndex,
    int? SourceParagraphIndex,
    int? SourceLineIndex,
    bool EndsWithIntraTokenBreak,
    int SegmentCount,
    int TextLength,
    int RevisionSegmentCount,
    int InsertionRevisionSegmentCount,
    int DeletionRevisionSegmentCount,
    int MoveFromRevisionSegmentCount,
    int MoveToRevisionSegmentCount,
    int OtherRevisionSegmentCount,
    int CommentReferenceCount,
    int TerminalSpaceSegmentCount,
    int NonzeroPdfCharacterSpacingSegmentCount,
    IReadOnlyList<DocxTextEmissionSegmentSnapshot> Segments);

internal sealed record DocxTextEmissionSegmentSnapshot(
    int TextLength,
    int? SourceBlockIndex,
    int? SourceParagraphIndex,
    int? SourceLineIndex,
    string Role,
    double X,
    double BaselineY,
    double Width,
    double FontSize,
    double PdfFontSize,
    double LayoutCharacterSpacing,
    double PdfCharacterSpacing,
    string PdfCharacterSpacingSource,
    double PositioningCharacterSpacing,
    bool CompensatePdfCharacterSpacing,
    DocxTextEmissionCharacterProfile CharacterProfile,
    DocxTextEmissionAdvanceProfile AdvanceProfile,
    DocxTextEmissionGlyphAdvanceSignature GlyphAdvanceSignature,
    bool IsTerminalLineSpace,
    string? FontResourceName,
    bool SyntheticBold,
    bool SyntheticItalic,
    string? CharacterStyleId,
    bool CharacterStyleFound,
    int CharacterStyleDepth,
    bool HasDocumentDefaultRunProperties,
    bool HasParagraphStyleRunProperties,
    bool HasCharacterStyleRunProperties,
    bool HasDirectRunProperties,
    bool HasTableStyleRunProperties,
    string? RevisionKind,
    string? RevisionSourceElement);

internal sealed record TextProfile(
    int SpaceCharacterCount,
    int NonAsciiCharacterCount,
    int PunctuationCharacterCount,
    int DigitCharacterCount,
    int UppercaseCharacterCount,
    int LowercaseCharacterCount,
    int LongestBreakableTokenLength);
