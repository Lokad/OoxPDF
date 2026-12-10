using System.Globalization;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed record DocxFloatingDrawing(
    string? DistanceTopValue,
    string? DistanceBottomValue,
    string? DistanceLeftValue,
    string? DistanceRightValue,
    string? SimplePositionValue,
    string? RelativeHeightValue,
    string? BehindDocumentValue,
    string? LockedValue,
    string? LayoutInCellValue,
    string? AllowOverlapValue,
    string? ExtentCxValue,
    string? ExtentCyValue,
    string? HorizontalRelativeFromValue,
    string? HorizontalAlignValue,
    string? HorizontalOffsetValue,
    string? VerticalRelativeFromValue,
    string? VerticalAlignValue,
    string? VerticalOffsetValue,
    DocxFloatingWrapKind? WrapKind,
    string? WrapTextValue,
    string? ImageRelationshipId,
    DocxInlineImage? Image,
    int? SourceParagraphIndex,
    int? SourceBlockIndex,
    string? TextBoxInsetLeftValue = null,
    string? TextBoxInsetTopValue = null,
    string? TextBoxInsetRightValue = null,
    string? TextBoxInsetBottomValue = null,
    // RV05 floatbox probe (Word COM reference edge-floatbox): stroked textbox content
    // starts inside the border, so layout pads content by half the outline width.
    string? TextBoxStrokeWidthEmuValue = null,
    // RV05 floatbox frame stroking: resolved outline color hex (RRGGBB) for border
    // painting. Null keeps legacy borderless rendering (un-outlined shapes, missing or
    // unresolvable colors).
    string? TextBoxStrokeColorHex = null)
{
    public (double X, double Y)? SimplePositionPoints { get; init; }
    public double? HorizontalOffsetFraction { get; init; }
    public double? VerticalOffsetFraction { get; init; }
    public (double Left, double Top, double Right, double Bottom) WrapEffectExtentPoints { get; init; }
    internal (double Left, double Top, double Right, double Bottom)? AnchorAlignmentEffectExtentPoints { get; init; }
    public bool HasFullImageContour { get; init; }
    public string? EffectiveHorizontalRelativeFromValue => SimplePositionPoints.HasValue ? "page" : OoxXml.TrimXmlToken(HorizontalRelativeFromValue);
    public string? EffectiveVerticalRelativeFromValue => SimplePositionPoints.HasValue ? "page" : OoxXml.TrimXmlToken(VerticalRelativeFromValue);
    public string? EffectiveHorizontalAlignValue => SimplePositionPoints.HasValue ? null : OoxXml.TrimXmlToken(HorizontalAlignValue);
    public string? EffectiveVerticalAlignValue
    {
        get
        {
            if (SimplePositionPoints.HasValue) return null;
            string? alignment = OoxXml.TrimXmlToken(VerticalAlignValue);
            return AnchorAlignmentEffectExtentPoints.HasValue
                ? ResolveUnwrappedVerticalAlignment(EffectiveVerticalRelativeFromValue, alignment) : alignment;
        }
    }

    // Both facing alignments use the paragraph's top for an unwrapped body rectangle.
    internal static string? ResolveUnwrappedVerticalAlignment(string? reference, string? alignment) =>
        reference == "paragraph" && alignment is ("inside" or "outside") ? "top" : alignment;

    internal static bool IsPageFacingVerticalAlignment(string? reference, string? alignment) =>
        reference == "page" && alignment is "inside" or "outside";

    public static bool SupportsFacingPageHorizontalAlignment(string? reference) => reference is "page" or "margin" or "column";

    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
    public IReadOnlyList<DocxBodyElement> TextBoxBodyElements { get; init; } = [];
    public bool UsesTextBoxShapeAutoFit { get; init; }
    public bool HasFixedTextBoxFlowClip { get; init; }
    public string? TextBoxVerticalAnchor { get; init; }
    public (RgbColor Color, double Width)? HeaderRuleStroke { get; init; }
    public bool HasEffectFreeTextBoxFrame { get; init; }
    public bool HasFixedPlainWrapTextBox { get; init; }
    public bool IsPageHeaderWrapRectangle { get; init; }
    public bool IsBodyWrapRectangle { get; init; }
    public bool IsBodyOwnerWrapRectangle { get; init; }
    internal bool FollowsOpeningBodySquareWrapRectangle { get; init; }
    public bool IsBodyForegroundRectangle { get; init; }
    public bool IsHiddenBodyAnchorRectangle { get; init; }
    public bool IsHiddenCellAnchorRectangle { get; init; }
    public bool IsCellBackgroundRectangle { get; init; }
    internal bool IsColumnOpeningWrapRectangle => IsBodyOwnerWrapRectangle && WrapKind == DocxFloatingWrapKind.TopAndBottom &&
        EffectiveHorizontalRelativeFromValue == "column" && OoxUnits.ReadCoordinateEmus(VerticalOffsetValue) == 0;
    public bool IsBodyFollowingWrapRectangle => IsBodyOwnerWrapRectangle && WrapKind == DocxFloatingWrapKind.TopAndBottom &&
        OoxUnits.ReadCoordinateEmus(VerticalOffsetValue) is > 0;
    internal bool IsBelowOwnerSquareWrapRectangle => IsBodyOwnerWrapRectangle && WrapKind == DocxFloatingWrapKind.Square &&
        EffectiveHorizontalRelativeFromValue == "margin" && OoxUnits.ReadCoordinateEmus(VerticalOffsetValue) is > 0;
    public bool IsFixedBodyWrapRectangle { get; init; }
    public bool IsCellSquareWrapRectangle { get; init; }
    public bool IsLegacyParagraphFrame { get; init; }
    internal bool KeepsLegacyPictureWithCaption { get; init; }
    internal double? DropCapBaselineOffsetPoints { get; init; }
    public bool IsVmlBodyTextBox { get; init; }
    public double? LegacyPictureFrameHorizontalSpacePoints { get; init; }
    public bool HasLegacyPictureFrameMark => LegacyPictureFrameHorizontalSpacePoints.HasValue && TextBoxBodyElements.Count != 0;
    public bool IsFixedLegacyParagraphFrame => IsLegacyParagraphFrame && VerticalRelativeFromValue is "page" or "margin";
    public bool HasIntrinsicLegacyFrameWidth => IsLegacyParagraphFrame && ExtentCxValue is null &&
        WrapKind == DocxFloatingWrapKind.Square && VerticalRelativeFromValue == "paragraph" &&
        (HorizontalRelativeFromValue == "margin" || DropCapBaselineOffsetPoints is not null);
    public bool IsAutomaticMarginLegacySideFrame => IsLegacyParagraphFrame && WrapKind == DocxFloatingWrapKind.Square &&
        HorizontalRelativeFromValue == "margin" && VerticalRelativeFromValue == "margin" && ExtentCyValue is null;
    public bool IsColumnRelativeLegacyFrame => IsLegacyParagraphFrame &&
        HorizontalRelativeFromValue == "column" && VerticalRelativeFromValue == "paragraph";
    public bool IsAutoHeightColumnLegacyFrame => IsColumnRelativeLegacyFrame && ExtentCyValue is null;
    public bool IsAutomaticPageLegacyFrame => IsLegacyParagraphFrame && VerticalRelativeFromValue == "page" &&
        WrapKind == DocxFloatingWrapKind.TopAndBottom && ExtentCyValue is null;
    public bool IsLegacyTopAndBottomFrame => IsLegacyParagraphFrame && !IsFixedLegacyParagraphFrame &&
        !IsVmlBodyTextBox && WrapKind == DocxFloatingWrapKind.TopAndBottom;
    public (RgbColor Color, double Alpha)? TextBoxBackingFill { get; init; }
    public (bool Vertical, RgbColor Start, RgbColor End)? TextBoxGradientBacking { get; init; }
    // SourceBlockIndex identifies the authored source. Layout uses the block
    // published after filtering, splitting and joining.
    public int? LayoutBlockIndex { get; init; }
    public DocxParagraphDrawingOwner? ParagraphOwner { get; init; }
    public DocxDrawingTextSource? TextSource { get; init; }
    public string? SourcePartName { get; init; }
    public bool NeedsSourcePosition => IsTextRelativeReference(EffectiveHorizontalRelativeFromValue, horizontal: true) ||
        IsTextRelativeReference(EffectiveVerticalRelativeFromValue, horizontal: false);

    public static bool IsTextRelativeReference(string? reference, bool horizontal) =>
        string.Equals(reference, horizontal ? "character" : "line", StringComparison.OrdinalIgnoreCase);

    // Zero is the same displacement from the text reference in either form.
    // Nonzero fractions still need a reference for the basis Word uses.
    public static bool IsSupportedTextRelativePercentageOffset(string? reference, double? fraction, bool horizontal) =>
        fraction == 0d && IsTextRelativeReference(reference, horizontal);

    public string? SquareWrapSide => WrapKind == DocxFloatingWrapKind.Square
        ? DocxFloatingWrapKindExtensions.ReadSquareWrapSide(WrapTextValue) : null;

    public bool HasBodyParagraphOwner(IReadOnlyList<DocxBodyElement> body) => ParagraphOwner is null &&
        (LayoutBlockIndex ?? SourceBlockIndex) is int block && (uint)block < (uint)body.Count &&
        body[block] is DocxParagraphElement;
}

internal sealed class DocxParagraphDrawingOwner
{
    // Assigned after filtering the drawing's field and revision ownership.
    public double? HiddenCellRectangleRightEdgeOffset { get; set; }
}
internal sealed class DocxDrawingTextSource { }

internal readonly record struct DocxDrawingTextPosition(
    DocxDrawingTextSource Source, int RunIndex, int TextOffset, int DrawingOrder,
    bool IsParagraphStart, int? InlineItemIndex = null);

// One block-level w:body child in document order. Implementors wrap a single
// source construct (paragraph, table, section break, page/manual break, or an
// implicit paragraph synthesized by the reader); the base Revisions list carries
// the tracked changes attached to that block, and layout consumes implementors
// in sequence without reordering.
internal abstract record DocxBodyElement
{
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
}

internal sealed record DocxParagraphElement(DocxParagraph Paragraph) : DocxBodyElement;

internal sealed record DocxFramedParagraphSlot : DocxBodyElement
{
    public static DocxFramedParagraphSlot Instance { get; } = new();
}

internal sealed record DocxLegacyParagraphFrame(int FirstMemberBlock, int MemberCount, DocxFloatingDrawing Drawing,
    bool HasVanishedLeadingMark = false, DocxParagraphElement? VmlOwnerMark = null);

internal sealed record DocxTableElement(DocxTable Table) : DocxBodyElement;

internal sealed record DocxImplicitParagraphElement(DocxBreakSourceKind SourceKind) : DocxBodyElement
{
    // Style-less mark size resolved at read time (Normal size when styles resolve,
    // unstyled default otherwise); Office sizes the terminal mark like unsized runs.
    public double MarkFontSizePoints { get; init; } = DocxDefaults.FontSizePoints;

    public static DocxTextRun CreateParagraphMarkRun(double fontSizePoints)
    {
        return new DocxTextRun(string.Empty, fontSizePoints, null, false, false, false, null, null);
    }
}

internal sealed record DocxPageBreakElement(DocxBreakSourceKind SourceKind, string? Value, DocxParagraph? BreakParagraph) : DocxBodyElement
{
    public int BreakCount { get; init; } = 1;
    public double? FollowingParagraphBeforeSpacingPoints { get; init; }
}

internal sealed record DocxManualBreakElement(DocxBreakSourceKind SourceKind, string? Value, DocxParagraph? BreakParagraph) : DocxBodyElement
{
    // A leading break in a text-bearing paragraph can occupy an empty line in
    // the outgoing column. It is separate from the break-only continuation mark.
    public DocxParagraph? OutgoingEmptyLine { get; init; }
    // The following flow paragraph already owns the terminal mark of a
    // text-bearing paragraph whose last payload is this column break.
    public bool HasTerminalColumnMark { get; init; }
    // A break-only paragraph can cross several columns while owning one mark.
    public int BreakCount { get; init; } = 1;
}

internal sealed record DocxSectionColumn(
    string? WidthValue,
    string? SpaceValue);

internal readonly record struct DocxSectionCarrierFrame(double Left, double Width, double Offset, double Height);

internal sealed record DocxSectionBreakElement(
    DocxPageSettings PageSettings,
    DocxSectionBreakType? TypeValue,
    string? ColumnCountValue,
    string? ColumnEqualWidthValue,
    string? ColumnSpaceValue,
    IReadOnlyList<DocxSectionColumn> ColumnDefinitions) : DocxBodyElement
{
    public bool HasBareParagraphMark { get; init; }
    public bool HasPropertyOnlyParagraphCarrier { get; init; }
    public bool HasClearOnlyParagraphCarrier { get; init; }
    public DocxSectionCarrierFrame? CarrierFrame { get; init; }

    internal static int? ParseColumnCount(string? value) =>
        int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int count) ? count : null;

    // Keep the declared-count fallback for an incomplete unequal grid.
    internal static int? ResolveColumnCount(int? declaredCount, string? equalWidthValue, int definitionCount) =>
        definitionCount > 0 && OoxBoolean.IsOff(equalWidthValue) ? definitionCount : declaredCount;
}

internal static class DocxBodyElementFactory
{
    public static DocxParagraphElement CreateParagraph(DocxParagraph paragraph)
    {
        return new DocxParagraphElement(paragraph)
        {
            Revisions = paragraph.Revisions
        };
    }

    public static DocxTableElement CreateTable(DocxTable table)
    {
        return new DocxTableElement(table)
        {
            Revisions = table.Revisions
        };
    }

    public static DocxPageBreakElement CreatePageBreak(
        DocxBreakSourceKind sourceKind,
        string? value,
        DocxParagraph? breakParagraph,
        IReadOnlyList<DocxRevisionInfo>? revisions,
        int breakCount = 1)
    {
        return new DocxPageBreakElement(sourceKind, value, breakParagraph)
        {
            Revisions = revisions ?? breakParagraph?.Revisions ?? [],
            BreakCount = breakCount
        };
    }

    public static DocxManualBreakElement CreateManualBreak(DocxBreakSourceKind sourceKind, string? value, DocxParagraph? breakParagraph, int breakCount = 1)
    {
        return new DocxManualBreakElement(sourceKind, value, breakParagraph)
        {
            Revisions = breakParagraph?.Revisions ?? [],
            BreakCount = breakCount
        };
    }
}
