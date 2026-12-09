using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    internal readonly record struct TextRun(
        string Text,
        double X,
        double Y,
        double Width,
        double Height,
        double ClipX,
        double ClipY,
        double ClipWidth,
        double ClipHeight,
        double FontSize,
        double CharacterSpacing,
        double BaselineOffset,
        RgbColor Color,
        double Alpha,
        (RgbColor Color, double Alpha)? HighlightPaint,
        bool Bold,
        bool Italic,
        bool Underline,
        bool Strike,
        bool KerningEnabled,
        TextAlignment Alignment,
        string? FontFamily,
        double RotationDegrees,
        double RotationCenterX,
        double RotationCenterY,
        bool FlipHorizontal,
        bool FlipVertical,
        bool PreventCoalesce,
        TextOutline? Outline,
        bool StrictClip,
        int GlyphRotationQuarterTurns = 0,
        bool DoubleStrike = false);

    private sealed record TextGlyphRun(
        TextRun Source,
        string ResourceName,
        PdfEmbeddedFont Font,
        string GlyphHex,
        string? PositioningArray,
        IReadOnlyList<TextGlyphAtom> Glyphs,
        double X,
        double BaselineY,
        double Width,
        double PdfFontSize,
        double PdfCharacterSpacing,
        bool SyntheticBold,
        bool SyntheticItalic);

    private readonly record struct TextHighlightRectangle(double X, double Y, double Width, double Height);

    private readonly record struct TextDecorationRectangle(double X, double Y, double Width, double Height);

    internal sealed record PptxPositionedTextSpan(
        PptxTextRunModel? SourceRun,
        PptxTextLineBoxLayout? LineBox,
        int FrameIndex,
        int ParagraphIndex,
        int? SourceRunIndex,
        PptxParagraphBulletKind ParagraphBulletKind,
        string? ParagraphAutoNumberType,
        int? ParagraphAutoNumberStartAt,
        int LineIndex,
        int SpanIndex,
        int LineSpanCount,
        double FrameFontScale,
        double FrameShapeX,
        double FrameShapeTopY,
        double FrameShapeWidth,
        double FrameShapeHeight,
        int? TableRowIndex,
        int? TableColumnIndex,
        int? TableRowSpan,
        int? TableColumnSpan,
        double FrameInsetLeft,
        double FrameInsetRight,
        double FrameInsetTop,
        double FrameInsetBottom,
        PptxTextWrapMode FrameWrapMode,
        string? FrameWrapValue,
        PptxTextVerticalOverflow FrameVerticalOverflowMode,
        string? FrameVerticalOverflowValue,
        PptxTextBodyPropertySource FrameVerticalOverflowSource,
        PptxTextAutofitMode FrameAutofitMode,
        string FrameAutofitModeValue,
        double FrameTextX,
        double FrameTextWidth,
        double FrameTextWrapWidth,
        double FrameTextHeight,
        double FrameClipX,
        double FrameClipWidth,
        double FrameClipY,
        double FrameClipHeight,
        int FrameColumnCount,
        double FrameColumnSpacing,
        TextAlignment SourceAlignment,
        TextRun Run,
        double EndX,
        IReadOnlyList<PptxTextAtomLayout> Atoms,
        PptxTextGlyphSpanLayout GlyphSpan,
        double? PdfCharacterSpacingOverride);

    private sealed record TextFontUse(
        string FamilyName,
        bool Bold,
        bool Italic,
        IReadOnlyList<int> CodePoints);

    private sealed record TextGlyphAtom(
        int CodePoint,
        string? Typeface,
        PptxGlyphTypefaceResolutionSource TypefaceResolutionSource,
        ushort GlyphId,
        double Advance,
        double AdjustmentBefore);

    internal readonly record struct TextOutline(RgbColor Color, double Alpha, double Width);

    private readonly record struct TextCapsFragment(string Text, double FontScale);

    private readonly record struct PptxTextLineMetrics(double BaselineOffset, double LineAdvance, string Source);

    private readonly record struct PptxTextFlowSegment(
        string Text,
        string AdvanceText,
        PptxTextFlowSegmentKind Kind,
        bool Draw,
        bool PreventCoalesce,
        double FontScale);

    private enum PptxTabAlignment
    {
        Left,
        Center,
        Right
    }

    private readonly record struct PptxTabStop(double Position, PptxTabAlignment Alignment);

    private readonly record struct ResolvedParagraphTextStyle(
        TextAlignment Alignment,
        string? AlignmentValue,
        XElement? Properties,
        XElement? DefaultRunProperties,
        double FontSize,
        double SpacingBefore,
        double SpacingAfter,
        LineSpacing LineSpacing,
        ParagraphIndent Indent,
        IReadOnlyList<PptxTabStop> TabStops,
        double DefaultTabSize);

    private readonly record struct ResolvedEndParagraphTextStyle(
        double FontSize,
        string? Typeface,
        bool Bold,
        bool Italic);

    internal readonly record struct ResolvedRunTextStyle(
        double NominalFontSize,
        double FontSize,
        double CharacterSpacing,
        double BaselineOffset,
        RgbColor Color,
        PptxRunTextColorSource ColorSource,
        double Alpha,
        TextOutline? Outline,
        (RgbColor Color, double Alpha)? Highlight,
        bool HasHyperlinkClick,
        string? HyperlinkClickId,
        string? HyperlinkClickAction,
        bool Bold,
        bool Italic,
        bool Underline,
        string? UnderlineValue,
        bool Strike,
        string? StrikeValue,
        string? CapsValue,
        bool KerningEnabled,
        PptxThemeTypefaceSource TypefaceSource,
        string? Typeface);

    internal enum PptxRunTextColorSource
    {
        RunNoFill,
        RunSolidFill,
        TableTextStyle,
        ThemeHyperlink,
        ShapeFontRef,
        DefaultNoFill,
        DefaultSolidFill,
        FallbackBlack
    }

    private sealed record PptxTextFrameModel(
        XElement Shape,
        XElement TextBody,
        XElement? InheritedTextBody,
        int InheritedPlaceholderCount,
        bool UsesInheritedShapeBounds,
        PptxTheme Theme,
        PptxTextBodyProperties BodyProperties,
        ShapeBounds Bounds,
        int? TableRowIndex,
        int? TableColumnIndex,
        int? TableRowSpan,
        int? TableColumnSpan,
        double? TableDeclaredRowHeight,
        double? TableDeclaredRowSpanHeight,
        double? TableDeclaredHeight,
        double? TableHeightSlackFactor,
        TextInsets Insets,
        double FontScale,
        double LineSpacingScale,
        double TextX,
        double TextWidth,
        double TextWrapWidth,
        double TextHeight,
        double TextClipX,
        double TextClipWidth,
        double TextClipY,
        double TextClipHeight,
        int ColumnCount,
        double ColumnSpacing,
        double RotationCenterX,
        double RotationCenterY,
        double TextRotationDegrees,
        bool UseOfficeBaselineFloor,
        double FlowYTop,
        double VerticalOffset,
        PptxTextOrientation Orientation,
        (RgbColor Color, double Alpha)? ShapeFontPaint,
        IReadOnlyList<PptxTextParagraphModel> Paragraphs)
    {
        public TableVerticalSlots? VerticalSlots { get; init; }
        public double? TableTop { get; init; }
        public double? TypographyRotationOverride { get; init; }
        public bool GroupPreservesTextAxes { get; init; }
        public double TypographyRotationDegrees => TypographyRotationOverride ?? TextRotationDegrees;
    }

    internal sealed record PptxTableCellTextFrame(
        XElement TextBody,
        int LeadingParagraphsToSkip,
        double X,
        double Y,
        double Width,
        double Height,
        int RowIndex,
        int ColumnIndex,
        int RowSpan,
        int ColumnSpan,
        double DeclaredRowHeight,
        double DeclaredRowSpanHeight,
        double DeclaredTableHeight,
        double TableHeightSlackFactor,
        TextInsets Insets,
        TextInsetSources InsetSources,
        TextInsetValues InsetValues,
        TextVerticalAnchor VerticalAnchor,
        string? VerticalAnchorValue,
        PptxTextBodyPropertySource VerticalAnchorSource,
        string? CellOrientationValue,
        bool AllowsHorizontalOverflow,
        PptxColorMap ColorMap,
        PptxSceneTableCellTextStyle TextStyle);

    private readonly record struct PptxTextBodyProperties(
        TextInsets Insets,
        TextInsetSources InsetSources,
        TextInsetValues InsetValues,
        PptxTextOrientation Orientation,
        string? OrientationValue,
        PptxTextBodyPropertySource OrientationSource,
        TextVerticalAnchor VerticalAnchor,
        string? VerticalAnchorValue,
        PptxTextBodyPropertySource VerticalAnchorSource,
        bool? AnchorCenter,
        string? AnchorCenterValue,
        PptxTextBodyPropertySource AnchorCenterSource,
        PptxTextWrapMode WrapMode,
        string? WrapValue,
        PptxTextBodyPropertySource WrapSource,
        PptxTextVerticalOverflow VerticalOverflow,
        string? VerticalOverflowValue,
        PptxTextBodyPropertySource VerticalOverflowSource,
        int ColumnCount,
        double ColumnSpacing,
        PptxTextBodyPropertySource ColumnSource,
        PptxTextBodyPropertySource ColumnCountSource,
        PptxTextBodyPropertySource ColumnSpacingSource,
        string? ColumnCountValue,
        string? ColumnSpacingValue,
        string AutofitModeValue,
        PptxTextBodyPropertySource AutofitModeSource,
        double FontScale,
        string? FontScaleValue,
        PptxTextBodyPropertySource FontScaleSource,
        double LineSpacingScale,
        string? LineSpacingReductionValue,
        PptxTextBodyPropertySource LineSpacingScaleSource,
        bool CompatibleLineSpacing,
        string? CompatibleLineSpacingValue,
        PptxTextBodyPropertySource CompatibleLineSpacingSource,
        double? RotationDegrees,
        string? RotationValue,
        PptxTextBodyPropertySource RotationDegreesSource)
    {
        public PptxTextAutofitMode AutofitMode { get; init; } = PptxTextAutofitMode.Absent;
        public bool RightToLeftColumns { get; init; }
        public bool UseParagraphSpacing { get; init; }
        public bool Upright { get; init; }
        public bool? ClipsHorizontalOverflow { get; init; }
        // The existing frame fallback applies when there is no recognized
        // horizontal setting. An explicit overflow leaves that axis open.
        public bool ClipsTextHorizontally => ClipsHorizontalOverflow ?? ClipsTextVerticalOverflow(VerticalOverflow);
    }

    internal enum PptxTextBodyPropertySource
    {
        DirectBodyPr,
        InheritedBodyPr,
        TableCellProperties,
        TableCellStyle,
        DefaultValue,
        ThemeBodyPr
    }

    internal readonly record struct TextInsetSources(
        PptxTextBodyPropertySource Left,
        PptxTextBodyPropertySource Right,
        PptxTextBodyPropertySource Top,
        PptxTextBodyPropertySource Bottom);

    internal readonly record struct TextInsetValues(
        string? Left,
        string? Right,
        string? Top,
        string? Bottom);

    private sealed record PptxTextParagraphModel(
        XElement Source,
        XElement? Properties,
        XElement? EndParagraphProperties,
        ResolvedEndParagraphTextStyle EndParagraphStyle,
        double EmptySpacingBefore,
        double EmptySpacingAfter,
        bool HasLayoutContent,
        bool HasVisibleContent,
        bool HasManualLineBreak,
        double FirstLineFallbackFontSize,
        int Level,
        PptxParagraphStyleCascade Cascade,
        PptxParagraphStyleCascade ResolvedStyleCascade,
        ResolvedParagraphTextStyle Style,
        PptxParagraphBulletModel Bullet,
        IReadOnlyList<PptxTextRunModel> Runs);

    private sealed record PptxParagraphBulletModel(
        PptxParagraphBulletKind Kind,
        string? Character,
        string? ResolvedCharacter,
        string? AutoNumberType,
        string? AutoNumberStartAtValue,
        int? AutoNumberStartAt,
        string? FontTypeface,
        string? FontCharset,
        string? ResolvedFontTypeface,
        PptxThemeTypefaceSource FontTypefaceSource,
        (RgbColor Color, double Alpha)? Paint,
        PptxParagraphBulletSizeKind SizeKind,
        string? SizeValue);

    internal enum PptxParagraphBulletKind
    {
        None,
        Character,
        AutoNumber,
        Blip
    }

    private enum PptxParagraphBulletSizeKind
    {
        Text,
        Percent,
        Points
    }

    private sealed record PptxParagraphStyleCascade(
        string LevelName,
        IReadOnlyList<PptxParagraphStyleLayer> Layers)
    {
        public XElement? ResolveDefaultProperties()
        {
            return MergeParagraphProperties(Layers.Select(layer => layer.Source).ToArray());
        }
    }

    internal sealed record PptxTextRunModel(
        int RunIndex,
        PptxTextRunKind Kind,
        XElement? Properties,
        PptxRunStyleCascade Cascade,
        string Text,
        ResolvedRunTextStyle Style);

    internal sealed record PptxRunStyleCascade(
        IReadOnlyList<PptxRunStyleLayer> Layers,
        XElement? ResolvedDefaultProperties)
    {
        public XElement? DirectProperties => Layers.FirstOrDefault(layer => layer.Kind == PptxRunStyleLayerKind.RunProperties)?.Source;
    }

    internal enum PptxRunStyleLayerKind
    {
        RunProperties,
        ParagraphDefaultRunProperties,
        ParagraphPropertiesDefaultRunProperties,
        ShapeListStyleDefaultRunProperties,
        InheritedPlaceholderDefaultRunProperties,
        MasterPlaceholderDefaultRunProperties,
        LayoutPlaceholderDefaultRunProperties,
        InheritedTextStyleDefaultRunProperties,
        DefaultTextStyleDefaultRunProperties
    }

    internal sealed record PptxRunStyleLayer(
        string Name,
        PptxRunStyleLayerKind Kind,
        XElement? Source);
}
