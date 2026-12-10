using System.Globalization;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed record DocxHeaderMarginTab(string PartName, int RunIndex, string Alignment);

internal readonly record struct DocxHorizontalRule(double Width, double Height, RgbColor Color);

internal readonly record struct DocxStaticPageFrame(
    double MarginOffsetX, double VerticalOffsetY, double Width, DocxFloatingWrapKind WrapKind,
    bool IsMarginRelative = false);

internal enum DocxParagraphSpacingMode
{
    Collapse,
    HtmlAutomatic,
    Additive
}

internal sealed record DocxParagraph(
    IReadOnlyList<DocxTextRun> Runs,
    IReadOnlyList<DocxInlineImage> Images,
    string? StyleId,
    DocxTextAlignment Alignment,
    string? AlignmentValue,
    double SpacingBeforePoints,
    double SpacingAfterPoints,
    double LineSpacingFactor,
    double? LineSpacingPoints,
    DocxParagraphSpacing Spacing,
    DocxParagraphKeepRules KeepRules,
    DocxListLabel? ListLabel)
{
    public DocxParagraphSpacingMode SpacingMode { get; init; }
    public DocxParagraphShading? Shading { get; init; }
    public DocxHorizontalRule? HorizontalRule { get; init; }
    public bool HasParagraphBorders { get; init; }
    public DocxParagraphBorder? TextBoxTopBorder { get; init; }
    public DocxParagraphBorder? BottomBorder { get; init; }
    public DocxParagraphBorder? LeftBorder { get; init; }
    public DocxParagraphBorder? UniformHorizontalBorders { get; init; }
    public DocxParagraphBorder? IsolatedBoxBorder { get; init; }
    public DocxParagraphIndent Indent { get; init; } = DocxParagraphIndent.Empty;
    public DocxParagraphIndent DirectIndent { get; init; } = DocxParagraphIndent.Empty;
    public IReadOnlyList<DocxTabStop> TabStops { get; init; } = [];
    public DocxHeaderMarginTab? HeaderMarginTab { get; init; }
    public DocxStaticPageFrame? StaticPageFrame { get; init; }
    public bool SuppressHangingIndentTab { get; init; }
    public bool? SnapToGrid { get; init; }
    public string? SnapToGridValue { get; init; }
    internal double? CharacterGridLinePitch { get; init; }
    public bool PageBreakBefore { get; init; }
    public bool HasClearTextWrappingBreak { get; init; }
    public bool? WordWrap { get; init; }
    public string? WordWrapValue { get; init; }
    public DocxParagraphStyleResolution StyleResolution { get; init; } = DocxParagraphStyleResolution.Empty;
    // Only contextual spacing uses the declared default identity. Keep the
    // authored StyleId and the existing property inheritance intact.
    public string? ContextualSpacingDefaultStyleId { get; init; }
    public IReadOnlyList<DocxInlineReference> InlineReferences { get; init; } = [];
    public IReadOnlyList<DocxCommentRange> CommentRanges { get; init; } = [];
    public DocxSplitCommentFragment? SplitComments { get; init; }
    public IReadOnlyList<DocxRevisionRange> RevisionRanges { get; init; } = [];
    public IReadOnlyList<DocxInlineTextBox> InlineTextBoxes { get; init; } = [];
    public IReadOnlyList<DocxParagraphDrawingOwner> DrawingOwners { get; init; } = [];
    public IReadOnlyList<DocxDrawingTextPosition> DrawingTextPositions { get; init; } = [];
    // Known hidden drawing payloads do not represent a visible math omission.
    // Keep this source count when paragraph marks are consumed or stories move.
    public int HiddenDrawingEquationSourceCount { get; init; }
    public IReadOnlyList<DocxEquation> Equations { get; init; } = [];
    private IReadOnlyList<DocxInlineItem>? inlineContent;
    private IReadOnlyList<DocxTextRun>? inlineContentRuns;
    private IReadOnlyList<DocxInlineImage>? inlineContentImages;
    private IReadOnlyList<DocxEquation>? inlineContentEquations;
    private IReadOnlyList<DocxInlineTextBox>? inlineContentTextBoxes;
    public IReadOnlyList<DocxInlineItem>? InlineContent
    {
        // Transformed legacy paragraphs must rebuild this source view. Do not
        // read stale text/style objects after a coordinator replaces a collection.
        get => ReferenceEquals(inlineContentRuns, Runs) && ReferenceEquals(inlineContentImages, Images) &&
            ReferenceEquals(inlineContentEquations, Equations) && ReferenceEquals(inlineContentTextBoxes, InlineTextBoxes)
                ? inlineContent : null;
        init
        {
            inlineContent = value;
            inlineContentRuns = Runs;
            inlineContentImages = Images;
            inlineContentEquations = Equations;
            inlineContentTextBoxes = InlineTextBoxes;
        }
    }
    public IReadOnlyList<DocxFieldReference> FieldReferences { get; init; } = [];
    public IReadOnlyList<DocxHyperlinkSpan> Hyperlinks { get; init; } = [];
    public IReadOnlyList<DocxBookmarkAnchor> BookmarkAnchors { get; init; } = [];
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
    // The unique parsed pPr change owns already-resolved paragraph properties.
    // Keep it distinct from inherited, run, mark and range revision metadata.
    public DocxRevisionInfo? PropertyRevision { get; init; }
    // Actual nonprinting sources and run-formatting metadata own revision refs.
    // Visible content revisions retain their specific text/picture/box owners.
    public IReadOnlyList<DocxNonRenderingRunOwner> NonRenderingRunOwners { get; init; } = [];
    public bool HasDeletedParagraphMark { get; init; }
    public bool HasHiddenParagraphMark { get; init; }
    public bool HasStyleSeparator { get; init; }
    public (int SourceLength, double RightFromTable) LeadingTableClearance { get; init; }
    // Final/Simple paragraph joins consume actual source marks. Their revision
    // objects remain available for review without owning visible inline content.
    public IReadOnlyList<DocxTextRun> ConsumedParagraphMarks { get; init; } = [];

    // Hidden deletions/move-from text in Final/Simple views still size Office
    // autofit columns. Original rejects insertions/move-to text and excludes
    // those runs from both painting and this measurement text.
    public string DeletedText { get; init; } = string.Empty;

    // Pilcrow (paragraph-mark) run size through the style cascade, excluding direct
    // run formatting. Office sizes row-end and break-spill spaces at pilcrow size
    // (spill probes 2026-09-28: marker-direct 9pt carries 12pt spills). Null keeps
    // legacy run-size behavior (synthetic and unresolvable paragraphs).
    public double? ParagraphMarkFontSize { get; init; }
    // Comment autofit retains an empty mark run for anchors. Plain comment
    // stories retain a space run for their printed terminal blank's face.
    public DocxTextRun? ParagraphMarkRun { get; init; }

    public (double? Points, string? Value) ResolveLeftIndent(DocxNumberingIndent? numberingIndent)
    {
        if (Indent.CharacterLeftPoints is double characterOffset)
        {
            // The inherited character offset shifts the list marker and body
            // together. The level still supplies its physical hanging inset.
            return (characterOffset + (numberingIndent?.LeftPoints ?? 0d), null);
        }

        return ResolveIndentSide(DirectIndent.LeftPoints is not null, Indent.LeftPoints, Indent.LeftValue,
            numberingIndent?.LeftPoints, numberingIndent?.LeftValue);
    }

    public (double? Points, string? Value) ResolveRightIndent(DocxNumberingIndent? numberingIndent)
        => ResolveIndentSide(DirectIndent.RightPoints is not null, Indent.RightPoints, Indent.RightValue,
            numberingIndent?.RightPoints, numberingIndent?.RightValue);

    public (double FirstLine, double Hanging) ResolveListFirstLineIndent(DocxNumberingIndent level)
    {
        // First-line and hanging offsets are inherited as one formatting choice.
        if (!DirectIndent.HasFirstLineIndent && (level.FirstLinePoints is not null || level.HangingPoints is not null))
            return (level.FirstLinePoints ?? 0d, level.HangingPoints ?? 0d);

        return (Indent.FirstLinePoints ?? 0d, Indent.HangingPoints ?? 0d);
    }

    // Direct formatting (including zero) wins over numbering-level formatting,
    // which takes precedence over the inherited paragraph indent.
    private static (double? Points, string? Value) ResolveIndentSide(
        bool hasDirectIndent, double? paragraphPoints, string? paragraphValue, double? levelPoints, string? levelValue)
        => !hasDirectIndent && levelPoints is not null ? (levelPoints, levelValue) : (paragraphPoints, paragraphValue);

    public DocxEffectiveParagraphProperties EffectiveProperties => new(
        StyleId,
        Alignment,
        AlignmentValue,
        SpacingBeforePoints,
        SpacingAfterPoints,
        LineSpacingFactor,
        LineSpacingPoints,
        Spacing,
        KeepRules,
        Indent,
        TabStops,
        SnapToGrid,
        SnapToGridValue,
        WordWrap,
        WordWrapValue,
        StyleResolution,
        Shading);
}

internal sealed record DocxNonRenderingRunOwner(int SourceRunIndex, IReadOnlyList<DocxRevisionInfo> Revisions);

internal sealed record DocxEffectiveParagraphProperties(
    string? StyleId,
    DocxTextAlignment Alignment,
    string? AlignmentValue,
    double SpacingBeforePoints,
    double SpacingAfterPoints,
    double LineSpacingFactor,
    double? LineSpacingPoints,
    DocxParagraphSpacing Spacing,
    DocxParagraphKeepRules KeepRules,
    DocxParagraphIndent Indent,
    IReadOnlyList<DocxTabStop> TabStops,
    bool? SnapToGrid,
    string? SnapToGridValue,
    bool? WordWrap,
    string? WordWrapValue,
    DocxParagraphStyleResolution StyleResolution,
    DocxParagraphShading? Shading = null);

internal sealed record DocxParagraphBorder(DocxTableCellBorder Edge, double SpacePoints,
    bool EnclosesGroup = false, bool HasSingleSides = false);

internal readonly record struct DocxParagraphShading(string? FillHex, string? Value, string? ColorHex)
{
    // A clear pattern contributes no foreground. The renderer leaves its
    // background untouched when no explicit fill color resolves.
    internal bool IsEmptyClearFill =>
        (Value is null || Value.Equals("clear", StringComparison.OrdinalIgnoreCase)) &&
        (FillHex is null || FillHex.Equals("auto", StringComparison.OrdinalIgnoreCase));
}

internal sealed record DocxParagraphStyleResolution(
    string? StyleId,
    bool StyleFound,
    int StyleDepth,
    bool HasDocumentDefaultParagraphProperties,
    bool HasDirectParagraphProperties,
    bool HasTableStyleParagraphProperties)
{
    public static DocxParagraphStyleResolution Empty { get; } = new(null, false, 0, false, false, false);
}

// TextOffset is relative to SourceRunIndex, like emitted text-segment offsets.
internal sealed record DocxBookmarkAnchor(
    string? Id,
    string? Name,
    int SourceRunIndex,
    int TextRunIndex,
    int TextOffset)
{
    // Position in the retained ordered source, before the next inline item.
    // Null preserves the legacy run-relative fallback for unmigrated paragraphs.
    public int? InlineItemIndex { get; init; }
    public DocxMathBookmark? MathSource { get; init; }
    // Ordinal within a proved same-name group in the main story.
    public int SourceOrder { get; init; }
}

internal sealed record DocxInlineReference(
    DocxRelatedStoryKind Kind,
    string? Id,
    string? CustomMarkFollowsValue,
    string? DisplayText,
    int SourceRunIndex,
    int RunChildIndex,
    int TextOffsetInRun)
{
    public string? CustomMarkText { get; init; }
    public bool RestoresDeletedCustomMark { get; init; }
    public DocxRevisionInfo? Revision { get; init; }
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
    public DocxTextRun? DisplayRun { get; init; }
    public string? NoteNumberRestartValue { get; init; }
}

internal sealed record DocxCommentRange(
    string? Id,
    int? StartSourceRunIndex,
    int? StartTextOffset,
    int? EndSourceRunIndex,
    int? EndTextOffset,
    int? ReferenceSourceRunIndex,
    int? ReferenceTextOffset)
{
    public int? StartInlineItemIndex { get; init; }
    public int? EndInlineItemIndex { get; init; }
    public bool InFractionNumerator { get; init; }
}

internal sealed record DocxSplitCommentRange(int FirstPart, int LastPart, int StartRunIndex,
    int StartTextOffset, int? StartItemIndex, DocxCommentRange End);

internal readonly record struct DocxSplitCommentFragment(int Part, DocxSplitCommentRanges Ranges);

// One shared interval index per body sequence. Midpoints store the last part
// reached by their subtree, so disjoint selections are skipped during paint.
internal sealed class DocxSplitCommentRanges
{
    private readonly IReadOnlyList<DocxSplitCommentRange> ranges;
    private readonly int[] lastParts;

    public DocxSplitCommentRanges(IReadOnlyList<DocxSplitCommentRange> ranges, CancellationToken token)
    {
        this.ranges = ranges;
        lastParts = new int[ranges.Count];
        SetBounds(0, ranges.Count);

        int SetBounds(int start, int end)
        {
            if (start == end) return -1;
            token.ThrowIfCancellationRequested();
            int middle = start + (end - start) / 2;
            return lastParts[middle] = Math.Max(ranges[middle].LastPart,
                Math.Max(SetBounds(start, middle), SetBounds(middle + 1, end)));
        }
    }

    public void VisitContainingPart(int part, Action<DocxSplitCommentRange> visit, CancellationToken token)
    {
        Visit(0, ranges.Count);

        void Visit(int start, int end)
        {
            if (start == end || ranges[start].FirstPart > part) return;
            int middle = start + (end - start) / 2;
            if (lastParts[middle] < part) return;
            token.ThrowIfCancellationRequested();
            Visit(start, middle);
            DocxSplitCommentRange range = ranges[middle];
            if (range.FirstPart <= part && range.LastPart >= part)
                visit(range);
            Visit(middle + 1, end);
        }
    }
}

internal enum DocxInlineMoveOwnership { Unresolved, Complete, Partial }

internal sealed record DocxRevisionRange(
    DocxRevisionKind Kind,
    string? Id,
    string? Name,
    string? Author,
    string? Date,
    int? StartSourceRunIndex,
    int? StartTextOffset,
    int? EndSourceRunIndex,
    int? EndTextOffset)
{
    // Only the reader can prove a closed range contains no source payload.
    // Legacy/synthetic ranges remain conservative, even at equal text offsets.
    public bool HasContentSource { get; init; } = true;

    // A closed, paired range can duplicate some or all of its explicit owners.
    public DocxInlineMoveOwnership InlineMoveOwnership { get; init; }
}

internal sealed record DocxFieldReference(
    DocxFieldKind Kind,
    DocxFieldSourceKind SourceKind,
    string? Instruction,
    string? Placeholder,
    int SourceRunIndex,
    int TextRunIndex,
    int TextRunCount,
    int TextLength)
{
    public bool HasSeparate { get; init; }
    public bool HasCachedResult { get; init; }
    public bool HasEmptyLockedCounterResult { get; init; }
    public bool CanUpdateSectionPages { get; init; }
    public bool RendersCachedResult { get; init; }
    public bool UsesPlaceholder { get; init; }
    public bool CounterReplacedByOuterField { get; init; }
    public int NestingDepth { get; init; }
    public int InstructionRunCount { get; init; }
    public int ResultRunCount { get; init; }
}

internal sealed record DocxHyperlinkSpan(
    string? Anchor,
    string? Target,
    string? TargetMode,
    string? ResolvedTarget,
    int SourceRunStartIndex,
    int SourceRunCount,
    int TextRunStartIndex,
    int TextRunCount)
{
    // Mathematical source ranges stay distinct from prose-run ranges.
    public bool IsMathContent { get; init; }
    // Root-row selections share the paragraph slot. Links inside mathematical
    // arguments retain their local measured bounds.
    public bool IsMathRootContent { get; init; }
    public int? StartInlineItemIndex { get; init; }
    public int? EndInlineItemIndex { get; init; }
}

internal sealed record DocxTabStop(
    double? PositionPoints,
    string? PositionValue,
    string? Value,
    string? LeaderValue)
{
    // Layout uses left-to-right frames. Keep the authored token for inspection.
    public DocxTabStopKind Kind
    {
        get
        {
            const StringComparison comparison = StringComparison.OrdinalIgnoreCase;
            if (Value is null || Value.Equals("left", comparison) || Value.Equals("start", comparison)) return DocxTabStopKind.Left;
            if (Value.Equals("right", comparison) || Value.Equals("end", comparison)) return DocxTabStopKind.Right;
            if (Value.Equals("center", comparison)) return DocxTabStopKind.Center;
            if (Value.Equals("decimal", comparison)) return DocxTabStopKind.Decimal;
            if (Value.Equals("clear", comparison)) return DocxTabStopKind.Clear;
            if (Value.Equals("bar", comparison)) return DocxTabStopKind.Bar;
            if (Value.Equals("num", comparison)) return DocxTabStopKind.Numbering;
            return DocxTabStopKind.Unknown;
        }
    }
}

internal enum DocxTabStopKind
{
    Left,
    Right,
    Center,
    Decimal,
    Clear,
    Bar,
    Numbering,
    Unknown
}

internal sealed record DocxParagraphSpacing(
    string? BeforeValue,
    string? AfterValue,
    string? BeforeLinesValue,
    string? AfterLinesValue,
    string? BeforeAutoSpacingValue,
    string? AfterAutoSpacingValue,
    string? LineValue,
    string? LineRuleValue,
    bool? ContextualSpacing)
{
    public static DocxParagraphSpacing Empty { get; } = new(null, null, null, null, null, null, null, null, null);

    public DocxParagraphSpacing Merge(DocxParagraphSpacing other, out bool replaceBefore, out bool replaceAfter)
    {
        replaceBefore = HasBeforeSpacingSide(other) && !KeepInheritedLineSpacing(BeforeLinesValue, BeforeAutoSpacingValue,
            other.BeforeLinesValue, other.BeforeAutoSpacingValue);
        replaceAfter = HasAfterSpacingSide(other) && !KeepInheritedLineSpacing(AfterLinesValue, AfterAutoSpacingValue,
            other.AfterLinesValue, other.AfterAutoSpacingValue);
        return new DocxParagraphSpacing(
            replaceBefore ? other.BeforeValue : BeforeValue,
            replaceAfter ? other.AfterValue : AfterValue,
            replaceBefore ? other.BeforeLinesValue : BeforeLinesValue,
            replaceAfter ? other.AfterLinesValue : AfterLinesValue,
            replaceBefore ? other.BeforeAutoSpacingValue : BeforeAutoSpacingValue,
            replaceAfter ? other.AfterAutoSpacingValue : AfterAutoSpacingValue,
            other.LineValue ?? LineValue,
            // A local numeric line value with no rule uses automatic spacing.
            // A rule-only override reinterprets the inherited numeric value.
            other.LineValue is not null ? other.LineRuleValue : other.LineRuleValue ?? LineRuleValue,
            other.ContextualSpacing ?? ContextualSpacing);
    }

    // Word keeps an earlier effective nonzero line value against a later absolute-only declaration.
    private static bool KeepInheritedLineSpacing(string? earlierLines, string? earlierAutomatic,
        string? laterLines, string? laterAutomatic) =>
        laterLines is null && laterAutomatic is null && !OoxBoolean.IsTrue(earlierAutomatic) &&
        int.TryParse(earlierLines, NumberStyles.Integer, CultureInfo.InvariantCulture, out int hundredths) && hundredths != 0;

    internal static bool HasBeforeSpacingSide(DocxParagraphSpacing spacing)
    {
        return spacing.BeforeValue is not null ||
            spacing.BeforeLinesValue is not null ||
            spacing.BeforeAutoSpacingValue is not null;
    }

    internal static bool HasAfterSpacingSide(DocxParagraphSpacing spacing)
    {
        return spacing.AfterValue is not null ||
            spacing.AfterLinesValue is not null ||
            spacing.AfterAutoSpacingValue is not null;
    }

    internal bool HasBoundedAbsoluteSpacing(uint maximum)
    {
        return IsBoundedTwips(BeforeValue, maximum) && IsBoundedTwips(AfterValue, maximum);

        static bool IsBoundedTwips(string? value, uint limit) => value is null ||
            (uint.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out uint twips)
                ? twips <= limit
                : OoxUnits.ReadUniversalTwipsMeasure(value) is { } physical && physical <= limit);
    }
}

internal sealed record DocxParagraphKeepRules(
    bool? KeepNext,
    bool? KeepLines,
    bool? WidowControl)
{
    public static DocxParagraphKeepRules Empty { get; } = new(null, null, null);

    public DocxParagraphKeepRules Merge(DocxParagraphKeepRules other)
    {
        return new DocxParagraphKeepRules(
            other.KeepNext ?? KeepNext,
            other.KeepLines ?? KeepLines,
            other.WidowControl ?? WidowControl);
    }
}

internal sealed record DocxParagraphIndent(
    double? LeftPoints,
    double? RightPoints,
    double? FirstLinePoints,
    double? HangingPoints,
    string? LeftValue,
    string? RightValue,
    string? FirstLineValue,
    string? HangingValue)
{
    public static DocxParagraphIndent Empty { get; } = new(null, null, null, null, null, null, null, null);
    public double? CharacterLeftPoints { get; init; }
    public bool HasFirstLineIndent => FirstLinePoints is not null || HangingPoints is not null ||
        FirstLineValue is not null || HangingValue is not null;

    public DocxParagraphIndent Merge(DocxParagraphIndent other)
    {
        bool hasOtherFirstLineSide = other.FirstLineValue is not null || other.HangingValue is not null;
        return new DocxParagraphIndent(
            other.LeftPoints ?? LeftPoints,
            other.RightPoints ?? RightPoints,
            hasOtherFirstLineSide ? other.FirstLinePoints : FirstLinePoints,
            hasOtherFirstLineSide ? other.HangingPoints : HangingPoints,
            other.LeftValue ?? LeftValue,
            other.RightValue ?? RightValue,
            hasOtherFirstLineSide ? other.FirstLineValue : FirstLineValue,
            hasOtherFirstLineSide ? other.HangingValue : HangingValue);
    }
}

internal sealed record DocxListLabel(
    string Text,
    string FormatValue,
    string LevelTextValue,
    string SuffixValue,
    string NumberId,
    int Level,
    DocxNumberingIndent Indent,
    DocxTextRunStyle Style)
{
    // Decoration and revision ownership are independent of the first text run.
    // Placement-time font/spacing decisions remain on the actual base run.
    public DocxTextRun? DecorationSource { get; init; }
    public DocxNumberingChange? NumberingChange { get; init; }
    public string? AbstractNumberId { get; init; }
    public string? JustificationValue { get; init; }
    public bool RightToLeft { get; init; }
    public string DisplayText => (NumberingChange?.PreviousText ?? string.Empty) + Text;
}

// Derived original/current counters retain an actual source mark as their
// trigger. They are not new source revisions and must not create balloons.
internal sealed record DocxNumberingChange(string PreviousText, DocxRevisionInfo SourceMark);

internal sealed record DocxNumberingIndent(
    double? LeftPoints,
    double? RightPoints,
    double? FirstLinePoints,
    double? HangingPoints,
    double? NumberingTabPositionPoints,
    string? LeftValue,
    string? RightValue,
    string? FirstLineValue,
    string? HangingValue)
{
    public static DocxNumberingIndent Empty { get; } = new(null, null, null, null, null, null, null, null, null);
}

// R17: parsed run vertical alignment. The raw w:val spelling stays on
// VerticalAlignmentValue as provenance; execution switches on the parsed enum so
// superscript/subscript handling cannot drift between measurement and reading.
// Unknown spellings fall back to Baseline, matching the legacy comparisons, which
// only special-cased the two script shifts (measurement compared case-insensitively).
internal enum DocxRunVerticalAlignment
{
    Baseline,
    Superscript,
    Subscript
}

internal sealed record DocxTextRun(
    string Text,
    double FontSize,
    string? ColorHex,
    bool Bold,
    bool Italic,
    bool Underline,
    string? UnderlineValue,
    string? FontFamily,
    double CharacterSpacingPoints,
    bool AllCaps,
    string? VerticalAlignmentValue,
    bool Strike,
    string? StrikeValue,
    bool DoubleStrike,
    string? DoubleStrikeValue,
    string? HighlightValue,
    string? ShadingFillHex,
    string? ShadingValue,
    string? ShadingColor,
    bool SmallCaps,
    string? SmallCapsValue,
    bool Hidden,
    string? HiddenValue,
    string? UnderlineColorHex)
{

    public DocxTextRun(
        string Text,
        double FontSize,
        string? ColorHex,
        bool Bold,
        bool Italic,
        bool Underline,
        string? UnderlineValue,
        string? FontFamily)
        : this(Text, FontSize, ColorHex, Bold, Italic, Underline, UnderlineValue, FontFamily, 0d, false, null, false, null, false, null, null, null, null, null, false, null, false, null, null)
    {
    }

    public DocxTextRun(
        string Text,
        double FontSize,
        string? ColorHex,
        bool Bold,
        bool Italic,
        bool Underline,
        string? UnderlineValue,
        string? FontFamily,
        double CharacterSpacingPoints)
        : this(Text, FontSize, ColorHex, Bold, Italic, Underline, UnderlineValue, FontFamily, CharacterSpacingPoints, false, null, false, null, false, null, null, null, null, null, false, null, false, null, null)
    {
    }
    public DocxRunFonts Fonts { get; init; } = DocxRunFonts.Empty;
    public bool HasNoTextHighlight => HighlightValue is null or "none";
    public bool ForceComplexScript { get; init; }
    public string? KerningMinimumHalfPointsValue { get; init; }
    public bool PairKerningEnabled { get; init; } = true;
    public DocxRunFitSpec? FitText { get; init; }
    public DocxFittedRun? FittedRun { get; init; }
    public double CharacterWidthScale { get; init; } = 1d;
    // Keep an authored width group on its measured fit path when both values occur.
    public double HorizontalTextScale => FittedRun?.Scale ?? (FitText is null ? CharacterWidthScale : 1d);
    // Retained from an explicit footnoteRef/endnoteRef in the related story;
    // ordinary text and custom marks never acquire this role from their value/style.
    public bool IsAutomaticNoteStoryMarker { get; init; }
    public bool IsAutomaticNoteReferenceMarker { get; init; }
    // Absolute source offset of an explicitly owned literal note character.
    // Slices retain the offset, so only that character bypasses break hiding.
    public int? LiteralNoteMarkerOffset { get; init; }
    // Set only on a qualified Word-compatible body clone; source metadata stays unchanged.
    public bool UseLogicalSizeForPdfAdvances { get; init; }

    // Typed field identity for PAGE/NUMPAGES placeholders. Null for ordinary text, including
    // literal {PAGE}/{NUMPAGES} content, so downstream substitution touches only actual fields.
    public DocxFieldKind? FieldKind { get; init; }
    public DocxCounterFormat? CounterFormat { get; init; }

    // Office A/B (w56 superscript plus w57b subscript size curves, Word-COM rendered):
    // style-less unsized super/subscript runs scale glyphs from the 11pt document
    // default, not the 12pt body fallback, while paragraph layout keeps the resolved
    // nominal (max-nominal stays 12 there). Null means nominal (explicit, styled, or
    // table-linked sizes, plus all non-script runs).
    public double? ScriptBaseFontSize { get; init; }
    public DocxRunStyleResolution StyleResolution { get; init; } = DocxRunStyleResolution.Empty;
    public int SourceRunIndex { get; init; } = -1;
    public int SourceTextOffsetInRun { get; init; } = 0;
    // Projected fields and note marks may share a source boundary with drawings.
    public int? SourceDrawingIndexInRun { get; init; }
    public DocxRevisionInfo? Revision { get; init; }
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];

    public DocxEffectiveRunProperties EffectiveProperties => new(
        FontSize,
        ColorHex,
        Bold,
        Italic,
        Underline,
        UnderlineValue,
        FontFamily,
        Fonts,
        CharacterSpacingPoints,
        AllCaps,
        VerticalAlignmentValue,
        Strike,
        StrikeValue,
        DoubleStrike,
        DoubleStrikeValue,
        HighlightValue,
        ShadingFillHex,
        ShadingValue,
        ShadingColor,
        SmallCaps,
        SmallCapsValue,
        Hidden,
        HiddenValue,
        UnderlineColorHex,
        StyleResolution)
    {
        ForceComplexScript = ForceComplexScript,
        KerningMinimumHalfPointsValue = KerningMinimumHalfPointsValue,
        PairKerningEnabled = PairKerningEnabled,
        HorizontalTextScale = HorizontalTextScale
    };

    public DocxRunVerticalAlignment VerticalAlignment => ParseVerticalAlignment(VerticalAlignmentValue);

    internal static string ResolveDisplayText(string text, bool allCaps) => allCaps ? text.ToUpperInvariant() : text;

    public static DocxRunVerticalAlignment ParseVerticalAlignment(string? value)
    {
        if (string.Equals(value, "superscript", StringComparison.OrdinalIgnoreCase))
        {
            return DocxRunVerticalAlignment.Superscript;
        }

        if (string.Equals(value, "subscript", StringComparison.OrdinalIgnoreCase))
        {
            return DocxRunVerticalAlignment.Subscript;
        }

        return DocxRunVerticalAlignment.Baseline;
    }
}

internal sealed record DocxEffectiveRunProperties(
    double FontSize,
    string? ColorHex,
    bool Bold,
    bool Italic,
    bool Underline,
    string? UnderlineValue,
    string? FontFamily,
    DocxRunFonts Fonts,
    double CharacterSpacingPoints,
    bool AllCaps,
    string? VerticalAlignmentValue,
    bool Strike,
    string? StrikeValue,
    bool DoubleStrike,
    string? DoubleStrikeValue,
    string? HighlightValue,
    string? ShadingFillHex,
    string? ShadingValue,
    string? ShadingColor,
    bool SmallCaps,
    string? SmallCapsValue,
    bool Hidden,
    string? HiddenValue,
    string? UnderlineColorHex,
    DocxRunStyleResolution StyleResolution)
{
    public bool ForceComplexScript { get; init; }
    public string? KerningMinimumHalfPointsValue { get; init; }
    public bool PairKerningEnabled { get; init; } = true;
    public double HorizontalTextScale { get; init; } = 1d;
    public DocxRunVerticalAlignment VerticalAlignment => DocxTextRun.ParseVerticalAlignment(VerticalAlignmentValue);
}

internal sealed record DocxRunStyleResolution(
    string? CharacterStyleId,
    bool CharacterStyleFound,
    int CharacterStyleDepth,
    bool HasDocumentDefaultRunProperties,
    bool HasParagraphStyleRunProperties,
    bool HasCharacterStyleRunProperties,
    bool HasDirectRunProperties,
    bool HasTableStyleRunProperties)
{
    public static DocxRunStyleResolution Empty { get; } = new(null, false, 0, false, false, false, false, false);
}

internal sealed record DocxRevisionInfo
{
    public DocxRevisionInfo(
        DocxRevisionKind kind,
        string? id,
        string? author,
        string? date,
        string sourceElement,
        DocxRevisionPropertyFamily? propertyChangeFamily,
        IReadOnlyList<string> propertyElementNames)
    {
        Kind = kind;
        Id = id;
        Author = author;
        Date = date;
        SourceElement = sourceElement;
        PropertyChangeFamily = propertyChangeFamily;
        PropertyElementNames = propertyElementNames.ToArray();
    }

    public DocxRevisionKind Kind { get; init; }

    public string? Id { get; init; }

    public string? Author { get; init; }

    public string? Date { get; init; }

    public string SourceElement { get; init; }

    public DocxRevisionPropertyFamily? PropertyChangeFamily { get; init; }

    public IReadOnlyList<string> PropertyElementNames { get; init; }

    public DocxRunFormattingChange? RunFormattingChange { get; init; }

    // The source reader verified this inline wrapper in a story-local move pair.
    public bool IsPairedInlineMove { get; init; }
}

// Resolved before/after values, independent of source token spelling and layout.
// Null fields are unchanged; a null record retains the generic revision summary.
internal readonly record struct DocxRunFormattingChange(bool? Bold, bool? Italic);

internal sealed record DocxTextRunStyle(
    double? FontSize,
    string? ColorHex,
    bool? Bold,
    bool? Italic,
    bool? Underline,
    string? UnderlineValue,
    string? FontFamily,
    DocxRunFonts Fonts,
    double? CharacterSpacingPoints,
    bool? AllCaps,
    string? VerticalAlignmentValue,
    bool? Strike,
    string? StrikeValue,
    bool? DoubleStrike,
    string? DoubleStrikeValue,
    string? HighlightValue,
    string? ShadingFillHex,
    string? ShadingValue,
    string? ShadingColor,
    bool? SmallCaps,
    string? SmallCapsValue,
    bool? Hidden,
    string? HiddenValue,
    string? UnderlineColorHex)
{
    public string? KerningMinimumHalfPointsValue { get; init; }
    public double? CharacterWidthScale { get; init; }

    public DocxTextRunStyle(
        double? FontSize,
        string? ColorHex,
        bool? Bold,
        bool? Italic,
        bool? Underline,
        string? UnderlineValue,
        string? FontFamily,
        DocxRunFonts Fonts)
        : this(FontSize, ColorHex, Bold, Italic, Underline, UnderlineValue, FontFamily, Fonts, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null)
    {
    }
    public static DocxTextRunStyle Empty { get; } = new(null, null, null, null, null, null, null, DocxRunFonts.Empty, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null);

    public DocxTextRun ApplyTo(DocxTextRun? baseRun, string text, double fallbackFontSize)
    {
        var source = baseRun ?? new DocxTextRun(string.Empty, fallbackFontSize, null, false, false, false, null, null);
        return new DocxTextRun(
            text,
            FontSize ?? source.FontSize,
            ColorHex ?? source.ColorHex,
            Bold ?? source.Bold,
            Italic ?? source.Italic,
            Underline ?? source.Underline,
            UnderlineValue ?? source.UnderlineValue,
            FontFamily ?? source.FontFamily,
            CharacterSpacingPoints ?? source.CharacterSpacingPoints,
            AllCaps ?? source.AllCaps,
            VerticalAlignmentValue ?? source.VerticalAlignmentValue,
            Strike ?? source.Strike,
            StrikeValue ?? source.StrikeValue,
            DoubleStrike ?? source.DoubleStrike,
            DoubleStrikeValue ?? source.DoubleStrikeValue,
            HighlightValue ?? source.HighlightValue,
            ShadingFillHex ?? source.ShadingFillHex,
            ShadingValue ?? source.ShadingValue,
            ShadingColor ?? source.ShadingColor,
            SmallCaps ?? source.SmallCaps,
            SmallCapsValue ?? source.SmallCapsValue,
            Hidden ?? source.Hidden,
            HiddenValue ?? source.HiddenValue,
            UnderlineColorHex ?? source.UnderlineColorHex)
        {
            Fonts = source.Fonts.Merge(Fonts),
            KerningMinimumHalfPointsValue = KerningMinimumHalfPointsValue ?? source.KerningMinimumHalfPointsValue,
            CharacterWidthScale = CharacterWidthScale ?? source.CharacterWidthScale,
            PairKerningEnabled = source.PairKerningEnabled,
            IsAutomaticNoteReferenceMarker = source.IsAutomaticNoteReferenceMarker,
            LiteralNoteMarkerOffset = source.LiteralNoteMarkerOffset,
            UseLogicalSizeForPdfAdvances = source.UseLogicalSizeForPdfAdvances,
            StyleResolution = source.StyleResolution,
            SourceRunIndex = source.SourceRunIndex,
            SourceTextOffsetInRun = source.SourceTextOffsetInRun,
            SourceDrawingIndexInRun = source.SourceDrawingIndexInRun,
            Revision = source.Revision,
            Revisions = source.Revisions
        };
    }
}

internal sealed record DocxRunFonts(
    string? Ascii,
    string? HighAnsi,
    string? EastAsia,
    string? ComplexScript,
    string? AsciiTheme,
    string? HighAnsiTheme,
    string? EastAsiaTheme,
    string? ComplexScriptTheme)
{
    public static DocxRunFonts Empty { get; } = new(null, null, null, null, null, null, null, null);

    private int PreferredThemeSlots { get; init; }

    internal bool PrefersTheme(DocxFontSlot slot) => (PreferredThemeSlots & SlotBit(slot)) != 0;

    public DocxRunFonts Merge(DocxRunFonts other)
    {
        return new DocxRunFonts(
            other.Ascii ?? Ascii,
            other.HighAnsi ?? HighAnsi,
            other.EastAsia ?? EastAsia,
            other.ComplexScript ?? ComplexScript,
            other.AsciiTheme ?? AsciiTheme,
            other.HighAnsiTheme ?? HighAnsiTheme,
            other.EastAsiaTheme ?? EastAsiaTheme,
            other.ComplexScriptTheme ?? ComplexScriptTheme)
        {
            PreferredThemeSlots = MergePreference(DocxFontSlot.Ascii, Ascii, other.Ascii, other.AsciiTheme) |
                MergePreference(DocxFontSlot.HighAnsi, HighAnsi, other.HighAnsi, other.HighAnsiTheme) |
                MergePreference(DocxFontSlot.EastAsia, EastAsia, other.EastAsia, other.EastAsiaTheme) |
                MergePreference(DocxFontSlot.ComplexScript, ComplexScript, other.ComplexScript, other.ComplexScriptTheme)
        };

        // A later declaration owns the same slot. Retain the older value for
        // the existing fallback if that owner's typeface cannot be resolved.
        int MergePreference(DocxFontSlot slot, string? inheritedLiteral, string? literal, string? theme)
        {
            int bit = SlotBit(slot);
            if (literal is null && theme is null) return PreferredThemeSlots & bit;
            return other.PrefersTheme(slot) ||
                (literal is null && !string.IsNullOrWhiteSpace(inheritedLiteral) && !string.IsNullOrWhiteSpace(theme))
                ? bit : 0;
        }
    }

    private static int SlotBit(DocxFontSlot slot) => 1 << (int)slot;
}

// Missing bytes retain the authored frame; painting reports the unresolved asset.
internal sealed record DocxInlineImage(double WidthPoints, double HeightPoints, string ContentType, byte[]? Bytes, string? PartName)
{
    public string? ClickTarget { get; init; }
    // Owning w:r properties for review decoration; an image-only run has no text.
    public DocxTextRun? SourceRunStyle { get; init; }
    public double InlineBaselineOffsetPoints { get; init; }
    // The usual VML raster paints in full in an exact body line.
    public double VmlExactBaselineOffsetPoints { get; init; }
    public DocxInlineArrow? InlineArrow { get; init; }
    public RgbColor? InlineRectangleFill { get; init; }
    public DocxPictureRectangle Crop { get; init; }
    public DocxPictureRectangle Fill { get; init; }
    public bool IsCroppedOut { get; init; }
    public double Opacity { get; init; } = 1d;
    public (RgbColor Color, double Alpha)? BackingFill { get; init; }
    public bool FlipHorizontal { get; init; }
    public bool FlipVertical { get; init; }
    public double RotationDegrees { get; init; }
    public DocxPictureFrame? PictureFrame { get; init; }
    public bool UsesTransposedInlineExtent { get; init; }
    // DrawingML SVG extensions can carry an ordinary raster preview. Retain
    // that authored fallback for a missing or unparseable vector image.
    public DocxInlineImage? RasterFallback { get; init; }
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
    // RV05: source run affinity for ordered inline atoms. Images read from a run
    // carry that run index; -1 means the position was not recorded.
    public int SourceRunIndex { get; init; } = -1;
    public int SourceTextOffsetInRun { get; init; }
    public int SourceOrderInRun { get; init; }
}

internal readonly record struct DocxInlineArrow(RgbColor? Fill, RgbColor? Stroke, double StrokeWidth);

internal readonly record struct DocxPictureRectangle(double Left, double Top, double Right, double Bottom)
{
    public bool IsEmpty => Left == 0d && Top == 0d && Right == 0d && Bottom == 0d;
    public bool IsUsable => double.IsFinite(Left) && double.IsFinite(Top) &&
        double.IsFinite(Right) && double.IsFinite(Bottom) &&
        double.IsFinite(1d - Left - Right) && double.IsFinite(1d - Top - Bottom) &&
        1d - Left - Right > 0d && 1d - Top - Bottom > 0d;
}

internal readonly record struct DocxPictureFrame(double Width, double Height)
{
    public bool IsUsable => double.IsFinite(Width) && double.IsFinite(Height) && Width > 0d && Height > 0d;
}

// An inline DrawingML textbox (wp:inline plus wps:txbx): unlike floating
// drawings it has no page anchor. Source order lets layout use an inline frame;
// unsupported source owners keep block placement. Extents/insets are file values.
internal sealed record DocxInlineTextBox(
    string? ExtentCxValue,
    string? ExtentCyValue,
    string? TextBoxInsetLeftValue = null,
    string? TextBoxInsetTopValue = null,
    string? TextBoxInsetRightValue = null,
    string? TextBoxInsetBottomValue = null,
    // RV05 inline-box probe (edge-inlinebox, Word COM): stroked inline textbox
    // content starts inside the border like floating boxes.
    string? TextBoxStrokeWidthEmuValue = null,
    // RV05 inline frame stroking: resolved outline color hex (RRGGBB). Null keeps
    // legacy borderless rendering.
    string? TextBoxStrokeColorHex = null)
{
    public int SourceRunIndex { get; init; } = -1;
    public int SourceTextOffsetInRun { get; init; }
    public int SourceOrderInRun { get; init; }
    public IReadOnlyList<DocxBodyElement> BodyElements { get; init; } = [];
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
    public bool UsesTextBoxShapeAutoFit { get; init; }
    public bool HasFixedTextBoxFlowClip { get; init; }
    public (RgbColor Color, double Alpha)? BackingFill { get; init; }
    public DocxInlineImage? BackingPicture { get; init; }
}

internal enum DocxTextAlignment
{
    Left,
    Center,
    Right,
    Justified
}
