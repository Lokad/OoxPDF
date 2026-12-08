using System.Globalization;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Docx;

internal sealed record DocxTable(
    string? LayoutValue,
    IReadOnlyList<double> ColumnWidthsPoints,
    IReadOnlyList<DocxTableRow> Rows,
    string? StyleId,
    double? PreferredWidthPoints,
    string? PreferredWidthValue,
    string? PreferredWidthType,
    double? IndentPoints,
    string? IndentValue,
    string? IndentType,
    double? CellSpacingPoints,
    string? CellSpacingValue,
    string? CellSpacingType,
    DocxTableLook? Look,
    bool HasExplicitGrid,
    bool UseLegacyTableGrid = false)
{

    public DocxTable(
        string? LayoutValue,
        IReadOnlyList<double> ColumnWidthsPoints,
        IReadOnlyList<DocxTableRow> Rows)
        : this(LayoutValue, ColumnWidthsPoints, Rows, null, null, null, null, null, null, null, null, null, null, null, true, false)
    {
    }
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
    public DocxTextAlignment Alignment { get; init; }
    internal bool VisualRightToLeft { get; init; }
    internal bool HasMirrorableTableProperties { get; init; }
    public string? ContextualRowMarkStyleId { get; init; }
    public bool HasFloatingPosition { get; init; }
    public bool AllowsCenteredFooterTopBorder { get; init; }
    public bool ReportsFloatingFlowFallback { get; init; }
    public bool HasTextRelativeVerticalPosition { get; init; }
    public bool IsRaisedTextRelativeFloat { get; init; }
    public DocxPageTablePosition? PagePosition { get; init; }
    public DocxTableCellBorder? UniformOuterBorder { get; init; }

    public double? ResolveCellSpacing(DocxTableRow row) => row.CellSpacingOverridePoints ?? CellSpacingPoints;

    public (DocxTableWidthKind Kind, double? Points) EffectivePreferredWidth
    {
        get
        {
            var kind = ParseTableWidthKind(PreferredWidthType, PreferredWidthValue);
            // Word treats a zero tblW as automatic. Keep nonzero authored measures
            // that round to zero on their existing fixed or percentage path.
            string? value = PreferredWidthValue;
            if (value.AsSpan().IndexOfAnyInRange('1', '9') < 0 &&
                (kind == DocxTableWidthKind.Percent
                    ? value is null || TryReadPercentWidth(value, out int fiftieths) && fiftieths == 0
                    : PreferredWidthPoints == 0d))
            {
                return (DocxTableWidthKind.Auto, null);
            }

            return (kind, PreferredWidthPoints);
        }
    }

    public static DocxTableWidthKind ParseTableWidthKind(string? type, string? value = null)
    {
        var measure = value.AsSpan().Trim();
        // A percent literal carries its unit even when the declared type differs.
        if (TryReadPercentWidthLiteral(measure, out _))
            return DocxTableWidthKind.Percent;

        if (string.Equals(type, "pct", StringComparison.OrdinalIgnoreCase))
        {
            // A physical length remains absolute under the percentage type.
            return OoxUnits.ReadUniversalTwipsMeasure(measure).HasValue
                ? DocxTableWidthKind.Dxa : DocxTableWidthKind.Percent;
        }

        // An authored value without a unit is measured in twentieths of a point.
        return type is null && value is not null || string.Equals(type, "dxa", StringComparison.OrdinalIgnoreCase)
            ? DocxTableWidthKind.Dxa : DocxTableWidthKind.Auto;
    }

    public static bool TryReadPercentWidth(string? value, out int fiftiethsOfPercent)
    {
        ReadOnlySpan<char> text = value.AsSpan().Trim();
        if (text.IsEmpty || text[^1] != '%')
            return int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out fiftiethsOfPercent);

        return TryReadPercentWidthLiteral(text, out fiftiethsOfPercent);
    }

    private static bool TryReadPercentWidthLiteral(ReadOnlySpan<char> text, out int fiftiethsOfPercent)
    {
        if (!text.IsEmpty && text[^1] == '%' &&
            decimal.TryParse(text[..^1], NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
            CultureInfo.InvariantCulture, out decimal percent) &&
            percent >= int.MinValue / 50m && percent <= int.MaxValue / 50m)
        {
            fiftiethsOfPercent = (int)decimal.Round(percent * 50m, 0, MidpointRounding.AwayFromZero);
            return true;
        }

        fiftiethsOfPercent = 0;
        return false;
    }
}

internal sealed record DocxPageTablePosition(double X, double Y,
    double LeftClearance, double TopClearance, double RightClearance, double BottomClearance,
    bool VerticalFromMargin = false);

// Keep the authored width and type for inspection alongside the effective unit.
internal enum DocxTableWidthKind
{
    Auto,
    Dxa,
    Percent
}

internal sealed record DocxTableLook(
    string? Value,
    bool? FirstRow,
    string? FirstRowValue,
    bool? LastRow,
    string? LastRowValue,
    bool? FirstColumn,
    string? FirstColumnValue,
    bool? LastColumn,
    string? LastColumnValue,
    bool? NoHorizontalBand,
    string? NoHorizontalBandValue,
    bool? NoVerticalBand,
    string? NoVerticalBandValue)
{
    public static DocxTableLook Empty { get; } = new(null, null, null, null, null, null, null, null, null, null, null, null, null);
}

internal sealed record DocxTableRow(
    IReadOnlyList<DocxTableCell> Cells,
    double? HeightPoints,
    bool IsHeader,
    string? HeaderValue,
    string? HeightValue,
    string? HeightRuleValue,
    DocxTableCellMargins? TablePropertyExceptionCellMargins,
    bool CantSplit,
    string? CantSplitValue)
{

    public DocxTableRow(
        IReadOnlyList<DocxTableCell> Cells,
        double? HeightPoints)
        : this(Cells, HeightPoints, false, null, null, null, null, false, null)
    {
    }
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];

    public bool HasHorizontalMerge { get; init; }
    public int GridBefore { get; init; }
    public IReadOnlyList<DocxBookmarkAnchor>? BookmarkAnchors { get; init; }
    public double? CellSpacingOverridePoints { get; init; }

    internal bool HasContextualSpacingBoundaries => Revisions.Count == 0 && !PageBreakBefore && !IsHeader &&
        !HasHorizontalMerge && Cells.All(cell => !cell.ParticipatesInVerticalMerge);

    public bool PageBreakBefore => FirstCellParagraph?.PageBreakBefore == true;

    public DocxParagraph? FirstCellParagraph
    {
        get
        {
            if (Cells.Count == 0 || Cells[0].IsVerticalMergeContinuation) return null;
            DocxTableCell first = Cells[0];
            return first.BodyElements.Count == 0
                ? first.Paragraphs.FirstOrDefault()
                : (first.BodyElements[0] as DocxParagraphElement)?.Paragraph;
        }
    }

    public bool HasSupportedHeight => HeightRuleValue is null or "auto" or "exact" or "atLeast" &&
        (HeightPoints is { } height ? double.IsFinite(height) && height >= 0d :
            HeightValue is null && HeightRuleValue is null or "auto");
}

// R17: parsed cell vertical alignment. The raw w:val spelling stays on
// VerticalAlignmentValue as provenance (snapshots and inspection read it); execution
// switches on the parsed enum instead of re-comparing strings per layout. Unknown
// spellings (including "both") fall back to Top, matching the legacy comparisons,
// which only special-cased bottom and center.
internal enum DocxTableCellVerticalAlignment
{
    Top,
    Center,
    Bottom
}

internal sealed record DocxTableCell(
    IReadOnlyList<DocxParagraph> Paragraphs,
    string? FillHex,
    string? ShadingValue,
    string? ShadingColor,
    string? VerticalAlignmentValue,
    IReadOnlyList<DocxTableCellBorder> Borders,
    DocxTableCellMargins Margins,
    double? PreferredWidthPoints = null,
    string? PreferredWidthValue = null,
    string? PreferredWidthType = null,
    int GridSpan = 1,
    string? GridSpanValue = null,
    DocxTableCellConditionalFormat? ConditionalFormat = null,
    bool HasVerticalMerge = false,
    string? VerticalMergeValue = null,
    bool NoWrap = false,
    string? NoWrapValue = null,
    bool FitText = false,
    string? FitTextValue = null,
    string? TextDirectionValue = null,
    // Resolved style origin: zero anchors the grid; null retains the existing
    // unstyled/direct-margin policy. Positive values retain TableNormal anchoring.
    DocxTableCellMargins? GridAnchorMargins = null,
    bool PinTextToMargin = false)
{

    public IReadOnlyList<DocxBodyElement> BodyElements { get; init; } = [];
    public IReadOnlyList<DocxRevisionInfo> Revisions { get; init; } = [];
    public DocxTableCellBorder? PageOpeningTopBorder { get; init; }
    public DocxTableCellBorder? PageClosingBottomBorder { get; init; }
    public bool TextFitScopeIsAmbiguous { get; init; }
    public bool PreserveSameStyleParagraphSpacing { get; init; }
    public bool SuppressFirstParagraphSpacingBefore { get; init; }
    public bool SuppressLastParagraphSpacingAfter { get; init; }
    public bool HideEndCellMark { get; init; }
    public bool UsesFixedRowLayout { get; init; }
    // Keep the authored flag available to inspection. It affects layout only with autofit.
    public bool NoWrapAffectsLayout => NoWrap && !UsesFixedRowLayout;
    // A fixed preferred cell width constrains autofit sizing. The resulting
    // cell frame still owns line wrapping.
    public double? NoWrapWidthFloorPoints => NoWrapAffectsLayout &&
        PreferredWidthPoints is > 0d && PreferredWidthKind == DocxTableWidthKind.Dxa ? PreferredWidthPoints : null;
    public bool NoWrapSuppressesTextWrapping => NoWrapAffectsLayout && NoWrapWidthFloorPoints is null;
    public bool HasUnmatchedVerticalMerge { get; init; }
    public bool ParticipatesInVerticalMerge => HasVerticalMerge && !HasUnmatchedVerticalMerge;
    public bool IsVerticalMergeRestart => ParticipatesInVerticalMerge &&
        string.Equals(VerticalMergeValue, "restart", StringComparison.OrdinalIgnoreCase);
    public bool IsVerticalMergeContinuation => ParticipatesInVerticalMerge && !IsVerticalMergeRestart;

    public DocxTableCellVerticalAlignment VerticalAlignment => ParseVerticalAlignment(VerticalAlignmentValue);

    public DocxTableWidthKind PreferredWidthKind => DocxTable.ParseTableWidthKind(PreferredWidthType, PreferredWidthValue);

    public bool HasHorizontalTextDirection => IsHorizontalTextDirection(TextDirectionValue);

    // The rotated variants still advance horizontal lines. Rotation is a
    // separate glyph-paint concern and does not determine cell flow.
    public static bool IsHorizontalTextDirection(string? value) =>
        value is null or "lrTb" or "tb" || RequestsEastAsianTextRotation(value);

    public static bool RequestsEastAsianTextRotation(string? value) => value is "lrTbV" or "tbV";

    public static DocxTableCellVerticalAlignment ParseVerticalAlignment(string? value)
    {
        if (string.Equals(value, "bottom", StringComparison.OrdinalIgnoreCase))
        {
            return DocxTableCellVerticalAlignment.Bottom;
        }

        if (string.Equals(value, "center", StringComparison.OrdinalIgnoreCase))
        {
            return DocxTableCellVerticalAlignment.Center;
        }

        return DocxTableCellVerticalAlignment.Top;
    }
}

internal sealed record DocxTableCellConditionalFormat(
    string? Value,
    bool? FirstRow,
    bool? LastRow,
    bool? FirstColumn,
    bool? LastColumn,
    bool? OddHorizontalBand,
    bool? EvenHorizontalBand,
    bool? OddVerticalBand,
    bool? EvenVerticalBand,
    bool? FirstRowFirstColumn,
    bool? FirstRowLastColumn,
    bool? LastRowFirstColumn,
    bool? LastRowLastColumn)
{
    public bool IsDefined =>
        FirstRow is not null ||
        LastRow is not null ||
        FirstColumn is not null ||
        LastColumn is not null ||
        OddHorizontalBand is not null ||
        EvenHorizontalBand is not null ||
        OddVerticalBand is not null ||
        EvenVerticalBand is not null ||
        FirstRowFirstColumn is not null ||
        FirstRowLastColumn is not null ||
        LastRowFirstColumn is not null ||
        LastRowLastColumn is not null;
}

internal sealed record DocxTableCellBorder(string Edge, string? Value, string? Color, string? SizeValue)
{
    public bool UseDoubleBandWidth { get; init; }

    public bool HasSameStroke(DocxTableCellBorder? other) =>
        other is not null && Value == other.Value && Color == other.Color && SizeValue == other.SizeValue &&
        UseDoubleBandWidth == other.UseDoubleBandWidth;
}

internal sealed record DocxTableCellMargins(
    double? TopPoints,
    double? RightPoints,
    double? BottomPoints,
    double? LeftPoints,
    string? TopValue,
    string? RightValue,
    string? BottomValue,
    string? LeftValue)
{
    public static DocxTableCellMargins Empty { get; } = new(null, null, null, null, null, null, null, null);

    public DocxTableCellMargins Merge(DocxTableCellMargins inherited)
    {
        return new DocxTableCellMargins(
            TopPoints ?? inherited.TopPoints,
            RightPoints ?? inherited.RightPoints,
            BottomPoints ?? inherited.BottomPoints,
            LeftPoints ?? inherited.LeftPoints,
            TopPoints is not null ? TopValue : TopValue ?? inherited.TopValue,
            RightPoints is not null ? RightValue : RightValue ?? inherited.RightValue,
            BottomPoints is not null ? BottomValue : BottomValue ?? inherited.BottomValue,
            LeftPoints is not null ? LeftValue : LeftValue ?? inherited.LeftValue);
    }
}
