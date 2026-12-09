using System.Collections.ObjectModel;

namespace Lokad.OoxPdf.Docx;

internal sealed record DocxDocumentSettings(
    double? DefaultTabStopPoints,
    DocxRevisionViewSettings RevisionViewSettings,
    DocxNoteReferenceSettings FootnoteReferenceSettings,
    DocxNoteReferenceSettings EndnoteReferenceSettings,
    string? MirrorMarginsValue,
    bool? MirrorMargins,
    bool HasCompatibilityMode)
{
    public bool AllowSameStyleTableSpacing { get; init; }
    internal bool PreservesSameStyleTableSpacing => AllowSameStyleTableSpacing && CompatibilityMode is 11 or 12 or 14;
    public int? CompatibilityMode { get; init; }
    public bool SuppressHangingIndentTab { get; init; }
    public bool NoColumnBalance { get; init; }
    public bool ShowBreaksInFrames { get; init; }
    public bool SuppressSpacingBeforeAfterPageBreak { get; init; }
    public bool UseAdditiveParagraphSpacing { get; init; }
    internal DocxBodyCharacterMetrics BodyCharacterMetrics { get; init; }
    public bool GutterAtTop { get; init; }
    public string? MathFontFamily { get; init; }
    public string? MathParagraphAlignmentValue { get; init; }
    public DocxMathLimitSettings MathLimitSettings { get; init; } = DocxMathLimitSettings.Empty;

    // Word chooses endnote placement from settings.xml independently of
    // authored section positions and section numbering.
    internal bool PlacesEndnotesAtSectionEnd =>
        string.Equals(EndnoteReferenceSettings.PositionValue, "sectEnd", StringComparison.OrdinalIgnoreCase);

    public static DocxDocumentSettings Empty { get; } = new(null, DocxRevisionViewSettings.Empty,
        DocxNoteReferenceSettings.Empty, DocxNoteReferenceSettings.Empty, null, null, HasCompatibilityMode: false);
}

internal readonly record struct DocxBodyCharacterMetrics(
    bool IsKnown, double? GridPitchPoints, double TrackingPoints = 0d, double? LinePitchPoints = null)
{
    internal static DocxBodyCharacterMetrics Ordinary { get; } = new(true, null);
}

internal sealed record DocxRevisionViewSettings(
    bool? ShowMarkup,
    bool? ShowComments,
    bool? ShowInsertionsAndDeletions,
    bool? ShowFormatting)
{
    public static DocxRevisionViewSettings Empty { get; } = new(null, null, null, null);
}

internal sealed record DocxNoteReferenceSettings(
    string? PositionValue,
    string? NumberFormatValue,
    string? NumberStartValue,
    int? NumberStart,
    string? NumberRestartValue)
{
    public static DocxNoteReferenceSettings Empty { get; } = new(null, null, null, null, null);
    internal bool PlacesSectionFootnotesAtPageBottom => PositionValue is null or "pageBottom";
    internal bool HasKnownNumberRestart => NumberRestartValue is null or "continuous" or "eachSect" or "eachPage";
    internal bool HasSupportedNumberStart => NumberStart is > 0 and <= 32767;

    // Word uses decimal for bullet numbering in either note kind (MS-OE376 §2.1.310–311).
    internal string? EffectiveNumberFormat => NumberFormatValue == "bullet" ? "decimal" : NumberFormatValue;
    internal bool HasSupportedNumberFormat => EffectiveNumberFormat is
        "decimal" or "decimalZero" or "lowerRoman" or "upperRoman" or "lowerLetter" or "upperLetter";

    // Word uses lowerRoman for endnotes (MS-OE376 §2.1.311).
    internal static string DefaultNumberFormat(DocxRelatedStoryKind kind) =>
        kind == DocxRelatedStoryKind.Endnote ? "lowerRoman" : "decimal";
}

internal sealed record DocxPageSettings(
    string? WidthValue,
    string? HeightValue,
    string? OrientationValue,
    string? MarginTopValue,
    string? MarginRightValue,
    string? MarginBottomValue,
    string? MarginLeftValue,
    double? HeaderDistancePoints,
    double? FooterDistancePoints,
    bool? TitlePage,
    bool? EvenAndOddHeaders)
{
    public static DocxPageSettings Empty { get; } = new(null, null, null, null, null, null, null, null, null, null, null);

    internal static (double Width, double Height) NormalizeDimensions(double width, double height, string? orientation)
    {
        if (Math.Abs(width - 595d) < 0.01d && Math.Abs(height - 842d) < 0.01d)
        {
            (width, height) = (594.96d, 842.04d);
        }

        return orientation?.Equals("landscape", StringComparison.OrdinalIgnoreCase) == true && height > width
            ? (height, width) : (width, height);
    }

    public double? GutterDistancePoints { get; init; }
    public string? GutterDistanceValue { get; init; }
    public bool GutterOnRight { get; init; }
    internal double? BodyLineGridPitch { get; init; }
    internal long? PageNumberStart { get; init; }
    internal DocxCounterFormat PageNumberFormat { get; init; }
    public DocxNoteReferenceSettings FootnoteReferenceSettings { get; init; } = DocxNoteReferenceSettings.Empty;
    public DocxNoteReferenceSettings EndnoteReferenceSettings { get; init; } = DocxNoteReferenceSettings.Empty;
    // Zero follows the body grid. Null means the authored override was invalid.
    internal int? FootnoteColumnCount { get; init; } = 0;

    public IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> HeaderBodyElementsByType { get; init; } =
        ReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>>.Empty;

    public IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> FooterBodyElementsByType { get; init; } =
        ReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>>.Empty;

    public IReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>> HeaderFloatingDrawingsByType { get; init; } =
        ReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>>.Empty;

    public IReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>> FooterFloatingDrawingsByType { get; init; } =
        ReadOnlyDictionary<string, IReadOnlyList<DocxFloatingDrawing>>.Empty;
}
