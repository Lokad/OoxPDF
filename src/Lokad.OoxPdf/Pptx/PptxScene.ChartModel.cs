using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed record PptxSceneChart(
    string? RelationshipId,
    string? TargetPartName,
    XDocument? ChartXml,
    PptxColorMap ColorMap,
    PptxSceneChartExternalData ExternalData,
    PptxSceneChartOptions Options,
    IReadOnlyList<RgbColor> PaletteColors,
    PptxSceneChartStyle StylePart,
    int? LegacyStyleId,
    int? GalleryStyle,
    int? SeriesStyleId,
    IReadOnlyList<PptxSceneChartPlot> Plots,
    IReadOnlyList<PptxSceneChartAxis> Axes,
    PptxSceneChartTitle Title,
    PptxSceneChartLegend Legend,
    PptxSceneChartTextStyleOverride TextStyle,
    PptxSceneChartManualLayout PlotAreaLayout,
    PptxSceneChartShapeStyle ChartAreaStyle,
    PptxSceneChartShapeStyle PlotAreaStyle,
    IReadOnlyDictionary<string, OoxRelationship>? Relationships = null);

// T02: the defined/undefined states build only through the factories below, so the
// IsDefined flag cannot disagree with construction. Undefined is the default value;
// Defined carries whatever the package yielded (possibly-unresolved targets stay null
// and read as missing downstream, exactly as before).
internal readonly record struct PptxSceneChartExternalData
{
    public bool IsDefined { get; }
    public string? RelationshipId { get; }
    public string? TargetPartName { get; }
    public OoxPart? Resource { get; }

    private PptxSceneChartExternalData(
        string? relationshipId,
        string? targetPartName,
        OoxPart? resource)
    {
        IsDefined = true;
        RelationshipId = relationshipId;
        TargetPartName = targetPartName;
        Resource = resource;
    }

    public static PptxSceneChartExternalData Defined(
        string? relationshipId,
        string? targetPartName,
        OoxPart? resource) => new(relationshipId, targetPartName, resource);
}

internal readonly record struct PptxSceneChartOptions(
    bool? Date1904,
    bool? PlotVisibleOnly,
    PptxSceneChartDisplayBlanksAs DisplayBlanksAsKind,
    bool HideDataLabelsOutsideValueAxis);

internal enum PptxSceneChartDisplayBlanksAs
{
    Unknown,
    Gap,
    Span,
    Zero
}

internal sealed record PptxSceneChartStyle
{
    public bool IsDefined { get; }

    public IReadOnlyList<PptxSceneChartStyleEntry> Entries { get; }

    private PptxSceneChartStyle(bool isDefined, IReadOnlyList<PptxSceneChartStyleEntry> entries)
    {
        IsDefined = isDefined;
        Entries = entries;
    }

    public static PptxSceneChartStyle Undefined { get; } = new(false, []);

    public static PptxSceneChartStyle Defined(IReadOnlyList<PptxSceneChartStyleEntry> entries)
    {
        ArgumentNullException.ThrowIfNull(entries);
        return new PptxSceneChartStyle(true, entries);
    }
}

internal readonly record struct PptxSceneChartStyleEntry(
    string Role,
    PptxSceneEffectFamily EffectReferenceEffects,
    PptxSceneLineStyle Line,
    PptxSceneChartShapeStyle ShapeStyle,
    PptxSceneChartTextStyleOverride TextStyle);

internal sealed record PptxSceneChartPlot
{
    public PptxSceneChartPlotKind PlotKind { get; }

    public string Kind { get; }


    public IReadOnlyList<string> AxisIds { get; }

    public IReadOnlyList<PptxSceneChartSeries> Series { get; init; }

    public PptxSceneChartGrouping GroupingKind { get; }

    public PptxSceneChartBarDirection BarDirectionKind { get; }

    public PptxSceneChartScatterStyle ScatterStyleKind { get; }

    public string ScatterStyle { get; }

    public double? BubbleScale { get; }

    public string BubbleScaleValue { get; }

    public string BubbleSizeRepresents { get; }

    public string ShowNegativeBubblesValue { get; }

    public PptxSceneChartRadarStyle RadarStyleKind { get; }

    public bool? VaryColors { get; }

    public double? GapWidth { get; }

    public double? Overlap { get; }

    public double? HoleSize { get; }

    public double? FirstSliceAngle { get; }

    public PptxSceneChartDataLabels DataLabels { get; init; }

    public XElement Source { get; }

    public PptxSceneChartPlot(
        PptxSceneChartPlotKind plotKind,
        string kind,
        IReadOnlyList<string> axisIds,
        IReadOnlyList<PptxSceneChartSeries> series,
        string grouping,
        string barDirection,
        string scatterStyle,
        string radarStyle,
        bool? varyColors,
        double? gapWidth,
        double? overlap,
        double? holeSize,
        double? firstSliceAngle,
        PptxSceneChartDataLabels dataLabels,
        XElement source)
    {
        PlotKind = plotKind;
        Kind = kind;
        AxisIds = axisIds;
        Series = series;
        GroupingKind = PptxSceneBuilder.ParseChartGrouping(grouping);
        BarDirectionKind = PptxSceneBuilder.ParseChartBarDirection(barDirection);
        ScatterStyleKind = PptxSceneBuilder.ParseChartScatterStyle(scatterStyle);
        ScatterStyle = scatterStyle;
        (BubbleScale, BubbleScaleValue) = PptxSceneBuilder.ReadChartWholePercentWithValue(source, "bubbleScale", 0, 300,
            allowPercentLiteral: plotKind == PptxSceneChartPlotKind.Bubble);
        BubbleSizeRepresents = PptxSceneBuilder.ReadChartElementValue(source, "sizeRepresents");
        ShowNegativeBubblesValue = PptxSceneBuilder.ReadChartElementValue(source, "showNegBubbles");
        RadarStyleKind = PptxSceneBuilder.ParseChartRadarStyle(radarStyle);
        VaryColors = varyColors;
        GapWidth = gapWidth;
        Overlap = overlap;
        HoleSize = holeSize;
        FirstSliceAngle = firstSliceAngle;
        DataLabels = dataLabels;
        Source = source;
    }
}

internal enum PptxSceneChartGrouping
{
    Clustered,
    PercentStacked,
    Stacked,
    Standard,
    Unknown
}

internal enum PptxSceneChartBarDirection
{
    Bar,
    Column,
    Unknown
}

internal enum PptxSceneChartScatterStyle
{
    Line,
    LineMarker,
    Marker,
    None,
    Smooth,
    SmoothMarker,
    Unknown
}

internal enum PptxSceneChartRadarStyle
{
    Filled,
    Marker,
    Standard,
    Unknown
}

internal enum PptxSceneChartPlotKind
{
    Area,
    Bar,
    Bubble,
    Doughnut,
    Line,
    Pie,
    Radar,
    Scatter,
    Unknown
}

internal sealed record PptxSceneChartDataLabels(
    bool? ShowValue,
    bool? ShowPercent,
    bool? ShowCategoryName,
    bool? ShowSeriesName,
    bool? ShowLeaderLines,
    bool? ShowLegendKey,
    bool? ShowBubbleSize,
    PptxSceneChartLeaderLines LeaderLines,
    PptxSceneChartDataLabelPosition? Position,
    string? Separator,
    PptxSceneChartNumberFormat NumberFormatInfo,
    PptxSceneChartManualLayout Layout,
    PptxSceneChartTextStyleOverride TextStyle,
    PptxSceneChartTextBodyProperties TextBodyProperties,
    PptxSceneChartShapeStyle ShapeStyle,
    IReadOnlyList<PptxSceneChartDataLabelOverride> Overrides,
    bool IsDefined,
    bool? IsDeleted = null)
{
    public bool? ShowCellRange { get; init; }
}

internal enum PptxSceneChartPointTextScope { Container, Chart, ImplicitTextBody }

internal sealed record PptxSceneChartDataLabelOverride(
    int Index,
    bool? IsDeleted,
    bool? ShowValue,
    bool? ShowPercent,
    bool? ShowCategoryName,
    bool? ShowSeriesName,
    bool? ShowLeaderLines,
    bool? ShowLegendKey,
    bool? ShowBubbleSize,
    PptxSceneChartLeaderLines LeaderLines,
    string CustomText,
    IReadOnlyList<PptxSceneChartTextRun> CustomTextRuns,
    PptxSceneChartDataLabelPosition? Position,
    string? Separator,
    PptxSceneChartNumberFormat NumberFormatInfo,
    PptxSceneChartManualLayout Layout,
    PptxSceneChartTextStyleOverride TextStyle,
    PptxSceneChartTextBodyProperties TextBodyProperties,
    PptxSceneChartShapeStyle ShapeStyle,
    PptxSceneChartPointTextScope TextScope)
{
    public bool? ShowCellRange { get; init; }
    public string? ReferencedCellFormula { get; init; }
}

internal readonly record struct PptxSceneChartTextBodyProperties(
    double? RotationDegrees,
    string RotationValue,
    string OrientationValue,
    string VerticalOverflowValue,
    string WrapValue = "");

internal readonly record struct PptxSceneChartNumberFormat(
    bool IsDefined,
    string FormatCode,
    bool? SourceLinked,
    string SourceLinkedValue);

internal readonly record struct PptxSceneChartLeaderLines(
    bool IsDefined,
    PptxSceneLineStyle Line);

internal sealed record PptxSceneChartTextRun(
    string Text,
    PptxSceneChartTextStyleOverride TextStyle,
    string? HyperlinkClickId = null,
    string? HyperlinkClickAction = null,
    int LineIndex = 0,
    bool IsCellRangeField = false);

internal enum PptxSceneChartDataLabelPosition
{
    BestFit,
    Bottom,
    Center,
    InsideBase,
    InsideEnd,
    Left,
    OutsideEnd,
    Right,
    Top,
    Unknown
}

internal sealed record PptxSceneChartShapeStyle(
    bool NoFill,
    PptxSceneFillStyle Fill,
    PptxSceneGradientFill? GradientFill,
    PptxScenePatternFill PatternFill,
    PptxSceneShapePictureFill PictureFill,
    PptxSceneLineStyle Line,
    PptxSceneGlow Glow,
    PptxSceneOuterShadow OuterShadow,
    PptxSceneEffectFamily Effects);

internal readonly record struct PptxSceneChartTextStyleOverride(
    string? FontFamily,
    string? RequestedTypeface,
    PptxThemeTypefaceSource? TypefaceSource,
    double? FontSize,
    double? CharacterSpacing,
    RgbColor? Color,
    double? Alpha,
    bool? Bold,
    bool? Italic,
    bool? Underline,
    bool? Strike)
{
    public PptxSceneChartTextStyleOverride(
        string? fontFamily,
        double? fontSize,
        RgbColor? color,
        double? alpha,
        bool? bold,
        bool? italic,
        bool? underline,
        bool? strike)
        : this(fontFamily, null, null, fontSize, null, color, alpha, bold, italic, underline, strike)
    {
    }
}

internal readonly record struct PptxSceneChartManualLayout(
    bool HasLayout,
    double? X,
    string XValue,
    double? Y,
    string YValue,
    double? Width,
    string WidthValue,
    double? Height,
    string HeightValue,
    PptxSceneChartManualLayoutTarget LayoutTargetKind,
    PptxSceneChartManualLayoutMode XModeKind,
    string XMode,
    PptxSceneChartManualLayoutMode YModeKind,
    string YMode,
    PptxSceneChartManualLayoutMode WidthModeKind,
    string WidthMode,
    PptxSceneChartManualLayoutMode HeightModeKind,
    string HeightMode)
{
    // Raw presence stays inspectable. Empty layout metadata supplies no plot
    // coordinates; malformed authored values retain their existing fallback.
    public bool HasGeometryValues => HasLayout &&
        (X.HasValue || Y.HasValue || Width.HasValue || Height.HasValue ||
         !string.IsNullOrEmpty(XValue) || !string.IsNullOrEmpty(YValue) ||
         !string.IsNullOrEmpty(WidthValue) || !string.IsNullOrEmpty(HeightValue));
}

internal enum PptxSceneChartManualLayoutTarget
{
    Unknown,
    Inner,
    Outer
}

internal enum PptxSceneChartManualLayoutMode
{
    Unknown,
    Edge,
    Factor
}

internal sealed record PptxSceneChartSeries(
    int? Index,
    string IndexValue,
    int? Order,
    string OrderValue,
    string? Name,
    PptxSceneChartSeriesFormulas Formulas,
    IReadOnlyList<PptxSceneChartNumberPoint> ValuePoints,
    int? ValuePointCount,
    string? ValueFormatCode,
    IReadOnlyList<PptxSceneChartStringPoint> CategoryPoints,
    int? CategoryPointCount,
    IReadOnlyList<IReadOnlyList<PptxSceneChartStringPoint>> CategoryLevels,
    IReadOnlyList<PptxSceneChartNumberPoint> XValuePoints,
    int? XValuePointCount,
    string? XValueFormatCode,
    IReadOnlyList<PptxSceneChartNumberPoint> YValuePoints,
    int? YValuePointCount,
    string? YValueFormatCode,
    IReadOnlyList<PptxSceneChartNumberPoint> BubbleSizePoints,
    int? BubbleSizePointCount,
    string? BubbleSizeFormatCode,
    PptxSceneFillStyle Fill,
    PptxScenePatternFill PatternFill,
    PptxSceneLineStyle Line,
    PptxSceneEffectFamily Effects,
    PptxSceneChartMarker Marker,
    IReadOnlyList<PptxSceneChartPointStyle> PointStyles,
    double? Explosion,
    string ExplosionValue,
    bool? Smooth,
    PptxSceneChartDataLabels DataLabels)
{
    public PptxSceneChartNegativeInversion NegativeInversion { get; init; }
    public IReadOnlyDictionary<int, string>? CellRangeLabels { get; init; }
    public bool UsesOrdinalXValues { get; init; }
}

// One source-owned policy for both series defaults and point overrides.
internal readonly record struct PptxSceneChartNegativeInversion(
    bool? SeriesValue,
    IReadOnlyDictionary<int, bool>? PointValues)
{
    public bool ForPoint(int index) =>
        PointValues is not null && PointValues.TryGetValue(index, out bool value)
            ? value
            : SeriesValue ?? true;
}

internal readonly record struct PptxSceneChartNumberPoint(
    int Index,
    string IndexValue,
    bool HasParsedIndex,
    double? Value,
    string Text,
    bool HasValueElement);

internal readonly record struct PptxSceneChartStringPoint(
    int Index,
    string IndexValue,
    bool HasParsedIndex,
    string Text,
    bool HasText);

internal sealed record PptxSceneChartSeriesFormulas(
    string? Name,
    string? Values,
    string? Categories,
    string? XValues,
    string? YValues,
    string? BubbleSizes);

internal sealed record PptxSceneChartMarker(
    bool IsDefined,
    PptxSceneChartMarkerSymbol SymbolKind,
    string Symbol,
    string? SizeValue,
    double Size,
    PptxSceneFillStyle Fill,
    PptxSceneLineStyle Line)
{
    public bool SymbolSpecified { get; init; }
}

internal enum PptxSceneChartMarkerSymbol
{
    Circle,
    Dash,
    Diamond,
    Dot,
    None,
    Plus,
    Square,
    Star,
    Triangle,
    X,
    Unknown
}

internal sealed record PptxSceneChartPointStyle(
    int Index,
    PptxSceneFillStyle Fill,
    PptxScenePatternFill PatternFill,
    PptxSceneLineStyle Line,
    PptxSceneEffectFamily Effects,
    double? Explosion,
    string ExplosionValue)
{
    // An explicit empty appearance also gives this point a category identity.
    public bool HasShapeProperties { get; init; }

    public PptxSceneChartMarker? Marker { get; init; }

    public bool HasMarkerAppearance => Marker is { } marker &&
        (marker.SymbolSpecified || marker.SizeValue is not null || marker.Fill.HasFill ||
         marker.Line.HasLine || marker.Line.NoFill || marker.Line.WidthSpecified);
}

// Defined parses axis options once before the scene is used for layout and paint.
internal sealed record PptxSceneChartAxis
{
    public string Id { get; }

    public PptxSceneChartAxisKind AxisKind { get; }

    public PptxSceneChartAxisPosition PositionKind { get; }

    public string CrossAxisId { get; }

    public PptxSceneChartAxisCrosses CrossesKind { get; }

    public bool HasCrossesValue { get; }

    public double? CrossesAt { get; }

    public PptxSceneChartAxisCrossBetween CrossBetweenKind { get; }

    public PptxSceneChartAxisOrientation OrientationKind { get; }

    public bool HasOrientationValue { get; init; }

    public bool? IsDeleted { get; }

    public bool HasScaling { get; }

    public bool HasLogarithmicScale { get; private init; }

    public bool HasInvalidScaleValues { get; }

    public double? Minimum { get; }

    public double? Maximum { get; }

    public double? MajorUnit { get; }

    public double? MinorUnit { get; }

    public bool HasMajorGridlines { get; }

    public bool HasMinorGridlines { get; }

    public bool HasMajorGridlineElement { get; }

    public PptxSceneLineStyle Line { get; }

    public PptxSceneLineStyle MajorGridlineLine { get; }

    public PptxSceneLineStyle MinorGridlineLine { get; }

    public PptxSceneLineStyle MajorGridlineStyleLine { get; }

    public PptxSceneLineStyle MinorGridlineStyleLine { get; }

    public PptxSceneChartTextStyleOverride TextStyle { get; }

    public PptxSceneChartTextBodyProperties TextBodyProperties { get; init; }

    public PptxSceneChartTickLabelPosition TickLabelPositionKind { get; }

    public PptxSceneChartAxisTickMark MajorTickMarkKind { get; }

    public int? LabelOffset { get; }

    public int? TickLabelSkip { get; }

    public bool HasTickLabelSkipValue { get; }

    public PptxSceneChartNumberFormat NumberFormatInfo { get; }

    public PptxSceneChartTitle Title { get; init; }

    private PptxSceneChartAxis(
        string id,
        PptxSceneChartAxisKind axisKind,
        PptxSceneChartAxisPosition positionKind,
        string crossAxisId,
        PptxSceneChartAxisCrosses crossesKind,
        bool hasCrossesValue,
        double? crossesAt,
        PptxSceneChartAxisCrossBetween crossBetweenKind,
        PptxSceneChartAxisOrientation orientationKind,
        bool? isDeleted,
        bool hasScaling,
        bool hasInvalidScaleValues,
        double? minimum,
        double? maximum,
        double? majorUnit,
        double? minorUnit,
        bool hasMajorGridlines,
        bool hasMinorGridlines,
        bool hasMajorGridlineElement,
        PptxSceneLineStyle line,
        PptxSceneLineStyle majorGridlineLine,
        PptxSceneLineStyle minorGridlineLine,
        PptxSceneLineStyle majorGridlineStyleLine,
        PptxSceneLineStyle minorGridlineStyleLine,
        PptxSceneChartTextStyleOverride textStyle,
        PptxSceneChartTickLabelPosition tickLabelPositionKind,
        PptxSceneChartAxisTickMark majorTickMarkKind,
        int? labelOffset,
        int? tickLabelSkip,
        bool hasTickLabelSkipValue,
        PptxSceneChartNumberFormat numberFormatInfo,
        PptxSceneChartTitle title)
    {
        Id = id;
        AxisKind = axisKind;
        PositionKind = positionKind;
        CrossAxisId = crossAxisId;
        CrossesKind = crossesKind;
        HasCrossesValue = hasCrossesValue;
        CrossesAt = crossesAt;
        CrossBetweenKind = crossBetweenKind;
        OrientationKind = orientationKind;
        IsDeleted = isDeleted;
        HasScaling = hasScaling;
        HasInvalidScaleValues = hasInvalidScaleValues;
        Minimum = minimum;
        Maximum = maximum;
        MajorUnit = majorUnit;
        MinorUnit = minorUnit;
        HasMajorGridlines = hasMajorGridlines;
        HasMinorGridlines = hasMinorGridlines;
        HasMajorGridlineElement = hasMajorGridlineElement;
        Line = line;
        MajorGridlineLine = majorGridlineLine;
        MinorGridlineLine = minorGridlineLine;
        MajorGridlineStyleLine = majorGridlineStyleLine;
        MinorGridlineStyleLine = minorGridlineStyleLine;
        TextStyle = textStyle;
        TickLabelPositionKind = tickLabelPositionKind;
        MajorTickMarkKind = majorTickMarkKind;
        LabelOffset = labelOffset;
        TickLabelSkip = tickLabelSkip;
        HasTickLabelSkipValue = hasTickLabelSkipValue;
        NumberFormatInfo = numberFormatInfo;
        Title = title;
    }

    public static PptxSceneChartAxis Defined(
        string id,
        string kind,
        string position,
        string crossAxisId,
        string crosses,
        double? crossesAt,
        string crossBetween,
        string orientation,
        bool? isDeleted,
        bool hasScaling,
        bool hasInvalidScaleValues,
        double? minimum,
        double? maximum,
        double? majorUnit,
        double? minorUnit,
        bool hasMajorGridlines,
        bool hasMinorGridlines,
        bool hasMajorGridlineElement,
        PptxSceneLineStyle line,
        PptxSceneLineStyle majorGridlineLine,
        PptxSceneLineStyle minorGridlineLine,
        PptxSceneLineStyle majorGridlineStyleLine,
        PptxSceneLineStyle minorGridlineStyleLine,
        PptxSceneChartTextStyleOverride textStyle,
        string tickLabelPosition,
        string majorTickMark,
        int? labelOffset,
        int? tickLabelSkip,
        bool hasTickLabelSkipValue,
        PptxSceneChartNumberFormat numberFormatInfo,
        PptxSceneChartTitle title,
        bool hasLogarithmicScale = false)
    {
        return new PptxSceneChartAxis(
            id,
            PptxSceneBuilder.ParseChartAxisKind(kind),
            PptxSceneBuilder.ParseChartAxisPosition(position),
            crossAxisId,
            PptxSceneBuilder.ParseChartAxisCrosses(crosses),
            crosses.Length != 0,
            crossesAt,
            PptxSceneBuilder.ParseChartAxisCrossBetween(crossBetween),
            PptxSceneBuilder.ParseChartAxisOrientation(orientation),
            isDeleted,
            hasScaling,
            hasInvalidScaleValues,
            minimum,
            maximum,
            majorUnit,
            minorUnit,
            hasMajorGridlines,
            hasMinorGridlines,
            hasMajorGridlineElement,
            line,
            majorGridlineLine,
            minorGridlineLine,
            majorGridlineStyleLine,
            minorGridlineStyleLine,
            textStyle,
            PptxSceneBuilder.ParseChartTickLabelPosition(tickLabelPosition),
            PptxSceneBuilder.ParseChartAxisTickMark(majorTickMark),
            labelOffset,
            tickLabelSkip,
            hasTickLabelSkipValue,
            numberFormatInfo,
            title) { HasLogarithmicScale = hasLogarithmicScale };
    }
}

internal enum PptxSceneChartAxisKind
{
    Category,
    Date,
    Series,
    Value,
    Unknown
}

internal enum PptxSceneChartAxisCrosses
{
    AutoZero,
    Maximum,
    Minimum,
    Unknown
}

internal enum PptxSceneChartAxisCrossBetween
{
    Between,
    MidpointCategory,
    Unknown
}

internal enum PptxSceneChartAxisOrientation
{
    MinimumMaximum,
    MaximumMinimum,
    Unknown
}

internal enum PptxSceneChartAxisTickMark
{
    Cross,
    Inside,
    None,
    Outside,
    Unknown
}

internal enum PptxSceneChartTickLabelPosition
{
    High,
    Low,
    NextTo,
    None,
    Unknown
}

internal enum PptxSceneChartAxisPosition
{
    Bottom,
    Left,
    Right,
    Top,
    Unknown
}

internal sealed record PptxSceneChartTitle(
    string? Text,
    IReadOnlyList<PptxSceneChartTextRun> TextRuns,
    bool IsAutoGenerated,
    bool? Overlay,
    PptxSceneChartManualLayout Layout,
    PptxSceneChartShapeStyle ShapeStyle,
    PptxSceneChartTextBodyProperties TextBodyProperties,
    PptxSceneChartTextStyleOverride TextStyle)
{
    // Resolution uses the frame's admitted workbook. The scene keeps what it read.
    public string? InferredSeriesNameFormula { get; init; }
    public string? ReferencedCellFormula { get; init; }
    public bool HasMultipleTextLines => TextRuns.Count != 0 && TextRuns[^1].LineIndex > 0;

    public PptxSceneChartTitle WithInferredText(string text) => this with
    {
        Text = text,
        TextRuns = [new PptxSceneChartTextRun(text, default)],
        IsAutoGenerated = true,
        InferredSeriesNameFormula = null
    };
}

internal sealed record PptxSceneChartLegend(
    PptxSceneChartLegendPosition PositionKind,
    string Position,
    bool? Overlay,
    bool IsDefined,
    bool? IsDeleted,
    PptxSceneChartManualLayout Layout,
    PptxSceneChartShapeStyle ShapeStyle,
    PptxSceneChartTextBodyProperties TextBodyProperties,
    PptxSceneChartTextStyleOverride TextStyle,
    IReadOnlySet<int>? DeletedEntryIndices = null)
{
    public IReadOnlyDictionary<int, (RgbColor Color, double Alpha)>? EntryTextPaints { get; init; }
}

internal enum PptxSceneChartLegendPosition
{
    Bottom,
    Left,
    Right,
    Top,
    TopRight,
    Unknown
}
