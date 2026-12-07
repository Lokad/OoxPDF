using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

// Chart layout and style model. Split from the chart renderer file:
// plot/box/axis/legend/label option records and shared series primitives.
internal sealed partial class PptxRenderer
{
    private readonly record struct ScatterSeries(IReadOnlyList<ScatterPoint> Points, ChartIndexedScatterSeries Source);


    private readonly record struct ScatterPoint(
        double X,
        double Y,
        double Size,
        int Index,
        ChartIndexedNumberPoint XPoint,
        ChartIndexedNumberPoint YPoint,
        ChartIndexedNumberPoint? BubbleSizePoint,
        ChartIndexedNumberPoint? XWorkbookPoint,
        ChartIndexedNumberPoint? YWorkbookPoint,
        ChartIndexedNumberPoint? BubbleSizeWorkbookPoint,
        string? XFormatCode,
        string? YFormatCode,
        string? BubbleSizeFormatCode);

    private readonly record struct ChartIndexedScatterSeries(
        ChartIndexedNumberVector XValues,
        ChartIndexedNumberVector YValues,
        ChartIndexedNumberVector BubbleSizes,
        bool ReadBubbleSize);

    private readonly record struct ChartIndexedPieSlice(
        int Index,
        double Value,
        ChartIndexedNumberPoint? WorkbookPoint);

    // R16: internal so the per-frame shared series-vector memo carries the vector type.
    internal readonly record struct ChartIndexedNumberVector(
        IReadOnlyList<ChartIndexedNumberPoint> Points,
        int? PointCount,
        string? FormatCode,
        IReadOnlyList<ChartIndexedNumberPoint> WorkbookPoints,
        bool PlotVisibleOnly)
    {
        // Compact value slots preserve holes and last-wins duplicates. Full
        // point and workbook data remain in Points and its sparse index.
        public double?[] DenseValues()
        {
            IReadOnlyList<ChartIndexedNumberPoint> points = Points ?? [];
            int pointCount = ResolveDensePointCount(PointCount, points, static point => point.Index);
            if (pointCount <= 0)
            {
                return [];
            }

            var values = new double?[pointCount];
            foreach (ChartIndexedNumberPoint point in points)
            {
                if (point.Index >= 0 && point.Index < pointCount && point.Value is not null)
                {
                    values[point.Index] = point.Value;
                }
            }

            return values;
        }

        public bool HasAnyValue()
        {
            IReadOnlyList<ChartIndexedNumberPoint> points = Points ?? [];
            int pointCount = ResolveDensePointCount(PointCount, points, static point => point.Index);
            if (pointCount <= 0)
            {
                return false;
            }

            foreach (ChartIndexedNumberPoint point in points)
            {
                if (point.Index >= 0 && point.Index < pointCount && point.Value is not null)
                {
                    return true;
                }
            }

            return false;
        }

        // Count-only passes share slot resolution with DenseValues without
        // materializing a dense array.
        public int DensePointCount()
        {
            IReadOnlyList<ChartIndexedNumberPoint> points = Points ?? [];
            return ResolveDensePointCount(PointCount, points, static point => point.Index);
        }

        public IReadOnlyList<ChartIndexedNumberPoint> WorkbookPointsForPlotVisibility(bool plotVisibleOnly)
        {
            IReadOnlyList<ChartIndexedNumberPoint> points = WorkbookPoints ?? [];
            return plotVisibleOnly
                ? points.Where(point => IsWorkbookPointVisible(point.WorkbookCell)).ToArray()
                : points;
        }

    }

    internal const int MaxChartDensePoints = 100_000;

    private static int ResolveDensePointCount<TPoint>(int? declaredCount, IReadOnlyList<TPoint> points, Func<TPoint, int> getIndex)
    {
        int highestIndex = -1;
        foreach (TPoint point in points)
        {
            int index = getIndex(point);
            // Bound the index before adding one to derive the dense count.
            if (index >= MaxChartDensePoints)
            {
                throw new OoxPdfLimitExceededException(
                    "Chart point index exceeds the maximum supported point count of " + MaxChartDensePoints + ".");
            }

            highestIndex = Math.Max(highestIndex, index);
        }

        int declared = declaredCount ?? 0;
        if (declared < 0)
        {
            throw new OoxPdfLimitExceededException("Chart point count is negative.");
        }

        if (declared > MaxChartDensePoints)
        {
            throw new OoxPdfLimitExceededException(
                "Chart point count exceeds the maximum supported point count of " + MaxChartDensePoints + ".");
        }

        return Math.Max(declared, highestIndex + 1);
    }

    internal readonly record struct ChartIndexedNumberPoint(
        int Index,
        double? Value,
        string Text,
        bool HasValue,
        ChartWorkbookRangeCell WorkbookCell);

    private readonly record struct ChartIndexedTextVector(
        IReadOnlyList<ChartIndexedTextPoint> Points,
        int? PointCount,
        IReadOnlyList<IReadOnlyList<ChartIndexedTextPoint>> Levels,
        IReadOnlyList<ChartIndexedTextPoint> WorkbookPoints,
        bool PlotVisibleOnly)
    {
        public IReadOnlyList<ChartIndexedTextPoint?> DensePoints()
        {
            IReadOnlyList<ChartIndexedTextPoint> points = Points ?? [];
            int pointCount = ResolveDensePointCount(PointCount, points, static point => point.Index);
            if (pointCount <= 0)
            {
                return [];
            }

            var values = new ChartIndexedTextPoint?[pointCount];
            foreach (ChartIndexedTextPoint point in points)
            {
                if (point.Index >= 0 && point.Index < pointCount && point.HasText)
                {
                    values[point.Index] = point;
                }
            }

            return values;
        }


        public IReadOnlyList<ChartIndexedTextPoint> WorkbookPointsForPlotVisibility(bool plotVisibleOnly)
        {
            IReadOnlyList<ChartIndexedTextPoint> points = WorkbookPoints ?? [];
            return plotVisibleOnly
                ? points.Where(point => IsWorkbookPointVisible(point.WorkbookCell)).ToArray()
                : points;
        }
    }

    private static bool IsWorkbookPointVisible(ChartWorkbookRangeCell cell)
    {
        return !cell.RowHidden && !cell.ColumnHidden;
    }

    // R16: internal so the per-frame shared dense label memo carries the point type.
    // Dense slots share immutable points. Empty slots own no record.
    internal sealed record ChartIndexedTextPoint(
        int Index,
        string Text,
        bool HasText,
        ChartWorkbookRangeCell WorkbookCell);

    private readonly record struct ChartSeriesFill(RgbColor Color, double Alpha, string? PatternPreset, RgbColor? BackgroundColor);

    private readonly record struct ChartRectangle(double X, double Y, double Width, double Height);

    private readonly record struct ChartStackedBarSegment(int SeriesIndex, int CategoryIndex, ChartRectangle Rectangle, double Value);

    private readonly record struct ChartStackedBarFillRun(ChartSeriesFill Fill, List<ChartRectangle> Rectangles);

    private readonly record struct ChartSeriesStroke(
        RgbColor Color,
        double Alpha,
        double Width,
        IReadOnlyList<double>? DashPattern,
        int? Cap,
        int? Join,
        PptxSceneLineCompound? Compound)
    {
        public ChartSeriesStroke(RgbColor color, double alpha, double width)
            : this(color, alpha, width, null, null, null, null)
        {
        }
    }

    // Default axis/tick stroke: Office draws unstyled axes and ticks black across
    // bar, column, line, scatter, and area refs (0.75 and 1.0 widths); explicitly
    // styled axes keep their colors.
    private static ChartSeriesStroke ChartAxisDefaultStroke { get; } = new(new RgbColor(0, 0, 0), 1d, 0.75d);

    private static ChartSeriesStroke ChartNegativeBarDefaultStroke { get; } = new(new RgbColor(0, 0, 0), 1d, 0.75d);

    private static ChartSeriesStroke ChartDataLabelLeaderLineDefaultStroke { get; } = new(new RgbColor(89, 89, 89), 1d, 0.75d);

    private static ChartSeriesStroke RadarGridlineDefaultStroke { get; } = new(new RgbColor(134, 134, 134), 1d, 0.75d, null, 0, 1, null);

    private static double ChartCategoryToPlotCoordinate(int index, int count, double origin, double length, bool onTickMarks, bool reversed = false, double slotOffset = 0d)
    {
        // Tick-centered categories start at the source origin, including a sole
        // category. Between-slot categories occupy the center of each slot.
        double offset = onTickMarks
            ? length * index / Math.Max(1, count - 1)
            : length * (index + 0.5d) / count;
        // An occupied cluster mirrors its internal series offsets with the
        // category center, retaining source indices and paint ownership.
        offset += slotOffset;
        return origin + (reversed ? length - offset : offset);
    }

    private static void DrawCartesianChartCategoryAxisMajorTicks(PdfGraphicsBuilder graphics, double plotX, double plotWidth, int pointCount, double axisY, PptxSceneChartAxisTickMark majorTickMark, double tickFontSize, bool onTickMarks, bool topSide = false, bool reversed = false)
    {
        if (pointCount <= 0)
        {
            return;
        }

        // Between categories, ticks delimit slots. With midCat, ticks coincide
        // with the data points and captions instead.
        // A single category still spans two boundary ticks in Office.
        double[] edges = new double[Math.Max(2, onTickMarks ? pointCount : pointCount + 1)];
        for (int i = 0; i < edges.Length; i++)
        {
            edges[i] = ChartCategoryToPlotCoordinate(i, edges.Length, plotX, plotWidth, onTickMarks: true, reversed);
        }

        StrokeMajorTickSegments(graphics, edges, axisY, verticalSegments: true, outwardIsLowSide: !topSide, majorTickMark, tickFontSize * PptxChartMetricRules.ChartAxisMajorTickLengthFactor);
    }

    private static void DrawVerticalChartValueAxisMajorTicks(PdfGraphicsBuilder graphics, PptxTheme theme,
        PptxSceneChart chart, PptxSceneChartAxis? axis, ChartPlotBox plot, ChartValueExtents extents,
        ChartValueAxisRenderOptions options, ChartAxesStyle axesStyle, PptxRenderContext context, double? axisXOverride = null)
    {
        PptxSceneChartAxisTickMark tickMark = ReadSceneChartAxisMajorTickMark(axis);
        ChartSeriesStroke stroke = axesStyle.ValueAxis ?? ChartAxisDefaultStroke;
        if (!axesStyle.ValueAxisVisible || tickMark == PptxSceneChartAxisTickMark.None || stroke.Alpha is not > 0.001d)
            return;

        ChartTextStyle tickStyle = ReadSceneChartTextStyle(theme, chart, axis,
            fallbackFontSize: PptxChartMetricRules.ValueAxisFallbackFontSize, chartStyleRole: "valueAxis");
        IReadOnlyList<double> values = GetChartAxisTickValuesCore(extents, options.Units.MajorUnit,
            includeEndpoints: true, PptxChartMetricRules.AxisNiceVerticalValueTickTargetCount, options.TickPolicy,
            context: context);
        double[] edges = new double[values.Count];
        for (int i = 0; i < values.Count; i++)
            edges[i] = ChartValueToPlotCoordinate(extents, values[i], plot.Y, plot.Height, options.Reversed);

        bool labelsRight = ResolveSceneValueAxisLabelsRightSide(chart, axis, axesStyle.ValueAxisRightSide);
        double axisX = axisXOverride ?? (axesStyle.ValueAxisRightSide ? plot.X + plot.Width : plot.X);
        SetChartStroke(graphics, stroke);
        StrokeMajorTickSegments(graphics, edges, axisX, verticalSegments: false, outwardIsLowSide: !labelsRight,
            tickMark, tickStyle.FontSize * PptxChartMetricRules.ChartAxisMajorTickLengthFactor);
    }

    // Shared cartesian major-tick segments for category slot boundaries and value
    // gridlines: Office honors out/inside/cross on every cartesian axis with the same
    // font-relative length. outwardIsLowSide selects the out side for bottom/left
    // axes (top/right mirrors are definitional).
    private static void StrokeMajorTickSegments(PdfGraphicsBuilder graphics, IReadOnlyList<double> edgePositions, double axisCoordinate, bool verticalSegments, bool outwardIsLowSide, PptxSceneChartAxisTickMark tickMark, double tickLength)
    {
        if (tickMark == PptxSceneChartAxisTickMark.None || edgePositions.Count == 0 || tickLength <= 0d)
        {
            return;
        }

        double outward = tickMark == PptxSceneChartAxisTickMark.Cross ? tickLength / 2d : tickLength;
        double inward = tickMark == PptxSceneChartAxisTickMark.Inside || tickMark == PptxSceneChartAxisTickMark.Cross ? tickLength / 2d : 0d;
        double direction = outwardIsLowSide ? -1d : 1d;
        foreach (double position in edgePositions)
        {
            if (verticalSegments)
            {
                graphics.StrokeLine(position, axisCoordinate + direction * outward, position, axisCoordinate - direction * inward);
            }
            else
            {
                graphics.StrokeLine(axisCoordinate + direction * outward, position, axisCoordinate - direction * inward, position);
            }
        }
    }

    private readonly record struct ChartAxesStyle(ChartSeriesStroke? ValueAxis, ChartSeriesStroke? SecondaryValueAxis, ChartSeriesStroke? CategoryAxis, bool ValueAxisRightSide, bool SecondaryValueAxisRightSide, bool ValueAxisBottomSide, bool CategoryAxisRightSide, bool ValueAxisVisible, bool CategoryAxisVisible, PptxSceneChartAxisTickMark CategoryAxisMajorTickMark, bool CategoryAxisTopSide);

    private readonly record struct ChartGridlineStyle(ChartSeriesStroke? Major, ChartSeriesStroke? Minor)
    {
        public static ChartGridlineStyle Empty { get; } = new(null, null);
    }

    private readonly record struct ChartValueAxisRenderOptions(ChartAxisUnits Units, bool Reversed, double? CrossingValue, bool MajorGridlines, bool MinorGridlines, ChartGridlineStyle GridlineStyle, bool HasMajorGridlineElement, ChartAxisTickPolicy TickPolicy = ChartAxisTickPolicy.ZeroAlignedWithEndpoints);

    private enum ChartAxisTickPolicy
    {
        ZeroAlignedWithEndpoints,
        SourceMinimumIntervals
    }

    private readonly record struct ChartAxisPlacement(double CrossingValue, double LabelPlotRatio, bool LabelsHighSide, bool AxisHighSide);

    private readonly record struct ChartLayout(ChartFrameBox Frame, ChartLayoutBox PlotAreaBox, ChartPlotBox PlotBox, bool ManualPlotLayoutApplied, string? Title, ChartLegendLayout Legend, double? CategoryLabelOffsetAdjustment = null, ChartAxisPlacement? CategoryAxisPlacement = null)
    {
        public ChartCategoryLabelLayout? CategoryLabels { get; init; }
        public double? AutomaticCaptionFittingClearance { get; init; }
        public DefaultAxisTitleBands? AxisTitleBands { get; init; }
    }

    private sealed record ChartCategoryLabelLayout(ChartTextStyle Style, double RotationDegrees, int TickLabelSkip,
        double Ascent, double Descent, double LineHeight, double AxisGap, IReadOnlyDictionary<int, ChartCategoryTextLine[]> Labels,
        double? OccupiedHeight = null, double? LineAdvance = null, double? SourceReferenceWidth = null);

    private readonly record struct ChartCategoryTextLine(string Text, double Width, double OverflowAdvance = 0d);

    private readonly record struct ChartFrameBox(double X, double Y, double Width, double Height);

    private readonly record struct ChartLayoutBox(double X, double Y, double Width, double Height);

    private readonly record struct ChartPlotBox(double X, double Y, double Width, double Height);

    private readonly record struct ChartLegendBox(
        double X,
        double ClipY,
        double Width,
        double ClipHeight,
        double FirstY,
        double LineHeight,
        double MarkerSize,
        double MarkerWidth,
        double TextGap,
        bool Horizontal,
        bool SideStrokeLegend,
        IReadOnlyList<ChartLegendEntryFrame>? EntryFrames = null,
        double? ContentAscent = null, double ContentDescent = 0d,
        (double X, double Y)? MarkerOffset = null,
        double PackedEntryPadding = 0d);

    private readonly record struct ChartLegendEntryFrame(double X, double Y, double Width, double? MarkerY = null);

    private readonly record struct ChartAxisSource(PptxSceneChartAxis? SceneAxis, bool Date1904);

    private readonly record struct ChartPlotLayout(ChartLayoutBox PlotAreaBox, ChartPlotBox PlotBox, PptxSceneChartManualLayoutTarget? ManualLayoutTargetKind)
    {
        public double? CategoryLabelOffsetAdjustment { get; init; }
        public double? AutomaticCaptionFittingClearance { get; init; }

        public static ChartPlotLayout FromPlotBox(ChartPlotBox plotBox)
        {
            return new ChartPlotLayout(new ChartLayoutBox(plotBox.X, plotBox.Y, plotBox.Width, plotBox.Height), plotBox, null);
        }
    }

    private readonly record struct ChartAxisTitleReserveSides(bool Left, bool Right, bool Bottom, bool Top)
    {
        public bool HasHorizontalTitle => Bottom || Top;

        public bool HasVerticalTitle => Left || Right;

        public ChartAxisTitleReserveSides With(PptxSceneChartAxisPosition positionKind)
        {
            return positionKind switch
            {
                PptxSceneChartAxisPosition.Left => this with { Left = true },
                PptxSceneChartAxisPosition.Right => this with { Right = true },
                PptxSceneChartAxisPosition.Bottom => this with { Bottom = true },
                PptxSceneChartAxisPosition.Top => this with { Top = true },
                _ => this
            };
        }
    }

    // R15: internal so the per-frame shared extent memo carries the type.
    internal readonly record struct ChartValueExtents(double Min, double Max);

    private readonly record struct ChartAxisUnits(double? MajorUnit, double? MinorUnit)
    {
        public static ChartAxisUnits Empty { get; } = new(null, null);
    }

    private readonly record struct ChartTextStyle(
        string? FontFamily,
        double FontSize,
        double CharacterSpacing,
        RgbColor Color,
        double Alpha,
        bool Bold,
        bool Italic,
        bool Underline,
        bool Strike,
        string? RequestedTypeface,
        PptxThemeTypefaceSource? TypefaceSource)
    {
        public ChartTextStyle Merge(ChartTextStyleOverride next)
        {
            return new ChartTextStyle(
                next.FontFamily ?? FontFamily,
                next.FontSize ?? FontSize,
                next.CharacterSpacing ?? CharacterSpacing,
                next.Color ?? Color,
                next.Alpha ?? Alpha,
                next.Bold ?? Bold,
                next.Italic ?? Italic,
                next.Underline ?? Underline,
                next.Strike ?? Strike,
                next.FontFamily is null ? RequestedTypeface : next.RequestedTypeface,
                next.FontFamily is null ? TypefaceSource : next.TypefaceSource);
        }
    }

    private readonly record struct ChartTextStyleOverride(
        string? FontFamily,
        double? FontSize,
        double? CharacterSpacing,
        RgbColor? Color,
        double? Alpha,
        bool? Bold,
        bool? Italic,
        bool? Underline,
        bool? Strike,
        string? RequestedTypeface,
        PptxThemeTypefaceSource? TypefaceSource)
    {
        public static ChartTextStyleOverride Empty { get; } = new(null, null, null, null, null, null, null, null, null, null, null);
    }

    private static IReadOnlyDictionary<int, ChartDataLabelOptions> EmptyChartDataLabelOverrides { get; } = new Dictionary<int, ChartDataLabelOptions>();

    private readonly record struct ChartDataLabelOptions(
        bool ShowValue, bool ShowPercent, bool ShowCategoryName, bool ShowSeriesName, bool? LeaderLinesEnabled,
        bool ShowLegendKey, bool ShowBubbleSize, ChartDataLabelLeaderLines LeaderLines, string CustomText,
        IReadOnlyList<ChartTextRunOverride> CustomTextRuns, PptxSceneChartDataLabelPosition? Position,
        string? Separator, ChartNumberFormat NumberFormat, PptxSceneChartManualLayout Layout,
        ChartTextStyleOverride TextStyle, PptxSceneChartTextBodyProperties TextBodyProperties, ChartShapeStyle ShapeStyle,
        IReadOnlyDictionary<int, ChartDataLabelOptions> Overrides, bool IsDefined, bool Date1904 = false, bool? IsDeleted = null)
    {
        public static ChartDataLabelOptions None { get; } = new(ShowValue: false, ShowPercent: false, ShowCategoryName: false, ShowSeriesName: false, LeaderLinesEnabled: null, ShowLegendKey: false, ShowBubbleSize: false, LeaderLines: ChartDataLabelLeaderLines.Empty, CustomText: string.Empty, CustomTextRuns: [], Position: null, Separator: null, NumberFormat: default, Layout: default, TextStyle: ChartTextStyleOverride.Empty, TextBodyProperties: default, ShapeStyle: ChartShapeStyle.Empty, Overrides: EmptyChartDataLabelOverrides, IsDefined: false);

        public PptxSceneChartDataLabelPosition PositionKind => Position ?? PptxSceneChartDataLabelPosition.Unknown;

        public PptxSceneChartPointTextScope TextScope { get; init; }
        public bool? ShowCellRange { get; init; }
        public IReadOnlyDictionary<int, string>? CellRangeLabels { get; init; }
        public string? CellRangeText { get; init; }

        public bool ShowLeaderLines => LeaderLinesEnabled == true;

        // Potential text components guide layout. A component can format to no
        // text for this plot kind; painting checks the actual formatted result.
        private bool HasContainerText => IsDeleted != true &&
            (ShowValue || ShowPercent || ShowCategoryName || ShowSeriesName || ShowBubbleSize ||
             ShowCellRange == true || !string.IsNullOrWhiteSpace(CustomText));

        public bool HasVisibleText => HasContainerText || Overrides.Values.Any(label => label.HasContainerText);

        public bool HasVisibleTextWithin(int pointCount) => HasContainerText ||
            Overrides.Any(label => label.Key >= 0 && label.Key < pointCount && label.Value.HasContainerText);

        // A legend key can admit point declarations before label paint is decided.
        public bool HasLabelComponents => HasContainerText || (IsDeleted != true && ShowLegendKey);

        // The child owns component defaults, text style, and its point declarations.
        public ChartDataLabelOptions WithFallback(ChartDataLabelOptions parent)
        {
            return this with
            {
                LeaderLinesEnabled = LeaderLinesEnabled ?? parent.LeaderLinesEnabled,
                LeaderLines = LeaderLines.IsDefined ? LeaderLines : parent.LeaderLines,
                CustomText = string.IsNullOrEmpty(CustomText) ? parent.CustomText : CustomText,
                CustomTextRuns = CustomTextRuns.Count == 0 ? parent.CustomTextRuns : CustomTextRuns,
                ShowCellRange = ShowCellRange ?? parent.ShowCellRange,
                CellRangeLabels = CellRangeLabels ?? parent.CellRangeLabels,
                Position = Position ?? parent.Position,
                Separator = string.IsNullOrEmpty(Separator) ? parent.Separator ?? Separator : Separator,
                NumberFormat = NumberFormat.WithFallback(parent.NumberFormat),
                Layout = Layout.HasLayout ? Layout : parent.Layout,
                TextBodyProperties = IsChartTextBodyPropertiesEmpty(TextBodyProperties) ? parent.TextBodyProperties : TextBodyProperties,
                ShapeStyle = ShapeStyle.IsEmpty ? parent.ShapeStyle : ShapeStyle,
                Date1904 = parent.Date1904
            };
        }
    }

    private readonly record struct ChartDataLabelLeaderLines(bool IsDefined, ChartSeriesStroke? Stroke)
    {
        public static ChartDataLabelLeaderLines Empty { get; } = new(IsDefined: false, Stroke: null);
    }

    private readonly record struct ChartTextRunOverride(string Text, ChartTextStyleOverride TextStyle,
        string? HyperlinkClickId = null, string? HyperlinkClickAction = null, int LineIndex = 0, bool IsCellRangeField = false);

    private readonly record struct ChartTextRunLink(int RunIndex, int RunCount, string? RelationshipId, string? Action);

    private readonly record struct ChartTextRunLayout(string Text, ChartTextStyle Style, double Width, string? HyperlinkClickId = null, string? HyperlinkClickAction = null);

    private readonly record struct ChartNumberFormat(bool IsDefined, string? FormatCode, bool? SourceLinked)
    {
        public ChartNumberFormat WithFallback(ChartNumberFormat parent)
        {
            // An empty declaration inherits the format code and owns the workbook link decision.
            if (!IsDefined) return parent;
            return string.IsNullOrEmpty(FormatCode) ? this with { FormatCode = parent.FormatCode } : this;
        }
    }

    private readonly record struct ChartLegendEntry(string Name, ChartSeriesFill? Fill, ChartSeriesStroke? Stroke,
        ChartMarkerStyle? Marker, bool IsSeriesKey, bool LineHidden, int? ChartStyleId = null, RgbColor? MarkerColor = null)
    {
        public (RgbColor Color, double Alpha)? TextPaint { get; init; }
    }

    private enum ChartLegendPlacement
    {
        Default,
        BubbleTitleRightLegend,
        AreaRightLegend
    }

    private readonly record struct ChartSeriesSmoothing(bool Value, bool IsDefined);

    private readonly record struct ChartLegendLayout(PptxSceneChartLegendPosition PositionKind, string Position, bool Overlay, bool Visible, PptxSceneChartManualLayout Layout, PptxSceneChartTextBodyProperties TextBodyProperties, ChartShapeStyle ShapeStyle)
    {
        public static ChartLegendLayout Hidden { get; } = new(PptxSceneChartLegendPosition.Right, "r", Overlay: false, Visible: false, default, default, ChartShapeStyle.Empty);
    }

    private readonly record struct ChartShapeStyle(ChartSeriesFill? Fill, GradientFill? GradientFill, ChartSeriesStroke? Stroke, PptxSceneGlow Glow, PptxSceneOuterShadow OuterShadow)
    {
        public static ChartShapeStyle Empty { get; } = new(null, null, null, default, default);

        public bool IsEmpty => Fill is null && GradientFill is null && Stroke is null && !Glow.HasGlow && !OuterShadow.HasShadow;
    }

    private readonly record struct ChartMarkerStyle(PptxSceneChartMarkerSymbol SymbolKind, string Symbol, string? SizeValue, double Size, ChartSeriesFill? Fill, ChartSeriesStroke? Stroke, bool IsDefined)
    {
        public static ChartMarkerStyle Default { get; } = new(PptxSceneChartMarkerSymbol.Circle, "circle", null, PptxChartMarkerMetricRules.DefaultChartMarkerSize, null, null, false);
    }

    private readonly record struct ChartPolarGeometry(double CenterX, double CenterY, double Radius);

    private enum ChartPolarKind
    {
        Pie,
        Doughnut
    }

    private readonly record struct ChartPolarLayout(
        ChartPlotBox PlotBox,
        ChartPolarGeometry Geometry,
        double ExplosionReserve);

    private enum ChartRadarStyle
    {
        Marker,
        Filled
    }

    private readonly record struct ChartRadarGeometryRule(double CenterXRatio, double CenterYRatio, double RadiusRatio);

    private readonly record struct ChartRadarLabelRules(
        double CategoryHorizontalGapSideFactor,
        double CategoryVerticalGapSideFactor,
        double CategoryVerticalGapFontFactor,
        double CategoryBaselineBaseFactor,
        double CategoryBaselineSineFactor,
        double CategoryBaselineSineSquaredFactor,
        double ValueGapFactor,
        double ValueBaselineOffsetFactor,
        double ValueWidthFactor);

    private readonly record struct ChartRadarLayout(
        ChartPlotBox CaptionClip,
        ChartPolarGeometry Geometry,
        ChartRadarStyle Style,
        int PointCount,
        ChartRadarLabelRules LabelRules)
    {
        public bool IsFilled => Style == ChartRadarStyle.Filled;
    }

    private readonly record struct ChartRadarLabelFrame(
        double X,
        double Y,
        double Width,
        double Height,
        TextAlignment Alignment);

    private enum ChartPlotBoxPreset
    {
        DefaultCartesian,
        BarDefault,
        BarOverlayOnly,
        BarNoTitleBottomLegend,
        BarTitleNoLegend,
        BarTitleNoLegendInsideCrossing,
        HorizontalBarTitleNoLegend,
        LineNoTitleRightLegend,
        LineTitleRightLegend
    }

    private readonly record struct ChartPlotBoxRatios(double Left, double Top, double Width, double Height)
    {
        public double Right => Left + Width;

        public double Bottom => Top + Height;
    }
}
