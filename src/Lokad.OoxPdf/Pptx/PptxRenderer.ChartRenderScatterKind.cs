using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private sealed record PreparedScatterPlot(PptxSceneChartPlot Plot, IReadOnlyList<ScatterSeries> Series,
        ChartScatterPlotOptions Options, IReadOnlyList<ChartSeriesFill?> Fills, IReadOnlyList<ChartSeriesStroke?> Strokes,
        IReadOnlyList<bool> HiddenLines, IReadOnlyList<ChartMarkerStyle> Markers, double? XTickTargetCount,
        ScatterAxis X, ScatterAxis Y);

    private readonly record struct ScatterAxis(ChartAxisSource Source, ChartValueExtents Extents,
        ChartValueAxisRenderOptions Options, ChartAxisPlacement Placement);

    private static bool HasIndependentTopRightAxes(PreparedScatterPlot scatter, PptxSceneChart chart)
    {
        var axisIds = PptxChartAxisIdComparer.Instance;
        return scatter.X.Source.SceneAxis is { PositionKind: PptxSceneChartAxisPosition.Top, IsDeleted: not true, HasLogarithmicScale: false } x &&
            scatter.Y.Source.SceneAxis is { PositionKind: PptxSceneChartAxisPosition.Right, IsDeleted: not true, HasLogarithmicScale: false } y &&
            axisIds.Equals(x.CrossAxisId, y.Id) && axisIds.Equals(y.CrossAxisId, x.Id) &&
            !chart.Plots.Any(plot => !ReferenceEquals(plot, scatter.Plot) &&
                (plot.AxisIds.Contains(x.Id, axisIds) || plot.AxisIds.Contains(y.Id, axisIds)));
    }

    private static PreparedScatterPlot? PrepareScatterPlot(PptxTheme theme, PptxSceneChart chart, PptxSceneChartPlot plot,
        ChartFrameBox frame, ChartWorkbookData? workbook, bool plotVisibleOnly, CancellationToken cancellationToken)
    {
        var series = ReadSceneScatterSeries(plot, readBubbleSize: false, workbook, plotVisibleOnly);
        if (series.Count == 0) return null;

        var options = ReadSceneChartScatterOptions(plot);
        var hiddenLines = ReadSceneSeriesLineHidden(plot);
        var axes = ReadChartValueAxesForPlot(chart, plot);
        ChartAxisSource xAxis = axes.Count > 0 ? axes[0] : default;
        ChartAxisSource yAxis = axes.Count > 1 ? axes[1] : xAxis;
        double? xTickTargetCount = ReadScatterSourceIntervalTarget(theme, chart, frame, xAxis);
        var measured = MeasureScatterChartExtents(series, options, hiddenLines, cancellationToken);
        var (xExtents, xOptions) = ReadChartPointValueAxisScale(xAxis, measured.DataX, measured.PathX,
            bubble: false, horizontal: true, xTickTargetCount);
        var (yExtents, yOptions) = ReadChartPointValueAxisScale(yAxis, measured.DataY, measured.PathY,
            bubble: false, horizontal: false);
        var xPlacement = ResolvePointChartAxisPlacement(xAxis, yExtents, yOptions.Reversed);
        var yPlacement = ResolvePointChartAxisPlacement(yAxis, xExtents, xOptions.Reversed, horizontal: false);
        return new(plot, series, options, ReadSceneSeriesFills(plot), ReadSceneSeriesStrokes(plot, null),
            hiddenLines, ReadSceneMarkerStyles(plot), xTickTargetCount,
            new(xAxis, xExtents, xOptions with { CrossingValue = yPlacement.CrossingValue }, xPlacement),
            new(yAxis, yExtents, yOptions with { CrossingValue = xPlacement.CrossingValue }, yPlacement));
    }

    private static async ValueTask<bool> TryRenderScatterChartKindAsync(
        PdfGraphicsBuilder graphics,
        PptxDocument document,
        PptxTheme theme,
        PptxColorMap colorMap,
        ChartColorPalette chartPalette,
        ShapeBounds bounds,
        PptxSceneChart sceneChart,
        ChartWorkbookData? workbook,
        List<PdfFontResource> fonts,
        PresentationFontResolver fontResolver,
        bool plotVisibleOnly,
        PptxRenderContext context,
        List<PdfLinkAnnotation> linkAnnotations,
        HashSet<string> reportedHyperlinkIds)
    {
        PptxSceneChartPlot? scatterPlot = ReadFirstSceneChartPlot(sceneChart, PptxSceneChartPlotKind.Scatter);
        if (scatterPlot is null || PrepareScatterPlot(theme, sceneChart, scatterPlot, GetChartFrameBox(document, bounds),
            workbook, plotVisibleOnly, context.CancellationToken) is not { } scatter) return false;

        var (x, y) = (scatter.X, scatter.Y);
        ChartLayout chartLayout = await GetCartesianChartLayoutAsync(document, theme, bounds, sceneChart,
            workbook, plotVisibleOnly, fontResolver, resolvedValueExtents: null, scatter.XTickTargetCount, context: context).ConfigureAwait(false);
        chartLayout = await PrepareDefaultAxisTitleBandsAsync(chartLayout, theme, sceneChart, fontResolver).ConfigureAwait(false);
        chartLayout = await AdmitScatterSourcePlotAsync(theme, sceneChart, chartLayout, x.Source, y.Source, x.Extents,
            y.Extents, x.Options, y.Options, x.Placement, y.Placement, fontResolver, context: context).ConfigureAwait(false);
        ChartPlotBox plotBox = chartLayout.PlotBox;
        RenderChartAreaStyle(graphics, document, bounds, sceneChart);
        DrawHorizontalChartGridlines(graphics, plotBox.X, plotBox.Y, plotBox.Width, plotBox.Height, y.Extents,
            y.Options.Units, y.Options.CrossingValue, y.Options.Reversed, major: true, y.Options.GridlineStyle.Major,
            hasMajorGridlineElement: true, y.Options.TickPolicy, context: context);
        await RenderScatterPlotAsync(graphics, theme, colorMap, chartPalette, sceneChart, plotBox, scatter, workbook,
            fontResolver, fonts, context, linkAnnotations, reportedHyperlinkIds).ConfigureAwait(false);
        await RenderDefaultChartAxisTitlesAsync(theme, graphics, chartLayout, sceneChart, fontResolver, fonts,
            context, linkAnnotations, reportedHyperlinkIds).ConfigureAwait(false);
        RenderScatterBubbleMajorTicks(graphics, theme, sceneChart, plotBox, x.Source, y.Source, x.Extents, y.Extents,
            x.Options, y.Options, x.Placement, y.Placement, context);
        double legendLeadExtra = 0.5d * await MeasureScatterLegendEndLabelWidthAsync(theme, sceneChart, scatterPlot,
            workbook, plotVisibleOnly, fontResolver, scatter.XTickTargetCount, context).ConfigureAwait(false);
        await RenderChartLegendAsync(graphics, chartLayout.Frame, plotBox, BuildStrokeLegendEntries(theme, colorMap,
            chartPalette, scatterPlot, scatter.Strokes, scatter.Markers, reverseOrder: false, workbook,
            scatter.HiddenLines), chartLayout.Legend, ReadSceneChartLegendTextStyle(theme, sceneChart), fontResolver,
            ChartLegendPlacement.Default, chartFonts: fonts, legendLeadExtra: legendLeadExtra, scatterLegend: true).ConfigureAwait(false);
        return true;
    }

    private static async ValueTask RenderScatterPlotAsync(PdfGraphicsBuilder graphics, PptxTheme theme, PptxColorMap colorMap,
        ChartColorPalette palette, PptxSceneChart chart, ChartPlotBox plotBox, PreparedScatterPlot scatter, ChartWorkbookData? workbook,
        PresentationFontResolver fontResolver, List<PdfFontResource> fonts, PptxRenderContext context,
        List<PdfLinkAnnotation> linkAnnotations, HashSet<string> reportedHyperlinkIds)
    {
        var (x, y) = (scatter.X, scatter.Y);
        RenderScatterChart(graphics, theme, colorMap, palette, plotBox, scatter.Series, scatter.Options.ConnectLines,
            bubble: false, scatter.Fills, scatter.Strokes, scatter.Markers, scatter.Options.SmoothSeries,
            scatter.HiddenLines, x.Extents, y.Extents, x.Options, y.Options, x.Source, y.Source, context.CancellationToken, scatter.Plot);
        await RenderScatterDataLabelsAsync(theme, colorMap, graphics, plotBox, scatter.Series, bubble: false,
            x.Extents, y.Extents, x.Options.Reversed, y.Options.Reversed, scatter.Fills,
            ReadSceneDataLabelOptions(chart, scatter.Plot), ReadSceneSeriesDataLabelOptions(chart, scatter.Plot),
            ReadSharedChartSeriesNames(scatter.Plot, workbook), fontResolver, fonts, context, chart,
            linkAnnotations, reportedHyperlinkIds).ConfigureAwait(false);
        await RenderScatterAxisLabelsAsync(x, horizontal: true).ConfigureAwait(false);
        await RenderScatterAxisLabelsAsync(y, horizontal: false).ConfigureAwait(false);

        ValueTask RenderScatterAxisLabelsAsync(ScatterAxis axis, bool horizontal) =>
            RenderChartValueAxisLabelsAsync(theme, graphics, plotBox, chart, axis.Source.SceneAxis, axis.Extents,
                axis.Options.Units, axis.Options.Reversed, horizontalBars: horizontal, rightSide: false, axisSideSlot: 0,
                manualPlotLayoutApplied: false, useTextSizedWidth: false, defaultNumberFormat: null, fontResolver,
                chartFonts: fonts, tickPolicy: axis.Options.TickPolicy, placement: axis.Placement, context: context);
    }

    private static ChartAxisPlacement ResolvePointChartAxisPlacement(ChartAxisSource axis, ChartValueExtents perpendicular,
        bool reversed, bool horizontal = true)
    {
        ChartAxisPlacement placement = ReadChartAxisPlacement(axis.SceneAxis, perpendicular, reversed, horizontal) ??
            new(perpendicular.Min, 0d, false, false);
        return placement with { CrossingValue = Math.Clamp(placement.CrossingValue, perpendicular.Min, perpendicular.Max) };
    }

    private static async ValueTask<ChartLayout> AdmitScatterSourcePlotAsync(PptxTheme theme, PptxSceneChart chart,
        ChartLayout layout, ChartAxisSource xAxis, ChartAxisSource yAxis, ChartValueExtents xExtents, ChartValueExtents yExtents,
        ChartValueAxisRenderOptions xOptions, ChartValueAxisRenderOptions yOptions, ChartAxisPlacement xPlacement, ChartAxisPlacement yPlacement,
        PresentationFontResolver fontResolver, PptxRenderContext? context = null, bool sharedPlot = false)
    {
        PptxSceneChartManualLayout source = chart.PlotAreaLayout;
        bool outer = source.LayoutTargetKind == PptxSceneChartManualLayoutTarget.Outer;
        if (sharedPlot && layout.ManualPlotLayoutApplied) return layout;
        if (!sharedPlot && (source.X is null || (!outer && source.XModeKind != PptxSceneChartManualLayoutMode.Factor) ||
            (outer && (chart.Plots.Count != 1 || source.Y is null || source.HeightModeKind != PptxSceneChartManualLayoutMode.Factor || source.Height is null)) ||
            !TryResolveCartesianPlotWidth(source, layout.Frame, layout.PlotBox, out _)))
            return layout;
        var measurer = new ChartTextMeasurer(fontResolver, kerningEnabled: false);
        double firstWidth = 0d, lastWidth = 0d, sideWidth = 0d, xLine = 0d, yLine = 0d;
        if (IsSceneChartAxisLabelVisible(xAxis.SceneAxis))
        {
            ChartTextStyle style = ReadSceneChartTextStyle(theme, chart, xAxis.SceneAxis,
                PptxChartMetricRules.ValueAxisFallbackFontSize, "valueAxis");
            if (outer || sharedPlot)
            {
                if (await measurer.TryMeasureNormalLineHeightAsync(style).ConfigureAwait(false) is not { } line) return layout;
                xLine = line;
            }
            var captions = await MeasureChartValueAxisCaptionsAsync(measurer, style, xAxis, xExtents, xOptions.Units,
                PptxChartMetricRules.AxisNiceHorizontalValueTickTargetCount, xOptions.TickPolicy, null, reserveEndpoints: false, context: context).ConfigureAwait(false);
            if (captions.Values.Count > 0)
            {
                firstWidth = measurer.Measure(FormatSceneChartAxisLabel(captions.Values[0], xAxis.SceneAxis, xAxis.Date1904, null), style);
                lastWidth = measurer.Measure(FormatSceneChartAxisLabel(captions.Values[^1], xAxis.SceneAxis, xAxis.Date1904, null), style);
                if (xOptions.Reversed) (firstWidth, lastWidth) = (lastWidth, firstWidth);
            }
        }
        if (IsSceneChartAxisLabelVisible(yAxis.SceneAxis))
        {
            ChartTextStyle style = ReadSceneChartTextStyle(theme, chart, yAxis.SceneAxis,
                PptxChartMetricRules.ValueAxisFallbackFontSize, "valueAxis");
            var captions = await MeasureChartValueAxisCaptionsAsync(measurer, style, yAxis, yExtents, yOptions.Units,
                PptxChartMetricRules.AxisNiceVerticalValueTickTargetCount, yOptions.TickPolicy, null, reserveEndpoints: true, context: context).ConfigureAwait(false);
            sideWidth = captions.SlotWidth;
            if (outer || sharedPlot)
            {
                if (await measurer.TryMeasureNormalLineHeightAsync(style).ConfigureAwait(false) is not { } line) return layout;
                yLine = line;
                sideWidth = captions.MaximumWidth + PptxChartMetricRules.OuterPlotCaptionLineClearanceFactor * line +
                    PptxChartMetricRules.OuterPlotCaptionPadding;
            }
        }
        if (sharedPlot)
        {
            // Keep the primary bottom and left bands. The secondary axes use
            // the same data rectangle after reserving their right and top captions.
            ChartPlotBox plot = layout.PlotBox;
            double inset = PptxChartMetricRules.ChartContentFrameInset;
            double right = Math.Max(lastWidth / 2d, sideWidth) + inset;
            double top = Math.Max(yLine / 2d, 2d * PptxChartMetricRules.OuterPlotCaptionLineClearanceFactor * xLine) + inset;
            double width = Math.Min(plot.Width, layout.Frame.X + layout.Frame.Width - plot.X - right);
            double height = Math.Min(plot.Height, layout.Frame.Y + layout.Frame.Height - plot.Y - top);
            if (width < 1d || height < 1d) return layout;
            return layout with
            {
                PlotBox = plot with { Width = width, Height = height },
                PlotAreaBox = layout.PlotAreaBox with
                {
                    Width = Math.Max(1d, layout.PlotAreaBox.Width + width - plot.Width),
                    Height = Math.Max(1d, layout.PlotAreaBox.Height + height - plot.Height),
                },
            };
        }
        if (outer)
        {
            // The authored outer area contains caption fragments. Use the same
            // interval constraints for both dimensions, including high labels.
            ChartPlotBox area = layout.PlotBox;
            double inset = PptxChartMetricRules.ChartContentFrameInset;
            var horizontal = AdmitChartCaptionInterval(area.X, area.Width, area.X, area.Width,
                firstWidth > 0d ? firstWidth / 2d + inset : 0d, lastWidth > 0d ? lastWidth / 2d + inset : 0d, sideWidth, yPlacement);
            var vertical = AdmitChartCaptionInterval(area.Y, area.Height, area.Y, area.Height, yLine / 2d, yLine / 2d,
                xLine > 0d ? 2d * PptxChartMetricRules.OuterPlotCaptionLineClearanceFactor * xLine + PptxChartMetricRules.OuterPlotCaptionPadding : 0d, xPlacement);
            return layout with { PlotBox = new(horizontal.Start, vertical.Start, horizontal.Length, vertical.Length) };
        }
        ChartPlotBox admitted = AdmitChartPlotCaptions(layout.Frame, layout.PlotBox, firstWidth, lastWidth, sideWidth, yPlacement);
        return layout with
        {
            PlotBox = admitted,
            PlotAreaBox = layout.PlotAreaBox with { X = admitted.X, Width = admitted.Width }
        };
    }

    private static IReadOnlyList<bool> ReadSceneSeriesLineHidden(PptxSceneChartPlot plot) =>
        plot.Series.Select(series => series.Line.NoFill).ToArray();

    // Shared scatter/bubble major ticks (Office honors out/in/cross at both value axes
    // with the same font-relative length as bars and lines).
    private static void RenderScatterBubbleMajorTicks(PdfGraphicsBuilder graphics, PptxTheme theme, PptxSceneChart sceneChart, ChartPlotBox plotBox, ChartAxisSource xValueAxis, ChartAxisSource yValueAxis, ChartValueExtents xExtents, ChartValueExtents yExtents, ChartValueAxisRenderOptions xAxisOptions, ChartValueAxisRenderOptions yAxisOptions, ChartAxisPlacement xPlacement, ChartAxisPlacement yPlacement, PptxRenderContext? context = null)
    {
                PptxSceneChartAxisTickMark xTickMark = ReadSceneChartAxisMajorTickMark(xValueAxis.SceneAxis);
                if (xTickMark != PptxSceneChartAxisTickMark.None)
                {
                    ChartSeriesStroke xTickStroke = xAxisOptions.GridlineStyle.Major ?? DefaultChartGridlineStroke(major: true);
                    if (xTickStroke.Alpha > 0.001d)
                    {
                        ChartTextStyle xTickStyle = ReadSceneChartTextStyle(theme, sceneChart, xValueAxis.SceneAxis, fallbackFontSize: PptxChartMetricRules.ValueAxisFallbackFontSize, chartStyleRole: "valueAxis");
                        IReadOnlyList<double> xTickValues = GetChartAxisTickValuesCore(xExtents, xAxisOptions.Units.MajorUnit, includeEndpoints: true, GetValueAxisAutoTickTargetCount(horizontalBars: true, valueAxisLabelsVisible: IsSceneChartAxisLabelVisible(xValueAxis.SceneAxis), manualPlotLayoutApplied: false), xAxisOptions.TickPolicy, context: context);
                        double[] xTickEdges = new double[xTickValues.Count];
                        for (int xTickIndex = 0; xTickIndex < xTickValues.Count; xTickIndex++)
                        {
                            xTickEdges[xTickIndex] = ChartValueToPlotCoordinate(xExtents, xTickValues[xTickIndex], plotBox.X, plotBox.Width, xAxisOptions.Reversed);
                        }

                        SetChartStroke(graphics, xTickStroke);
                        double axisY = ChartValueToPlotCoordinate(yExtents, yAxisOptions.CrossingValue, plotBox.Y, plotBox.Height, yAxisOptions.Reversed);
                        StrokeMajorTickSegments(graphics, xTickEdges, axisY, verticalSegments: true, outwardIsLowSide: !xPlacement.AxisHighSide, xTickMark, xTickStyle.FontSize * PptxChartMetricRules.ChartAxisMajorTickLengthFactor);
                    }
                }

                PptxSceneChartAxisTickMark yTickMark = ReadSceneChartAxisMajorTickMark(yValueAxis.SceneAxis);
                if (yTickMark != PptxSceneChartAxisTickMark.None)
                {
                    ChartSeriesStroke yTickStroke = yAxisOptions.GridlineStyle.Major ?? DefaultChartGridlineStroke(major: true);
                    if (yTickStroke.Alpha > 0.001d)
                    {
                        ChartTextStyle yTickStyle = ReadSceneChartTextStyle(theme, sceneChart, yValueAxis.SceneAxis, fallbackFontSize: PptxChartMetricRules.ValueAxisFallbackFontSize, chartStyleRole: "valueAxis");
                        IReadOnlyList<double> yTickValues = GetChartAxisTickValuesCore(yExtents, yAxisOptions.Units.MajorUnit, includeEndpoints: true, GetValueAxisAutoTickTargetCount(horizontalBars: false, valueAxisLabelsVisible: IsSceneChartAxisLabelVisible(yValueAxis.SceneAxis), manualPlotLayoutApplied: false), yAxisOptions.TickPolicy, context: context);
                        double[] yTickEdges = new double[yTickValues.Count];
                        for (int yTickIndex = 0; yTickIndex < yTickValues.Count; yTickIndex++)
                        {
                            yTickEdges[yTickIndex] = ChartValueToPlotCoordinate(yExtents, yTickValues[yTickIndex], plotBox.Y, plotBox.Height, yAxisOptions.Reversed);
                        }

                        SetChartStroke(graphics, yTickStroke);
                        double axisX = ChartValueToPlotCoordinate(xExtents, xAxisOptions.CrossingValue, plotBox.X, plotBox.Width, xAxisOptions.Reversed);
                        StrokeMajorTickSegments(graphics, yTickEdges, axisX, verticalSegments: false, outwardIsLowSide: !yPlacement.AxisHighSide, yTickMark, yTickStyle.FontSize * PptxChartMetricRules.ChartAxisMajorTickLengthFactor);
                    }
                }
    }

    private static async ValueTask<bool> TryRenderBubbleChartKindAsync(
        PdfGraphicsBuilder graphics,
        PptxDocument document,
        PptxTheme theme,
        PptxColorMap colorMap,
        ChartColorPalette chartPalette,
        ShapeBounds bounds,
        PptxSceneChart sceneChart,
        ChartWorkbookData? workbook,
        List<PdfFontResource> fonts,
        PresentationFontResolver fontResolver,
        bool plotVisibleOnly,
        PptxRenderContext context,
        List<PdfLinkAnnotation> linkAnnotations,
        HashSet<string> reportedHyperlinkIds)
    {
        PptxSceneChartPlot? bubblePlot = ReadFirstSceneChartPlot(sceneChart, PptxSceneChartPlotKind.Bubble);
        if (bubblePlot is not null)
        {
            IReadOnlyList<ScatterSeries> bubbleSeries = ReadSceneScatterSeries(bubblePlot, readBubbleSize: true, workbook: workbook, plotVisibleOnly: plotVisibleOnly);
            if (bubbleSeries.Count != 0)
            {
                IReadOnlyList<ChartSeriesFill?> seriesFills = ReadSceneSeriesFills(bubblePlot);
                IReadOnlyList<ChartSeriesStroke?> seriesStrokes = ReadSceneSeriesStrokes(bubblePlot, null);
                ChartLayout chartLayout = GetBubbleChartLayout(document, bounds, sceneChart);
                chartLayout = await PrepareDefaultAxisTitleBandsAsync(chartLayout, theme, sceneChart, fontResolver).ConfigureAwait(false);
                RenderChartAreaStyle(graphics, document, bounds, sceneChart);
                IReadOnlyList<ChartAxisSource> valueAxes = ReadChartValueAxesForPlot(sceneChart, bubblePlot);
                ChartAxisSource xValueAxis = valueAxes.Count > 0 ? valueAxes[0] : default;
                ChartAxisSource yValueAxis = valueAxes.Count > 1 ? valueAxes[1] : xValueAxis;
                var measured = MeasureScatterChartExtents(bubbleSeries, null, null, context.CancellationToken);
                var (xExtents, xAxisOptions) = ReadChartPointValueAxisScale( xValueAxis, measured.DataX, measured.PathX, bubble: true, horizontal: true);
                var (yExtents, yAxisOptions) = ReadChartPointValueAxisScale( yValueAxis, measured.DataY, measured.PathY, bubble: true, horizontal: false);
                IReadOnlyList<ChartLegendEntry> legendEntries = BuildFillLegendEntries(theme, colorMap, chartPalette, bubblePlot,
                    seriesFills, seriesStrokes, paletteOffset: 0, workbook: workbook);
                ChartBubbleSizing? bubbleSizing = null;
                ChartLegendBox? preparedLegend = null;
                ChartBubbleGeometry? prepared = await TryPrepareBubbleGeometryAsync(theme, sceneChart, chartLayout, bubblePlot, bubbleSeries,
                    legendEntries, xValueAxis, yValueAxis, measured.DataX, measured.DataY, fontResolver, context: context).ConfigureAwait(false);
                if (prepared is not null)
                {
                    chartLayout = prepared.Layout;
                    (xExtents, yExtents, xAxisOptions, yAxisOptions) = (prepared.X, prepared.Y, prepared.XOptions, prepared.YOptions);
                    bubbleSizing = prepared.Sizing;
                    preparedLegend = prepared.LegendBox;
                    legendEntries = legendEntries.Select(entry => entry with
                    {
                        Marker = new ChartMarkerStyle(PptxSceneChartMarkerSymbol.Circle, "circle", null, 0d, entry.Fill, entry.Stroke, true)
                    }).ToArray();
                }
                ChartPlotBox plotBox = chartLayout.PlotBox;
                ChartAxisPlacement xPlacement = prepared?.XPlacement ?? ResolvePointChartAxisPlacement(xValueAxis, yExtents, yAxisOptions.Reversed);
                ChartAxisPlacement yPlacement = prepared?.YPlacement ?? ResolvePointChartAxisPlacement(yValueAxis, xExtents, xAxisOptions.Reversed, horizontal: false);
                xAxisOptions = xAxisOptions with { CrossingValue = yPlacement.CrossingValue };
                yAxisOptions = yAxisOptions with { CrossingValue = xPlacement.CrossingValue };
                DrawHorizontalChartGridlines(graphics, plotBox.X, plotBox.Y, plotBox.Width, plotBox.Height, yExtents, yAxisOptions.Units, yAxisOptions.CrossingValue, yAxisOptions.Reversed, major: true, yAxisOptions.GridlineStyle.Major, hasMajorGridlineElement: true, yAxisOptions.TickPolicy, context: context);
                double maxBubbleSize = bubbleSizing is null
                    ? Math.Max(1d, bubbleSeries.SelectMany(item => item.Points).Max(point => point.Size))
                    : 1d;
                RenderScatterChart(graphics, theme, colorMap, chartPalette, plotBox, bubbleSeries, connectLines: false,
                    bubble: true, seriesFills, seriesStrokes, [], [], [], xExtents, yExtents, xAxisOptions, yAxisOptions,
                    xValueAxis, yValueAxis, context.CancellationToken, bubbleSizing: bubbleSizing, maxBubbleSize: maxBubbleSize);
                await RenderScatterDataLabelsAsync(
                    theme,
                    colorMap,
                    graphics,
                    plotBox,
                    bubbleSeries,
                    bubble: true,
                    xExtents,
                    yExtents,
                    xAxisOptions.Reversed,
                    yAxisOptions.Reversed,
                    seriesFills,
                    ReadSceneDataLabelOptions(sceneChart, bubblePlot),
                    ReadSceneSeriesDataLabelOptions(sceneChart, bubblePlot),
                    ReadSharedChartSeriesNames(bubblePlot, workbook), fontResolver, fonts, context, sceneChart, linkAnnotations, reportedHyperlinkIds,
                    bubbleSizing: bubbleSizing, maxBubbleSize: maxBubbleSize).ConfigureAwait(false);
                await RenderChartValueAxisLabelsAsync(theme, graphics, plotBox, sceneChart, xValueAxis.SceneAxis, xExtents, xAxisOptions.Units, xAxisOptions.Reversed, horizontalBars: true, rightSide: false, axisSideSlot: 0, manualPlotLayoutApplied: false, useTextSizedWidth: false, defaultNumberFormat: null, fontResolver: fontResolver, chartFonts: fonts, tickPolicy: xAxisOptions.TickPolicy, placement: xPlacement, context: context).ConfigureAwait(false);
                await RenderChartValueAxisLabelsAsync(theme, graphics, plotBox, sceneChart, yValueAxis.SceneAxis, yExtents, yAxisOptions.Units, yAxisOptions.Reversed, horizontalBars: false, rightSide: false, axisSideSlot: 0, manualPlotLayoutApplied: false, useTextSizedWidth: false, defaultNumberFormat: null, fontResolver: fontResolver, chartFonts: fonts, tickPolicy: yAxisOptions.TickPolicy, placement: yPlacement, context: context).ConfigureAwait(false);
                await RenderDefaultChartAxisTitlesAsync(theme, graphics, chartLayout, sceneChart, fontResolver, fonts, context, linkAnnotations, reportedHyperlinkIds).ConfigureAwait(false);
                RenderScatterBubbleMajorTicks(graphics, theme, sceneChart, plotBox, xValueAxis, yValueAxis, xExtents, yExtents, xAxisOptions, yAxisOptions, xPlacement, yPlacement, context: context);
                await RenderChartLegendAsync(graphics, chartLayout.Frame, plotBox, legendEntries, chartLayout.Legend,
                    ReadSceneChartLegendTextStyle(theme, sceneChart), fontResolver,
                    ChartLegendPlacement.BubbleTitleRightLegend, chartFonts: fonts, preparedBox: preparedLegend).ConfigureAwait(false);
                return true;
            }
        }
        return false;
    }
}
