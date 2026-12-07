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
    private static async ValueTask<bool> TryRenderBarChartKindAsync(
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
        IReadOnlyList<PptxSceneChartPlot> barPlots = ReadSceneChartPlots(sceneChart, PptxSceneChartPlotKind.Bar);
        if (barPlots.FirstOrDefault() is { } barPlot)
        {
            IReadOnlyList<ChartIndexedNumberVector> barSeriesVectors = ReadSharedChartSeriesVectors(barPlot, workbook, plotVisibleOnly);
            int barSeriesCount = CountRenderableSeries(barSeriesVectors);
            if (barSeriesCount != 0)
            {
                ChartBarPlotOptions barOptions = ReadSceneChartBarOptions(barPlot, PptxSceneChartGrouping.Clustered);
                ChartColorPalette barPalette = WithSourceSeries(chartPalette, barPlot);
                bool horizontalBars = barOptions.BarDirection == PptxSceneChartBarDirection.Bar;
                IReadOnlyList<ChartSeriesFill?> seriesFills = ReadSceneSeriesFills(barPlot);
                ChartAxesStyle axesStyle = ReadSceneChartAxesStyle(sceneChart, barPlot);
                ChartShapeStyle plotAreaStyle = ToChartShapeStyle(sceneChart.PlotAreaStyle);
                IReadOnlyList<ChartAxisSource> valueAxes = ReadChartValueAxesForPlot(sceneChart, barPlot);
                ChartAxisSource valueAxisSource = valueAxes.FirstOrDefault();
                PptxSceneChartAxis? valueSceneAxis = valueAxisSource.SceneAxis;
                bool percentStacked = IsPercentStackedChartGrouping(barOptions.Grouping);
                bool sharedValueAxis = HasSharedCartesianChartValueAxis(sceneChart, valueSceneAxis);
                ChartValueExtents primaryDataExtents = GetSharedBarChartValueExtents(
                    barPlot, barOptions.Grouping, workbook, plotVisibleOnly, barSeriesVectors);
                ChartValueExtents dataExtents = sharedValueAxis
                    ? GetSharedCartesianChartValueExtents(sceneChart, barPlot, primaryDataExtents,
                        workbook, plotVisibleOnly, context.CancellationToken)
                    : primaryDataExtents;
                ChartAxisSource categoryAxis = ReadChartCategoryAxisForPlot(sceneChart, barPlot);
                ChartValueExtents? nearPositiveData = dataExtents is { Min: 0d, Max: > 0d } && categoryAxis.SceneAxis?.CrossesAt is null &&
                    barPlot.AxisIds.Count != 0 && valueAxes.Count == 1 &&
                    CanUseAutomaticColumnScale(sceneChart, valueSceneAxis, allowDefaultOrientation: true)
                    ? ReadNearPositiveChartData(barSeriesVectors, context.CancellationToken) : null;
                var nearPositiveScale = ResolveNearPositiveChartScale(nearPositiveData, valueSceneAxis, PptxChartMetricRules.AxisNiceTickTargetCount);
                ChartValueExtents valueExtents = nearPositiveScale?.Extents ?? ReadCartesianChartValueAxisExtents(sceneChart, valueSceneAxis, dataExtents, percentStacked, ResolveBarValueAxisHeadroom(horizontalBars, percentStacked), PptxChartMetricRules.AxisNiceNearMaximumHeadroomRatio);
                ChartValueAxisRenderOptions valueAxisOptions = ReadSceneChartValueAxisRenderOptions(valueSceneAxis, valueExtents, percentStacked);
                valueAxisOptions = valueAxisOptions with
                {
                    Units = nearPositiveScale?.Units ?? valueAxisOptions.Units,
                    TickPolicy = ReadCartesianChartAxisTickPolicy(sceneChart, valueSceneAxis, valueExtents, percentStacked)
                };
                bool ownsClusteredCategories = barOptions.Grouping == PptxSceneChartGrouping.Clustered &&
                    CanOwnClusteredBarCategoryPlacement(sceneChart, categoryAxis, valueAxisSource);
                bool categoryAxisReversed = ReadSceneValueAxisReversed(categoryAxis.SceneAxis);
                bool sharedCategoryAxisReversed = sharedValueAxis && categoryAxisReversed;
                barOptions = barOptions with
                {
                    // A visible reciprocal category axis orders its own columns even
                    // when another plot has a separate category/value pair.
                    CategoryAxisReversed = categoryAxisReversed && barOptions.Grouping == PptxSceneChartGrouping.Clustered &&
                        (horizontalBars || ownsClusteredCategories || sharedValueAxis ||
                            categoryAxis.SceneAxis is { IsDeleted: not true } declaredCategory &&
                            valueSceneAxis is { HasLogarithmicScale: false } &&
                            ReferenceEquals(declaredCategory, ReadScenePairedCategoryAxis(sceneChart, valueSceneAxis)) &&
                            sceneChart.Plots.Any(plot => plot.Series.Count > 0 && plot.AxisIds.Count > 0 &&
                                ReadChartValueAxesForPlot(sceneChart, plot).FirstOrDefault().SceneAxis is { } otherValueAxis &&
                                !ReferenceEquals(valueSceneAxis, otherValueAxis))),
                    CategoryPointsOnTickMarks = ownsClusteredCategories &&
                        ResolveSceneCategoryAxisLabelsOnTickMarks(valueSceneAxis)
                };
                ChartAxisPlacement? resolvedCategory = horizontalBars
                    ? ReadHorizontalBarCategoryPlacement(sceneChart, categoryAxis, valueAxisSource, valueExtents, valueAxisOptions.Reversed) :
                    ReadChartAxisPlacement(categoryAxis.SceneAxis, valueExtents, valueAxisOptions.Reversed);
                if (resolvedCategory is { } resolved)
                {
                    valueAxisOptions = valueAxisOptions with { CrossingValue = resolved.CrossingValue };
                    axesStyle = horizontalBars
                        ? axesStyle with { CategoryAxisRightSide = resolved.AxisHighSide }
                        : axesStyle with { CategoryAxisTopSide = resolved.AxisHighSide };
                }
                IReadOnlyList<ChartSeriesStroke?> seriesStrokes = ReadSceneSeriesStrokes(barPlot, ChartFilledSeriesInheritedStrokeWidth);
                IReadOnlyList<IReadOnlyDictionary<int, ChartSeriesFill>> pointFills = ReadSceneSeriesPointFills(barPlot);
                IReadOnlyList<IReadOnlyDictionary<int, ChartSeriesStroke>> pointStrokes = ReadSceneSeriesPointStrokes(barPlot);
                bool categoryLegend = barSeriesVectors.Count == 1 && sceneChart.Plots.Sum(plot => plot.Series.Count) == 1 &&
                    (barOptions.VaryColors || barPlot.Series.FirstOrDefault()?.PointStyles.Any(point => point.HasShapeProperties) == true);
                // Bottom legends follow the physical order of clustered horizontal bar lanes.
                // Keep indexed entry overrides in the established display order until matched.
                bool reverseSeriesLegend = horizontalBars && sceneChart.Plots.Count == 1 &&
                    barOptions.Grouping == PptxSceneChartGrouping.Clustered && !barOptions.CategoryAxisReversed &&
                    sceneChart.Legend is { PositionKind: PptxSceneChartLegendPosition.Bottom,
                        DeletedEntryIndices: null, EntryTextPaints: null };
                var legendEntries = new List<ChartLegendEntry>(categoryLegend
                    ? BuildBarCategoryLegendEntries(theme, colorMap, barPalette, barPlot, barSeriesVectors[0], barOptions, seriesFills, seriesStrokes, pointFills, pointStrokes, workbook, plotVisibleOnly)
                    : BuildFillLegendEntries(theme, colorMap, barPalette, barPlot, seriesFills, seriesStrokes,
                        paletteOffset: 0, workbook: workbook, reverseOrder: reverseSeriesLegend));
                int? barStyleId = sceneChart.SeriesStyleId;
                int legendSeriesOffset = barSeriesCount;
                // Collect every painted plot before measuring rows. A prepared
                // legend box owns its complete entries, not a mutable prefix.
                foreach (PptxSceneChartPlot plot in barPlots.Skip(1))
                {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    int count = CountRenderableSeries(ReadSharedChartSeriesVectors(plot, workbook, plotVisibleOnly));
                    if (count == 0) continue;
                    var fills = ReadSceneSeriesFills(plot);
                    var strokes = ReadSceneSeriesStrokes(plot, ChartFilledSeriesInheritedStrokeWidth);
                    legendEntries.AddRange(BuildFillLegendEntries(theme, colorMap, WithSourceSeries(chartPalette, plot),
                        plot, fills, strokes, legendSeriesOffset, workbook));
                    legendSeriesOffset += count;
                }
                var linePlots = ReadSceneChartPlots(sceneChart, PptxSceneChartPlotKind.Line);
                PptxSceneChartAxis? chainedSecondaryAxis = null;
                bool secondaryTicksOnOuterRule = false;
                foreach (PptxSceneChartPlot plot in linePlots)
                {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    if (CountRenderableSeries(ReadSharedChartSeriesVectors(plot, workbook, plotVisibleOnly)) == 0) continue;
                    var options = ReadSceneChartLineOptions(sceneChart, plot, PptxSceneChartGrouping.Standard);
                    if (!horizontalBars && !sharedValueAxis && sceneChart.Plots.Count == 2 &&
                        barOptions.Grouping == PptxSceneChartGrouping.Clustered &&
                        options.Grouping == PptxSceneChartGrouping.Standard &&
                        !axesStyle.ValueAxisRightSide && !axesStyle.SecondaryValueAxisRightSide &&
                        axesStyle.SecondaryValueAxis is { Alpha: > 0.001d } &&
                        valueSceneAxis is { IsDeleted: not true } &&
                        ReadChartValueAxesForPlot(sceneChart, plot).FirstOrDefault().SceneAxis is
                            { IsDeleted: not true } lineAxis &&
                        ReferenceEquals(ReadSceneSecondaryValueAxisForChart(sceneChart, valueAxisSource).SceneAxis, lineAxis))
                    {
                        secondaryTicksOnOuterRule =
                            ResolveChartTickLabelPosition(valueSceneAxis.TickLabelPositionKind) == PptxSceneChartTickLabelPosition.NextTo &&
                            ResolveChartTickLabelPosition(lineAxis.TickLabelPositionKind) == PptxSceneChartTickLabelPosition.NextTo;
                        if (secondaryTicksOnOuterRule || CanChainLowValueAxisRule(valueSceneAxis, lineAxis, axesStyle))
                            chainedSecondaryAxis = lineAxis;
                    }
                    var strokes = ReadSceneSeriesStrokes(plot, ResolveLineKindInheritedStrokeWidth(barStyleId));
                    var markers = ReadSceneMarkerStyles(plot);
                    legendEntries.AddRange(BuildStrokeLegendEntries(theme, colorMap, WithSourceSeries(chartPalette, plot), plot,
                        strokes, markers, reverseOrder: options.Stacked, workbook: workbook, chartStyleId: barStyleId));
                }
                var scatterPlots = ReadSceneChartPlots(sceneChart, PptxSceneChartPlotKind.Scatter);
                PreparedScatterPlot? scatter = !horizontalBars && scatterPlots.Count == 1
                    ? PrepareScatterPlot(theme, sceneChart, scatterPlots[0], GetChartFrameBox(document, bounds),
                        workbook, plotVisibleOnly, context.CancellationToken)
                    : null;
                if (scatter is not null && !HasIndependentTopRightAxes(scatter, sceneChart)) scatter = null;
                if (scatter is not null)
                {
                    legendEntries.AddRange(BuildStrokeLegendEntries(theme, colorMap, WithSourceSeries(chartPalette, scatter.Plot), scatter.Plot,
                        scatter.Strokes, scatter.Markers, reverseOrder: false, workbook, scatter.HiddenLines));
                }
                else if (scatterPlots.Count != 0)
                {
                    EmitChartDiagnostic(context.DiagnosticSink, "PPTX_CHART_SCATTER_COMBINATION_OMITTED", OoxPdfSeverity.Warning,
                        "The mixed chart's scatter group could not be drawn with a separate top and right numeric axis pair.",
                        sceneChart.TargetPartName, context.SlideNumber, "Omitted");
                }
                ChartLegendLayout sourceLegend = !categoryLegend &&
                    ApplySeriesLegendEntryOverrides(sceneChart, legendEntries, scatter?.Plot, context.CancellationToken) && legendEntries.Count == 0
                    ? ChartLegendLayout.Hidden
                    : ReadSceneChartLegendLayout(sceneChart);
                ChartAxisTitleReserveSides axisTitles = ReadDefaultAxisTitleReserveSides(sceneChart);
                ChartAxisPlacement? numericPlacement = horizontalBars &&
                    barOptions.Grouping == PptxSceneChartGrouping.Clustered && resolvedCategory is not null &&
                    UsesAutomaticBarFrame(barOptions, sceneChart, sourceLegend) && !sceneChart.Title.Layout.HasGeometryValues &&
                    !axisTitles.HasHorizontalTitle && !axisTitles.HasVerticalTitle &&
                    valueSceneAxis is { CrossesAt: null, CrossesKind: not PptxSceneChartAxisCrosses.Unknown }
                    // Numeric X bounds do not describe this crossing: it lies on
                    // the paired ordinal Y axis. Reuse its direction and edges.
                    ? ReadChartAxisPlacement(valueAxisSource.SceneAxis, new(0d, Math.Max(1, MaxDensePointCount(barSeriesVectors))),
                        barOptions.CategoryAxisReversed)
                    : null;
                if (numericPlacement is { } numeric)
                    axesStyle = axesStyle with { ValueAxisBottomSide = !numeric.AxisHighSide };
                IReadOnlyList<ChartIndexedTextPoint?> categoryLabels = ReadSharedCategoryLabels(barPlot, workbook, plotVisibleOnly);
                ChartLayout chartLayout = (await GetBarChartLayoutAsync(document, theme, bounds, sceneChart, barPlot, barOptions, workbook, plotVisibleOnly, categoryLabels, fontResolver, resolvedCategory, sourceLegend, numericPlacement, context: context,
                    resolvedValueScale: nearPositiveScale ?? (sharedValueAxis || horizontalBars && CanOwnCartesianChartSourceRange(sceneChart, valueSceneAxis)
                        ? (valueExtents, valueAxisOptions.Units) : null)).ConfigureAwait(false));
                chartLayout = await PrepareDefaultAxisTitleBandsAsync(chartLayout, theme, sceneChart, fontResolver).ConfigureAwait(false);
                ChartTextStyle legendTextStyle = ReadSceneChartLegendTextStyle(theme, sceneChart);
                chartLayout = await AdmitAutomaticBarRightLegendAsync(chartLayout, sceneChart, legendEntries,
                    legendTextStyle, fontResolver, document.SlideWidthPoints).ConfigureAwait(false);
                ChartLegendBox? preparedLegendBox = null;
                double? measuredLegendAllocation = null;
                ChartLayout unreservedLayout = chartLayout;
                bool measuredHorizontalLegend = UsesMeasuredBarLegend(barOptions, sceneChart, chartLayout.Legend);
                bool manualPlotBottomLegend = chartLayout.ManualPlotLayoutApplied &&
                    chartLayout.Legend.PositionKind == PptxSceneChartLegendPosition.Bottom &&
                    !chartLayout.Legend.Layout.HasGeometryValues;
                // Outer captions consume their authored area, independently of
                // the legend's row container. Prepare it before plot admission
                // so a narrower data rectangle cannot truncate its names.
                bool preparesLegendRows = categoryLegend || measuredHorizontalLegend || manualPlotBottomLegend ||
                    !horizontalBars && sceneChart.PlotAreaLayout.LayoutTargetKind == PptxSceneChartManualLayoutTarget.Outer;
                bool checksOverlayFit = !preparesLegendRows && chartLayout.Legend is { Visible: true, Overlay: true } &&
                    chartLayout.Legend.PositionKind == PptxSceneChartLegendPosition.Bottom &&
                    !chartLayout.Legend.Layout.HasGeometryValues && legendEntries.All(entry => entry.Fill is not null);
                if (preparesLegendRows || checksOverlayFit)
                {
                    var prepared = (await LayoutChartLegendRowsAsync(chartLayout, legendEntries, legendTextStyle, fontResolver, context,
                        chartLayout.Frame.Width, measuredHorizontalLegend || manualPlotBottomLegend || checksOverlayFit,
                        keepFittingOverlay: checksOverlayFit).ConfigureAwait(false));
                    chartLayout = prepared.Layout;
                    preparedLegendBox = prepared.Box;
                    measuredLegendAllocation = prepared.AllocationBand;
                }
                double legendBand = unreservedLayout.PlotBox.Height - chartLayout.PlotBox.Height;
                double? scaleLegendBand = legendBand;
                if (sceneChart.PlotAreaLayout.HasGeometryValues)
                    scaleLegendBand = !chartLayout.ManualPlotLayoutApplied ? null :
                        !chartLayout.Legend.Visible || chartLayout.Legend.Overlay ? 0d : measuredLegendAllocation;
                if (await MeasureAutomaticColumnScaleAsync(theme, sceneChart, valueAxisSource, categoryAxis,
                    dataExtents, nearPositiveData, chartLayout, scaleLegendBand, fontResolver).ConfigureAwait(false) is { } scale &&
                    (scale.Extents != valueExtents || scale.Units != valueAxisOptions.Units))
                {
                    valueExtents = scale.Extents;
                    valueAxisOptions = ReadSceneChartValueAxisRenderOptions(valueSceneAxis,
                        valueExtents, percentStacked) with { Units = scale.Units };
                    resolvedCategory = ReadChartAxisPlacement(categoryAxis.SceneAxis, valueExtents, valueAxisOptions.Reversed);
                    if (resolvedCategory is { } scaledCategory)
                    {
                        valueAxisOptions = valueAxisOptions with { CrossingValue = scaledCategory.CrossingValue };
                        axesStyle = axesStyle with { CategoryAxisTopSide = scaledCategory.AxisHighSide };
                    }
                    // Bounds and units change numeric strip widths together. Reuse
                    // packed legend frames; only the dependent plot measurement reruns.
                    ChartLayout resized = await GetBarChartLayoutAsync(document, theme, bounds, sceneChart,
                        barPlot, barOptions, workbook, plotVisibleOnly, categoryLabels, fontResolver,
                        resolvedCategory, sourceLegend, numericPlacement, context, scale).ConfigureAwait(false);
                    resized = ApplyDefaultAxisTitleBands(resized, chartLayout.AxisTitleBands);
                    chartLayout = resized with
                    {
                        PlotBox = resized.PlotBox with { Y = resized.PlotBox.Y + chartLayout.PlotBox.Y - unreservedLayout.PlotBox.Y,
                            Height = resized.PlotBox.Height - legendBand },
                        PlotAreaBox = resized.PlotAreaBox with { Y = resized.PlotAreaBox.Y + chartLayout.PlotAreaBox.Y - unreservedLayout.PlotAreaBox.Y,
                            Height = Math.Max(1d, resized.PlotAreaBox.Height - legendBand) }
                    };
                }
                var categoryPlacement = resolvedCategory is { } placed ? (placed.LabelPlotRatio, placed.LabelsHighSide) :
                    ResolveChartAxisLabelPlacement(categoryAxis.SceneAxis,
                        GetChartValuePlotRatio(valueExtents, valueAxisOptions.CrossingValue ?? 0d, valueAxisOptions.Reversed), valueAxisOptions.Reversed);
                if (scatter is not null)
                {
                    var (x, y) = (scatter.X, scatter.Y);
                    chartLayout = await AdmitScatterSourcePlotAsync(theme, sceneChart, chartLayout,
                        x.Source, y.Source, x.Extents, y.Extents, x.Options, y.Options, x.Placement, y.Placement,
                        fontResolver, context, sharedPlot: true).ConfigureAwait(false);
                }
                if (!horizontalBars)
                    chartLayout = await PrepareCartesianCategoryFramesAsync(chartLayout, theme, sceneChart,
                        valueAxisSource, valueExtents, valueAxisOptions,
                        GetValueAxisAutoTickTargetCount(false, true, chartLayout.ManualPlotLayoutApplied), axesStyle.ValueAxisRightSide,
                        categoryAxis, categoryLabels, categoryPlacement.LabelPlotRatio, categoryPlacement.LabelsHighSide,
                        fontResolver, context, preparedLegendBox, percentStacked ? "0%" : null).ConfigureAwait(false);
                RenderChartAreaStyle(graphics, document, bounds, sceneChart);
                ChartPlotBox plotBox = chartLayout.PlotBox;
                // The retained single-plot bar and column references use a 1pt gray
                // axis-family stroke for legacy style 2. Explicit and style-part
                // strokes take precedence. Modern gallery roles are resolved separately.
                if (barPlots.Count == 1 && sceneChart.LegacyStyleId == 2)
                {
                    var galleryAxisDefault = new ChartSeriesStroke(new RgbColor(137, 137, 137), 1d, 1d);
                    // SecondaryValueAxis stays untouched: its null-ness gates secondary-axis
                    // emission downstream, and filling it would conjure duplicate axis lines.
                    axesStyle = axesStyle with
                    {
                        ValueAxis = axesStyle.ValueAxis ?? galleryAxisDefault,
                        CategoryAxis = axesStyle.CategoryAxis ?? galleryAxisDefault,
                    };
                    valueAxisOptions = valueAxisOptions with
                    {
                        GridlineStyle = valueAxisOptions.GridlineStyle with { Major = valueAxisOptions.GridlineStyle.Major ?? galleryAxisDefault },
                    };
                }
                bool valueAxisLabelsVisible = IsSceneChartAxisLabelVisible(valueSceneAxis);
                if (chartLayout.ManualPlotLayoutApplied)
                    chainedSecondaryAxis = null;
                ChartAxesStyle primaryAxes = chainedSecondaryAxis is null ? axesStyle : axesStyle with { SecondaryValueAxis = null };
                bool clippedNegativePercentSegment = RenderBarChart(graphics, theme, colorMap, barPalette, chartLayout.PlotAreaBox, plotBox, barSeriesVectors, horizontalBars, barOptions, seriesFills, pointFills, pointStrokes, valueAxisOptions, primaryAxes, plotAreaStyle, valueExtents, valueAxisLabelsVisible, chartLayout.ManualPlotLayoutApplied, barStyleId, resolvedCategory, context: context);
                PptxSceneChartAxis? secondaryValueSceneAxis = null;
                ChartValueExtents secondaryValueExtents = default;
                ChartValueAxisRenderOptions secondaryValueAxisOptions = default;
                // The first column plot paints the chart's shared secondary axis.
                ChartSeriesStroke? remainingSecondaryStroke = horizontalBars ? axesStyle.SecondaryValueAxis : null;
                foreach (PptxSceneChartPlot extraBarPlot in barPlots.Skip(1))
                {
                    IReadOnlyList<ChartIndexedNumberVector> extraSeriesVectors = ReadSharedChartSeriesVectors(extraBarPlot, workbook, plotVisibleOnly);
                    if (CountRenderableSeries(extraSeriesVectors) == 0)
                    {
                        continue;
                    }

                    ChartBarPlotOptions extraBarOptions = ReadSceneChartBarOptions(extraBarPlot, PptxSceneChartGrouping.Clustered);
                    ChartColorPalette extraPalette = WithSourceSeries(chartPalette, extraBarPlot);
                    bool extraHorizontalBars = extraBarOptions.BarDirection == PptxSceneChartBarDirection.Bar;
                    ChartAxisSource extraCategoryAxis = ReadChartCategoryAxisForPlot(sceneChart, extraBarPlot);
                    extraBarOptions = extraBarOptions with
                    {
                        CategoryAxisReversed = extraBarOptions.Grouping == PptxSceneChartGrouping.Clustered &&
                            (sharedCategoryAxisReversed || extraHorizontalBars && ReadSceneValueAxisReversed(extraCategoryAxis.SceneAxis))
                    };
                    ChartAxisSource extraValueAxisSource = ReadChartValueAxesForPlot(sceneChart, extraBarPlot).FirstOrDefault();
                    PptxSceneChartAxis? extraValueSceneAxis = extraValueAxisSource.SceneAxis;
                    bool extraPercentStacked = IsPercentStackedChartGrouping(extraBarOptions.Grouping);
                    ChartValueExtents extraValueExtents = sharedValueAxis ? valueExtents : ReadPercentStackedAwareValueAxisExtents(
                        extraValueSceneAxis,
                        GetSharedBarChartValueExtents(extraBarPlot, extraBarOptions.Grouping, workbook, plotVisibleOnly, extraSeriesVectors),
                        extraPercentStacked, ResolveBarValueAxisHeadroom(extraHorizontalBars, extraPercentStacked),
                        PptxChartMetricRules.AxisNiceNearMaximumHeadroomRatio);
                    ChartValueAxisRenderOptions extraValueAxisOptions = ReadSceneChartValueAxisRenderOptions(extraValueSceneAxis, extraValueExtents, extraPercentStacked);
                    IReadOnlyList<ChartSeriesFill?> extraSeriesFills = ReadSceneSeriesFills(extraBarPlot);
                    IReadOnlyList<IReadOnlyDictionary<int, ChartSeriesFill>> extraPointFills = ReadSceneSeriesPointFills(extraBarPlot);
                    IReadOnlyList<IReadOnlyDictionary<int, ChartSeriesStroke>> extraPointStrokes = ReadSceneSeriesPointStrokes(extraBarPlot);
                    if (!extraHorizontalBars && secondaryValueSceneAxis is null &&
                        !IsSameChartAxis(valueAxisSource, extraValueAxisSource) &&
                        IsSceneVisibleValueAxis(extraValueSceneAxis))
                    {
                        secondaryValueSceneAxis = extraValueSceneAxis;
                        secondaryValueExtents = extraValueExtents;
                        secondaryValueAxisOptions = extraValueAxisOptions;
                    }

                    clippedNegativePercentSegment |= RenderBarChart(
                        graphics,
                        theme,
                        colorMap,
                        extraPalette,
                        chartLayout.PlotAreaBox,
                        plotBox,
                        extraSeriesVectors,
                        extraHorizontalBars,
                        extraBarOptions,
                        extraSeriesFills,
                        extraPointFills,
                        extraPointStrokes,
                        extraValueAxisOptions with { MajorGridlines = false, MinorGridlines = false, GridlineStyle = ChartGridlineStyle.Empty },
                        axesStyle with { ValueAxisVisible = false, CategoryAxisVisible = false, SecondaryValueAxis = remainingSecondaryStroke },
                        ChartShapeStyle.Empty,
                        extraValueExtents,
                        valueAxisLabelsVisible: false,
                        manualPlotLayoutApplied: chartLayout.ManualPlotLayoutApplied,
                        barStyleId, categoryPlacement: sharedValueAxis && extraHorizontalBars ? resolvedCategory : null, context: context);
                    if (!extraHorizontalBars)
                    {
                        remainingSecondaryStroke = null;
                    }

                    await RenderBarDataLabelsAsync(
                        theme,
                        colorMap,
                        graphics,
                        chartLayout.Frame,
                        plotBox,
                        extraSeriesVectors,
                        extraPalette,
                        extraValueExtents,
                        extraBarOptions,
                        extraValueAxisOptions,
                        extraSeriesFills,
                        extraPointFills,
                        ReadSceneDataLabelOptions(sceneChart, extraBarPlot),
                        ReadSceneSeriesDataLabelOptions(sceneChart, extraBarPlot),
                        ReadSceneCategoryLabelVector(extraBarPlot, workbook, plotVisibleOnly),
                        ReadSharedChartSeriesNames(extraBarPlot, workbook), fontResolver, fonts, context, sceneChart, linkAnnotations, reportedHyperlinkIds,
                        categoryPlacement: sharedValueAxis && extraHorizontalBars ? resolvedCategory : null).ConfigureAwait(false);
                }

                if (clippedNegativePercentSegment)
                {
                    EmitChartDiagnostic(context.DiagnosticSink, "PPTX_CHART_PERCENT_STACK_CLIPPED", OoxPdfSeverity.Warning,
                        "The value axis excluded negative segments of a 100% stacked bar or column chart.",
                        sceneChart.TargetPartName, context.SlideNumber, "Clipped");
                }

                foreach (PptxSceneChartPlot linePlot in linePlots)
                {
                    IReadOnlyList<ChartIndexedNumberVector> lineSeriesVectors = ReadSharedChartSeriesVectors(linePlot, workbook, plotVisibleOnly);
                    if (CountRenderableSeries(lineSeriesVectors) == 0)
                    {
                        continue;
                    }

                    ChartAxisSource lineValueAxisSource = ReadChartValueAxesForPlot(sceneChart, linePlot).FirstOrDefault();
                    PptxSceneChartAxis? lineValueSceneAxis = lineValueAxisSource.SceneAxis;
                    ChartLinePlotOptions lineOptions = ReadSceneChartLineOptions(sceneChart, linePlot, PptxSceneChartGrouping.Standard);
                    ChartColorPalette linePalette = WithSourceSeries(chartPalette, linePlot);
                    ChartValueExtents lineValueExtents = sharedValueAxis ? valueExtents : ReadPercentStackedAwareValueAxisExtents(
                        lineValueSceneAxis, GetSharedLineChartValueExtents(
                            linePlot, lineOptions.Stacked, lineOptions.PercentStacked, workbook, plotVisibleOnly, lineSeriesVectors),
                        lineOptions.PercentStacked, useNearMaximumHeadroom: !lineOptions.PercentStacked,
                        nearMaximumHeadroomRatio: PptxChartMetricRules.AxisNiceNearMaximumHeadroomRatio);
                    ChartValueAxisRenderOptions lineValueAxisOptions = ReadSceneChartValueAxisRenderOptions(lineValueSceneAxis, lineValueExtents, lineOptions.PercentStacked);
                    IReadOnlyList<ChartSeriesStroke?> lineSeriesStrokes = ReadSceneSeriesStrokes(linePlot, ResolveLineKindInheritedStrokeWidth(barStyleId));
                    IReadOnlyList<ChartMarkerStyle> lineMarkerStyles = ReadSceneMarkerStyles(linePlot);
                    if (secondaryValueSceneAxis is null && !IsSameChartAxis(valueAxisSource, lineValueAxisSource) &&
                        IsSceneVisibleValueAxis(lineValueSceneAxis))
                    {
                        secondaryValueSceneAxis = lineValueSceneAxis;
                        secondaryValueExtents = lineValueExtents;
                        secondaryValueAxisOptions = lineValueAxisOptions;
                    }

                    // Keep the independently qualified composed-chart defaults while
                    // sharing the painter's resolved appearance contract.
                    IReadOnlyList<ChartLineAppearance> lineAppearance = ReadLineSeriesAppearance(
                        linePlot.Series, lineOptions,
                        theme, colorMap, linePalette, barStyleId, themeWidth: null,
                        pointColors: false, context.CancellationToken);
                    Func<int, int, ChartLineAppearance>? linePointAppearance = ReadLinePointAppearance(
                        theme, colorMap, linePalette, lineSeriesVectors, varyPointColors: false, linePlot.Series,
                        lineAppearance, barStyleId, themeWidth: null, context.CancellationToken);
                    // Composed line points and their labels share the column centers.
                    const bool linePointsOnTickMarks = false;
                    // PowerPoint curves the default line in this built-in combination.
                    // Resolve the curve separately so it keeps the composed stroke and markers.
                    bool smoothByDefault = barStyleId is 2 or 102 &&
                        !horizontalBars && barOptions.Grouping == PptxSceneChartGrouping.Clustered &&
                        lineOptions.Grouping == PptxSceneChartGrouping.Standard && sceneChart.Plots.Count == 2 &&
                        PptxSceneBuilder.ReadOptionalChartBoolean(linePlot.Source, "smooth") is null;
                    RenderLineChart(
                        graphics,
                        chartLayout.PlotAreaBox,
                        plotBox,
                        lineSeriesVectors,
                        lineOptions,
                        lineAppearance,
                        lineValueAxisOptions with { MajorGridlines = false, MinorGridlines = false, GridlineStyle = ChartGridlineStyle.Empty },
                        axesStyle with { ValueAxisVisible = false, CategoryAxisVisible = false },
                        ChartShapeStyle.Empty,
                        lineValueExtents,
                        linePointsOnTickMarks,
                        ReadSceneChartTextStyle(theme, sceneChart, categoryAxis.SceneAxis, fallbackFontSize: PptxChartMetricRules.CategoryAxisFallbackFontSize, chartStyleRole: "categoryAxis").FontSize, barStyleId,
                        pointAppearance: linePointAppearance, categoryAxisReversed: sharedCategoryAxisReversed,
                        smoothByDefault: smoothByDefault, context: context);
                    await RenderCategoryPointDataLabelsAsync(
                        theme,
                        colorMap,
                        linePalette,
                        graphics,
                        chartLayout.Frame,
                        plotBox,
                        lineSeriesVectors,
                        lineValueExtents,
                        lineValueAxisOptions.Reversed,
                        linePointsOnTickMarks,
                        lineSeriesStrokes,
                        lineMarkerStyles,
                        ReadSceneDataLabelOptions(sceneChart, linePlot),
                        ReadSceneSeriesDataLabelOptions(sceneChart, linePlot),
                        ReadSceneCategoryLabelVector(linePlot, workbook, plotVisibleOnly),
                        ReadSharedChartSeriesNames(linePlot, workbook), fontResolver, fonts, context, sceneChart, linkAnnotations, reportedHyperlinkIds,
                        categoryAxisReversed: sharedCategoryAxisReversed, chartRootFontSize: sceneChart.TextStyle.FontSize, keySeries: linePlot.Series).ConfigureAwait(false);
                }

                if (scatter is not null)
                {
                    await RenderScatterPlotAsync(graphics, theme, colorMap, WithSourceSeries(chartPalette, scatter.Plot),
                        sceneChart, plotBox, scatter, workbook, fontResolver, fonts, context, linkAnnotations,
                        reportedHyperlinkIds).ConfigureAwait(false);
                    var (x, y) = (scatter.X, scatter.Y);
                    RenderScatterBubbleMajorTicks(graphics, theme, sceneChart, plotBox, x.Source, y.Source,
                        x.Extents, y.Extents, x.Options, y.Options, x.Placement, y.Placement, context);
                }

                if (axesStyle.CategoryAxisVisible && IsSceneChartAxisLabelVisible(categoryAxis.SceneAxis))
                {
                    double? categoryLabelCoordinate = horizontalBars
                        ? resolvedCategory is { } horizontalPlacement ? plotBox.X + plotBox.Width * horizontalPlacement.LabelPlotRatio : null
                        : plotBox.Y + plotBox.Height * categoryPlacement.LabelPlotRatio;
                    await RenderChartCategoryLabelsAsync(theme, graphics, chartLayout.Frame, plotBox, sceneChart, categoryAxis.SceneAxis, categoryLabels, horizontalBars, categoryLabelCoordinate, categoryLabelsOnTickMarks: horizontalBars
                        ? barOptions.CategoryPointsOnTickMarks : ResolveSceneCategoryAxisLabelsOnTickMarks(valueSceneAxis), labelsHighSide: (!horizontalBars || resolvedCategory is not null) && categoryPlacement.LabelsHighSide, fontResolver: fontResolver, chartFonts: fonts, categoryLabelOffsetAdjustment: chartLayout.CategoryLabelOffsetAdjustment, prepared: chartLayout.CategoryLabels, categoryAxisReversed: barOptions.CategoryAxisReversed).ConfigureAwait(false);
                }

                if (axesStyle.ValueAxisVisible)
                {
                    bool sameSideSecondaryValueAxis = !horizontalBars &&
                        secondaryValueSceneAxis is not null &&
                        IsSceneChartAxisLabelVisible(secondaryValueSceneAxis) &&
                        GetValueAxisSideSlot(sceneChart,
                            valueSceneAxis,
                            secondaryValueSceneAxis,
                            defaultPrimaryRightSide: axesStyle.ValueAxisRightSide,
                            defaultSecondaryRightSide: axesStyle.SecondaryValueAxisRightSide) > 0;
                    if (valueAxisLabelsVisible)
                    {
                        await RenderChartValueAxisLabelsAsync(theme, graphics, plotBox, sceneChart, valueSceneAxis, valueExtents, valueAxisOptions.Units, valueAxisOptions.Reversed, horizontalBars, rightSide: axesStyle.ValueAxisRightSide, axisSideSlot: 0, manualPlotLayoutApplied: chartLayout.ManualPlotLayoutApplied, useTextSizedWidth: sameSideSecondaryValueAxis, defaultNumberFormat: percentStacked ? "0%" : null, fontResolver: fontResolver, chartFonts: fonts, tickPolicy: valueAxisOptions.TickPolicy, placement: numericPlacement, context: context).ConfigureAwait(false);
                    }

                    if (!horizontalBars)
                    {
                        bool labelsUseMeasuredStrip = sameSideSecondaryValueAxis &&
                            !ResolveSceneValueAxisLabelsRightSide(sceneChart, secondaryValueSceneAxis, axesStyle.SecondaryValueAxisRightSide);
                        bool ownsOuterRule = chainedSecondaryAxis is not null &&
                            ReferenceEquals(chainedSecondaryAxis, secondaryValueSceneAxis) &&
                            (labelsUseMeasuredStrip || !secondaryTicksOnOuterRule);
                        double? secondaryInkAnchor = null;
                        if (valueAxisLabelsVisible && (ownsOuterRule || labelsUseMeasuredStrip))
                        {
                            ChartValueAxisStripMeasure primaryStrip = await MeasureVerticalValueAxisLabelStripAsync(theme,
                                sceneChart, valueSceneAxis, valueExtents, valueAxisOptions.Units,
                                defaultNumberFormat: percentStacked ? "0%" : null, fontResolver: fontResolver,
                                context: context).ConfigureAwait(false);
                            secondaryInkAnchor = plotBox.X - primaryStrip.SideGap - primaryStrip.MaxLabelWidth;
                            if (ownsOuterRule && axesStyle.SecondaryValueAxis is { } secondaryStroke)
                            {
                                // The outer rule follows the measured primary caption strip.
                                double axisX = secondaryInkAnchor.Value - PptxChartMetricRules.BarDualValueAxisInterAxisGap;
                                graphics.SaveState();
                                SetChartStroke(graphics, secondaryStroke);
                                if (secondaryStroke.Alpha < 1d)
                                    graphics.SetAlpha(1d, secondaryStroke.Alpha);
                                graphics.StrokeLine(axisX, plotBox.Y, axisX, plotBox.Y + plotBox.Height);
                                if (secondaryTicksOnOuterRule)
                                    DrawVerticalChartValueAxisMajorTicks(graphics, theme, sceneChart, secondaryValueSceneAxis,
                                        plotBox, secondaryValueExtents, secondaryValueAxisOptions,
                                        axesStyle with { ValueAxis = secondaryStroke, ValueAxisRightSide = false }, context, axisX);
                                graphics.RestoreState();
                            }
                        }
                        if (secondaryValueSceneAxis is not null && IsSceneChartAxisLabelVisible(secondaryValueSceneAxis))
                        {
                            bool secondaryValueAxisRightSide = axesStyle.SecondaryValueAxisRightSide;
                            int sideSlot = GetValueAxisSideSlot(sceneChart, valueSceneAxis, secondaryValueSceneAxis,
                                defaultPrimaryRightSide: axesStyle.ValueAxisRightSide, defaultSecondaryRightSide: secondaryValueAxisRightSide);
                            await RenderChartValueAxisLabelsAsync(theme, graphics, plotBox, sceneChart, secondaryValueSceneAxis, secondaryValueExtents, secondaryValueAxisOptions.Units, secondaryValueAxisOptions.Reversed, horizontalBars: false, rightSide: secondaryValueAxisRightSide, axisSideSlot: sideSlot, useTextSizedWidth: sideSlot > 0, manualPlotLayoutApplied: false, defaultNumberFormat: null, fontResolver: fontResolver, chartFonts: fonts, innerStripInkEdge: labelsUseMeasuredStrip ? secondaryInkAnchor : null, context: context).ConfigureAwait(false);
                        }
                        else if (scatter is null)
                        {
                            await RenderSecondaryChartValueAxisLabelsAsync(theme, graphics, plotBox, sceneChart,
                                primaryDataExtents, fontResolver, chartFonts: fonts, primarySceneAxis: valueSceneAxis,
                                context: context).ConfigureAwait(false);
                        }
                    }
                }
                else if (!horizontalBars && secondaryValueSceneAxis is not null && IsSceneChartAxisLabelVisible(secondaryValueSceneAxis))
                {
                    await RenderChartValueAxisLabelsAsync(theme, graphics, plotBox, sceneChart, secondaryValueSceneAxis, secondaryValueExtents, secondaryValueAxisOptions.Units, secondaryValueAxisOptions.Reversed, horizontalBars: false, rightSide: axesStyle.SecondaryValueAxisRightSide, axisSideSlot: 0, manualPlotLayoutApplied: false, useTextSizedWidth: false, defaultNumberFormat: null, fontResolver: fontResolver, chartFonts: fonts, context: context).ConfigureAwait(false);
                }
                // Major tick marks for vertical bars at category slots and value gridlines.
                if (!horizontalBars)
                {
                    PptxSceneChartAxisTickMark categoryTickMark = ReadSceneChartAxisMajorTickMark(categoryAxis.SceneAxis);
                    if (axesStyle.CategoryAxisVisible && categoryTickMark != PptxSceneChartAxisTickMark.None)
                    {
                        ChartSeriesStroke categoryTickStroke = axesStyle.CategoryAxis ?? ChartAxisDefaultStroke;
                        if (categoryTickStroke.Alpha > 0.001d)
                        {
                            ChartTextStyle categoryTickStyle = ReadSceneChartTextStyle(theme, sceneChart, categoryAxis.SceneAxis, fallbackFontSize: PptxChartMetricRules.CategoryAxisFallbackFontSize, chartStyleRole: "categoryAxis");
                            int tickCategoryCount = Math.Max(1, MaxDensePointCount(barSeriesVectors));
                            double categoryAxisY = ChartValueToPlotCoordinate(valueExtents, valueAxisOptions.CrossingValue, plotBox.Y, plotBox.Height, valueAxisOptions.Reversed);
                            SetChartStroke(graphics, categoryTickStroke);
                            DrawCartesianChartCategoryAxisMajorTicks(graphics, plotBox.X, plotBox.Width,
                                tickCategoryCount, categoryAxisY, categoryTickMark, categoryTickStyle.FontSize,
                                barOptions.CategoryPointsOnTickMarks, axesStyle.CategoryAxisTopSide);
                        }
                    }

                    DrawVerticalChartValueAxisMajorTicks(graphics, theme, sceneChart, valueSceneAxis,
                        plotBox, valueExtents, valueAxisOptions, axesStyle, context);
                }
                // Major tick marks for horizontal bars (Office honors out/in/cross at value
                // gridlines and category slot boundaries; lengths share the 0.315fs law).
                if (horizontalBars)
                {
                    PptxSceneChartAxisTickMark horizontalValueTickMark = ReadSceneChartAxisMajorTickMark(valueSceneAxis);
                    if (axesStyle.CategoryAxisVisible && horizontalValueTickMark != PptxSceneChartAxisTickMark.None)
                    {
                        ChartSeriesStroke horizontalValueTickStroke = axesStyle.ValueAxis ?? ChartAxisDefaultStroke;
                        if (horizontalValueTickStroke.Alpha > 0.001d)
                        {
                            ChartTextStyle horizontalValueTickStyle = ReadSceneChartTextStyle(theme, sceneChart, valueSceneAxis, fallbackFontSize: PptxChartMetricRules.ValueAxisFallbackFontSize, chartStyleRole: "valueAxis");
                            IReadOnlyList<double> horizontalTickValues = GetChartAxisTickValuesCore(valueExtents, valueAxisOptions.Units.MajorUnit, includeEndpoints: true, GetValueAxisAutoTickTargetCount(horizontalBars: true, valueAxisLabelsVisible: valueAxisLabelsVisible, manualPlotLayoutApplied: chartLayout.ManualPlotLayoutApplied), valueAxisOptions.TickPolicy, context: context);
                            double[] horizontalTickEdges = new double[horizontalTickValues.Count];
                            for (int horizontalTickIndex = 0; horizontalTickIndex < horizontalTickValues.Count; horizontalTickIndex++)
                            {
                                horizontalTickEdges[horizontalTickIndex] = ChartValueToPlotCoordinate(valueExtents, horizontalTickValues[horizontalTickIndex], plotBox.X, plotBox.Width, valueAxisOptions.Reversed);
                            }

                            double horizontalValueAxisY = axesStyle.ValueAxisBottomSide ? plotBox.Y : plotBox.Y + plotBox.Height;
                            SetChartStroke(graphics, horizontalValueTickStroke);
                            StrokeMajorTickSegments(graphics, horizontalTickEdges, horizontalValueAxisY, verticalSegments: true, outwardIsLowSide: axesStyle.ValueAxisBottomSide, horizontalValueTickMark, horizontalValueTickStyle.FontSize * PptxChartMetricRules.ChartAxisMajorTickLengthFactor);
                        }
                    }

                    PptxSceneChartAxisTickMark horizontalCategoryTickMark = ReadSceneChartAxisMajorTickMark(categoryAxis.SceneAxis);
                    if (axesStyle.ValueAxisVisible && horizontalCategoryTickMark != PptxSceneChartAxisTickMark.None)
                    {
                        ChartSeriesStroke horizontalCategoryTickStroke = axesStyle.CategoryAxis ?? ChartAxisDefaultStroke;
                        if (horizontalCategoryTickStroke.Alpha > 0.001d)
                        {
                            ChartTextStyle horizontalCategoryTickStyle = ReadSceneChartTextStyle(theme, sceneChart, categoryAxis.SceneAxis, fallbackFontSize: PptxChartMetricRules.CategoryAxisFallbackFontSize, chartStyleRole: "categoryAxis");
                            int horizontalCategoryCount = Math.Max(1, MaxDensePointCount(barSeriesVectors));
                            double horizontalSlotHeight = barOptions.CategoryPitch(plotBox.Height, horizontalCategoryCount);
                            double[] horizontalCategoryEdges = new double[Math.Max(2, barOptions.CategoryPointsOnTickMarks
                                ? horizontalCategoryCount : horizontalCategoryCount + 1)];
                            for (int horizontalCategoryIndex = 0; horizontalCategoryIndex < horizontalCategoryEdges.Length; horizontalCategoryIndex++)
                            {
                                horizontalCategoryEdges[horizontalCategoryIndex] = plotBox.Y + horizontalSlotHeight * horizontalCategoryIndex;
                            }

                            double horizontalCategoryAxisX = resolvedCategory is { } categoryTickPlacement
                                ? ChartValueToPlotCoordinate(valueExtents, categoryTickPlacement.CrossingValue, plotBox.X, plotBox.Width, valueAxisOptions.Reversed)
                                : axesStyle.CategoryAxisRightSide ? plotBox.X + plotBox.Width : plotBox.X;
                            SetChartStroke(graphics, horizontalCategoryTickStroke);
                            StrokeMajorTickSegments(graphics, horizontalCategoryEdges, horizontalCategoryAxisX, verticalSegments: false, outwardIsLowSide: !axesStyle.CategoryAxisRightSide, horizontalCategoryTickMark, horizontalCategoryTickStyle.FontSize * PptxChartMetricRules.ChartAxisMajorTickLengthFactor);
                        }
                    }
                }
                await RenderDefaultChartAxisTitlesAsync(theme, graphics, chartLayout, sceneChart, fontResolver, fonts, context, linkAnnotations, reportedHyperlinkIds).ConfigureAwait(false);
                await RenderChartLegendAsync(graphics, chartLayout.Frame, plotBox, legendEntries, chartLayout.Legend, legendTextStyle, fontResolver, ChartLegendPlacement.Default, chartFonts: fonts, preparedBox: preparedLegendBox).ConfigureAwait(false);
                await RenderBarDataLabelsAsync(
                    theme,
                    colorMap,
                    graphics,
                    chartLayout.Frame,
                    plotBox,
                    barSeriesVectors,
                    barPalette,
                    valueExtents,
                    barOptions,
                    valueAxisOptions,
                    seriesFills,
                    pointFills,
                    ReadSceneDataLabelOptions(sceneChart, barPlot),
                    ReadSceneSeriesDataLabelOptions(sceneChart, barPlot),
                    ReadSceneCategoryLabelVector(barPlot, workbook, plotVisibleOnly),
                    ReadSharedChartSeriesNames(barPlot, workbook), fontResolver, fonts, context, sceneChart, linkAnnotations, reportedHyperlinkIds, categoryPlacement: resolvedCategory).ConfigureAwait(false);
                return true;
            }
        }
        return false;
    }

    private static bool CanChainLowValueAxisRule(PptxSceneChartAxis primary, PptxSceneChartAxis secondary, ChartAxesStyle axes) =>
        primary.TickLabelPositionKind == PptxSceneChartTickLabelPosition.Low &&
        secondary.TickLabelPositionKind is PptxSceneChartTickLabelPosition.Low or PptxSceneChartTickLabelPosition.None &&
        IsOrdinaryLeftAxis(primary) && IsOrdinaryLeftAxis(secondary) &&
        axes.ValueAxis is { Alpha: 1d, Compound: null or PptxSceneLineCompound.Single,
            DashPattern: null or { Count: 0 } } primaryStroke &&
        axes.SecondaryValueAxis is { DashPattern: null or { Count: 0 } } secondaryStroke &&
        (primaryStroke with { DashPattern = null }) == (secondaryStroke with { DashPattern = null });

    private static bool IsOrdinaryLeftAxis(PptxSceneChartAxis axis) =>
        axis is { PositionKind: PptxSceneChartAxisPosition.Left,
            CrossesKind: PptxSceneChartAxisCrosses.AutoZero, CrossesAt: null, HasLogarithmicScale: false,
            OrientationKind: PptxSceneChartAxisOrientation.MinimumMaximum, MajorTickMarkKind: PptxSceneChartAxisTickMark.Outside };
}
