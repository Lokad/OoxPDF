using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{

    private static ChartFrameBox GetChartFrameBox(PptxDocument document, ShapeBounds bounds)
    {
        double x = OoxUnits.EmuToPoints(bounds.X);
        double yTop = OoxUnits.EmuToPoints(bounds.Y);
        double width = OoxUnits.EmuToPoints(bounds.Width);
        double height = OoxUnits.EmuToPoints(bounds.Height);
        double y = document.SlideHeightPoints - yTop - height;
        return new ChartFrameBox(x, y, width, height);
    }

    private static ChartPlotBox GetDefaultChartPlotBox(ChartFrameBox frame)
    {
        return GetChartPlotBoxPreset(frame, ChartPlotBoxPreset.DefaultCartesian);
    }

    private static ChartPlotBox GetChartPlotBoxPreset(ChartFrameBox frame, ChartPlotBoxPreset preset)
    {
        ChartPlotBoxRatios ratios = preset switch
        {
            ChartPlotBoxPreset.DefaultCartesian => new ChartPlotBoxRatios(
                PptxChartMetricRules.DefaultPlotBoxXRatio,
                PptxChartMetricRules.DefaultPlotBoxYRatio,
                PptxChartMetricRules.DefaultPlotBoxWidthRatio,
                PptxChartMetricRules.DefaultPlotBoxHeightRatio),
            ChartPlotBoxPreset.BarDefault => new ChartPlotBoxRatios(
                PptxChartMetricRules.BarDefaultPlotBoxXRatio,
                PptxChartMetricRules.BarDefaultPlotBoxYRatio,
                PptxChartMetricRules.BarDefaultPlotBoxWidthRatio,
                PptxChartMetricRules.BarDefaultPlotBoxHeightRatio),
            ChartPlotBoxPreset.BarOverlayOnly => new ChartPlotBoxRatios(
                PptxChartMetricRules.BarOverlayOnlyPlotBoxXRatio,
                PptxChartMetricRules.BarOverlayOnlyPlotBoxYRatio,
                PptxChartMetricRules.BarOverlayOnlyPlotBoxWidthRatio,
                PptxChartMetricRules.BarOverlayOnlyPlotBoxHeightRatio),
            ChartPlotBoxPreset.BarNoTitleBottomLegend => new ChartPlotBoxRatios(
                PptxChartMetricRules.BarNoTitleBottomLegendPlotBoxXRatio,
                PptxChartMetricRules.BarNoTitleBottomLegendPlotBoxYRatio,
                PptxChartMetricRules.BarNoTitleBottomLegendPlotBoxWidthRatio,
                PptxChartMetricRules.BarNoTitleBottomLegendPlotBoxHeightRatio),
            ChartPlotBoxPreset.BarTitleNoLegend => new ChartPlotBoxRatios(
                PptxChartMetricRules.BarTitleNoLegendPlotBoxXRatio,
                PptxChartMetricRules.BarTitleNoLegendPlotBoxYRatio,
                PptxChartMetricRules.BarTitleNoLegendPlotBoxWidthRatio,
                PptxChartMetricRules.BarTitleNoLegendPlotBoxHeightRatio),
            ChartPlotBoxPreset.BarTitleNoLegendInsideCrossing => new ChartPlotBoxRatios(
                PptxChartMetricRules.BarTitleNoLegendInsideCrossingPlotBoxXRatio,
                PptxChartMetricRules.BarTitleNoLegendInsideCrossingPlotBoxYRatio,
                PptxChartMetricRules.BarTitleNoLegendInsideCrossingPlotBoxWidthRatio,
                PptxChartMetricRules.BarTitleNoLegendInsideCrossingPlotBoxHeightRatio),
            ChartPlotBoxPreset.HorizontalBarTitleNoLegend => new ChartPlotBoxRatios(
                PptxChartMetricRules.HorizontalBarTitleNoLegendPlotBoxXRatio,
                PptxChartMetricRules.HorizontalBarTitleNoLegendPlotBoxYRatio,
                PptxChartMetricRules.HorizontalBarTitleNoLegendPlotBoxWidthRatio,
                PptxChartMetricRules.HorizontalBarTitleNoLegendPlotBoxHeightRatio),
            ChartPlotBoxPreset.LineNoTitleRightLegend => new ChartPlotBoxRatios(
                PptxChartMetricRules.LineNoTitleRightLegendPlotBoxXRatio,
                PptxChartMetricRules.LineNoTitleRightLegendPlotBoxYRatio,
                PptxChartMetricRules.LineNoTitleRightLegendPlotBoxWidthRatio,
                PptxChartMetricRules.LineNoTitleRightLegendPlotBoxHeightRatio),
            ChartPlotBoxPreset.LineTitleRightLegend => new ChartPlotBoxRatios(
                PptxChartMetricRules.LineTitleRightLegendPlotBoxXRatio,
                PptxChartMetricRules.LineTitleRightLegendPlotBoxYRatio,
                PptxChartMetricRules.LineTitleRightLegendPlotBoxWidthRatio,
                PptxChartMetricRules.LineTitleRightLegendPlotBoxHeightRatio),
            _ => throw new ArgumentOutOfRangeException(nameof(preset), preset, null)
        };

        return GetChartPlotBox(frame, ratios);
    }

    private static ChartPlotBox GetChartPlotBox(ChartFrameBox frame, ChartPlotBoxRatios ratios)
    {
        return new ChartPlotBox(
            frame.X + frame.Width * ratios.Left,
            frame.Y + frame.Height * ratios.Top,
            frame.Width * ratios.Width,
            frame.Height * ratios.Height);
    }

    private static double MeasureDoughnutLegendContentWidth(IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style, ChartTextMeasurer textMeasurer, double textGap)
    {
        double markerWidth = style.FontSize * PptxChartMetricRules.LegendMarkerSizeFactor;
        double contentWidth = 0d;
        foreach (ChartLegendEntry entry in entries)
        {
            contentWidth = Math.Max(contentWidth, markerWidth + textGap + textMeasurer.Measure(entry.Name, style));
        }
        return contentWidth;
    }

    // Measured right-legend reserve for doughnut geometry plots: content width plus
    // the side gap plus the uniform 10pt frame tail (three Office renders agree on the
    // 117pt total to 0.4pt). The legend renderer keeps the unreduced plot box, so only
    // geometry (center/radius) moves.
    private static double ComputeDoughnutRightLegendReserve(IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style, ChartTextMeasurer textMeasurer)
    {
        double contentWidth = MeasureDoughnutLegendContentWidth(entries, style, textMeasurer, PptxChartMetricRules.LegendTextGap);
        // No minimum-width floor here (unlike legend boxes): the unexploded narrow-legend
        // probe needs content plus gaps only (Office entries at 18pt with ~10pt names give
        // a 42pt reserve, well under the 35pt box floor).
        return contentWidth + PptxChartMetricRules.LegendSideGap + PptxChartMetricRules.DoughnutRightLegendTail;
    }

    // Exploded right-legend reserve from the ring gap: Office translates the ring only while
    // the legend crowds it, keeping 86.3pt clear of the unshrunk ring right edge (narrow/mid/
    // wide/short-mid Office renders). The plot box stays full-frame; only the center moves.
    private static double ComputeExplodedDoughnutRightLegendReserve(double legendBoxLeft, double ringRightUnshrunk)
    {
        return Math.Max(0d, ringRightUnshrunk - legendBoxLeft + PptxChartMetricRules.DoughnutExplodedLegendClearance);
    }
    private static ChartLayout GetPolarChartLayout(PptxDocument document, ShapeBounds bounds, PptxSceneChart sceneChart,
        bool hasLegendEntries)
    {
        ChartFrameBox frame = GetChartFrameBox(document, bounds);
        ChartPlotBox defaultPlotBox = new(frame.X, frame.Y, frame.Width, frame.Height);
        bool manual = TryBuildManualPlotLayout(sceneChart.PlotAreaLayout, frame, defaultPlotBox, out ChartPlotLayout manualPlotLayout);
        ChartPlotBox plot = manual ? manualPlotLayout.PlotBox : defaultPlotBox;
        return new ChartLayout(frame, new ChartLayoutBox(plot.X, plot.Y, plot.Width, plot.Height), plot,
            manual, sceneChart.Title.Text, hasLegendEntries ? ReadSceneChartLegendLayout(sceneChart) : ChartLegendLayout.Hidden);
    }

    private static ChartLayout GetAutomaticPolarFrame(ChartLayout source) => source with
    {
        ManualPlotLayoutApplied = false,
        PlotBox = new(source.Frame.X, source.Frame.Y, source.Frame.Width, source.Frame.Height),
        PlotAreaBox = new(source.Frame.X, source.Frame.Y, source.Frame.Width, source.Frame.Height)
    };

    private static bool UsesAutomaticPolarFrame(ChartPolarKind kind, ChartLayout layout, PptxSceneChart chart) =>
        !layout.ManualPlotLayoutApplied && !chart.Title.Layout.HasGeometryValues &&
        !layout.Legend.Layout.HasGeometryValues &&
        (!layout.Legend.Visible || layout.Legend.Overlay || IsHorizontalLegendPosition(layout.Legend.PositionKind) ||
            kind == ChartPolarKind.Pie && layout.Legend.PositionKind is PptxSceneChartLegendPosition.Left or PptxSceneChartLegendPosition.Right);

    private static async ValueTask<(ChartLayout Layout, ChartLegendBox? LegendBox, bool FitFrame)> PreparePolarChartLayoutAsync(
        ChartPolarKind kind, ChartLayout layout, PptxTheme theme, PptxSceneChart chart, IReadOnlyList<ChartLegendEntry> entries,
        ChartTextStyle style, PresentationFontResolver resolver, PptxRenderContext context)
    {
        ChartLayout source = layout;
        bool automatic = UsesAutomaticPolarFrame(kind, layout, chart);
        // Source geometry remains the coordinate reference for authored labels.
        // The automatic placement frame owns measured title and legend space.
        if (automatic && !string.IsNullOrWhiteSpace(layout.Title) && chart.Title.Overlay != true)
        {
            var title = await MeasureChartTitleAsync(theme, chart, resolver).ConfigureAwait(false);
            double reserve = Math.Min(Math.Max(0d, layout.PlotBox.Height - 1d),
                PptxChartMetricRules.ChartContentFrameInset + 2d * PptxChartMetricRules.ChartTitleLinePadding + title.Height);
            layout = layout with
            {
                PlotBox = layout.PlotBox with { Height = layout.PlotBox.Height - reserve },
                PlotAreaBox = layout.PlotAreaBox with { Height = layout.PlotAreaBox.Height - reserve }
            };
        }
        // The supplied container owns entry wrapping even when its coordinates
        // are authored. Keep that coordinate fallback separate from row layout.
        if (!layout.Legend.Visible) return (layout, null, automatic);
        if (!IsHorizontalLegendPosition(layout.Legend.PositionKind))
        {
            if (kind != ChartPolarKind.Pie || layout.Legend.Overlay || entries.Count == 0 ||
                !UsesAutomaticPolarFrame(kind, GetAutomaticPolarFrame(source), chart))
                return (layout, null, automatic);
            var measure = new ChartTextMeasurer(resolver);
            var legend = await MeasureSideLegendFrameAsync(measure, style, entries).ConfigureAwait(false);
            double reserve = (legend?.Width ?? double.NaN) + PptxChartMetricRules.ChartContentFrameInset;
            if (!double.IsFinite(reserve) || reserve >= layout.Frame.Width - 1d)
            {
                context.DiagnosticSink?.Invoke(new OoxPdfDiagnostic("PPTX_UNSUPPORTED_CHART", OoxPdfSeverity.Warning,
                    "The side legend cannot be measured within the automatic plot frame; inherited plot placement is retained.",
                    PartName: context.SceneSlide.PartName, SlideIndex: context.SlideNumber,
                    Feature: "chart", Fallback: "Approximate"));
                return (source, null, false);
            }
            ChartLegendBox box = await PreparePieSideLegendBoxAsync(source, entries, style, measure, context).ConfigureAwait(false);
            if (!automatic) return (layout, box, false);
            double x = layout.PlotBox.X + (layout.Legend.PositionKind == PptxSceneChartLegendPosition.Left ? reserve : 0d);
            double width = layout.PlotBox.Width - reserve;
            return (layout with
            {
                PlotBox = layout.PlotBox with { X = x, Width = width },
                PlotAreaBox = layout.PlotAreaBox with { X = x, Width = width }
            }, box, true);
        }
        var prepared = await LayoutChartLegendRowsAsync(layout, entries, style, resolver, context,
            layout.Frame.Width, measuredBand: true).ConfigureAwait(false);
        return (prepared.Layout, prepared.Box, automatic);
    }

    private static async ValueTask<ChartLegendBox> PreparePieSideLegendBoxAsync(ChartLayout source,
        IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style, ChartTextMeasurer measure, PptxRenderContext context)
    {
        // A default legend belongs to the chart frame, independently of authored
        // plot geometry. Keys, text and clips consume this one final box.
        ChartLegendBox box = ResolveChartLegendBox(source.Frame, GetAutomaticPolarFrame(source).PlotBox,
            entries, source.Legend, style, measure, ChartLegendPlacement.Default);
        if (source.Legend.PositionKind == PptxSceneChartLegendPosition.Right)
            box = box with { X = box.X - PptxChartMetricRules.DoughnutRightLegendTail };
        if (style.Alpha <= 0d) return box;
        var emission = style with { FontSize = OfficePdfTextEmissionProfile.FontSize(style.FontSize) };
        double bottom = double.PositiveInfinity, top = double.NegativeInfinity;
        for (int index = 0; index < entries.Count; index++)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(entries[index].Name)) continue;
            if (await measure.TryMeasureInkBoundsAsync(entries[index].Name, emission).ConfigureAwait(false) is not { } ink)
                return box; // Unknown ink retains the existing nominal baseline.
            double baseline = box.FirstY - index * box.LineHeight;
            bottom = Math.Min(bottom, baseline + ink.Bottom);
            top = Math.Max(top, baseline + ink.Top);
        }
        if (!double.IsFinite(bottom) || !double.IsFinite(top)) return box;
        double dy = source.Frame.Y + source.Frame.Height / 2d - (bottom + top) / 2d;
        return box with { FirstY = box.FirstY + dy, ClipY = box.ClipY + dy };
    }

    private static ChartPolarLayout ResolvePieFrameLayout(ChartLayout source, ChartLayout prepared,
        PptxSceneChart chart, IReadOnlyDictionary<int, double> explosions, bool hasVisibleDataLabels, bool fitAutomaticFrame)
    {
        ChartPolarLayout result = ResolvePieOrDoughnutLayout(ChartPolarKind.Pie, source.PlotBox,
            explosions, source.Legend, hasVisibleDataLabels, hasTitle: !string.IsNullOrWhiteSpace(chart.Title.Text));
        if (source.ManualPlotLayoutApplied)
            return FitPieLayoutToFrame(result, source.PlotBox, hasVisibleDataLabels, authoredFrame: true);
        return fitAutomaticFrame
            ? FitPieLayoutToFrame(result, prepared.PlotBox, hasVisibleDataLabels) : result;
    }

    private static ChartPolarLayout FitPieLayoutToFrame(ChartPolarLayout layout, ChartPlotBox frame, bool hasVisibleDataLabels, bool authoredFrame = false)
    {
        // Authored viewports own the circle's extent. Automatic placement also
        // reserves the shared side margin and supplies the center.
        double radius = Math.Min(frame.Width, frame.Height) / 2d;
        if (!authoredFrame) radius = Math.Max(1d, radius - PptxChartMetricRules.PolarPlotSideMargin);
        radius /= 1d + layout.ExplosionReserve;
        // Keep independently qualified label clearance while the placement frame
        // bounds the circle. The source plot remains the authored-label reference.
        if (hasVisibleDataLabels) radius = Math.Min(radius, layout.Geometry.Radius);
        ChartPolarGeometry geometry = authoredFrame ? layout.Geometry :
            new ChartPolarGeometry(frame.X + frame.Width / 2d, frame.Y + frame.Height / 2d, radius);
        return layout with { Geometry = geometry with { Radius = radius } };
    }

    private static bool IsHorizontalLegendPosition(PptxSceneChartLegendPosition position)
    {
        return position is PptxSceneChartLegendPosition.Top or PptxSceneChartLegendPosition.Bottom;
    }

    // Radius base for polar charts: plot height for pies and doughnuts alike (portrait
    // probes killed the min-side base, which undershoots narrow plots); the width-margin
    // min below handles narrow frames. Landscape plots keep byte-identical bases.
    // Labeled-pie radius ratio gated by plot height (300H renders at the short
    // ratio, 360H at the tall one; only these heights observed in the corpus).
    private static double SelectPieLabeledRadiusRatio(double plotHeight)
    {
        return plotHeight <= PptxChartMetricRules.PieShortLabeledPlotHeightCutoff
            ? PptxChartMetricRules.PieShortLabeledRadiusRatio
            : PptxChartMetricRules.PieLabeledRadiusRatio;
    }

    private static ChartPolarLayout ResolvePieOrDoughnutLayout(ChartPolarKind kind, ChartPlotBox plotBox, IReadOnlyDictionary<int, double> pointExplosions, ChartLegendLayout legend, bool hasVisibleDataLabels, bool hasLegendReserve = false, double explodedRightLegendReserve = 0d, double leftLegendBoxRight = 0d, bool hasTitle = false)
    {
        double explosionReserve = pointExplosions.Count == 0 ? 0d : pointExplosions.Values.Max();
        bool hasLegend = legend.Visible && !legend.Overlay;
        return new ChartPolarLayout(
            plotBox,
            GetPieOrDoughnutGeometry(),
            explosionReserve);

        ChartPolarGeometry GetPieOrDoughnutGeometry()
        {
            double radius = plotBox.Height * GetPieOrDoughnutRadiusRatio();
            if (kind == ChartPolarKind.Doughnut)
            {
                radius = Math.Min(radius, Math.Max(1d, (plotBox.Width - 2d * PptxChartMetricRules.PolarPlotSideMargin) / 2d));
            }
            // Titled doughnut rings fit between the title band and the bottom margin (landscape and
            // short Office renders agree to 0.03); untitled rings span the full height minus margins.
            // Right-untitled, title-only, and horizontal layouts keep the calibrated ratios (unobserved).
            bool leftFillLegend = legend.Visible && !legend.Overlay &&
                legend.PositionKind == PptxSceneChartLegendPosition.Left;
            bool leftOrCalibratedRight = leftFillLegend ||
                (legend.PositionKind == PptxSceneChartLegendPosition.Right && hasTitle && hasLegend) ||
                (!legend.Visible && !hasTitle);
            if (kind == ChartPolarKind.Doughnut && leftOrCalibratedRight)
            {
                double titleBand = hasTitle && hasLegend ? 2d * PptxChartMetricRules.DoughnutTitledCenterYOffset : 0d;
                radius = Math.Min(radius, Math.Max(1d, (plotBox.Height - titleBand - 2d * PptxChartMetricRules.PolarPlotSideMargin) / 2d));
            }

            if (explosionReserve > 0d)
            {
                radius /= 1d + explosionReserve;
            }

            double centerXRatio = GetPieOrDoughnutCenterXRatio();
            double centerYRatio = GetPieOrDoughnutCenterYRatio();
            double centerXOffset = GetPieOrDoughnutCenterXOffset(radius);
            double centerX = plotBox.X + plotBox.Width * centerXRatio + centerXOffset;
            double centerY = plotBox.Y + plotBox.Height * centerYRatio;
            // Left legends center the ring past the legend box (four Office box widths agree);
            // manual layouts keep the legacy ratio (call site passes zero box edge there).
            if (kind == ChartPolarKind.Doughnut && leftFillLegend && leftLegendBoxRight > 0d)
            {
                centerX = (leftLegendBoxRight + plotBox.X + plotBox.Width) / 2d + PptxChartMetricRules.DoughnutLeftRingCenterLead;
            }
            // Titled doughnut side legends center the ring below the title band; untitled rings
            // and title-less layouts keep the calibrated ratios (right-untitled is unobserved).
            if (kind == ChartPolarKind.Doughnut &&
                (legend.PositionKind == PptxSceneChartLegendPosition.Left || legend.PositionKind == PptxSceneChartLegendPosition.Right) &&
                hasTitle && hasLegend)
            {
                centerY = plotBox.Y + plotBox.Height / 2d - PptxChartMetricRules.DoughnutTitledCenterYOffset;
            }
            // Unexploded left rings hold the standard side margin off the frame edge (wide and
            // square Office rings bind it within 0.12; narrow/mid keep baseline radius).
            if (kind == ChartPolarKind.Doughnut && leftFillLegend && leftLegendBoxRight > 0d && explosionReserve == 0d)
            {
                radius = Math.Min(radius, Math.Max(1d, plotBox.X + plotBox.Width - centerX - PptxChartMetricRules.PolarPlotSideMargin));
            }
            return new ChartPolarGeometry(
                centerX,
                centerY,
                radius);

            double GetPieOrDoughnutRadiusRatio()
            {
                bool legendVisible = legend.Visible && !legend.Overlay;
                return kind switch
                {
                    ChartPolarKind.Pie when !legendVisible && hasVisibleDataLabels => SelectPieLabeledRadiusRatio(plotBox.Height),
                    ChartPolarKind.Pie => PptxChartMetricRules.PieRadiusRatio,
                    ChartPolarKind.Doughnut when !legendVisible => PptxChartMetricRules.DoughnutNoLegendRadiusRatio,
                    ChartPolarKind.Doughnut when legend.PositionKind == PptxSceneChartLegendPosition.Left => PptxChartMetricRules.DoughnutNoLegendRadiusRatio,
                    ChartPolarKind.Doughnut when IsHorizontalLegendPosition(legend.PositionKind) => PptxChartMetricRules.DoughnutHorizontalLegendRadiusRatio,
                    ChartPolarKind.Doughnut => PptxChartMetricRules.PieRadiusRatio,
                    _ => PptxChartMetricRules.PieRadiusRatio
                };
            }

            double GetPieOrDoughnutCenterXRatio()
            {
                bool legendVisible = legend.Visible && !legend.Overlay;
                // Horizontal legends reserve vertical space. Both polar kinds
                // remain centered across the selected plot's width.
                if (legendVisible && IsHorizontalLegendPosition(legend.PositionKind)) return 0.5d;
                return kind switch
                {
                    ChartPolarKind.Pie => legendVisible ? PptxChartMetricRules.PieCenterXRatio : PptxChartMetricRules.PieNoLegendCenterXRatio,
                    // Right-legend doughnut centers sit on the reduced-plot middle (three
                    // Office samples within 1.5pt) once the reserve applies; reserve-less
                    // right legends (exploded) keep the legacy frame fraction.
                    ChartPolarKind.Doughnut when legendVisible && legend.PositionKind == PptxSceneChartLegendPosition.Right && hasLegendReserve => 0.5d,
                    ChartPolarKind.Doughnut when legendVisible && legend.PositionKind == PptxSceneChartLegendPosition.Right => PptxChartMetricRules.DoughnutRightLegendCenterXRatio,
                    ChartPolarKind.Doughnut when legendVisible && legend.PositionKind == PptxSceneChartLegendPosition.Left => PptxChartMetricRules.DoughnutLeftLegendCenterXRatio,
                    ChartPolarKind.Doughnut => legendVisible ? PptxChartMetricRules.PieCenterXRatio : PptxChartMetricRules.PieNoLegendCenterXRatio,
                    _ => legendVisible ? PptxChartMetricRules.PieCenterXRatio : PptxChartMetricRules.PieNoLegendCenterXRatio
                };
            }

            double GetPieOrDoughnutCenterYRatio()
            {
                bool legendVisible = legend.Visible && !legend.Overlay;
                return kind switch
                {
                    ChartPolarKind.Doughnut when !legendVisible => PptxChartMetricRules.DoughnutNoLegendCenterYRatio,
                    ChartPolarKind.Doughnut when legend.PositionKind == PptxSceneChartLegendPosition.Left => PptxChartMetricRules.DoughnutNoLegendCenterYRatio,
                    ChartPolarKind.Doughnut when legend.PositionKind == PptxSceneChartLegendPosition.Top => PptxChartMetricRules.DoughnutTopLegendCenterYRatio,
                    ChartPolarKind.Doughnut when legend.PositionKind == PptxSceneChartLegendPosition.Bottom => PptxChartMetricRules.DoughnutBottomLegendCenterYRatio,
                    // An unreserved, untitled plot centers both labeled and unlabeled pies.
                    // Keep the existing titled fallback while its title band is approximate.
                    ChartPolarKind.Pie when !legendVisible && (!hasTitle || hasVisibleDataLabels) => 0.5d,
                    _ => PptxChartMetricRules.PieCenterYRatio
                };
            }

            double GetPieOrDoughnutCenterXOffset(double radius)
            {
                if (kind == ChartPolarKind.Doughnut &&
                    explosionReserve > 0d &&
                    legend.Visible &&
                    !legend.Overlay &&
                    legend.PositionKind == PptxSceneChartLegendPosition.Right)
                {
                    // Exploded wide legends translate the ring rigidly: the legacy full-frame offset
                    // minus half the reserve (1:2 ring:legend rule; radius identical). Zero keeps legacy.
                    return radius * explosionReserve * PptxChartMetricRules.DoughnutExplosionCenterOffsetRatio - explodedRightLegendReserve / 2d;
                }

                return 0d;
            }
        }
    }

    private static ChartRadarLayout ResolveRadarLayout(ChartFrameBox frame, ChartPlotBox plotBox, ChartPlotBox captionClip,
        PptxSceneChartRadarStyle radarStyle, IReadOnlyList<double?[]> series, bool hasTitle, bool manualPlotLayout)
    {
        ChartRadarStyle style = radarStyle == PptxSceneChartRadarStyle.Filled
            ? ChartRadarStyle.Filled
            : ChartRadarStyle.Marker;
        return new ChartRadarLayout(
            captionClip,
            GetRadarChartGeometry(),
            style,
            Math.Max(3, series.Max(values => values.Length)),
            ResolveRadarLabelRules());

        ChartPolarGeometry GetRadarChartGeometry()
        {
            // Manual plot boxes keep the legacy plot-relative rule (Office manual radar
            // layout is unobserved); automatic layout uses the frame-locked square.
            if (manualPlotLayout)
            {
                ChartRadarGeometryRule rule = ResolveRadarGeometryRule(style);
                return new ChartPolarGeometry(
                    plotBox.X + plotBox.Width * rule.CenterXRatio,
                    plotBox.Y + plotBox.Height * rule.CenterYRatio,
                    Math.Min(plotBox.Width, plotBox.Height) * rule.RadiusRatio);
            }

            return ComputeRadarWebGeometry(frame, hasTitle);
        }
    }

    private static ChartRadarGeometryRule ResolveRadarGeometryRule(ChartRadarStyle style)
    {
        return style == ChartRadarStyle.Filled
            ? new ChartRadarGeometryRule(CenterXRatio: 0.5d, CenterYRatio: 0.4583333333333333d, RadiusRatio: 0.3825d)
            : new ChartRadarGeometryRule(CenterXRatio: 0.5d, CenterYRatio: 0.5d, RadiusRatio: 0.4226d);
    }

    private static ChartPolarGeometry ComputeRadarWebGeometry(ChartFrameBox frame, bool hasTitle)
    {
        // Office radar webs are style-invariant (marker and filled styles render
        // byte-identically): the web is inscribed in a bottom-anchored square of side
        // S = frameH - 66.12 (- 35.4 more with a title), centered on the frame middle
        // minus half the title band, radius S/2 minus the 0.375pt web half-width.
        // Calibrated on seven Office renders (432H/324H frames, 1-2 series, both
        // styles, halved data, relabeled cats); narrow frames and explicit or
        // multi-line titles are unobserved.
        double titleBand = hasTitle ? PptxChartMetricRules.RadarTitledPlotBand : 0d;
        double side = frame.Height - PptxChartMetricRules.RadarPlotVerticalReserveTotal - titleBand;
        return new ChartPolarGeometry(
            frame.X + frame.Width / 2d,
            frame.Y + frame.Height / 2d - titleBand / 2d,
            side / 2d - PptxChartMetricRules.RadarWebRadiusPenHalf);
    }

    private static ChartRadarLabelRules ResolveRadarLabelRules()
    {
        // Style-invariant (marker/filled Office labels are byte-identical); gaps key
        // off the web-side length with a font-relative vertical term (see metric rules).
        // Baseline coefficients fit the post-gap sine-level residuals (top +0.33, mid
        // +0.18, bottom +0.01) uniformly over all seven Office probes; value labels
        // carry a separate uniform +0.12 offset.
        return new ChartRadarLabelRules(
            CategoryHorizontalGapSideFactor: PptxChartMetricRules.RadarCategoryGapSideFactor,
            CategoryVerticalGapSideFactor: PptxChartMetricRules.RadarCategoryGapSideFactor,
            CategoryVerticalGapFontFactor: PptxChartMetricRules.RadarCategoryVerticalGapFontFactor,
            CategoryBaselineBaseFactor: -0.3138d,
            CategoryBaselineSineFactor: -0.012d,
            CategoryBaselineSineSquaredFactor: 0.3951d,
            ValueGapFactor: 1.01d,
            ValueBaselineOffsetFactor: 0.255d,
            ValueWidthFactor: 3.0d);
    }

    private static void RenderChartAreaStyle(PdfGraphicsBuilder graphics, PptxDocument document, ShapeBounds bounds, PptxSceneChart sceneChart)
    {
        ChartFrameBox frame = GetChartFrameBox(document, bounds);
        ChartShapeStyle areaStyle = ToChartShapeStyle(sceneChart.ChartAreaStyle);
        RenderChartShapeStyle(graphics, frame.X, frame.Y, frame.Width, frame.Height, areaStyle);
        if (areaStyle.Stroke is null)
        {
            // Office placeholder border: same hairline geometry, fully transparent
            // stroke (11 kind refs carry CA 0), so it matches Office structurally while
            // staying raster-invisible like the reference.
            graphics.SaveState();
            graphics.SetAlpha(1d, 0d);
            graphics.SetStrokeRgb(0, 0, 0);
            graphics.SetLineWidth(PptxChartMetricRules.ChartAreaDefaultBorderWidth);
            graphics.StrokeRectangle(frame.X, frame.Y, frame.Width, frame.Height);
            graphics.RestoreState();
        }
    }

    private static ChartPlotLayout ResolveCartesianPlotPosition(PptxSceneChartManualLayout source, ChartFrameBox frame, ChartPlotLayout layout)
    {
        if (source.LayoutTargetKind is not (PptxSceneChartManualLayoutTarget.Inner or PptxSceneChartManualLayoutTarget.Outer))
            return layout;

        // Resolve the authored rectangle around the frame center. Containers
        // that measure caption slots admit those separately. Position and width
        // can be coupled when one is a center offset and the other a right edge.
        ChartPlotBox plot = layout.PlotBox;
        bool hasWidth = TryResolveCartesianPlotWidth(source, frame, plot, out var horizontal);
        if (source.LayoutTargetKind == PptxSceneChartManualLayoutTarget.Outer &&
            (source.HeightModeKind != PptxSceneChartManualLayoutMode.Factor || source.Height is null || !hasWidth))
            return layout;
        if (hasWidth) plot = horizontal;
        double top = frame.Y + frame.Height - plot.Y - plot.Height;
        if (TryResolveCartesianPlotInterval((0d, frame.Height), (top, plot.Height),
            (source.Y, source.YModeKind, source.Height, source.HeightModeKind), out var vertical))
            plot = plot with { Y = frame.Y + frame.Height - vertical.Start - vertical.Length, Height = vertical.Length };

        return layout with
        {
            PlotBox = plot,
            PlotAreaBox = layout.PlotAreaBox with { X = plot.X, Y = plot.Y, Width = plot.Width,
                Height = Math.Max(1d, layout.PlotAreaBox.Height + plot.Height - layout.PlotBox.Height) }
        };
    }

    private static bool TryResolveCartesianPlotWidth(PptxSceneChartManualLayout source, ChartFrameBox frame,
        ChartPlotBox fallback, out ChartPlotBox plot)
    {
        plot = fallback;
        if (source.LayoutTargetKind is not (PptxSceneChartManualLayoutTarget.Inner or PptxSceneChartManualLayoutTarget.Outer) || source.Width is not { } size)
            return false;
        if (source.LayoutTargetKind == PptxSceneChartManualLayoutTarget.Outer && source.WidthModeKind != PptxSceneChartManualLayoutMode.Factor)
            return false;
        if (!TryResolveCartesianPlotInterval((frame.X, frame.Width), (fallback.X, fallback.Width),
            (source.X, source.XModeKind, size, source.WidthModeKind), out var interval)) return false;
        plot = fallback with { X = interval.Start, Width = interval.Length };
        return true;
    }

    private static bool TryResolveCartesianPlotInterval((double Start, double Length) frame,
        (double Start, double Length) fallback,
        (double? Position, PptxSceneChartManualLayoutMode PositionMode, double? Size, PptxSceneChartManualLayoutMode SizeMode) source,
        out (double Start, double Length) interval)
    {
        interval = fallback;
        if (source.Size is not { } size ||
            source.SizeMode is not (PptxSceneChartManualLayoutMode.Factor or PptxSceneChartManualLayoutMode.Edge)) return false;
        double length = fallback.Length;
        bool factorPosition = source.PositionMode == PptxSceneChartManualLayoutMode.Factor && source.Position is not null;
        if (source.SizeMode == PptxSceneChartManualLayoutMode.Edge)
        {
            if (!double.IsFinite(size) || source.Position is not { } position || !double.IsFinite(position)) return false;
            double edge = Math.Clamp(size, 0d, 1d) * frame.Length;
            if (factorPosition)
            {
                // Factor positions offset a centered rectangle; an edge-sized
                // interval must solve its length and position together.
                double center = frame.Length / 2d + position * frame.Length;
                length = 2d * (edge - center);
            }
            else if (source.PositionMode == PptxSceneChartManualLayoutMode.Edge)
                length = edge - Math.Clamp(position, 0d, 1d) * frame.Length;
            else return false;
        }
        if (!(length > 0d) || !double.IsFinite(length)) return false;
        length = Math.Min(length, frame.Length);
        double start = factorPosition ? frame.Start + Math.Clamp((frame.Length - length) / 2d + source.Position!.Value * frame.Length,
            0d, Math.Max(0d, frame.Length - length)) : fallback.Start;
        if (!double.IsFinite(start)) return false;
        interval = (start, length);
        return true;
    }

    private static ChartPlotBox AdmitChartPlotCaptions(ChartFrameBox frame, ChartPlotBox source,
        double firstWidth, double lastWidth, double sideSlotWidth, ChartAxisPlacement sidePlacement)
    {
        double inset = PptxChartMetricRules.ChartContentFrameInset;
        double left = firstWidth > 0d ? inset + firstWidth / 2d : 0d;
        double right = lastWidth > 0d ? inset + lastWidth / 2d : 0d;
        double side = sideSlotWidth > 0d ? sideSlotWidth + inset : 0d;
        return AdmitChartPlotCaptionReserves(frame, source, left, right, side, sidePlacement);
    }

    private static ChartPlotBox AdmitChartPlotCaptionReserves(ChartFrameBox frame, ChartPlotBox source,
        double left, double right, double side, ChartAxisPlacement sidePlacement)
    {
        var interval = AdmitChartCaptionInterval(frame.X, frame.Width, source.X, source.Width, left, right, side, sidePlacement);
        return source with { X = interval.Start, Width = interval.Length };
    }

    private static (double Start, double Length) AdmitChartCaptionInterval(double start, double length,
        double sourceStart, double sourceLength, double left, double right, double side, ChartAxisPlacement sidePlacement)
    {
        double ratio = Math.Clamp(sidePlacement.LabelPlotRatio, 0d, 1d);
        double width = Math.Min(sourceLength, length - left - right);
        // A side caption follows its value-axis anchor, including an interior
        // crossing. Solve its linear width constraint before clamping position.
        if (side > 0d)
        {
            if (sidePlacement.LabelsHighSide && ratio > 0d)
                width = Math.Min(width, (length - left - side) / ratio);
            else if (!sidePlacement.LabelsHighSide && ratio < 1d)
                width = Math.Min(width, (length - right - side) / (1d - ratio));
            else if (side > length - (sidePlacement.LabelsHighSide ? left : right)) return (sourceStart, sourceLength);
        }
        if (!(width > 0d) || !double.IsFinite(width)) return (sourceStart, sourceLength);
        double minimum = start + left;
        double maximum = start + length - right - width;
        if (side > 0d)
        {
            if (sidePlacement.LabelsHighSide) maximum = Math.Min(maximum, start + length - side - ratio * width);
            else minimum = Math.Max(minimum, start + side - ratio * width);
        }
        // Equivalent boundary expressions can differ by a rounding unit when
        // the admitted width fills the available interval exactly.
        return (Math.Clamp(sourceStart, minimum, Math.Max(minimum, maximum)), width);
    }

    private static bool TryBuildManualPlotLayout(PptxSceneChartManualLayout layout, ChartFrameBox frame, ChartPlotBox defaultPlotBox, out ChartPlotLayout plotLayout)
    {
        plotLayout = default;
        if (!TryBuildManualLayoutBox(layout, frame, new ChartLayoutBox(defaultPlotBox.X, defaultPlotBox.Y, defaultPlotBox.Width, defaultPlotBox.Height), out ChartLayoutBox layoutBox, true, false))
        {
            return false;
        }

        ChartPlotBox plotBox = new(layoutBox.X, layoutBox.Y, layoutBox.Width, layoutBox.Height);
        plotLayout = new ChartPlotLayout(layoutBox, plotBox, layout.LayoutTargetKind);
        return true;
    }

    private static bool TryBuildManualLayoutBox(PptxSceneChartManualLayout layout, ChartFrameBox frame, ChartLayoutBox defaultBox, out ChartLayoutBox box, bool clampToFrame, bool missingPositionModesAreFactor)
    {
        box = default;
        if (!layout.HasLayout)
        {
            return false;
        }

        ChartPlotBoxRatios defaults = GetLayoutBoxRatios(frame, defaultBox);
        double left = layout.X is { } x
            ? ClampManualLayoutRatio(ResolveManualLayoutStartRatio(x, layout.XModeKind, layout.XMode, defaultBox.X, frame.X, frame.Width, missingPositionModesAreFactor), clampToFrame)
            : defaults.Left;
        double top = layout.Y is { } y
            ? ClampManualLayoutRatio(ResolveManualLayoutStartRatio(y, layout.YModeKind, layout.YMode, frame.Y + frame.Height - defaultBox.Y - defaultBox.Height, 0d, frame.Height, missingPositionModesAreFactor), clampToFrame)
            : defaults.Top;
        double width = layout.Width is { } layoutWidth
            ? Math.Clamp(layoutWidth, 0.02d, 1d)
            : defaults.Width;
        double height = layout.Height is { } layoutHeight
            ? Math.Clamp(layoutHeight, 0.02d, 1d)
            : defaults.Height;
        double right = IsManualLayoutEdgeMode(layout.WidthModeKind)
            ? ClampManualLayoutEdgeRatio(layout.Width ?? defaults.Right, left, clampToFrame)
            : left + width;
        double bottom = IsManualLayoutEdgeMode(layout.HeightModeKind)
            ? ClampManualLayoutEdgeRatio(layout.Height ?? defaults.Bottom, top, clampToFrame)
            : top + height;
        double boxWidth = Math.Max(0d, right - left) * frame.Width;
        double boxHeight = Math.Max(0d, bottom - top) * frame.Height;
        double boxX = frame.X + left * frame.Width;
        double boxY = frame.Y + frame.Height - bottom * frame.Height;
        box = new ChartLayoutBox(boxX, boxY, boxWidth, boxHeight);
        return boxWidth > 0d && boxHeight > 0d;
    }

    private static double ClampManualLayoutRatio(double value, bool clampToFrame)
    {
        return clampToFrame ? Math.Clamp(value, 0d, 1d) : value;
    }

    private static double ClampManualLayoutEdgeRatio(double value, double minimum, bool clampToFrame)
    {
        return clampToFrame ? Math.Clamp(value, minimum, 1d) : Math.Max(minimum, value);
    }

    private static ChartPlotBoxRatios GetLayoutBoxRatios(ChartFrameBox frame, ChartLayoutBox box)
    {
        if (frame.Width <= 0d || frame.Height <= 0d)
        {
            return new ChartPlotBoxRatios(0d, 0d, 1d, 1d);
        }

        double left = (box.X - frame.X) / frame.Width;
        double top = (frame.Y + frame.Height - box.Y - box.Height) / frame.Height;
        double width = box.Width / frame.Width;
        double height = box.Height / frame.Height;
        return new ChartPlotBoxRatios(left, top, width, height);
    }

    private static double ResolveManualLayoutStartRatio(double value, PptxSceneChartManualLayoutMode mode, string modeValue, double defaultStart, double frameStart, double frameLength, bool missingModeIsFactor)
    {
        if (IsManualLayoutFactorMode(mode, modeValue, missingModeIsFactor) && frameLength > 0d)
        {
            return (defaultStart - frameStart) / frameLength + value;
        }

        return value;
    }

    private static bool IsManualLayoutEdgeMode(PptxSceneChartManualLayoutMode mode)
    {
        return mode == PptxSceneChartManualLayoutMode.Edge;
    }

    private static bool IsManualLayoutFactorMode(PptxSceneChartManualLayoutMode mode)
    {
        return mode == PptxSceneChartManualLayoutMode.Factor;
    }

    private static bool IsManualLayoutFactorMode(PptxSceneChartManualLayoutMode mode, string modeValue, bool missingModeIsFactor)
    {
        return IsManualLayoutFactorMode(mode) || (missingModeIsFactor && string.IsNullOrEmpty(modeValue));
    }

    private static void RenderChartShapeStyle(PdfGraphicsBuilder graphics, double x, double y, double width, double height, ChartShapeStyle style)
    {
        if (ToGlow(style.Glow) is { } glow)
        {
            DrawGlow(graphics, x, y, width, height, glow);
        }

        if (ToOuterShadow(style.OuterShadow) is { } outerShadow)
        {
            DrawOuterShadow(graphics, x, y, width, height, outerShadow);
        }

        if (style.GradientFill is { } gradientFill)
        {
            DrawLinearGradientFill(graphics, gradientFill, x, y, width, height);
        }
        else if (style.Fill is { } fill)
        {
            FillChartRectangle(graphics, x, y, width, height, fill);
        }

        if (style.Stroke is { } stroke)
        {
            if (stroke.Alpha < 1d)
            {
                graphics.SaveState();
                graphics.SetAlpha(1d, stroke.Alpha);
            }

            graphics.SetStrokeRgb(stroke.Color.Red, stroke.Color.Green, stroke.Color.Blue);
            graphics.SetLineWidth(stroke.Width);
            if (stroke.DashPattern is { Count: > 0 })
            {
                graphics.SetLineDash(stroke.DashPattern);
            }

            if (stroke.Cap is { } cap)
            {
                graphics.SetLineCap(cap);
            }

            if (stroke.Join is { } join)
            {
                graphics.SetLineJoin(join);
            }

            graphics.StrokeRectangle(x, y, width, height);
            if (stroke.DashPattern is { Count: > 0 })
            {
                graphics.ClearLineDash();
            }

            if (stroke.Cap is not null)
            {
                graphics.SetLineCap(0);
            }

            if (stroke.Join is not null)
            {
                graphics.SetLineJoin(0);
            }
            if (stroke.Alpha < 1d)
            {
                graphics.RestoreState();
            }
        }
    }

    private static void StrokeCartesianCategoryAndValueAxes(
        PdfGraphicsBuilder graphics, ChartPlotBox plotBox, ChartAxesStyle axesStyle, double categoryAxisY)
    {
        ChartSeriesStroke categoryAxisStroke = axesStyle.CategoryAxis ?? ChartAxisDefaultStroke;
        if (axesStyle.CategoryAxisVisible && categoryAxisStroke.Alpha > 0.001d)
        {
            SetChartStroke(graphics, categoryAxisStroke);
            RenderInChartPlotAreaClip(graphics, plotBox,
                () => graphics.StrokeLine(plotBox.X, categoryAxisY, plotBox.X + plotBox.Width, categoryAxisY));
        }

        if (axesStyle.ValueAxisVisible)
        {
            StrokeValueAxis(axesStyle.ValueAxis ?? ChartAxisDefaultStroke, axesStyle.ValueAxisRightSide);
            if (axesStyle.SecondaryValueAxis is { } secondary)
            {
                StrokeValueAxis(secondary, axesStyle.SecondaryValueAxisRightSide);
            }
        }

        void StrokeValueAxis(ChartSeriesStroke stroke, bool rightSide)
        {
            if (stroke.Alpha > 0.001d)
            {
                SetChartStroke(graphics, stroke);
                double x = rightSide ? plotBox.X + plotBox.Width : plotBox.X;
                RenderInChartPlotAreaClip(graphics, plotBox,
                    () => graphics.StrokeLine(x, plotBox.Y, x, plotBox.Y + plotBox.Height));
            }
        }
    }

    private static void RenderInChartPlotAreaClip(PdfGraphicsBuilder graphics, ChartPlotBox plotBox, Action render)
    {
        graphics.SaveState();
        try
        {
            ClipChartPlotArea();
            render();
        }
        finally
        {
            graphics.RestoreState();
        }

        void ClipChartPlotArea()
        {
            graphics.ClipRectangleEvenOdd(plotBox.X, plotBox.Y, plotBox.Width, plotBox.Height);
        }
    }
}
