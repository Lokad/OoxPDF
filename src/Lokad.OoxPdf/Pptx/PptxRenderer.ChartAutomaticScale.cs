using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static bool CanUseAutomaticColumnScale(PptxSceneChart? chart, PptxSceneChartAxis? axis,
        bool allowDefaultOrientation = false) =>
        chart is { Plots.Count: 1 } && chart.Plots[0] is
            { PlotKind: PptxSceneChartPlotKind.Bar, BarDirectionKind: PptxSceneChartBarDirection.Column,
              GroupingKind: PptxSceneChartGrouping.Clustered } &&
        chart.Axes.Count(value => value.AxisKind == PptxSceneChartAxisKind.Value) == 1 &&
        CanUseAutomaticLinearScale(axis, allowDefaultOrientation) &&
        // An inner data rectangle follows automatic scale allocation. An
        // authored outer frame owns that allocation and keeps its fallback.
        (!chart.PlotAreaLayout.HasGeometryValues ||
            chart.PlotAreaLayout.LayoutTargetKind == PptxSceneChartManualLayoutTarget.Inner) &&
        !chart.Title.Layout.HasGeometryValues &&
        !chart.Legend.Layout.HasGeometryValues;

    private static bool CanUseAutomaticLinearScale(PptxSceneChartAxis? axis, bool allowDefaultOrientation) =>
        axis is not null && (axis.OrientationKind != PptxSceneChartAxisOrientation.Unknown ||
            allowDefaultOrientation && !axis.HasOrientationValue) &&
        ReadChartAxisDeclaration(axis) is { Minimum: null, Maximum: null, MajorUnit: null };

    private static ChartValueExtents? ReadNearPositiveChartData(IReadOnlyList<ChartIndexedNumberVector> series,
        CancellationToken cancellationToken)
    {
        double minimum = double.PositiveInfinity;
        double maximum = 0d;
        foreach (ChartIndexedNumberVector vector in series)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // A complete, sequential cache needs no second dense allocation.
            // Sparse caches and conflicting indices retain their existing scale.
            if (vector.Points.Count == 0 || vector.PointCount > vector.Points.Count) return null;
            for (int index = 0; index < vector.Points.Count; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var point = vector.Points[index];
                if (point.Index != index || point.Value is not > 0d || !double.IsFinite(point.Value.Value)) return null;
                minimum = Math.Min(minimum, point.Value.Value);
                maximum = Math.Max(maximum, point.Value.Value);
            }
        }
        return minimum < maximum && maximum - minimum < maximum / 6d ? new(minimum, maximum) : null;
    }

    private static (ChartValueExtents Extents, ChartAxisUnits Units)? ResolveNearPositiveChartScale(
        ChartValueExtents? data, PptxSceneChartAxis? axis, double tickTarget)
    {
        if (data is not { } occupied) return null;
        double span = occupied.Max - occupied.Min;
        // Use the provisional interval documented in Excel KB214075 to choose
        // a unit. The measured PowerPoint controls place their open upper edge
        // at least a quarter of that major unit above the maximum.
        double provisionalRange = span + span / 2d + span / 20d;
        double unit = ChooseChartAxisMajorUnit(provisionalRange, tickTarget);
        double minimum = Math.Floor((occupied.Min - span / 2d) / unit) * unit;
        double maximum = (Math.Floor(occupied.Max / unit) + 1d) * unit;
        if (maximum - occupied.Max < unit / 4d) maximum += unit;
        return double.IsFinite(minimum) && double.IsFinite(maximum) && minimum < occupied.Min && maximum > occupied.Max
            ? (new(minimum, maximum), new(unit, axis?.MinorUnit)) : null;
    }

    private static async ValueTask<(ChartValueExtents Extents, ChartAxisUnits Units)?> MeasureAutomaticColumnScaleAsync(
        PptxTheme theme, PptxSceneChart chart, ChartAxisSource axis, ChartAxisSource category,
        ChartValueExtents data, ChartValueExtents? nearPositiveData, ChartLayout layout, double? legendBand, PresentationFontResolver resolver)
    {
        if ((nearPositiveData is null && !CanUseAutomaticColumnScale(chart, axis.SceneAxis)) || legendBand is null ||
            category.SceneAxis?.CrossesAt is not null || data.Min < 0d && data.Max > 0d ||
            !double.IsFinite(data.Min) || !double.IsFinite(data.Max) ||
            Math.Max(Math.Abs(data.Min), Math.Abs(data.Max)) <= PptxChartMetricRules.AxisValueEpsilon)
            return null;
        var plot = chart.Plots[0];
        var header = await TryMeasureCartesianHeaderAsync(theme, chart, layout.Legend, plot,
            resolver, automaticScaleAllocation: true).ConfigureAwait(false);
        if (header is null) return null;
        // The automatic outer allocation precedes caption fitting and authored
        // placement. Reuse the admitted legend band; do not pack its rows again.
        double titleBand = header.Value.Reserve - header.Value.NumericClearance;
        double available = layout.Frame.Height - titleBand - legendBand.Value -
            2d * PptxChartMetricRules.HorizontalBarPlotTopReserve;
        ChartTextStyle style = ReadSceneChartTextStyle(theme, chart, axis.SceneAxis,
            PptxChartMetricRules.ValueAxisFallbackFontSize, "valueAxis");
        style = style with { FontSize = Math.Round(style.FontSize * 20d, MidpointRounding.AwayFromZero) / 20d };
        var measure = new ChartTextMeasurer(resolver, kerningEnabled: false);
        if (await measure.TryMeasureWindowsLineHeightAsync(style).ConfigureAwait(false) is not { } line ||
            !(line > 0d) || !double.IsFinite(available) || available <= 0d)
            return null;
        double target = Math.Clamp((available - 2d * CartesianAxisEndClearance(line)) / line - 1d,
            1d, PptxChartMetricRules.AxisNiceTickTargetCount);
        if (nearPositiveData is not null)
        {
            if (ResolveNearPositiveChartScale(nearPositiveData, axis.SceneAxis, target) is { } nearPositive)
                return nearPositive;
            if (!CanUseAutomaticColumnScale(chart, axis.SceneAxis)) return null;
        }
        double range = Math.Max(Math.Abs(data.Min), Math.Abs(data.Max));
        double unit = ChooseChartAxisMajorUnit(range, target);
        ChartValueExtents extents = ReadSceneChartValueAxisExtents(axis.SceneAxis, data,
            useNearMaximumHeadroom: true, PptxChartMetricRules.AxisNiceNearMaximumHeadroomRatio,
            boundsTickTargetCount: target);
        return (extents, new ChartAxisUnits(unit, axis.SceneAxis?.MinorUnit));
    }
}
