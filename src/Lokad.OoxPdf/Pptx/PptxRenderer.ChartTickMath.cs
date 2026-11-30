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
    private static double GetValueAxisAutoTickTargetCount(bool horizontalBars, bool valueAxisLabelsVisible, bool manualPlotLayoutApplied)
    {
        if (!horizontalBars)
        {
            return PptxChartMetricRules.AxisNiceVerticalValueTickTargetCount;
        }

        return valueAxisLabelsVisible && manualPlotLayoutApplied
            ? PptxChartMetricRules.AxisNiceTickTargetCount
            : PptxChartMetricRules.AxisNiceHorizontalValueTickTargetCount;
    }

    private static IReadOnlyList<double> GetChartAxisTickValues(ChartValueExtents extents, double? explicitUnit, bool includeEndpoints, double autoTickTargetCount, PptxRenderContext? context = null)
    {
        return GetChartAxisTickValuesCore(extents, explicitUnit, includeEndpoints, autoTickTargetCount, ChartAxisTickPolicy.ZeroAlignedWithEndpoints, context: context);
    }

    private static IReadOnlyList<double> GetChartAxisTickValuesCore(ChartValueExtents extents, double? explicitUnit, bool includeEndpoints, double autoTickTargetCount, ChartAxisTickPolicy tickPolicy, PptxRenderContext? context = null)
    {
        double span = extents.Max - extents.Min;
        if (!double.IsFinite(extents.Min) || !double.IsFinite(extents.Max) || !double.IsFinite(span) || span < 0d)
        {
            throw new OoxPdfLimitExceededException("Chart axis tick bounds are not a finite ordered range.");
        }

        double range = span > 0d ? span : 1d;
        double unit = ResolveChartAxisTickUnit(range, explicitUnit, autoTickTargetCount);

        // Keep the existing point bound independently of host admission.
        int endpointWork = includeEndpoints ? 2 : 0;
        double intervalWork = Math.Ceiling(span / unit);
        if (!double.IsFinite(intervalWork) || intervalWork > MaxChartDensePoints - endpointWork)
        {
            throw new OoxPdfLimitExceededException("Chart axis tick expansion exceeds the maximum supported chart point count of " + MaxChartDensePoints + ".");
        }

        int work = (int)intervalWork + endpointWork;
        context?.CancellationToken.ThrowIfCancellationRequested();
        AdmitChartAxisConstruction(context, work);
        var values = new List<double>(work);
        if (includeEndpoints)
        {
            values.Add(extents.Min);
        }

        double first = tickPolicy == ChartAxisTickPolicy.SourceMinimumIntervals
            ? extents.Min
            : Math.Ceiling(extents.Min / unit) * unit;
        int intervals = 0;
        double value = first;
        for (; value < extents.Max - PptxChartMetricRules.AxisValueEpsilon;)
        {
            context?.CancellationToken.ThrowIfCancellationRequested();
            if (++intervals > intervalWork)
            {
                throw new OoxPdfLimitExceededException("Chart axis tick expansion exceeds its bounded interval count.");
            }

            if (value > extents.Min + PptxChartMetricRules.AxisValueEpsilon)
            {
                // A zero-aligned interval is a multiple of the unit. Remove
                // rounding residue at zero without changing a source anchor.
                values.Add(tickPolicy == ChartAxisTickPolicy.ZeroAlignedWithEndpoints &&
                    Math.Abs(value) < unit / 2d ? 0d : value);
            }

            double next = value + unit;
            if (next <= value)
            {
                throw new OoxPdfLimitExceededException("Chart axis tick unit cannot advance within its value range.");
            }

            value = next;
        }

        if (includeEndpoints && (tickPolicy == ChartAxisTickPolicy.ZeroAlignedWithEndpoints ||
            Math.Abs(value - extents.Max) <= PptxChartMetricRules.AxisValueEpsilon))
        {
            values.Add(extents.Max);
        }

        return values;
    }

    private static IReadOnlyList<double> GetChartGridlineValues(ChartValueExtents extents, double? explicitUnit, double? crossingValue, double autoTickTargetCount, PptxRenderContext? context = null)
    {
        return GetChartAxisTickValues(extents, explicitUnit, includeEndpoints: true, autoTickTargetCount, context: context)
            .Where(value => crossingValue is not { } crossing || Math.Abs(value - crossing) > PptxChartMetricRules.AxisValueEpsilon)
            .ToArray();
    }

    private static double ResolveChartAxisTickUnit(double range, double? explicitUnit, double autoTickTargetCount)
    {
        return explicitUnit is { } unit && double.IsFinite(unit) && unit > 0d
            ? unit
            : ChooseChartAxisMajorUnit(range, autoTickTargetCount);
    }

    private static IReadOnlyList<double> GetChartGridlineValuesCore(ChartValueExtents extents, ChartAxisUnits units, bool major, double? crossingValue, double autoTickTargetCount, bool hasMajorGridlineElement, ChartAxisTickPolicy tickPolicy, PptxRenderContext? context = null)
    {
        if (major)
        {
            return GetChartAxisTickValuesCore(extents, units.MajorUnit, includeEndpoints: true, autoTickTargetCount, tickPolicy, context: context)
                .Where(value => crossingValue is not { } crossing || Math.Abs(value - crossing) > PptxChartMetricRules.AxisValueEpsilon)
                .ToArray();
        }

        return GetChartMinorGridlineValuesCore(extents, units, crossingValue, autoTickTargetCount, hasMajorGridlineElement, tickPolicy, context: context);
    }

    private static IReadOnlyList<double> GetChartMinorGridlineValuesCore(ChartValueExtents extents, ChartAxisUnits units, double? crossingValue, double autoTickTargetCount, bool hasMajorGridlineElement, ChartAxisTickPolicy tickPolicy, PptxRenderContext? context = null)
    {
        // Office minor intervals subdivide the selected major interval into five
        // parts, unless a source minor unit overrides them. A present major
        // gridline element reserves its levels even when noFill hides its paint;
        // an absent element leaves coincident minor levels visible.
        IReadOnlyList<double> majorValues = hasMajorGridlineElement
            ? GetChartAxisTickValuesCore(extents, units.MajorUnit, includeEndpoints: true, autoTickTargetCount, tickPolicy, context: context)
            : Array.Empty<double>();
        double span = extents.Max - extents.Min;
        double majorUnit = ResolveChartAxisTickUnit(span > 0d ? span : 1d, units.MajorUnit, autoTickTargetCount);
        double minorUnit = units.MinorUnit is { } authored && double.IsFinite(authored) && authored > 0d ? authored : majorUnit / 5d;
        IReadOnlyList<double> minorValues = GetChartAxisTickValuesCore(extents, minorUnit, includeEndpoints: true, autoTickTargetCount, tickPolicy, context: context);
        var values = new List<double>(minorValues.Count);
        int majorIndex = 0;
        foreach (double value in minorValues)
        {
            context?.CancellationToken.ThrowIfCancellationRequested();
            // Both lists are sorted and bounded; merge their levels in linear
            // work rather than searching every major level for every minor.
            while (majorIndex < majorValues.Count && majorValues[majorIndex] < value - PptxChartMetricRules.AxisValueEpsilon)
            {
                majorIndex++;
            }

            bool overlapsMajor = majorIndex < majorValues.Count && Math.Abs(majorValues[majorIndex] - value) <= PptxChartMetricRules.AxisValueEpsilon;
            bool overlapsCrossing = crossingValue is { } crossing && Math.Abs(value - crossing) <= PptxChartMetricRules.AxisValueEpsilon;
            if (!overlapsMajor && !overlapsCrossing)
            {
                values.Add(value);
            }
        }

        return values;
    }

    private static double GetChartValuePlotRatio(ChartValueExtents extents, double value, bool reversed)
    {
        // A resolved fractional axis still occupies the complete plot. Only a
        // degenerate range needs the existing unit-span fallback.
        double span = extents.Max - extents.Min;
        double range = span > 0d ? span : 1d;
        double boundedValue = Math.Clamp(value, extents.Min, extents.Max);
        double ratio = (boundedValue - extents.Min) / range;
        return reversed ? 1d - ratio : ratio;
    }

    private static double ChartValueToPlotCoordinate(ChartValueExtents extents, double? value, double plotStart, double plotLength, bool reversed)
    {
        return plotStart + plotLength * GetChartValuePlotRatio(extents, value ?? 0d, reversed);
    }

    private static double ChooseChartAxisMajorUnit(double range, double tickTargetCount)
    {
        double target = Math.Max(range / Math.Max(1d, tickTargetCount), double.Epsilon);
        double magnitude = Math.Pow(PptxChartMetricRules.AxisNiceTickStepMaximum, Math.Floor(Math.Log10(target)));
        double normalized = target / magnitude;
        double nice = normalized <= PptxChartMetricRules.AxisNiceTickStepSmall
            ? PptxChartMetricRules.AxisNiceTickStepSmall
            : normalized <= PptxChartMetricRules.AxisNiceTickStepMedium
                ? PptxChartMetricRules.AxisNiceTickStepMedium
                : normalized <= PptxChartMetricRules.AxisNiceTickStepLarge
                    ? PptxChartMetricRules.AxisNiceTickStepLarge
                    : PptxChartMetricRules.AxisNiceTickStepMaximum;
        return nice * magnitude;
    }

    private static double GetNiceChartAxisMin(double dataMin, double dataMax)
    {
        if (dataMin >= 0d)
        {
            return dataMin;
        }

        double range = dataMax - dataMin;
        if (Math.Abs(range) < PptxChartMetricRules.AxisValueEpsilon)
        {
            return dataMin;
        }

        double unit = ChooseChartAxisMajorUnit(range, PptxChartMetricRules.AxisNiceTickTargetCount);
        double niceMin = Math.Floor(dataMin / unit) * unit;
        return niceMin < dataMax ? niceMin : dataMin;
    }

    private static double GetNiceChartAxisMax(double dataMax, double dataMin, double tickTargetCount, bool useNearMaximumHeadroom, double nearMaximumHeadroomRatio, bool preferUnitOneOverTwo = false)
    {
        if (Math.Abs(dataMax) < PptxChartMetricRules.AxisValueEpsilon && Math.Abs(dataMin) < PptxChartMetricRules.AxisValueEpsilon)
        {
            return 1d;
        }

        double range = dataMax - Math.Min(0d, dataMin);
        if (Math.Abs(range) < PptxChartMetricRules.AxisValueEpsilon)
        {
            return dataMax > 0d ? dataMax * PptxChartMetricRules.AxisSingleValueHeadroomFactor : 1d;
        }

        double unit = ChooseChartAxisMajorUnit(range, tickTargetCount);
        // Bubble/scatter bounds never nice to a unit of 2: cached Office references over
        // dataMax 5.5-9.5 all ceiling with unit 1 (maxima 6, 7, 9, 9, 10 with the shared
        // headroom rule), while unit 2 overshoots to even maxima. Other chart kinds keep
        // the shared nicing untouched.
        if (preferUnitOneOverTwo && unit == 2d)
        {
            unit = 1d;
        }

        double niceMax = Math.Ceiling(dataMax / unit) * unit;
        if (niceMax < dataMax + PptxChartMetricRules.AxisValueEpsilon)
        {
            return niceMax + unit;
        }

        if (useNearMaximumHeadroom &&
            niceMax > 0d &&
            dataMax > 0d &&
            dataMax / niceMax >= nearMaximumHeadroomRatio)
        {
            return niceMax + unit;
        }

        return niceMax;
    }
}
