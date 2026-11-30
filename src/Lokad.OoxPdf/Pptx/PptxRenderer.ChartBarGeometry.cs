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
    private static ChartValueExtents GetCartesianChartDataExtents(
        IReadOnlyList<ChartIndexedNumberVector> series, bool stacked, bool percentStacked)
    {
        if (percentStacked)
        {
            return new ChartValueExtents(0d, 1d);
        }

        IReadOnlyList<IReadOnlyList<double?>> denseSeries = DensifyChartValueSeries(series);
        (double min, double max) = stacked
            ? GetStackedPointValueExtents(denseSeries)
            : GetClusteredPointValueExtents(denseSeries);
        return new ChartValueExtents(min, max);
    }

    private static (double Min, double Max) GetClusteredPointValueExtents(IReadOnlyList<IReadOnlyList<double?>> series)
    {
        double maxValue = Math.Max(0d, series.SelectMany(values => values).OfType<double>().DefaultIfEmpty(0d).Max());
        double minValue = Math.Min(0d, series.SelectMany(values => values).OfType<double>().DefaultIfEmpty(0d).Min());
        return (minValue, maxValue);
    }

    private static (double Min, double Max) GetStackedPointValueExtents(
        IReadOnlyList<IReadOnlyList<double?>> series, bool percentStacked = false)
    {
        if (series.Count == 0) return (0d, 0d);
        int categoryCount = Math.Max(1, series.Max(values => values.Count));
        double minValue = 0d;
        double maxValue = 0d;
        for (int category = 0; category < categoryCount; category++)
        {
            var totals = ReadBarCategoryTotals(series, category, percentStacked);
            maxValue = Math.Max(maxValue, percentStacked ? totals.ScaleTotal(totals.Positive) : totals.Positive);
            minValue = Math.Min(minValue, percentStacked ? totals.ScaleTotal(totals.Negative) : totals.Negative);
        }

        return (minValue, maxValue);
    }

    private static double GetStackedBarWidth(double categoryBand, double gapWidthPercent)
    {
        return Math.Max(0.5d, categoryBand * 100d / (100d + Math.Max(0d, gapWidthPercent)));
    }

    // A cluster contains one bar per series and one overlap-adjusted step between
    // adjacent bars. Gap width is measured in bar widths outside the cluster.
    private static double GetClusteredBarWidth(double categoryBand, int seriesCount, double gapWidthPercent, double overlapPercent)
    {
        int count = Math.Max(1, seriesCount);
        return Math.Max(0.5d, categoryBand * 100d / (100d * count + Math.Max(0d, gapWidthPercent) - (count - 1d) * overlapPercent));
    }

    private static double GetClusteredBarStep(double barWidth, double overlapPercent)
    {
        return Math.Max(0d, barWidth * (1d - overlapPercent / 100d));
    }

    private static double GetCategoryPositiveTotal(IReadOnlyList<IReadOnlyList<double?>> series, int category, bool percentStacked)
    {
        if (!percentStacked)
        {
            return 1d;
        }

        double total = 0d;
        foreach (IReadOnlyList<double?> values in series)
        {
            if (category < values.Count && values[category] is { } value)
            {
                total += Math.Max(0d, value);
            }
        }

        return total == 0d ? 1d : total;
    }

    // A percent bar/column's signed segments share the sum of absolute values.
    // Line and area stacking use their own existing normalization rules.
    private readonly record struct BarCategoryTotals(double Positive, double Negative, double ValueScale)
    {
        public double ScaleTotal(double value) => Positive == 0d && Negative == 0d ? 0d : value / (Positive - Negative);
        public double ScaleValue(double value) => ScaleTotal(value / ValueScale);
    }

    private static BarCategoryTotals ReadBarCategoryTotals(
        IReadOnlyList<IReadOnlyList<double?>> series, int category, bool percentStacked)
    {
        var totals = Sum(1d);
        if (!percentStacked || double.IsFinite(totals.Positive - totals.Negative)) return totals;

        // Rescale only when a sum of finite values overflows. All three
        // consumers continue to use the same denominator and proportions.
        double scale = 0d;
        foreach (var values in series)
        {
            if (category < values.Count && values[category] is { } value)
                scale = Math.Max(scale, Math.Abs(value));
        }
        return Sum(scale);

        BarCategoryTotals Sum(double valueScale)
        {
            double positive = 0d, negative = 0d;
            foreach (var values in series)
            {
                if (category >= values.Count || values[category] is not { } value) continue;
                if (value >= 0d) positive += value / valueScale;
                else negative += value / valueScale;
            }
            return new(positive, negative, valueScale);
        }
    }

    private static BarCategoryTotals[] ReadPercentBarCategoryTotals(IReadOnlyList<IReadOnlyList<double?>> series, int categoryCount)
    {
        var totals = new BarCategoryTotals[categoryCount];
        for (int category = 0; category < totals.Length; category++)
            totals[category] = ReadBarCategoryTotals(series, category, percentStacked: true);
        return totals;
    }

    private static double NormalizeStackedValue(double value, double positiveTotal, bool percentStacked)
    {
        return percentStacked && value > 0d ? value / positiveTotal : value;
    }

    private static (double Start, double End) ResolveStackedBarSegmentValues(
        double[] positiveValues, double[] negativeValues, int category, double value)
    {
        double[] stack = value >= 0d ? positiveValues : negativeValues;
        double start = stack[category];
        double end = start + value;
        stack[category] = end;
        return (start, end);
    }
}
