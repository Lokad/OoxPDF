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
    private static void RenderRadarChart(PdfGraphicsBuilder graphics, PptxTheme theme, PptxColorMap colorMap, ChartColorPalette chartPalette, ChartRadarLayout layout, IReadOnlyList<double?[]> series, IReadOnlyList<ChartSeriesFill?> seriesFills, IReadOnlyList<ChartSeriesStroke?> seriesStrokes, IReadOnlyList<bool> seriesLineHidden, ChartValueExtents extents, IReadOnlyList<double> ticks, int? chartStyleId, PptxSceneChartDisplayBlanksAs displayBlanksAs, PptxRenderContext? context = null)
    {
        ChartPolarGeometry geometry = layout.Geometry;
        int pointCount = layout.PointCount;
        var points = new (double X, double Y)[pointCount];

        if (layout.IsFilled)
        {
            for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++)
            {
                double?[] values = series[seriesIndex];
                if (values.Length == 0) continue;
                PrepareSeriesPolygon(values);
                // RV04: effective-style-18 filled-radar series paint a vertical theme-relative
                // gradient sampled from the Office reference; other styles and explicit
                // fills keep the flat polygon.
                ChartSeriesFill fill = ChartSeriesColor(theme, colorMap, chartPalette, seriesIndex, seriesFills, 1d);
                graphics.SaveState();
                graphics.SetAlpha(fill.Alpha, 1d);
                if ((seriesIndex < seriesFills.Count ? seriesFills[seriesIndex] : null) is null &&
                    TryReadStyle18SeriesGradient(chartStyleId, fill.Color, out IReadOnlyList<PdfShadingStop>? gradientStops) &&
                    gradientStops is not null)
                {
                    PaintRadarSeriesGradient(graphics, points, gradientStops);
                }
                else
                {
                    graphics.SetFillRgb(fill.Color.Red, fill.Color.Green, fill.Color.Blue);
                    graphics.FillPolygon(points);
                }
                graphics.RestoreState();
            }
        }

        // RV04: series fills paint before grid spokes so spokes stay visible over filled polygons.

        SetChartStroke(graphics, RadarGridlineDefaultStroke);
        bool hasGridPath = false;
        foreach (double tickValue in ticks)
        {
            double tickRatio = GetChartValuePlotRatio(extents, tickValue, false);
            if (tickRatio <= PptxChartMetricRules.AxisValueEpsilon)
            {
                continue;
            }

            AppendRadarPolygonEdgeSegments(geometry.Radius * tickRatio);
            hasGridPath = true;
        }
        if (hasGridPath)
        {
            graphics.StrokeCurrentPath();
        }

        // Keep the repeated first spoke in the calibrated path.
        for (int i = 0; i <= pointCount; i++)
        {
            (double x, double y) = RadarPoint(i % pointCount, geometry.Radius);
            graphics.MoveTo(geometry.CenterX, geometry.CenterY);
            graphics.LineTo(x, y);
        }
        graphics.StrokeCurrentPath();

        for (int seriesIndex = 0; seriesIndex < series.Count; seriesIndex++)
        {
            double?[] values = series[seriesIndex];
            if (values.Length == 0) continue;

            // Office omits the polygon outline on filled radars without an explicit line;
            // marker radars use the default outline unless the series explicitly suppresses it.
            bool hasExplicitStroke = seriesIndex < seriesStrokes.Count && seriesStrokes[seriesIndex] is not null;
            if ((!layout.IsFilled || hasExplicitStroke) && !IsLineHiddenSeries(seriesIndex, seriesLineHidden))
            {
                PrepareSeriesPolygon(values);
                ChartSeriesStroke stroke = ResolveRadarSeriesStroke(theme, colorMap, chartPalette, seriesStrokes, seriesIndex);
                if (stroke.Alpha < 1d)
                {
                    graphics.SaveState();
                    graphics.SetAlpha(1d, stroke.Alpha);
                }

                SetChartStroke(graphics, stroke);
                int firstMissing = -1;
                if (!layout.IsFilled && displayBlanksAs != PptxSceneChartDisplayBlanksAs.Zero)
                {
                    int sourceCount = Math.Min(values.Length, pointCount);
                    firstMissing = Array.FindIndex(values, 0, sourceCount, static value => value is null);
                    if (firstMissing < 0 && sourceCount < pointCount)
                        firstMissing = sourceCount;
                }

                if (firstMissing < 0)
                {
                    AppendSeriesPolyline(0, pointCount, close: true);
                    graphics.StrokeCurrentPath();
                }
                else if (AppendSparseSeriesPolyline(values, firstMissing))
                {
                    graphics.StrokeCurrentPath();
                }

                if (stroke.Alpha < 1d)
                {
                    graphics.RestoreState();
                }
            }
        }

        void PrepareSeriesPolygon(double?[] values)
        {
            for (int i = 0; i < pointCount; i++)
            {
                context?.CancellationToken.ThrowIfCancellationRequested();
                double value = i < values.Length && values[i] is { } pointValue ? Math.Max(0d, pointValue) : 0d;
                points[i] = RadarPoint(i, GetChartValuePlotRatio(extents, value, false) * geometry.Radius);
            }
        }

        (double X, double Y) RadarPoint(int index, double radius)
        {
            double angle = GetRadarPointAngle(index, pointCount);
            return (geometry.CenterX + Math.Cos(angle) * radius, geometry.CenterY + Math.Sin(angle) * radius);
        }

        bool AppendSparseSeriesPolyline(double?[] values, int firstMissing)
        {
            if (displayBlanksAs == PptxSceneChartDisplayBlanksAs.Span)
            {
                int surviving = firstMissing;
                int sourceCount = Math.Min(values.Length, pointCount);
                for (int i = firstMissing + 1; i < sourceCount; i++)
                {
                    context?.CancellationToken.ThrowIfCancellationRequested();
                    if (values[i].HasValue)
                        points[surviving++] = points[i];
                }

                if (surviving < 2) return false;
                AppendSeriesPolyline(0, surviving, close: surviving > 2);
                return true;
            }

            // End the circular scan on a missing slot so a run can cross slot zero.
            int index = firstMissing;
            int runStart = 0;
            int runLength = 0;
            bool appended = false;
            for (int i = 0; i < pointCount; i++)
            {
                context?.CancellationToken.ThrowIfCancellationRequested();
                index = (index + 1) % pointCount;
                if (index < values.Length && values[index].HasValue)
                {
                    if (runLength == 0) runStart = index;
                    runLength++;
                    continue;
                }

                if (runLength > 1)
                {
                    AppendSeriesPolyline(runStart, runLength, close: false);
                    appended = true;
                }
                runLength = 0;
            }
            return appended;
        }

        void AppendSeriesPolyline(int start, int count, bool close)
        {
            if (count == 0) return;
            graphics.MoveTo(points[start].X, points[start].Y);
            for (int i = 1; i < count; i++)
            {
                var (x, y) = points[(start + i) % pointCount];
                graphics.LineTo(x, y);
            }
            if (close) graphics.LineTo(points[start].X, points[start].Y);
        }

        void AppendRadarPolygonEdgeSegments(double radius)
        {
            for (int i = 0; i < pointCount; i++)
            {
                points[i] = RadarPoint(i, radius);
            }

            for (int i = 0; i < points.Length; i++)
            {
                (double X, double Y) start = points[i];
                (double X, double Y) end = points[(i + 1) % points.Length];
                graphics.MoveTo(start.X, start.Y);
                graphics.LineTo(end.X, end.Y);
            }
        }

    }

    private static ChartSeriesStroke ResolveRadarSeriesStroke(PptxTheme theme, PptxColorMap colorMap,
        ChartColorPalette palette, IReadOnlyList<ChartSeriesStroke?> strokes, int index)
    {
        ChartSeriesStroke stroke = ChartSeriesStrokeColor(theme, colorMap, palette, index, strokes,
            PptxChartMetricRules.RadarSeriesOutlineWidth);
        return index < strokes.Count && strokes[index] is not null
            ? stroke
            : stroke with { Color = ApplyUnstyledLineStrokeTint(stroke.Color) };
    }

    // Effective-style-18 series recipe: a vertical light-to-dark gradient. The top stop
    // resolves through DeriveRadarLightStop (per-channel rank derivation over the 109-face
    // PowerPoint 16.0 corpus in artifacts/rv04radar; mid channels above max 160 keep the
    // legacy affine top). The bottom stop resolves through DeriveRadarDarkStop,
    // byte-exact on all 16 faces of the same corpus (the old linear bottom missed dark
    // bases by up to 18 levels).
    private static bool TryReadStyle18SeriesGradient(int? chartStyleId, RgbColor baseColor, out IReadOnlyList<PdfShadingStop>? stops)
    {
        stops = null;
        if (chartStyleId != 18)
        {
            return false;
        }

        stops = RadarSeriesGradientStops(baseColor);
        return true;
    }

    // RV04: derived radar dark stop. Corpus: 16 PowerPoint 16.0 (base, dark) pairs with
    // dark extracted from Office sampled-shading nadirs (artifacts/rv04radar): dark is a
    // 1.298 saturation stretch about the face lightness, clipped to byte range. The 1.3
    // value is excluded by the series-1 rounding boundaries (62.5 would round to 62 and
    // 205.5 to 206 against Office 63 and 205); 1.298 sits mid-window of the
    // Office-consistent interval and agrees byte-exactly on every face. Pure, gray and
    // extreme channels resolve through the same clip, so no table is needed.
    internal static RgbColor DeriveRadarDarkStop(RgbColor baseColor)
    {
        double lightness = (System.Math.Max(baseColor.Red, System.Math.Max(baseColor.Green, baseColor.Blue)) +
            System.Math.Min(baseColor.Red, System.Math.Min(baseColor.Green, baseColor.Blue))) / 2d;
        return new RgbColor(
            DeriveRadarDarkChannel(baseColor.Red, lightness),
            DeriveRadarDarkChannel(baseColor.Green, lightness),
            DeriveRadarDarkChannel(baseColor.Blue, lightness));
    }

    // RV04: derived radar light stop. Corpus: 109 PowerPoint 16.0 (base, light)
    // pairs with light extracted from Office sampled-shading endpoints
    // (artifacts/rv04radar). Per-channel rank mapping about the face lightness
    // L=(max+min)/2: gray faces follow 188+0.0019L+0.001023L-squared (exact on
    // all 9); min channels follow the min-0 quadratic 187.86-0.0135L-0.00512L-
    // squared plus min*L*c(min,L) with c=0.00632372-0.0000109710L+0.0000103250min
    // (every corpus row within 1 level); max channels follow the C0 quadratic
    // 188-0.025M+0.0025M-squared minus 0.03125min+0.000977min-squared (within 1
    // on every unclipped face); mid channels interpolate t-to-the-e with
    // e=1.413+0.004607range-0.00403L. Mid channels above max 160 keep the
    // legacy affine top (the clipped max endpoint breaks the interpolation
    // there; clip-regime derivation queued separately). Byte-exact on 42 corpus
    // faces with documented plus-minus-1 classes elsewhere.
    internal static RgbColor DeriveRadarLightStop(RgbColor baseColor)
    {
        int minimum = Math.Min(baseColor.Red, Math.Min(baseColor.Green, baseColor.Blue));
        int maximum = Math.Max(baseColor.Red, Math.Max(baseColor.Green, baseColor.Blue));
        double lightness = (maximum + minimum) / 2d;
        if (minimum == maximum)
        {
            byte gray = PptxColorResolver.ToByte(188d + 0.0019d * lightness + 0.001023d * lightness * lightness);
            return new RgbColor(gray, gray, gray);
        }

        double liftSlope = 0.00632372d - 0.0000109710d * lightness + 0.0000103250d * minimum;
        byte minimumLight = minimum == 0
            ? PptxColorResolver.ToByte(187.86d - 0.0135d * lightness - 0.00512d * lightness * lightness)
            : PptxColorResolver.ToByte(187.86d - 0.0135d * lightness - 0.00512d * lightness * lightness + minimum * lightness * liftSlope);
        byte maximumLight = PptxColorResolver.ToByte(188d - 0.025d * maximum + 0.0025d * maximum * maximum - 0.03125d * minimum - 0.000977d * minimum * minimum);
        double exponent = 1.413d + 0.004607d * (maximum - minimum) - 0.00403d * lightness;
        return new RgbColor(
            DeriveRadarLightChannel(baseColor.Red, minimum, maximum, minimumLight, maximumLight, exponent),
            DeriveRadarLightChannel(baseColor.Green, minimum, maximum, minimumLight, maximumLight, exponent),
            DeriveRadarLightChannel(baseColor.Blue, minimum, maximum, minimumLight, maximumLight, exponent));
    }

    private static byte DeriveRadarLightChannel(byte channel, int minimum, int maximum, byte minimumLight, byte maximumLight, double exponent)
    {
        if (channel == minimum)
        {
            return minimumLight;
        }

        if (channel == maximum)
        {
            return maximumLight;
        }

        if (maximum > 160)
        {
            return RadarLegacyTopChannel(channel);
        }

        double position = (channel - minimum) / (double)(maximum - minimum);
        return PptxColorResolver.ToByte(minimumLight + (maximumLight - minimumLight) * Math.Pow(position, exponent));
    }

    // RV04: one interior radar knot at the shared position: per-channel values
    // follow rank laws in (dark, span) space, so knots stay consistent with the
    // derived endpoints by construction. S is clamped to the unit interval.
    private static PdfShadingStop RadarGradientKnot(RgbColor baseColor, RgbColor top, RgbColor bottom, int minimum, int maximum, double position)
    {
        return new PdfShadingStop(position,
            RadarKnotChannel(baseColor.Red, top.Red, bottom.Red, minimum, maximum, position),
            RadarKnotChannel(baseColor.Green, top.Green, bottom.Green, minimum, maximum, position),
            RadarKnotChannel(baseColor.Blue, top.Blue, bottom.Blue, minimum, maximum, position));
    }

    private static byte RadarKnotChannel(byte channel, byte light, byte dark, int minimum, int maximum, double position)
    {
        int span = light - dark;
        double shape;
        if (channel == minimum && minimum <= 16)
        {
            shape = position <= 0.25d ? 0.932d : position <= 0.5d ? 0.727d : 0.408d;
        }
        else if (channel == minimum)
        {
            shape = position <= 0.25d ? 0.85762d + 0.0004266d * span : position <= 0.5d ? 0.45251d + 0.001574d * span : -0.02107d + 0.0023557d * span;
        }
        else if (channel == maximum)
        {
            shape = position <= 0.25d ? 0.84444d + 0.0004858d * span : position <= 0.5d ? 0.4499d + 0.0013903d * span : 0.09789d + 0.0010169d * span;
        }
        else
        {
            shape = position <= 0.25d ? 0.84904d + 0.0004757d * span : position <= 0.5d ? 0.45559d + 0.0014421d * span : 0.06242d + 0.0014961d * span;
        }

        shape = Math.Clamp(shape, 0d, 1d);
        return PptxColorResolver.ToByte(dark + shape * span);
    }

    // RV04: radar series gradient stops: a five-stop forward stitch (light, q1,
    // mid, q3, dark at quarter offsets) matching the visible half of the Office
    // symmetric profile. Interior knots resolve per-channel rank laws over the
    // 109-face corpus (artifacts/rv04radar): min-small (min<=16) min channels use
    // the universal 0.932/0.727/0.408 profile; other min channels, max channels and
    // mid channels use span-linear laws per slice. Faces above max 192 keep the
    // legacy two-stop (clip regime queued separately). Endpoints ride the shipped
    // light/dark derivation, so knots stay consistent with them by construction.
    internal static IReadOnlyList<PdfShadingStop> RadarSeriesGradientStops(RgbColor baseColor)
    {
        RgbColor top = DeriveRadarLightStop(baseColor);
        RgbColor bottom = DeriveRadarDarkStop(baseColor);
        int minimum = Math.Min(baseColor.Red, Math.Min(baseColor.Green, baseColor.Blue));
        int maximum = Math.Max(baseColor.Red, Math.Max(baseColor.Green, baseColor.Blue));
        if (maximum > 192)
        {
            return
            [
                new PdfShadingStop(0d, top.Red, top.Green, top.Blue),
                new PdfShadingStop(1d, bottom.Red, bottom.Green, bottom.Blue),
            ];
        }

        return
        [
            new PdfShadingStop(0d, top.Red, top.Green, top.Blue),
            RadarGradientKnot(baseColor, top, bottom, minimum, maximum, 0.25d),
            RadarGradientKnot(baseColor, top, bottom, minimum, maximum, 0.5d),
            RadarGradientKnot(baseColor, top, bottom, minimum, maximum, 0.75d),
            new PdfShadingStop(1d, bottom.Red, bottom.Green, bottom.Blue),
        ];
    }


    private static byte RadarLegacyTopChannel(byte channel)
    {
        return PptxColorResolver.ToByte(channel * 0.88d + 255d * 0.315d);
    }

    private static byte DeriveRadarDarkChannel(byte channel, double lightness)
    {
        double staged = lightness + 1.298d * (channel - lightness);
        return PptxColorResolver.ToByte(staged);
    }

    private static void PaintRadarSeriesGradient(PdfGraphicsBuilder graphics, (double X, double Y)[] points, IReadOnlyList<PdfShadingStop> stops)
    {
        if (points.Length == 0)
        {
            return;
        }

        double minY = points[0].Y;
        double maxY = points[0].Y;
        double centerX = 0d;
        foreach (var (x, y) in points)
        {
            minY = Math.Min(minY, y);
            maxY = Math.Max(maxY, y);
            centerX += x;
        }

        if (maxY - minY <= 0.001d || stops.Count == 0)
        {
            PdfShadingStop flat = stops.Count == 0 ? new PdfShadingStop(0d, 0, 0, 0) : stops[0];
            graphics.SetFillRgb(flat.Red, flat.Green, flat.Blue);
            graphics.FillPolygon(points);
            return;
        }

        centerX /= points.Length;
        graphics.ClipPolygon(points);
        graphics.PaintAxialShading(centerX, maxY, centerX, minY, stops);
    }

    private static double GetRadarPointAngle(int index, int pointCount)
    {
        return Math.PI / 2d - index * Math.PI * 2d / pointCount;
    }

    private static async ValueTask<List<TextRun>> PrepareRadarCategoryLabelsAsync(
        PptxTheme theme,
        ChartRadarLayout layout,
        PptxSceneChart sceneChart,
        PptxSceneChartAxis? sceneAxis,
        IReadOnlyList<ChartIndexedTextPoint?> labels,
        PresentationFontResolver? fontResolver)
    {
        if (labels.Count == 0)
        {
            return [];
        }

        ChartTextStyle style = ReadSceneChartTextStyle(theme, sceneChart, sceneAxis, fallbackFontSize: PptxChartMetricRules.CategoryAxisFallbackFontSize, chartStyleRole: "categoryAxis");
        int pointCount = Math.Max(labels.Count, layout.PointCount);
        var textMeasurer = new ChartTextMeasurer(fontResolver, kerningEnabled: false);
        var runs = new List<TextRun>(labels.Count);
        for (int i = 0; i < labels.Count; i++)
        {
            string? label = labels[i]?.Text;
            if (string.IsNullOrWhiteSpace(label))
            {
                continue;
            }

            await textMeasurer.PrepareAsync(label, style).ConfigureAwait(false);
            ChartRadarLabelFrame frame = ResolveRadarCategoryLabelFrame(layout, label, style, textMeasurer, i, pointCount);
            runs.Add(CreateChartLabelRun(label, frame.X, frame.Y, frame.Width, frame.Height, layout.CaptionClip, style, frame.Alignment, kerningEnabled: false));
        }

        return runs;
    }

    private static ChartRadarLabelFrame ResolveRadarCategoryLabelFrame(ChartRadarLayout layout, string label, ChartTextStyle style, ChartTextMeasurer textMeasurer, int index, int pointCount)
    {
        ChartPolarGeometry geometry = layout.Geometry;
        double fontSize = style.FontSize;
        double height = fontSize * PptxChartMetricRules.AxisLabelHeightFactor;
        ChartRadarLabelRules labelRules = layout.LabelRules;
        // Gaps key off the web-side length (exact inverse of the web construction);
        // manual-plot webs reuse their legacy radius here (Office manual layout open).
        double webSide = 2d * (geometry.Radius + PptxChartMetricRules.RadarWebRadiusPenHalf);
        double verticalGap = webSide * labelRules.CategoryVerticalGapSideFactor + fontSize * labelRules.CategoryVerticalGapFontFactor;
        double horizontalGap = webSide * labelRules.CategoryHorizontalGapSideFactor;
        double angle = GetRadarPointAngle(index, pointCount);
        double cosine = Math.Cos(angle);
        double anchorX = geometry.CenterX + cosine * (geometry.Radius + horizontalGap);
        double anchorY = geometry.CenterY + Math.Sin(angle) * (geometry.Radius + verticalGap);
        double width = Math.Max(fontSize * 2d, textMeasurer.Measure(label, style) + fontSize);
        TextAlignment alignment = cosine > 0.25d
            ? TextAlignment.Left
            : cosine < -0.25d
                ? TextAlignment.Right
                : TextAlignment.Center;
        double x = alignment switch
        {
            TextAlignment.Left => anchorX,
            TextAlignment.Right => anchorX - width,
            _ => anchorX - width / 2d
        };
        double y = ResolveRadarCategoryLabelBaselineY(anchorY, angle, height, labelRules);
        return new ChartRadarLabelFrame(x, y, width, height, alignment);
    }

    private static double ResolveRadarCategoryLabelBaselineY(double anchorY, double angle, double labelHeight, ChartRadarLabelRules labelRules)
    {
        double sine = Math.Sin(angle);
        double baselineFactor = labelRules.CategoryBaselineBaseFactor +
            labelRules.CategoryBaselineSineFactor * sine +
            labelRules.CategoryBaselineSineSquaredFactor * sine * sine;
        return anchorY + labelHeight * baselineFactor;
    }

    private static async ValueTask<List<TextRun>> PrepareRadarValueAxisLabelsAsync(
        PptxTheme theme,
        ChartRadarLayout layout,
        PptxSceneChart sceneChart,
        PptxSceneChartAxis? sceneAxis,
        ChartValueExtents extents,
        IReadOnlyList<double> ticks,
        PresentationFontResolver? fontResolver)
    {
        if (ticks.Count == 0) return [];
        ChartTextStyle style = ReadSceneChartTextStyle(theme, sceneChart, sceneAxis, fallbackFontSize: PptxChartMetricRules.ValueAxisFallbackFontSize, chartStyleRole: "valueAxis");
        var textMeasurer = new ChartTextMeasurer(fontResolver, kerningEnabled: false);
        var runs = new List<TextRun>(ticks.Count);
        foreach (double tickValue in ticks)
        {
            double ratio = GetChartValuePlotRatio(extents, tickValue, false);
            string label = FormatSceneChartAxisLabel(tickValue, sceneAxis, sceneChart.Options.Date1904 == true, null);
            await textMeasurer.PrepareAsync(label, style).ConfigureAwait(false);
            ChartRadarLabelFrame frame = ResolveRadarValueAxisLabelFrame(layout, label, style, textMeasurer, ratio);
            runs.Add(CreateChartLabelRun(label, frame.X, frame.Y, frame.Width, frame.Height, layout.CaptionClip, style, frame.Alignment, kerningEnabled: false));
        }

        return runs;
    }

    private static ChartRadarLabelFrame ResolveRadarValueAxisLabelFrame(ChartRadarLayout layout, string label, ChartTextStyle style, ChartTextMeasurer textMeasurer, double ratio)
    {
        ChartPolarGeometry geometry = layout.Geometry;
        double fontSize = style.FontSize;
        double height = fontSize * PptxChartMetricRules.AxisLabelHeightFactor;
        ChartRadarLabelRules labelRules = layout.LabelRules;
        double width = Math.Max(
            fontSize * labelRules.ValueWidthFactor,
            textMeasurer.Measure(label, style) + fontSize * PptxChartMetricRules.ValueAxisLabelPaddingFactor);
        double x = geometry.CenterX - width - fontSize * labelRules.ValueGapFactor;
        double y = ResolveRadarValueAxisLabelBaselineY(layout, ratio, height);
        return new ChartRadarLabelFrame(x, y, width, height, TextAlignment.Right);
    }

    private static double ResolveRadarValueAxisLabelBaselineY(ChartRadarLayout layout, double ratio, double labelHeight)
    {
        return layout.Geometry.CenterY + layout.Geometry.Radius * ratio - labelHeight * layout.LabelRules.ValueBaselineOffsetFactor;
    }
}
