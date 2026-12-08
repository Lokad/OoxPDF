using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static async ValueTask RenderPieDataLabelsAsync(PptxTheme theme, PptxColorMap colorMap, PdfGraphicsBuilder graphics, ChartColorPalette chartPalette, ChartPolarLayout layout, ChartPlotBox placementBox, IReadOnlyList<ChartIndexedPieSlice> slices, double total, IReadOnlyDictionary<int, ChartSeriesFill> pointFills, IReadOnlyDictionary<int, double> pointExplosions, double holeSize, double firstSliceAngle, string? valueFormatCode, ChartDataLabelOptions labelOptions, ChartIndexedTextVector categoryLabels, IReadOnlyList<string> seriesNames, PresentationFontResolver? fontResolver, List<PdfFontResource> chartFonts, PptxRenderContext context, PptxSceneChart? chart, List<PdfLinkAnnotation> linkAnnotations, HashSet<string> reportedHyperlinkIds, Action<OoxPdfDiagnostic>? diagnosticSink = null, ChartFrameBox? outsidePieFrame = null)
    {
        if (!labelOptions.HasVisibleText || total <= 0d)
        {
            return;
        }

        ChartPlotBox plotBox = layout.PlotBox;
        ChartPolarGeometry geometry = layout.Geometry;
        double labelRadius = geometry.Radius * (holeSize > 0d ? Math.Max(PptxChartMetricRules.PieDataLabelRadiusRatio, (1d + holeSize) / 2d) : PptxChartMetricRules.PieAutoDataLabelRadiusRatio);
        double labelWidth = Math.Max(PptxChartMetricRules.PieDataLabelMinimumWidth, geometry.Radius * PptxChartMetricRules.PieDataLabelWidthRatio);
        var runs = new List<TextRun>(slices.Count);
        var paints = new List<PolarLabelPaint>(slices.Count);
        List<ChartTextRunLink>? labelLinks = chart?.Relationships is null ? null : new List<ChartTextRunLink>();
        Dictionary<int, string> categoryLabelIndex = BuildCategoryLabelIndex(categoryLabels);
        // Office draws leader lines only for same-side narrow manual pie labels (the
        // box center sits on the wedge half and the box fits 85.3pt): one leader on
        // the base probes (Gamma/West), two on rotated small-factor probes
        // (Beta+Gamma), none when the same-side box runs wide (graded/long-Gamma).
        foreach (var (slice, _, _, mid) in EnumeratePieSliceAngles(slices, total, firstSliceAngle))
        {
            ChartDataLabelOptions effectiveOptions = ResolveChartDataLabelOptions(labelOptions, slice.Index);
            if (!effectiveOptions.HasVisibleText)
            {
                continue;
            }

            ChartTextStyle style = ResolveChartDataLabelTextStyle(theme, colorMap, effectiveOptions);
            double fontSize = style.FontSize;
            double labelHeight = fontSize * PptxChartMetricRules.PieDataLabelHeightFactor;
            double explosion = pointExplosions.TryGetValue(slice.Index, out double offset) ? Math.Clamp(offset, 0d, 1d) * geometry.Radius * PptxChartMetricRules.PieExplosionLabelRadiusRatio : 0d;
            double labelX = geometry.CenterX + Math.Cos(mid) * (labelRadius + explosion) - labelWidth / 2d;
            double labelY = geometry.CenterY + Math.Sin(mid) * (labelRadius + explosion) - labelHeight / 2d;
            var labelParts = FormatCategoryDataLabelParts(slice.Value, 0, slice.Index, slice.WorkbookPoint,
                valueFormatCode, effectiveOptions, categoryLabelIndex, seriesNames, polarTotal: total);
            // Pie category-and-percentage labels have a line-break default in OOXML.
            string separator = holeSize == 0d && effectiveOptions is
            {
                Separator: null, ShowCategoryName: true, ShowPercent: true, ShowValue: false,
                ShowSeriesName: false, ShowBubbleSize: false, ShowCellRange: not true,
                CustomText: "", CustomTextRuns.Count: 0
            }
                ? "\n"
                : GetChartDataLabelSeparator(effectiveOptions);
            bool separateLines = separator == "\n";
            string wordSeparator = separateLines ? " " : separator;
            string label = string.Join(separator, labelParts);
            if (!string.IsNullOrEmpty(label))
            {
                // Factor-mode manuals resolve on a circle past the rim with content-tight
                // boxes clamped into the plot; out-of-range manuals fall back to auto,
                // edge-mode and layout-free labels keep the legacy path.
                List<ChartTextRunLayout[]>? pieWrapLines = null;
                double pieWrapLongest = 0d;
                if (labelParts.Count > 1 && effectiveOptions.CustomTextRuns.Count == 0 && separator.Length > 0 && separator.All(char.IsWhiteSpace))
                {
                    var pieWrapMeasurer = new ChartTextMeasurer(fontResolver);
                    var pieWrapTexts = new List<string>(labelParts.Count);
                    var pieWrapWidths = new List<double>(labelParts.Count);
                    var pieWrapSeps = new List<double>(labelParts.Count);
                    var forcedLineStarts = separateLines ? new HashSet<int>() : null;
                    double pieWrapSepWidth = (await pieWrapMeasurer.MeasureAsync(wordSeparator, style).ConfigureAwait(false));
                    double pieWrapCapWidth = plotBox.Width * PptxChartMetricRules.PieDataLabelWrapWidthFactor;
                    foreach (string part in labelParts)
                    {
                        if (string.IsNullOrWhiteSpace(part))
                        {
                            continue;
                        }
                        // Office wraps space-separated words first and chunks only overlong
                        // single words (G2 spaced name wraps [w][w][w][17%], never mid-word).
                        int firstWord = pieWrapTexts.Count;
                        foreach (string pieToken in part.Split(' ', StringSplitOptions.RemoveEmptyEntries))
                        {
                            double tokenWidth = Math.Max(0d, (await pieWrapMeasurer.MeasureAsync(pieToken, style).ConfigureAwait(false)));
                            if (tokenWidth <= 0d)
                            {
                                continue;
                            }
                            if (tokenWidth > pieWrapCapWidth && pieToken.Length > 1)
                            {
                                List<int> pieChunks = SplitPieLabelLongWord((await MeasurePieLabelCharsAsync(pieToken, style, pieWrapMeasurer).ConfigureAwait(false)), ComputePieLongWordSplitWidth(pieWrapCapWidth, pieWrapSepWidth));
                                int pieOffset = 0;
                                foreach (int pieChunkLength in pieChunks)
                                {
                                    pieWrapTexts.Add(pieToken.Substring(pieOffset, pieChunkLength));
                                    pieWrapWidths.Add(0d);
                                    pieWrapSeps.Add(0d);
                                    pieOffset += pieChunkLength;
                                }
                                pieWrapSeps[^1] = pieWrapSepWidth;
                            }
                            else
                            {
                                pieWrapTexts.Add(pieToken);
                                pieWrapWidths.Add(tokenWidth);
                                pieWrapSeps.Add(pieWrapSepWidth);
                            }
                        }
                        if (firstWord > 0 && firstWord < pieWrapTexts.Count)
                            forcedLineStarts?.Add(firstWord);
                    }
                    if (pieWrapSeps.Count > 0)
                    {
                        pieWrapSeps[^1] = 0d;
                    }
                    for (int pieMeasureIndex = 0; pieMeasureIndex < pieWrapTexts.Count; pieMeasureIndex++)
                    {
                        if (pieWrapWidths[pieMeasureIndex] <= 0d)
                        {
                            pieWrapWidths[pieMeasureIndex] = Math.Max(0d, (await pieWrapMeasurer.MeasureAsync(pieWrapTexts[pieMeasureIndex], style).ConfigureAwait(false)));
                        }
                    }
                    List<int[]> pieSplitLines = SplitPieLabelWordLines(pieWrapWidths, pieWrapSeps, pieWrapCapWidth, forcedLineStarts);
                    if (pieSplitLines.Count > 1)
                    {
                        var pieBuiltLines = new List<ChartTextRunLayout[]>(pieSplitLines.Count);
                        foreach (int[] pieLine in pieSplitLines)
                        {
                            var pieBuiltRuns = new List<ChartTextRunLayout>(pieLine.Length);
                            double pieLineWidth = 0d;
                            for (int piePosition = 0; piePosition < pieLine.Length; piePosition++)
                            {
                                int pieIndex = pieLine[piePosition];
                                pieBuiltRuns.Add(new ChartTextRunLayout(pieWrapTexts[pieIndex], style, pieWrapWidths[pieIndex]));
                                pieLineWidth += pieWrapWidths[pieIndex] + (piePosition < pieLine.Length - 1 ? pieWrapSeps[pieIndex] : 0d);
                            }
                            pieBuiltLines.Add(pieBuiltRuns.ToArray());
                            pieWrapLongest = Math.Max(pieWrapLongest, pieLineWidth);
                        }
                        pieWrapLines = pieBuiltLines;
                    }
                }
                ChartLayoutBox labelBox;
                bool pieManualBottomAnchor = false;
                double pieUnwrappedWidth = 0d;
                int pieManualLineCount = 1;
                bool pieIsFactorManual = TryGetPieManualLeaderFactorX(effectiveOptions.Layout, out _);
                bool outsideEndPlaced = false;
                if (pieIsFactorManual)
                {
                    double pieCircleGap = geometry.Radius * PptxChartMetricRules.PieManualLabelCircleGapRadiusFactor;
                    double pieCircleX = geometry.CenterX + Math.Cos(mid) * (geometry.Radius + explosion + pieCircleGap);
                    double pieCircleY = geometry.CenterY + Math.Sin(mid) * (geometry.Radius + explosion + pieCircleGap);
                    pieUnwrappedWidth = (await MeasurePieLabelPartsWidthAsync(labelParts, separator, style, fontResolver).ConfigureAwait(false));
                    double pieContentWidth = (pieWrapLines is not null && pieWrapLines.Count > 1 && pieWrapLongest > 0d)
                        ? pieWrapLongest
                        : pieUnwrappedWidth;
                    pieManualLineCount = pieWrapLines is not null && pieWrapLines.Count > 1 ? pieWrapLines.Count : 1;
                    double pieManualWidth = pieContentWidth + 2d * PptxChartMetricRules.PieManualLabelBoxSidePad;
                    double pieManualHeight = ComputePieManualLabelBoxHeight(fontSize, pieManualLineCount);
                    double pieSingleHeight = ComputePieManualLabelBoxHeight(fontSize, 1);
                    labelBox = ResolvePieManualDataLabelBox(plotBox, effectiveOptions.Layout, pieCircleX, pieCircleY, Math.Sin(mid), Math.Cos(mid), geometry.CenterX, pieManualWidth, pieManualHeight, pieSingleHeight);
                    pieManualBottomAnchor = true;
                }
                else if (effectiveOptions.Layout.HasLayout && (effectiveOptions.Layout.XModeKind == PptxSceneChartManualLayoutMode.Edge || effectiveOptions.Layout.YModeKind == PptxSceneChartManualLayoutMode.Edge))
                {
                    labelBox = ResolveDataLabelBox(plotBox, effectiveOptions, labelX, labelY, labelWidth, labelHeight);
                }
                else
                {
                    labelBox = new ChartLayoutBox(labelX, labelY, labelWidth, labelHeight);
                    if (outsidePieFrame is { } frame && layout.ExplosionReserve == 0d &&
                        effectiveOptions.PositionKind == PptxSceneChartDataLabelPosition.OutsideEnd &&
                        !effectiveOptions.Layout.HasLayout && effectiveOptions.ShapeStyle.IsEmpty &&
                        !effectiveOptions.ShowLegendKey && labelParts.Count == 1 &&
                        effectiveOptions.CustomTextRuns.Count == 0 && !HasChartLabelHardBreak(label) &&
                        (await ResolveExteriorPieLabelBoxAsync(label, style, fontResolver, geometry,
                            mid, frame, placementBox, labelHeight).ConfigureAwait(false)) is { } exterior)
                    {
                        labelBox = exterior;
                        outsideEndPlaced = true;
                    }
                }
                // Office draws leaders only for manual pie labels (the auto-radius
                // Office reference carries a leader style yet zero leader strokes for
                // its four auto labels); auto and edge-mode labels stay leaderless,
                // and mixed manual/auto interplay is unobserved.
                bool pieDrawLeader = pieIsFactorManual
                    && ShouldDrawPieManualLeaderLabel(labelBox.X + labelBox.Width / 2d, geometry.CenterX, Math.Cos(mid), pieUnwrappedWidth, plotBox.Width * PptxChartMetricRules.PieDataLabelWrapWidthFactor, plotBox.Width, plotBox.Height);
                Action? leader = pieDrawLeader
                    ? () => RenderPieDataLabelLeaderLine(graphics, geometry, mid, explosion, labelBox, effectiveOptions, fontSize, pieManualLineCount, pieManualBottomAnchor)
                    : null;
                ChartLayoutBox? keyBox = null;
                ChartSeriesFill? keyFill = null;
                double textX = labelBox.X;
                double textWidth = labelBox.Width;
                TextAlignment alignment = TextAlignment.Center;
                if (effectiveOptions.ShowLegendKey)
                {
                    double swatchSize = fontSize * PptxChartMetricRules.DataLabelLegendKeySizeFactor;
                    double swatchGap = fontSize * PptxChartMetricRules.DataLabelLegendKeyTextGapFactor;
                    double swatchY = labelBox.Y + Math.Max(0d, (labelBox.Height - swatchSize) / 2d);
                    ChartSeriesFill fill = pointFills.TryGetValue(slice.Index, out ChartSeriesFill explicitFill)
                        ? explicitFill
                        : new ChartSeriesFill(ChartPalette(chartPalette, theme, colorMap, slice.Index, slices.Count), 1d, null, null);
                    keyBox = new ChartLayoutBox(labelBox.X, swatchY, swatchSize, swatchSize);
                    keyFill = fill;
                    textX += swatchSize + swatchGap;
                    textWidth = Math.Max(1d, textWidth - swatchSize - swatchGap);
                    alignment = TextAlignment.Left;
                }

                int runStart = runs.Count;
                double pieManualTextX = textX;
                if (pieManualBottomAnchor && pieWrapLines is not null && pieWrapLines.Count > 1)
                {
                    pieManualTextX = textX + PptxChartMetricRules.PieManualLabelBoxSidePad;
                }
                await AddPolarChartLabelRunsAsync(labelParts, label, effectiveOptions, wordSeparator, pieManualTextX, labelBox.Y, textWidth, labelBox.Height, style, alignment, pieWrapLines, pieWrapLongest, pieManualBottomAnchor).ConfigureAwait(false);
                paints.Add(new PolarLabelPaint(labelBox, effectiveOptions.ShapeStyle, keyBox, keyFill,
                    effectiveOptions.Layout.HasGeometryValues || outsideEndPlaced, runStart, runs.Count - runStart, leader));
            }
        }
        double[] offsets = await PlacePolarLabelRowsAsync(paints, runs, placementBox, fontResolver, context).ConfigureAwait(false);
        for (int index = 0; index < paints.Count; index++)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            PolarLabelPaint paint = paints[index];
            double dy = offsets[index];
            paint.Leader?.Invoke(); // Authored leader geometry is never moved.
            RenderChartShapeStyle(graphics, paint.Box.X, paint.Box.Y + dy, paint.Box.Width, paint.Box.Height, paint.Shape);
            if (paint.KeyBox is { } key && paint.KeyFill is { } fill)
                FillChartRectangle(graphics, key.X, key.Y + dy, key.Width, key.Height, fill);
            if (dy == 0d) continue;
            for (int runIndex = paint.RunStart; runIndex < paint.RunStart + paint.RunCount; runIndex++)
                runs[runIndex] = runs[runIndex] with { Y = runs[runIndex].Y + dy, ClipY = runs[runIndex].ClipY + dy };
        }
        var labelPaint = await RenderChartTextRunsAsync(runs, graphics, chartFonts, "CP", fontResolver, diagnosticSink, labelLinks).ConfigureAwait(false);
        AddChartTextRunHyperlinkAnnotations(labelLinks, chart, context, labelPaint, linkAnnotations, reportedHyperlinkIds);

        async ValueTask AddPolarChartLabelRunsAsync(IReadOnlyList<string> parts, string fallbackText, ChartDataLabelOptions options, string wordSeparator, double x, double y, double width, double height, ChartTextStyle style, TextAlignment alignment, List<ChartTextRunLayout[]>? wrapLines, double wrapLongest, bool bottomAnchor = false)
        {
            var textMeasurer = new ChartTextMeasurer(fontResolver);
            ChartLayoutBox clipBox = ResolveDataLabelTextClipBox(plotBox, x, y, width, height);
            if (bottomAnchor)
            {
                int pieAnchorLines = wrapLines is not null && wrapLines.Count > 1 ? wrapLines.Count : 1;
                y += ComputePieManualLabelBaselinePad(style.FontSize)
                    + style.FontSize * PptxChartMetricRules.PieDataLabelLinePitchFactor * (pieAnchorLines - 1);
            }
            else
            {
                y += style.FontSize * PptxChartMetricRules.PieDataLabelBaselineFactor;
            }
            if (parts.Count <= 1 || options.CustomTextRuns.Count > 0 || !wordSeparator.All(char.IsWhiteSpace))
            {
                await AddChartLabelRunsAsync(runs, fallbackText, options, x, y, width, height, plotBox, style, alignment, fontResolver, labelLinks).ConfigureAwait(false);
                return;
            }

            await textMeasurer.PrepareAsync(parts.Where(part => !string.IsNullOrWhiteSpace(part)), style).ConfigureAwait(false);
            ChartTextRunLayout[] labelRuns = parts
                .Where(part => !string.IsNullOrWhiteSpace(part))
                .Select(part => new ChartTextRunLayout(part, style, Math.Max(0d, textMeasurer.Measure(part, style))))
                .Where(run => run.Width > 0d)
                .ToArray();
            if (labelRuns.Length <= 1)
            {
                await AddChartLabelRunsAsync(runs, fallbackText, options, x, y, width, height, plotBox, style, alignment, fontResolver, labelLinks).ConfigureAwait(false);
                return;
            }

            double separatorWidth = (await textMeasurer.MeasureAsync(wordSeparator, style).ConfigureAwait(false));
            double totalWidth = labelRuns.Sum(run => run.Width) + separatorWidth * Math.Max(0, labelRuns.Length - 1);
            if (wrapLines is not null && wrapLines.Count > 1)
            {
                var lines = wrapLines.Select(wrapLine =>
                {
                    double lineWidth = separatorWidth * Math.Max(0, wrapLine.Length - 1) + wrapLine.Sum(run => run.Width);
                    double lineX = alignment switch
                    {
                        TextAlignment.Right => x + Math.Max(1d, width) - lineWidth,
                        TextAlignment.Center => x + (Math.Max(1d, wrapLongest) - lineWidth) / 2d,
                        _ => x
                    };
                    return (Runs: wrapLine, Width: lineWidth, X: lineX);
                }).ToArray();
                for (int lineIndex = 0; lineIndex < lines.Length; lineIndex++)
                {
                    var line = lines[lineIndex];
                    double baseline = y - lineIndex * style.FontSize * PptxChartMetricRules.PieDataLabelLinePitchFactor;
                    foreach (var part in line.Runs)
                        clipBox = await AdmitChartLabelInkAsync(clipBox, part.Text, part.Style,
                            line.X, baseline, line.Width, textMeasurer).ConfigureAwait(false);
                }
                double lineY = y;
                foreach (var line in lines)
                {
                    ChartTextRunLayout[] wrapLine = line.Runs;
                    double lineCursor = line.X;
                    for (int wrapPosition = 0; wrapPosition < wrapLine.Length; wrapPosition++)
                    {
                        ChartTextRunLayout wrapRun = wrapLine[wrapPosition];
                        double wrapRunWidth = Math.Max(0.1d, wrapRun.Width);
                        runs.Add(CreateChartTextRun(wrapRun.Text, lineCursor, lineY, wrapRunWidth, height, clipBox.X, clipBox.Y, clipBox.Width, clipBox.Height, wrapRun.Style, TextAlignment.Left) with { PreventCoalesce = true });
                        lineCursor += wrapRunWidth + (wrapPosition < wrapLine.Length - 1 ? separatorWidth : 0d);
                    }
                    lineY -= style.FontSize * PptxChartMetricRules.PieDataLabelLinePitchFactor;
                }
                return;
            }
            double cursor = alignment switch
            {
                TextAlignment.Right => x + Math.Max(1d, width) - totalWidth,
                TextAlignment.Center => x + (Math.Max(1d, width) - totalWidth) / 2d,
                _ => x
            };

            foreach (var run in labelRuns)
                clipBox = await AdmitChartLabelInkAsync(clipBox, run.Text, run.Style,
                    cursor, y, totalWidth, textMeasurer).ConfigureAwait(false);
            foreach (ChartTextRunLayout run in labelRuns)
            {
                double runWidth = Math.Max(0.1d, run.Width);
                runs.Add(CreateChartTextRun(run.Text, cursor, y, runWidth, height, clipBox.X, clipBox.Y, clipBox.Width, clipBox.Height, run.Style, TextAlignment.Left) with { PreventCoalesce = true });
                cursor += runWidth + separatorWidth;
            }
        }
    }

    private static async ValueTask<ChartLayoutBox?> ResolveExteriorPieLabelBoxAsync(string label, ChartTextStyle style,
        PresentationFontResolver? resolver, ChartPolarGeometry geometry, double angle, ChartFrameBox frame,
        ChartPlotBox placementBox, double labelHeight)
    {
        var measurer = new ChartTextMeasurer(resolver);
        double width = await measurer.MeasureAsync(label, style).ConfigureAwait(false);
        var emission = style with { FontSize = OfficePdfTextEmissionProfile.FontSize(style.FontSize) };
        if (!(width > 0d) || await measurer.TryMeasureInkBoundsAsync(label, emission).ConfigureAwait(false) is not { } ink)
            return null;

        double halfWidth = width / 2d;
        double halfHeight = (ink.Top - ink.Bottom) / 2d;
        double minX = Math.Max(frame.X, placementBox.X) + halfWidth;
        double maxX = Math.Min(frame.X + frame.Width, placementBox.X + placementBox.Width) - halfWidth;
        double minY = frame.Y + halfHeight;
        double maxY = frame.Y + frame.Height - halfHeight;
        if (minX > maxX || minY > maxY) return null;

        // Keep the entire label on the outer side of the tangent at the slice
        // midpoint. If a frame edge intervenes, slide along the frame while
        // keeping the same clearance from the slice.
        double dx = Math.Cos(angle), dy = Math.Sin(angle);
        double distance = geometry.Radius * (1d + PptxChartMetricRules.PieManualLabelCircleGapRadiusFactor) +
            Math.Abs(dx) * halfWidth + Math.Abs(dy) * halfHeight;
        double centerX = Math.Clamp(geometry.CenterX + dx * distance, minX, maxX);
        double centerY = Math.Clamp(geometry.CenterY + dy * distance, minY, maxY);
        double shortfall = distance - ((centerX - geometry.CenterX) * dx + (centerY - geometry.CenterY) * dy);
        if (shortfall > .001d)
        {
            double shiftX = (dx >= 0d ? maxX : minX) - centerX;
            double shiftY = (dy >= 0d ? maxY : minY) - centerY;
            double room = dx * shiftX + dy * shiftY;
            if (room < shortfall) return null;
            centerX += shiftX * (shortfall / room);
            centerY += shiftY * (shortfall / room);
        }

        double baseline = centerY - (ink.Top + ink.Bottom) / 2d;
        return new ChartLayoutBox(centerX - halfWidth, baseline - style.FontSize * PptxChartMetricRules.PieDataLabelBaselineFactor,
            width, labelHeight);
    }

    // Greedy pie label word wrap: pack words into lines within maxWidth, counting each
    // part's following separator (zero inside mid-word fragments); overlong single words
    // ride whole on their own line here and are pre-split by the caller when needed.
    // Returns part-index groups; more than one group means the label wraps.
    private static List<int[]> SplitPieLabelWordLines(IReadOnlyList<double> wordWidths, IReadOnlyList<double> separatorAfters,
        double maxWidth, IReadOnlySet<int>? forcedLineStarts)
    {
        var lines = new List<int[]>();
        var current = new List<int>();
        double lineWidth = 0d;
        for (int i = 0; i < wordWidths.Count; i++)
        {
            double add = (current.Count == 0 ? 0d : separatorAfters[i - 1]) + wordWidths[i];
            if (current.Count > 0 && (forcedLineStarts?.Contains(i) == true || lineWidth + add > maxWidth))
            {
                lines.Add(current.ToArray());
                current = new List<int>();
                lineWidth = 0d;
                add = wordWidths[i];
            }
            current.Add(i);
            lineWidth += add;
        }
        if (current.Count > 0)
        {
            lines.Add(current.ToArray());
        }
        return lines;
    }

    // Long-word pre-split width: the wrap cap minus one trailing separator so chunks
    // leave room for what follows (E2 chunks break at 7/7/10 chars against 95.03 while
    // the full 98.8 cap would swallow an 8th char).
    private static double ComputePieLongWordSplitWidth(double capWidth, double separatorWidth)
    {
        return capWidth - separatorWidth;
    }

    // Greedy mid-word split: longest prefix runs fitting maxWidth by per-character
    // advances. Returns successive chunk char counts covering the whole text.
    private static List<int> SplitPieLabelLongWord(IReadOnlyList<double> charWidths, double maxWidth)
    {
        var chunks = new List<int>();
        int start = 0;
        while (start < charWidths.Count)
        {
            double width = 0d;
            int end = start;
            while (end < charWidths.Count && width + charWidths[end] <= maxWidth)
            {
                width += charWidths[end];
                end++;
            }
            if (end == start)
            {
                end = start + 1;
            }
            chunks.Add(end - start);
            start = end;
        }
        return chunks;
    }

    private static async ValueTask<List<double>> MeasurePieLabelCharsAsync(string text, ChartTextStyle style, ChartTextMeasurer measurer)
    {
        var widths = new List<double>(text.Length);
        for (int i = 0; i < text.Length; i++)
        {
            widths.Add(Math.Max(0d, (await measurer.MeasureAsync(text.Substring(i, 1), style).ConfigureAwait(false))));
        }
        return widths;
    }
    // Valid manual pie-label layouts for leader selection: factor-mode x/y within
    // unit range (missing modes count as factor, matching ResolveDataLabelBox).
    private static bool TryGetPieManualLeaderFactorX(PptxSceneChartManualLayout layout, out double factorX)
    {
        factorX = 0d;
        if (!layout.HasLayout)
        {
            return false;
        }
        if (layout.XModeKind == PptxSceneChartManualLayoutMode.Edge || layout.YModeKind == PptxSceneChartManualLayoutMode.Edge)
        {
            return false;
        }
        double x = layout.X ?? 0d;
        double y = layout.Y ?? 0d;
        if (Math.Abs(x) > 1d || Math.Abs(y) > 1d)
        {
            return false;
        }
        factorX = x;
        return true;
    }

    // Per-label leader pick for charts with valid manuals: the box center must sit on
    // the wedge half of the pie (near-cardinal rims count as on-axis below 0.01), the
    // unwrapped text must fit 1.12 wrap caps, and the plot must be wide (squares draw
    // none).
    private static bool ShouldDrawPieManualLeaderLabel(double boxCenterX, double centerX, double cosTheta, double unwrappedWidth, double capWidth, double plotWidth, double plotHeight)
    {
        if (plotWidth <= plotHeight * PptxChartMetricRules.PieManualLabelLeaderMinPlotAspect)
        {
            return false;
        }
        bool east = cosTheta > 0.01d;
        bool west = cosTheta < -0.01d;
        bool sameSide = (east && boxCenterX > centerX) || (west && boxCenterX < centerX);
        return sameSide && unwrappedWidth <= capWidth * PptxChartMetricRules.PieManualLabelLeaderUnwrappedCapRatio;
    }

    // Circle-anchored box for factor-mode manual pie labels: the anchor rides a
    // circle past the rim (R plus the plot-width gap, explosion included), the box
    // hangs off it with its rim-side edge at the circle in X and its center H/2 out
    // along the radial in Y (bottom = circleY + (H/2)(sin-1) - fy plotH), then factor
    // offsets apply in plot units like Office. Exact-vertical labels shift toward the
    // center; the box clamps into the plot on all four edges (Office freezes label
    // edges at the plot rect: top-clamp kink at fy=-1, Gamma triple pinned at 120).
    private static ChartLayoutBox ResolvePieManualDataLabelBox(ChartPlotBox plotBox, PptxSceneChartManualLayout layout, double circleX, double circleY, double sinTheta, double cosTheta, double centerX, double labelWidth, double labelHeight, double singleLineHeight)
    {
        double edge = circleX - centerX;
        double factorX = layout.X ?? 0d;
        double factorY = layout.Y ?? 0d;
        double left = Math.Abs(edge) <= plotBox.Width * 0.01d
            ? circleX - labelWidth / 2d
            : edge > 0d
                ? circleX
                : circleX - labelWidth;
        left += factorX * plotBox.Width;
        double bottom;
        if (Math.Abs(cosTheta) < 0.01d)
        {
            double shift = PptxChartMetricRules.PieManualLabelCardinalVerticalShift;
            bottom = sinTheta > 0d
                ? circleY - factorY * plotBox.Height - shift
                : circleY - singleLineHeight - factorY * plotBox.Height + shift;
        }
        else
        {
            bottom = circleY + labelHeight / 2d * (sinTheta - 1d) - factorY * plotBox.Height;
        }
        double clampedLeft = ClampPieManualLabelEdge(left, labelWidth, plotBox.X, plotBox.Width);
        double clampedBottom = ClampPieManualLabelEdge(bottom, labelHeight, plotBox.Y, plotBox.Height);
        return new ChartLayoutBox(clampedLeft, clampedBottom, labelWidth, labelHeight);
    }
    // Plot clamp for one manual-label box edge: boxes wider than the plot pin to the
    // plot origin; otherwise the edge freezes at the plot rect like Office.
    private static double ClampPieManualLabelEdge(double edge, double size, double plotMin, double plotSize)
    {
        if (size >= plotSize)
        {
            return plotMin;
        }
        return Math.Min(Math.Max(edge, plotMin), plotMin + plotSize - size);
    }


    // Content-tight manual box height: line pitch times lines plus the total pad.
    private static double ComputePieManualLabelBoxHeight(double fontSize, int lineCount)
    {
        return fontSize * PptxChartMetricRules.PieDataLabelLinePitchFactor * lineCount + PptxChartMetricRules.PieManualLabelBoxHeightPad;
    }
    // Bottom-anchored manual baseline pad above the box bottom.
    private static double ComputePieManualLabelBaselinePad(double fontSize)
    {
        return fontSize * PptxChartMetricRules.PieManualLabelBaselinePadFontFactor + PptxChartMetricRules.PieManualLabelBaselinePadConstant;
    }
    // Rendered width of pie label parts joined by the separator (wrap-block skip
    // rules: blank and zero-width parts contribute nothing).
    private static async ValueTask<double> MeasurePieLabelPartsWidthAsync(IReadOnlyList<string> parts, string separator, ChartTextStyle style, PresentationFontResolver? fontResolver)
    {
        var measurer = new ChartTextMeasurer(fontResolver);
        bool separateLines = separator == "\n";
        double separatorWidth = separateLines ? 0d : await measurer.MeasureAsync(separator, style).ConfigureAwait(false);
        double total = 0d;
        bool first = true;
        foreach (string part in parts)
        {
            if (string.IsNullOrWhiteSpace(part))
            {
                continue;
            }
            double partWidth = Math.Max(0d, (await measurer.MeasureAsync(part, style).ConfigureAwait(false)));
            if (partWidth <= 0d)
            {
                continue;
            }
            total = separateLines ? Math.Max(total, partWidth) : total + (first ? 0d : separatorWidth) + partWidth;
            first = false;
        }
        return total;
    }
    // Manual-leader foot height: single-line feet sit on the text baseline (2 Office
    // samples exact); wrapped feet sit 2.35pt above the first baseline at 18pt (3 Office
    // samples exact, single-size evidence so the rise scales with font size).
    private static double ComputePieLeaderFootY(double boxBottom, double boxHeight, double fontSize, int lineCount)
    {
        if (lineCount > 1)
        {
            double firstBaseline = boxBottom + boxHeight - (0.94d * fontSize + 1.5d);
            return firstBaseline + PptxChartMetricRules.PieManualLabelLeaderWrappedFootRise * fontSize / 18d;
        }
        return boxBottom + ComputePieManualLabelBaselinePad(fontSize);
    }
    private static void RenderPieDataLabelLeaderLine(PdfGraphicsBuilder graphics, ChartPolarGeometry geometry, double angleRadians, double explosion, ChartLayoutBox labelBox, ChartDataLabelOptions options, double fontSize, int lineCount, bool bottomAnchor)
    {
        if (!options.ShowLeaderLines)
        {
            return;
        }

        ChartSeriesStroke stroke = options.LeaderLines.Stroke ?? ChartDataLabelLeaderLineDefaultStroke;
        if (stroke.Alpha <= 0.001d || stroke.Width <= 0d)
        {
            return;
        }

        double startX = geometry.CenterX + Math.Cos(angleRadians) * (geometry.Radius + explosion);
        double startY = geometry.CenterY + Math.Sin(angleRadians) * (geometry.Radius + explosion);
        double labelCenterX = labelBox.X + labelBox.Width / 2d;
        double labelCenterY = labelBox.Y + labelBox.Height / 2d;
        bool labelIsLeft = labelCenterX < geometry.CenterX;
        double labelEdgeX = labelIsLeft ? labelBox.X + labelBox.Width : labelBox.X;
        double footY = labelCenterY;
        double outInset;
        double inInset;
        bool verticalDrop = false;
        if (bottomAnchor)
        {
            footY = ComputePieLeaderFootY(labelBox.Y, labelBox.Height, fontSize, lineCount);
            outInset = 3d;
            inInset = 1.5d;
            verticalDrop = startX >= labelBox.X && startX <= labelBox.X + labelBox.Width && startY > labelBox.Y + labelBox.Height;
        }
        else
        {
            outInset = Math.Min(Math.Max(stroke.Width * 2d, 4d), Math.Max(4d, labelBox.Width * 0.18d));
            inInset = 0d;
        }
        double elbowX = labelIsLeft ? labelEdgeX + outInset : labelEdgeX - outInset;
        double tipX = labelIsLeft ? labelEdgeX - inInset : labelEdgeX + inInset;

        if (stroke.Alpha < 1d)
        {
            graphics.SaveState();
            graphics.SetAlpha(1d, stroke.Alpha);
        }

        SetChartStroke(graphics, stroke);
        graphics.MoveTo(startX, startY);
        if (verticalDrop)
        {
            graphics.LineTo(startX, labelBox.Y + labelBox.Height + outInset);
            graphics.LineTo(startX, labelBox.Y + labelBox.Height - inInset);
        }
        else
        {
            graphics.LineTo(elbowX, footY);
            graphics.LineTo(tipX, footY);
        }
        graphics.StrokeCurrentPath();

        if (stroke.Alpha < 1d)
        {
            graphics.RestoreState();
        }
    }
}
