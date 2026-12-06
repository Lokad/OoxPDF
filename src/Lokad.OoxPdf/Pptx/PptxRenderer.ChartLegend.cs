using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static bool ApplySeriesLegendEntryOverrides(PptxSceneChart chart, List<ChartLegendEntry> entries,
        PptxSceneChartPlot? scatterPlot, CancellationToken cancellationToken)
    {
        if (chart.Legend.DeletedEntryIndices is null && chart.Legend.EntryTextPaints is null) return false;

        // PowerPoint writes the completed legend's display slot. Mixed plots
        // assemble bar, line and independently placed scatter groups in that order.
        // Apply indexed overrides when authored and assembled order agree.
        var ns = OoxNamespaces.ChartNamespace;
        int seriesCount = 0;
        int previousGroup = -1;
        foreach (var plot in chart.Plots)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int group = plot.PlotKind switch
            {
                PptxSceneChartPlotKind.Bar => 0,
                PptxSceneChartPlotKind.Line when ReadSceneChartGrouping(plot, PptxSceneChartGrouping.Standard) == PptxSceneChartGrouping.Standard => 1,
                PptxSceneChartPlotKind.Scatter when ReferenceEquals(plot, scatterPlot) => 2,
                _ => -1,
            };
            if (group < 0 || group < previousGroup) return false;
            previousGroup = group;

            // A trendline can supply another display slot outside the series.
            foreach (var source in plot.Source.Elements(ns + "ser"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (source.Element(ns + "trendline") is not null) return false;
            }

            // The scene and plot paint share this series order. Missing or
            // duplicate orders leave a fallback whose slots are ambiguous.
            int previousOrder = -1;
            foreach (var series in plot.Series)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (series.Order is not int order || order <= previousOrder) return false;
                previousOrder = order;
                seriesCount++;
            }
        }

        return seriesCount == entries.Count && ApplyLegendEntryOverrides(entries, chart.Legend, cancellationToken);
    }

    private static bool ApplyLegendEntryOverrides(List<ChartLegendEntry> entries,
        PptxSceneChartLegend legend, CancellationToken cancellationToken)
    {
        // Paint uses the original display slot before deletions compact the legend.
        if (legend.EntryTextPaints is { } paints)
        {
            foreach (var (index, paint) in paints)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (index < entries.Count) entries[index] = entries[index] with { TextPaint = paint };
            }
        }

        int slot = 0;
        return legend.DeletedEntryIndices is { } deletions && entries.RemoveAll(_ => deletions.Contains(slot++)) != 0;
    }

    private static IReadOnlyList<ChartLegendEntry> BuildFillLegendEntries(PptxTheme theme, PptxColorMap colorMap, ChartColorPalette chartPalette, PptxSceneChartPlot plot, IReadOnlyList<ChartSeriesFill?> seriesFills, IReadOnlyList<ChartSeriesStroke?>? seriesStrokes, int paletteOffset, ChartWorkbookData? workbook, bool reverseOrder = false)
    {
        IReadOnlyList<string> names = ReadSharedChartSeriesNames(plot, workbook);
        var entries = new List<ChartLegendEntry>(names.Count);
        for (int i = 0; i < names.Count; i++)
        {
            ChartSeriesFill fill = chartPalette.SourceSeries is not null
                ? ChartSeriesColor(theme, colorMap, chartPalette, i, seriesFills, 1d)
                : i < seriesFills.Count && seriesFills[i] is { } explicitFill
                    ? explicitFill
                    : new ChartSeriesFill(ChartPalette(chartPalette, theme, colorMap, i + paletteOffset), 1d, null, null);
            ChartSeriesStroke? stroke = seriesStrokes is not null && i < seriesStrokes.Count
                ? seriesStrokes[i]
                : null;
            if (stroke is { } explicitStroke &&
                plot.PlotKind == PptxSceneChartPlotKind.Bar &&
                Math.Abs(explicitStroke.Width - ChartSeriesInheritedStrokeWidth) <= 0.001d)
            {
                stroke = explicitStroke with { Width = ChartFilledSeriesInheritedStrokeWidth };
            }

            entries.Add(new ChartLegendEntry(names[i], fill, stroke, null, IsSeriesKey: true, LineHidden: false));
        }

        // Stacked area legends list top-of-stack first (area-stacked Office reference
        // shows Support/Service/Product against file order Product/Service/Support, while
        // standard areas, stacked columns and stacked lines keep their own established
        // orders; stacked-right-column would discriminate a position-driven rival).
        if (reverseOrder)
        {
            entries.Reverse();
        }

        return entries;
    }

    private static IReadOnlyList<ChartLegendEntry> BuildCategoryFillLegendEntries(PptxTheme theme, PptxColorMap colorMap,
        ChartColorPalette chartPalette, PptxSceneChartPlot plot, IReadOnlyDictionary<int, ChartSeriesFill> pointFills,
        ChartWorkbookData? workbook, bool plotVisibleOnly, int valuePointCount, IEnumerable<int> valuePointIndices,
        Func<int, ChartSeriesFill>? resolveFill = null, Func<int, ChartSeriesStroke?>? resolveStroke = null,
        PptxSceneChartLegend? authoredLegend = null,
        CancellationToken cancellationToken = default)
    {
        IReadOnlyList<ChartIndexedTextPoint> points = ReadSharedCategoryLabels(plot, workbook, plotVisibleOnly)
            .OfType<ChartIndexedTextPoint>()
            .ToArray();
        var entries = new List<ChartLegendEntry>(points.Count);
        var usedIndexes = new HashSet<int>();
        bool indicesMatchDisplaySlots = true;
        foreach (ChartIndexedTextPoint point in points.OrderBy(point => point.Index))
        {
            if (!point.HasText || string.IsNullOrWhiteSpace(point.Text))
            {
                continue;
            }

            usedIndexes.Add(point.Index);
            indicesMatchDisplaySlots &= point.Index == entries.Count;
            ChartSeriesFill fill = resolveFill is not null ? resolveFill(point.Index) : pointFills.TryGetValue(point.Index, out ChartSeriesFill pointFill)
                ? pointFill
                : new ChartSeriesFill(ChartPalette(chartPalette, theme, colorMap, point.Index, valuePointCount), 1d, null, null);
            entries.Add(new ChartLegendEntry(point.Text, fill, resolveStroke?.Invoke(point.Index), null, IsSeriesKey: false, LineHidden: false));
        }

        // Value points without category text still draw swatch-only legend rows
        // (doughnut overlay probe: four values over three categories emits a textless
        // fourth swatch; pies share the rule, unobserved).
        foreach (int valueIndex in valuePointIndices)
        {
            if (!usedIndexes.Add(valueIndex))
            {
                continue;
            }

            indicesMatchDisplaySlots &= valueIndex == entries.Count;
            ChartSeriesFill valueFill = resolveFill is not null ? resolveFill(valueIndex) : pointFills.TryGetValue(valueIndex, out ChartSeriesFill valuePointFill)
                ? valuePointFill
                : new ChartSeriesFill(ChartPalette(chartPalette, theme, colorMap, valueIndex, valuePointCount), 1d, null, null);
            entries.Add(new ChartLegendEntry(string.Empty, valueFill, resolveStroke?.Invoke(valueIndex), null, IsSeriesKey: false, LineHidden: false));
        }

        // A category index identifies the same legend entry as its display slot in this order.
        if (indicesMatchDisplaySlots && authoredLegend is not null)
            ApplyLegendEntryOverrides(entries, authoredLegend, cancellationToken);
        return entries;
    }

    // RV04: gallery line styles (18/118/26/126) resolve legend keys to the series
    // appearance (COM-built legend decks draw raw series-width swatches with gradient
    // gallery markers); other styles keep the legacy tinted keys.
    private static bool IsGalleryLineChartStyle(int? chartStyleId)
    {
        return chartStyleId == 18 || chartStyleId == 118 || chartStyleId == 26 || chartStyleId == 126;
    }

    private static IReadOnlyList<ChartLegendEntry> BuildStrokeLegendEntries(PptxTheme theme, PptxColorMap colorMap, ChartColorPalette chartPalette, PptxSceneChartPlot plot, IReadOnlyList<ChartSeriesStroke?> seriesStrokes, IReadOnlyList<ChartMarkerStyle>? markerStyles, bool reverseOrder, ChartWorkbookData? workbook, IReadOnlyList<bool>? seriesLineHidden = null, int? chartStyleId = null)
    {
        IReadOnlyList<string> names = ReadSharedChartSeriesNames(plot, workbook);
        var entries = new List<ChartLegendEntry>(names.Count);
        ChartColorPalette keyPalette = plot.PlotKind == PptxSceneChartPlotKind.Line
            ? chartPalette : chartPalette with { SourceSeries = null };
        for (int i = 0; i < names.Count; i++)
        {
            ChartMarkerStyle? marker = markerStyles is not null && i < markerStyles.Count
                ? markerStyles[i]
                : null;
            // RV04: gallery legend keys force auto markers at the fixed legend size when
            // the series defines none (COM-built legend decks show markers even where the
            // plot shows none, and plot marker markup never suppresses gallery forcing -
            // only series-level markup wins); series-explicit markers keep rendering.
            marker = ResolveStrokeLegendMarker(marker, i, chartStyleId);

            bool lineHidden = seriesLineHidden is not null && i < seriesLineHidden.Count && seriesLineHidden[i] ||
                plot.PlotKind == PptxSceneChartPlotKind.Line && IsAuthoredChartKeyStrokeInvisible(plot.Series[i].Line);
            RgbColor? markerColor = null;
            ChartSeriesStroke keyStroke;
            // Unstyled key lines default to round caps/joins; explicitly styled keys keep
            // DrawingML attr defaults (same rule as series lines).
            if (i < seriesStrokes.Count && seriesStrokes[i] is { } explicitStroke)
            {
                keyStroke = explicitStroke;
            }
            else
            {
                var (strokeColor, defaultMarkerColor) = ResolveDefaultStrokeKeyColors(theme, colorMap, keyPalette, i, chartStyleId);
                markerColor = defaultMarkerColor;
                bool gallery = IsGalleryLineChartStyle(chartStyleId);
                double strokeWidth = gallery ? ResolveStyleLineSeriesWidth(chartStyleId, false) : ChartLineDefaultStrokeWidth;
                keyStroke = new ChartSeriesStroke(strokeColor, 1d, strokeWidth) with { Cap = 1, Join = 1 };
            }
            entries.Add(new ChartLegendEntry(names[i], null, keyStroke, marker, IsSeriesKey: true, LineHidden: lineHidden,
                ChartStyleId: chartStyleId, MarkerColor: markerColor));
        }

        if (reverseOrder)
        {
            entries.Reverse();
        }

        return entries;
    }

    private static (RgbColor Stroke, RgbColor? Marker) ResolveDefaultStrokeKeyColors(
        PptxTheme theme, PptxColorMap colorMap, ChartColorPalette palette, int seriesIndex, int? chartStyleId)
    {
        RgbColor color = ResolveDefaultChartSeriesBaseColor(theme, colorMap, palette, seriesIndex, out int? sourceIndex);
        RgbColor stroke = palette.SingleAccent is not null || IsGalleryLineChartStyle(chartStyleId)
            ? color : ApplyUnstyledLineStrokeTint(color);
        return (stroke, sourceIndex.HasValue ? color : null);
    }

    private static bool IsAuthoredChartKeyStrokeInvisible(PptxSceneLineStyle line) =>
        line.NoFill || line.HasLine && line.Alpha <= 0d;

    private static void StrokeChartSeriesKeySegment(PdfGraphicsBuilder graphics, ChartSeriesStroke stroke,
        double left, double right, double y)
    {
        bool translucent = stroke.Alpha is > 0d and < 1d;
        if (translucent)
        {
            graphics.SaveState();
            graphics.SetAlpha(1d, stroke.Alpha);
        }

        SetChartStroke(graphics, stroke);
        graphics.StrokeLine(left, y, right, y);
        if (translucent)
        {
            graphics.RestoreState();
        }
    }

    private static ChartMarkerStyle? ResolveStrokeLegendMarker(ChartMarkerStyle? marker, int index, int? styleId) =>
        IsGalleryLineChartStyle(styleId) && marker is { IsDefined: false } automatic
            ? automatic with { SymbolKind = automatic.SymbolKind == PptxSceneChartMarkerSymbol.None
                    ? PptxChartMarkerMetricRules.ResolveForcedLineMarkerSymbol(index) : automatic.SymbolKind,
                Size = PptxChartMarkerMetricRules.StyleLegendMarkerSize }
            : marker;

    private static IReadOnlyList<string> ReadSceneChartSeriesNames(PptxSceneChartPlot plot, ChartWorkbookData? workbook)
    {
        return plot.Series
            .Select((series, index) =>
            {
                if (!string.IsNullOrWhiteSpace(series.Name))
                {
                    return series.Name.Trim();
                }

                return ReadWorkbookChartSeriesName(workbook, series.Formulas.Name) ?? $"Series {index + 1}";
            })
            .ToArray();
    }

    private static string? ReadWorkbookChartSeriesName(ChartWorkbookData? workbook, string? formula)
    {
        string? name = workbook?.ReadRangeCells(formula)
            .FirstOrDefault(cell => cell.HasValue && !string.IsNullOrWhiteSpace(cell.Text)).Text;
        return name?.Trim();
    }

    private static ChartLegendLayout ReadSceneChartLegendLayout(PptxSceneChart sceneChart)
    {
        if (!sceneChart.Legend.IsDefined)
        {
            return ChartLegendLayout.Hidden;
        }

        return sceneChart.Legend.IsDeleted != true
            ? new ChartLegendLayout(ResolveChartLegendPosition(sceneChart.Legend.PositionKind), sceneChart.Legend.Position, sceneChart.Legend.Overlay ?? true, Visible: true, sceneChart.Legend.Layout, sceneChart.Legend.TextBodyProperties, ToChartShapeStyle(sceneChart.Legend.ShapeStyle))
            : ChartLegendLayout.Hidden;
    }

    private static PptxSceneChartLegendPosition ResolveChartLegendPosition(PptxSceneChartLegendPosition position)
    {
        return position == PptxSceneChartLegendPosition.Unknown
            ? PptxSceneChartLegendPosition.Right
            : position;
    }

    private static ChartTextStyle ReadSceneChartLegendTextStyle(PptxTheme theme, PptxSceneChart sceneChart)
    {
        ChartTextStyle style = CreateDefaultChartTextStyle(theme, sceneChart.ColorMap, fallbackFontSize: PptxChartMetricRules.LegendFallbackFontSize);
        return style.Merge(ToChartTextStyleOverride(PptxSceneBuilder.ResolveChartLegendTextStyleOverride(sceneChart)));
    }

    private static async ValueTask<(ChartLayout Layout, ChartLegendBox? Box)> PrepareCartesianHorizontalLegendAsync(
        ChartLayout layout, IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style,
        PresentationFontResolver resolver, PptxRenderContext context)
    {
        bool bottom = layout.Legend.PositionKind == PptxSceneChartLegendPosition.Bottom;
        bool automatic = !layout.ManualPlotLayoutApplied && !layout.Legend.Layout.HasGeometryValues;
        if (!bottom && !(automatic && layout.Legend.PositionKind == PptxSceneChartLegendPosition.Top))
            return (layout, null);

        var prepared = await LayoutChartLegendRowsAsync(layout, entries, style, resolver, context,
            layout.PlotBox.Width, measuredBand: bottom && automatic, preserveFittingRow: !bottom).ConfigureAwait(false);
        return (prepared.Layout, prepared.Box);
    }

    private static async ValueTask RenderChartLegendAsync(PdfGraphicsBuilder graphics, ChartFrameBox frame, ChartPlotBox plotBox, IReadOnlyList<ChartLegendEntry> entries, ChartLegendLayout layout, ChartTextStyle style, PresentationFontResolver? fontResolver, ChartLegendPlacement placement, List<PdfFontResource> chartFonts, Action<OoxPdfDiagnostic>? diagnosticSink = null, double legendLeadExtra = 0d, bool doughnutRightLegend = false, bool doughnutLeftLegend = false, double doughnutRingCenterY = 0d, bool scatterLegend = false, ChartLegendBox? preparedBox = null)
    {
        if (!layout.Visible || entries.Count == 0)
        {
            return;
        }

        // Legend boxes measure unkerned advances like the emission (see reserve note).
        var textMeasurer = new ChartTextMeasurer(fontResolver, kerningEnabled: false);
        await textMeasurer.PrepareAsync(entries.Select(entry => entry.Name), style).ConfigureAwait(false);
        ChartLegendBox legendBox = preparedBox ?? ResolveChartLegendBox(frame, plotBox, entries, layout, style, textMeasurer, placement, legendLeadExtra, doughnutRightLegend, doughnutLeftLegend, doughnutRingCenterY, scatterLegend);
        int admittedEntryCount = legendBox.EntryFrames?.Count ?? entries.Count;
        // Placement owns its row budget. Growing the automatic paint clip must
        // not admit an entry that placement rejected for insufficient height.
        ChartLegendBox admissionBox = legendBox;
        if (!layout.Layout.HasGeometryValues)
        {
            // Nominal font boxes allocate rows; actual resolved glyphs can
            // extend beyond them. Their ink shares the automatic viewport.
            var line = await textMeasurer.MeasureLineBoxAsync(style).ConfigureAwait(false);
            ChartTextStyle emissionStyle = style with { FontSize = OfficePdfTextEmissionProfile.FontSize(style.FontSize) };
            double bottom = legendBox.ClipY, top = bottom + legendBox.ClipHeight;
            for (int i = 0; i < admittedEntryCount; i++)
            {
                double baseline = ResolveLegendEntryBaseline(admissionBox, i);
                if (admissionBox.EntryFrames is not null && IsLegendBaselineClipped(admissionBox, baseline)) { continue; }
                double textBottom = baseline - line.Descent, textTop = baseline + line.Ascent;
                if (await textMeasurer.TryMeasureInkBoundsAsync(entries[i].Name, emissionStyle).ConfigureAwait(false) is { } ink)
                {
                    textBottom = Math.Min(textBottom, baseline + ink.Bottom);
                    textTop = Math.Max(textTop, baseline + ink.Top);
                }
                bottom = Math.Min(bottom, Math.Max(frame.Y, textBottom));
                top = Math.Max(top, Math.Min(frame.Y + frame.Height, textTop));
            }
            legendBox = legendBox with { ClipY = bottom, ClipHeight = top - bottom,
                ContentAscent = line.Ascent, ContentDescent = line.Descent };
        }

        RenderChartShapeStyle(graphics, legendBox.X, legendBox.ClipY, legendBox.Width, legendBox.ClipHeight, layout.ShapeStyle);

        bool packEntries = legendBox.Horizontal && legendBox.EntryFrames is null;
        bool automaticHorizontal = legendBox.Horizontal && !layout.Layout.HasGeometryValues;
        bool bottomLegend = layout.PositionKind == PptxSceneChartLegendPosition.Bottom;
        double textGap = packEntries ? ComputeHorizontalLegendTextGap(style.FontSize, bottomLegend) : 0d;
        double nextEntryX = legendBox.X;
        var runs = new List<TextRun>(admittedEntryCount);
        for (int i = 0; i < admittedEntryCount; i++)
        {
            ChartLegendEntry entry = entries[i];
            ChartLegendEntryFrame? entryFrame = legendBox.EntryFrames is { } frames ? frames[i] : null;
            double entryX = entryFrame?.X ?? nextEntryX;
            double entryWidth = entryFrame?.Width ?? legendBox.Width;
            double textAdvance = packEntries || automaticHorizontal ? textMeasurer.Measure(entry.Name, style) : 0d;
            if (packEntries)
            {
                entryWidth = GetPackedHorizontalLegendEntryWidth(textAdvance, legendBox.MarkerWidth, textGap, legendBox.PackedEntryPadding);
                nextEntryX += entryWidth;
            }
            double y = ResolveLegendEntryBaseline(admissionBox, i);
            if (entryFrame is not null && IsLegendBaselineClipped(admissionBox, y)) { continue; }
            double markerBaselineFactor = legendBox.Horizontal || legendBox.SideStrokeLegend
                ? PptxChartMetricRules.LegendHorizontalMarkerBaselineFactor
                : entry.Fill is not null
                    ? PptxChartMetricRules.LegendSideFillMarkerBaselineFactor
                    : PptxChartMetricRules.LegendMarkerBaselineFactor;
            double markerY = entryFrame?.MarkerY ?? y +
                (legendBox.MarkerOffset?.Y ?? legendBox.LineHeight * markerBaselineFactor);
            if (entry.Fill is { } fill)
            {
                double keyX = entryX + (legendBox.MarkerOffset?.X ?? 0d);
                if (entry.Marker is { } fillMarker)
                    DrawChartMarkerFill(graphics, keyX + legendBox.MarkerSize / 2d, markerY + legendBox.MarkerSize / 2d,
                        fillMarker.SymbolKind, legendBox.MarkerSize, fill);
                else FillChartRectangle(graphics, keyX, markerY, legendBox.MarkerSize, legendBox.MarkerSize, fill);
                if (entry.Stroke is { } fillStroke && fillStroke.Alpha > 0d)
                {
                    if (fillStroke.Alpha < 1d)
                    {
                        graphics.SaveState();
                        graphics.SetAlpha(1d, fillStroke.Alpha);
                    }

                    ChartSeriesStroke keyStroke = fillStroke.Width > ChartFilledSeriesInheritedStrokeWidth
                        ? fillStroke with { Width = ChartFilledSeriesInheritedStrokeWidth }
                        : fillStroke;
                    SetChartStroke(graphics, keyStroke);
                    if (entry.Marker is { } outlinedMarker)
                        DrawChartMarkerStroke(graphics, keyX + legendBox.MarkerSize / 2d, markerY + legendBox.MarkerSize / 2d,
                            outlinedMarker.SymbolKind, legendBox.MarkerSize, keyStroke);
                    else graphics.StrokeRectangle(keyX, markerY, legendBox.MarkerSize, legendBox.MarkerSize);
                    if (fillStroke.Alpha < 1d)
                    {
                        graphics.RestoreState();
                    }
                }
            }
            else if (entry.Stroke is { } stroke)
            {
                double lineY = markerY + legendBox.MarkerSize / 2d;
                // An explicit series noFill suppresses the key line sample: Office shows
                // marker-only keys there. The stroke stays on the entry so box layout and
                // the plot reserve do not move. Without a marker, keep the sample rather
                // than emitting an empty key.
                if (!entry.LineHidden || entry.Marker is null)
                {
                    StrokeChartSeriesKeySegment(graphics, stroke, entryX, entryX + legendBox.MarkerWidth, lineY);
                }
                if (entry.Marker is { } marker)
                {
                    double markerX = entryX + legendBox.MarkerWidth / 2d;
                    RgbColor markerColor = entry.MarkerColor ?? stroke.Color;
                    // RV04: gallery legend markers fill with the shared per-marker gradient
                    // (COM-built legend decks gradient-fill diamond/square/triangle keys with
                    // raw 1pt rims); other markers keep the flat path.
                    if (IsGalleryLineChartStyle(entry.ChartStyleId)
                        && marker.Fill is null
                        && TryGetStyleBarGradientStops(entry.ChartStyleId, new ChartSeriesFill(markerColor, 1d, null, null), out IReadOnlyList<PdfShadingStop> gradientStops)
                        && PaintStyleMarkerGradient(graphics, new ChartPlotBox(markerX - marker.Size / 2d, lineY - marker.Size / 2d, marker.Size, marker.Size), marker.SymbolKind, markerX, lineY, marker.Size, gradientStops))
                    {
                        ChartSeriesStroke? rim = ChartMarkerOutlineStroke(marker, markerColor, PptxChartMarkerMetricRules.StyleLineMarkerOutlineWidth);
                        if (rim is not null)
                        {
                            DrawChartMarkerStroke(graphics, markerX, lineY, marker.SymbolKind, marker.Size, rim);
                        }
                    }
                    else
                    {
                        DrawChartMarker(graphics, markerX, lineY, marker, markerColor, stroke.Color);
                    }
                }
            }

            var (color, alpha) = entry.TextPaint ?? (style.Color, style.Alpha);
            if (alpha <= 0d) continue;

            // The entry stride includes padding or an equal-cell allocation. The
            // text run only owns the advance measured for its name.
            double textWidth = automaticHorizontal ? textAdvance :
                Math.Max(1d, entryWidth - legendBox.MarkerWidth - legendBox.TextGap);
            runs.Add(new TextRun(
                entry.Name,
                entryX + legendBox.MarkerWidth + legendBox.TextGap,
                y,
                textWidth,
                legendBox.LineHeight,
                legendBox.X,
                legendBox.ClipY,
                legendBox.Width,
                legendBox.ClipHeight,
                style.FontSize,
                style.CharacterSpacing,
                0d,
                color,
                alpha,
                null,
                Bold: style.Bold,
                Italic: style.Italic,
                Underline: style.Underline,
                Strike: style.Strike,
                // Office applies no pair kerning to legend entries (Markets 37.6 vs 4, Monthly
                // Trend 84 vs 5, Base 6.8 vs 0 against our GPOS pairs; titles keep kerning, like
                // the cartesian axes and radar labels which already pass kerning off).
                KerningEnabled: false,
                TextAlignment.Left,
                FontFamily: style.FontFamily,
                RotationDegrees: 0d,
                RotationCenterX: 0d,
                RotationCenterY: 0d,
                FlipHorizontal: false,
                FlipVertical: false, PreventCoalesce: false, Outline: null, StrictClip: false));
        }

        await RenderChartTextRunsAsync(runs, graphics, chartFonts, "CL", fontResolver, diagnosticSink).ConfigureAwait(false);
    }

    private static double ResolveLegendEntryBaseline(ChartLegendBox box, int index) =>
        box.EntryFrames is { } frames ? frames[index].Y :
        box.Horizontal ? box.FirstY : box.FirstY - index * box.LineHeight;

    // Fill-swatch side keys share the 4.66pt Office entry text gap: area right legends
    // measure 4.65-4.67 on five references, doughnut 4.58-4.66 on eleven renders, and the
    // bubble title-right ladder port 4.64. Stroke keys keep their font-scaled gap; every
    // other side legend keeps the legacy 3pt gap for lack of evidence.
    private static double ResolveSideLegendTextGap(
        ChartLegendPlacement placement,
        bool useDoughnutRightAnchor,
        bool useDoughnutLeftAnchor,
        bool sideStrokeLegend,
        double fontSize,
        bool overlayLegend)
    {
        return sideStrokeLegend
            ? fontSize * PptxChartMetricRules.LegendSideStrokeTextGapFactor
            : placement == ChartLegendPlacement.AreaRightLegend
                || placement == ChartLegendPlacement.BubbleTitleRightLegend
                || useDoughnutRightAnchor
                || useDoughnutLeftAnchor
                || overlayLegend
                ? PptxChartMetricRules.AreaRightLegendTextGap
                : PptxChartMetricRules.LegendTextGap;
    }

    // The styled-line center offset is for explicitly shaped line markers only: sparse
    // scatter defaults (9.9) trip the size threshold while Office centers them exactly
    // like plain keys (scatter, line and line-markers blocks all center at 282.77 on
    // three ladder ports), so scatter legends keep the plain offset.
    private static double ResolveSideStrokeLegendCenterOffsetFactor(IReadOnlyList<double> markerSizes, bool scatterLegend)
    {
        return !scatterLegend && markerSizes.Any(size =>
            size >= PptxChartMarkerMetricRules.StyledLineChartMarkerSize - PptxChartMetricRules.AxisValueEpsilon)
            ? PptxChartMetricRules.LegendSideStrokeStyledMarkerBaselineCenterOffsetFactor
            : PptxChartMetricRules.LegendSideStrokeBaselineCenterOffsetFactor;
    }

    // Right stroke-key legend X from the axis-based plot right edge plus the clip
    // allowance (Office anchors to the clip edge; see the constant evidence note).
    private static double ResolveStrokeLegendRightX(double plotRight, double sideGap, double legendLeadExtra)
    {
        return plotRight + sideGap + legendLeadExtra + PptxChartMetricRules.LegendStrokeRightClipAllowance;
    }

    // The side legend's allocation includes its font-relative key slot and row
    // padding. Its painted swatch/text bounds are a separate, tighter frame.
    private static async ValueTask<(double Width, double LineHeight)?> MeasureSideLegendFrameAsync(
        ChartTextMeasurer measure, ChartTextStyle style, IReadOnlyList<ChartLegendEntry> entries)
    {
        if (await measure.TryMeasureNormalLineHeightAsync(style).ConfigureAwait(false) is not { } line) return null;
        double width = 0d;
        foreach (var entry in entries)
            width = Math.Max(width, await measure.MeasureAsync(entry.Name, style).ConfigureAwait(false));
        return (width + .9d * line + HorizontalLegendRowPadding, line);
    }

    private static ChartLegendBox PrepareAreaSideLegend(ChartLegendBox box, ChartFrameBox frame,
        int entryCount, ChartTextStyle style, double normalLineHeight)
    {
        double marker = .45d * normalLineHeight;
        double row = HorizontalLegendLineBoxScale * normalLineHeight + HorizontalLegendRowPadding;
        double textX = box.X + box.MarkerWidth + box.TextGap;
        double x = textX - 1.5d * marker;
        double center = frame.Y + frame.Height / 2d;
        // The mixed-ink Office control keeps one font baseline per row.
        // Preserve its legacy offset while key size and row placement use the
        // measured line box; the remaining baseline residuals stay explicit.
        double baselineOffset = style.FontSize * PptxChartMetricRules.LegendSideFillBaselineCenterOffsetFactor;
        double height = entryCount * row;
        return box with { X = x, Width = box.X + box.Width - x, MarkerSize = marker,
            MarkerWidth = marker, TextGap = marker / 2d, LineHeight = row,
            FirstY = center - baselineOffset + (entryCount - 1d) * row / 2d,
            ClipY = center - height / 2d, ClipHeight = height,
            // Native entry/key paint insets, confirmed on unseen fonts/sizes,
            // move the key inside its slot without moving text or clip frames.
            // The available text gap bounds the inset for very small keys.
            MarkerOffset = (Math.Min(.25d, marker / 2d), baselineOffset - marker / 2d) };
    }

    private static ChartLegendBox ResolveChartLegendBox(ChartFrameBox frame, ChartPlotBox plotBox, IReadOnlyList<ChartLegendEntry> entries, ChartLegendLayout layout, ChartTextStyle style, ChartTextMeasurer textMeasurer, ChartLegendPlacement placement, double legendLeadExtra = 0d, bool doughnutRightLegend = false, bool doughnutLeftLegend = false, double doughnutRingCenterY = 0d, bool scatterLegend = false)
    {
        double fontSize = style.FontSize;
        double markerSize = fontSize * PptxChartMetricRules.LegendMarkerSizeFactor;
        bool horizontal = IsHorizontalLegendPosition(layout.PositionKind);
        bool sideStrokeLegend = !horizontal && entries.All(entry => entry.Stroke is not null && entry.Fill is null);
        bool IsSameChartBox()
        {
            const double tolerance = 0.01d;
            return Math.Abs(plotBox.X - frame.X) <= tolerance &&
                Math.Abs(plotBox.Y - frame.Y) <= tolerance &&
                Math.Abs(plotBox.Width - frame.Width) <= tolerance &&
                Math.Abs(plotBox.Height - frame.Height) <= tolerance;
        }

        bool fillLegendInFullFrame = !sideStrokeLegend && IsSameChartBox();
        bool sideFillLegend = !horizontal && !fillLegendInFullFrame && !sideStrokeLegend && entries.Any(entry => entry.Fill is not null);
        bool sideFillLegendInFullFrame = !horizontal && fillLegendInFullFrame;
        // Doughnut right legends (exploded or not) share the measured vertical anchor; manual-layout
        // charts keep the legacy placement for lack of evidence.
        bool useDoughnutRightAnchor = doughnutRightLegend && sideFillLegendInFullFrame;
        // Doughnut left legends share the pattern with their own measured shift; the left x anchor
        // stays legacy.
        bool useDoughnutLeftAnchor = doughnutLeftLegend && sideFillLegendInFullFrame;
        // Shared vertical anchor: right and left blocks sit below the plot middle by their own
        // measured shifts; every other side legend keeps the centered anchor.
        double doughnutLegendVerticalShift = useDoughnutRightAnchor
            ? PptxChartMetricRules.DoughnutRightLegendVerticalShift
            : useDoughnutLeftAnchor ? PptxChartMetricRules.DoughnutLeftLegendVerticalShift : 0d;
        // The x re-anchor below now covers every doughnut right legend (exploded or not): the
        // Office block right-anchors to the 10pt tail edge content-tight on eight renders.
        double lineHeight = ComputeFullFrameFillLegendLineHeight(fontSize, sideFillLegendInFullFrame, sideStrokeLegend, sideFillLegend);
        double sideGap = sideStrokeLegend
            ? fontSize * PptxChartMetricRules.LegendSideStrokeGapFactor
            : PptxChartMetricRules.LegendSideGap;
        double markerWidth = sideStrokeLegend
            ? fontSize * PptxChartMetricRules.LegendSideStrokeMarkerWidthFactor
            : horizontal && layout.PositionKind == PptxSceneChartLegendPosition.Bottom &&
                entries.All(entry => entry.Stroke is not null && entry.Fill is null)
                ? PptxChartMetricRules.LegendBottomStrokeMarkerWidth : markerSize;
        bool bottomLegend = layout.PositionKind == PptxSceneChartLegendPosition.Bottom;
        double horizontalTextGap = ComputeHorizontalLegendTextGap(fontSize, bottomLegend);
        // Automatic horizontal rows use their packed gap for the painted text
        // origin. Authored top boxes keep their existing origin policy.
        double textGap = horizontal && (bottomLegend || !layout.Layout.HasGeometryValues)
            ? horizontalTextGap
            : ResolveSideLegendTextGap(placement, useDoughnutRightAnchor, useDoughnutLeftAnchor, sideStrokeLegend, fontSize, layout.Overlay);
        double GetSideLegendContentWidth()
        {
            double contentWidth = entries.Count == 0
                ? 0d
                : entries.Max(entry => markerWidth + textGap + textMeasurer.Measure(entry.Name, style));
            // Exploded doughnut boxes run content-tight like the Office block (narrow Office box
            // is 25pt with ~10pt names, well under the minimum factor); no other path changes.
            return useDoughnutRightAnchor ? contentWidth : Math.Max(style.FontSize * PptxChartMetricRules.LegendSideFillMinimumWidthFactor, contentWidth);
        }

        double horizontalEntryPadding = horizontal
            ? ResolveHorizontalLegendInterEntryGap(entries, style, textMeasurer, bottomLegend)
            : 0d;

        double GetPackedHorizontalLegendWidth()
        {
            double packedWidth = 0d;
            foreach (ChartLegendEntry entry in entries)
            {
                packedWidth += GetPackedHorizontalLegendEntryWidth(textMeasurer.Measure(entry.Name, style), markerWidth, horizontalTextGap, horizontalEntryPadding);
            }

            // Office rows carry no trailing padding after the last entry (botleg block
            // matches the untrailed sum within 0.02); the padding still separates entries.
            if (entries.Count > 0)
            {
                packedWidth -= horizontalEntryPadding;
            }

            return Math.Max(1d, packedWidth);
        }

        // Area right legends right-anchor to the frame tail, so their box must be
        // content-tight like the Office block; the plot-relative ratio floor would
        // over-widen it by ~33pt.
        bool areaRightLegend = sideFillLegend && placement == ChartLegendPlacement.AreaRightLegend;
        double width = horizontal
            ? Math.Min(plotBox.Width, GetPackedHorizontalLegendWidth())
            : Math.Max(
                sideStrokeLegend || sideFillLegendInFullFrame || areaRightLegend
                    ? 0d
                    : Math.Max(PptxChartMetricRules.LegendMinimumSideWidth, plotBox.Width * PptxChartMetricRules.LegendSideWidthRatio),
                GetSideLegendContentWidth());
        double x = layout.PositionKind switch
        {
            // Doughnut left blocks grow rightward from a fixed head edge (four Office renders).
            _ when useDoughnutLeftAnchor => frame.X + PptxChartMetricRules.DoughnutLeftLegendHeadInset,
            PptxSceneChartLegendPosition.Left when sideFillLegendInFullFrame => frame.X + frame.Width * PptxChartMetricRules.LegendFullFrameSideInsetRatio,
            PptxSceneChartLegendPosition.Left => Math.Max(0d, plotBox.X - width - sideGap),
            // Bottom blocks anchor to the frame center plus a marker-relative bias (Office block
            // centers within 0.05 of frame-center plus markerSize over 4 plus 0.65 across twelve
            // renders); top-positioned legends keep the plot-centered legacy for lack of evidence.
            _ when horizontal && layout.PositionKind == PptxSceneChartLegendPosition.Bottom => ResolveBottomLegendFrameAnchorX(frame.X, frame.Width, width, markerSize),
            _ when horizontal => plotBox.X + (plotBox.Width - width) / 2d,
            // Doughnut right blocks right-anchor to the tail edge like the Office block (right
            // edge 10pt inside the frame on eight Office renders, same tail as the geometry).
            _ when useDoughnutRightAnchor => frame.X + frame.Width - PptxChartMetricRules.DoughnutRightLegendTail - width,
            _ when sideFillLegendInFullFrame && layout.Overlay => frame.X + frame.Width - PptxChartMetricRules.DoughnutRightLegendTail - width,
            _ when sideFillLegendInFullFrame => frame.X + frame.Width - width,
            _ when sideFillLegend && placement == ChartLegendPlacement.BubbleTitleRightLegend => frame.X + frame.Width * PptxChartMetricRules.BubbleTitleRightLegendSwatchXRatio,
            _ when sideFillLegend && placement == ChartLegendPlacement.AreaRightLegend && !layout.Overlay && layout.PositionKind == PptxSceneChartLegendPosition.Right => frame.X + frame.Width - PptxChartMetricRules.AreaRightLegendTail - width,
            _ when sideFillLegend => plotBox.X + plotBox.Width + sideGap + frame.Width * PptxChartMetricRules.LegendSideFillContentBoxReservedBandOffsetFactor,
            _ when !sideStrokeLegend => plotBox.X + plotBox.Width + sideGap + frame.Width * PptxChartMetricRules.LegendSideFillReservedBandOffsetFactor,
            _ => ResolveStrokeLegendRightX(plotBox.X + plotBox.Width, sideGap, legendLeadExtra)
        };

        List<double> legendMarkerSizes = new(entries.Count);
        foreach (ChartLegendEntry legendEntry in entries)
        {
            if (legendEntry.Marker is { } legendMarker)
            {
                legendMarkerSizes.Add(legendMarker.Size);
            }
        }

                double firstY = layout.PositionKind switch
        {
            PptxSceneChartLegendPosition.Bottom when fillLegendInFullFrame => frame.Y + lineHeight * PptxChartMetricRules.LegendFullFrameBottomBaselineFactor,
            PptxSceneChartLegendPosition.Top when fillLegendInFullFrame => frame.Y + frame.Height - lineHeight * PptxChartMetricRules.LegendFullFrameTopBaselineFactor,
            PptxSceneChartLegendPosition.Bottom => frame.Y + PptxChartMetricRules.LegendBottomFramePad + fontSize * PptxChartMetricRules.LegendBottomBaselineFontFactor,
            PptxSceneChartLegendPosition.Top => plotBox.Y + plotBox.Height + lineHeight * PptxChartMetricRules.LegendTopOffsetFactor,
            _ when sideStrokeLegend => plotBox.Y + plotBox.Height / 2d -
                fontSize * ResolveSideStrokeLegendCenterOffsetFactor(legendMarkerSizes, scatterLegend) +
                (entries.Count - 1) * lineHeight / 2d,
            _ when sideFillLegend && placement == ChartLegendPlacement.BubbleTitleRightLegend => frame.Y + frame.Height * PptxChartMetricRules.BubbleTitleRightLegendSwatchYRatio,
            _ when sideFillLegend => frame.Y + frame.Height / 2d -
                fontSize * PptxChartMetricRules.LegendSideFillBaselineCenterOffsetFactor +
                (entries.Count - 1) * lineHeight / 2d,
            // Left blocks hang below the ring center (exact on landscape probes, 0.2 residual on
            // square); right blocks keep the plot-relative shift proven by the short-plot probe.
            _ when !sideStrokeLegend && !horizontal => (useDoughnutLeftAnchor && doughnutRingCenterY > 0d ? doughnutRingCenterY : frame.Y + frame.Height / 2d) -
                doughnutLegendVerticalShift - ComputeOverlayLegendVerticalShift(markerSize, layout.Overlay) +
                (entries.Count - 1) * lineHeight / 2d,
            _ when !horizontal => plotBox.Y + plotBox.Height / 2d +
                fontSize * PptxChartMetricRules.LegendMarkerBaselineFactor +
                (entries.Count - 1) * lineHeight / 2d,
            _ => plotBox.Y + plotBox.Height - lineHeight
        };
        double clipHeight = horizontal ? lineHeight * PptxChartMetricRules.LegendHorizontalClipHeightFactor : Math.Max(lineHeight, entries.Count * lineHeight);
        double clipY = horizontal ? firstY : Math.Max(0d, firstY - (entries.Count - 1) * lineHeight);
        if (TryBuildManualLayoutBox(layout.Layout, frame, new ChartLayoutBox(x, clipY, width, clipHeight), out ChartLayoutBox manualBox, true, false))
        {
            x = manualBox.X;
            width = manualBox.Width;
            if (layout.Layout.Width is > 0d and <= 1d &&
                layout.Layout.X is double authoredX && authoredX <= 1d &&
                authoredX >= (IsManualLayoutFactorMode(layout.Layout.XModeKind) ? -1d : 0d))
            {
                // MS-OI29500 x (Left) moves a valid authored box inside the
                // chart while preserving its width. Keys and text share it.
                x = Math.Min(x, frame.X + Math.Max(0d, frame.Width - width));
            }
            clipY = manualBox.Y;
            clipHeight = manualBox.Height;
            firstY = horizontal
                ? manualBox.Y
                : manualBox.Y + manualBox.Height - lineHeight;
        }

        return new ChartLegendBox(x, clipY, width, clipHeight, firstY, lineHeight, markerSize, markerWidth,
            textGap, horizontal, sideStrokeLegend, PackedEntryPadding: horizontalEntryPadding);
    }

    private static double ComputeOverlayLegendVerticalShift(double markerSize, bool overlayLegend)
    {
        // Overlay legend blocks center a half marker below the frame middle on two Office
        // renders (n=4 shift 5.01, n=3 shift 5.03, fs24 middle shift 6.64): markerSize/2 lands
        // within 0.06 on all three. Sole overlay legend in corpus is doughnut-right; other
        // kinds keep legacy output through the flag, unobserved.
        return overlayLegend ? markerSize / 2d : 0d;
    }

    private static double ComputeFullFrameFillLegendLineHeight(double fontSize, bool fullFrameFillLegend, bool sideStrokeLegend, bool sideFillLegend)
    {
        return fullFrameFillLegend
            ? PptxChartMetricRules.FullFrameFillLegendLineHeightPerFontSize * fontSize + PptxChartMetricRules.FullFrameFillLegendLineHeightBase
            : fontSize * ((sideStrokeLegend || sideFillLegend)
                ? PptxChartMetricRules.LegendSideStrokeLineHeightFactor
                : PptxChartMetricRules.LegendLineHeightFactor);
    }

    internal static double ComputeHorizontalLegendTextGap(double fontSize, bool bottomLegend)
    {
        return bottomLegend
            ? PptxChartMetricRules.LegendHorizontalTextGapFactor * fontSize + PptxChartMetricRules.LegendHorizontalTextGapIntercept
            : PptxChartMetricRules.LegendTextGap;
    }

    internal static double ComputeHorizontalLegendInterEntryGap(double fontSize, double advanceRange, bool bottomLegend)
    {
        return bottomLegend
            ? PptxChartMetricRules.LegendHorizontalInterEntryGapFactor * fontSize
                - PptxChartMetricRules.LegendHorizontalInterEntryGapRangeFactor * advanceRange
                + PptxChartMetricRules.LegendHorizontalInterEntryGapBase
            : PptxChartMetricRules.LegendHorizontalEntryPadding;
    }

    // Per-series bottom inter answers to mean measured advance (five Office knots
    // within 0.062); series-tagged fill-only entries take this arm so point/category
    // and stroke-key entries keep the range law untouched.
    private static double ResolveHorizontalLegendInterEntryGap(IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style, ChartTextMeasurer textMeasurer, bool bottomLegend)
    {
        if (!bottomLegend)
        {
            return ComputeHorizontalLegendInterEntryGap(style.FontSize, advanceRange: 0d, bottomLegend: false);
        }
        if (entries.Count > 0 && entries.All(entry => entry.IsSeriesKey && entry.Fill is not null && entry.Stroke is null))
        {
            return ComputePerSeriesHorizontalLegendInterEntryGap(style.FontSize, ComputeHorizontalLegendAdvanceMean(entries, style, textMeasurer));
        }

        double advanceRange = ComputeHorizontalLegendAdvanceRange(entries, style, textMeasurer);
        return ComputeHorizontalLegendInterEntryGap(style.FontSize, advanceRange, bottomLegend: true);
    }

    // Pure per-series bottom-inter law for the reflection pin (five Office knots
    // within 0.062 with two spare DOF).
    private static double ComputePerSeriesHorizontalLegendInterEntryGap(double fontSize, double meanAdvance)
    {
        return PptxChartMetricRules.LegendPerSeriesInterEntryGapBase + PptxChartMetricRules.LegendPerSeriesInterEntryGapFontSizeFactor * fontSize + PptxChartMetricRules.LegendPerSeriesInterEntryGapMeanAdvanceFactor * meanAdvance;
    }

    // Frame-anchored bottom-legend block X for the reflection pin.
    private static double ResolveBottomLegendFrameAnchorX(double frameX, double frameWidth, double blockWidth, double markerSize)
    {
        return frameX + (frameWidth - blockWidth) / 2d + markerSize / 4d + PptxChartMetricRules.LegendBottomFrameAnchorBias;
    }

    private static double ComputeHorizontalLegendAdvanceMean(IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style, ChartTextMeasurer textMeasurer)
    {
        double totalAdvance = 0d;
        foreach (ChartLegendEntry entry in entries)
        {
            totalAdvance += textMeasurer.Measure(entry.Name, style);
        }

        return entries.Count == 0 ? 0d : totalAdvance / entries.Count;
    }

    private static double ComputeHorizontalLegendAdvanceRange(IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style, ChartTextMeasurer textMeasurer)
    {
        double minAdvance = double.MaxValue;
        double maxAdvance = 0d;
        foreach (ChartLegendEntry entry in entries)
        {
            double advance = textMeasurer.Measure(entry.Name, style);
            if (advance < minAdvance)
            {
                minAdvance = advance;
            }

            if (advance > maxAdvance)
            {
                maxAdvance = advance;
            }
        }

        return entries.Count < 2 ? 0d : Math.Max(0d, maxAdvance - minAdvance);
    }

    private static double GetPackedHorizontalLegendEntryWidth(double textAdvance, double markerWidth, double textGap, double entryPadding)
    {
        return markerWidth + textGap + textAdvance + entryPadding;
    }

    private static bool IsOoxmlTrue(string? value)
    {
        return OoxBoolean.IsTrue(value);
    }

}
