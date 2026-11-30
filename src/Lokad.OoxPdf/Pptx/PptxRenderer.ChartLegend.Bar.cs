using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    // Office controls across Aptos/Calibri/Arial/Times, sizes and wrapped rows.
    // Row advance, occupied height and frame inset are separate measurements.
    private const double HorizontalLegendLineBoxScale = 0.99d;
    private const double HorizontalLegendRowPadding = 6d;
    private const double HorizontalLegendFrameInset = 6d;
    private const double HorizontalLegendWrappedHeightTrim = 1.5d;

    private static bool UsesAutomaticBarFrame(ChartBarPlotOptions options, PptxSceneChart chart, ChartLegendLayout legend)
    {
        // Column bottom legends share the measured row owner. Composed plots,
        // axis-title furniture and other legend sides retain their source layout.
        if (options.BarDirection != PptxSceneChartBarDirection.Bar)
        {
            ChartAxisTitleReserveSides titles = ReadDefaultAxisTitleReserveSides(chart);
            if (chart.Plots.Count != 1 || legend.PositionKind != PptxSceneChartLegendPosition.Bottom ||
                titles.HasHorizontalTitle || titles.HasVerticalTitle)
                return false;
        }
        return !chart.PlotAreaLayout.HasGeometryValues && !legend.Layout.HasGeometryValues &&
            (!legend.Visible || legend.Overlay ||
                legend.PositionKind is PptxSceneChartLegendPosition.Top or PptxSceneChartLegendPosition.Bottom);
    }

    private static bool UsesMeasuredBarLegend(ChartBarPlotOptions options, PptxSceneChart chart, ChartLegendLayout legend) =>
        UsesAutomaticBarFrame(options, chart, legend) && legend.Visible;

    private static bool RemoveDeletedBarLegendEntries(PptxSceneChart chart, List<ChartLegendEntry> entries,
        PptxSceneChartPlot? scatterPlot, CancellationToken cancellationToken)
    {
        if (chart.Legend.DeletedEntryIndices is not { } deletions) return false;

        // PowerPoint writes the completed legend's display slot. The renderer
        // assembles bars, lines and an independently placed scatter group in that order.
        // Keep deletions inactive if the authored and assembled orders disagree.
        int sourceCount = 0;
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

            int previousOrder = -1;
            // The scene already sorts each group. Compare the source order
            // before that normalization so reordered legacy cases keep their fallback.
            foreach (var series in plot.Source.Elements(ChartNamespace + "ser"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (series.Element(ChartNamespace + "trendline") is not null ||
                    PptxSceneBuilder.ReadChartElementIntWithValue(series, "order").Value is not int order || order <= previousOrder)
                    return false;
                previousOrder = order;
                sourceCount++;
            }
        }

        if (sourceCount != entries.Count) return false;
        int slot = 0;
        return entries.RemoveAll(_ => deletions.Contains(slot++)) != 0;
    }

    private static bool IsLegendBaselineClipped(ChartLegendBox box, double baseline) =>
        baseline - box.ContentDescent < box.ClipY - 0.001d ||
        baseline + (box.ContentAscent ?? box.LineHeight) > box.ClipY + box.ClipHeight + 0.001d;

    private static async ValueTask<ChartLayout> AdmitAutomaticBarRightLegendAsync(
        ChartLayout layout, PptxSceneChart chart, IReadOnlyList<ChartLegendEntry> entries,
        ChartTextStyle style, PresentationFontResolver resolver, double pageWidth)
    {
        if (layout.ManualPlotLayoutApplied || chart.PlotAreaLayout.HasGeometryValues ||
            !layout.Legend.Visible || layout.Legend.Overlay ||
            layout.Legend.PositionKind != PptxSceneChartLegendPosition.Right ||
            layout.Legend.Layout.HasGeometryValues || entries.Count == 0)
            return layout;

        double frameRight = layout.Frame.X + layout.Frame.Width;
        // Authored off-page charts keep their crop. Admission repairs computed
        // overflow from a chart that was placed completely inside the page.
        if (layout.Frame.X < 0d || frameRight > pageWidth) return layout;

        var measure = new ChartTextMeasurer(resolver, kerningEnabled: false);
        await measure.PrepareAsync(entries.Select(entry => entry.Name), style).ConfigureAwait(false);
        ChartLegendBox box = ResolveChartLegendBox(layout.Frame, layout.PlotBox, entries,
            layout.Legend, style, measure, ChartLegendPlacement.Default);
        double contentWidth = entries.Max(entry => box.MarkerWidth + box.TextGap + measure.Measure(entry.Name, style));
        // Retain qualified placement when the painted content fits the page.
        // Otherwise the automatic plot must make room for the same measured
        // legend box that painting consumes; moving only the legend can overlap
        // bars. Empty allocation tails alone do not move accepted content.
        if (box.X + contentWidth <= pageWidth) return layout;
        double reserve = box.X + box.Width - frameRight;
        if (!double.IsFinite(reserve) || reserve <= 0d || layout.PlotBox.Width - reserve < 1d)
            return layout; // The existing unfit-frame fallback remains explicit.
        return layout with
        {
            PlotBox = layout.PlotBox with { Width = layout.PlotBox.Width - reserve },
            PlotAreaBox = layout.PlotAreaBox with { Width = Math.Max(1d, layout.PlotAreaBox.Width - reserve) }
        };
    }

    private static IReadOnlyList<ChartLegendEntry> BuildBarCategoryLegendEntries(
        PptxTheme theme, PptxColorMap colorMap, ChartColorPalette palette,
        PptxSceneChartPlot plot, ChartIndexedNumberVector vector,
        ChartBarPlotOptions options, IReadOnlyList<ChartSeriesFill?> seriesFills,
        IReadOnlyList<ChartSeriesStroke?> seriesStrokes,
        IReadOnlyList<IReadOnlyDictionary<int, ChartSeriesFill>> pointFills,
        IReadOnlyList<IReadOnlyDictionary<int, ChartSeriesStroke>> pointStrokes,
        ChartWorkbookData? workbook, bool plotVisibleOnly)
    {
        int count = vector.DensePointCount();
        Dictionary<int, ChartIndexedNumberPoint> points = BuildDensePointIndex(vector);
        double Value(int index) => points.TryGetValue(index, out var point) ? point.Value ?? 0d : 0d;
        ChartSeriesFill Fill(int index) => ResolveBarPointFill(theme, colorMap, palette, 0, index, 1,
            options.VaryColors, seriesFills, pointFills, count, Value(index), options.InvertsNegativePoint(0, index));
        ChartSeriesStroke? Stroke(int index) => pointStrokes.Count > 0 && pointStrokes[0].TryGetValue(index, out var stroke)
            ? stroke : seriesStrokes.Count > 0 && seriesStrokes[0] is { } seriesStroke
                ? seriesStroke : ResolveNegativeBarFallbackStroke(pointStrokes, 0, index, Value(index), options.InvertsNegativePoint(0, index));
        return BuildCategoryFillLegendEntries(theme, colorMap, palette, plot, pointFills[0],
            workbook, plotVisibleOnly, count, Enumerable.Range(0, count), Fill, Stroke);
    }

    // Measure once, reserve automatic plot space, then give painting the same rows.
    // Authored data frames and overlay legends do not reserve plot space.
    private static async ValueTask<(ChartLayout Layout, ChartLegendBox? Box, double? AllocationBand)> LayoutChartLegendRowsAsync(
        ChartLayout layout, IReadOnlyList<ChartLegendEntry> entries, ChartTextStyle style,
        PresentationFontResolver resolver, PptxRenderContext context, double maximumRowWidth, bool measuredBand,
        bool preserveFittingRow = false)
    {
        if (!layout.Legend.Visible || entries.Count == 0) { return (layout, default(ChartLegendBox), 0d); }
        var measure = new ChartTextMeasurer(resolver, kerningEnabled: false);
        await measure.PrepareAsync(entries.Select(entry => entry.Name), style).ConfigureAwait(false);
        ChartLegendBox box = ResolveChartLegendBox(layout.Frame, layout.PlotBox, entries,
            layout.Legend, style, measure, ChartLegendPlacement.Default);
        if (!box.Horizontal) { return (layout, box, null); }
        bool authoredFrame = layout.Legend.Layout.HasGeometryValues;
        bool bottom = layout.Legend.PositionKind == PptxSceneChartLegendPosition.Bottom;
        bool packedAsBottom = bottom || measuredBand;
        double gap = ComputeHorizontalLegendTextGap(style.FontSize, packedAsBottom);
        double padding = packedAsBottom == bottom ? box.PackedEntryPadding
            : ResolveHorizontalLegendInterEntryGap(entries, style, measure, packedAsBottom);
        var lineBox = measuredBand ? await measure.MeasureLineBoxAsync(style).ConfigureAwait(false) : default;
        if (measuredBand)
            box = box with { LineHeight = authoredFrame ? lineBox.Height : lineBox.Height * HorizontalLegendLineBoxScale + HorizontalLegendRowPadding,
                TextGap = gap, ContentAscent = Math.Max(lineBox.Ascent, box.MarkerSize), ContentDescent = lineBox.Descent };
        // The container supplies its row constraint; bar frames include the
        // axis strips, while line rows follow their plot width. Manual legends
        // keep their authored width. Painting consumes these same packed frames.
        double availableWidth = authoredFrame ? box.Width : Math.Min(layout.Frame.Width, maximumRowWidth);
        double[] widths = new double[entries.Count];
        var rows = new List<(int Start, int End, double Width)>();
        bool automaticLegend = !authoredFrame &&
            (measuredBand || !layout.ManualPlotLayoutApplied);
        // Filled keys share natural-row admission and wrapped columns, whether
        // they identify series or categories and whether their keys have strokes.
        bool measuredFillGrid = measuredBand &&
            entries.All(entry => entry.Fill is not null);
        double naturalWidth = 0d, widestNaturalCell = 0d;
        for (int i = 0; i < entries.Count; i++)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            double textAdvance = measure.Measure(entries[i].Name, style);
            widths[i] = GetPackedHorizontalLegendEntryWidth(textAdvance, box.MarkerWidth, gap, padding);
            if (measuredFillGrid)
            {
                double naturalCell = textAdvance + box.MarkerWidth + box.MarkerSize;
                naturalWidth += naturalCell;
                widestNaturalCell = Math.Max(widestNaturalCell, naturalCell);
            }
        }
        if (measuredFillGrid)
        {
            // Office's automatic fill legend first admits a natural single row.
            // Wrapped rows use equal cells, including the incomplete last row;
            // alternating short/long names still occupy the widest cell. The
            // independently observed automatic frame limit owns one-row
            // admission; authored containers retain their supplied extent.
            if (!authoredFrame) availableWidth = Math.Min(availableWidth, layout.Frame.Width * 0.9d);
            if (naturalWidth <= availableWidth)
            {
                double packedWidth = widths.Sum() - padding;
                if (entries.Count > 1 && packedWidth > availableWidth)
                {
                    // Use ordinary horizontal spacing when preferred spacing
                    // exceeds the automatic row. Distribute any remaining
                    // shortage across gaps without changing row admission.
                    int gapCount = entries.Count - 1;
                    double overflow = packedWidth - availableWidth;
                    double reduction = overflow / gapCount;
                    if (!authoredFrame)
                    {
                        double range = ComputeHorizontalLegendAdvanceRange(entries, style, measure);
                        double ordinaryPadding = ComputeHorizontalLegendInterEntryGap(style.FontSize, range, bottomLegend: true);
                        reduction = Math.Max(reduction, padding - Math.Max(0d, ordinaryPadding));
                    }
                    padding -= reduction;
                    for (int i = 0; i < widths.Length; i++)
                    {
                        context.CancellationToken.ThrowIfCancellationRequested();
                        widths[i] -= reduction;
                    }
                    packedWidth = availableWidth - Math.Max(0d, reduction * gapCount - overflow);
                }
                rows.Add((0, entries.Count, Math.Max(0d, packedWidth)));
            }
            else
            {
                int capacity = (int)Math.Min(entries.Count, Math.Max(1d, Math.Floor(availableWidth / widestNaturalCell)));
                int rowCount = (entries.Count - 1) / capacity + 1;
                int columns = (entries.Count - 1) / rowCount + 1;
                double cellWidth = authoredFrame ? availableWidth / columns : widestNaturalCell;
                Array.Fill(widths, cellWidth);
                // Cell stride includes a marker-sized tail. The final cell's
                // occupied extent ends with its key/text gap instead.
                padding = authoredFrame ? 0d : box.MarkerSize - gap;
                for (int start = 0; start < entries.Count; start += columns)
                {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    rows.Add((start, Math.Min(entries.Count, start + columns), columns * cellWidth - padding));
                }
            }
        }
        else
        {
            int start = 0;
            double width = 0d;
            for (int i = 0; i < entries.Count; i++)
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (i > start && width + widths[i] - padding > availableWidth)
                {
                    rows.Add((start, i, Math.Max(0d, width - padding)));
                    start = i;
                    width = 0d;
                }
                width += widths[i];
            }
            rows.Add((start, entries.Count, Math.Max(0d, width - padding)));
        }
        if (preserveFittingRow)
        {
            if (rows.Count == 1 && rows[0].Width <= availableWidth)
                return (layout, null, null);
            // Leave a complete first row inside the frame, including overlays
            // whose plot can extend past the old top legend's baseline.
            double firstBaseline = Math.Min(box.FirstY, layout.Frame.Y + layout.Frame.Height - box.LineHeight);
            box = box with { FirstY = firstBaseline, ClipY = firstBaseline };
        }

        if (!measuredFillGrid && measuredBand && rows.Count > 1 && widths.Max() <= availableWidth + padding)
        {
            // Greedy packing establishes the required row count. Minimize its
            // widest row so wrapped legends stay balanced without reordering.
            int rowCount = rows.Count;
            int CountRows(double limit)
            {
                int count = 1;
                double used = 0d;
                foreach (double entryWidth in widths)
                {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    if (used > 0d && used + entryWidth > limit) { count++; used = 0d; }
                    used += entryWidth;
                }
                return count;
            }
            double lower = widths.Max();
            double upper = availableWidth + padding;
            for (int step = 0; step < 32 && upper - lower > 0.01d; step++)
            {
                double middle = (lower + upper) / 2d;
                if (CountRows(middle) <= rowCount) { upper = middle; } else { lower = middle; }
            }
            rows.Clear();
            int start = 0;
            double width = 0d;
            for (int i = 0; i < entries.Count; i++)
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (i > start && width + widths[i] > upper)
                {
                    rows.Add((start, i, Math.Max(0d, width - padding)));
                    start = i;
                    width = 0d;
                }
                width += widths[i];
            }
            rows.Add((start, entries.Count, Math.Max(0d, width - padding)));
        }
        // Office limits automatic legends to whole rows within half the chart
        // height, including overlay legends. Authored geometry keeps its bounds.
        int admittedRowCount = automaticLegend
            ? (int)Math.Min(rows.Count, Math.Max(0d, Math.Floor(layout.Frame.Height / (2d * box.LineHeight))))
            : rows.Count;
        // Truncated Office legends allocate one further row at the tail; only
        // the admitted rows paint. Complete legends keep their existing extent.
        int placementRowCount = admittedRowCount + (admittedRowCount > 0 && admittedRowCount < rows.Count ? 1 : 0);
        if (!authoredFrame)
        {
            double packedWidth = Math.Min(availableWidth, rows.Max(row => row.Width));
            double x = packedAsBottom
                ? ResolveBottomLegendFrameAnchorX(layout.Frame.X, layout.Frame.Width, packedWidth, box.MarkerSize)
                : layout.Frame.X + (layout.Frame.Width - packedWidth) / 2d;
            box = box with { X = x, Width = packedWidth };
        }
        double firstY, clipY, clipHeight;
        double rowAdvance = box.LineHeight;
        double? allocationBand = null;
        if (measuredBand && authoredFrame)
        {
            // An authored rectangle supplies the row cells, not an automatic
            // plot reservation. Center each measured line in its cell; preserve
            // overflowing-row diagnostics rather than shrinking the text.
            clipY = box.ClipY;
            clipHeight = box.ClipHeight;
            rowAdvance = Math.Max(box.LineHeight, clipHeight / placementRowCount);
            firstY = clipY + clipHeight - (rowAdvance + lineBox.Ascent - lineBox.Descent) / 2d;
            allocationBand = 0d;
        }
        else if (measuredBand)
        {
            double occupied = placementRowCount * box.LineHeight - (placementRowCount > 1 ? HorizontalLegendWrappedHeightTrim : 0d);
            double requiredBand = admittedRowCount == 0 ? 0d : occupied + HorizontalLegendFrameInset;
            // Automatic scale allocation precedes authored plot placement.
            // Its legend footprint survives even when the data frame reserves none.
            allocationBand = layout.Legend.Overlay ? 0d : requiredBand;
            double reserved = layout.Legend.Overlay || layout.ManualPlotLayoutApplied
                ? 0d : Math.Min(requiredBand, Math.Max(0d, layout.PlotBox.Height - 1d));
            double topContent = Math.Max(0d, layout.Frame.Y + layout.Frame.Height -
                PptxChartMetricRules.HorizontalBarPlotTopReserve - layout.PlotBox.Y - layout.PlotBox.Height);
            double legendTop = bottom
                ? Math.Min(layout.Frame.Y + HorizontalLegendFrameInset + occupied,
                    layout.Frame.Y + layout.Frame.Height - HorizontalLegendFrameInset - topContent)
                : layout.Frame.Y + layout.Frame.Height - HorizontalLegendFrameInset - topContent;
            clipY = bottom ? layout.Frame.Y + HorizontalLegendFrameInset :
                Math.Max(layout.Frame.Y + HorizontalLegendFrameInset, legendTop - occupied);
            clipHeight = Math.Max(0d, legendTop - clipY);
            double baselineInset = PptxChartMetricRules.LegendBottomFramePad +
                style.FontSize * PptxChartMetricRules.LegendBottomBaselineFontFactor - HorizontalLegendFrameInset;
            firstY = legendTop - box.LineHeight + baselineInset;
            double shift = bottom ? reserved : 0d;
            layout = layout with
            {
                PlotBox = layout.PlotBox with { Y = layout.PlotBox.Y + shift, Height = layout.PlotBox.Height - reserved },
                PlotAreaBox = layout.PlotAreaBox with { Y = layout.PlotAreaBox.Y + shift, Height = Math.Max(1d, layout.PlotAreaBox.Height - reserved) }
            };
        }
        else
        {
            double extra = Math.Max(0, placementRowCount - 1) * box.LineHeight;
            bool automatic = !layout.Legend.Overlay && !authoredFrame && !layout.ManualPlotLayoutApplied;
            double reserved = automatic ? Math.Min(extra, Math.Max(0d, layout.PlotBox.Height - 1d)) : 0d;
            if (reserved > 0d)
            {
                double shift = bottom ? reserved : 0d;
                layout = layout with
                {
                    PlotBox = layout.PlotBox with { Y = layout.PlotBox.Y + shift, Height = layout.PlotBox.Height - reserved },
                    PlotAreaBox = layout.PlotAreaBox with { Y = layout.PlotAreaBox.Y + shift, Height = Math.Max(1d, layout.PlotAreaBox.Height - reserved) }
                };
            }
            double admitted = automatic ? reserved : extra;
            firstY = box.FirstY + (bottom ? admitted : 0d);
            clipY = box.ClipY - (bottom ? 0d : admitted);
            clipHeight = box.ClipHeight + admitted;
            if (authoredFrame)
            {
                clipY = box.ClipY;
                clipHeight = box.ClipHeight;
            }
        }
        double clipTop = Math.Min(layout.Frame.Y + layout.Frame.Height, clipY + clipHeight);
        clipY = Math.Max(layout.Frame.Y, clipY);
        clipHeight = Math.Max(0d, clipTop - clipY);
        box = box with { ClipY = clipY, ClipHeight = clipHeight };
        var frames = new ChartLegendEntryFrame[admittedRowCount == 0 ? 0 : rows[admittedRowCount - 1].End];
        bool clipped = admittedRowCount < rows.Count;
        for (int row = 0; row < admittedRowCount; row++)
        {
            double x = box.X + Math.Max(0d, (box.Width - rows[row].Width) / 2d);
            double y = firstY - row * rowAdvance;
            for (int i = rows[row].Start; i < rows[row].End; i++)
            {
                double cellInset = authoredFrame && measuredFillGrid && rows.Count > 1
                    ? Math.Max(0d, (widths[i] - widestNaturalCell) / 2d) : 0d;
                frames[i] = new ChartLegendEntryFrame(x + cellInset, y, widths[i] - cellInset);
                clipped |= IsLegendBaselineClipped(box, y) || widths[i] - padding > box.Width;
                clipped |= authoredFrame && measuredFillGrid && rows.Count > 1 && widestNaturalCell > widths[i];
                x += widths[i];
            }
        }
        if (clipped)
        {
            EmitChartDiagnostic(context.DiagnosticSink, "PPTX_UNSUPPORTED_CHART", OoxPdfSeverity.Warning,
                "Legend exceeds its available frame; overflowing entries are clipped.", context.SceneSlide.PartName, context.SlideNumber, "Approximate");
        }
        return (layout, box with { FirstY = firstY, EntryFrames = frames }, allocationBand);
    }
}
