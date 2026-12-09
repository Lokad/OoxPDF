using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal readonly record struct PptxTableFrameMemoKey(PptxSceneNode Node, PptxRenderer.ShapeBounds? Bounds, PptxColorMap ColorMap);

internal sealed class PptxTableFrameMemoKeyComparer : IEqualityComparer<PptxTableFrameMemoKey>
{
    public static readonly PptxTableFrameMemoKeyComparer Instance = new();

    public bool Equals(PptxTableFrameMemoKey left, PptxTableFrameMemoKey right)
    {
        return ReferenceEquals(left.Node, right.Node) &&
            Nullable.Equals(left.Bounds, right.Bounds) &&
            ReferenceEquals(left.ColorMap, right.ColorMap);
    }

    public int GetHashCode(PptxTableFrameMemoKey key)
    {
        return HashCode.Combine(
            System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(key.Node),
            key.Bounds,
            System.Runtime.CompilerServices.RuntimeHelpers.GetHashCode(key.ColorMap));
    }
}

internal sealed partial class PptxRenderer
{
    private const double OfficeTableRowSmallPositiveSlackFactor = 1.05d;
    private const double OfficeMiddleAnchoredTableCellDefaultTopInsetAdjustment = 0.54d;
    private const double OfficeBottomAnchoredTableCellDefaultBottomInsetAdjustment = 0.6d;

    internal sealed record TableFrameLayout(
        IReadOnlyList<PptxPositionedTextSpan> TextSpans,
        IReadOnlyList<PptxTextFrameModelSnapshot> TextFrameSnapshots,
        IReadOnlyList<TableCellFill> CellFills,
        double X,
        double YTop,
        double Width,
        double Height,
        double GridHeight,
        TableDefaultGrid? DefaultGrid,
        IReadOnlyList<TableBorderLine> ExplicitBorders,
        int TextClippedCellCount);

    internal readonly record struct TableCellFill(double X, double Y, double Width, double Height, RgbColor Color, double Alpha,
        PptxSceneGradientFill? Gradient);

    private readonly record struct TableCellTextMeasurement(IReadOnlyList<PptxTextParagraphModel> Paragraphs,
        double? Height, TableVerticalSlots? VerticalSlots = null);

    private readonly record struct TableVerticalSlots(PptxTextOrientation Orientation, string Value, double Advance, int GlyphCount,
        IReadOnlyList<TableVerticalGlyph>? MixedGlyphs = null);

    private readonly record struct TableVerticalGlyph(double X, double Baseline, double Advance, bool Sideways);

    internal sealed record TableDefaultGrid(
        double X,
        double Width,
        IReadOnlyList<double> ColumnEdges,
        IReadOnlyList<double> RowTops,
        PptxSceneTableStyle TableStyle,
        bool[,] SkippedVerticalSegments,
        bool[,] SkippedHorizontalSegments);

    internal static async IAsyncEnumerable<TableFrameLayout> ReadSceneTableLayoutsAsync(PptxRenderContext context)
    {
        foreach (var source in EnumerateScenePaintSources(context.SceneSlide))
        {
            foreach (var (node, bounds) in EnumerateTableFrames(source.Nodes, GroupTransform.Identity, context.CancellationToken))
            {
                if (await GetOrBuildTableFrameLayoutAsync(context, bounds, node, source.ColorMap).ConfigureAwait(false) is { } layout)
                    yield return layout;
            }
        }
    }

    private static IEnumerable<(PptxSceneNode Node, ShapeBounds? Bounds)> EnumerateTableFrames(
        IReadOnlyList<PptxSceneNode> nodes, GroupTransform transform, CancellationToken cancellationToken)
    {
        foreach (PptxSceneNode node in nodes)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (node.Kind == PptxSceneNodeKind.Table)
                yield return (node, GetTableFrameBounds(node, transform));
            else if (node.Kind == PptxSceneNodeKind.Group)
            {
                foreach (var table in EnumerateTableFrames(node.Children,
                    transform.Combine(ToGroupTransform(node.GroupTransform)), cancellationToken))
                    yield return table;
            }
        }
    }

    private static ShapeBounds? GetTableFrameBounds(PptxSceneNode node, GroupTransform transform)
    {
        ShapeBounds source;
        if (node.Bounds is { } rawBounds)
        {
            source = ToShapeBounds(rawBounds);
        }
        else
        {
            XElement? tree = node.Source.Parent;
            if (transform != GroupTransform.Identity || node.IsPlaceholder || node.Table?.GridWidth is null ||
                node.Source.Element(PresentationNamespace + "xfrm") is not null ||
                tree?.Name != PresentationNamespace + "spTree" ||
                tree.Parent?.Name != PresentationNamespace + "cSld" ||
                tree.Parent.Parent?.Name != PresentationNamespace + "sld")
                return null;

            // PowerPoint recovers this table at the slide origin with zero frame extents.
            source = default;
        }
        // A standalone table's grid owns its physical width. Grouped tables
        // retain their established frame-relative scaling path.
        if (IsStandaloneTableFrame(node, transform) && node.Table?.GridWidth is long gridWidth)
        {
            source = source with { Width = gridWidth };
        }
        return transform.Apply(source);
    }

    private static bool IsStandaloneTableFrame(PptxSceneNode node, GroupTransform transform) =>
        transform == GroupTransform.Identity && !node.Source.Ancestors(PresentationNamespace + "grpSp").Any();

    // Font preparation and paint reuse one layout per node, bounds and color map.
    // Paint emits the style diagnostic in slide order.
    private static async ValueTask<TableFrameLayout?> GetOrBuildTableFrameLayoutAsync(
        PptxRenderContext context,
        ShapeBounds? bounds,
        PptxSceneNode node,
        PptxColorMap colorMap)
    {
        if (context.TableFrameMemo is null || node.Table is null)
        {
            return (await BuildTableFrameLayoutAsync(context, bounds, node.Table, colorMap).ConfigureAwait(false));
        }

        var key = new PptxTableFrameMemoKey(node, bounds, colorMap);
        if (context.TableFrameMemo.TryGetValue(key, out TableFrameLayout? cached))
        {
            return cached;
        }

        TableFrameLayout? layout = (await BuildTableFrameLayoutAsync(context, bounds, node.Table, colorMap).ConfigureAwait(false));
        context.TableFrameMemo[key] = layout;
        return layout;
    }

    private static void EmitUnsupportedTableStyleDiagnostic(PptxRenderContext context, PptxSceneTable table)
    {
        PptxSceneTableStyle style = table.Style;
        if (style.HasStyle && !style.IsSupported)
        {
            context.DiagnosticSink?.Invoke(new OoxPdfDiagnostic(
                "PPTX_UNSUPPORTED_TABLE_STYLE",
                OoxPdfSeverity.Warning,
                "Table style is not in the supported built-in style subset and was rendered without Office table-style cascade formatting.",
                context.SceneSlide.PartName,
                context.SlideNumber,
                null,
                "table style",
                "DefaultStyle"));
        }
    }

    private static TableFrameLayout? GetPreparedTableFrameLayout(PptxRenderContext context, PptxSceneNode node,
        ShapeBounds? bounds, PptxColorMap colorMap)
    {
        if (bounds is null || node.Table is null) return null;
        var key = new PptxTableFrameMemoKey(node, bounds, colorMap);
        if (context.TableFrameMemo is null || !context.TableFrameMemo.TryGetValue(key, out TableFrameLayout? layout))
            throw new InvalidOperationException("Table layout must be prepared before painting.");
        return layout;
    }

    private static void RenderTableFrame(PptxRenderContext context, PptxSceneNode node,
        PdfGraphicsBuilder graphics, ShapeBounds? bounds, TableFrameLayout? layout, string? sourcePartName)
    {
        // The style diagnostic keeps its paint-order emission (once per painted table);
        // the layout itself comes from the shared per-slide computation.
        if (bounds is not null && node.Table is not null)
        {
            EmitUnsupportedTableStyleDiagnostic(context, node.Table);
        }

        if (layout is null) return;

        if (layout.TextClippedCellCount > 0)
        {
            context.DiagnosticSink?.Invoke(new OoxPdfDiagnostic(
                "PPTX_TABLE_CELL_TEXT_CLIPPED",
                OoxPdfSeverity.Warning,
                FormattableString.Invariant($"PPTX table clipping omitted all visible text in {layout.TextClippedCellCount} cell(s)."),
                sourcePartName ?? context.SceneSlide.PartName,
                context.SlideNumber,
                Feature: "table cell text",
                Fallback: "Local clip"));
        }

        RenderTableFrameLayout(graphics, layout);
    }

    private static async ValueTask<TableFrameLayout?> BuildTableFrameLayoutAsync(PptxRenderContext context, ShapeBounds? bounds, PptxSceneTable? sceneTable, PptxColorMap colorMap)
    {
        var textSpans = new List<PptxPositionedTextSpan>();
        List<PptxTextFrameModelSnapshot>? textFrames = context.CaptureTableTextFrames ? [] : null;
        var cellFills = new List<TableCellFill>();
        if (bounds is null || sceneTable is not { } table)
        {
            return null;
        }

        IReadOnlyList<double> rawColumnWidths = table.ColumnWidths;
        PptxSceneTableStyle tableStyle = table.Style;

        IReadOnlyList<PptxSceneTableRow> rows = table.Rows;
        if (rawColumnWidths.Count == 0 || rows.Count == 0)
        {
            return null;
        }

        double frameX = OoxUnits.EmuToPoints(bounds.Value.X);
        double frameYTop = OoxUnits.EmuToPoints(bounds.Value.Y);
        double frameWidth = OoxUnits.EmuToPoints(bounds.Value.Width);
        double frameHeight = OoxUnits.EmuToPoints(bounds.Value.Height);
        double frameTop = context.Document.SlideHeightPoints - frameYTop;
        double columnScale = frameWidth / rawColumnWidths.Sum();

        IReadOnlyList<double> rawRowHeights = table.RowHeights;
        if (rawRowHeights.Count != rows.Count)
        {
            return null;
        }

        double declaredTableHeight = rawRowHeights.Sum() * OoxUnits.PointsPerInch / OoxUnits.EmusPerInch;
        double tableHeightSlackFactor = frameHeight / Math.Max(PptxTextMetricRules.TextStateTolerance, declaredTableHeight);
        // bound row/column products before allocating dense border grids.
        // Declared grid columns and rows can both be numerous while actual cells
        // are sparse; their product is not bounded by XML element count.
        const long MaxTableGridSegments = 100_000;
        long verticalSegments;
        long horizontalSegments;
        try
        {
            verticalSegments = checked((long)(rawColumnWidths.Count + 1) * rows.Count);
            horizontalSegments = checked((long)(rows.Count + 1) * rawColumnWidths.Count);
        }
        catch (OverflowException ex)
        {
            throw new OoxPdfLimitExceededException("PPTX table grid exceeds the maximum supported size.", ex);
        }

        if (verticalSegments > MaxTableGridSegments || horizontalSegments > MaxTableGridSegments)
        {
            throw new OoxPdfLimitExceededException(
                "PPTX table grid exceeds the maximum supported cell count of " + MaxTableGridSegments + ".");
        }

        var (rowHeights, textMeasurements, grewToFitText) = await ResolveTableRowHeightsAsync(context, table, rawColumnWidths, rawRowHeights,
            columnScale, frameHeight, tableHeightSlackFactor, colorMap).ConfigureAwait(false);
        // Edges follow logical column order. Cells, fills and both components
        // of the default grid read the same physical coordinates.
        var columnEdges = new double[rawColumnWidths.Count + 1];
        columnEdges[0] = table.RightToLeft ? frameX + frameWidth : frameX;
        double signedColumnScale = table.RightToLeft ? -columnScale : columnScale;
        for (int column = 0; column < rawColumnWidths.Count; column++)
        {
            columnEdges[column + 1] = columnEdges[column] + rawColumnWidths[column] * signedColumnScale;
        }
        double yTop = frameTop;
        var rowTops = new double[rows.Count + 1];
        var skippedVerticalGridSegments = new bool[rawColumnWidths.Count + 1, rows.Count];
        var skippedHorizontalGridSegments = new bool[rows.Count + 1, rawColumnWidths.Count];
        var explicitBorders = new List<TableBorderLine>();
        bool canKeepPartialGrid = table.HasStandaloneUnmergedGrid &&
            tableStyle is { IsSupported: true, Kind: PptxBuiltInTableStyleKind.MediumStyle2 };
        (bool Vertical, int Boundary, int Segment, int BorderIndex, double? FullWidth)? replacedGridSegment = null;
        int textClippedCellCount = 0;
        rowTops[0] = yTop;
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++)
        {
            double rowHeight = rowHeights[rowIndex];
            IReadOnlyList<PptxSceneTableCell> cells = rows[rowIndex].Cells;

            foreach (PptxSceneTableCell sceneCell in cells)
            {
                if (sceneCell.IsMergedContinuation) { continue; }
                int columnIndex = sceneCell.ColumnIndex;
                if (columnIndex >= rawColumnWidths.Count)
                {
                    break;
                }

                int columnSpan = Math.Min(sceneCell.ColumnSpan, rawColumnWidths.Count - columnIndex);
                int rowSpan = Math.Min(sceneCell.RowSpan, rows.Count - rowIndex);
                double cellX = Math.Min(columnEdges[columnIndex], columnEdges[columnIndex + columnSpan]);
                for (int boundary = columnIndex + 1; boundary < columnIndex + columnSpan; boundary++)
                {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    for (int coveredRow = rowIndex; coveredRow < rowIndex + rowSpan; coveredRow++)
                    {
                        skippedVerticalGridSegments[boundary, coveredRow] = true;
                    }
                }

                for (int boundary = rowIndex + 1; boundary < rowIndex + rowSpan; boundary++)
                {
                    for (int skippedColumn = columnIndex; skippedColumn < columnIndex + columnSpan; skippedColumn++)
                    {
                        skippedHorizontalGridSegments[boundary, skippedColumn] = true;
                    }
                }

                double columnWidth = rawColumnWidths
                        .Skip(columnIndex)
                        .Take(columnSpan)
                        .Sum() * columnScale;
                double cellHeight = rowHeights
                        .Skip(rowIndex)
                        .Take(rowSpan)
                        .Sum();
                double cellTop = yTop;
                double cellBottom = cellTop - cellHeight;

                bool hasCellFill = sceneCell.Fill.HasFill;
                RgbColor fill = sceneCell.Fill.Color;
                double fillAlpha = sceneCell.Fill.Alpha;
                if (!hasCellFill)
                {
                    hasCellFill = sceneCell.StyleFill.HasFill;
                    fill = sceneCell.StyleFill.Color;
                    fillAlpha = sceneCell.StyleFill.Alpha;
                }
                PptxSceneGradientFill? cellGradient = sceneCell.Gradient?.Paint;
                if (hasCellFill || cellGradient is not null)
                {
                    cellFills.Add(new TableCellFill(cellX, cellBottom, columnWidth, cellHeight, fill, fillAlpha, cellGradient));
                }

                AddTableCellBorders(sceneCell.Borders, cellX, cellBottom, columnWidth, cellHeight, rowIndex, columnIndex);
                double declaredRowHeight = rawRowHeights[rowIndex] * OoxUnits.PointsPerInch / OoxUnits.EmusPerInch;
                double declaredRowSpanHeight = rawRowHeights
                    .Skip(rowIndex)
                    .Take(rowSpan)
                    .Sum() * OoxUnits.PointsPerInch / OoxUnits.EmusPerInch;
                if (BuildTableCellTextFrame(sceneCell, rowIndex, columnIndex, rowSpan, columnSpan, declaredRowHeight, declaredRowSpanHeight,
                    declaredTableHeight, tableHeightSlackFactor, cellX, cellBottom, columnWidth, cellHeight, colorMap, sceneCell.StyleText) is { } tableTextFrame)
                {
                    TableCellTextMeasurement? measured =
                        textMeasurements.Remove(tableTextFrame.TextBody, out TableCellTextMeasurement cellMeasurement)
                            ? cellMeasurement : null;
                    PptxTextFrameModel model = await BuildTableCellTextFrameModelAsync(tableTextFrame, context, measurement: measured,
                        tableTop: frameTop).ConfigureAwait(false);
                    textFrames?.Add(ToSnapshot(model));
                    var (spans, allVisibleTextClipped) = await BuildTableCellTextSpansAsync(model, context).ConfigureAwait(false);
                    textSpans.AddRange(spans);
                    if (allVisibleTextClipped)
                    {
                        textClippedCellCount++;
                    }
                }
            }

            yTop -= rowHeight;
            rowTops[rowIndex + 1] = yTop;
        }

        double gridHeight = frameTop - yTop;
        double paintedTableHeight = grewToFitText ? Math.Max(frameHeight, gridHeight) : frameHeight;
        TableDefaultGrid? defaultGrid = null;
        if (canKeepPartialGrid || !TableHasExplicitBorders(table))
        {
            if (canKeepPartialGrid && replacedGridSegment is { } segment)
            {
                bool[,] edges = segment.Vertical ? skippedVerticalGridSegments : skippedHorizontalGridSegments;
                edges[segment.Boundary, segment.Segment] = true;
                if (segment.FullWidth is double width && width > 0d)
                {
                    var border = explicitBorders[segment.BorderIndex];
                    explicitBorders[segment.BorderIndex] = border with { Style = border.Style with { Width = width } };
                }
            }

            defaultGrid = new TableDefaultGrid(
                frameX,
                frameWidth,
                columnEdges,
                rowTops,
                tableStyle,
                skippedVerticalGridSegments,
                skippedHorizontalGridSegments);
        }

        return new TableFrameLayout(textSpans, textFrames ?? [], cellFills, frameX, frameTop, frameWidth,
            paintedTableHeight, gridHeight, defaultGrid, explicitBorders, textClippedCellCount);

        void AddTableCellBorders(PptxSceneTableCellBorders cellBorders, double x, double y, double width, double height,
            int row, int column)
        {
            AddSide(cellBorders.Left, x, y, x, y + height, vertical: true, column, row);
            AddSide(cellBorders.Right, x + width, y, x + width, y + height, vertical: true, column + 1, row);
            AddSide(cellBorders.Top, x, y + height, x + width, y + height, vertical: false, row, column);
            AddSide(cellBorders.Bottom, x, y, x + width, y, vertical: false, row + 1, column);
        }

        void AddSide(PptxSceneTableCellBorder border, double x1, double y1, double x2, double y2,
            bool vertical, int boundary, int segment)
        {
            int borderIndex = explicitBorders.Count;
            if (border.Line.HasLine)
                explicitBorders.Add(new TableBorderLine(x1, y1, x2, y2, border.Line));

            if (!canKeepPartialGrid || !border.IsSpecified)
                return;

            // A single resolved interior side replaces its default segment.
            // Outer, conflicting and unsupported sides keep the explicit-only path.
            int outerBoundary = vertical ? rawColumnWidths.Count : rows.Count;
            if (replacedGridSegment is not null || boundary <= 0 || boundary >= outerBoundary ||
                !(border.IsNoFill || border.Line is { HasLine: true, Alpha: > 0d }))
            {
                canKeepPartialGrid = false;
                return;
            }

            // Apply the authored width after every side has confirmed the single replacement.
            var fullWidth = border.Line is { HasLine: true, Alpha: 1d, HasDash: false,
                DashPreset: null or "solid", CompoundValue: null or "sng" } ? border.AuthoredWidth : null;
            replacedGridSegment = (vertical, boundary, segment, borderIndex, fullWidth);
        }
    }

    private static async ValueTask<(double[] Heights, Dictionary<XElement, TableCellTextMeasurement> TextMeasurements, bool GrewToFitText)> ResolveTableRowHeightsAsync(
        PptxRenderContext context,
        PptxSceneTable sceneTable,
        IReadOnlyList<double> rawColumnWidths,
        IReadOnlyList<double> rawRowHeights,
        double columnScale,
        double frameHeight,
        double rowHeightSlackFactor,
        PptxColorMap colorMap)
    {
        double[] rowHeights = rawRowHeights.Select(height => height * OoxUnits.PointsPerInch / OoxUnits.EmusPerInch).ToArray();
        bool hasFrameSlack = rowHeightSlackFactor > OfficeTableRowSmallPositiveSlackFactor;
        if (!hasFrameSlack) DistributeSmallPositiveTableRowSlack(rowHeights, frameHeight, rowHeightSlackFactor);

        // Row sizing and placement use the same text source, style and wrap width.
        var textMeasurements = new Dictionary<XElement, TableCellTextMeasurement>();
        double[] minimumHeights = new double[rowHeights.Length];
        List<(int FirstRow, double Height)>?[]? mergedMinimums = null;
        bool canFitEmptyRows = !hasFrameSlack && !sceneTable.RightToLeft &&
            sceneTable.Source?.Ancestors(PresentationNamespace + "grpSp").Any() == false &&
            sceneTable.Rows.Any(row =>
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                return row.HasExplicitZeroHeight;
            }) && sceneTable.Rows.All(row => row.Cells.All(cell =>
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                return cell is { RowSpan: 1, ColumnSpan: 1, IsMergedContinuation: false };
            }));
        bool canUseVerticalSlots = rawColumnWidths.Count == 1 && sceneTable.HasStandaloneUnmergedGrid &&
            Math.Abs(rowHeightSlackFactor - 1d) <= PptxTextMetricRules.TextStateTolerance;
        for (int rowIndex = 0; rowIndex < sceneTable.Rows.Count; rowIndex++)
        {
            PptxSceneTableRow row = sceneTable.Rows[rowIndex];
            IReadOnlyList<PptxSceneTableCell> cells = row.Cells;
            bool fitEmptyRow = canFitEmptyRows && row.HasExplicitZeroHeight && cells.Count == rawColumnWidths.Count &&
                cells.All(cell =>
                {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    return IsSingleEmptyCellParagraph(cell);
                });
            foreach (PptxSceneTableCell sceneCell in cells)
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (sceneCell.IsMergedContinuation) { continue; }
                int columnIndex = sceneCell.ColumnIndex;
                if (columnIndex >= rawColumnWidths.Count) { break; }

                int columnSpan = Math.Min(sceneCell.ColumnSpan, rawColumnWidths.Count - columnIndex);
                int rowSpan = Math.Min(sceneCell.RowSpan, rowHeights.Length - rowIndex);
                double columnWidth = rawColumnWidths
                    .Skip(columnIndex)
                    .Take(columnSpan)
                    .Sum() * columnScale;
                double? verticalSlotRowHeight = canUseVerticalSlots ? rowHeights[rowIndex] : null;
                double minimumHeight = await EstimateTableCellMinimumHeightAsync(
                    sceneCell, columnWidth, sceneCell.StyleText, fitEmptyRow, verticalSlotRowHeight).ConfigureAwait(false);
                if (minimumHeight > PptxTextMetricRules.TextStateTolerance)
                {
                    if (rowSpan <= 1)
                    {
                        minimumHeights[rowIndex] = Math.Max(minimumHeights[rowIndex], minimumHeight);
                    }
                    else
                    {
                        mergedMinimums ??= new List<(int FirstRow, double Height)>?[rowHeights.Length];
                        (mergedMinimums[rowIndex + rowSpan - 1] ??= []).Add((rowIndex, minimumHeight));
                    }
                }
            }
        }

        bool grewToFitText = false;
        for (int i = 0; i < rowHeights.Length; i++)
        {
            if (minimumHeights[i] > rowHeights[i] &&
                (hasFrameSlack || minimumHeights[i] - rowHeights[i] > PptxTextMetricRules.TextStateTolerance))
            {
                rowHeights[i] = minimumHeights[i];
                grewToFitText = true;
            }
        }

        // Growth already assigned to an individual row contributes to every
        // merged cell that spans it.
        grewToFitText |= GrowForMergedCells(rowHeights);
        // A tight source table can grow downwards while following rows keep
        // their declared heights.
        if (!hasFrameSlack) return (rowHeights, textMeasurements, grewToFitText);

        double totalHeight = rowHeights.Sum();
        double overflow = totalHeight - frameHeight;
        if (overflow > PptxTextMetricRules.TextStateTolerance)
        {
            GrowForMergedCells(minimumHeights);
            double minimumTotal = minimumHeights.Sum();
            if (minimumTotal > frameHeight + PptxTextMetricRules.TextStateTolerance)
            {
                return (minimumHeights, textMeasurements, false);
            }

            // Both height assignments satisfy the same row and span minimums.
            // Interpolating toward the minimum assignment preserves those sums.
            double shrinkCapacity = totalHeight - minimumTotal;
            if (shrinkCapacity > PptxTextMetricRules.TextStateTolerance)
            {
                double shrink = Math.Min(overflow, shrinkCapacity);
                for (int i = 0; i < rowHeights.Length; i++)
                {
                    context.CancellationToken.ThrowIfCancellationRequested();
                    rowHeights[i] -= shrink * (rowHeights[i] - minimumHeights[i]) / shrinkCapacity;
                }
            }
        }

        return (rowHeights, textMeasurements, false);

        bool GrowForMergedCells(double[] heights)
        {
            if (mergedMinimums is null) return false;

            // Resolve spans in order of their last row, once all preceding row
            // heights are known. Any remaining growth belongs to that last row.
            var precedingHeights = new double[heights.Length + 1];
            bool grew = false;
            for (int row = 0; row < heights.Length; row++)
            {
                context.CancellationToken.ThrowIfCancellationRequested();
                if (mergedMinimums[row] is { } spans)
                {
                    foreach (var (first, minimum) in spans)
                    {
                        context.CancellationToken.ThrowIfCancellationRequested();
                        double earlierHeight = precedingHeights[row] - precedingHeights[first];
                        double required = minimum - earlierHeight;
                        if (required - heights[row] > PptxTextMetricRules.TextStateTolerance)
                        {
                            heights[row] = required;
                            grew = true;
                        }
                    }
                }
                precedingHeights[row + 1] = precedingHeights[row] + heights[row];
            }
            return grew;
        }

        async ValueTask<double> EstimateTableCellMinimumHeightAsync(PptxSceneTableCell sceneCell, double width,
            PptxSceneTableCellTextStyle tableStyleTextStyle, bool fitEmptyRow, double? verticalSlotRowHeight)
        {
            PptxTableCellTextFrame? tableTextFrame = BuildTableCellTextFrame(sceneCell, -1, -1, 1, 1, 1d, 1d, 1d, 1d, 0d, 0d, width, 1d, colorMap, tableStyleTextStyle);
            if (tableTextFrame is null)
            {
                return 0d;
            }

            PptxTextFrameModel frame = await BuildTableCellTextFrameModelAsync(tableTextFrame, context, estimateVerticalOffset: false).ConfigureAwait(false);
            if (verticalSlotRowHeight is { } rowHeight && tableTextFrame.CellOrientationValue is { } orientation &&
                await MeasureTableVerticalSlotsAsync(frame, orientation, rowHeight, context).ConfigureAwait(false) is { } slots)
            {
                textMeasurements.Add(frame.TextBody, new TableCellTextMeasurement(frame.Paragraphs, null, slots));
                return 0d;
            }

            string? authoredOverflow = (string?)tableTextFrame.TextBody
                .Element(OoxNamespaces.DrawingNamespace + "bodyPr")?.Attribute("vertOverflow");
            if (fitEmptyRow && frame is { Orientation: PptxTextOrientation.Horizontal, ColumnCount: 1 } &&
                frame.BodyProperties.VerticalAnchor == TextVerticalAnchor.Top &&
                (HasAbsentAutofit(frame.BodyProperties) || HasNoAutoFit(frame.BodyProperties)) &&
                !ClipsTextVerticalOverflow(ParseTextVerticalOverflow(authoredOverflow)) &&
                frame.Paragraphs is [var empty] && UsesOrdinaryLineSpacing(empty) && empty.Bullet.Kind == PptxParagraphBulletKind.None)
            {
                // A zero-height empty row still has a paragraph line box.
                // Resolve that line from the paragraph's end/default style.
                double emptyLine = ReadParagraphAdvance(empty.Style.LineSpacing, empty.EndParagraphStyle.FontSize);
                textMeasurements.Add(frame.TextBody, new TableCellTextMeasurement(frame.Paragraphs, emptyLine));
                return frame.Insets.Top + emptyLine + frame.Insets.Bottom;
            }
            if (!hasFrameSlack && (frame.BodyProperties.Orientation != PptxTextOrientation.Horizontal ||
                frame.BodyProperties.ColumnCount != 1 ||
                ClipsTextVerticalOverflow(ParseTextVerticalOverflow(authoredOverflow)) ||
                !frame.Paragraphs.Any(paragraph => paragraph.Runs.Any(run =>
                    IsVisibleTableText(run.Text, run.Style.Alpha, run.Style.Outline)))))
            {
                textMeasurements.Add(frame.TextBody, new TableCellTextMeasurement(frame.Paragraphs, null));
                return 0d;
            }
            bool measureNarrowCellChunks = sceneTable.HasStandaloneUnmergedGrid && !hasFrameSlack &&
                frame is { Orientation: PptxTextOrientation.Horizontal, ColumnCount: 1, TextRotationDegrees: 0d } &&
                frame.BodyProperties.VerticalAnchor == TextVerticalAnchor.Top && frame.BodyProperties.ClipsHorizontalOverflow == true &&
                (HasAbsentAutofit(frame.BodyProperties) || HasNoAutoFit(frame.BodyProperties)) &&
                frame.TextWrapWidth <= PptxSceneBuilder.MinimumTableCellInteriorWidthPoints + PptxTextMetricRules.CoordinateTolerance;
            double textHeight = await EstimateTextHeightAsync(frame.Paragraphs, frame.TextWrapWidth, frame.BodyProperties,
                context.FontResolver, context.CancellationToken, measureNarrowCellChunks, isTableCell: true).ConfigureAwait(false);
            textMeasurements.Add(frame.TextBody, new TableCellTextMeasurement(frame.Paragraphs, textHeight));
            if (textHeight <= PptxTextMetricRules.TextStateTolerance)
            {
                return 0d;
            }

            return frame.Insets.Top + textHeight + frame.Insets.Bottom;
        }
    }

    private static bool IsSingleEmptyCellParagraph(PptxSceneTableCell cell)
    {
        XElement? paragraph = cell.TextBody?.Element(DrawingNamespace + "p");
        return paragraph is not null && !paragraph.ElementsAfterSelf(DrawingNamespace + "p").Any() &&
            !PptxSceneBuilder.ParagraphHasVisibleTextContent(paragraph);
    }

    private static void DistributeSmallPositiveTableRowSlack(double[] rowHeights, double frameHeight, double rowHeightSlackFactor)
    {
        if (rowHeights.Length <= 1 ||
            rowHeightSlackFactor <= 1d + PptxTextMetricRules.TextStateTolerance ||
            rowHeightSlackFactor > OfficeTableRowSmallPositiveSlackFactor)
        {
            return;
        }

        double declaredTotal = rowHeights.Sum();
        double slack = frameHeight - declaredTotal;
        if (slack <= PptxTextMetricRules.CoordinateTolerance)
        {
            return;
        }

        double shortestRow = rowHeights.Min();
        int shortestCount = rowHeights.Count(height => Math.Abs(height - shortestRow) <= PptxTextMetricRules.CoordinateTolerance);
        if (shortestCount <= 1 || shortestCount >= rowHeights.Length)
        {
            return;
        }

        double slackPerShortestRow = slack / shortestCount;
        for (int i = 0; i < rowHeights.Length; i++)
        {
            if (Math.Abs(rowHeights[i] - shortestRow) <= PptxTextMetricRules.CoordinateTolerance)
            {
                rowHeights[i] += slackPerShortestRow;
            }
        }
    }

    private static void RenderTableFrameLayout(PdfGraphicsBuilder graphics, TableFrameLayout layout)
    {
        foreach (TableCellFill fill in layout.CellFills)
        {
            if (fill.Gradient is { } sourceGradient && ToGradientFill(sourceGradient) is { } gradient)
            {
                graphics.SaveState();
                graphics.ClipRectangleEvenOdd(fill.X, fill.Y, fill.Width, fill.Height);
                DrawLinearGradientFill(graphics, gradient, fill.X, fill.Y, fill.Width, fill.Height);
                graphics.RestoreState();
                continue;
            }

            bool transparentFill = fill.Alpha < 0.999d;
            if (transparentFill)
            {
                graphics.SaveState();
                graphics.SetAlpha(fill.Alpha, 1d);
            }

            graphics.SetFillRgb(fill.Color.Red, fill.Color.Green, fill.Color.Blue);
            graphics.FillRectangleEvenOdd(fill.X, fill.Y, fill.Width, fill.Height);
            if (transparentFill)
            {
                graphics.RestoreState();
            }
        }

        if (layout.DefaultGrid is { } defaultGrid)
        {
            StrokeDefaultTableGrid(graphics, defaultGrid);
        }
        if (layout.ExplicitBorders.Count != 0)
        {
            StrokeTableBorders(
                graphics,
                layout.ExplicitBorders,
                layout.X,
                layout.YTop - layout.Height,
                layout.X + layout.Width,
                layout.YTop);
        }
    }

    private static PptxTableCellTextFrame? BuildTableCellTextFrame(PptxSceneTableCell sceneCell, int rowIndex, int columnIndex, int rowSpan, int columnSpan, double declaredRowHeight, double declaredRowSpanHeight, double declaredTableHeight, double tableHeightSlackFactor, double x, double y, double width, double height, PptxColorMap colorMap, PptxSceneTableCellTextStyle tableStyleTextStyle)
    {
        XElement? textBody = sceneCell.TextBody;
        if (textBody is null)
        {
            return null;
        }

        TextInsets insets = ResolveTableCellTextInsets(sceneCell);
        return new PptxTableCellTextFrame(
            textBody,
            sceneCell.LeadingParagraphsToSkip,
            x,
            y,
            width,
            height,
            rowIndex,
            columnIndex,
            rowSpan,
            columnSpan,
            declaredRowHeight,
            declaredRowSpanHeight,
            declaredTableHeight,
            tableHeightSlackFactor,
            insets,
            ToTextInsetSources(sceneCell.TextInsetSources),
            new TextInsetValues(
                sceneCell.TextInsetValues.Left,
                sceneCell.TextInsetValues.Right,
                sceneCell.TextInsetValues.Top,
                sceneCell.TextInsetValues.Bottom),
            ToTextVerticalAnchor(sceneCell.VerticalAnchor),
            ReadTableCellVerticalAnchorValue(sceneCell),
            ToTextBodyPropertySource(sceneCell.VerticalAnchorSource),
            sceneCell.CellOrientationValue,
            sceneCell.AllowsHorizontalOverflow,
            colorMap,
            tableStyleTextStyle);
    }

    private static TextInsets ToTextInsets(PptxSceneTextInsets insets)
    {
        return new TextInsets(insets.Left, insets.Right, insets.Top, insets.Bottom);
    }

    private static TextInsets ResolveTableCellTextInsets(PptxSceneTableCell cell)
    {
        TextInsets insets = ToTextInsets(cell.TextInsets);
        if (cell.VerticalAnchor == PptxSceneTableCellVerticalAnchor.Middle &&
            cell.TextInsetSources.Top == PptxSceneTableCellTextInsetSource.Default)
        {
            return insets with { Top = insets.Top + OfficeMiddleAnchoredTableCellDefaultTopInsetAdjustment };
        }

        if (cell.VerticalAnchor == PptxSceneTableCellVerticalAnchor.Bottom &&
            cell.TextInsetSources.Bottom == PptxSceneTableCellTextInsetSource.Default)
        {
            return insets with { Bottom = insets.Bottom + OfficeBottomAnchoredTableCellDefaultBottomInsetAdjustment };
        }

        return insets;
    }

    private static TextInsetSources ToTextInsetSources(PptxSceneTableCellTextInsetSources sources)
    {
        return new TextInsetSources(
            ToTextBodyPropertySource(sources.Left),
            ToTextBodyPropertySource(sources.Right),
            ToTextBodyPropertySource(sources.Top),
            ToTextBodyPropertySource(sources.Bottom));
    }

    private static PptxTextBodyPropertySource ToTextBodyPropertySource(PptxSceneTableCellTextInsetSource source)
    {
        return source switch
        {
            PptxSceneTableCellTextInsetSource.CellProperties => PptxTextBodyPropertySource.TableCellProperties,
            PptxSceneTableCellTextInsetSource.BodyProperties => PptxTextBodyPropertySource.DirectBodyPr,
            _ => PptxTextBodyPropertySource.DefaultValue
        };
    }

    private static TextVerticalAnchor ToTextVerticalAnchor(PptxSceneTableCellVerticalAnchor anchor)
    {
        return anchor switch
        {
            PptxSceneTableCellVerticalAnchor.Middle => TextVerticalAnchor.Middle,
            PptxSceneTableCellVerticalAnchor.Bottom => TextVerticalAnchor.Bottom,
            _ => TextVerticalAnchor.Top
        };
    }

    private static string ReadTableCellVerticalAnchorValue(PptxSceneTableCell cell)
    {
        if (cell.VerticalAnchorValue is { } value)
        {
            return value;
        }

        return cell.VerticalAnchor switch
        {
            PptxSceneTableCellVerticalAnchor.Middle => "ctr",
            PptxSceneTableCellVerticalAnchor.Bottom => "b",
            _ => "t"
        };
    }

    private static PptxTextBodyPropertySource ToTextBodyPropertySource(PptxSceneTableCellVerticalAnchorSource source)
    {
        return source switch
        {
            PptxSceneTableCellVerticalAnchorSource.CellProperties => PptxTextBodyPropertySource.TableCellProperties,
            _ => PptxTextBodyPropertySource.DefaultValue
        };
    }

    private static long PointsToEmu(double points)
    {
        return (long)Math.Round(points / OoxUnits.PointsPerInch * OoxUnits.EmusPerInch);
    }
}
