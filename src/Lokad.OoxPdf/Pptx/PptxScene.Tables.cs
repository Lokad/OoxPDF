using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxSceneBuilder
{
    internal const double MinimumTableCellInteriorWidthPoints = 2d;

    private static PptxSceneTable ReadTable(XElement frame, PptxSceneBounds? bounds, PptxTheme theme, PptxColorMap colorMap,
        CancellationToken cancellationToken)
    {
        XElement? table = GetGraphicData(frame)?.Element(DrawingNamespace + "tbl");
        long[] sourceWidths = table?.Element(DrawingNamespace + "tblGrid")?.Elements(DrawingNamespace + "gridCol")
            .Select(ReadSourceTableColumnWidth).ToArray() ?? [];
        IReadOnlyList<double> rowHeights = ReadTableRowHeights(table);
        PptxSceneTableStyle style = ReadTableStyle(table);
        bool allowCellGradient = bounds is { RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false } &&
            frame.Document is { } source && source.Root?.Name == PresentationNamespace + "sld" &&
            ReferenceEquals(frame.Parent, GetShapeTree(source)) && !IsPlaceholder(frame);
        IReadOnlyList<PptxSceneTableRow> rows = ReadTableRows(table, theme, colorMap, style, rowHeights.Count,
            sourceWidths.Length, cancellationToken, allowCellGradient);
        bool rightToLeft = ReadTablePropertyFlag(table?.Element(DrawingNamespace + "tblPr"), "rtl");
        long[] widths = sourceWidths;
        long? gridWidth = SumPositiveTableColumnWidths(sourceWidths);
        bool hasStandaloneUnmergedGrid = false;
        if (!rightToLeft && frame.Document?.Root?.Name == PresentationNamespace + "sld" &&
            !frame.Ancestors(PresentationNamespace + "grpSp").Any() &&
            ResolveMinimumTableColumnWidths(sourceWidths, rows, cancellationToken) is { } minimumWidths &&
            (ReferenceEquals(minimumWidths, sourceWidths) ? gridWidth : SumPositiveTableColumnWidths(minimumWidths)) is long minimumGridWidth)
        {
            widths = minimumWidths;
            gridWidth = minimumGridWidth;
            hasStandaloneUnmergedGrid = true;
        }

        return new PptxSceneTable(widths.Select(width => Math.Max(1d, width)).ToArray(), gridWidth,
            rowHeights, rows, style, rightToLeft, hasStandaloneUnmergedGrid, table);
    }

    private static long ReadSourceTableColumnWidth(XElement column)
    {
        long width = OoxXml.ParseOptionalLong(column, "w", -1, allowPhysicalCoordinate: true);
        // Keep the frame fallback when a nonzero physical measure merely rounds to zero.
        if (width == 0 && OoxUnits.ReadUniversalMeasurePoints(((string?)column.Attribute("w")).AsSpan().Trim(),
                allowNegativeMeasure: true) is not (null or 0m))
            return -1;

        return width;
    }

    private static long? SumPositiveTableColumnWidths(long[] widths)
    {
        long sum = 0;
        foreach (long width in widths)
        {
            if (width <= 0 || width > long.MaxValue - sum)
                return null;
            sum += width;
        }

        return sum > 0 && (double)sum < long.MaxValue ? sum : null;
    }

    private static long[]? ResolveMinimumTableColumnWidths(long[] sourceWidths, IReadOnlyList<PptxSceneTableRow> rows,
        CancellationToken cancellationToken)
    {
        // Missing and negative declarations, merged cells and partial rows retain
        // their existing frame fallback. Explicit zero is an authored width.
        if (sourceWidths.Length == 0 || rows.Count == 0 || Array.Exists(sourceWidths, width => width < 0))
            return null;

        long[] widths = sourceWidths;
        foreach (PptxSceneTableRow row in rows)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (row.Cells.Count != sourceWidths.Length)
                return null;

            foreach (PptxSceneTableCell cell in row.Cells)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (cell is not { RowSpan: 1, ColumnSpan: 1, IsMergedContinuation: false } ||
                    cell.TextInsets.Left < 0d || cell.TextInsets.Right < 0d)
                    return null;

                double minimumWidth = Math.Round((cell.TextInsets.Left + cell.TextInsets.Right + MinimumTableCellInteriorWidthPoints) *
                    OoxUnits.EmusPerInch / OoxUnits.PointsPerInch);
                if (minimumWidth >= -(double)long.MinValue)
                    return null;
                if (minimumWidth <= widths[cell.ColumnIndex])
                    continue;

                if (ReferenceEquals(widths, sourceWidths))
                    widths = (long[])sourceWidths.Clone();
                widths[cell.ColumnIndex] = (long)minimumWidth;
            }
        }

        return widths;
    }

    internal static IReadOnlyList<double> ReadTableRowHeights(XElement? table)
    {
        return table
            ?.Elements(DrawingNamespace + "tr")
            .Select(row => Math.Max(1d, OoxXml.ParseOptionalLong(row, "h", 1, allowPhysicalCoordinate: true)))
            .ToArray() ?? [];
    }

    internal static IReadOnlyList<PptxSceneTableRow> ReadTableRows(XElement? table, PptxTheme theme, PptxColorMap colorMap, PptxSceneTableStyle tableStyle, int rowCount, int columnCount, CancellationToken cancellationToken, bool allowCellGradient = false)
    {
        if (table is null)
        {
            return [];
        }

        TableSpanExtent[]? physicalGridExtents = ValidatePhysicalTableGrid(table, rowCount, columnCount, cancellationToken);
        var rows = new List<PptxSceneTableRow>();
        int rowIndex = 0;
        foreach (XElement row in table.Elements(DrawingNamespace + "tr"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            var cells = new List<PptxSceneTableCell>();
            int nextColumn = 0;
            int continuationColumn = 0;
            bool completeGridRow = physicalGridExtents is null && row.Elements(DrawingNamespace + "tc").Count() == columnCount;
            bool canInferHorizontalContinuation = false;
            TableRowCoverage rowCoverage = default;
            foreach (XElement cell in row.Elements(DrawingNamespace + "tc"))
            {
                if (physicalGridExtents is not null)
                {
                    int physicalColumn = cells.Count;
                    bool covered = physicalGridExtents[physicalColumn].RowEnd > rowIndex;
                    ReadPhysicalGridCoverage(cell, rowIndex, physicalColumn, rowCount, physicalGridExtents,
                        ref rowCoverage, out int columnSpan);
                    cells.Add(ReadTableCell(cell, theme, colorMap, tableStyle, rowIndex, physicalColumn,
                        rowCount, columnCount, covered, columnSpan, allowCellGradient));
                    continue;
                }

                // A complete row still contains the physical cell covered by an
                // authored horizontal span when its redundant hMerge flag is absent.
                // Short rows can omit the cell itself, so their flags still decide.
                bool inHorizontalSpan = continuationColumn < nextColumn;
                bool inferredContinuation = inHorizontalSpan && canInferHorizontalContinuation &&
                    cell.Attribute("hMerge") is null;
                bool coveredContinuation = inferredContinuation || inHorizontalSpan && OoxXml.ReadBool(cell, "hMerge");
                int columnIndex = coveredContinuation ? continuationColumn++ : nextColumn;
                PptxSceneTableCell sceneCell = ReadTableCell(cell, theme, colorMap, tableStyle, rowIndex, columnIndex,
                    rowCount, columnCount, inferredContinuation ? true : null, allowCellGradient: allowCellGradient);
                cells.Add(sceneCell);
                if (!coveredContinuation)
                {
                    continuationColumn = columnIndex + 1;
                    int remainingColumns = Math.Max(0, columnCount - columnIndex);
                    nextColumn = columnIndex + Math.Min(sceneCell.ColumnSpan, remainingColumns);
                    canInferHorizontalContinuation = completeGridRow && sceneCell is { RowSpan: 1, IsMergedContinuation: false } &&
                        sceneCell.ColumnSpan <= remainingColumns;
                }
            }

            bool hasExplicitZeroHeight = long.TryParse((string?)row.Attribute("h"), NumberStyles.Integer,
                CultureInfo.InvariantCulture, out long declaredHeight) && declaredHeight == 0L;
            rows.Add(new PptxSceneTableRow(cells, hasExplicitZeroHeight));
            rowIndex++;
        }

        return rows;
    }

    // PowerPoint keeps existing cells at their physical ordinals in a short
    // row and fills the trailing slots with empty cells when saving it.
    // Invalid spans, conflicting flags and excess cells keep the legacy path.
    private static TableSpanExtent[]? ValidatePhysicalTableGrid(XElement table, int rowCount, int columnCount,
        CancellationToken cancellationToken)
    {
        if (rowCount == 0 || columnCount == 0)
            return null;

        var extents = new TableSpanExtent[columnCount];
        int rowIndex = 0;
        foreach (XElement row in table.Elements(DrawingNamespace + "tr"))
        {
            int columnIndex = 0;
            TableRowCoverage rowCoverage = default;
            foreach (XElement cell in row.Elements(DrawingNamespace + "tc"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (columnIndex == columnCount ||
                    !ReadPhysicalGridCoverage(cell, rowIndex, columnIndex++, rowCount, extents,
                        ref rowCoverage, out _))
                    return null;
            }
            if (columnIndex == 0)
                return null;
            rowIndex++;
        }

        Array.Clear(extents);
        return extents;
    }

    private readonly record struct TableSpanExtent(int RowEnd, int ColumnStart);

    private struct TableRowCoverage
    {
        public int ColumnEnd;
        public int ClippedHorizontalEnd;
    }

    private static bool ReadPhysicalGridCoverage(XElement cell, int row, int column, int rowCount, TableSpanExtent[] extents,
        ref TableRowCoverage rowCoverage, out int columnSpan)
    {
        TableSpanExtent owner = extents[column];
        bool covered = owner.RowEnd > row;
        bool horizontal = covered && owner.ColumnStart < column;
        bool vertical = covered && column >= rowCoverage.ColumnEnd;
        if (!TryReadCompleteGridSpan(cell, "gridSpan", extents.Length - column, out columnSpan) ||
            !TryReadCompleteGridSpan(cell, "rowSpan", rowCount - row, out int rows))
            return false;

        // PowerPoint clears orphan continuation flags on ordinary physical cells.
        // Owned slots and cells declaring their own span must still agree.
        bool allowsOrphan = !covered && columnSpan == 1 && rows == 1;
        bool clippedHorizontalFlag = vertical && !horizontal && column < rowCoverage.ClippedHorizontalEnd;
        if (!AgreesWithCoverage(cell, "hMerge", horizontal, allowsOrphan || clippedHorizontalFlag) ||
            !AgreesWithCoverage(cell, "vMerge", vertical, allowsOrphan))
            return false;

        // A covered cell can carry span values, but only its owner claims
        // slots. A continuation cannot start another rectangle.
        if (covered)
            return true;

        int columnEnd = column + columnSpan;
        var extent = new TableSpanExtent(row + rows, column);
        for (int child = column; child < columnEnd; child++)
        {
            if (extents[child].RowEnd > row)
            {
                if (rows != 1 || column < rowCoverage.ClippedHorizontalEnd)
                    return false;

                // A new horizontal span stops at the older vertical owner.
                // Flags from the discarded tail cannot claim its cells.
                rowCoverage.ClippedHorizontalEnd = columnEnd;
                columnEnd = child;
                columnSpan = columnEnd - column;
                break;
            }
            extents[child] = extent;
        }
        rowCoverage.ColumnEnd = columnEnd;
        return true;
    }

    // Both flags default to XML false. In a complete grid, an explicitly
    // written default can be redundant just like an omitted continuation flag.
    private static bool AgreesWithCoverage(XElement cell, string name, bool covered, bool allowsOrphan) =>
        (string?)cell.Attribute(name) is not { } value ||
        (covered ? OoxBoolean.IsTrue(value) || OoxBoolean.IsXmlFalse(value, StringComparison.Ordinal)
            : OoxBoolean.IsOff(value) || allowsOrphan && OoxBoolean.IsXmlTrue(value));

    private static bool TryReadCompleteGridSpan(XElement cell, string name, int maximum, out int span)
    {
        span = 1;
        return cell.Attribute(name) is not { } attribute ||
            int.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out span) && span >= 1 && span <= maximum;
    }

    internal static PptxSceneTableStyle ReadTableStyle(XElement? table)
    {
        XElement? tableProperties = table?.Element(DrawingNamespace + "tblPr");
        string? styleId = (string?)tableProperties?.Element(DrawingNamespace + "tableStyleId");
        bool supported = PptxBuiltInTableStyles.TryGet(OoxXml.TrimXmlToken(styleId), out PptxBuiltInTableStyle style);
        return new PptxSceneTableStyle(
            styleId,
            supported ? style.Kind : PptxBuiltInTableStyleKind.Unknown,
            supported ? style.Accent : string.Empty,
            supported,
            ReadTablePropertyFlag(tableProperties, "firstRow"),
            ReadTablePropertyFlag(tableProperties, "lastRow"),
            ReadTablePropertyFlag(tableProperties, "firstCol"),
            ReadTablePropertyFlag(tableProperties, "lastCol"),
            ReadTablePropertyFlag(tableProperties, "bandRow"),
            ReadTablePropertyFlag(tableProperties, "bandCol"));
    }

    private static bool ReadTablePropertyFlag(XElement? tableProperties, string name)
    {
        if (tableProperties is null)
        {
            return false;
        }

        if (tableProperties.Attribute(name) is { } attribute)
        {
            return OoxBoolean.IsTrue(attribute.Value);
        }

        return tableProperties.Element(DrawingNamespace + name) is not null;
    }

    internal static PptxSceneTableCell ReadTableCell(XElement cell, PptxTheme theme, PptxColorMap colorMap, PptxSceneTableStyle tableStyle, int rowIndex, int columnIndex, int rowCount, int columnCount, bool? isMergedContinuation = null, int? effectiveColumnSpan = null,
        bool allowCellGradient = false)
    {
        (PptxSceneTextInsets textInsets, PptxSceneTableCellTextInsetSources textInsetSources, PptxSceneTextInsetValues textInsetValues) = ReadTableCellTextInsetInfo(cell);
        (PptxSceneTableCellVerticalAnchor verticalAnchor, string? verticalAnchorValue, PptxSceneTableCellVerticalAnchorSource verticalAnchorSource) = ReadTableCellVerticalAnchorInfo(cell);
        XElement? textBody = cell.Element(DrawingNamespace + "txBody");
        XElement? bodyProperties = textBody?.Element(DrawingNamespace + "bodyPr");
        int columnSpan = effectiveColumnSpan ?? ReadTableCellColumnSpan(cell);
        int rowSpan = ReadTableCellRowSpan(cell);
        bool covered = isMergedContinuation ?? IsMergedTableCellContinuation(cell);
        return new PptxSceneTableCell(
            columnIndex,
            columnSpan,
            rowSpan,
            covered,
            textInsets,
            textInsetSources,
            textInsetValues,
            verticalAnchor,
            verticalAnchorValue,
            verticalAnchorSource,
            (string?)cell.Element(DrawingNamespace + "tcPr")?.Attribute("vert"),
            OoxXml.TrimXmlToken((string?)cell.Element(DrawingNamespace + "tcPr")?.Attribute("horzOverflow")) == "overflow",
            ReadTableCellFill(cell, theme, colorMap),
            ReadTableCellBorders(cell, theme, colorMap),
            // Explicit no-fill blocks the inherited fill for both placement and paint.
            cell.Element(DrawingNamespace + "tcPr")?.Element(DrawingNamespace + "noFill") is not null
                ? default
                : PptxTableStyleResolver.ReadCellFill(tableStyle, rowIndex, columnIndex, rowCount, columnCount, theme, colorMap),
            PptxTableStyleResolver.ReadCellTextStyle(tableStyle, rowIndex, columnIndex, rowCount, columnCount, theme, colorMap),
            textBody,
            CountLeadingEmptyTableCellParagraphs(textBody),
            PptxRenderer.HasUnsupportedTextOrientation((string?)bodyProperties?.Attribute("vert")),
            HasUnsupportedTextVerticalOverflow(bodyProperties))
        {
            Gradient = allowCellGradient && !covered && rowSpan == 1 && columnSpan == 1
                ? ReadTableCellGradient(cell.Element(DrawingNamespace + "tcPr"), theme, colorMap) : null
        };
    }

    private static (XElement Source, PptxSceneGradientFill Paint)? ReadTableCellGradient(
        XElement? cellProperties, PptxTheme theme, PptxColorMap colorMap)
    {
        if (cellProperties?.Elements().FirstOrDefault(IsLocalFill) is not { } fill ||
            fill.Name != DrawingNamespace + "gradFill" ||
            fill.Element(DrawingNamespace + "lin") is not { } linear ||
            fill.Element(DrawingNamespace + "path") is not null || fill.Element(DrawingNamespace + "tileRect") is not null)
            return null;

        long angle = linear.Attribute("ang") is null ? 0L : OoxXml.ParseOptionalLong(linear, "ang", -1L);
        if (angle is < 0L or >= 21600000L ||
            (angle % 5400000L != 0L && !OoxBoolean.IsXmlFalse((string?)linear.Attribute("scaled"), StringComparison.Ordinal)))
            return null;

        PptxSceneGradientFill gradient = ReadLinearGradient(fill, theme, colorMap);
        return gradient is { HasGradient: true, HasUnsupportedGradient: false } ? (fill, gradient) : null;
    }

    private static int CountLeadingEmptyTableCellParagraphs(XElement? textBody)
    {
        int leading = 0;
        foreach (XElement paragraph in textBody?.Elements(DrawingNamespace + "p") ?? [])
        {
            if (ParagraphHasVisibleTextContent(paragraph))
                return leading;
            leading++;
        }

        // Entirely empty cells keep their paragraph formatting.
        return 0;
    }

    internal static bool ParagraphHasVisibleTextContent(XElement paragraph)
    {
        return paragraph.Elements().Any(child =>
            (child.Name == DrawingNamespace + "r" &&
                !string.IsNullOrEmpty(child.Element(DrawingNamespace + "t")?.Value)) ||
            child.Name == DrawingNamespace + "fld" ||
            child.Name == DrawingNamespace + "br");
    }

    internal static bool IsMergedTableCellContinuation(XElement cell)
    {
        return OoxXml.ReadBool(cell, "hMerge") || OoxXml.ReadBool(cell, "vMerge");
    }

    internal static int ReadTableCellColumnSpan(XElement cell)
    {
        return ReadTableCellSpan(cell, "gridSpan");
    }

    internal static int ReadTableCellRowSpan(XElement cell)
    {
        return ReadTableCellSpan(cell, "rowSpan");
    }

    private static int ReadTableCellSpan(XElement cell, string attributeName)
    {
        return cell.Attribute(attributeName) is { } spanAttribute &&
            int.TryParse(spanAttribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int span)
            ? Math.Max(1, span)
            : 1;
    }

    private static (PptxSceneTextInsets Insets, PptxSceneTableCellTextInsetSources Sources, PptxSceneTextInsetValues Values) ReadTableCellTextInsetInfo(XElement cell)
    {
        XElement? textBody = cell.Element(DrawingNamespace + "txBody");
        XElement? bodyProperties = textBody?.Element(DrawingNamespace + "bodyPr");
        XElement? cellProperties = cell.Element(DrawingNamespace + "tcPr");
        (double left, PptxSceneTableCellTextInsetSource leftSource, string? leftValue) =
            ReadTableCellTextInset(bodyProperties, cellProperties, "lIns", "marL", 91440);
        (double right, PptxSceneTableCellTextInsetSource rightSource, string? rightValue) =
            ReadTableCellTextInset(bodyProperties, cellProperties, "rIns", "marR", 91440);
        (double top, PptxSceneTableCellTextInsetSource topSource, string? topValue) =
            ReadTableCellTextInset(bodyProperties, cellProperties, "tIns", "marT", 45720);
        (double bottom, PptxSceneTableCellTextInsetSource bottomSource, string? bottomValue) =
            ReadTableCellTextInset(bodyProperties, cellProperties, "bIns", "marB", 45720);
        return (
            new PptxSceneTextInsets(left, right, top, bottom),
            new PptxSceneTableCellTextInsetSources(leftSource, rightSource, topSource, bottomSource),
            new PptxSceneTextInsetValues(leftValue, rightValue, topValue, bottomValue));
    }

    private static (double Value, PptxSceneTableCellTextInsetSource Source, string? RawValue) ReadTableCellTextInset(
        XElement? bodyProperties,
        XElement? cellProperties,
        string bodyAttributeName,
        string cellAttributeName,
        long defaultEmu)
    {
        string? cellValue = (string?)cellProperties?.Attribute(cellAttributeName);
        if (OoxUnits.ReadCoordinateEmus(cellValue) is { } cellEmu)
        {
            return (OoxUnits.EmuToPoints(cellEmu), PptxSceneTableCellTextInsetSource.CellProperties, cellValue);
        }

        string? bodyValue = (string?)bodyProperties?.Attribute(bodyAttributeName);
        double points = OoxUnits.EmuToPoints(OoxUnits.ReadCoordinateEmus(bodyValue) ?? defaultEmu);
        if (cellValue is not null)
        {
            return (points, PptxSceneTableCellTextInsetSource.CellProperties, cellValue);
        }

        return (points, bodyValue is null ? PptxSceneTableCellTextInsetSource.Default : PptxSceneTableCellTextInsetSource.BodyProperties, bodyValue);
    }

    private static (PptxSceneTableCellVerticalAnchor Anchor, string? Value, PptxSceneTableCellVerticalAnchorSource Source) ReadTableCellVerticalAnchorInfo(XElement cell)
    {
        string? anchor = ReadTableCellVerticalAnchorValue(cell);
        return (
            ParseTableCellVerticalAnchor(anchor),
            anchor,
            anchor is null
                ? PptxSceneTableCellVerticalAnchorSource.Default
                : PptxSceneTableCellVerticalAnchorSource.CellProperties);
    }

    private static PptxSceneTableCellVerticalAnchor ParseTableCellVerticalAnchor(string? anchor)
    {
        return OoxXml.TrimXmlToken(anchor) switch
        {
            "ctr" => PptxSceneTableCellVerticalAnchor.Middle,
            "b" => PptxSceneTableCellVerticalAnchor.Bottom,
            _ => PptxSceneTableCellVerticalAnchor.Top
        };
    }

    internal static string? ReadTableCellVerticalAnchorValue(XElement cell)
    {
        return (string?)cell
            .Element(DrawingNamespace + "tcPr")
            ?.Attribute("anchor");
    }

    internal static PptxSceneFillStyle ReadTableCellFill(XElement cell, PptxTheme theme, PptxColorMap colorMap)
    {
        XElement? cellProperties = cell.Element(DrawingNamespace + "tcPr");
        return PptxColorResolver.TryReadSolidColorWithAlpha(cellProperties, theme, colorMap, out RgbColor color, out double alpha)
            ? new PptxSceneFillStyle(true, color, alpha)
            : default;
    }

    internal static PptxSceneTableCellBorders ReadTableCellBorders(XElement cell, PptxTheme theme, PptxColorMap colorMap)
    {
        XElement? cellProperties = cell.Element(DrawingNamespace + "tcPr");
        return new PptxSceneTableCellBorders(
            ReadTableCellBorder(cellProperties?.Element(DrawingNamespace + "lnL"), theme, colorMap),
            ReadTableCellBorder(cellProperties?.Element(DrawingNamespace + "lnR"), theme, colorMap),
            ReadTableCellBorder(cellProperties?.Element(DrawingNamespace + "lnT"), theme, colorMap),
            ReadTableCellBorder(cellProperties?.Element(DrawingNamespace + "lnB"), theme, colorMap));
    }

    private static PptxSceneTableCellBorder ReadTableCellBorder(XElement? line, PptxTheme theme, PptxColorMap colorMap)
    {
        if (line is null)
        {
            return default;
        }

        if (line.Element(DrawingNamespace + "noFill") is not null)
        {
            return new PptxSceneTableCellBorder(IsSpecified: true, default, IsNoFill: true);
        }

        if (!PptxColorResolver.TryReadSolidColorWithAlpha(line, theme, colorMap, out RgbColor color, out double alpha))
        {
            return new PptxSceneTableCellBorder(IsSpecified: true, default);
        }

        double? authoredWidth = line.Attribute("w") is { } widthAttribute
            ? OoxUnits.EmuToPoints(long.Parse(widthAttribute.Value, CultureInfo.InvariantCulture))
            : null;
        double lineWidth = authoredWidth is { } width ? Math.Max(1d, width / 2d) : 0.75d;
        return new PptxSceneTableCellBorder(
            IsSpecified: true,
            ReadSceneLineStyle(line, color, lineWidth, alpha, widthSpecified: true),
            AuthoredWidth: authoredWidth);
    }
}
