using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static readonly DocxTableCellBorder MissingExteriorTop = new("top", "none", null, null);
    private static readonly DocxTableCellBorder MissingExteriorBottom = new("bottom", "none", null, null);

    private static DocxTable? ReadTable(
        DocxRevisionScopedElement source,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxNumberingCounters numberingCounters,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxNoteReferenceCounters? inlineReferenceCounters,
        DocxDocumentSettings? documentSettings,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        IReadOnlyList<DocxRevisionScopedElement>? fragments = null,
        bool projectCommentSelections = false,
        Action<string>? recordContainingCellBookmarkEnd = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        XElement table = source.Element;
        DocxRevisionInfo? inheritedRevision = fragments is null || fragments.All(fragment => fragment.Revision == source.Revision)
            ? source.Revision : null;
        XElement? tableProperties = table.Element(WordprocessingNamespace + "tblPr");
        string? tableStyleId = ReadTableStyleId(tableProperties);
        XElement? tableWidth = tableProperties
            ?.Element(WordprocessingNamespace + "tblW");
        XElement? tableIndent = ReadTableIndent(tableProperties);
        XElement? tableCellSpacing = tableProperties
            ?.Element(WordprocessingNamespace + "tblCellSpacing");
        var tableRevisions = new List<DocxRevisionInfo>();
        AddRevision(tableRevisions, inheritedRevision);
        AddRevisions(tableRevisions, ReadPropertyChangeRevisions(tableProperties));
        DocxTableLook tableLook = ReadTableLook(tableProperties);
        var (_, resolvedStyle) = SelectTableStyle(tableStyleId, styles);
        DocxTableStyle tableStyle = resolvedStyle ?? DocxTableStyle.Empty;
        DocxTextAlignment alignment = ReadAlignment(ReadAlignmentValue(tableProperties)) ??
            tableStyle.Table.Alignment ?? DocxTextAlignment.Left;
        bool visualRightToLeft = (ReadTableVisualDirection(tableProperties) ?? tableStyle.Table.VisualRightToLeft) == true;
        // Keep the existing fallback alignment for joined and bidiVisual tables.
        if (alignment is not (DocxTextAlignment.Center or DocxTextAlignment.Right) || fragments is { Count: > 1 } || visualRightToLeft)
            alignment = DocxTextAlignment.Left;
        bool isCustomStyle = resolvedStyle is { HasCompleteInheritance: true, UsesTableNormal: false };
        // Office A/B (m13/ladder compat15 probes): a present compatibilityMode pins the
        // table grid at margin/indent plus the outer border half (legacy outer-edge
        // alignment); without it the grid sits at the origin (modern) or pins text via
        // style margins (w72/m12, see PinTextToMargin below). Any stated mode counts
        // (survey: only 15 occurs in the wild).
        bool useLegacyTableGrid = documentSettings?.HasCompatibilityMode == true;
        var parts = (fragments ?? [source]).Select(fragment =>
        {
            bool isFirst = ReferenceEquals(fragment.Element, table);
            XElement? properties = isFirst ? tableProperties : fragment.Element.Element(WordprocessingNamespace + "tblPr");
            IReadOnlyList<DocxRevisionInfo> propertyRevisions = isFirst ? [] : ReadPropertyChangeRevisions(properties);
            var (grid, hasCompletePositiveGrid, hasOnlyUnsizedColumns, singleUnsizedColumn) =
                ReadTableGrid(fragment.Element, cancellationToken);
            int authoredGridColumns = hasCompletePositiveGrid && tableRevisions.Count == 0 && fragment.Revision is null &&
                propertyRevisions.Count == 0 ? grid.Length : 0;
            var rows = EnumerateBookmarkedBlocks(fragment.Element.Elements(), markupMode, cancellationToken,
                fragment.Revision == inheritedRevision ? null : fragment.Revision,
                tableChildName: WordprocessingNamespace + "tr", readTableColumnBookmarks: true,
                recordBookmarkEnd: recordContainingCellBookmarkEnd)
                .Where(row => IsIncludedTableRow(row.Element, markupMode, cancellationToken)).ToArray();
            return (Table: fragment.Element, Properties: properties, PropertyRevisions: propertyRevisions,
                Grid: grid, HasOnlyUnsizedColumns: hasOnlyUnsizedColumns, SingleUnsizedColumn: singleUnsizedColumn,
                AuthoredGridColumns: authoredGridColumns, Rows: rows,
                LeadingBookmarks: isFirst ? source.LeadingBookmarks : fragment.LeadingBookmarks);
        }).ToArray();
        bool hasJoinedFragments = parts.Length > 1;
        string? tableLayout = ReadTableLayoutValue(tableProperties, tableStyle.Table.LayoutValue);
        bool leadingRowEmphasis = true;
        foreach (var part in parts)
        {
            if (part.Rows.Length == 0) continue;
            XElement firstRow = part.Rows[0].Element;
            leadingRowEmphasis = ReadRowTableLook(firstRow, part.Properties).FirstRow != false;
            XElement? exceptions = firstRow.Element(WordprocessingNamespace + "tblPrEx");
            // Word uses the first row's width exception for the whole table (§17.4.64).
            tableWidth = exceptions?.Element(WordprocessingNamespace + "tblW") ?? tableWidth;
            tableLayout = ResolveFirstRowTableLayout(tableLayout, firstRow);
            // Standalone tables use the first row's indent exception (§17.4.51).
            if (!hasJoinedFragments) tableIndent = ReadTableIndent(exceptions) ?? tableIndent;
            break;
        }
        bool hasAuthoredIndent = tableIndent is not null || tableStyle.Table.IndentValue is not null;
        var alignmentName = WordprocessingNamespace + "jc";
        bool hasMirrorableTableProperties = visualRightToLeft && !hasJoinedFragments && !hasAuthoredIndent &&
            tableProperties?.Element(alignmentName) is null && tableStyle.Table.Alignment is null &&
            tableStyle.ConditionalRegions.Count == 0 && !HasLateralTableBorders(tableStyle.Cell.Borders) &&
            HasUniformLateralTableBorders(tableStyle.TableBorders);
        bool anchorsStyleGrid = isCustomStyle && !hasAuthoredIndent;
        double? resolvedTableIndentPoints = tableIndent is not null
            ? ReadDxaWidth(tableIndent, allowNegativeMeasure: true) : tableStyle.Table.IndentPoints;
        // Intrinsic styles without a compatibility mode can pin text through
        // the first cell's effective padding. Explicit margins still replace it.
        bool pinTextToMargin = !isCustomStyle && !useLegacyTableGrid && (resolvedTableIndentPoints ?? 0d) == 0d &&
            (tableStyle.Cell.Margins.LeftPoints ?? 0d) > 0d;
        bool hasExplicitGrid = parts.Any(part => part.Grid.Length != 0);
        double[]? recoveredWidths = null;
        int? skippedWidthColumn = !hasJoinedFragments && tableRevisions.Count == 0 && IsFixedTableLayout(tableLayout)
            ? parts[0].SingleUnsizedColumn : null;
        double? skippedColumnWidth = null;
        bool sawGapWidth = false;
        IReadOnlyList<double> columns = parts[0].Grid;
        bool canRefineGrid = !hasJoinedFragments && parts[0].AuthoredGridColumns != 0;
        bool extendsSavedGrid = false;
        int[][]? gridMappings = null;
        DocxTableSourceRow[][]? joinedRows = null;
        if (hasJoinedFragments)
        {
            var grids = new double[parts.Length][];
            joinedRows = new DocxTableSourceRow[parts.Length][];
            for (int index = 0; index < parts.Length; index++)
            {
                var part = parts[index];
                (grids[index], joinedRows[index]) = CompleteJoinedTableGrid(part.Grid, part.HasOnlyUnsizedColumns,
                    part.Rows, part.AuthoredGridColumns, markupMode, cancellationToken, recordContainingCellBookmarkEnd);
            }
            var offsets = parts.Select(part => (ReadDxaWidth(ReadTableIndent(part.Properties),
                    allowNegativeMeasure: true)
                ?? tableStyle.Table.IndentPoints ?? 0d) - (resolvedTableIndentPoints ?? 0d)).ToArray();
            var joined = JoinTableGrids(grids, offsets, cancellationToken);
            columns = joined.Columns;
            gridMappings = joined.Boundaries;
        }
        int rowCount = parts.Sum(part => part.Rows.Length);
        var rows = new List<DocxTableRow>();
        HashSet<(long Column, int Span)>? previousMerges = null;
        HashSet<(long Column, int Span)>? currentMerges = null;
        DocxTableCellBorder? uniformOuterBorder = null;
        bool inHeaderGroup = true;
        int rowIndex = 0;
        for (int sourceIndex = 0; sourceIndex < parts.Length; sourceIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var part = parts[sourceIndex];
            string? partLayoutValue = hasJoinedFragments
                ? ResolveFirstRowTableLayout(ReadTableLayoutValue(part.Properties, tableStyle.Table.LayoutValue), part.Rows.FirstOrDefault()?.Element)
                : tableLayout;
            bool usesFixedRowLayout = IsFixedTableLayout(partLayoutValue);
            var leadingBookmarks = part.LeadingBookmarks;
            DocxTableCellMargins partMargins = ReadDefaultCellMargins(part.Properties);
            IReadOnlyList<DocxTableCellBorder> partBorders = ReadTableBorders(part.Properties, styles.RunThemeColors);
            hasMirrorableTableProperties = hasMirrorableTableProperties && HasUniformLateralTableBorders(partBorders);
            if (!hasJoinedFragments &&
                ReadTableCellSpacingPoints(tableCellSpacing) is > 0d &&
                DocxTableBorderGeometry.Find(partBorders, "top") is { Value: "single" } top &&
                new[] { "left", "right", "bottom", "insideV" }.All(edge =>
                    top.HasSameStroke(DocxTableBorderGeometry.Find(partBorders, edge))) &&
                (part.Rows.Length == 1 || top.HasSameStroke(DocxTableBorderGeometry.Find(partBorders, "insideH"))))
                uniformOuterBorder = top;
            ReadOnlyMemory<DocxTableColumnBookmark> carriedBookmarks = default;
            Dictionary<string, int>? columnBookmarkEndRows = null;
            for (int partRowIndex = 0; partRowIndex < part.Rows.Length; partRowIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var rowElement = part.Rows[partRowIndex];
                XElement row = rowElement.Element;
                XElement? rowExceptions = row.Element(WordprocessingNamespace + "tblPrEx");
                DocxTableLook rowLook = ReadRowTableLook(row, part.Properties);
                IReadOnlyList<DocxTableCellBorder> rowTableBorders = ReadTableBorders(rowExceptions, styles.RunThemeColors);
                XElement? rowProperties = row.Element(WordprocessingNamespace + "trPr");
                hasMirrorableTableProperties = hasMirrorableTableProperties &&
                    rowProperties?.Element(alignmentName) is null && rowExceptions?.Element(alignmentName) is null &&
                    !HasLateralTableBorders(rowTableBorders);
                if (alignment is DocxTextAlignment.Center or DocxTextAlignment.Right &&
                    ReadAlignment(ReadAlignmentValue(rowProperties) ?? ReadAlignmentValue(rowExceptions)) is { } rowAlignment &&
                    rowAlignment != alignment)
                    alignment = DocxTextAlignment.Left;
                var rowRevisions = new List<DocxRevisionInfo>();
                AddRevision(rowRevisions, rowElement.Revision);
                AddRevisions(rowRevisions, ReadPropertyChangeRevisions(rowProperties));
                DocxTableCellMargins rowExceptionMargins = ReadDefaultCellMargins(rowExceptions);
                DocxTableCellMargins directRowMargins = rowExceptionMargins.Merge(partMargins);
                DocxTableCellMargins rowInheritedMargins = directRowMargins.Merge(tableStyle.Cell.Margins);
                if (sourceIndex != 0) AddRevisions(rowRevisions, part.PropertyRevisions);
                var cells = new List<DocxTableCell>();
                DocxTableSourceRow sourceRow = joinedRows is null
                    ? ReadTableSourceRow(rowElement, rowProperties, markupMode, cancellationToken,
                        recordContainingCellBookmarkEnd: recordContainingCellBookmarkEnd,
                        authoredGridColumns: part.AuthoredGridColumns)
                    : joinedRows[sourceIndex][partRowIndex];
                if (canRefineGrid)
                {
                    var trailing = rowProperties?.Element(WordprocessingNamespace + "gridAfter");
                    canRefineGrid = trailing is null ||
                        ReadNonNegativeIntAttribute(trailing, WordprocessingNamespace + "val") == 0;
                    extendsSavedGrid |= sourceRow.EndColumn > columns.Count;
                }
                if (!hasJoinedFragments && part.HasOnlyUnsizedColumns && (partRowIndex == 0 || recoveredWidths is not null))
                    recoveredWidths = RecoverUnsizedGridRow(sourceRow, rowProperties, part.Grid.Length, recoveredWidths, cancellationToken);
                if (skippedWidthColumn is { } unsizedColumn)
                {
                    if (rowRevisions.Count != 0 ||
                        ReadSkippedGridColumnWidth(sourceRow, rowProperties, columns, unsizedColumn,
                            cancellationToken, out bool hasGapWidth) is not { } rowWidth ||
                        skippedColumnWidth is { } agreedWidth && rowWidth != agreedWidth)
                    {
                        skippedWidthColumn = null;
                    }
                    else
                    {
                        skippedColumnWidth = rowWidth;
                        sawGapWidth |= hasGapWidth;
                    }
                }
                int sourceColumn = sourceRow.FirstColumn;
                int gridBefore = gridMappings is null ? sourceColumn : gridMappings[sourceIndex][sourceColumn];
                long gridColumn = gridBefore;
                var cellElements = sourceRow.Cells;
                ReadOnlyMemory<DocxTableColumnBookmark> columnBookmarks = carriedBookmarks;
                List<DocxTableColumnBookmark>? nextRowBookmarks = null;
                var bookmarkEndBoundaries = sourceRow.BookmarkEndBoundaries;
                int followingCell = 0;
                string? rowConditionalVerticalAlignment = null;
                bool conflictingConditionalVerticalAlignment = false;
                DocxTableRowFlag? rowConditionalNoWrap = null;
                bool conflictingConditionalNoWrap = false;
                bool hasHorizontalMerge = false;
                (double? Points, string? Value, bool Conflict) conditionalTop = default, conditionalRight = default,
                    conditionalBottom = default, conditionalLeft = default;
                (DocxTableCellMargins Margins, DocxTableCellMargins? GridAnchor) ResolveCellMargins(XElement? properties)
                {
                    DocxTableCellMargins margins = ReadTableCellMargins(properties).Merge(rowInheritedMargins);
                    // Cell-local padding owns its content inset. Without inherited
                    // padding or authored indentation, keep the containing grid origin.
                    bool anchorsCellGrid = !hasAuthoredIndent &&
                        rowInheritedMargins.LeftPoints is null && rowInheritedMargins.LeftValue is null;
                    return (margins, anchorsStyleGrid || anchorsCellGrid
                        ? DocxTableCellMargins.Empty with { LeftPoints = 0d, RightPoints = 0d }
                        : pinTextToMargin ? margins : null);
                }
                // An end inside this cell can close an interval deferred to a
                // later one. A bookmark already placed in this cell keeps its target.
                Action<string> recordCellBookmarkEnd = id =>
                {
                    // Nested tables share the containing cell's source position.
                    recordContainingCellBookmarkEnd?.Invoke(id);
                    bookmarkEndBoundaries ??= new(StringComparer.Ordinal);
                    if (!bookmarkEndBoundaries.TryGetValue(id, out int boundary) || followingCell < boundary)
                        bookmarkEndBoundaries[id] = followingCell;
                };
                for (int cellIndex = 0; cellIndex < cellElements.Count; cellIndex++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var (cellSource, sourceSpan) = cellElements[cellIndex];
                    XElement cell = cellSource.Element;
                    DocxRevisionInfo? inheritedCellRevision = cellSource.Revision ?? rowElement.Revision;
                    XElement? cellProperties = cell.Element(WordprocessingNamespace + "tcPr");
                    hasHorizontalMerge |= cellProperties?.Element(WordprocessingNamespace + "hMerge") is not null;
                    int nextSourceColumn = sourceColumn + sourceSpan;
                    if (!columnBookmarks.IsEmpty)
                    {
                        var bookmarksForCell = BindColumnBookmarks(cellSource.LeadingBookmarks, ref columnBookmarks,
                            sourceColumn, nextSourceColumn, ref nextRowBookmarks, cancellationToken, bookmarkEndBoundaries, cellIndex);
                        if (!ReferenceEquals(bookmarksForCell, cellSource.LeadingBookmarks))
                            cellSource = cellSource with { LeadingBookmarks = bookmarksForCell };
                    }
                    var cellRevisions = new List<DocxRevisionInfo>();
                    AddRevision(cellRevisions, cellSource.Revision);
                    AddRevisions(cellRevisions, ReadPropertyChangeRevisions(cellProperties));
                    DocxTableCellConditionalFormat? conditionalFormat = ReadTableConditionalFormat(cellProperties);
                    DocxTableCellStyle conditionalStyle = ResolveTableCellStyle(tableStyle, rowLook, conditionalFormat,
                        rowIndex, cellIndex, rowCount, cellElements.Count, leadingRowEmphasis,
                        out string? conditionalVerticalAlignment, out DocxTableCellMargins conditionalMargins,
                        out DocxTableRowFlag? conditionalNoWrap);
                    if (conditionalVerticalAlignment is not null)
                    {
                        rowConditionalVerticalAlignment ??= conditionalVerticalAlignment;
                        conflictingConditionalVerticalAlignment |= rowConditionalVerticalAlignment != conditionalVerticalAlignment;
                    }
                    if (conditionalNoWrap is { } noWrapFlag)
                    {
                        rowConditionalNoWrap ??= noWrapFlag;
                        conflictingConditionalNoWrap |=
                            (!noWrapFlag.Enabled && !OoxBoolean.IsOff(noWrapFlag.Value)) ||
                            rowConditionalNoWrap.Value.Enabled != noWrapFlag.Enabled;
                    }
                    if (conditionalMargins != DocxTableCellMargins.Empty)
                    {
                        AddConditionalMargin(ref conditionalTop, conditionalMargins.TopPoints, conditionalMargins.TopValue);
                        AddConditionalMargin(ref conditionalRight, conditionalMargins.RightPoints, conditionalMargins.RightValue);
                        AddConditionalMargin(ref conditionalBottom, conditionalMargins.BottomPoints, conditionalMargins.BottomValue);
                        AddConditionalMargin(ref conditionalLeft, conditionalMargins.LeftPoints, conditionalMargins.LeftValue);
                    }
                    followingCell = cellIndex + 1;
                    IReadOnlyList<DocxBodyElement> cellBodyElements = ReadTableCellBodyElements(
                        cellSource,
                        styles,
                        numbering,
                        numberingCounters,
                        package,
                        relationships,
                        conditionalStyle,
                        inlineReferenceCounters,
                        documentSettings,
                        markupMode,
                        cancellationToken,
                        inheritedCellRevision,
                        (sourceColumn, nextSourceColumn),
                        sourceRow.FirstColumn,
                        ref columnBookmarks,
                        ref nextRowBookmarks,
                        recordCellBookmarkEnd,
                        projectCommentSelections);
                    IReadOnlyList<DocxParagraph> paragraphs = DocxBlockTraversal.EnumerateDirectParagraphs(cellBodyElements).ToArray();
                    var (fill, shadingValue, shadingColor) = ReadTableCellShading(cellProperties, styles.RunThemeColors)
                        ?? conditionalStyle.Shading ?? default;
                    string? verticalAlignment = ReadDirectCellVerticalAlignment(cellProperties) ?? conditionalStyle.VerticalAlignmentValue;
                    var cellWidth = ReadPreferredWidth(cellProperties?.Element(WordprocessingNamespace + "tcW"));
                    XElement? verticalMerge = cellProperties?.Element(WordprocessingNamespace + "vMerge");
                    XElement? noWrap = cellProperties?.Element(WordprocessingNamespace + "noWrap");
                    XElement? fitText = cellProperties?.Element(WordprocessingNamespace + "tcFitText");
                    string? textDirectionValue = cellProperties?.Element(WordprocessingNamespace + "textDirection") is { } textDirection
                        ? (string?)textDirection.Attribute(WordprocessingNamespace + "val")
                        : conditionalStyle.TextDirectionValue;
                    bool resolvedNoWrap = noWrap is not null
                        ? ReadOnOff(noWrap) == true
                        : conditionalStyle.NoWrap == true;
                    string? resolvedNoWrapValue = noWrap is not null
                        ? (string?)noWrap.Attribute(WordprocessingNamespace + "val")
                        : conditionalStyle.NoWrapValue;
                    bool resolvedFitText = fitText is not null
                        ? ReadOnOff(fitText) == true
                        : conditionalStyle.FitText == true;
                    string? resolvedFitTextValue = fitText is not null
                        ? (string?)fitText.Attribute(WordprocessingNamespace + "val")
                        : conditionalStyle.FitTextValue;
                    IReadOnlyList<DocxTableCellBorder> directBorders = ReadTableCellBorders(cellProperties, styles.RunThemeColors);
                    IReadOnlyList<DocxTableCellBorder> borders = ResolveTableCellBorders(
                        directBorders,
                        conditionalStyle.Borders,
                        tableStyle.TableBorders,
                        partBorders,
                        rowTableBorders,
                        rowIndex,
                        cellIndex,
                        rowCount,
                        cellElements.Count,
                        out var pageOpeningTopBorder,
                        out var pageClosingBottomBorder);
                    var (margins, gridAnchorMargins) = ResolveCellMargins(cellProperties);
                    hasMirrorableTableProperties = hasMirrorableTableProperties &&
                        !HasLateralTableBorders(directBorders) && margins.LeftPoints == margins.RightPoints &&
                        gridAnchorMargins?.LeftPoints == gridAnchorMargins?.RightPoints;
                    int gridSpan = gridMappings is null ? sourceSpan : Math.Max(1,
                        gridMappings[sourceIndex][nextSourceColumn] - gridMappings[sourceIndex][sourceColumn]);
                    string? mergeValue = (string?)verticalMerge?.Attribute(WordprocessingNamespace + "val");
                    // A continuation owns exactly the same grid interval as its
                    // predecessor. An unmatched cell retains its own content.
                    var mergeInterval = (gridColumn, gridSpan);
                    bool unmatchedMerge = verticalMerge is not null &&
                        !string.Equals(mergeValue, "restart", StringComparison.OrdinalIgnoreCase) &&
                        previousMerges?.Contains(mergeInterval) != true;
                    if (verticalMerge is not null && !unmatchedMerge)
                        (currentMerges ??= []).Add(mergeInterval);
                    gridColumn += gridSpan;
                    sourceColumn = nextSourceColumn;
                    cells.Add(new DocxTableCell(
                        paragraphs,
                        fill,
                        shadingValue,
                        shadingColor,
                        verticalAlignment,
                        borders,
                        margins,
                        cellWidth?.Points,
                        cellWidth?.Value,
                        cellWidth?.Type,
                        gridSpan,
                        (string?)cellProperties
                            ?.Element(WordprocessingNamespace + "gridSpan")
                            ?.Attribute(WordprocessingNamespace + "val"),
                        conditionalFormat,
                        verticalMerge is not null,
                        mergeValue,
                        resolvedNoWrap,
                        resolvedNoWrapValue,
                        resolvedFitText,
                        resolvedFitTextValue,
                        textDirectionValue,
                        gridAnchorMargins,
                        pinTextToMargin)
                    {
                        BodyElements = cellBodyElements,
                        Revisions = cellRevisions,
                        PageOpeningTopBorder = pageOpeningTopBorder,
                        PageClosingBottomBorder = pageClosingBottomBorder,
                        TextFitScopeIsAmbiguous = resolvedFitText && !KeepsDirectCellParagraphOrder(cell, paragraphs.Count, cancellationToken),
                        HideEndCellMark = cellProperties?.Element(WordprocessingNamespace + "hMerge") is null &&
                            ReadOnOff(cellProperties?.Element(WordprocessingNamespace + "hideMark")) == true,
                        UsesFixedRowLayout = usesFixedRowLayout,
                        HasUnmatchedVerticalMerge = unmatchedMerge
                    });
                }

                // Word applies conditional tcMar, vAlign and noWrap to the entire row.
                // Where cells disagree, keep the existing fallback for that property.
                bool applyConditionalMargins = conditionalTop.Points.HasValue || conditionalRight.Points.HasValue ||
                    conditionalBottom.Points.HasValue || conditionalLeft.Points.HasValue;
                if (applyConditionalMargins)
                {
                    var conditionalRowMargins = new DocxTableCellMargins(
                        conditionalTop.Points, conditionalRight.Points, conditionalBottom.Points, conditionalLeft.Points,
                        conditionalTop.Value, conditionalRight.Value, conditionalBottom.Value, conditionalLeft.Value);
                    rowInheritedMargins = directRowMargins.Merge(conditionalRowMargins.Merge(tableStyle.Cell.Margins));
                }
                bool applyConditionalAlignment = !conflictingConditionalVerticalAlignment && cells.Count > 1 &&
                    rowConditionalVerticalAlignment is "top" or "center" or "bottom";
                DocxTableRowFlag? appliedNoWrap = conflictingConditionalNoWrap ? null : rowConditionalNoWrap;
                if (applyConditionalMargins || applyConditionalAlignment || appliedNoWrap.HasValue)
                {
                    for (int cellIndex = 0; cellIndex < cells.Count; cellIndex++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        DocxTableCell cell = cells[cellIndex];
                        XElement? properties = cellElements[cellIndex].Scope.Element.Element(WordprocessingNamespace + "tcPr");
                        if (applyConditionalAlignment && cell.VerticalAlignmentValue != rowConditionalVerticalAlignment &&
                            ReadDirectCellVerticalAlignment(properties) is null)
                            cell = cell with { VerticalAlignmentValue = rowConditionalVerticalAlignment };
                        if (appliedNoWrap is { } noWrap && properties?.Element(WordprocessingNamespace + "noWrap") is null)
                            cell = cell with { NoWrap = noWrap.Enabled, NoWrapValue = noWrap.Value };
                        if (applyConditionalMargins)
                        {
                            var (margins, gridAnchorMargins) = ResolveCellMargins(properties);
                            cell = cell with { Margins = margins, GridAnchorMargins = gridAnchorMargins };
                        }
                        cells[cellIndex] = cell;
                    }
                }

                // A grid omission can leave a selected column unoccupied for this row.
                // Continue only within this authored table and before the paired end.
                carriedBookmarks = default;
                int nextRowIndex = partRowIndex + 1;
                if (nextRowIndex < part.Rows.Length && (nextRowBookmarks is not null || !columnBookmarks.IsEmpty))
                {
                    columnBookmarkEndRows ??= ReadColumnBookmarkEndRows(part.Table, part.Rows, cancellationToken);
                    nextRowBookmarks ??= [];
                    foreach (var bookmark in columnBookmarks.Span)
                        nextRowBookmarks.Add(bookmark);

                    var open = new List<DocxTableColumnBookmark>();
                    foreach (var bookmark in nextRowBookmarks)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (bookmark.First < sourceRow.EndColumn && bookmark.Last >= sourceRow.FirstColumn)
                            continue;
                        string id = OoxXml.NormalizeDecimalId(bookmark.Anchor.Id)!;
                        if (columnBookmarkEndRows.TryGetValue(id, out int endRow) && endRow > nextRowIndex)
                            open.Add(bookmark);
                    }
                    carriedBookmarks = open.OrderBy(bookmark => bookmark.First).ToArray();
                }

                if (cells.Count > 0)
                {
                    (previousMerges, currentMerges) = (currentMerges, previousMerges);
                    currentMerges?.Clear();
                    DocxTableRowStyle rowStyle = ResolveTableRowStyle(tableStyle, rowLook, rowProperties, rowIndex, rowCount, leadingRowEmphasis);
                    // Only the contiguous leading group participates in header layout.
                    inHeaderGroup &= rowStyle.RepeatHeader?.Enabled == true;
                    XElement? rowHeight = rowProperties?.Element(WordprocessingNamespace + "trHeight");
                    DocxTableCellMargins effectiveExceptions = sourceIndex == 0 ? rowExceptionMargins : rowExceptionMargins.Merge(partMargins);
                    var bookmarks = leadingBookmarks ?? rowElement.LeadingBookmarks;
                    if (leadingBookmarks is not null && rowElement.LeadingBookmarks is { } rowBookmarks)
                        bookmarks = [.. leadingBookmarks, .. rowBookmarks];
                    rows.Add(new DocxTableRow(
                        cells,
                        ReadTwipsAttribute(rowHeight, WordprocessingNamespace + "val",
                            malformedMessage: "Malformed DOCX table row height."),
                        inHeaderGroup,
                        rowStyle.RepeatHeader?.Value,
                        (string?)rowHeight?.Attribute(WordprocessingNamespace + "val"),
                        (string?)rowHeight?.Attribute(WordprocessingNamespace + "hRule"),
                        effectiveExceptions != DocxTableCellMargins.Empty ? effectiveExceptions : null,
                        rowStyle.CantSplit?.Enabled == true,
                        rowStyle.CantSplit?.Value)
                    {
                        Revisions = rowRevisions,
                        GridBefore = gridBefore,
                        HasHorizontalMerge = hasHorizontalMerge,
                        BookmarkAnchors = bookmarks,
                        CellSpacingOverridePoints = ReadTableCellSpacingPoints(rowProperties?.Element(WordprocessingNamespace + "tblCellSpacing"))
                            ?? ReadTableCellSpacingPoints(rowExceptions?.Element(WordprocessingNamespace + "tblCellSpacing"))
                    });
                    leadingBookmarks = null;
                }
                rowIndex++;
            }
        }

        if (rows.Count == 0)
        {
            return null;
        }

        if (columns.Count == 0)
        {
            int inferredGridColumns = 0;
            foreach (DocxTableRow row in rows)
            {
                long rowTotal = row.GridBefore;
                foreach (DocxTableCell cell in row.Cells)
                {
                    rowTotal = checked(rowTotal + Math.Max(1, cell.GridSpan));
                    if (rowTotal > MaxInferredGridColumns)
                    {
                        throw new OoxPdfLimitExceededException(
                            "DOCX table inferred grid exceeds the maximum supported column count of " + MaxInferredGridColumns + ".");
                    }
                }

                inferredGridColumns = Math.Max(inferredGridColumns, (int)rowTotal);
            }

            if (inferredGridColumns > MaxInferredGridColumns)
            {
                throw new OoxPdfLimitExceededException(
                    "DOCX table inferred grid exceeds the maximum supported column count of " + MaxInferredGridColumns + ".");
            }

            columns = Enumerable.Repeat(72d, inferredGridColumns).ToArray();
        }

        XElement? position = tableProperties?.Element(WordprocessingNamespace + "tblpPr");
        var preferredWidth = ReadPreferredWidth(tableWidth) ?? tableStyle.Table.PreferredWidth;
        var result = new DocxTable(
            tableLayout,
            columns,
            rows,
            tableStyleId,
            preferredWidth?.Points,
            preferredWidth?.Value,
            preferredWidth?.Type,
            resolvedTableIndentPoints,
            tableIndent is not null ? (string?)tableIndent.Attribute(WordprocessingNamespace + "w") : tableStyle.Table.IndentValue,
            tableIndent is not null ? (string?)tableIndent.Attribute(WordprocessingNamespace + "type") : tableStyle.Table.IndentType,
            tableCellSpacing is not null ? ReadTableCellSpacingPoints(tableCellSpacing) : tableStyle.Table.CellSpacingPoints,
            tableCellSpacing is not null ? (string?)tableCellSpacing.Attribute(WordprocessingNamespace + "w") : tableStyle.Table.CellSpacingValue,
            tableCellSpacing is not null ? (string?)tableCellSpacing.Attribute(WordprocessingNamespace + "type") : tableStyle.Table.CellSpacingType,
            tableLook,
            hasExplicitGrid,
            useLegacyTableGrid)
        {
            Revisions = tableRevisions,
            Alignment = alignment,
            VisualRightToLeft = visualRightToLeft,
            HasMirrorableTableProperties = hasMirrorableTableProperties,
            UniformOuterBorder = uniformOuterBorder,
            HasFloatingPosition = HasTablePosition(tableProperties),
            IsRaisedTextRelativeFloat = !hasJoinedFragments && tableRevisions.Count == 0 &&
                position is { HasElements: false } && string.IsNullOrWhiteSpace(position.Value) &&
                !position.ElementsAfterSelf(position.Name).Any() && ReadToken(position, "vertAnchor") == "text" &&
                ReadToken(position, "horzAnchor") is (null or "text" or "margin" or "page") &&
                position.Attribute(WordprocessingNamespace + "tblpYSpec") is null &&
                ReadSignedTwipsMeasure(ReadToken(position, "tblpY")) is < 0d
        };
        if (canRefineGrid && extendsSavedGrid)
        {
            bool allowUnspecifiedTrailingTracks = result is
            {
                LayoutValue: null or "autofit", Alignment: DocxTextAlignment.Left,
                VisualRightToLeft: false, HasFloatingPosition: false,
                EffectivePreferredWidth: (DocxTableWidthKind.Auto, not > 0d)
            };
            if (RefineSavedGrid(columns, rows, allowUnspecifiedTrailingTracks, cancellationToken) is { } refined)
                result = result with { ColumnWidthsPoints = refined };
        }

        // With no saved or preferred total width, agreeing cells can supply the grid.
        // The layout engine still applies the existing sizing and wrapping rules.
        if (recoveredWidths is not null && result.EffectivePreferredWidth is (DocxTableWidthKind.Auto, not > 0d))
        {
            result = result with { ColumnWidthsPoints = recoveredWidths };
        }
        else if (sawGapWidth && skippedWidthColumn is { } columnIndex && skippedColumnWidth is { } gapWidth)
        {
            var (kind, total) = result.EffectivePreferredWidth;
            double recoveredTotal = columns.Sum() - columns[columnIndex] + gapWidth;
            if (kind == DocxTableWidthKind.Auto && total is not > 0d ||
                kind == DocxTableWidthKind.Dxa && total is { } absoluteTotal && Math.Abs(absoluteTotal - recoveredTotal) < .001d)
            {
                double[] completed = columns.ToArray();
                completed[columnIndex] = gapWidth;
                result = result with { ColumnWidthsPoints = completed };
            }
        }
        return result;
    }

    private static DocxTable ResolveRowContextualSpacing(DocxTable table, DocxStyleSet styles,
        DocxDocumentSettings settings, CancellationToken token)
    {
        bool preserveSameStyleSpacing = settings.PreservesSameStyleTableSpacing;
        bool compareAcrossCells = settings.CompatibilityMode == 15 || !settings.HasCompatibilityMode;
        if (!preserveSameStyleSpacing && !compareAcrossCells) return table;

        string? defaultStyle = styles.ContextualSpacingDefaultStyleId ??
            (styles.ParagraphStyles.Count == 0 ? "Normal" : null);
        DocxTableRow[]? resolvedRows = null;
        for (int rowIndex = 0; rowIndex < table.Rows.Count; rowIndex++)
        {
            token.ThrowIfCancellationRequested();
            DocxTableRow row = table.Rows[rowIndex];
            if (!row.HasContextualSpacingBoundaries) continue;
            DocxTableCell[]? resolvedCells = null;
            for (int index = 0; index < row.Cells.Count; index++)
            {
                token.ThrowIfCancellationRequested();
                DocxTableCell cell = row.Cells[index];
                // Only the row mark supplies a synthetic default-style neighbor.
                // Interior edges see the actual paragraphs in source order.
                string? previousStyle = !compareAcrossCells ? null : index > 0 ? BoundaryStyle(row.Cells[index - 1], first: false)
                    : rowIndex > 0 ? defaultStyle : null;
                string? nextStyle = !compareAcrossCells ? null : index + 1 < row.Cells.Count
                    ? BoundaryStyle(row.Cells[index + 1], first: true) : defaultStyle;
                bool suppressBefore = compareAcrossCells && ShouldSuppress(cell, first: true, previousStyle);
                bool suppressAfter = compareAcrossCells && ShouldSuppress(cell, first: false, nextStyle);
                bool preserve = preserveSameStyleSpacing && cell.Revisions.Count == 0 && cell.HasHorizontalTextDirection;
                if (!suppressBefore && !suppressAfter && !preserve) continue;
                resolvedCells ??= row.Cells.ToArray();
                resolvedCells[index] = cell with
                {
                    PreserveSameStyleParagraphSpacing = preserve,
                    SuppressFirstParagraphSpacingBefore = suppressBefore,
                    SuppressLastParagraphSpacingAfter = suppressAfter,
                };
            }
            if (resolvedCells is null) continue;
            resolvedRows ??= table.Rows.ToArray();
            resolvedRows[rowIndex] = row with { Cells = resolvedCells };
        }
        string? rowMarkStyle = compareAcrossCells ? defaultStyle : null;
        return resolvedRows is null && rowMarkStyle is null ? table : table with
        {
            ContextualRowMarkStyleId = rowMarkStyle,
            Rows = resolvedRows ?? table.Rows,
        };

        bool ShouldSuppress(DocxTableCell cell, bool first, string? adjacentStyle)
        {
            if (adjacentStyle is null || DocxLayoutEngine.ResolveContextualCellBoundaryParagraph(cell, first) is not { Spacing.ContextualSpacing: true } paragraph)
                return false;
            double contribution = first ? paragraph.SpacingBeforePoints : paragraph.SpacingAfterPoints;
            return contribution > 0d && string.Equals(Style(paragraph), adjacentStyle, StringComparison.Ordinal);
        }

        string? BoundaryStyle(DocxTableCell cell, bool first) => DocxLayoutEngine.ResolveContextualCellBoundaryParagraph(cell, first) is { } p ? Style(p) : null;
        string? Style(DocxParagraph paragraph) => DocxLayoutEngine.ResolveTableContextualStyle(paragraph, defaultStyle);
    }

    private static string? ReadTableStyleId(XElement? properties) =>
        (string?)properties?.Element(WordprocessingNamespace + "tblStyle")?.Attribute(WordprocessingNamespace + "val");

    private static XElement? ReadTableIndent(XElement? properties)
    {
        XElement? indent = properties?.Element(WordprocessingNamespace + "tblInd");
        // These units are ignored and leave the inherited table indent in effect.
        return IsIgnoredTableIndentType((string?)indent?.Attribute(WordprocessingNamespace + "type"),
            StringComparison.OrdinalIgnoreCase) ? null : indent;
    }

    private static bool IsIgnoredTableIndentType(string? type, StringComparison comparison) =>
        string.Equals(type, "auto", comparison) || string.Equals(type, "pct", comparison);

    private static (string? Id, DocxTableStyle? Style) SelectTableStyle(string? authoredId, DocxStyleSet styles) =>
        authoredId is not null && styles.TableStyles.TryGetValue(authoredId, out var style)
            ? (authoredId, style)
            : (styles.DefaultTableStyleId, styles.DefaultTableStyle);

    private static string? ReadTableLayoutValue(XElement? properties, string? inherited = null) =>
        (string?)properties?.Element(WordprocessingNamespace + "tblLayout")?.Attribute(WordprocessingNamespace + "type") ?? inherited;

    // A fixed exception on the first selected row sets the table mode (§17.4.53).
    // An autofit exception leaves the parent mode in effect.
    private static string? ResolveFirstRowTableLayout(string? tableLayout, XElement? firstRow) =>
        IsFixedTableLayout(ReadTableLayoutValue(firstRow?.Element(WordprocessingNamespace + "tblPrEx"))) ? "fixed" : tableLayout;

    private static bool IsFixedTableLayout(string? value) =>
        string.Equals(value, "fixed", StringComparison.OrdinalIgnoreCase);

    private static Dictionary<string, int> ReadColumnBookmarkEndRows(XElement table,
        IReadOnlyList<DocxRevisionScopedElement> rows, CancellationToken cancellationToken)
    {
        var endRows = new Dictionary<string, int>(StringComparer.Ordinal);
        XName bookmarkEnd = WordprocessingNamespace + "bookmarkEnd";
        XName id = WordprocessingNamespace + "id";
        // A marker in or after the current row closes a range before the next
        // visible row. This includes closures in skipped rows and between rows.
        int nextRow = 0;
        foreach (XElement element in table.Descendants())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (nextRow < rows.Count && ReferenceEquals(element, rows[nextRow].Element))
                nextRow++;
            else if (element.Name == bookmarkEnd && OoxXml.NormalizeDecimalId((string?)element.Attribute(id)) is { } key)
                endRows.TryAdd(key, nextRow);
        }
        return endRows;
    }

    private static bool IsIncludedTableRow(XElement row, OoxPdfDocxMarkupMode mode, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (row.Element(WordprocessingNamespace + "trPr") is not { } properties) return true;
        foreach (XElement revision in properties.Elements())
        {
            token.ThrowIfCancellationRequested();
            if ((revision.Name == WordprocessingNamespace + "ins" || revision.Name == WordprocessingNamespace + "del") &&
                !IsIncludedRevisionContainer(revision, mode)) return false;
        }
        return true;
    }

    private static (double? Points, string? Value, string? Type)? ReadPreferredWidth(XElement? width)
    {
        if (width is null)
            return null;

        string? value = (string?)width.Attribute(WordprocessingNamespace + "w");
        string? type = (string?)width.Attribute(WordprocessingNamespace + "type");
        double? points = DocxTable.ParseTableWidthKind(type, value) switch
        {
            DocxTableWidthKind.Percent => null,
            DocxTableWidthKind.Dxa when OoxUnits.ReadPhysicalMeasure(value.AsSpan().Trim(), (decimal)OoxUnits.TwipsPerPoint) is { } twips
                => OoxUnits.TwipsToPoints(twips),
            _ => ReadDxaWidth(width, omittedWidth: 0d)
        };
        return (points, value, type);
    }

    private static double? ReadTableCellSpacingPoints(XElement? spacing)
    {
        string? type = (string?)spacing?.Attribute(WordprocessingNamespace + "type");
        // Word uses zero for these widths at the table, exception and row levels.
        return string.Equals(type, "auto", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(type, "pct", StringComparison.OrdinalIgnoreCase)
            ? 0d : ReadDxaWidth(spacing, omittedWidth: 0d);
    }

    private static double? ReadDxaWidth(XElement? width, bool allowNegativeMeasure = false, double? omittedWidth = null)
    {
        if (width is null) return null;
        string? type = (string?)width.Attribute(WordprocessingNamespace + "type");
        if (type is not null && !type.Equals("dxa", StringComparison.OrdinalIgnoreCase))
        {
            return null;
        }

        return width.Attribute(WordprocessingNamespace + "w") is null ? omittedWidth :
            ReadTwipsAttribute(width, WordprocessingNamespace + "w", allowNegativeMeasure);
    }

    internal const int MaxTableGridSpan = 1024;

    internal const int MaxInferredGridColumns = 1024;

    private static int ReadGridSpan(XElement? cellProperties)
    {
        if (cellProperties
            ?.Element(WordprocessingNamespace + "gridSpan")
            ?.Attribute(WordprocessingNamespace + "val") is not { } span)
        {
            return 1;
        }

        // Malformed spans fall back to 1 to preserve layout for Office-tolerated
        // content; oversized spans are rejected before column allocation (M03).
        if (!int.TryParse(span.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out int parsed))
        {
            return 1;
        }

        int normalized = Math.Max(1, parsed);
        if (normalized > MaxTableGridSpan)
        {
            throw new OoxPdfLimitExceededException(
                "DOCX table gridSpan exceeds the maximum supported column span of " + MaxTableGridSpan + ".");
        }

        return normalized;
    }

    private static IReadOnlyList<DocxBookmarkAnchor>? BindColumnBookmarks(
        IReadOnlyList<DocxBookmarkAnchor>? leadingBookmarks, ref ReadOnlyMemory<DocxTableColumnBookmark> columnBookmarks,
        int startColumn, int endColumn, ref List<DocxTableColumnBookmark>? nextRowBookmarks, CancellationToken token,
        IReadOnlyDictionary<string, int>? endBoundaries = null, int cellIndex = 0)
    {
        List<DocxBookmarkAnchor>? result = null;
        int consumed = 0;
        foreach (var bookmark in columnBookmarks.Span)
        {
            token.ThrowIfCancellationRequested();
            if (bookmark.First >= endColumn) break;
            consumed++;
            if (endBoundaries is not null &&
                endBoundaries.TryGetValue(OoxXml.NormalizeDecimalId(bookmark.Anchor.Id)!, out int beforeCell) &&
                beforeCell <= cellIndex) continue;
            if (bookmark.Last < startColumn)
            {
                (nextRowBookmarks ??= []).Add(bookmark);
                continue;
            }
            result ??= leadingBookmarks is null ? [] : [.. leadingBookmarks];
            result.Add(bookmark.Anchor);
        }
        columnBookmarks = columnBookmarks[consumed..];
        return result ?? leadingBookmarks;
    }

    private readonly record struct DocxCellBookmarkScope(int EndColumn, int RowFirstColumn,
        Action<DocxTableColumnBookmark> Defer, Action<string> RecordEnd)
    {
        public bool Defers(DocxTableColumnBookmark bookmark) =>
            bookmark.First >= EndColumn || bookmark.Last < RowFirstColumn;
    }

    private static bool KeepsDirectCellParagraphOrder(XElement source, int paragraphCount, CancellationToken token)
    {
        int directParagraphs = 0;
        foreach (XElement child in source.Elements())
        {
            token.ThrowIfCancellationRequested();
            if (child.Name == WordprocessingNamespace + "p") ++directParagraphs;
            // Block bookmark and comment boundaries attach to existing paragraphs.
            else if (child.Name != WordprocessingNamespace + "tcPr" && !DocxSourceXml.IsBookmarkOrCommentBoundary(child)) return false;
        }
        return directParagraphs == paragraphCount;
    }

    private static IReadOnlyList<DocxBodyElement> ReadTableCellBodyElements(
        DocxRevisionScopedElement cell,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxNumberingCounters numberingCounters,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxTableCellStyle tableCellStyle,
        DocxNoteReferenceCounters? inlineReferenceCounters,
        DocxDocumentSettings? documentSettings,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        DocxRevisionInfo? inheritedRevision,
        (int Start, int End) cellColumns,
        int rowFirstColumn,
        ref ReadOnlyMemory<DocxTableColumnBookmark> columnBookmarks,
        ref List<DocxTableColumnBookmark>? nextRowBookmarks,
        Action<string> recordBookmarkEnd,
        bool projectCommentSelections)
    {
        var elements = new List<DocxBodyElement>();
        var flowFields = new List<DocxComplexFieldState>();
        var comments = projectCommentSelections ? new DocxCommentProjection(elements) : null;
        bool mergeDeletedMarks = !DocxMarkupContext.FromMode(markupMode).IncludesDeletions;
        List<DocxTableColumnBookmark>? deferred = null;
        DocxTableColumnBookmark[]? trailing = null;
        void Defer(DocxTableColumnBookmark bookmark) => (deferred ??= []).Add(bookmark);
        var bookmarkScope = new DocxCellBookmarkScope(cellColumns.End, rowFirstColumn, Defer, recordBookmarkEnd);
        bool followsOrdinarySeparator = false;
        foreach (var (block, tableFragments) in EnumerateLogicalTableBlocks(cell.Element.Elements(), styles, markupMode,
            cancellationToken, inheritedRevision, cell.LeadingBookmarks, readTableColumnBookmarks: true,
            leadingColumnBookmarks: cell.LeadingColumnBookmarks, recordBookmarkEnd: recordBookmarkEnd,
            recordTrailingColumnBookmarks: starts => trailing = starts, readCommentBoundaries: projectCommentSelections))
        {
            cancellationToken.ThrowIfCancellationRequested();
            bool canConsumeStyleSeparator = followsOrdinarySeparator;
            followsOrdinarySeparator = false;
            var scopedChild = block;
            // Resolve starts that cover this block and carry intervals to the right
            // forward within the source row. Their ends may occur inside this cell.
            if (block.LeadingColumnBookmarks is { } starts)
            {
                ReadOnlyMemory<DocxTableColumnBookmark> pending = starts;
                var cellBookmarks = BindColumnBookmarks(block.LeadingBookmarks, ref pending,
                    cellColumns.Start, cellColumns.End, ref nextRowBookmarks, cancellationToken);
                if (!ReferenceEquals(cellBookmarks, block.LeadingBookmarks))
                    scopedChild = block with { LeadingBookmarks = cellBookmarks };
                foreach (var bookmark in pending.Span)
                    Defer(bookmark);
            }
            XElement child = scopedChild.Element;
            DocxRevisionInfo? childRevision = scopedChild.Revision ?? inheritedRevision;
            if (child.Name == WordprocessingNamespace + "tcPr")
            {
                continue;
            }

            if (child.Name == WordprocessingNamespace + "p")
            {
                var leadingBookmarks = scopedChild.LeadingBookmarks;
                bool HiddenBreak(XElement source) => IsHiddenHardRunBreak(source, styles, tableCellStyle);
                bool VisibleBreak(XElement source) => IsPageOrColumnBreak(source) && !HiddenBreak(source);
                bool VisiblePageBreak(XElement source) => IsPageBreak(source) && VisibleBreak(source);
                // Inline page/column tokens are transparent inside a cell. Keep
                // the source paragraph intact before preparation. A standalone
                // page-break paragraph retains the existing spill/flow handling.
                bool keepsPageBreak = IsRunBreakOnlyParagraph(child, VisibleBreak, HiddenBreak, markupMode) &&
                    child.Elements().Any(element => HasVisibleRunBreak(element, VisiblePageBreak, markupMode));
                var inlineCommentBoundaries = comments?.BeginParagraph(scopedChild.LeadingCommentBoundaries,
                    FindMergePredecessor(elements, mergeDeletedMarks) is not null, cancellationToken);
                if (keepsPageBreak)
                {
                    XElement? paragraphProperties = child.Element(WordprocessingNamespace + "pPr");
                    string? paragraphStyleId = ReadEffectiveParagraphStyleId(paragraphProperties, styles);
                    var resolvedParagraph = ResolveParagraphProperties(
                        ReadParagraphProperties(paragraphProperties, styles.RunThemeColors), paragraphStyleId, styles, tableCellStyle.Paragraph);
                    var sourceNumbering = ResolveParagraphNumbering(paragraphProperties, resolvedParagraph, paragraphStyleId, styles, numbering, cancellationToken);
                    bool hasListMarker = sourceNumbering is { } source && !string.IsNullOrWhiteSpace(source.Definition.Text);
                    // Put a consumed boundary before the break, exactly as an
                    // authored inline marker in the fragment that merges.
                    foreach (ParagraphBreakPart part in SplitParagraphAtRunBreaks(child, markupMode, VisiblePageBreak,
                        HiddenBreak, styles, tableCellStyle, cancellationToken, retainFirstLine: hasListMarker,
                        leadingCommentBoundaries: inlineCommentBoundaries))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (part.BreakValue is not null)
                        {
                            elements.Add(DocxBodyElementFactory.CreatePageBreak(DocxBreakSourceKind.RunBreak, part.BreakValue, null, null));
                            continue;
                        }

                        if (part.Paragraph is null)
                        {
                            continue;
                        }

                        DocxParagraph? splitParagraph = ReadParagraph(
                            part.Paragraph,
                            styles,
                            numbering,
                            numberingCounters,
                            package,
                            relationships,
                            tableCellStyle,
                            inlineReferenceCounters: inlineReferenceCounters,
                            documentSettings: documentSettings,
                            inheritedRevision: childRevision,
                            markupMode: markupMode,
                            cancellationToken: cancellationToken,
                            isContinuationFragment: !part.IsFirstFragment,
                            leadingBookmarks: leadingBookmarks,
                            cellBookmarks: bookmarkScope,
                            flowFields: flowFields,
                            retainUnmatchedCommentStarts: projectCommentSelections);
                        leadingBookmarks = null;
                        if (splitParagraph is not null)
                        {
                            AppendFlowParagraph(elements, AdjustBreakParagraphFragment(splitParagraph, part, sourceNumbering?.Definition.Indent),
                                mergeDeletedMarks, flowFields, cancellationToken, comments);
                        }
                    }

                    continue;
                }

                DocxParagraph? parsed = ReadParagraph(
                    child,
                    styles,
                    numbering,
                    numberingCounters,
                    package,
                    relationships,
                    tableCellStyle,
                    inlineReferenceCounters: inlineReferenceCounters,
                    documentSettings: documentSettings,
                    inheritedRevision: childRevision,
                    markupMode: markupMode,
                    cancellationToken: cancellationToken,
                    leadingBookmarks: leadingBookmarks,
                    cellBookmarks: bookmarkScope,
                    flowFields: flowFields,
                    retainUnmatchedCommentStarts: projectCommentSelections,
                    leadingInlineCommentBoundaries: inlineCommentBoundaries);
                if (parsed is not null)
                {
                    bool allowStyleSeparator = (parsed.HasStyleSeparator || canConsumeStyleSeparator) &&
                        CanUseStyleSeparatorBoundary(child.Element(WordprocessingNamespace + "pPr"), childRevision,
                            scopedChild.LeadingCommentBoundaries) &&
                        !child.Elements().Any(element => HasVisibleRunBreak(element, VisibleBreak, markupMode));
                    AppendFlowParagraph(elements, parsed, mergeDeletedMarks, flowFields, cancellationToken, comments,
                        allowStyleSeparator && canConsumeStyleSeparator);
                    followsOrdinarySeparator = allowStyleSeparator && parsed.HasStyleSeparator;
                }
            }
            else
            {
                flowFields.Clear();
                if (child.Name == WordprocessingNamespace + "tbl")
                {
                    DocxTable? nestedTable = ReadTable(scopedChild, styles, numbering, numberingCounters, package, relationships,
                        inlineReferenceCounters, documentSettings, markupMode, cancellationToken, tableFragments,
                        projectCommentSelections, recordContainingCellBookmarkEnd: recordBookmarkEnd);
                    if (nestedTable is not null)
                    {
                        elements.Add(DocxBodyElementFactory.CreateTable(nestedTable));
                    }
                }
                comments?.FinishGroup(cancellationToken);
            }
        }
        comments?.FinishGroup(cancellationToken);

        // A trailing start has no following block in this cell. Later cells can
        // still intersect its interval, subject to the same end-marker checks.
        if (trailing is not null)
        {
            foreach (var bookmark in trailing)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (bookmarkScope.Defers(bookmark))
                    Defer(bookmark);
            }
        }
        if (deferred is not null)
        {
            DocxTableColumnBookmark[] combined = [.. columnBookmarks.Span, .. deferred];
            columnBookmarks = combined.OrderBy(bookmark => bookmark.First).ToArray();
        }
        return elements;
    }


    private static string? ReadDirectCellVerticalAlignment(XElement? cellProperties) =>
        (string?)cellProperties?.Element(WordprocessingNamespace + "vAlign")?.Attribute(WordprocessingNamespace + "val");

    private static DocxTableCellMargins ReadTableCellMargins(XElement? cellProperties)
    {
        XElement? margins = cellProperties?.Element(WordprocessingNamespace + "tcMar");
        return margins is null ? DocxTableCellMargins.Empty : ReadCellMargins(margins);
    }

    private static void AddConditionalMargin(ref (double? Points, string? Value, bool Conflict) margin,
        double? points, string? value)
    {
        if (points is null || margin.Conflict) return;
        if (margin.Points is null)
            margin = (points, value, false);
        else if (margin.Points != points)
            margin = (null, null, true);
    }

    private static DocxTableCellMargins ReadDefaultCellMargins(XElement? tableProperties)
    {
        XElement? margins = tableProperties?.Element(WordprocessingNamespace + "tblCellMar");
        return ReadCellMargins(margins, tableDefaults: true);
    }

    private static DocxTableCellMargins ReadCellMargins(XElement? margins, bool tableDefaults = false)
    {
        XElement? top = margins?.Element(WordprocessingNamespace + "top");
        XElement? bottom = margins?.Element(WordprocessingNamespace + "bottom");
        // Resolve logical edges once for the supported left-to-right table layout.
        XElement? left = margins?.Element(WordprocessingNamespace + "start")
            ?? margins?.Element(WordprocessingNamespace + "left");
        XElement? right = margins?.Element(WordprocessingNamespace + "end")
            ?? margins?.Element(WordprocessingNamespace + "right");
        return new DocxTableCellMargins(
            ReadDxaWidth(top, omittedWidth: 0d),
            ReadHorizontalMargin(right),
            ReadDxaWidth(bottom, omittedWidth: 0d),
            ReadHorizontalMargin(left),
            (string?)top?.Attribute(WordprocessingNamespace + "w"),
            (string?)right?.Attribute(WordprocessingNamespace + "w"),
            (string?)bottom?.Attribute(WordprocessingNamespace + "w"),
            (string?)left?.Attribute(WordprocessingNamespace + "w"));

        double? ReadHorizontalMargin(XElement? edge)
        {
            // Word uses zero for auto and percentage default logical margins.
            if (tableDefaults && edge?.Name.LocalName is ("start" or "end") &&
                (string?)edge.Attribute(WordprocessingNamespace + "type") is ("auto" or "pct"))
            {
                return 0d;
            }

            return ReadDxaWidth(edge, omittedWidth: 0d);
        }
    }

    private static IReadOnlyList<DocxTableCellBorder> ReadTableCellBorders(
        XElement? cellProperties, IReadOnlyDictionary<string, string>? themeColors)
    {
        return ReadBorderElements(cellProperties?.Element(WordprocessingNamespace + "tcBorders"), themeColors);
    }

    private static IReadOnlyList<DocxTableCellBorder> ReadTableBorders(
        XElement? tableProperties, IReadOnlyDictionary<string, string>? themeColors)
    {
        return ReadBorderElements(tableProperties?.Element(WordprocessingNamespace + "tblBorders"), themeColors);
    }

    private static bool HasLateralTableBorders(IReadOnlyList<DocxTableCellBorder> borders) => borders.Any(border =>
        border.Edge is "left" or "right" or "start" or "end" or "insideV");

    private static bool HasUniformLateralTableBorders(IReadOnlyList<DocxTableCellBorder> borders)
    {
        // The existing left/right border projection is sufficient when the two
        // exterior strokes and every seam have the same appearance.
        if (!HasLateralTableBorders(borders)) return true;
        if (borders.Any(border => border.Edge is "start" or "end")) return false;
        return DocxTableBorderGeometry.Find(borders, "left") is { Value: "single" } left &&
            DocxTableBorderGeometry.ResolveVisibleWidth(left) > 0d &&
            left.HasSameStroke(DocxTableBorderGeometry.Find(borders, "right")) &&
            left.HasSameStroke(DocxTableBorderGeometry.Find(borders, "insideV"));
    }

    private static DocxTableLook ReadTableLook(XElement? tableProperties)
    {
        XElement? look = tableProperties?.Element(WordprocessingNamespace + "tblLook");
        if (look is null)
        {
            return DocxTableLook.Empty;
        }

        var parsed = new DocxTableLook(
            (string?)look.Attribute(WordprocessingNamespace + "val"),
            OoxBoolean.ParseOptionalAttribute(look, WordprocessingNamespace + "firstRow"),
            (string?)look.Attribute(WordprocessingNamespace + "firstRow"),
            OoxBoolean.ParseOptionalAttribute(look, WordprocessingNamespace + "lastRow"),
            (string?)look.Attribute(WordprocessingNamespace + "lastRow"),
            OoxBoolean.ParseOptionalAttribute(look, WordprocessingNamespace + "firstColumn"),
            (string?)look.Attribute(WordprocessingNamespace + "firstColumn"),
            OoxBoolean.ParseOptionalAttribute(look, WordprocessingNamespace + "lastColumn"),
            (string?)look.Attribute(WordprocessingNamespace + "lastColumn"),
            OoxBoolean.ParseOptionalAttribute(look, WordprocessingNamespace + "noHBand"),
            (string?)look.Attribute(WordprocessingNamespace + "noHBand"),
            OoxBoolean.ParseOptionalAttribute(look, WordprocessingNamespace + "noVBand"),
            (string?)look.Attribute(WordprocessingNamespace + "noVBand"));

        // Word ignores the bitmask when any explicit flag is present. Missing
        // flags in that declaration are enabled, including band suppression.
        if (parsed.FirstRow is not null || parsed.LastRow is not null ||
            parsed.FirstColumn is not null || parsed.LastColumn is not null ||
            parsed.NoHorizontalBand is not null || parsed.NoVerticalBand is not null)
        {
            return parsed with
            {
                FirstRow = parsed.FirstRow ?? true,
                LastRow = parsed.LastRow ?? true,
                FirstColumn = parsed.FirstColumn ?? true,
                LastColumn = parsed.LastColumn ?? true,
                NoHorizontalBand = parsed.NoHorizontalBand ?? true,
                NoVerticalBand = parsed.NoVerticalBand ?? true
            };
        }
        if (ushort.TryParse(parsed.Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out ushort mask))
        {
            return parsed with
            {
                FirstRow = (mask & 0x0020) != 0,
                LastRow = (mask & 0x0040) != 0,
                FirstColumn = (mask & 0x0080) != 0,
                LastColumn = (mask & 0x0100) != 0,
                NoHorizontalBand = (mask & 0x0200) != 0,
                NoVerticalBand = (mask & 0x0400) != 0
            };
        }

        // Empty or malformed declarations retain the existing absent-look fallback.
        return parsed;
    }

    private static DocxTableCellConditionalFormat? ReadTableConditionalFormat(XElement? properties)
    {
        XElement? conditional = properties?.Element(WordprocessingNamespace + "cnfStyle");
        if (conditional is null)
        {
            return null;
        }

        var format = new DocxTableCellConditionalFormat(
            (string?)conditional.Attribute(WordprocessingNamespace + "val"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "firstRow"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "lastRow"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "firstColumn"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "lastColumn"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "oddHBand"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "evenHBand"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "oddVBand"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "evenVBand"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "firstRowFirstColumn"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "firstRowLastColumn"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "lastRowFirstColumn"),
            OoxBoolean.ParseOptionalAttribute(conditional, WordprocessingNamespace + "lastRowLastColumn"));

        // Word gives the named flags precedence over the Transitional mask.
        if (format.IsDefined || format.Value is not { Length: 12 } mask || mask.AsSpan().IndexOfAnyExcept('0', '1') >= 0)
            return format;

        return format with
        {
            FirstRow = mask[0] == '1',
            LastRow = mask[1] == '1',
            FirstColumn = mask[2] == '1',
            LastColumn = mask[3] == '1',
            OddVerticalBand = mask[4] == '1',
            EvenVerticalBand = mask[5] == '1',
            OddHorizontalBand = mask[6] == '1',
            EvenHorizontalBand = mask[7] == '1',
            FirstRowLastColumn = mask[8] == '1',
            FirstRowFirstColumn = mask[9] == '1',
            LastRowLastColumn = mask[10] == '1',
            LastRowFirstColumn = mask[11] == '1',
        };
    }

    private static IReadOnlyList<DocxTableCellBorder> ReadBorderElements(
        XElement? borders, IReadOnlyDictionary<string, string>? themeColors)
    {
        if (borders is null)
        {
            return [];
        }

        // Word ignores physical edge aliases beside their logical equivalents in the same border owner.
        bool hasStart = borders.Element(WordprocessingNamespace + "start") is not null;
        bool hasEnd = borders.Element(WordprocessingNamespace + "end") is not null;
        return borders
            .Elements()
            .Where(border => border.Name.Namespace == WordprocessingNamespace &&
                (!hasStart || border.Name.LocalName != "left") &&
                (!hasEnd || border.Name.LocalName != "right"))
            .Select(border => ReadBorderElement(border, themeColors))
            .ToArray();
    }

    private static DocxTableCellBorder ReadBorderElement(XElement border, IReadOnlyDictionary<string, string>? themeColors) =>
        new(border.Name.LocalName, (string?)border.Attribute(WordprocessingNamespace + "val"),
            ReadUnadjustedThemeColor(border, themeColors, "themeColor", "themeTint", "themeShade") ??
                (string?)border.Attribute(WordprocessingNamespace + "color"),
            (string?)border.Attribute(WordprocessingNamespace + "sz"));

    private static IReadOnlyList<DocxTableCellBorder> ResolveTableCellBorders(
        IReadOnlyList<DocxTableCellBorder> directBorders,
        IReadOnlyList<DocxTableCellBorder> styleBorders,
        IReadOnlyList<DocxTableCellBorder> styleTableBorders,
        IReadOnlyList<DocxTableCellBorder> tableBorders,
        IReadOnlyList<DocxTableCellBorder> rowTableBorders,
        int rowIndex,
        int cellIndex,
        int rowCount,
        int cellCount,
        out DocxTableCellBorder? pageOpeningTopBorder,
        out DocxTableCellBorder? pageClosingBottomBorder)
    {
        var resolved = new Dictionary<string, DocxTableCellBorder>(StringComparer.OrdinalIgnoreCase);
        AddBorders(resolved, ResolveTableBordersForCell(styleTableBorders, rowIndex, cellIndex, rowCount, cellCount));
        AddCellBorderLayer(styleBorders);
        AddBorders(resolved, ResolveTableBordersForCell(tableBorders, rowIndex, cellIndex, rowCount, cellCount));
        AddBorders(resolved, ResolveTableBordersForCell(rowTableBorders, rowIndex, cellIndex, rowCount, cellCount));
        AddCellBorderLayer(directBorders);
        pageOpeningTopBorder = null;
        if (rowIndex > 0 && rowTableBorders.Count == 0 && DocxTableBorderGeometry.Find(styleBorders, "top") is null)
        {
            // InsideH owns the normal shared edge. A fresh page opens with
            // the current cell's top override or its table's exterior edge.
            DocxTableCellBorder? exterior = ResolveExteriorEdge("top");
            DocxTableCellBorder? interior = resolved.GetValueOrDefault("top");
            if (exterior != interior)
                pageOpeningTopBorder = exterior ?? MissingExteriorTop;
        }
        // Keep the exterior edge available before this source row's bottom
        // is resolved as an inside border. Null keeps unknown owners deferred.
        pageClosingBottomBorder = rowIndex < rowCount - 1 && rowTableBorders.Count == 0 &&
            DocxTableBorderGeometry.Find(styleBorders, "bottom") is null
            ? ResolveExteriorEdge("bottom") ?? MissingExteriorBottom : null;
        return new[] { "top", "bottom", "left", "right" }
            .Where(resolved.ContainsKey)
            .Select(edge => resolved[edge])
            .Concat(resolved.Where(pair => !IsCanonicalCellBorderEdge(pair.Key)).Select(pair => pair.Value))
            .ToArray();

        DocxTableCellBorder? ResolveExteriorEdge(string edge) => DocxTableBorderGeometry.Find(directBorders, edge) ??
            DocxTableBorderGeometry.Find(tableBorders, edge) ?? DocxTableBorderGeometry.Find(styleTableBorders, edge);

        void AddCellBorderLayer(IReadOnlyList<DocxTableCellBorder> borders)
        {
            foreach (DocxTableCellBorder border in borders)
            {
                string? physicalEdge = border.Edge.Equals("start", StringComparison.OrdinalIgnoreCase) ? "left"
                    : border.Edge.Equals("end", StringComparison.OrdinalIgnoreCase) ? "right" : null;
                resolved[physicalEdge ?? border.Edge] = border;
            }
        }
    }

    private static IEnumerable<DocxTableCellBorder> ResolveTableBordersForCell(
        IReadOnlyList<DocxTableCellBorder> tableBorders,
        int rowIndex,
        int cellIndex,
        int rowCount,
        int cellCount)
    {
        DocxTableCellBorder? top = DocxTableBorderGeometry.Find(tableBorders, rowIndex == 0 ? "top" : "insideH");
        if (top is not null)
        {
            yield return top with { Edge = "top" };
        }

        DocxTableCellBorder? bottom = DocxTableBorderGeometry.Find(tableBorders, rowIndex == rowCount - 1 ? "bottom" : "insideH");
        if (bottom is not null)
        {
            yield return bottom with { Edge = "bottom" };
        }

        DocxTableCellBorder? left = cellIndex == 0
            ? DocxTableBorderGeometry.Find(tableBorders, "left") ?? DocxTableBorderGeometry.Find(tableBorders, "start")
            : DocxTableBorderGeometry.Find(tableBorders, "insideV");
        if (left is not null)
        {
            yield return left with { Edge = "left" };
        }

        DocxTableCellBorder? right = cellIndex == cellCount - 1
            ? DocxTableBorderGeometry.Find(tableBorders, "right") ?? DocxTableBorderGeometry.Find(tableBorders, "end")
            : DocxTableBorderGeometry.Find(tableBorders, "insideV");
        if (right is not null)
        {
            yield return right with { Edge = "right" };
        }
    }

    private static void AddBorders(Dictionary<string, DocxTableCellBorder> target, IEnumerable<DocxTableCellBorder> borders)
    {
        foreach (DocxTableCellBorder border in borders)
        {
            target[border.Edge] = border;
        }
    }

    private static bool IsCanonicalCellBorderEdge(string edge)
    {
        return edge.Equals("top", StringComparison.OrdinalIgnoreCase) ||
            edge.Equals("bottom", StringComparison.OrdinalIgnoreCase) ||
            edge.Equals("left", StringComparison.OrdinalIgnoreCase) ||
            edge.Equals("right", StringComparison.OrdinalIgnoreCase);
    }
}
