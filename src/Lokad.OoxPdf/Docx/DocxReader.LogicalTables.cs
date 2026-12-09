using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static readonly XName[] ParagraphFlowBlocks =
        [WordprocessingNamespace + "p", WordprocessingNamespace + "tbl", WordprocessingNamespace + "altChunk"];

    // Keep original XML/source scopes: grouping must not move or clone paragraphs,
    // drawings, references or revision owners. Only joined tables need a list.
    private static IEnumerable<(DocxRevisionScopedElement Scope, IReadOnlyList<DocxRevisionScopedElement>? Tables)>
        EnumerateLogicalTableBlocks(IEnumerable<XElement> elements, DocxStyleSet styles,
            OoxPdfDocxMarkupMode mode, CancellationToken token, DocxRevisionInfo? inheritedRevision = null,
            IReadOnlyList<DocxBookmarkAnchor>? leadingBookmarks = null, bool readTableColumnBookmarks = false,
            DocxTableColumnBookmark[]? leadingColumnBookmarks = null, Action<string>? recordBookmarkEnd = null,
            Action<DocxTableColumnBookmark[]>? recordTrailingColumnBookmarks = null, bool readCommentBoundaries = false)
    {
        DocxRevisionScopedElement? pending = null;
        List<DocxRevisionScopedElement>? tables = null;
        foreach (var block in EnumerateBookmarkedBlocks(elements, mode, token, inheritedRevision,
            leadingBookmarks: leadingBookmarks, readTableColumnBookmarks: readTableColumnBookmarks,
            leadingColumnBookmarks: leadingColumnBookmarks, recordBookmarkEnd: recordBookmarkEnd,
            recordTrailingColumnBookmarks: recordTrailingColumnBookmarks, readCommentBoundaries: readCommentBoundaries))
        {
            var preceding = tables is null ? pending : tables[^1];
            if (preceding is not null && CanJoinTables(preceding.Element, block.Element, styles, mode, token))
            {
                tables ??= [preceding];
                tables.Add(block);
                continue;
            }
            if (pending is not null) yield return (pending, tables);
            pending = block;
            tables = null;
        }
        if (pending is not null) yield return (pending, tables);
    }

    private static IEnumerable<DocxRevisionScopedElement> EnumerateBookmarkedBlocks(IEnumerable<XElement> elements,
        OoxPdfDocxMarkupMode mode, CancellationToken token, DocxRevisionInfo? inheritedRevision,
        XName? tableChildName = null, IReadOnlyList<DocxBookmarkAnchor>? leadingBookmarks = null,
        bool readTableColumnBookmarks = false, DocxTableColumnBookmark[]? leadingColumnBookmarks = null,
        Action<string>? recordBookmarkEnd = null, Action<DocxTableColumnBookmark[]>? recordTrailingColumnBookmarks = null,
        bool readCommentBoundaries = false)
    {
        XName importedContentName = WordprocessingNamespace + "altChunk";
        XName bookmarkStartName = WordprocessingNamespace + "bookmarkStart";
        XName bookmarkEndName = WordprocessingNamespace + "bookmarkEnd";
        XName commentStartName = WordprocessingNamespace + "commentRangeStart";
        XName commentEndName = WordprocessingNamespace + "commentRangeEnd";
        XName[] includedNames = tableChildName is not null
            ? [tableChildName, bookmarkStartName, bookmarkEndName]
            : [.. ParagraphFlowBlocks, bookmarkStartName, bookmarkEndName];
        if (readCommentBoundaries)
            includedNames = [.. includedNames, commentStartName, commentEndName];
        List<XElement>? commentBoundaries = null;
        // A cell inherits starts at its row boundary before choosing its first block.
        Dictionary<string, DocxBookmarkAnchor>? bookmarkStarts = null;
        if (leadingBookmarks is { Count: > 0 })
        {
            bookmarkStarts = new(StringComparer.Ordinal);
            foreach (var bookmark in leadingBookmarks)
            {
                token.ThrowIfCancellationRequested();
                bookmarkStarts.TryAdd(OoxXml.NormalizeDecimalId(bookmark.Id)!, bookmark);
            }
        }
        Dictionary<string, DocxTableColumnBookmark>? columnStarts = null;
        if (leadingColumnBookmarks is { Length: > 0 })
        {
            columnStarts = new(StringComparer.Ordinal);
            foreach (var bookmark in leadingColumnBookmarks)
            {
                token.ThrowIfCancellationRequested();
                columnStarts.TryAdd(OoxXml.NormalizeDecimalId(bookmark.Anchor.Id)!, bookmark);
            }
        }
        foreach (var scope in EnumerateRevisionScopedChildren(elements, mode, token, includedNames, inheritedRevision))
        {
            token.ThrowIfCancellationRequested();
            if (scope.Element.Name == commentStartName || scope.Element.Name == commentEndName)
            {
                (commentBoundaries ??= []).Add(scope.Element);
                continue;
            }
            if (scope.Element.Name == bookmarkStartName)
            {
                var anchor = ReadBookmarkAnchor(scope.Element, 0, 0, 0, 0);
                if (OoxXml.NormalizeDecimalId(anchor.Id) is not { Length: > 0 } id || string.IsNullOrEmpty(anchor.Name))
                    continue;
                XName firstColumn = WordprocessingNamespace + "colFirst";
                XName lastColumn = WordprocessingNamespace + "colLast";
                if (readTableColumnBookmarks &&
                    (scope.Element.Attribute(firstColumn) is not null || scope.Element.Attribute(lastColumn) is not null))
                {
                    if (ReadTableColumnBookmark(scope.Element, anchor) is { } bookmark)
                        (columnStarts ??= new(StringComparer.Ordinal)).TryAdd(id, bookmark);
                    continue;
                }
                (bookmarkStarts ??= new(StringComparer.Ordinal)).TryAdd(id, anchor);
                continue;
            }
            if (scope.Element.Name == bookmarkEndName)
            {
                if ((bookmarkStarts is not null || columnStarts is not null || recordBookmarkEnd is not null) &&
                    OoxXml.NormalizeDecimalId((string?)scope.Element.Attribute(WordprocessingNamespace + "id")) is { } id)
                {
                    bookmarkStarts?.Remove(id);
                    columnStarts?.Remove(id);
                    recordBookmarkEnd?.Invoke(id);
                }
                continue;
            }

            // Bind the start before layout, including rows filtered by the selected view.
            var block = (bookmarkStarts is { Count: > 0 } || columnStarts is { Count: > 0 }) && scope.Element.Name != importedContentName
                ? scope with {
                    LeadingBookmarks = bookmarkStarts is { Count: > 0 } ? bookmarkStarts.Values.ToArray() : null,
                    LeadingColumnBookmarks = columnStarts is { Count: > 0 }
                        ? columnStarts.Values.OrderBy(bookmark => bookmark.First).ToArray() : null
                }
                : scope;
            bookmarkStarts = null;
            columnStarts = null;
            if (commentBoundaries is not null)
            {
                block = block with { LeadingCommentBoundaries = commentBoundaries };
                commentBoundaries = null;
            }
            yield return block;
        }

        if (columnStarts is { Count: > 0 })
            recordTrailingColumnBookmarks?.Invoke(columnStarts.Values.ToArray());
    }

    private static DocxTableColumnBookmark? ReadTableColumnBookmark(XElement source, DocxBookmarkAnchor anchor)
    {
        return ReadNonNegativeIntAttribute(source, WordprocessingNamespace + "colFirst") is int first &&
            ReadNonNegativeIntAttribute(source, WordprocessingNamespace + "colLast") is int last && first <= last
            ? new DocxTableColumnBookmark(anchor, first, last) : null;
    }

    private static bool CanJoinTables(XElement first, XElement second, DocxStyleSet styles,
        OoxPdfDocxMarkupMode mode, CancellationToken token)
    {
        if (first.Name != WordprocessingNamespace + "tbl" || second.Name != first.Name) return false;
        var firstProperties = first.Element(WordprocessingNamespace + "tblPr");
        var secondProperties = second.Element(WordprocessingNamespace + "tblPr");
        // Word keeps positioned tables distinct and ignores an empty position.
        if (HasTablePosition(firstProperties) || HasTablePosition(secondProperties)) return false;
        var (styleId, style) = SelectTableStyle(ReadTableStyleId(firstProperties), styles);
        var (secondStyleId, _) = SelectTableStyle(ReadTableStyleId(secondProperties), styles);
        if (!string.Equals(styleId, secondStyleId, StringComparison.Ordinal)) return false;
        // Word keeps fixed and autofit tables separate. Matching modes join,
        // including differing widths and nested content (independent controls).
        string? inheritedLayout = style?.Table.LayoutValue;
        return HasFixedLayout(first, firstProperties) == HasFixedLayout(second, secondProperties);

        bool HasFixedLayout(XElement table, XElement? properties)
        {
            XElement? firstRow = EnumerateRevisionScopedChildren(table.Elements(), mode, token, [WordprocessingNamespace + "tr"])
                .FirstOrDefault(row => IsIncludedTableRow(row.Element, mode, token))?.Element;
            return IsFixedTableLayout(ResolveFirstRowTableLayout(ReadTableLayoutValue(properties, inheritedLayout), firstRow));
        }
    }

    private static bool HasTablePosition(XElement? properties) =>
        properties?.Element(WordprocessingNamespace + "tblpPr") is { } position &&
        (position.HasElements || position.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            !string.IsNullOrWhiteSpace(position.Value));

    private static bool HasEffectiveTablePositionForFlowWarning(XElement? properties)
    {
        XNamespace w = WordprocessingNamespace;
        if (properties?.Element(w + "tblpPr") is not { HasElements: false } position ||
            position.ElementsAfterSelf(w + "tblpPr").Any() || !string.IsNullOrWhiteSpace(position.Value))
            return false;

        // MS-OI29500 §17.4.57 uses text/margin as the respective defaults.
        // Match the raw zero rule before interpreting a saved 1 as zero placement.
        string? horizontal = ReadToken(position, "horzAnchor");
        string? vertical = ReadToken(position, "vertAnchor");
        if (horizontal is not (null or "text" or "margin" or "page") ||
            vertical is not (null or "text" or "margin" or "page") ||
            ReadTablePositionOffset(position, "tblpX") is not int x ||
            ReadTablePositionOffset(position, "tblpY") is not int y ||
            x == 0 && y == 0 && (horizontal is null or "text") && vertical != "text")
            return false;

        // A relative position owns its axis in place of the absolute offset.
        // Vertical relative alignment is ignored for a text anchor (ISO 29500-1 tblpPr).
        string? horizontalSpec = ReadToken(position, "tblpXSpec");
        string? verticalSpec = vertical == "text" ? null : ReadToken(position, "tblpYSpec");
        return horizontalSpec is null or "left" or "right" or "center" or "inside" or "outside" &&
            verticalSpec is null or "top" or "bottom" or "center" or "inside" or "outside";
    }

    private static int? ReadTablePositionOffset(XElement position, string name) =>
        ReadToken(position, name) is not { } raw ? 0 :
        int.TryParse(raw, NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int value) &&
        value is >= 0 and <= 32767 ? value : null;

    private static (double[] Columns, bool HasCompletePositiveGrid, bool HasOnlyUnsizedColumns, int? SingleUnsizedColumn)
        ReadTableGrid(XElement table, CancellationToken token)
    {
        var columns = new List<double>();
        XElement? grid = table.Element(WordprocessingNamespace + "tblGrid");
        XName widthName = WordprocessingNamespace + "w";
        bool hasCompletePositiveGrid = grid is not null && grid.Element(WordprocessingNamespace + "tblGridChange") is null;
        bool hasOnlyUnsizedColumns = hasCompletePositiveGrid;
        bool canCompleteSingleColumn = hasCompletePositiveGrid;
        int? unsizedColumn = null;
        foreach (var column in grid?.Elements(WordprocessingNamespace + "gridCol") ?? [])
        {
            token.ThrowIfCancellationRequested();
            double? width = ReadTwipsAttribute(column, widthName);
            hasCompletePositiveGrid &= width is > 0d;
            // An omitted saved width has the same initial value as explicit zero.
            // A nonzero physical length can round to zero twips.
            string? authoredWidth = (string?)column.Attribute(widthName);
            bool isZero = width == 0d && authoredWidth.AsSpan().IndexOfAnyInRange('1', '9') < 0;
            hasOnlyUnsizedColumns &= width is null || isZero;
            if (canCompleteSingleColumn && width is not > 0d)
            {
                canCompleteSingleColumn = unsizedColumn is null && (authoredWidth is null || isZero);
                unsizedColumn = columns.Count;
            }
            columns.Add(width ?? 72d);
        }
        return (columns.ToArray(), hasCompletePositiveGrid, hasOnlyUnsizedColumns && columns.Count > 0,
            canCompleteSingleColumn ? unsizedColumn : null);
    }

    private static double[]? RecoverUnsizedGridRow(DocxTableSourceRow row, XElement? rowProperties,
        int columnCount, double[]? widths, CancellationToken token)
    {
        // Each row must determine the same full set of column widths.
        XNamespace word = WordprocessingNamespace;
        if (row.FirstColumn != 0 || row.Cells.Count != columnCount ||
            rowProperties?.Element(word + "gridAfter") is { } trailing &&
            ReadNonNegativeIntAttribute(trailing, word + "val") != 0) return null;

        widths ??= new double[columnCount];
        for (int column = 0; column < columnCount; column++)
        {
            token.ThrowIfCancellationRequested();
            if (ReadUnmergedAbsoluteGridCellWidth(row.Cells[column]) is not { } width ||
                widths[column] > 0d && widths[column] != width) return null;
            widths[column] = width;
        }
        return widths;
    }

    private static double[]? RefineSavedGrid(IReadOnlyList<double> saved, IReadOnlyList<DocxTableRow> rows,
        bool allowUnspecifiedTrailingTracks, CancellationToken token)
    {
        // A complete row of explicit widths can subdivide the saved tracks.
        // Every row must corroborate the boundaries in that partition.
        const double tolerance = .001d;
        DocxTableRow? full = null;
        foreach (DocxTableRow row in rows)
        {
            token.ThrowIfCancellationRequested();
            if (row.GridBefore != 0 || row.HasHorizontalMerge || row.Revisions.Count != 0)
                return null;
            if (row.Cells.Count > saved.Count && row.Cells.Count <= MaxInferredGridColumns &&
                row.Cells.All(cell => cell.GridSpan == 1) && (full is null || row.Cells.Count > full.Cells.Count))
                full = row;
        }
        if (full is null) return null;

        var widths = new double[full.Cells.Count];
        var boundaries = new double[widths.Length + 1];
        for (int i = 0; i < widths.Length; i++)
        {
            DocxTableCell cell = full.Cells[i];
            if (cell.PreferredWidthKind != DocxTableWidthKind.Dxa || cell.PreferredWidthPoints is not (> 0d and double width))
                return null;
            widths[i] = width;
            boundaries[i + 1] = boundaries[i] + width;
        }

        int boundary = 1;
        double savedBoundary = 0d;
        foreach (double width in saved)
        {
            savedBoundary += width;
            while (boundary < boundaries.Length && boundaries[boundary] < savedBoundary - tolerance)
                boundary++;
            if (boundary == boundaries.Length || Math.Abs(boundaries[boundary++] - savedBoundary) > tolerance)
                return null;
        }
        bool extendsSavedWidth = boundary != boundaries.Length;
        if (extendsSavedWidth && !allowUnspecifiedTrailingTracks) return null;

        int refinedCount = widths.Length;
        foreach (DocxTableRow row in rows)
        {
            token.ThrowIfCancellationRequested();
            int column = 0;
            foreach (DocxTableCell cell in row.Cells)
            {
                int end = column + cell.GridSpan;
                if (column >= widths.Length || cell.Revisions.Count != 0 || cell.PreferredWidthKind != DocxTableWidthKind.Dxa ||
                    cell.PreferredWidthPoints is not (> 0d and double width))
                    return null;
                if (end <= widths.Length)
                {
                    if (Math.Abs(boundaries[end] - boundaries[column] - width) > tolerance)
                        return null;
                }
                else
                {
                    // The span alone claims the missing tracks. Its preferred width is
                    // already covered by the corroborated columns. Treat the extra tracks as unsized.
                    if (!allowUnspecifiedTrailingTracks || end > MaxInferredGridColumns ||
                        !cell.HasHorizontalTextDirection || cell.UsesFixedRowLayout || cell.FitText || cell.NoWrapSuppressesTextWrapping ||
                        width > boundaries[^1] - boundaries[column] + tolerance)
                        return null;
                    refinedCount = Math.Max(refinedCount, end);
                }
                column = end;
            }
            if (column < widths.Length) return null;
        }
        if (refinedCount == widths.Length && extendsSavedWidth) return null;
        if (refinedCount != widths.Length) Array.Resize(ref widths, refinedCount);
        return widths;
    }

    private static double? ReadUnmergedAbsoluteGridCellWidth((DocxRevisionScopedElement Scope, int Span) cell)
    {
        XNamespace word = WordprocessingNamespace;
        XElement? properties = cell.Scope.Element.Element(word + "tcPr");
        if (cell.Span != 1 || properties?.Element(word + "hMerge") is not null ||
            properties?.Element(word + "vMerge") is not null || properties?.Element(word + "cellMerge") is not null)
            return null;
        return ReadPreferredWidth(properties?.Element(word + "tcW")) is
            { Points: > 0d and double width, Type: var type, Value: var value } &&
            DocxTable.ParseTableWidthKind(type, value) == DocxTableWidthKind.Dxa ? width : null;
    }

    private static double? ReadPositiveSkippedGridWidth(XElement? element)
    {
        string? value = (string?)element?.Attribute(WordprocessingNamespace + "w");
        string? type = (string?)element?.Attribute(WordprocessingNamespace + "type");
        // The row width supplies optional evidence. An invalid hint must leave
        // the saved-grid fallback available.
        return DocxTable.ParseTableWidthKind(type, value) == DocxTableWidthKind.Dxa &&
            OoxUnits.ReadSectionTwipsMeasure(value) is > 0 and long twips ? OoxUnits.TwipsToPoints(twips) : null;
    }

    private static double? ReadSkippedGridColumnWidth(DocxTableSourceRow row, XElement? properties,
        IReadOnlyList<double> grid, int unsizedColumn, CancellationToken token, out bool hasGapWidth)
    {
        // A single skipped edge has a unique width. Other rows can agree with
        // it through the ordinary cell at that column of the shared grid.
        hasGapWidth = false;
        XNamespace word = WordprocessingNamespace;
        int after = properties?.Element(word + "gridAfter") is { } trailing
            ? ReadNonNegativeIntAttribute(trailing, word + "val") ?? -1 : 0;
        int before = row.FirstColumn;
        if (before is not (0 or 1) || after is not (0 or 1) || before + after > 1 || row.Cells.Count == 0 ||
            (properties?.Element(word + "gridBefore") is { } leading && ReadNonNegativeIntAttribute(leading, word + "val") is null) ||
            row.EndColumn + after != grid.Count || row.Cells.Count != row.EndColumn - before)
            return null;

        int gapColumn = before == 1 ? 0 : after == 1 ? grid.Count - 1 : -1;
        double? inferredWidth = null;
        if (gapColumn >= 0)
        {
            if (gapColumn != unsizedColumn) return null;
            inferredWidth = ReadPositiveSkippedGridWidth(properties?.Element(word + (before == 1 ? "wBefore" : "wAfter")));
            if (inferredWidth is null) return null;
            hasGapWidth = true;
        }

        int column = before;
        foreach (var cell in row.Cells)
        {
            token.ThrowIfCancellationRequested();
            if (cell.Scope.Revision is not null || ReadUnmergedAbsoluteGridCellWidth(cell) is not { } width)
                return null;
            if (column == unsizedColumn)
                inferredWidth = width;
            else if (width != grid[column])
                return null;
            column++;
        }
        return inferredWidth;
    }

    private readonly record struct DocxTableSourceRow(int FirstColumn, int EndColumn,
        IReadOnlyList<(DocxRevisionScopedElement Scope, int Span)> Cells,
        Dictionary<string, int>? BookmarkEndBoundaries);

    private static DocxTableSourceRow ReadTableSourceRow(DocxRevisionScopedElement row, XElement? properties,
        OoxPdfDocxMarkupMode mode, CancellationToken token, bool joinedGrid = false,
        Action<string>? recordContainingCellBookmarkEnd = null, int authoredGridColumns = 0)
    {
        int firstColumn = ReadRowGridBefore(properties);
        int endColumn = firstColumn;
        var cells = new List<(DocxRevisionScopedElement Scope, int Span)>();
        Dictionary<string, int>? bookmarkEndBoundaries = null;
        bool hasHorizontalMerge = false;
        // Retain row-scope ends for column intervals still pending after an earlier cell.
        foreach (var scope in EnumerateBookmarkedBlocks(row.Element.Elements(), mode, token,
            inheritedRevision: null, tableChildName: WordprocessingNamespace + "tc",
            readTableColumnBookmarks: true, leadingColumnBookmarks: row.LeadingColumnBookmarks,
            recordBookmarkEnd: id =>
            {
                recordContainingCellBookmarkEnd?.Invoke(id);
                (bookmarkEndBoundaries ??= new(StringComparer.Ordinal)).TryAdd(id, cells.Count);
            }))
        {
            XElement? cellProperties = scope.Element.Element(WordprocessingNamespace + "tcPr");
            int span = ReadGridSpan(cellProperties);
            if (authoredGridColumns != 0 && cellProperties?.Element(WordprocessingNamespace + "hMerge") is not null)
                hasHorizontalMerge = true;
            endColumn += span;
            if (joinedGrid && endColumn > MaxInferredGridColumns) throw JoinedGridLimit();
            cells.Add((scope, span));
        }
        if (hasHorizontalMerge && firstColumn == 0 && endColumn == authoredGridColumns &&
            authoredGridColumns <= MaxTableGridSpan && bookmarkEndBoundaries is null &&
            row.Revision is null && row.LeadingColumnBookmarks is not { Length: > 0 } &&
            HasCompatibleHorizontalMergeRowProperties(row.Element, properties))
        {
            cells = NormalizeLegacyHorizontalMerges(cells, token);
        }
        return new(firstColumn, endColumn, cells, bookmarkEndBoundaries);
    }

    private static bool HasCompatibleHorizontalMergeRowProperties(XElement row, XElement? properties)
    {
        XNamespace word = WordprocessingNamespace;
        XElement? exceptions = row.Element(word + "tblPrEx");
        if (row.Elements().Any(child => child.Name != word + "trPr" && child.Name != word + "tc" && child != exceptions) ||
            exceptions is not null && !HasNeutralTableExceptions(exceptions))
            return false;

        XName gridAfter = word + "gridAfter";
        XName value = word + "val";
        bool hasGridAfter = false;
        foreach (XElement child in properties?.Elements() ?? [])
        {
            if (RevisionKind(child) is not null) return false;
            if (child.Name != gridAfter) continue;
            // An omitted trailing grid count and one valid zero both leave the full row intact.
            if (hasGridAfter || child.HasElements || !string.IsNullOrWhiteSpace(child.Value) ||
                ReadNonNegativeIntAttribute(child, value) != 0 ||
                child.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != value))
                return false;
            hasGridAfter = true;
        }
        return true;

        static bool HasNeutralTableExceptions(XElement exceptions)
        {
            if (exceptions.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                !string.IsNullOrWhiteSpace(exceptions.Value))
                return false;

            // Autofit and ignored indentation units do not change the resolved
            // table. Leave active, revised or malformed exceptions on the fallback.
            XNamespace word = WordprocessingNamespace;
            XName type = word + "type";
            XName width = word + "w";
            XElement? layout = exceptions.Element(word + "tblLayout");
            XElement? indent = exceptions.Element(word + "tblInd");
            if (exceptions.Elements().Any(child => child != layout && child != indent)) return false;
            if (layout is not null && (layout.HasElements || (string?)layout.Attribute(type) != "autofit" ||
                layout.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != type)))
                return false;
            return indent is null || !indent.HasElements &&
                IsIgnoredTableIndentType((string?)indent.Attribute(type), StringComparison.Ordinal) &&
                short.TryParse((string?)indent.Attribute(width), NumberStyles.Integer, CultureInfo.InvariantCulture, out _) &&
                indent.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
                    attribute.Name == type || attribute.Name == width);
        }
    }

    private static List<(DocxRevisionScopedElement Scope, int Span)> NormalizeLegacyHorizontalMerges(
        List<(DocxRevisionScopedElement Scope, int Span)> cells, CancellationToken token)
    {
        XNamespace word = WordprocessingNamespace;
        XName spanName = word + "gridSpan";
        XName valueName = word + "val";
        var normalized = new List<(DocxRevisionScopedElement Scope, int Span)>();
        for (int index = 0; index < cells.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var cell = cells[index];
            XElement? properties = cell.Scope.Element.Element(word + "tcPr");
            XElement? merge = properties?.Element(word + "hMerge");
            if (cell.Span != 1 ||
                properties?.Element(word + "vMerge") is not null || cell.Scope.Revision is not null ||
                cell.Scope.LeadingBookmarks is { Count: > 0 } || cell.Scope.LeadingColumnBookmarks is { Length: > 0 } ||
                properties?.Elements().Any(child => RevisionKind(child) is not null || child.Name == word + "cellMerge") == true)
                return cells;
            if (merge is null)
            {
                // A plain neighbor consumes one grid track with or without the explicit default span.
                if (properties?.Element(spanName) is { } span &&
                    (properties.Elements(spanName).Skip(1).Any() || span.HasElements ||
                     !string.IsNullOrWhiteSpace(span.Value) || ReadNonNegativeIntAttribute(span, valueName) != 1 ||
                     span.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != valueName)))
                    return cells;
                normalized.Add(cell);
                continue;
            }

            // The authored grid supplies widths. Retain the head's original
            // source and refuse continuations with any content or properties to lose.
            if ((string?)merge.Attribute(word + "val") != "restart" ||
                !HasOnlyMergeProperty(properties!, merge))
                return cells;
            foreach (XElement descendant in cell.Scope.Element.Descendants())
            {
                token.ThrowIfCancellationRequested();
                if (RevisionKind(descendant) is not null || descendant.Name == word + "cellMerge") return cells;
            }

            int head = index;
            while (index + 1 < cells.Count)
            {
                token.ThrowIfCancellationRequested();
                var next = cells[index + 1].Scope;
                XElement? continuation = next.Element.Element(word + "tcPr");
                XElement? continuationMerge = continuation?.Element(word + "hMerge");
                if (continuationMerge is null || (string?)continuationMerge.Attribute(word + "val") == "restart") break;
                if ((string?)continuationMerge.Attribute(word + "val") is not (null or "continue") || next.Revision is not null ||
                    next.LeadingBookmarks is { Count: > 0 } || next.LeadingColumnBookmarks is { Length: > 0 } ||
                    !HasOnlyMergeProperty(continuation!, continuationMerge) ||
                    next.Element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                    next.Element.Elements().Count() != 2 ||
                    next.Element.Element(word + "p") is not { HasElements: false } paragraph ||
                    !string.IsNullOrWhiteSpace(paragraph.Value) ||
                    !paragraph.Attributes().All(attribute => attribute.IsNamespaceDeclaration || IsParagraphSaveId(attribute)))
                    return cells;
                index++;
            }
            if (index == head) return cells;
            normalized.Add((cell.Scope, index - head + 1));
        }
        return normalized;

        static bool HasOnlyMergeProperty(XElement properties, XElement merge) =>
            properties.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            properties.Elements().Count() == 1 && !merge.HasElements && string.IsNullOrWhiteSpace(merge.Value) &&
            merge.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == WordprocessingNamespace + "val");

        // Word can stamp the empty continuation with editing-session metadata.
        static bool IsParagraphSaveId(XAttribute attribute) => attribute.Name.Namespace == WordprocessingNamespace &&
            attribute.Name.LocalName is "rsidR" or "rsidRDefault" or "rsidRPr" or "rsidP" or "rsidDel" &&
            attribute.Value.Length == 8 && attribute.Value.All(char.IsAsciiHexDigit);
    }

    private static (double[] Grid, DocxTableSourceRow[] Rows) CompleteJoinedTableGrid(double[] grid, bool hasOnlyUnsizedColumns,
        IReadOnlyList<DocxRevisionScopedElement> rows, int authoredGridColumns, OoxPdfDocxMarkupMode mode, CancellationToken token,
        Action<string>? recordContainingCellBookmarkEnd)
    {
        int required = grid.Length;
        double[]? recoveredWidths = null;
        var sourceRows = new DocxTableSourceRow[rows.Count];
        for (int index = 0; index < sourceRows.Length; index++)
        {
            var row = rows[index];
            XElement? rowProperties = row.Element.Element(WordprocessingNamespace + "trPr");
            DocxTableSourceRow source = ReadTableSourceRow(row, rowProperties,
                mode, token, joinedGrid: true, recordContainingCellBookmarkEnd: recordContainingCellBookmarkEnd,
                authoredGridColumns: authoredGridColumns);
            sourceRows[index] = source;
            required = Math.Max(required, source.EndColumn);
            if (hasOnlyUnsizedColumns && (index == 0 || recoveredWidths is not null))
                recoveredWidths = RecoverUnsizedGridRow(source, rowProperties, grid.Length, recoveredWidths, token);
        }
        if (required > MaxInferredGridColumns) throw JoinedGridLimit();
        // Establish each fragment's widths before combining its boundaries with its neighbors.
        double[] completed = recoveredWidths ?? (required == grid.Length
            ? grid : grid.Concat(Enumerable.Repeat(72d, required - grid.Length)).ToArray());
        return (completed, sourceRows);
    }

    private static (double[] Columns, int[][] Boundaries) JoinTableGrids(
        double[][] grids, double[] offsets, CancellationToken token)
    {
        // Decimal accumulation keeps equivalent twip partitions equal (3 * .05
        // and .15), without fitting a geometric tolerance to rendered output.
        // Source coordinates are Int64 twips; the existing 1024-column bound
        // keeps their decimal accumulation in range.
        var boundaries = new SortedSet<decimal> { 0m };
        var sourceBoundaries = new decimal[grids.Length][];
        for (int index = 0; index < grids.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            var positions = new decimal[grids[index].Length + 1];
            positions[0] = (decimal)offsets[index];
            boundaries.Add(positions[0]);
            if (boundaries.Count > MaxInferredGridColumns + 1) throw JoinedGridLimit();
            for (int column = 0; column < grids[index].Length; column++)
            {
                token.ThrowIfCancellationRequested();
                double width = grids[index][column];
                if (width < 0d) throw new InvalidDataException("DOCX joined table grid has a negative column width.");
                decimal step = (decimal)width;
                positions[column + 1] = positions[column] + step;
                boundaries.Add(positions[column + 1]);
                if (boundaries.Count > MaxInferredGridColumns + 1) throw JoinedGridLimit();
            }
            sourceBoundaries[index] = positions;
        }
        decimal[] ordered = boundaries.ToArray();
        var columns = new double[ordered.Length - 1];
        for (int index = 0; index < columns.Length; index++) columns[index] = (double)(ordered[index + 1] - ordered[index]);
        var mappings = new int[grids.Length][];
        for (int index = 0; index < grids.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            mappings[index] = sourceBoundaries[index].Select(position => Array.BinarySearch(ordered, position)).ToArray();
        }
        return (columns, mappings);
    }

    private static int ReadRowGridBefore(XElement? properties)
    {
        int count = ReadNonNegativeIntAttribute(properties?.Element(WordprocessingNamespace + "gridBefore"),
            WordprocessingNamespace + "val") ?? 0;
        if (count > MaxInferredGridColumns) throw JoinedGridLimit();
        return count;
    }

    private static OoxPdfLimitExceededException JoinedGridLimit() =>
        new("DOCX joined table grid exceeds the maximum supported column count of " + MaxInferredGridColumns + ".");

    private static DocxTableLook ReadRowTableLook(XElement row, XElement? tableProperties)
    {
        var exceptions = row.Element(WordprocessingNamespace + "tblPrEx");
        return ReadTableLook(exceptions?.Element(WordprocessingNamespace + "tblLook") is not null
            ? exceptions : tableProperties);
    }
}
