using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private static bool CanPlaceHeaderPageFrame(DocxStaticStoryLayoutResult flow, PdfRectangle frame,
        DocxSelectedStaticDrawings? selected, DocxLayoutPage page, DocxPageNumber pageNumber, int pageCount,
        IDocxTextMeasurer? textMeasurer, double defaultTabStopPoints, IDocxTextMeasurer? unscaledTextMeasurer,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token)
    {
        if (frame.Y < page.Height - page.MarginTop || flow.InlineImages.Count != 0 || flow.InlineTextBoxes.Count != 0)
            return false;
        // The remaining story keeps its normal widths. Admission only uses a
        // clear side slot, so a collision never asks this path to rewrap it.
        foreach (var line in flow.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (line.ParagraphShadingFrame is not null || line.SourceParagraph is not { } paragraph ||
                !DocxPlainBodyFrame.HasPlainTextContent(paragraph) || !SideClear(line.X, line.Width))
                return false;
        }
        foreach (var row in flow.TableRows)
        {
            token.ThrowIfCancellationRequested();
            if (!SideClear(row.Table.TableX, row.Table.ResolvedTableWidth) ||
                row.Cells.Any(cell => cell.VisualCell.Borders.Count != 0))
                return false;
        }
        if (selected is not { Drawings.Count: > 0 }) return true;
        if (selected.Drawings.Any(drawing => drawing is not
            {
                HasEffectFreeTextBoxFrame: true, HasFixedTextBoxFlowClip: true, Image: null, NeedsSourcePosition: false, Revisions.Count: 0,
                EffectiveHorizontalRelativeFromValue: "margin", EffectiveVerticalRelativeFromValue: "page"
            }))
            return false;
        int placedDrawings = 0;
        foreach (var drawing in CreateStaticFloatingDrawingLayouts(selected,
            DocxStoryId.HeaderOrFooter(true, selected.VariantType), page, pageNumber.Physical - 1, pageCount,
            textMeasurer, defaultTabStopPoints, 1d, token, flow, unscaledTextMeasurer, mathEquations, headerMarginFrame: null))
        {
            if (drawing is not { HorizontalPlacementSource: DocxAnchorPlacementSource.Offset,
                    VerticalPlacementSource: DocxAnchorPlacementSource.Offset, PlacedX: double left, PlacedTop: double top,
                    ExtentWidthPoints: > 0d and double width, ExtentHeightPoints: > 0d and double height,
                    TextBoxLayout: not null } ||
                !SideClear(left, width) && top > frame.Y && top - height < frame.Y + frame.Height)
                return false;
            placedDrawings++;
        }
        return placedDrawings == selected.Drawings.Count;

        bool SideClear(double left, double width) =>
            left + width <= frame.X || left >= frame.X + frame.Width;
    }

    private static DocxStaticStoryLayoutResult WrapPageHeaderRectangle(DocxLayoutPage page,
        DocxSelectedStaticDrawings selected, DocxSelectedStaticStory story, DocxStaticStoryLayoutResult layout, double width, int pageIndex,
        int pageCount, IDocxTextMeasurer? textMeasurer, double defaultTabStopPoints, CancellationToken token)
    {
        if (selected.Drawings is not [var drawing] || layout.StaticWrapLineBoxes is not { } boxes || boxes.Count != layout.TextLines.Count ||
            drawing.TextBoxBackingFill is not { Alpha: 1d } || layout.TextLines.Count == 0 ||
            layout.TextLines.Count != story.BodyElements.Count || layout.InlineImages.Count != 0 ||
            layout.TableRows.Count != 0 || layout.InlineTextBoxes.Count != 0 || layout.DrawingAnchors is { Count: > 0 })
            return layout;

        var rectangle = CreateFloatingDrawingLayout(drawing, page, pageIndex, pageIndex, pageIndex,
            null, null, DocxStoryId.HeaderOrFooter(isHeader: true, selected.VariantType), pageCount, textMeasurer,
            defaultTabStopPoints, 1d, token);
        if (rectangle.PlacedX is not { } placedX || !(placedX >= 0d) || rectangle.PlacedTop is not { } placedTop ||
            rectangle.ExtentWidthPoints is not { } shapeWidth || !(shapeWidth > 0d) ||
            rectangle.ExtentHeightPoints is not { } height ||
            placedTop > page.Height || placedTop - height < 0d || placedX + shapeWidth > page.Width ||
            rectangle.WrapExclusionX is not { } bandX || rectangle.WrapExclusionTop is not { } bandTop ||
            rectangle.WrapExclusionHeight is not > 0d || rectangle.WrapExclusionWidth is not > 0d)
            return layout;

        double left = page.MarginLeft, right = left + width;
        double bandBottom = bandTop - rectangle.WrapExclusionHeight.Value;
        double bandRight = bandX + rectangle.WrapExclusionWidth.Value;
        double shapeBottom = placedTop - height;
        // An opaque shape paints after text. Its exclusion must cover every painted edge.
        if (bandX > placedX || bandRight < placedX + shapeWidth ||
            bandTop < placedTop || bandBottom > shapeBottom)
            return layout;

        var vertical = new DocxVerticalWrapBand(bandTop, bandBottom);
        IReadOnlyList<DocxSideWrapBand> sideBands = [new(bandTop, bandBottom, bandX, bandRight, DocxSideWrapSide.Both)];
        IReadOnlyList<DocxVerticalWrapBand> verticalBands = [vertical];
        var lines = new DocxTextLineLayout[layout.TextLines.Count];
        double dy = 0d;
        for (int index = 0; index < lines.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            var line = layout.TextLines[index];
            if (line.SourceParagraphIndex != index || line.SourceParagraph is not { Alignment: DocxTextAlignment.Left,
                    Images.Count: 0, InlineTextBoxes.Count: 0, Equations.Count: 0, ListLabel: null } ||
                line.InlineFrame is not null || line.ParagraphShadingFrame is not null || line.X != left ||
                line.Width <= 0d || boxes[index] is not { Height: > 0d, BaselineInset: >= 0d } box ||
                box.BaselineInset > box.Height) return layout;
            double dx = 0d, placedLineTop = line.BaselineY + box.BaselineInset + dy, lineHeight = box.Height;
            if (drawing.WrapKind == DocxFloatingWrapKind.TopAndBottom)
            {
                dy += DocxVerticalWrapBand.ResolveCursor(verticalBands, placedLineTop, lineHeight, token) - placedLineTop;
            }
            else
            {
                var frame = DocxColumnWrapBands.ResolveSideFrame(sideBands, null, left, width, placedLineTop, lineHeight,
                    line.Width, 0, token);
                // A shorter interval needs actual line breaking, not a translated line.
                if (frame.Top != placedLineTop || frame.X + line.Width > right) return layout;
                dx = frame.X - left;
            }
            lines[index] = line.Translate(dx, dy);
            if (line.BaselineY + box.BaselineInset + dy - box.Height < 0d) return layout;
        }
        var wrapped = layout with { TextLines = lines, EndCursorY = layout.EndCursorY + dy, WrappedHeaderRectangle = rectangle };
        double bodyTop = page.Height - page.MarginTop - page.BodyHeaderDisplacement(ResolveStaticHeaderContentBottom(wrapped));
        // Body content can extend into the margins. Only the header consumes this exclusion.
        if (shapeBottom < bodyTop) return layout;
        return wrapped;
    }

    private static DocxFloatingDrawing? GetOpeningStaticWrapPicture(DocxSelectedStaticDrawings selected,
        DocxSelectedStaticStory story, CancellationToken token)
    {
        if (selected.Drawings is not [{
                ParagraphOwner: { } owner,
                EffectiveHorizontalRelativeFromValue: "margin", EffectiveVerticalRelativeFromValue: "paragraph",
                IsLegacyParagraphFrame: false, Image.ContentType: "image/png" or "image/jpeg"
            } drawing] || drawing.WrapKind != DocxFloatingWrapKind.TopAndBottom && drawing.SquareWrapSide != "bothsides" ||
            !IsPlainParagraphWrapPicture(drawing) ||
            story.BodyElements.FirstOrDefault() is not DocxParagraphElement { Paragraph: { } opening } ||
            !opening.DrawingOwners.Contains(owner))
            return null;

        foreach (var block in story.BodyElements)
        {
            token.ThrowIfCancellationRequested();
            if (block is not DocxParagraphElement { Paragraph: { } paragraph } ||
                !DocxPlainBodyFrame.HasPlainTextContent(paragraph)) return null;
        }
        return drawing;
    }

    private static DocxStaticStoryLayoutResult WrapOpeningStaticPicture(DocxLayoutPage page,
        DocxFloatingDrawing drawing, DocxSelectedStaticStory story, DocxStaticStoryLayoutResult layout,
        double x, double width, bool isHeader, DocxPageNumber pageNumber, int pageCount, IDocxTextMeasurer? textMeasurer,
        double defaultTabStopPoints, CancellationToken token)
    {
        if (layout is not { TextLines.Count: > 0, InlineImages.Count: 0, InlineTextBoxes.Count: 0, TableRows.Count: 0,
                DrawingAnchors: { Count: 1 } anchors } ||
            drawing.ParagraphOwner is not { } owner || !anchors.TryGetValue(owner, out var anchor))
            return layout;

        int pageIndex = pageNumber.Physical - 1;
        var source = new DocxLayoutSourceBlockBounds(pageIndex, pageIndex, null, anchor.Top, anchor.Bottom);
        var placed = CreateFloatingDrawingLayout(drawing, page, pageIndex, pageIndex, pageIndex, null, source,
            DocxStoryId.HeaderOrFooter(isHeader, story.VariantType), pageCount, textMeasurer, defaultTabStopPoints, 1d, token);
        if (placed is not { PlacedX: >= 0d and double pictureX, ExtentWidthPoints: > 0d and double w,
                PlacedTop: double top, ExtentHeightPoints: > 0d and double h,
                HorizontalPlacementSource: DocxAnchorPlacementSource.Offset, VerticalPlacementSource: DocxAnchorPlacementSource.Offset,
                WrapExclusionTop: double bandTop, WrapExclusionHeight: > 0d and double bandHeight } ||
            pictureX + w > page.Width || bandTop < top || bandTop > anchor.Top)
            return layout;

        double bandBottom = bandTop - bandHeight;
        if (bandBottom > top - h) return layout;
        if (drawing.WrapKind == DocxFloatingWrapKind.Square)
            return textMeasurer is null || top > page.Height ? layout : WrapStaticPictureSideIntervals(layout, story, placed, x, width,
                pageNumber, pageCount, textMeasurer, defaultTabStopPoints, token);

        double clearance = anchor.Top - bandBottom;
        if (!(clearance > 0d)) return layout;
        if (isHeader)
        {
            double end = layout.EndCursorY - clearance;
            if (anchor.Top > page.Height || end - layout.EndPendingAfterSpacing < page.MarginBottom) return layout;
            var lines = new DocxTextLineLayout[layout.TextLines.Count];
            for (int i = 0; i < lines.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                lines[i] = layout.TextLines[i].Translate(0d, -clearance);
            }
            // The opening picture keeps its anchor at the existing story top.
            return layout with
            {
                TextLines = lines,
                EndCursorY = end,
                DrawingAnchors = ExpandedAnchor(anchor with { Bottom = anchor.Bottom - clearance })
            };
        }

        if (layout.BodyFooterContentTop is not double footerTop ||
            !layout.TextLines.Any(line => line.SingleLineHeight.HasValue))
            return layout;

        double wrappedTop = Math.Max(footerTop, anchor.Top) + clearance;
        if (!(anchor.Top >= 0d && wrappedTop <= page.Height - page.MarginTop)) return layout;
        // A bottom-anchored footer absorbs the new clearance before its text:
        // its paragraph anchor moves up while every text baseline stays put.
        return layout with
        {
            DrawingAnchors = ExpandedAnchor(anchor with { Top = anchor.Top + clearance }),
            EndCursorY = layout.EndCursorY - clearance,
            BodyFooterContentTop = wrappedTop,
            PhysicalFooterFrameTop = wrappedTop
        };

        Dictionary<DocxParagraphDrawingOwner, DocxPlacedDrawingAnchor> ExpandedAnchor(DocxPlacedDrawingAnchor expanded) =>
            new() { [owner] = expanded };
    }

    private static DocxStaticStoryLayoutResult WrapStaticPictureSideIntervals(DocxStaticStoryLayoutResult layout,
        DocxSelectedStaticStory story, DocxFloatingDrawingLayout picture, double x, double width, DocxPageNumber pageNumber,
        int pageCount, IDocxTextMeasurer textMeasurer, double defaultTabStopPoints, CancellationToken token)
    {
        if (layout.StaticWrapLineBoxes is not { } boxes || boxes.Count != layout.TextLines.Count ||
            boxes.Count != story.BodyElements.Count ||
            picture is not { PlacedTop: double top, PlacedX: double pictureX, ExtentHeightPoints: double pictureHeight,
                ExtentWidthPoints: double pictureWidth, WrapExclusionX: double bandLeft,
                WrapExclusionWidth: > 0d and double bandWidth, WrapExclusionTop: double bandTop,
                WrapExclusionHeight: double bandHeight } ||
            bandLeft > pictureX || bandLeft + bandWidth < pictureX + pictureWidth ||
            bandLeft <= x || bandLeft + bandWidth >= x + width || top - pictureHeight < 0d)
            return layout;
        var band = new DocxSideWrapBand(bandTop, bandTop - bandHeight, bandLeft, bandLeft + bandWidth, DocxSideWrapSide.Both);
        IReadOnlyList<DocxSideWrapBand> bands = [band];
        DocxTextLineLayout[]? wrapped = null;
        for (int i = 0; i < boxes.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var old = layout.TextLines[i];
            var box = boxes[i];
            double rowTop = old.BaselineY + box.BaselineInset;
            if (!band.AppliesToLine(rowTop, box.Height, i)) continue;
            if (old.SourceParagraphIndex != i || old.SourceParagraph is not { } paragraph ||
                old.InlineFrame is not null || old.ParagraphShadingFrame is not null || old.DrawingTextPositions.Count != 0 ||
                paragraph.Alignment is not (DocxTextAlignment.Left or DocxTextAlignment.Center or DocxTextAlignment.Right) ||
                !(box.Height > 0d && box.BaselineInset >= 0d && box.BaselineInset <= box.Height))
                return layout;

            var frame = DocxColumnWrapBands.ResolveSideFrame(bands, null, x, width, rowTop, box.Height,
                1d, i, token, continuationMinimumWidth: 1d);
            if (frame.Top != rowTop || frame.FollowingIntervals is not [{ Width: var rightWidth }]) return layout;
            var spans = CreateTextSpans(paragraph.Runs, pageNumber, pageCount);
            var rows = WrapTextLines(spans, frame.Width, frame.Width, GetParagraphFontSize(paragraph), textMeasurer,
                paragraph.EffectiveProperties.TabStops, defaultTabStopPoints, ShouldAllowCharacterLevelWordWrap(paragraph),
                pageNumber, token, sourceParagraph: paragraph, followingIntervalWidths: [rightWidth]);
            using var enumerator = rows.GetEnumerator();
            if (!enumerator.MoveNext()) return layout;
            var row = enumerator.Current;
            // Each measured row owns its baseline and does not change the
            // picture or story height. A paragraph needing additional rows
            // keeps its original paint independently of the rows that fit.
            if (enumerator.MoveNext()) continue;

            var segments = new List<DocxTextSegmentLayout>();
            double start = 0d, end = 0d;
            for (int j = 0; j <= row.FollowingFragments.Count; j++)
            {
                var fragment = j == 0 ? row : row.FollowingFragments[j - 1];
                var (left, available) = frame.GetInterval(j);
                double fragmentWidth = MeasureStaticTextSpans(fragment.Spans, textMeasurer);
                double alignWidth = MeasureStaticTextSpans(SliceTextSpans(fragment.Spans, 0,
                    FindDrawableTextLength(fragment.Spans)), textMeasurer);
                if (alignWidth > available) return layout;
                double fragmentX = GetAlignedStaticLineX(left, available, alignWidth, paragraph.Alignment);
                segments.AddRange(CreateStaticTextSegments(fragment.Spans, fragmentX, textMeasurer));
                if (j == 0) start = fragmentX;
                end = fragmentX + fragmentWidth;
            }
            if (string.Concat(segments.Select(segment => segment.Text)) != old.Text) return layout;
            wrapped ??= layout.TextLines.ToArray();
            wrapped[i] = old with
            {
                X = start, Width = end - start, Segments = segments,
                WrapGapOffsetsX = row.FollowingFragments.Count == 0 ? [] : frame.MeasureGapOffsets(start)
            };
        }
        return wrapped is null ? layout : layout with { TextLines = wrapped };
    }

    private static bool HasCompleteStaticContent(DocxStaticStoryLayoutResult? story,
        IReadOnlyList<DocxBodyElement> source, DocxLayoutPage page, double bottom, double top, CancellationToken token)
    {
        HashSet<DocxEquation>? remaining = null;
        foreach (var paragraph in DocxBlockTraversal.EnumerateBodyParagraphs(source))
        foreach (var equation in paragraph.Equations)
        {
            token.ThrowIfCancellationRequested();
            if (!(remaining ??= new(ReferenceEqualityComparer.Instance)).Add(equation)) return false;
        }
        if (story is null) return remaining is null;
        // Containers supply their existing measured block edges. Margin
        // independence is a body-metrics policy, not a note-placement boundary.
        if (!double.IsFinite(bottom) || !double.IsFinite(top) || bottom < 0d || top > page.Height || bottom > top ||
            story.InlineTextBoxes.Count != 0 ||
            story.InlineImages.Any(image => !DocxPlainBodyFrame.HasCompleteImageFrame(image, page))) return false;
        foreach (var line in story.TextLines)
            if (!Line(line, null)) return false;
        if (story.TableRows.Count != 0 &&
            (!Rows(story.TableRows, null) || !DocxTableCellClipGeometry.HasCompleteMeasuredRows(story.TableRows, token, Line))) return false;
        return remaining is null || remaining.Count == 0;

        bool Line(DocxTextLineLayout line, DocxTableCellClipSnapshot? clip)
        {
            token.ThrowIfCancellationRequested();
            foreach (var segment in line.Segments)
                if (segment.Width != 0d && !DocxTableCellClipGeometry.ContainsSegment(clip, segment)) return false;
            if (!double.IsFinite(line.X) || !double.IsFinite(line.Width) || line.Width < 0d ||
                line.X < 0d || line.X + line.Width > page.Width) return false;
            if (line.Math is null && line.InlineMath.Count == 0) return true;
            if (!DocxInlineLineGeometry.TryGetPreparedMathBounds(line, out double lineBottom, out double lineTop) ||
                lineBottom < 0d || lineTop > page.Height) return false;
            if (line.Math is { } standalone && !Consume(standalone,
                line.X + (line.IsInlineMath ? line.InlineMathOffsetX : 0d), line.MathScale, clip)) return false;
            foreach (var placement in line.InlineMath)
                if (!Consume(placement.Math, line.X + placement.OffsetX, line.MathScale, clip)) return false;
            return true;
        }

        bool Consume(DocxPreparedMathParagraph math, double x, double scale, DocxTableCellClipSnapshot? clip)
        {
            double width = Math.Max(math.Box.Width, math.Box.AdvanceWidth) * scale;
            return double.IsFinite(x) && x >= 0d && double.IsFinite(scale) && scale > 0d &&
                double.IsFinite(width) && width >= 0d && x + width <= page.Width &&
                DocxTableCellClipGeometry.ContainsHorizontalRange(clip, x, width) &&
                remaining?.Remove(math.Equation) == true;
        }

        bool Rows(IReadOnlyList<DocxTableRowLayout> rows, DocxTableCellClipSnapshot? parent)
        {
            foreach (var row in rows)
            {
                token.ThrowIfCancellationRequested();
                if (row.FragmentCount != 1 || row.HeightRuleValue == "exact" ||
                    !double.IsFinite(row.Y) || !double.IsFinite(row.Height) || row.Height <= 0d ||
                    !double.IsFinite(row.Table.TableX) || !double.IsFinite(row.Table.ResolvedTableWidth) ||
                    row.Table.ResolvedTableWidth <= 0d || row.Table.TableX < 0d ||
                    row.Table.TableX + row.Table.ResolvedTableWidth > page.Width ||
                    row.Y < 0d || row.Y + row.Height > page.Height ||
                    !DocxTableCellClipGeometry.ContainsHorizontalRange(parent, row.Table.TableX, row.Table.ResolvedTableWidth) ||
                    !DocxTableCellClipGeometry.ContainsVerticalRange(parent, row.Y, row.Y + row.Height)) return false;
                foreach (var cell in row.Cells)
                {
                    token.ThrowIfCancellationRequested();
                    if (cell.VisualOwnership != DocxTableCellVisualOwnership.OwnCell || cell.InlineTextBoxes.Count != 0) return false;
                    var clip = DocxTableCellClipGeometry.Resolve(row, cell, parent);
                    foreach (var image in cell.InlineImages)
                        if (!DocxPlainBodyFrame.HasCompleteImageFrame(image, page) ||
                            !DocxTableCellClipGeometry.ContainsHorizontalRange(clip, image.X, image.Width) ||
                            !DocxTableCellClipGeometry.ContainsVerticalRange(clip, image.Y, image.Y + image.Height)) return false;
                    if (!Rows(cell.NestedRows, clip)) return false;
                }
            }
            return true;
        }
    }

    private sealed record DocxPositionedStaticStory(
        DocxStaticStoryLayoutResult Layout, DocxColumnWrapBands?[] Bands, IReadOnlyList<PdfRectangle> TableBounds);

    private static bool HasPositionedStaticTables(IReadOnlyList<DocxBodyElement> elements) =>
        elements.Any(element => element is DocxTableElement { Table.PagePosition: not null });

    private static DocxPositionedStaticStory? MeasurePositionedStaticStory(
        DocxLayoutPage page, bool header, DocxPageNumber number, int pageCount, IDocxTextMeasurer measurer,
        IDocxStaticTextMetricsProvider staticMetrics, double tabStop, IDocxTextMeasurer? unscaledMeasurer,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token,
        IReadOnlyList<PdfRectangle>? otherStoryTables)
    {
        string variant = GetStaticStoryVariant(page.PageSettings, number, page.SectionFirstPageNumber);
        var story = SelectStaticHeaderFooter(page.PageSettings, header, variant);
        if ((!header && page.HasFixedBottomMargin) || !HasPositionedStaticTables(story.BodyElements) ||
            SelectStaticHeaderFooterDrawings(page.PageSettings, header, variant).Drawings.Count != 0 ||
            (DocxFieldText.GetDependencies(story.BodyElements, token) & DocxCounterDependencies.PageCount) != 0)
            return null;

        var placements = new Dictionary<int, (DocxTableLayoutFrame Frame, double Top)>();
        var tableBounds = new List<PdfRectangle>();
        var bands = new DocxColumnWrapBands?[page.ColumnFrames.Count];
        double bodyTop = page.Height - page.MarginTop;
        double exclusionEdge = header ? double.NegativeInfinity : double.PositiveInfinity;
        // Column geometry can round at an authored twip boundary.
        const double twip = 1d / 20d;
        for (int index = 0; index < story.BodyElements.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            switch (story.BodyElements[index])
            {
                case DocxParagraphElement { Paragraph: { StaticPageFrame: null, Images.Count: 0,
                        InlineTextBoxes.Count: 0, DrawingOwners.Count: 0 } }:
                    continue;
                case DocxTableElement { Table: { PagePosition: { } position } table }:
                {
                    if ((position.VerticalFromMargin && page.HasFixedTopMargin) ||
                        MeasurePageTable(table, placements.Count, index, page.Width, page.Height, measurer,
                            tabStop, number, pageCount, mathEquations, token, page.MarginTop) is not { } measured)
                        return null;

                    var (frame, bounds) = measured;
                    // The authored grid controls which columns the table wraps.
                    // Paint may inset its outer edge when it owns a border.
                    double left = position.X - position.LeftClearance;
                    double right = position.X + bounds.Width + position.RightClearance;
                    double top = bounds.Y + bounds.Height;
                    if (top > page.Height || tableBounds.Any(prior => Intersects(prior, bounds)) ||
                        otherStoryTables?.Any(prior => Intersects(prior, bounds)) == true) return null;
                    tableBounds.Add(bounds);
                    double clearTop = top + position.TopClearance;
                    double clearBottom = bounds.Y - position.BottomClearance;
                    exclusionEdge = header ? Math.Max(exclusionEdge, clearTop) : Math.Min(exclusionEdge, clearBottom);

                    double bandTop = Math.Min(bodyTop, clearTop);
                    double bandBottom = Math.Max(page.MarginBottom, clearBottom);
                    if (bandTop > bandBottom)
                        for (int columnIndex = 0; columnIndex < bands.Length; columnIndex++)
                        {
                            token.ThrowIfCancellationRequested();
                            var column = page.ColumnFrames[columnIndex];
                            double columnRight = column.X + column.Width;
                            if (left >= columnRight - twip || right <= column.X + twip) continue;
                            if (left > column.X + twip || right < columnRight - twip) return null;
                            var columnBands = bands[columnIndex] ??= new();
                            (columnBands.Vertical ??= []).Add(new(bandTop, bandBottom));
                        }

                    placements.Add(index, (frame, top));
                    break;
                }
                default:
                    return null;
            }
        }

        foreach (var column in bands)
            if (column?.Vertical is { } vertical) DocxVerticalWrapBand.SortAndMerge(vertical, token);

        double width = Math.Max(1d, page.Width - page.MarginLeft - page.MarginRight);
        double start = header ? page.Height - ResolveHeaderDistance(page) : ResolveFooterDistance(page);
        var lineMetrics = (unscaledMeasurer as IDocxLineMetricsProvider) ?? (measurer as IDocxLineMetricsProvider);
        var layout = CreatePageStaticStoryLayout(page, story, page.MarginLeft, width, start, header, number, pageCount,
            measurer, staticMetrics, tabStop, 1d, lineMetrics, token, mathEquations, unscaledMeasurer, placements);
        double flowEdge = header ? ResolveStaticHeaderContentBottom(layout) : ResolveStaticFooterContentTop(layout, lineMetrics);
        if ((header ? exclusionEdge > flowEdge : exclusionEdge < flowEdge) &&
            layout.TextLines.Any(DocxInlineLineGeometry.HasTextOrMath))
            return null;

        if (!header)
            layout = layout with { BodyFooterContentTop = FoldSharedFooterBand(bands, page.MarginBottom, flowEdge, token) };
        return new(layout, bands, tableBounds);

        static bool Intersects(PdfRectangle first, PdfRectangle second) =>
            first.X < second.X + second.Width && second.X < first.X + first.Width &&
            first.Y < second.Y + second.Height && second.Y < first.Y + first.Height;
    }

    private static double FoldSharedFooterBand(DocxColumnWrapBands?[] bands, double marginBottom,
        double ordinaryTop, CancellationToken token)
    {
        double bodyBottom = Math.Max(marginBottom, ordinaryTop);
        if (bands.FirstOrDefault()?.Vertical is not { Count: > 0 } first) return ordinaryTop;
        DocxVerticalWrapBand edge = first[^1];
        if (edge.Bottom > bodyBottom || edge.Top <= bodyBottom ||
            bands.Any(column => column?.Vertical is not { Count: > 0 } vertical || vertical[^1] != edge))
            return ordinaryTop;

        // A connected exclusion shared by every column is an ordinary lower
        // edge. It also bounds columns that open later on this same sheet.
        for (int i = 0; i < bands.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            var vertical = bands[i]!.Vertical!;
            vertical.RemoveAt(vertical.Count - 1);
            if (vertical.Count == 0) bands[i] = null;
        }
        return edge.Top;
    }

    private static DocxColumnWrapBands?[]? MergeStaticTableBands(DocxColumnWrapBands?[]? header,
        DocxColumnWrapBands?[]? footer, CancellationToken token)
    {
        if (header is null || footer is null) return header ?? footer;
        var bands = new DocxColumnWrapBands?[header.Length];
        for (int i = 0; i < bands.Length; i++)
        {
            token.ThrowIfCancellationRequested();
            if (header[i]?.Vertical is not { } upper || footer[i]?.Vertical is not { } lower)
            {
                bands[i] = header[i] ?? footer[i];
                continue;
            }

            List<DocxVerticalWrapBand> vertical = [.. upper, .. lower];
            DocxVerticalWrapBand.SortAndMerge(vertical, token);
            bands[i] = new() { Vertical = vertical };
        }
        return bands;
    }

    private static DocxStaticStoryLayoutResult CreatePageStaticStoryLayout(
        DocxLayoutPage page, DocxSelectedStaticStory story, double x, double width, double startY,
        bool isHeader, DocxPageNumber pageNumber, int pageCount, IDocxTextMeasurer? textMeasurer,
        IDocxStaticTextMetricsProvider? staticMetrics, double defaultTabStopPoints, double scale,
        IDocxLineMetricsProvider? unscaledLineMetrics, CancellationToken token,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations,
        IDocxTextMeasurer? unscaledTextMeasurer,
        IReadOnlyDictionary<int, (DocxTableLayoutFrame Frame, double Top)>? positionedTables = null,
        bool allowClearBodyFooterFramePaint = false)
    {
        bool canMap = staticMetrics is not null && scale is > 0d and < 1d && double.IsFinite(width / scale) &&
            unscaledTextMeasurer is IDocxStaticTextMetricsProvider &&
            // Each story owns its measured frame. A counterpart's fallback
            // cannot revoke physical placement of otherwise supported content;
            // floating drawings already own independent page/margin frames.
            // Body content and columns do not change the page-wide static frame.
            CanUseStaticStoryFrame(story, width / scale, mathEquations, token);
        var selected = (isHeader || scale == 1d) && story.VariantType is { } variant
            ? SelectStaticHeaderFooterDrawings(page.PageSettings, isHeader, variant) : null;
        bool unobstructedHeader = isHeader && selected is { Drawings.Count: 0 };
        if (!canMap)
        {
            bool measureWrap = isHeader && scale == 1d && staticMetrics is not null &&
                selected?.Drawings is [{ IsPageHeaderWrapRectangle: true }];
            var picture = scale == 1d && staticMetrics is not null && selected is not null
                ? GetOpeningStaticWrapPicture(selected, story, token) : null;
            bool measureHeaderFrame = isHeader && scale == 1d && staticMetrics is not null &&
                !measureWrap && picture is null &&
                story.BodyElements.FirstOrDefault() is DocxParagraphElement { Paragraph: { } opening } &&
                opening is { StaticPageFrame.WrapKind: DocxFloatingWrapKind.Square, Shading: null,
                    DrawingOwners.Count: 0, Hyperlinks.Count: 0, BookmarkAnchors.Count: 0, CommentRanges.Count: 0 } &&
                DocxPlainBodyFrame.HasPlainTextContent(opening);
            var layout = Measure(measureHeaderFrame);
            if (layout.DetachedHeaderFrame is { } detached)
            {
                layout = CanPlaceHeaderPageFrame(layout, detached.Viewport, selected, page, pageNumber, pageCount,
                    textMeasurer, defaultTabStopPoints, unscaledTextMeasurer, mathEquations, token)
                    ? layout with { TextLines = [detached.Line, .. layout.TextLines], DetachedHeaderFrame = null }
                    : Measure(false);
            }
            if (measureWrap)
                return WrapPageHeaderRectangle(page, selected!, story, layout, width, pageNumber.Physical - 1, pageCount,
                    textMeasurer, defaultTabStopPoints, token);
            if (!isHeader && scale == 1d && CanUseStaticStoryFrame(story, width, mathEquations, token))
            {
                double top = ResolveStaticFooterContentTop(layout, unscaledLineMetrics);
                layout = layout with
                {
                    BodyFooterContentTop = top,
                    PhysicalFooterFrameTop = double.IsFinite(top) ? top : null
                };
                if (positionedTables is null)
                    layout = PlaceFooterTableDrawingFrames(layout, page.MarginBottom, token);
            }
            return picture is null ? layout : WrapOpeningStaticPicture(page, picture, story, layout, x, width,
                isHeader, pageNumber, pageCount, textMeasurer, defaultTabStopPoints, token);

            DocxStaticStoryLayoutResult Measure(bool detachHeaderFrame) =>
                CreateStaticStoryLayout(story, x, width, startY, isHeader, pageNumber, pageCount,
                    textMeasurer, staticMetrics, defaultTabStopPoints, scale, unscaledLineMetrics, token, mathEquations,
                    measureWrap || picture?.WrapKind == DocxFloatingWrapKind.Square,
                    unobstructedHeader, tabbedPicturePaperRight: scale == 1d && unobstructedHeader && x >= 0d ? page.Width : null,
                    unscaledStaticPage: scale == 1d && (!isHeader || detachHeaderFrame) ? page : null,
                    positionedTables: positionedTables, allowClearBodyFooterFramePaint: allowClearBodyFooterFramePaint);
        }

        // Lay out one source block using the existing natural metrics. Mapping
        // its complete frame keeps the first inset, pitches and footer anchor
        // in the same coordinate system, including prepared mathematical boxes.
        var source = CreateStaticStoryLayout(story, x, width / scale, startY, isHeader, pageNumber, pageCount,
            unscaledTextMeasurer!, (IDocxStaticTextMetricsProvider)unscaledTextMeasurer!,
            defaultTabStopPoints, 1d, unscaledLineMetrics, token, mathEquations, allowHeaderMarginTab: unobstructedHeader,
            allowCenteredFooterTopBorder: false);
        if (!HasVisibleStaticContent(source)) { return source with { DrawingAnchorsUseDesignY = true }; }
        double center = page.Height / 2d;
        double frameAnchor = isHeader ? page.Height - page.MarginTop : page.MarginBottom;
        DocxTextLineLayout MapLine(DocxTextLineLayout line)
        {
            token.ThrowIfCancellationRequested();
            return line with
            {
                X = x + (line.X - x) * scale,
                BaselineY = center + (line.BaselineY - center) * scale,
                Width = line.Width * scale,
                FrameOriginOffsetX = line.FrameOriginOffsetX * scale,
                ParagraphShadingFrame = line.ParagraphShadingFrame?.Scale(scale),
                Segments = line.Segments.Select(segment =>
                {
                    token.ThrowIfCancellationRequested();
                    return segment with { X = x + (segment.X - x) * scale, Width = segment.Width * scale,
                        DottedTabLeader = segment.DottedTabLeader?.Scale(scale) };
                }).ToArray(),
                LineHeight = line.LineHeight * scale,
                AppliedBeforeSpacing = line.AppliedBeforeSpacing * scale,
                PendingAfterSpacing = line.PendingAfterSpacing * scale,
                ParagraphBeforeSpacing = line.ParagraphBeforeSpacing * scale,
                ParagraphAfterSpacing = line.ParagraphAfterSpacing * scale,
                MathScale = line.MathScale * scale,
                InlineMath = line.InlineMath.Select(placement =>
                {
                    token.ThrowIfCancellationRequested();
                    return placement with { OffsetX = placement.OffsetX * scale };
                }).ToArray(),
                InlineFrame = line.InlineFrame is { } frame ? frame.Scale(scale) : null,
                OccupiedLineBox = line.OccupiedLineBox is { } occupied
                    ? new(occupied.Height * scale, occupied.BaselineInset * scale) : null,
                InlineObjectEndOffsetX = line.InlineObjectEndOffsetX * scale,
                DrawingTextPositions = line.DrawingTextPositions.Count == 0 ? [] : line.DrawingTextPositions.Select(position =>
                {
                    token.ThrowIfCancellationRequested();
                    return position with { OffsetX = position.OffsetX * scale, BaselineInset = position.BaselineInset * scale };
                }).ToArray(),
                InlineSourceExtents = line.InlineSourceExtents.Select(extent =>
                {
                    token.ThrowIfCancellationRequested();
                    return extent.Scale(scale);
                }).ToArray(),
                StaticStoryUsesPhysicalY = true
            };
        }
        DocxInlineImageLayout MapImage(DocxInlineImageLayout image)
        {
            token.ThrowIfCancellationRequested();
            return image with
            {
                X = x + (image.X - x) * scale, Y = center + (image.Y - center) * scale,
                Width = image.Width * scale, Height = image.Height * scale, StaticStoryUsesPhysicalY = true,
                ParagraphShadingFrame = image.ParagraphShadingFrame?.Scale(scale),
                ClipBounds = image.ClipBounds is { } clip ? clip with
                {
                    X = x + (clip.X - x) * scale, Y = center + (clip.Y - center) * scale,
                    Width = clip.Width * scale, Height = clip.Height * scale
                } : null,
                LineFrame = image.LineFrame is { } frame ? new(center + (frame.Bottom - center) * scale, frame.Height * scale) { ImageGrowth = frame.ImageGrowth * scale } : null
            };
        }
        var mappedTables = new Dictionary<DocxTableLayoutContext, DocxTableLayoutContext>(ReferenceEqualityComparer.Instance);
        DocxTableRowLayout MapRow(DocxTableRowLayout row)
        {
            token.ThrowIfCancellationRequested();
            if (!mappedTables.TryGetValue(row.Table, out var table))
            {
                table = row.Table with
                {
                    TableX = x + (row.Table.TableX - x) * scale,
                    GridColumnsWidthSum = row.Table.GridColumnsWidthSum * scale,
                    ResolvedTableWidth = row.Table.ResolvedTableWidth * scale,
                    ResolvedColumnWidths = row.Table.ResolvedColumnWidths.Select(value => value * scale).ToArray(),
                    AlignedMinimumRowBottomMargins = row.Table.AlignedMinimumRowBottomMargins.Select(value => value * scale).ToArray()
                };
                mappedTables.Add(row.Table, table);
            }
            return row with
            {
                Y = center + (row.Y - center) * scale, Height = row.Height * scale,
                FullRowHeight = row.FullRowHeight * scale, FragmentOffsetFromRowTop = row.FragmentOffsetFromRowTop * scale,
                StaticStoryUsesPhysicalY = true, ReviewBorderPrintScale = scale,
                Table = table,
                Cells = row.Cells.Select(cell =>
                {
                    token.ThrowIfCancellationRequested();
                    return cell with
                    {
                        X = x + (cell.X - x) * scale, Y = center + (cell.Y - center) * scale,
                        Width = cell.Width * scale, Height = cell.Height * scale,
                        ContentPaddingLeft = cell.ContentPaddingLeft * scale, ContentPaddingRight = cell.ContentPaddingRight * scale,
                        ContentPaddingTop = cell.ContentPaddingTop * scale, ContentPaddingBottom = cell.ContentPaddingBottom * scale,
                        HiddenMarkBookmarks = cell.HiddenMarkBookmarks?.Scale(scale),
                        TextLines = cell.TextLines.Select(MapLine).ToArray(), InlineImages = cell.InlineImages.Select(MapImage).ToArray(),
                        DrawingAnchors = cell.DrawingAnchors.Count == 0 ? cell.DrawingAnchors : cell.DrawingAnchors.Select(anchor => anchor with
                        {
                            Top = center + (anchor.Top - center) * scale,
                            Bottom = center + (anchor.Bottom - center) * scale
                        }).ToArray(),
                        NestedTableRows = cell.NestedRows.Select(MapRow).ToArray(),
                        InlineTextBoxes = cell.InlineTextBoxes.Select(MapBox).ToArray()
                    };
                }).ToArray()
            };
        }
        DocxInlineTextBoxLayout MapBox(DocxInlineTextBoxLayout box)
        {
            token.ThrowIfCancellationRequested();
            return box with
            {
                BoxX = x + (box.BoxX - x) * scale,
                BoxTop = center + (box.BoxTop - center) * scale,
                BoxWidth = box.BoxWidth * scale, BoxHeight = box.BoxHeight * scale,
                PrintScale = box.PrintScale * scale, StaticStoryUsesPhysicalY = true,
                TextLines = box.TextLines.Select(MapLine).ToArray(),
                InlineImages = box.InlineImages.Select(MapImage).ToArray(),
                TableRows = box.TableRows.Select(MapRow).ToArray()
            };
        }
        double footerTop = isHeader ? double.NegativeInfinity :
            ResolveStaticFooterContentTop(source, unscaledLineMetrics);
        var mapped = source with
        {
            TextLines = source.TextLines.Select(MapLine).ToArray(),
            InlineImages = source.InlineImages.Select(MapImage).ToArray(),
            TableRows = source.TableRows.Select(MapRow).ToArray(),
            InlineTextBoxes = source.InlineTextBoxes.Select(MapBox).ToArray(),
            EndCursorY = frameAnchor + (source.EndCursorY - frameAnchor) * scale,
            EndPendingAfterSpacing = source.EndPendingAfterSpacing * scale,
            BodyFooterContentTop = isHeader ? null : frameAnchor + (footerTop - frameAnchor) * scale,
            PhysicalFooterFrameTop = double.IsFinite(footerTop) ? center + (footerTop - center) * scale : null,
            PhysicalHeaderFrameBottom = isHeader
                ? center + (source.EndCursorY - source.EndPendingAfterSpacing - center) * scale : null,
            DrawingAnchorsUseDesignY = true
        };
        return isHeader ? mapped : PlaceFooterTableDrawingFrames(mapped,
            center + (page.MarginBottom - center) * scale, token);
    }

    // A complete source frame can enter its drawing viewport without preceding
    // its measured paragraph start. Any tail that cannot fit keeps its clip.
    // Independent wrapped/primary-line Word controls qualify these two bounds;
    // explicit breaks and unknown owners retain their existing placement.
    private static DocxStaticStoryLayoutResult PlaceFooterTableDrawingFrames(
        DocxStaticStoryLayoutResult layout, double bottom, CancellationToken token)
    {
        if (!double.IsFinite(bottom) || !layout.TableRows.Any(row => row.Cells.Any(cell =>
            cell.InlineTextBoxes.Any(box => box.BoxTop - box.BoxHeight < bottom)))) return layout;
        return layout with
        {
            TableRows = layout.TableRows.Select(row =>
            {
                token.ThrowIfCancellationRequested();
                return row with { Cells = row.Cells.Select(cell =>
                {
                    token.ThrowIfCancellationRequested();
                    if (!cell.InlineTextBoxes.Any(box => box.BoxTop - box.BoxHeight < bottom)) return cell;
                    var starts = new Dictionary<int, (DocxParagraph Paragraph, double Top)>();
                    foreach (var line in cell.TextLines)
                    {
                        token.ThrowIfCancellationRequested();
                        if (line.SourceParagraphIndex is not { } index || line.SourceLineIndex != 0 ||
                            line.SourceParagraph is not { InlineContent: { } items } paragraph ||
                            line.InlineFrame is not { } frame || items.Any(item => item is DocxInlineBreak)) continue;
                        double top = line.BaselineY + frame.BaselineInset;
                        if (!starts.TryAdd(index, (paragraph, top))) starts[index] = (paragraph, double.NaN);
                    }
                    return cell with { InlineTextBoxes = cell.InlineTextBoxes.Select(box =>
                    {
                        token.ThrowIfCancellationRequested();
                        if (box.BoxTop - box.BoxHeight >= bottom) return box;
                        if (box.SourceParagraphIndex is { } index && starts.TryGetValue(index, out var start) &&
                            double.IsFinite(start.Top) && start.Top >= box.BoxTop &&
                            start.Paragraph.InlineTextBoxes.Any(source => ReferenceEquals(source, box.TextBox)))
                        {
                            double admittedTop = Math.Min(start.Top, bottom + box.BoxHeight);
                            box = ShiftInlineTextBox(box, admittedTop - box.BoxTop, 0d);
                        }
                        return box with { OutlineViewportBottom = bottom };
                    }).ToArray() };
                }).ToArray() };
            }).ToArray()
        };
    }

    private static bool CanUseStaticStoryFrame(DocxSelectedStaticStory story, double width,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token)
        => CanUseStaticBodyFrame(story.BodyElements, width, mathEquations, token);

    private static bool CanUseStaticBodyFrame(IReadOnlyList<DocxBodyElement> elements, double width,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token)
    {
        foreach (var element in elements)
        {
            token.ThrowIfCancellationRequested();
            if (element is DocxParagraphElement direct &&
                DocxInlineContent.HasSupportedParagraphRevisionOwners(direct.Paragraph, token, direct.Revisions))
            {
                if (!CanUseStaticParagraphFrame(direct.Paragraph, width, mathEquations, token)) return false;
            }
            else if (element is DocxTableElement table)
            {
                if (!CanUseStaticTableFrame(table.Table, width, mathEquations, token)) return false;
            }
            else { return false; }
        }
        return true;
    }

    private static bool CanUseStaticTableFrame(DocxTable table, double width,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token)
    {
        if (table.Revisions.Count != 0) return false;
        foreach (var row in table.Rows)
        {
            token.ThrowIfCancellationRequested();
            if (!DocxMathParagraphPolicy.IsSupportedSimpleRow(row)) return false;
            foreach (var cell in row.Cells)
            {
                token.ThrowIfCancellationRequested();
                if (!DocxMathParagraphPolicy.IsSupportedCellProperties(cell)) return false;
                foreach (var child in DocxTableCellContent.GetBodyElements(cell))
                {
                    token.ThrowIfCancellationRequested();
                    if (child is DocxParagraphElement paragraph)
                    {
                        if (!CanUseStaticParagraphFrame(paragraph.Paragraph, width, mathEquations, token)) return false;
                    }
                    else if (child is DocxTableElement nested)
                    {
                        if (!CanUseStaticTableFrame(nested.Table, width, mathEquations, token)) return false;
                    }
                    else return false;
                }
            }
        }
        return true;
    }

    private static bool CanUseStaticParagraphFrame(DocxParagraph paragraph, double width,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        foreach (var box in paragraph.InlineTextBoxes)
        {
            token.ThrowIfCancellationRequested();
            if (!TryReadInlineBoxExtent(box, out double boxWidth, out _) ||
                boxWidth > width || !HasUsableInlineBoxContentWidth(box, boxWidth)) return false;
        }
        // Legacy box-only models may lack a parsed ordered view. Mixed parsed
        // paragraphs use the same source ownership as body and cell containers.
        if (paragraph.InlineTextBoxes.Count != 0 && paragraph.Equations.Count == 0 &&
            paragraph.Images.Count == 0 && paragraph.ListLabel is null &&
            paragraph.Runs.All(run => run.EffectiveProperties.Hidden || run.Text.Length == 0))
            return DocxInlineContent.HasSupportedSourceMetadata(paragraph, token: token);
        if (paragraph.Equations.Count != 0)
            return (TryGetStandaloneMath(paragraph, width, 1d, mathEquations, out _) ||
                mathEquations is not null && paragraph.InlineContent is not null &&
                DocxMathParagraphPolicy.GetPreparationEquations(paragraph, hasPageInputs: true, token).Count != 0 &&
                // Unavailable math keeps its diagnosed fallback; the remaining
                // ordered source items still own a static frame.
                paragraph.Equations.All(equation => !mathEquations.TryGetValue(equation, out var math) || math.Box.AdvanceWidth <= width) &&
                paragraph.Images.All(image => image.WidthPoints <= width));
        // The uniform print map scales both the rotated rectangle and its
        // line clip. A resolved right-angle picture can use the same map.
        return DocxMathParagraphPolicy.HasSupportedOrderedAlignment(paragraph) &&
            paragraph.Images.All(image => image.SourceRunIndex >= 0 &&
                (image.RotationDegrees == 0d ||
                    image.RotationDegrees % 90d == 0d && image.PictureFrame is { IsUsable: true }) &&
                double.IsFinite(image.WidthPoints) && double.IsFinite(image.HeightPoints) &&
                image.WidthPoints > 0d && image.HeightPoints > 0d && image.WidthPoints <= width) &&
            // A finite fixed line box retains its declared advance in the same
            // static frame as automatic/minimum flow, including boxed children.
            (paragraph.InlineTextBoxes.Count == 0 ?
                DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph) || DocxPlainBodyFrame.HasFixedLineFlow(paragraph) :
                paragraph.ListLabel is null && DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph)) &&
            // Static placement resolves page inputs; boxed ordered content
            // separately verifies its actual counter dependencies at measurement.
            DocxInlineContent.HasSupportedSourceOwner(paragraph, hasPageInputs: true, token: token);
    }

    // The box owns a resolved frame even when its child story needs the existing
    // legacy fallback. Child-content support must not veto its prepared siblings.
    // Callers validate revision/source ownership independently of this geometry.
    private static bool HasUsableInlineBoxContentWidth(DocxInlineTextBox box, double width)
    {
        var (left, _, right, _) = ResolveTextBoxContentInsets(box);
        return width - left - right > 0d;
    }
}
