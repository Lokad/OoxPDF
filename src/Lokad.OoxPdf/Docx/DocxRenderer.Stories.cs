using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private readonly record struct PlacedNoteTableFrame(IReadOnlyList<DocxLayoutItem> Items, PdfRectangle Clip);
    private readonly record struct PlacedStoryPaintFrame(FloatingTextBoxEmissionMap? Map, PdfRectangle Clip, PdfRectangle TableClip);

    private static bool IsNormalNoteStory(DocxRelatedStory story) =>
        story.IsNormalStoryType && story.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote;

    private static PdfRectangle ResolvePlacedStoryDesignClip(DocxPlacedRelatedStoryLayout story) =>
        new(story.X, story.TopY - story.Height, story.Width, story.Height);

    private static PlacedStoryPaintFrame ResolvePlacedStoryPaintFrame(
        DocxPlacedRelatedStoryLayout story, DocxMarkupContext context, double pageHeight)
    {
        FloatingTextBoxEmissionMap? map = null;
        bool note = story.StoryLayout.Story.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote;
        PdfRectangle clip;
        if (note && FloatingTextBoxEmissionMap.TryCreate(context, pageHeight, out var mapping))
        {
            map = mapping;
            var (x, y, width, height) = mapping.MapRectangle(story.X, story.TopY, story.Width, story.Height);
            clip = new PdfRectangle(x, y, width, height);
        }
        else clip = ResolvePlacedStoryDesignClip(story);

        // Flow admission bounds the selected text/image slice. Table cells own
        // their content clips; an unfragmented row can extend into the margin,
        // where Office clips it at the paper edge instead of the body bottom.
        // Keep the horizontal/top story frame and every cell/ancestor clip.
        PdfRectangle tableClip = note && story.StoryLayout.Story.IsNormalStoryType
            ? new PdfRectangle(clip.X, 0d, clip.Width, Math.Clamp(clip.Y + clip.Height, 0d, pageHeight))
            : clip;
        return new(map, clip, tableClip);
    }

    // Complete fitting note tables share their story's design-to-print map.
    // Unfit, exact, fragmented or unresolved owners keep their staged paint path.
    // Drawing links consume this same row instead of reconstructing its frame.
    private static DocxTableRowLayout ResolvePlacedStoryTablePaintFrame(
        DocxPlacedRelatedStoryLayout story, DocxTableRowLayout row,
        FloatingTextBoxEmissionMap? map, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (map is not { } mapping || !story.StoryLayout.Story.IsNormalStoryType)
            return row;
        var bounds = ResolvePlacedStoryDesignClip(story);
        return Fits(row, bounds) ? mapping.PrecompensateRow(row) : row;

        bool Fits(DocxTableRowLayout current, PdfRectangle parent)
        {
            token.ThrowIfCancellationRequested();
            const double roundoff = .000001d;
            if (current.FragmentCount != 1 || current.Cells.Count == 0 ||
                !DocxLayoutEngine.HasAutomaticTableRowHeight(current.DeclaredHeightPoints, current.HeightRuleValue) &&
                !DocxLayoutEngine.HasMinimumTableRowHeight(current.DeclaredHeightPoints, current.HeightRuleValue) ||
                !Contains(parent, parent.X, current.Y, parent.Width, current.Height) ||
                current.Y < -roundoff || current.Y + current.Height > mapping.PageHeight + roundoff ||
                mapping.MapEmissionY(current.Y) < -roundoff ||
                mapping.MapEmissionY(current.Y + current.Height) > mapping.PageHeight + roundoff) return false;
            foreach (var cell in current.Cells)
            {
                token.ThrowIfCancellationRequested();
                if (cell.VisualOwnership != DocxTableCellVisualOwnership.OwnCell ||
                    !DocxMathParagraphPolicy.IsSupportedCellProperties(cell.VisualCell) ||
                    !Contains(parent, cell.X, cell.Y, cell.Width, cell.Height)) return false;
                var cellBounds = new PdfRectangle(cell.X, cell.Y, cell.Width, cell.Height);
                foreach (var child in cell.NestedRows)
                    if (!Fits(child, cellBounds)) return false;
            }
            return true;
        }

        static bool Contains(PdfRectangle frame, double x, double y, double width, double height)
        {
            const double roundoff = .000001d;
            return double.IsFinite(frame.X) && double.IsFinite(frame.Y) &&
                double.IsFinite(frame.Width) && double.IsFinite(frame.Height) && frame.Width > 0d && frame.Height > 0d &&
                double.IsFinite(x) && double.IsFinite(y) && double.IsFinite(width) && double.IsFinite(height) &&
                width > 0d && height > 0d && x >= frame.X - roundoff && y >= frame.Y - roundoff &&
                x + width <= frame.X + frame.Width + roundoff && y + height <= frame.Y + frame.Height + roundoff;
        }
    }

    private static PlacedNoteTableFrame? RenderPlacedRelatedStory(
        DocxPlacedRelatedStoryLayout story,
        PlacedStoryPaintFrame frame,
        PdfGraphicsBuilder graphics,
        List<PdfImageResource> pageImages,
        DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        DocxPageNumber pageNumber,
        int pageCount,
        CancellationToken cancellationToken,
        Dictionary<string, PdfImageXObject?> imageCache,
        ref int imageIndex,
        PictureNavigation navigation)
    {
        // RV06 anchor probe (edge-footanchor-5, Word 16.0): footnote and endnote
        // stories lay out unscaled in design space while emission maps uniformly
        // (WC first baseline 236.62 = affine-mapped design). Other stories keep
        // the body-shift path. Complete fitting table subtrees join this map;
        // their unsupported ownership/overflow cases retain the legacy frame.
        var (storyMap, clip, tableClip) = frame;
        bool normalNote = IsNormalNoteStory(story.StoryLayout.Story);
        var storyNavigation = navigation with
        {
            AllowsRotatedInlineUris = navigation.AllowsRotatedInlineUris && normalNote
        };
        if (story.SeparatorY is { } separatorY)
        {
            graphics.SetFillRgb(0, 0, 0);
            graphics.FillRectangle(
                storyMap?.MapEmissionX(story.X) ?? story.X,
                storyMap?.MapEmissionY(separatorY) ?? separatorY,
                Math.Min(storyMap?.ScaleExtent(story.SeparatorWidth) ?? story.SeparatorWidth,
                    storyMap?.ScaleExtent(story.Width) ?? story.Width),
                storyMap?.ScaleExtent(story.SeparatorThickness) ?? story.SeparatorThickness);
        }

        graphics.SaveState();
        graphics.ClipRectangle(clip.X, clip.Y, clip.Width, clip.Height);

        // The Word edge-endsepheight-text probe retains the separator line box.
        // Paint its text as a mark space at the rule tab in endnote separators.
        bool suppressSeparatorText = story.StoryLayout.Story.Kind == DocxRelatedStoryKind.Endnote && story.StoryLayout.Story.Type == DocxRelatedStoryType.Separator;
        IEnumerable<DocxTextLineLayout> storyTextLines = suppressSeparatorText
            ? story.TextLines.Select(line => RewriteSeparatorTextLineAsMarkSpace(line, story, fontResources))
            : story.TextLines;
        var items = (storyMap is { } map ? storyTextLines.Select(line => map.PrecompensateLine(line, 0d, 0d)) : storyTextLines)
            .Cast<DocxLayoutItem>()
            .Concat(storyMap is { } imageMap ? story.InlineImages.Select(image => imageMap.PrecompensateImage(image, pageNumber.Physical)) : story.InlineImages)
            .Concat(story.TableRows.Select(row => ResolvePlacedStoryTablePaintFrame(story, row, storyMap, cancellationToken)))
            .OrderByDescending(ResolveLayoutItemTop)
            .ToArray();
        RenderParagraphBackgrounds(items, graphics, markupContext, cancellationToken);
        DocxTableRowLayout? nextRowGeometry = null;
        for (int itemIndex = 0; itemIndex < items.Length; itemIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxLayoutItem item = items[itemIndex];
            bool tableViewport = item is DocxTableRowLayout && tableClip != clip;
            if (tableViewport) SetClip(tableClip);
            DocxTableRowLayout? previousRow = itemIndex > 0 ? items[itemIndex - 1] as DocxTableRowLayout : null;
            DocxTableRowLayout? nextRow = itemIndex + 1 < items.Length ? items[itemIndex + 1] as DocxTableRowLayout : null;
            if (diagnosticSink is not null && item is DocxTableRowLayout row &&
                story.StoryLayout.Story.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote &&
                HasClippedNoteTableContent(row, tableClip, ResolveTextEmissionBaselineOffset(markupContext), cancellationToken))
                diagnosticSink(new OoxPdfDiagnostic("DOCX_CLIPPED_NOTE_TABLE_ROW", OoxPdfSeverity.Warning,
                    "A note-table row exceeds its available frame; content is clipped. Row fragmentation for this content is unsupported.",
                    story.StoryLayout.Story.PartName, PageIndex: pageNumber.Physical, Feature: "note table row", Fallback: "Clipped"));
            RenderLayoutItem(item, previousRow, nextRow, ref nextRowGeometry, graphics, pageImages, fontResources, markupContext, diagnosticSink, pageNumber, pageCount, cancellationToken, imageCache, ref imageIndex,
                storyNavigation.ClipTo(tableViewport ? tableClip : clip));
            if (tableViewport) SetClip(clip);
        }

        graphics.RestoreState();

        // Text and images between rows matter to fragment adjacency. Pass the
        // ordered paint list to this page's annotation pass.
        return normalNote && story.TableRows.Count != 0 ? new(items, tableClip) : null;

        void SetClip(PdfRectangle viewport)
        {
            // PDF clips intersect. Restore the surrounding state before
            // selecting another container, preserving sibling paint order.
            graphics.RestoreState();
            graphics.SaveState();
            graphics.ClipRectangle(viewport.X, viewport.Y, viewport.Width, viewport.Height);
        }
    }

    private static bool HasClippedNoteTableContent(DocxTableRowLayout row, PdfRectangle clip,
        double baselineOffset, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        // Authored exact heights and rows with real continuation fragments keep
        // their intentional clipping. The cell iterator excludes text already
        // clipped by a cell/ancestor, including nested exact-height cells.
        if (row.FragmentCount != 1 ||
            !DocxLayoutEngine.HasAutomaticTableRowHeight(row.DeclaredHeightPoints, row.HeightRuleValue)) return false;
        foreach (var (line, _) in DocxTableCellClipGeometry.EnumerateCellLines(row, null, token))
        {
            if (!string.IsNullOrWhiteSpace(line.Text) &&
                DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double bottom, out _) &&
                bottom + baselineOffset < clip.Y - .000001d) return true;
        }
        // Cell pictures paint with the cell's baseline translation. Only a
        // complete source-contained frame demonstrates loss at the note clip;
        // authored cell/ancestor/view clipping retains its existing policy.
        bool HasClippedImages(DocxTableRowLayout current)
        {
            foreach (var cell in current.Cells)
            {
                token.ThrowIfCancellationRequested();
                if (!ShouldRenderTableCellVisualFragment(cell)) continue;
                foreach (var image in cell.InlineImages)
                {
                    token.ThrowIfCancellationRequested();
                    if (image.Image.RotationDegrees == 0d && image.Y - baselineOffset < clip.Y - .000001d) return true;
                }
                foreach (var nested in cell.NestedRows)
                    if (HasClippedImages(nested)) return true;
            }
            return false;
        }
        return HasClippedImages(row) && DocxTableCellClipGeometry.HasCompleteMeasuredRows([row], token);
    }

    // Separator text lines render as a single pilcrow-sized mark space at the rule tab
    // position (Office drops the text but keeps one space); whitespace-only mark lines pass
    // through unchanged. Layout keeps the text lines so placement boxes stay Office-true.
    private static DocxTextLineLayout RewriteSeparatorTextLineAsMarkSpace(DocxTextLineLayout line, DocxPlacedRelatedStoryLayout story, DocxFontResources fontResources)
    {
        if (!line.Text.Any(character => !char.IsWhiteSpace(character)))
        {
            return line;
        }
        double pilcrowSize = line.SourceParagraph?.ParagraphMarkFontSize ?? line.FontSize;
        double markX = story.X + Math.Min(144d, story.Width);
        if (line.Segments.Count == 0)
        {
            return line with { Text = " ", X = markX };
        }
        DocxTextSegmentLayout firstSegment = line.Segments[0];
        double spaceWidth = fontResources.TextMeasurer?.MeasureText(firstSegment.StyleRun, " ", pilcrowSize) ?? firstSegment.Width;
        DocxTextSegmentLayout markSpace = firstSegment with { Text = " ", X = markX, Width = spaceWidth, FontSize = pilcrowSize };
        return line with { Text = " ", Width = spaceWidth, Segments = [markSpace] };
    }

    private static void RenderFloatingDrawings(
        IReadOnlyList<DocxFloatingDrawingLayout> pageDrawings,
        PdfGraphicsBuilder graphics,
        List<PdfImageResource> pageImages,
        DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        DocxPageNumber pageNumber,
        int pageCount,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken,
        Dictionary<string, PdfImageXObject?> imageCache,
        ref int imageIndex,
        PictureNavigation navigation,
        PdfRectangle? storyClip = null,
        FloatingTextBoxEmissionMap? storyMap = null)
    {
        foreach (DocxFloatingDrawingLayout drawing in pageDrawings)
        {
            cancellationToken.ThrowIfCancellationRequested();
            RenderFloatingDrawing(drawing, graphics, pageImages, fontResources, markupContext, pageNumber, pageCount,
                diagnosticSink, cancellationToken, imageCache, ref imageIndex, navigation, storyClip, storyMap);
        }
    }

    // Word's in-cell layout flag applies to wrapped shapes. A wrap-none
    // drawing still uses its paragraph's anchor and overlays the page.
    private static PdfRectangle? ResolveFloatingCellViewport(DocxFloatingDrawingLayout drawing) =>
        drawing.Drawing.WrapKind is not (null or DocxFloatingWrapKind.None) &&
        OoxBoolean.IsTrue(drawing.Drawing.LayoutInCellValue) ? drawing.CellClip : null;

    private static void RenderFloatingDrawing(
        DocxFloatingDrawingLayout drawing,
        PdfGraphicsBuilder graphics,
        List<PdfImageResource> pageImages,
        DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        DocxPageNumber pageNumber,
        int pageCount,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken,
        Dictionary<string, PdfImageXObject?> imageCache,
        ref int imageIndex,
        PictureNavigation navigation,
        PdfRectangle? storyClip = null,
        FloatingTextBoxEmissionMap? storyMap = null)
    {
        if (drawing.PlacedX is not { } placedX ||
            drawing.PlacedTop is not { } placedTop ||
            drawing.ExtentWidthPoints is not { } width ||
            drawing.ExtentHeightPoints is not { } height)
        {
            return;
        }

        if (drawing.Drawing.HeaderRuleStroke is { } rule)
        {
            graphics.SaveState();
            graphics.SetStrokeRgb(rule.Color.Red, rule.Color.Green, rule.Color.Blue);
            graphics.SetLineWidth(rule.Width);
            graphics.SetLineCap(0);
            graphics.ClearLineDash();
            graphics.StrokeLine(placedX, placedTop, placedX + width, placedTop);
            graphics.RestoreState();
            return;
        }

        PdfRectangle? drawingClip = ResolveFloatingCellViewport(drawing) ?? storyClip;
        if (drawing.Drawing.Image is { } image)
        {
            if (drawingClip is { } clip)
            {
                graphics.SaveState();
                graphics.ClipRectangle(clip.X, clip.Y, clip.Width, clip.Height);
            }
            if (storyMap is null && (drawing.StaticAnchorY is not null || drawing.SourcePositionLine is not null) &&
                FloatingTextBoxEmissionMap.TryCreate(markupContext, navigation.Viewport.Height, out var staticMap))
                storyMap = staticMap;
            var (x, y, pictureWidth, pictureHeight) = storyMap is { } pictureMap
                ? pictureMap.MapRectangle(placedX, placedTop, width, height)
                : (X: placedX, Y: placedTop - height, Width: width, Height: height);
            var pictureFrame = new PdfRectangle(x, y, pictureWidth, pictureHeight);
            var rotatedFrame = ResolveRotatedPictureFrame(image, pictureFrame);
            bool painted = RenderImage(image, pictureFrame, rotatedFrame, graphics, pageImages,
                diagnosticSink, drawing.AnchorPageIndex ?? 0, cancellationToken, imageCache, ref imageIndex,
                out PdfRectangle? axisAlignedFrame, svgTextFonts: fontResources.SvgTextFonts);
            if (drawingClip is not null) graphics.RestoreState();
            if (painted)
                (drawingClip is { } viewport ? navigation.ClipTo(viewport) : navigation).RecordUri(image, axisAlignedFrame);
        }

        if (drawing.Drawing.HasLegacyPictureFrameMark &&
            drawing.TextBoxLayout?.TextLines is [var mark] && ResolveLegacyPictureMarkViewport(drawing) is { } markClip)
        {
            // The paragraph ends after its inline picture, including the
            // authored effect extent. The mark uses its own resolved style.
            var (_, _, right, _) = drawing.Drawing.WrapEffectExtentPoints;
            double x = placedX + width + right - ResolveTextEmissionXOffset(markupContext);
            double y = markClip.Y + ResolveTextEmissionBaselineOffset(markupContext);
            var placedMark = mark.Translate(x - mark.X, y - mark.BaselineY) with { EmitsTerminalParagraphMark = true };
            graphics.SaveState();
            graphics.ClipRectangle(markClip.X, markClip.Y, markClip.Width, markClip.Height);
            RenderTextLine(placedMark, graphics, fontResources, markupContext, pageNumber, pageCount, cancellationToken);
            graphics.RestoreState();
        }
        else if (drawing.TextBoxLayout is { } textBoxLayout)
        {
            RenderFloatingTextBox(drawing, textBoxLayout, placedX, placedTop, width, height, graphics, pageImages, fontResources, markupContext, pageNumber, pageCount, diagnosticSink, cancellationToken, imageCache, ref imageIndex, navigation, drawingClip);
        }
        else if ((drawing.Drawing.IsPageHeaderWrapRectangle || drawing.AdmittedBodyRectangle ||
                drawing.AdmittedCellSquareWrapRectangle) && drawing.Drawing.TextBoxBackingFill is { } backing)
        {
            PdfRectangle? cellClip = drawing.AdmittedCellSquareWrapRectangle ? drawingClip : null;
            if (cellClip is { } viewport)
            {
                graphics.SaveState();
                graphics.ClipRectangle(viewport.X, viewport.Y, viewport.Width, viewport.Height);
            }
            PaintDrawingBacking(graphics, new PdfRectangle(placedX, placedTop - height, width, height), backing);
            if (cellClip is not null) graphics.RestoreState();
        }
    }

    private readonly record struct FloatingTextBoxPaintFrame(double X, double Top, PdfRectangle Clip, FloatingTextBoxEmissionMap? Map)
    {
        public DocxTextLineLayout PlaceLine(DocxTextLineLayout line) => Map is { } map
            ? map.PrecompensateLine(line, X, Top)
            : line.Translate(X, Top);

        public DocxTableRowLayout PlaceRow(DocxTableRowLayout row)
        {
            var translated = DocxLayoutEngine.ShiftTableRow(row, Top, X);
            return Map is { } map ? map.PrecompensateRow(translated) : translated;
        }
    }

    private static FloatingTextBoxPaintFrame ResolveFloatingTextBoxPaintFrame(DocxFloatingDrawingLayout layout,
        double placedX, double placedTop, double width, double height, DocxMarkupContext context, double pageHeight)
    {
        var drawing = layout.Drawing;
        var (left, top, right, bottom) = DocxLayoutEngine.ResolveTextBoxContentInsets(drawing);
        double contentX = placedX + left;
        double contentTop = placedTop - top;
        double contentWidth = Math.Max(0d, width - left - right);
        double contentHeight = Math.Max(0d, height - top - bottom);
        // A legacy frame's paragraph insets position the text. Its physical
        // outline owns the clip, including room for glyph overhang in the insets.
        var viewport = drawing.IsLegacyParagraphFrame
            ? (X: placedX, Top: placedTop, Width: width, Height: height)
            : (X: contentX, Top: contentTop, Width: contentWidth, Height: contentHeight);
        if (drawing.IsFixedLegacyParagraphFrame && TryResolveTextBoxStroke(drawing.TextBoxStrokeWidthEmuValue,
                drawing.TextBoxStrokeColorHex, width, height, out double stroke, out _))
        {
            // The stroke spans both sides of the path. Ink may reach into it
            // while remaining inside the visible fixed frame.
            viewport = (placedX - stroke / 2d, placedTop + stroke / 2d, width + stroke, height + stroke);
        }
        if (drawing.TextBoxVerticalAnchor is { } anchor &&
            layout.TextBoxLayout is { HasResolvedCounterInputs: true, ContentHeight: > 0d and double storyHeight } &&
            storyHeight < contentHeight)
            contentTop -= (contentHeight - storyHeight) * (anchor == "ctr" ? .5d : 1d);

        if (FloatingTextBoxEmissionMap.TryCreate(context, pageHeight, out var map))
        {
            var (clipX, clipY, clipWidth, clipHeight) = map.MapRectangle(viewport.X, viewport.Top, viewport.Width, viewport.Height);
            return new(contentX, contentTop, new PdfRectangle(clipX, clipY, clipWidth, clipHeight), map);
        }

        return new(contentX, contentTop, new PdfRectangle(viewport.X, viewport.Top - viewport.Height, viewport.Width, viewport.Height), null);
    }

    private static void RenderFloatingTextBox(
        DocxFloatingDrawingLayout drawing,
        DocxRelatedStoryLayout textBoxLayout,
        double placedX,
        double placedTop,
        double width,
        double height,
        PdfGraphicsBuilder graphics,
        List<PdfImageResource> pageImages,
        DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        DocxPageNumber pageNumber,
        int pageCount,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken,
        Dictionary<string, PdfImageXObject?> imageCache,
        ref int imageIndex,
        PictureNavigation navigation,
        PdfRectangle? storyClip)
    {
        if (textBoxLayout.TextLines.Count == 0 &&
            textBoxLayout.InlineImages.Count == 0 &&
            textBoxLayout.TableRows.Count == 0)
        {
            return;
        }

        var paintFrame = ResolveFloatingTextBoxPaintFrame(
            drawing, placedX, placedTop, width, height, markupContext, navigation.Viewport.Height);
        var (_, _, clip, mapping) = paintFrame;
        var boxNavigation = (storyClip is { } viewport ? navigation.ClipTo(viewport) : navigation).EnterTextBox(clip);
        bool uniformMap = mapping.HasValue;
        var map = mapping.GetValueOrDefault();
        graphics.SaveState();
        if (storyClip is { } ancestor)
            graphics.ClipRectangle(ancestor.X, ancestor.Y, ancestor.Width, ancestor.Height);
        // Paint the frame inside the ancestor clip before applying the inset
        // viewport to the children.
        var frame = uniformMap ? map.MapRectangle(placedX, placedTop, width, height)
            : (X: placedX, Y: placedTop - height, Width: width, Height: height);
        var backing = drawing.Drawing.TextBoxBackingFill;
        var backingFrame = new PdfRectangle(frame.X, frame.Y, frame.Width, frame.Height);
        if (backing is { } fill)
            PaintDrawingBacking(graphics, backingFrame, fill);
        else if (drawing.Drawing.TextBoxGradientBacking is { } gradient)
            PaintDrawingGradientBacking(graphics, backingFrame, gradient);
        if (TryResolveTextBoxStroke(drawing.Drawing.TextBoxStrokeWidthEmuValue, drawing.Drawing.TextBoxStrokeColorHex,
                width, height, out double strokeWidth, out RgbColor strokeColor))
        {
            graphics.SetStrokeRgb(strokeColor.Red, strokeColor.Green, strokeColor.Blue);
            graphics.SetLineWidth(uniformMap ? map.ScaleExtent(strokeWidth) : strokeWidth);
            graphics.StrokeRectangle(frame.X, frame.Y, frame.Width, frame.Height);
        }
        // The paragraph rule extends past the child text viewport. The ancestor
        // clip still owns the box and its rule.
        if (textBoxLayout.TextLines.Count != 0 && textBoxLayout.TextLines[0] is
            { ParagraphTopBorderFrame: { } rule, SourceParagraph.TextBoxTopBorder: { } border } first)
            RenderParagraphBorder(graphics, markupContext, rule, paintFrame.PlaceLine(first), border);
        graphics.ClipRectangle(clip.X, clip.Y, clip.Width, clip.Height);
        var items = PlaceFloatingTextBoxItems(textBoxLayout, paintFrame, drawing.AnchorPageIndex);
        RenderLayoutItems(items, graphics, pageImages, fontResources, markupContext, diagnosticSink,
            pageNumber, pageCount, cancellationToken, imageCache, ref imageIndex, boxNavigation,
            backing is { Alpha: 1d } opaque ? opaque.Color : null);

        graphics.RestoreState();
    }

    private static IReadOnlyList<DocxLayoutItem> PlaceFloatingTextBoxItems(DocxRelatedStoryLayout box,
        FloatingTextBoxPaintFrame frame, int? pageIndex) => box.TextLines.Select(frame.PlaceLine)
        .Cast<DocxLayoutItem>()
        .Concat(box.InlineImages.Select(image => frame.Map is { } map
            ? map.PrecompensateImage(image, frame.X, frame.Top, pageIndex ?? image.PageIndex)
            : image.Relocate(frame.X + image.X, frame.Top + image.Y, pageIndex)))
        .Concat(box.TableRows.Select(frame.PlaceRow))
        .OrderByDescending(ResolveLayoutItemTop)
        .ToArray();

    private static bool TryResolveTextBoxStroke(string? strokeWidthEmuValue, string? strokeColorHex,
        double width, double height, out double strokeWidth, out RgbColor strokeColor)
    {
        strokeWidth = 0d;
        strokeColor = default;
        if (width <= 0d || height <= 0d ||
            !long.TryParse(strokeWidthEmuValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out long strokeEmu) || strokeEmu <= 0L ||
            !RgbColor.TryParse(strokeColorHex, out strokeColor))
        {
            return false;
        }

        strokeWidth = OoxUnits.EmuToPoints(strokeEmu);
        return strokeWidth > 0d;
    }

    // Body boxes use the body emission offset. Physical static boxes already own their Y.
    private static (double X, double Top) ResolveInlineTextBoxPaintOrigin(
        DocxInlineTextBoxLayout box, DocxMarkupContext context) =>
        (box.BoxX + ResolveTextEmissionXOffset(context),
            box.BoxTop - (box.StaticStoryUsesPhysicalY ? 0d : ResolveTextEmissionBaselineOffset(context)));

    private static void RenderInlineTextBox(
        DocxInlineTextBoxLayout box,
        PdfGraphicsBuilder graphics,
        List<PdfImageResource> pageImages,
        DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        DocxPageNumber pageNumber,
        int pageCount,
        CancellationToken cancellationToken,
        Dictionary<string, PdfImageXObject?> imageCache,
        ref int imageIndex,
        PictureNavigation navigation,
        DocxTableCellClipSnapshot? cellClip = null,
        RgbColor? background = null)
    {
        if (diagnosticSink is not null)
            foreach (var element in box.TextBox.BodyElements)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (element is not DocxParagraphElement { Paragraph.InlineTextBoxes.Count: > 0 }) continue;
                diagnosticSink(new OoxPdfDiagnostic("DOCX_UNSUPPORTED_NESTED_INLINE_TEXTBOX", OoxPdfSeverity.Warning,
                    "Nested inline text boxes in a text-box paragraph were ignored; surrounding supported content is retained.",
                    PartName: null, SlideIndex: null, PageIndex: pageNumber.Physical - 1,
                    Feature: "nested-inline-textbox", Fallback: "Ignored"));
                break;
            }
        bool hasStroke = TryResolveTextBoxStroke(box.TextBox.TextBoxStrokeWidthEmuValue, box.TextBox.TextBoxStrokeColorHex,
            box.BoxWidth, box.BoxHeight, out double inlineStrokeWidth, out RgbColor inlineStrokeColor);
        var backing = box.TextBox.BackingFill;
        var backingPicture = box.TextBox.BackingPicture;
        double strokeWidth = inlineStrokeWidth * box.PrintScale;
        if (box.TextLines.Count == 0 &&
            box.InlineImages.Count == 0 &&
            box.TableRows.Count == 0 &&
            backingPicture is null &&
            !((hasStroke || backing.HasValue) && box.FragmentSlice is not null))
        {
            return;
        }

        var (clipX, clipTop) = ResolveInlineTextBoxPaintOrigin(box, markupContext);
        graphics.SaveState();
        if (box.FragmentSlice is { } slice)
        {
            double edge = hasStroke ? strokeWidth / 2d : 0d;
            double top = clipTop - slice.Start + (slice.Start <= .001d ? edge : 0d);
            double bottom = clipTop - slice.End - (slice.End >= box.BoxHeight - .001d ? edge : 0d);
            graphics.ClipRectangle(clipX - edge, bottom, box.BoxWidth + 2d * edge, Math.Max(0d, top - bottom));
        }
        var clip = new PdfRectangle(clipX, clipTop - box.BoxHeight, box.BoxWidth, box.BoxHeight);
        double viewportBottom = box.OutlineViewportBottom.GetValueOrDefault(clip.Y);
        if (backing.HasValue || backingPicture is not null)
        {
            PdfRectangle? backingClip = cellClip is null ? null :
                new PdfRectangle(cellClip.X, cellClip.Y, cellClip.Width, cellClip.Height);
            if (viewportBottom > clip.Y)
            {
                var viewport = clip with { Y = viewportBottom, Height = Math.Max(0d, clipTop - viewportBottom) };
                backingClip = backingClip is { } cellViewport ? IntersectPaintViewports(cellViewport, viewport) : viewport;
            }
            if (backing is { } fill)
                PaintDrawingBacking(graphics, clip, fill, backingClip);
            else if (backingPicture is { } picture && backingClip is not ({ Width: <= 0d } or { Height: <= 0d }))
            {
                graphics.SaveState();
                if (backingClip is { } viewport)
                    graphics.ClipRectangle(viewport.X, viewport.Y, viewport.Width, viewport.Height);
                RenderImage(picture, clip, null, graphics, pageImages, diagnosticSink, pageNumber.Physical - 1,
                    cancellationToken, imageCache, ref imageIndex, out _, svgTextFonts: fontResources.SvgTextFonts);
                graphics.RestoreState();
            }
        }
        // RV05 inline-box probe (Word COM reference edge-inlinebox): stroked inline
        // frames paint their outline under the text like floating boxes.
        if (hasStroke)
        {
            if (cellClip is not null)
            {
                graphics.SaveState();
                var outlineClip = DocxTableCellClipGeometry.ResolveInlineOutline(cellClip, clip, strokeWidth, box.OutlineViewportBottom);
                graphics.ClipRectangle(outlineClip.X, outlineClip.Y, outlineClip.Width, outlineClip.Height);
            }
            bool hasViewport = viewportBottom > clip.Y;
            if (hasViewport)
            {
                graphics.SaveState();
                // This viewport supplies a lower bound; the outline's own
                // envelope must not acquire a new lateral or upper content clip.
                graphics.ClipRectangle(clipX - strokeWidth / 2d, viewportBottom,
                    box.BoxWidth + strokeWidth, Math.Max(0d, clipTop + strokeWidth / 2d - viewportBottom));
            }
            graphics.SetStrokeRgb(inlineStrokeColor.Red, inlineStrokeColor.Green, inlineStrokeColor.Blue);
            graphics.SetLineWidth(strokeWidth);
            graphics.StrokeRectangle(clipX, clipTop - box.BoxHeight, box.BoxWidth, box.BoxHeight);
            if (hasViewport) graphics.RestoreState();
            if (cellClip is not null) graphics.RestoreState();
        }
        if (cellClip is not null) graphics.ClipRectangle(cellClip.X, cellClip.Y, cellClip.Width, cellClip.Height);
        // The containing drawing viewport owns the outline. Only children
        // acquire this interior clip; clipping before stroking halves the border.
        graphics.ClipRectangle(clip.X, clip.Y, clip.Width, clip.Height);
        var boxNavigation = navigation.EnterTextBox(clip);
        var items = GetInlineTextBoxPaintItems(box, markupContext);
        RenderLayoutItems(items, graphics, pageImages, fontResources, markupContext, diagnosticSink,
            pageNumber, pageCount, cancellationToken, imageCache, ref imageIndex, boxNavigation,
            backing is { Alpha: 1d } opaque ? opaque.Color : background);

        graphics.RestoreState();
    }

    private static IReadOnlyList<DocxLayoutItem> GetInlineTextBoxPaintItems(DocxInlineTextBoxLayout box, DocxMarkupContext context)
    {
        // Keep measured child frames for admission. The complete body's box
        // viewport owns clipping and navigation when these pictures paint.
        IEnumerable<DocxInlineImageLayout> pictures = box.InlineImages;
        if (box is { PositionsExactPicturesInViewport: true, Story: { Kind: DocxStoryKind.Body }, FragmentSlice: null })
            pictures = pictures.Select(image => image.SourceParagraph is not null
                ? DocxLayoutEngine.PositionOrderedPictureInExactLine(image, clipToLine: false) : image);
        return box.TextLines.Cast<DocxLayoutItem>().Concat(pictures).Concat(box.TableRows)
            .OrderByDescending(ResolveLayoutItemTop)
            .Select(item => item.StaticStoryUsesPhysicalY ? AdjustStaticLayoutItem(item, context) : item)
            .ToArray();
    }

    private static double ResolveLayoutItemTop(DocxLayoutItem item)
    {
        return item switch
        {
            DocxTextLineLayout textLine => textLine.BaselineY,
            DocxInlineImageLayout image => image.Y + image.Height,
            DocxTableRowLayout row => row.Y + row.Height,
            DocxInlineTextBoxLayout box => box.BoxTop,
            _ => 0d
        };
    }

    private static bool IsBehindDocument(DocxFloatingDrawing drawing)
    {
        // Keep the legacy empty-attribute default; share XML lexical normalization.
        return drawing.BehindDocumentValue is { } value && (value.Length == 0 || OoxBoolean.IsTrue(value));
    }

    private static long ReadZOrder(string? value)
    {
        return long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long zOrder)
            ? zOrder
            : 0L;
    }
}
