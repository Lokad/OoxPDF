using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private static DocxDocument ProjectLegacyParagraphFrames(DocxDocument document, CancellationToken token,
        bool placePictureFrameMark, out bool projectedPictureFrameMark)
    {
        projectedPictureFrameMark = false;
        DocxBodyElement[]? body = null;
        List<DocxFloatingDrawing>? drawings = null;
        List<DocxLegacyParagraphFrame>? selected = null;
        foreach (var group in document.LegacyParagraphFrames)
        {
            token.ThrowIfCancellationRequested();
            // A preceding keep chain can own the original members. Retain its
            // flow until a frame placement rule also accounts for that chain.
            if (group.FirstMemberBlock > 0 && document.BodyElements[group.FirstMemberBlock - 1] is
                DocxParagraphElement { Paragraph.KeepRules.KeepNext: true }) continue;

            body ??= document.BodyElements.ToArray();
            drawings ??= [.. document.FloatingDrawings];
            selected ??= [];
            var drawing = group.Drawing;
            if (group.VmlOwnerMark is { } mark)
            {
                // The fallback body contains the flattened text. Retain the
                // mark at the same source slot while the box owns that text.
                body[group.FirstMemberBlock] = mark;
                drawings.Add(drawing);
                selected.Add(group);
                continue;
            }
            var members = new DocxBodyElement[group.MemberCount];
            Array.Copy(body, group.FirstMemberBlock, members, 0, group.MemberCount);
            // Leave the source slots in place for drawings, sections and links.
            Array.Fill(body, DocxFramedParagraphSlot.Instance, group.FirstMemberBlock, group.MemberCount);
            // A leading picture paragraph and the next page frame can be
            // distinct frames on the same initial page. Keep their source slots
            // and use the same measured following body anchor to place both.
            if (placePictureFrameMark && group.FirstMemberBlock == 1 &&
                drawing.IsAutomaticPageLegacyFrame && members[0] is DocxParagraphElement &&
                body[0] is DocxParagraphElement pictureParagraph)
            {
                int pictureIndex = drawings.FindIndex(static source =>
                    source is { LayoutBlockIndex: 0, LegacyPictureFrameHorizontalSpacePoints: not null });
                if (pictureIndex >= 0)
                {
                    var picture = drawings[pictureIndex];
                    drawings[pictureIndex] = picture with
                    {
                        LayoutBlockIndex = drawing.LayoutBlockIndex,
                        TextBoxBodyElements = [pictureParagraph]
                    };
                    body[0] = DocxFramedParagraphSlot.Instance;
                    projectedPictureFrameMark = true;
                }
            }
            if (drawing.ExtentCyValue is not null && members is [DocxParagraphElement
                { Paragraph: { Shading: { } shading } paragraph }] &&
                TryResolveShadingColor(shading.FillHex, shading.Value, shading.ColorHex, out var color))
            {
                // In a fixed single-paragraph frame the fill covers the whole
                // box, including the space below the last line.
                drawing = drawing with { TextBoxBackingFill = (color, 1d) };
                members[0] = new DocxParagraphElement(paragraph with { Shading = null });
            }
            // An empty vanished mark belongs to the source group, but contributes
            // no measured row to the projected visible frame.
            drawings.Add(drawing with
            {
                TextBoxBodyElements = group.HasVanishedLeadingMark && members.Length > 1 ? members[1..] : members
            });
            selected.Add(group);
        }
        return body is null ? document : document with
        {
            BodyElements = body, FloatingDrawings = drawings!, LegacyParagraphFrames = selected!
        };
    }

    private static bool AllLegacyParagraphFramesAdmitted(DocxDocument document, DocxLayout layout,
        IReadOnlyList<(int Index, bool WrapsOwnLine)> wrapped, DocxFontResources fonts, DocxMarkupContext context,
        CancellationToken token)
    {
        int admitted = 0;
        bool admittedPictureMark = false;
        foreach (var (index, _) in wrapped)
        {
            token.ThrowIfCancellationRequested();
            var drawing = layout.FloatingDrawings[index];
            if (drawing.Drawing.HasLegacyPictureFrameMark)
            {
                var page = layout.Pages[0];
                if (drawing is not { AnchorPageIndex: 0, PageStartIndex: 0, PageEndIndex: 0, AnchorColumnIndex: 0,
                        AnchorTextLine: not null, TextBoxLayout.TextLines: [{ Text.Length: 0, Width: 0d } mark] } ||
                    page.ColumnFrames.Count != 1 || ResolveLegacyPictureMarkViewport(drawing) is not { } clip ||
                    clip.X < 0d || clip.Y < 0d || clip.X + clip.Width > page.Width || clip.Y + clip.Height > page.Height ||
                    (ResolveFontResource(mark.StyleRun, fonts) is null && !fonts.FallbackFaces.ContainsKey(mark.StyleRun)))
                    return false;
                admittedPictureMark = true;
            }
            if (!drawing.Drawing.IsLegacyParagraphFrame) continue;
            if (!CanFitLegacyParagraphFrame(document, layout, drawing, token) ||
                !LegacyFrameTextFitsViewport(layout, drawing, fonts, context, token)) return false;
            admitted++;
        }
        return admitted == document.LegacyParagraphFrames.Count &&
            (admittedPictureMark || !document.FloatingDrawings.Any(drawing => drawing.HasLegacyPictureFrameMark));
    }

    private static PdfRectangle? ResolveLegacyPictureMarkViewport(DocxFloatingDrawingLayout drawing)
    {
        if (drawing is not { PlacedX: double x, PlacedTop: double top, ExtentWidthPoints: double width,
                ExtentHeightPoints: double height, Drawing.LegacyPictureFrameHorizontalSpacePoints: double gap })
            return null;
        var (left, above, right, below) = drawing.Drawing.WrapEffectExtentPoints;
        var clip = new PdfRectangle(x - left - gap, top - height - below,
            width + left + right + 2d * gap, height + above + below);
        return clip.Width > 0d && clip.Height > 0d && double.IsFinite(clip.X + clip.Y + clip.Width + clip.Height)
            ? clip : null;
    }

    private static bool CanFitLegacyParagraphFrame(DocxDocument document, DocxLayout layout,
        DocxFloatingDrawingLayout drawing, CancellationToken token)
    {
        if (drawing is not { AnchorPageIndex: int pageIndex, AnchorTextLine: not null,
            PlacedX: double left, PlacedTop: double top, ExtentWidthPoints: double width,
            ExtentHeightPoints: double height, TextBoxLayout: { HasResolvedCounterInputs: true } story } ||
            !double.IsFinite(left + top + width + height) || width <= 0d || height <= 0d)
            return false;

        var page = layout.Pages[pageIndex];
        var (header, footer) = layout.GetBodyStaticClearances(pageIndex);
        double bottom = top - height;
        // A page-anchored frame can occupy the top margin on a page without a
        // header. Body wrap bands are still intersected with the body area.
        double topLimit = drawing.Drawing.VerticalRelativeFromValue == "page" &&
            page.PageSettings.HeaderBodyElementsByType.Count == 0 &&
            page.PageSettings.HeaderFloatingDrawingsByType.Count == 0
            ? page.Height : page.Height - page.MarginTop - header;
        if (left < 0d || left + width > page.Width || top > topLimit + .000001d ||
            bottom < page.MarginBottom + footer - .000001d)
            return false;

        if (drawing.Drawing.IsColumnRelativeLegacyFrame)
        {
            if (drawing.AnchorColumnIndex is not int columnIndex || (uint)columnIndex >= (uint)page.ColumnFrames.Count)
                return false;
            // An auto-height side frame uses the follower that opens the sheet.
            // A coalesced break at the start of the document has no prior page.
            if (drawing.Drawing.IsAutoHeightColumnLegacyFrame &&
                (pageIndex == 0 || columnIndex != 0 || page.ColumnFrames.Count != 1 ||
                 page.Items.FirstOrDefault() is not DocxTextLineLayout { IsFirstParagraphLine: true } first ||
                 first.SourceBlockIndex != drawing.Drawing.LayoutBlockIndex))
                return false;
            var column = page.ColumnFrames[columnIndex];
            double clearWidth = column.X + column.Width - left - width;
            if (left < column.X || clearWidth < 0d ||
                drawing.Drawing.WrapKind == DocxFloatingWrapKind.Square && clearWidth == 0d)
                return false;
        }

        foreach (var note in page.PlacedRelatedStories)
        {
            token.ThrowIfCancellationRequested();
            if (note.StoryLayout.Story.Kind == DocxRelatedStoryKind.Footnote && bottom < note.TopY &&
                left < note.X + note.Width && left + width > note.X) return false;
        }

        if (drawing.Drawing.IsFixedLegacyParagraphFrame && drawing is { WrapExclusionX: double wrapX,
            WrapExclusionTop: double wrapTop, WrapExclusionWidth: double wrapWidth, WrapExclusionHeight: double wrapHeight })
        {
            // Positioned tables still use ordinary row flow. A fixed frame
            // must not change their pagination before float ownership is known.
            foreach (var item in page.Items)
            {
                token.ThrowIfCancellationRequested();
                if (item is DocxTableRowLayout row && wrapTop > row.Y && wrapTop - wrapHeight < row.Y + row.Height &&
                    wrapX < row.Table.TableX + row.Table.ResolvedTableWidth && wrapX + wrapWidth > row.Table.TableX &&
                    (uint)row.Table.SourceBlockIndex < (uint)document.BodyElements.Count &&
                    document.BodyElements[row.Table.SourceBlockIndex] is DocxTableElement { Table.HasFloatingPosition: true })
                    return false;
            }
        }

        bool containsTable = drawing.Drawing.TextBoxBodyElements is [DocxTableElement];
        if ((drawing.Drawing.IsVmlBodyTextBox || drawing.Drawing.IsColumnRelativeLegacyFrame ||
            drawing.Drawing.KeepsLegacyPictureWithCaption || containsTable) &&
            IntersectsAnotherFrame(layout, drawing, pageIndex, left, top, width, bottom, token)) return false;

        if (containsTable)
        {
            if (story.TableRows is not [{ FragmentCount: 1, Cells: [_] } row] ||
                row.Table.TableX < -.000001d || row.Table.TableX + row.Table.ResolvedTableWidth > width + .000001d ||
                row.Y + row.Height > .000001d || row.Y < -height - .000001d)
                return false;

            return true;
        }

        if (story.TextLines.Count == 0) return false;

        var (leftInset, _, rightInset, _) = DocxLayoutEngine.ResolveTextBoxContentInsets(drawing.Drawing);
        double contentWidth = width - leftInset - rightInset;
        foreach (var line in story.TextLines)
        {
            token.ThrowIfCancellationRequested();
            if (line.X < -.000001d || line.X + line.Width > contentWidth + .000001d) return false;
        }
        return true;
    }

    private static bool IntersectsAnotherFrame(DocxLayout layout, DocxFloatingDrawingLayout drawing, int pageIndex,
        double left, double top, double width, double bottom, CancellationToken token)
    {
        // Body bands clear ordinary flow. Another drawing can still cover the
        // retained viewport or become covered by the new foreground frame.
        foreach (var other in layout.FloatingDrawings.Concat(layout.StaticFloatingDrawings))
        {
            token.ThrowIfCancellationRequested();
            if (ReferenceEquals(drawing.Drawing, other.Drawing) || other.AnchorPageIndex != pageIndex ||
                other is not { PlacedX: double otherLeft, PlacedTop: double otherTop,
                    ExtentWidthPoints: double otherWidth, ExtentHeightPoints: double otherHeight }) continue;
            if (left < otherLeft + otherWidth && left + width > otherLeft &&
                top > otherTop - otherHeight && bottom < otherTop) return true;
        }
        return false;
    }

    private static bool LegacyFrameTextFitsViewport(DocxLayout layout, DocxFloatingDrawingLayout drawing,
        DocxFontResources fonts, DocxMarkupContext context, CancellationToken token)
    {
        int index = drawing.AnchorPageIndex!.Value;
        var page = layout.Pages[index];
        var paintFrame = ResolveFloatingTextBoxPaintFrame(drawing.Drawing, drawing.PlacedX!.Value, drawing.PlacedTop!.Value,
            drawing.ExtentWidthPoints!.Value, drawing.ExtentHeightPoints!.Value, context, page.Height);
        PdfRectangle clip = ResolveWrittenRectangle(paintFrame.Clip);
        double clipRight = clip.X + clip.Width, clipTop = clip.Y + clip.Height;
        bool allowsLeadingBearing = drawing.Drawing.VerticalRelativeFromValue == "page";
        bool useWordCompatible = UsesWordCompatibleAllMarkupTextProfile(context);
        var story = drawing.TextBoxLayout!;
        foreach (var source in story.TextLines.Concat(story.TableRows.SelectMany(row => row.Cells.SelectMany(cell => cell.TextLines))))
        {
            var line = paintFrame.PlaceLine(source);
            var segments = CreateTextEmissionSegments(line, fonts, page.GetPageNumber(index + 1), layout.Pages.Count,
                1d, 0d, 0d, useWordCompatible, token);
            foreach (var segment in segments)
            {
                token.ThrowIfCancellationRequested();
                if (segment.IsTerminalLineSpace || string.IsNullOrWhiteSpace(segment.Text)) continue;
                if (segment.Resource is not { Embedded: { } embedded }) return false;

                // Exact-height line slots and italic bearings can extend beyond
                // the measured advance. Probe the actual PDF glyph placements.
                var plan = DocxTextEmissionPlanner.CreateForEmissionSegment(segment);
                bool clipped = false;
                ProbePositionedGlyphInk(segment, embedded, plan, token, (paint, originX, glyph) =>
                {
                    if (paint is not { } ink || ink.X + ink.Width > clipRight || ink.Y < clip.Y || ink.Y + ink.Height > clipTop)
                        return clipped = true;
                    if (ink.X >= clip.X) return false;
                    // Word retains the frame and clips leading ink. The glyph's
                    // advance cell and the greater part of its ink bounds must fit.
                    double advance = embedded.GetPdfAdvanceWidth(glyph) * WrittenPoint(plan.PdfFontSize) / 1000d;
                    return clipped = !allowsLeadingBearing || originX < clip.X || advance <= 0d ||
                        originX + advance > clipRight || ink.X + ink.Width / 2d <= clip.X;
                });
                if (clipped) return false;
            }
        }
        return true;
    }
}
