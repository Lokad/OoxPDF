using Lokad.OoxPdf.Pptx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private static DocxParagraph? ParagraphPaintSource(DocxLayoutItem item) => item switch
    {
        DocxTextLineLayout line => line.SourceParagraph,
        DocxEquationLayout equation => equation.SourceParagraph,
        DocxInlineImageLayout image => image.SourceParagraph,
        _ => null
    };

    private static RgbColor? ResolveParagraphBackground(DocxLayoutItem item, RgbColor? background)
    {
        return item.ParagraphShadingFrame is not null && ParagraphPaintSource(item)?.Shading is { } shading
            ? ResolveShadingBackground(shading.FillHex, shading.Value, shading.ColorHex, background) : background;
    }

    private static void RenderParagraphBackgrounds(IEnumerable<DocxLayoutItem> items,
        PdfGraphicsBuilder graphics, DocxMarkupContext markupContext, CancellationToken token)
    {
        // Paint behind the complete container's text before any glyphs. Exact or
        // overlapping line boxes cannot erase a preceding line's visible ink.
        double? boxGroupTop = null;
        double? betweenBottom = null;
        foreach (DocxLayoutItem item in items)
        {
            token.ThrowIfCancellationRequested();
            if (item is DocxTextLineLayout { SourceParagraph: { } source } text)
            {
                if (text.HorizontalRuleFrame is { } rule && source.HorizontalRule is { Color: var color })
                {
                    graphics.SetFillRgb(color.Red, color.Green, color.Blue);
                    graphics.FillRectangle(text.X + rule.OffsetX + ResolveTextEmissionXOffset(markupContext),
                        text.BaselineY + rule.BaselineInset - rule.Height - ResolveTextEmissionBaselineOffset(markupContext),
                        rule.Width, rule.Height);
                }
                if ((source.BottomBorder ?? source.UniformHorizontalBorders) is { } border)
                {
                    if (border.EnclosesGroup && text.ParagraphBoxBorderFrame is { } member)
                        RenderBoxGroupMember(member, text, border);
                    else
                    {
                        RenderParagraphBorder(graphics, markupContext, text.ParagraphTopBorderFrame, text, border);
                        RenderParagraphBorder(graphics, markupContext, text.ParagraphBottomBorderFrame, text, border);
                    }
                }
                if (text.ParagraphBoxBorderFrame is { } box && source.IsolatedBoxBorder is { } boxBorder)
                    RenderIsolatedBoxBorder(box, text, boxBorder);
                if (source.LeftBorder is { } left)
                    RenderParagraphBorder(graphics, markupContext, text.ParagraphLeftBorderFrame, text, left,
                        DocxTableBorderOrientation.Vertical);
            }
            if (item.ParagraphShadingFrame is not { } frame || ParagraphPaintSource(item)?.Shading is not { } shading)
                continue;
            var (x, baseline) = item switch
            {
                DocxTextLineLayout line => (line.X, line.BaselineY),
                DocxEquationLayout equation => (equation.X, equation.BaselineY),
                DocxInlineImageLayout image => (image.X, image.Y),
                _ => (0d, 0d)
            };
            double yOffset = item is DocxInlineImageLayout { StaticStoryUsesPhysicalY: true }
                ? 0d : ResolveTextEmissionBaselineOffset(markupContext);
            RenderShadingFill(shading.FillHex, shading.Value, shading.ColorHex, graphics,
                x + frame.OffsetX + ResolveTextEmissionXOffset(markupContext),
                baseline + frame.BaselineInset - frame.Height - yOffset,
                frame.Width, frame.Height);
        }

        void RenderIsolatedBoxBorder(DocxParagraphPaintFrame inner, DocxTextLineLayout text, DocxParagraphBorder border)
        {
            var outline = BoxOpening(inner, text);
            double stripe = SetBoxPaint(border);
            if (border.HasSingleSides)
            {
                double left = outline.X - stripe;
                double width = outline.Width + 2d * stripe;
                double bottom = outline.Y;
                double top = bottom + outline.Height;
                // The horizontal stripes span both rails. The rails stop at
                // the inner stripes, leaving the double gaps clear at the corners.
                graphics.FillRectangle(left, bottom - 3d * stripe, width, stripe);
                graphics.FillRectangle(left, bottom - stripe, width, stripe);
                graphics.FillRectangle(left, top, width, stripe);
                graphics.FillRectangle(left, top + 2d * stripe, width, stripe);
                graphics.FillRectangle(left, bottom, stripe, outline.Height);
                graphics.FillRectangle(outline.X + outline.Width, bottom, stripe, outline.Height);
                return;
            }
            for (int band = 0; band <= 3; band++) AppendBoxContour(outline, stripe * band);
            graphics.FillCurrentPathEvenOdd();
        }

        void RenderBoxGroupMember(DocxParagraphPaintFrame member, DocxTextLineLayout text, DocxParagraphBorder border)
        {
            var opening = BoxOpening(member, text);
            double top = opening.Y + opening.Height;
            if (text.ParagraphTopBorderFrame is not null)
                boxGroupTop = top;
            else if (betweenBottom is double sharedEdge)
                opening = opening with { Height = sharedEdge - opening.Y };

            double stripe = SetBoxPaint(border);
            // Each inner ring joins its rails to the horizontal stripes.
            // Between consecutive rings the inner rails leave the same gap
            // as those stripes, while the enclosing outer ring stays joined.
            AppendBoxContour(opening, 0d);
            AppendBoxContour(opening, stripe);
            graphics.FillCurrentPathEvenOdd();
            if (text.ClosesParagraphBoxBorderGroup && boxGroupTop is double groupTop)
            {
                var group = opening with { Height = groupTop - opening.Y };
                AppendBoxContour(group, 2d * stripe);
                AppendBoxContour(group, 3d * stripe);
                graphics.FillCurrentPathEvenOdd();
                boxGroupTop = betweenBottom = null;
            }
            else if (text.ParagraphBottomBorderFrame is { } shared)
                betweenBottom = BoxOpening(shared, text).Y;
        }

        PdfRectangle BoxOpening(DocxParagraphPaintFrame frame, DocxTextLineLayout text) => new(
            text.X + frame.OffsetX + ResolveTextEmissionXOffset(markupContext),
            text.BaselineY + frame.BaselineInset - frame.Height - ResolveTextEmissionBaselineOffset(markupContext),
            frame.Width, frame.Height);

        double SetBoxPaint(DocxParagraphBorder border)
        {
            var color = ReadColor(border.Edge.Color);
            graphics.SetFillRgb(color.Red, color.Green, color.Blue);
            return DocxTableBorderGeometry.ResolveParagraphVisibleWidth(border.Edge) / 3d;
        }

        void AppendBoxContour(PdfRectangle rectangle, double offset)
        {
            double left = rectangle.X - offset, bottom = rectangle.Y - offset;
            double right = rectangle.X + rectangle.Width + offset, top = rectangle.Y + rectangle.Height + offset;
            graphics.MoveTo(left, bottom);
            graphics.LineTo(right, bottom);
            graphics.LineTo(right, top);
            graphics.LineTo(left, top);
            graphics.ClosePath();
        }
    }

    private static void RenderParagraphBorder(PdfGraphicsBuilder graphics, DocxMarkupContext markupContext,
        DocxParagraphPaintFrame? frame, DocxTextLineLayout text, DocxParagraphBorder border,
        DocxTableBorderOrientation orientation = DocxTableBorderOrientation.Horizontal)
    {
        if (frame is not { } edge) return;
        var color = ReadColor(border.Edge.Color);
        graphics.SetFillRgb(color.Red, color.Green, color.Blue);
        double x = text.X + edge.OffsetX + ResolveTextEmissionXOffset(markupContext);
        double y = text.BaselineY + edge.BaselineInset - edge.Height - ResolveTextEmissionBaselineOffset(markupContext);
        if (DocxTableBorderGeometry.ResolveParagraphCompoundBands(border.Edge) is { } bands)
            RenderCompoundTableBorderStrip(graphics, x, y, edge.Width, edge.Height,
                orientation, bands.Center is double center
                    ? [bands.Bottom, center, bands.Top] : [bands.Bottom, bands.Top], bands.Gap);
        else
            RenderTableBorderStrip(graphics, border.Edge, x, y, edge.Width, edge.Height,
                orientation);
    }
}
