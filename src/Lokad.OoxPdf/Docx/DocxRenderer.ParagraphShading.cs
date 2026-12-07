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
        foreach (DocxLayoutItem item in items)
        {
            token.ThrowIfCancellationRequested();
            if (item is DocxTextLineLayout { SourceParagraph: { } source } text)
            {
                if ((source.BottomBorder ?? source.UniformHorizontalBorders) is { } border)
                {
                    RenderBorder(text.ParagraphTopBorderFrame, text, border);
                    RenderBorder(text.ParagraphBottomBorderFrame, text, border);
                }
                if (text.ParagraphBoxBorderFrame is { } box && source.UniformBoxBorder is { } boxBorder)
                    RenderBoxBorder(box, text, boxBorder);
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

        void RenderBoxBorder(DocxParagraphPaintFrame inner, DocxTextLineLayout text, DocxParagraphBottomBorder border)
        {
            var color = ReadColor(border.Edge.Color);
            graphics.SetFillRgb(color.Red, color.Green, color.Blue);
            double x = text.X + inner.OffsetX + ResolveTextEmissionXOffset(markupContext);
            double y = text.BaselineY + inner.BaselineInset - inner.Height -
                ResolveTextEmissionBaselineOffset(markupContext);
            double stripe = DocxTableBorderGeometry.ResolveParagraphVisibleWidth(border.Edge) / 3d;
            // Each pair of contours is a ring. The gap stays transparent at
            // the corners as well as along the four straight edges.
            for (int band = 0; band <= 3; band++)
            {
                double offset = stripe * band;
                double left = x - offset, bottom = y - offset;
                double right = x + inner.Width + offset, top = y + inner.Height + offset;
                graphics.MoveTo(left, bottom);
                graphics.LineTo(right, bottom);
                graphics.LineTo(right, top);
                graphics.LineTo(left, top);
                graphics.ClosePath();
            }
            graphics.FillCurrentPathEvenOdd();
        }

        void RenderBorder(DocxParagraphPaintFrame? frame, DocxTextLineLayout text, DocxParagraphBottomBorder border)
        {
            if (frame is not { } edge) return;
            var color = ReadColor(border.Edge.Color);
            graphics.SetFillRgb(color.Red, color.Green, color.Blue);
            double x = text.X + edge.OffsetX + ResolveTextEmissionXOffset(markupContext);
            double y = text.BaselineY + edge.BaselineInset - edge.Height - ResolveTextEmissionBaselineOffset(markupContext);
            if (DocxTableBorderGeometry.ResolveParagraphCompoundBands(border.Edge) is { } bands)
                RenderCompoundTableBorderStrip(graphics, x, y, edge.Width, edge.Height,
                    DocxTableBorderOrientation.Horizontal, bands.Center is double center
                        ? [bands.Bottom, center, bands.Top] : [bands.Bottom, bands.Top], bands.Gap);
            else
                RenderTableBorderStrip(graphics, border.Edge, x, y, edge.Width, edge.Height,
                    DocxTableBorderOrientation.Horizontal);
        }
    }
}
