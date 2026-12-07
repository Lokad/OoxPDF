using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private static DocxInlineImageLayout PlaceInlineImageForPaint(DocxInlineImageLayout image, DocxMarkupContext context)
    {
        double x = ResolveTextEmissionXOffset(context);
        double y = image.StaticStoryUsesPhysicalY ? 0d : ResolveTextEmissionBaselineOffset(context);
        return x == 0d && y == 0d ? image : image.Translate(x, -y);
    }

    private static DocxInlineImageLayout PlaceCellImageForPaint(DocxInlineImageLayout image,
        double xOffset, double yOffset, DocxTableCellClipSnapshot clip)
    {
        var placed = xOffset == 0d && yOffset == 0d ? image : image.Translate(xOffset, -yOffset);
        return placed with { LineFrame = new DocxPictureLineFrame(clip.Y, clip.Height) };
    }

    private static bool RenderImage(DocxInlineImage image, PdfRectangle frame, PdfRectangle? rotatedFrame,
        PdfGraphicsBuilder graphics, List<PdfImageResource> pageImages, Action<OoxPdfDiagnostic>? diagnosticSink,
        int pageIndex, CancellationToken cancellationToken, Dictionary<string, PdfImageXObject?> imageCache, ref int imageIndex,
        out PdfRectangle? axisAlignedFrame,
        DocxPictureLineFrame? lineFrame = null,
        IReadOnlyDictionary<FontRequest, PptxRenderer.SvgTextFont?>? svgTextFonts = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        axisAlignedFrame = null;
        // An empty picture still owns its authored layout frame.
        var (x, y, width, height) = frame;
        if (width == 0d || height == 0d || image.IsCroppedOut) return false;
        DocxPictureRectangle crop = image.Crop;
        bool hasFlip = image.FlipHorizontal || image.FlipVertical;
        bool rotates = rotatedFrame.HasValue;
        PdfRectangle paintFrame = rotatedFrame ?? frame;
        var (paintX, paintY, paintWidth, paintHeight) = paintFrame;
        if (!rotates && image.RotationDegrees != 0d)
        {
            diagnosticSink?.Invoke(new OoxPdfDiagnostic("DOCX_UNSUPPORTED_IMAGE_TRANSFORM", OoxPdfSeverity.Warning,
                "The picture rotation has no usable source or line frame; unrotated paint is retained.", image.PartName,
                PageIndex: pageIndex, Feature: "picture rotation", Fallback: "UnrotatedImage"));
        }
        if (!rotates || image.RotationDegrees % 180d == 0d)
        {
            axisAlignedFrame = paintFrame;
        }
        else if (image.RotationDegrees % 90d == 0d)
        {
            // An odd quarter turn swaps the viewport extents at the same center.
            double offset = (paintWidth - paintHeight) / 2d;
            axisAlignedFrame = new PdfRectangle(paintX + offset, paintY - offset, paintHeight, paintWidth);
        }
        PdfRectangle destination = paintFrame;
        PdfRectangle clipFrame = paintFrame;
        (RgbColor Color, double Alpha)? backingOnly = null;
        if (!image.Fill.IsEmpty)
        {
            if (TryResolvePictureFill(paintFrame, image.Fill, out var fill))
            {
                destination = fill;
                clipFrame = IntersectPaintViewports(paintFrame, fill);
                if (clipFrame.Width <= 0d || clipFrame.Height <= 0d)
                {
                    // This clip belongs to the sampled picture. The authored
                    // backing still paints within the shape's own frame.
                    if (image.BackingFill is not { } backing || image.Bytes is not { Length: > 0 }) return false;
                    backingOnly = backing;
                }
            }
            else
            {
                diagnosticSink?.Invoke(new OoxPdfDiagnostic("DOCX_UNSUPPORTED_IMAGE_FILL", OoxPdfSeverity.Warning,
                    "The picture fill rectangle is unusable; the whole picture frame is used.", image.PartName,
                    PageIndex: pageIndex, Feature: "picture fill rectangle", Fallback: "FullPictureFrame"));
            }
        }
        if (crop.IsEmpty && destination == paintFrame && !hasFlip && !rotates)
        {
            return RenderImageCore(image, x, y, width, height, paintFrame, null, graphics, pageImages, diagnosticSink,
                pageIndex, cancellationToken, imageCache, ref imageIndex, svgTextFonts);
        }
        double sourceWidth = destination.Width / (1d - crop.Left - crop.Right);
        double sourceHeight = destination.Height / (1d - crop.Top - crop.Bottom);
        double sourceX = destination.X - crop.Left * sourceWidth;
        double sourceY = destination.Y - crop.Bottom * sourceHeight;
        if (backingOnly is null && (!crop.IsUsable || !double.IsFinite(sourceWidth) || !double.IsFinite(sourceHeight) ||
            !double.IsFinite(sourceX) || !double.IsFinite(sourceY)))
        {
            diagnosticSink?.Invoke(new OoxPdfDiagnostic("DOCX_UNSUPPORTED_IMAGE_CROP", OoxPdfSeverity.Warning,
                "The picture source rectangle is unusable; the uncropped image is retained.", image.PartName,
                PageIndex: pageIndex, Feature: "image crop", Fallback: "UncroppedImage"));
            (sourceX, sourceY, sourceWidth, sourceHeight) = destination;
            if (destination == paintFrame && !hasFlip && !rotates)
            {
                return RenderImageCore(image, x, y, width, height, paintFrame, null, graphics, pageImages, diagnosticSink,
                    pageIndex, cancellationToken, imageCache, ref imageIndex, svgTextFonts);
            }
        }
        graphics.SaveState();
        try
        {
            double radians = rotates ? -(image.RotationDegrees % 360d) * Math.PI / 180d : 0d;
            double cos = Math.Cos(radians), sin = Math.Sin(radians);
            double centerX = paintX + paintWidth / 2d, centerY = paintY + paintHeight / 2d;
            if (!rotates && hasFlip)
                graphics.ClipRectangle(paintX, paintY, paintWidth, paintHeight);
            if (rotates && lineFrame is { IsUsable: true } line)
            {
                // Paragraph clipping stays in page space; the picture viewport rotates.
                double rotatedWidth = Math.Abs(cos) * paintWidth + Math.Abs(sin) * paintHeight;
                graphics.ClipRectangle(centerX - rotatedWidth / 2d, line.Bottom, rotatedWidth, line.Height);
            }
            if (hasFlip || rotates)
            {
                double sx = image.FlipHorizontal ? -1d : 1d, sy = image.FlipVertical ? -1d : 1d;
                double a = cos * sx, b = rotates ? sin * sx : 0d, c = rotates ? -sin * sy : 0d, d = cos * sy;
                graphics.Transform(a, b, c, d, centerX - a * centerX - c * centerY, centerY - b * centerX - d * centerY);
            }
            if (backingOnly is { } visibleBacking)
            {
                PaintDrawingBacking(graphics, paintFrame, visibleBacking);
                return true;
            }
            PdfRectangle? imageClip = rotates || !hasFlip || clipFrame != paintFrame ? clipFrame : null;
            return RenderImageCore(image, sourceX, sourceY, sourceWidth, sourceHeight, paintFrame, imageClip, graphics, pageImages,
                diagnosticSink, pageIndex, cancellationToken, imageCache, ref imageIndex, svgTextFonts);
        }
        finally { graphics.RestoreState(); }
    }

    private static bool TryResolvePictureFill(PdfRectangle frame, DocxPictureRectangle fill, out PdfRectangle destination)
    {
        destination = default;
        if (!fill.IsUsable) return false;
        var (x, y, width, height) = frame;
        destination = new PdfRectangle(x + width * fill.Left, y + height * fill.Bottom,
            width * (1d - fill.Left - fill.Right), height * (1d - fill.Top - fill.Bottom));
        return double.IsFinite(destination.X) && double.IsFinite(destination.Y) &&
            destination.Width > 0d && destination.Height > 0d &&
            double.IsFinite(destination.X + destination.Width) && double.IsFinite(destination.Y + destination.Height);
    }

    private static PdfRectangle? ResolveRotatedPictureFrame(DocxInlineImage image, PdfRectangle frame)
    {
        if (image.RotationDegrees == 0d || !double.IsFinite(image.RotationDegrees) ||
            image.PictureFrame is not { IsUsable: true } source) return null;
        var (x, y, width, height) = frame;
        if (image.UsesTransposedInlineExtent)
        {
            double offset = (width - height) / 2d;
            return new PdfRectangle(x + offset, y - offset, height, width);
        }
        double scale = Math.Min(width / source.Width, height / source.Height);
        double paintWidth = source.Width * scale, paintHeight = source.Height * scale;
        double paintY = y + height - paintHeight;
        if (!double.IsFinite(x) || !double.IsFinite(paintY) || !double.IsFinite(paintWidth) ||
            !double.IsFinite(paintHeight) || paintWidth <= 0d || paintHeight <= 0d) return null;
        return new PdfRectangle(x, paintY, paintWidth, paintHeight);
    }

    private static bool RenderImageCore(DocxInlineImage image, double x, double y, double width, double height,
        PdfRectangle paintFrame, PdfRectangle? imageClip,
        PdfGraphicsBuilder graphics, List<PdfImageResource> pageImages, Action<OoxPdfDiagnostic>? diagnosticSink,
        int pageIndex, CancellationToken cancellationToken, Dictionary<string, PdfImageXObject?> imageCache, ref int imageIndex,
        IReadOnlyDictionary<FontRequest, PptxRenderer.SvgTextFont?>? svgTextFonts)
    {
        if (image.InlineArrow is { } arrow)
        {
            PaintInlineArrow(graphics, paintFrame, arrow, paintFrame.Width / image.WidthPoints);
            return true;
        }
        if (image.InlineRectangleFill is { } rectangle)
        {
            PaintDrawingBacking(graphics, paintFrame, (rectangle, 1d));
            return true;
        }
        PdfGraphicsBuilder.ContentMark? beforeBacking = null;
        if (image.BackingFill is { } backing)
        {
            beforeBacking = graphics.MarkContent();
            PaintDrawingBacking(graphics, paintFrame, backing);
        }
        // The frame fill and the blip share placement. Only the blip is
        // clipped to the sampled destination within that frame.
        if (imageClip is { } clip) graphics.ClipRectangle(clip.X, clip.Y, clip.Width, clip.Height);

        if (image.Bytes is { } bytes && image.ContentType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase))
        {
            Action<OoxPdfDiagnostic>? svgSink = diagnosticSink is null ? null : diagnostic =>
                diagnosticSink(image.RasterFallback is not null && diagnostic.Severity == OoxPdfSeverity.Error && diagnostic.Fallback == "Ignored"
                    ? diagnostic with { Severity = OoxPdfSeverity.Warning, Fallback = "RasterImage", Message = diagnostic.Message + " The authored raster preview is used." }
                    : diagnostic);
            if (PptxRenderer.TryRenderSvgImage(graphics, x, y, width, height, bytes, svgSink, pageIndex, image.PartName,
                cancellationToken, svgTextFonts, image.Opacity, hasRasterPreview: image.RasterFallback is not null)) return true;
            if (image.RasterFallback is not { } preview) return RetainFailedImageFallback();
            image = preview;
        }
        PdfImageXObject? resource = CreateImage(image, imageCache, diagnosticSink, pageIndex, cancellationToken);
        if (resource is null) return RetainFailedImageFallback();
        string name = "Im" + imageIndex++;
        graphics.DrawImage(name, x, y, width, height, image.Opacity);
        pageImages.Add(new PdfImageResource(name, resource));
        return true;

        bool RetainFailedImageFallback()
        {
            // A missing or unreadable image still owns its existing empty frame.
            if (beforeBacking is { } mark) graphics.TruncateContent(mark);
            return false;
        }
    }

    private static void PaintInlineArrow(PdfGraphicsBuilder graphics, PdfRectangle frame, DocxInlineArrow arrow, double scale)
    {
        var (x, y, width, height) = frame;
        double shoulder = x + width * .75d;
        double shaftBottom = y + height * .25d;
        double shaftTop = y + height * .75d;
        graphics.SaveState();
        try
        {
            graphics.AppendPolygonPath([(shoulder, y + height), (shoulder, shaftTop), (x, shaftTop),
                (x, shaftBottom), (shoulder, shaftBottom), (shoulder, y), (x + width, y + height / 2d)]);
            if (arrow.Fill is { } fill) graphics.SetFillRgb(fill.Red, fill.Green, fill.Blue);
            if (arrow.Stroke is { } stroke)
            {
                graphics.SetStrokeRgb(stroke.Red, stroke.Green, stroke.Blue);
                graphics.SetLineWidth(arrow.StrokeWidth * scale);
                graphics.SetLineJoin(0);
                if (arrow.Fill is not null) graphics.FillAndStrokeCurrentPathEvenOdd();
                else graphics.StrokeCurrentPath();
            }
            else graphics.FillCurrentPathEvenOdd();
        }
        finally { graphics.RestoreState(); }
    }

    private static void PaintDrawingGradientBacking(PdfGraphicsBuilder graphics, PdfRectangle frame,
        (bool Vertical, RgbColor Start, RgbColor End) gradient)
    {
        if (frame.Width <= 0d || frame.Height <= 0d) return;

        graphics.SaveState();
        graphics.ClipRectangle(frame.X, frame.Y, frame.Width, frame.Height);
        double centerX = frame.X + frame.Width / 2d;
        double centerY = frame.Y + frame.Height / 2d;
        var (_, start, end) = gradient;
        graphics.PaintAxialShading(
            gradient.Vertical ? centerX : frame.X,
            gradient.Vertical ? frame.Y + frame.Height : centerY,
            gradient.Vertical ? centerX : frame.X + frame.Width,
            gradient.Vertical ? frame.Y : centerY,
            [new(0d, start.Red, start.Green, start.Blue), new(1d, end.Red, end.Green, end.Blue)]);
        graphics.RestoreState();
    }

    private static void PaintDrawingBacking(PdfGraphicsBuilder graphics, PdfRectangle frame,
        (RgbColor Color, double Alpha) backing, PdfRectangle? clip = null)
    {
        if (frame.Width <= 0d || frame.Height <= 0d || clip is { Width: <= 0d } or { Height: <= 0d })
            return;

        graphics.SaveState();
        if (clip is { } viewport)
            graphics.ClipRectangle(viewport.X, viewport.Y, viewport.Width, viewport.Height);
        if (backing.Alpha < 1d) graphics.SetAlpha(backing.Alpha, 1d);
        graphics.SetFillRgb(backing.Color.Red, backing.Color.Green, backing.Color.Blue);
        graphics.FillRectangle(frame.X, frame.Y, frame.Width, frame.Height);
        graphics.RestoreState();
    }
}
