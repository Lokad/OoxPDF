using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using System.Globalization;
using System.Text.RegularExpressions;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static bool TryRenderPicture(
        PptxSceneNode picture,
        PptxRenderContext context,
        PdfGraphicsBuilder graphics,
        GroupTransform transform,
        List<PdfImageResource> images,
        ref int index,
        string? sourcePartName)
    {
        if (picture.Picture is null || picture.Bounds is null)
        {
            return false;
        }

        if (picture.Picture.TargetPartName is null)
        {
            context.DiagnosticSink?.Invoke(new OoxPdfDiagnostic(
                "IMAGE_MISSING_RELATIONSHIP", OoxPdfSeverity.Error,
                "Picture image relationship could not be resolved and the image was ignored.",
                sourcePartName ?? context.SceneSlide.PartName, SlideIndex: context.SlideNumber,
                Feature: "image", Fallback: "Ignored"));
            return false;
        }

        ShapeBounds bounds = ToShapeBounds(picture.Bounds);
        return TryRenderPicture(
            context.Document,
            graphics,
            context.DiagnosticSink,
            context.SlideNumber,
            transform,
            images,
            context.ImageCache,
            ref index,
            picture.Picture.TargetPartName,
            picture.Picture.Resource,
            bounds,
            ToCropRect(picture.Picture.Crop),
            ToFillRect(picture.Picture.Fill),
            picture.Picture.Alpha,
            picture.Picture.Recolor,
            ToLineStyle(picture.Picture.Line),
            ToDrawingOuterShadow(picture.Picture.OuterShadow, picture, bounds, HasPictureTransform(bounds)),
            picture.Picture,
            context.CancellationToken, context.SvgTextFonts);
    }

    private static bool TryRenderPicture(
        PptxDocument document,
        PdfGraphicsBuilder graphics,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        int slideIndex,
        GroupTransform transform,
        List<PdfImageResource> images,
        Dictionary<string, RasterPicture>? imageCache,
        ref int index,
        string targetPartName,
        PptxSceneImageResource? imageResource,
        ShapeBounds rawBounds,
        CropRect crop,
        FillRect fillRect,
        double alpha,
        PptxSceneImageRecolor recolor,
        LineStyle line,
        OuterShadow? outerShadow,
        PptxScenePicture geometry,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<FontRequest, SvgTextFont?>? svgTextFonts)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (imageResource is null)
        {
            diagnosticSink?.Invoke(new OoxPdfDiagnostic(
                "IMAGE_MISSING_PART",
                OoxPdfSeverity.Error,
                "Referenced image part was missing and the image was ignored.",
                targetPartName,
                PageIndex: null,
                SlideIndex: slideIndex,
                Feature: "image",
                Fallback: "Ignored"));
            return false;
        }

        string preset = geometry.Preset;
        bool supportedGeometry = !geometry.HasCustomGeometry && CanClipPresetFill(preset);
        if (!supportedGeometry)
        {
            diagnosticSink?.Invoke(new OoxPdfDiagnostic("PPTX_PICTURE_GEOMETRY_UNSUPPORTED", OoxPdfSeverity.Warning,
                "Picture shape geometry is unsupported; its rectangular frame is retained.", targetPartName,
                SlideIndex: slideIndex, Feature: "picture geometry", Fallback: "Rectangular frame"));
            preset = "rect";
        }
        ShapeBounds transformedBounds = transform.Apply(rawBounds);
        double x = OoxUnits.EmuToPoints(transformedBounds.X);
        double yTop = OoxUnits.EmuToPoints(transformedBounds.Y);
        double width = OoxUnits.EmuToPoints(transformedBounds.Width);
        double height = OoxUnits.EmuToPoints(transformedBounds.Height);
        double y = document.SlideHeightPoints - yTop - height;
        bool hasTransform = HasPictureTransform(transformedBounds);
        RenderPictureOuterShadow(document, graphics, transformedBounds, x, y, width, height, hasTransform, outerShadow,
            images, ref index, preset, geometry.PresetAdjustments, cancellationToken, supportedGeometry);
        PptxSceneFillStyle backing = geometry.BackingFill;
        bool hasBacking = backing is { HasFill: true, Alpha: > 0d };
        if (hasBacking)
        {
            // The shape paint sits beneath the blip and has its own opacity.
            graphics.SaveState();
            ClipSlideBoundsEvenOdd(document, graphics);
            if (hasTransform)
                ApplyShapeTransform(graphics, x, y, width, height, transformedBounds);
            if (backing.Alpha < 0.999d)
                graphics.SetAlpha(backing.Alpha, 1d);
            graphics.SetFillRgb(backing.Color.Red, backing.Color.Green, backing.Color.Blue);
            DrawPresetFill(graphics, preset, x, y, width, height, geometry.PresetAdjustments);
            graphics.RestoreState();
        }

        if (imageResource.ContentType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase))
        {
            if (recolor.Kind != PptxSceneImageRecolorKind.None && alpha > 0d)
                diagnosticSink?.Invoke(UnsupportedImageRecolor(targetPartName, slideIndex,
                    "PPTX image recolor cannot be applied to embedded SVG; its original vector colors are retained."));
            bool rendered = TryRenderSvgPicture(graphics, document, transformedBounds, imageResource.Bytes, crop, fillRect, diagnosticSink, slideIndex, targetPartName, cancellationToken, preset, geometry.PresetAdjustments, svgTextFonts, alpha);
            StrokePictureFrame(document, graphics, transformedBounds, x, y, width, height, line, hasTransform, preset, geometry.PresetAdjustments);
            return rendered || line.HasLine;
        }

        (crop, fillRect) = FitSourceIntersection(crop, fillRect);
        PdfImageXObject? image = PrepareRasterPicture(imageResource, recolor, imageCache,
            diagnosticSink, slideIndex, cancellationToken, ref crop);
        if (image is null)
        {
            return false;
        }

        string name = "Im" + index++;
        var (imageX, imageY, imageWidth, imageHeight) = ResolvePresetPictureDestination(
            fillRect, preset, x, y, width, height);
        bool transparent = alpha < 0.999d;
        if (hasTransform)
        {
            graphics.SaveState();
            ClipSlideBoundsEvenOdd(document, graphics);
            ApplyShapeTransform(graphics, x, y, width, height, transformedBounds);
        }

        if (transparent)
        {
            graphics.SaveState();
            graphics.SetAlpha(alpha, 1d);
        }

        graphics.SaveState();
        double clipX = imageX;
        double clipY = imageY;
        double clipWidth = imageWidth;
        double clipHeight = imageHeight;
        if (preset == "rect" && fillRect.HasOutset)
        {
            // Rectangles normally use the destination itself as the picture clip.
            // An outset changes the sampling matrix, while the frame stays fixed.
            clipX = Math.Max(imageX, x);
            clipY = Math.Max(imageY, y);
            clipWidth = Math.Min(imageX + imageWidth, x + width) - clipX;
            clipHeight = Math.Min(imageY + imageHeight, y + height) - clipY;
        }
        bool paintImage = clipWidth > 0d && clipHeight > 0d && (hasTransform ||
            TryIntersectWithSlideBounds(clipX, clipY, clipWidth, clipHeight, document, out clipX, out clipY, out clipWidth, out clipHeight));
        if (paintImage)
        {
            // Source crop/fill controls image sampling. The authored mask belongs
            // to the picture frame, in the same transformed coordinate system.
            if (preset != "rect")
                ClipToPresetShape(graphics, preset, x, y, width, height, geometry.PresetAdjustments);
            graphics.ClipRectangleEvenOdd(clipX, clipY, clipWidth, clipHeight);
            if (crop.IsEmpty)
            {
                graphics.DrawImage(name, imageX, imageY, imageWidth, imageHeight);
            }
            else
            {
                graphics.DrawImageCropped(name, imageX, imageY, imageWidth, imageHeight, crop.Left, crop.Top, crop.Right, crop.Bottom);
            }
        }

        graphics.RestoreState();

        if (transparent)
        {
            graphics.RestoreState();
        }

        if (hasTransform)
        {
            graphics.RestoreState();
        }

        if (paintImage)
        {
            images.Add(new PdfImageResource(name, image));
        }
        else if ((hasTransform && preset != "rect") || !PictureOutlineMayIntersectSlide(document, x, y, width, height, line, preset))
        {
            // The backing already painted in the object frame, independently of the raster inset.
            return supportedGeometry && preset == "rect" && !hasTransform && hasBacking &&
                TryIntersectWithSlideBounds(x, y, width, height, document, out _, out _, out _, out _);
        }

        StrokePictureFrame(document, graphics, transformedBounds, x, y, width, height, line, hasTransform, preset, geometry.PresetAdjustments);
        // A nonrectangular outline's bounds can meet the slide without the
        // actual path reaching it. Keep the existing hyperlink admission.
        return paintImage || preset == "rect";
    }

    private static bool PictureOutlineMayIntersectSlide(
        PptxDocument document, double x, double y, double width, double height, LineStyle line, string preset)
    {
        if (!line.HasLine || line.Alpha <= 0d)
            return false;

        // An inset image can miss the slide while the picture outline reaches it.
        // For rectangles, a slide wholly inside the frame misses its outer band.
        double stroke = line.Width;
        return TryIntersectWithSlideBounds(x - stroke, y - stroke, width + 2d * stroke, height + 2d * stroke, document,
                   out _, out _, out _, out _) &&
            (preset != "rect" || !(x <= 0d && y <= 0d && x + width >= document.SlideWidthPoints && y + height >= document.SlideHeightPoints));
    }

    private static bool HasPictureTransform(ShapeBounds bounds) =>
        Math.Abs(bounds.RotationDegrees) > 0.001d || bounds.FlipHorizontal || bounds.FlipVertical;

    private static void RenderPictureOuterShadow(
        PptxDocument document,
        PdfGraphicsBuilder graphics,
        ShapeBounds bounds,
        double x,
        double y,
        double width,
        double height,
        bool transformed,
        OuterShadow? outerShadow,
        List<PdfImageResource> images,
        ref int imageIndex,
        string preset,
        IReadOnlyDictionary<string, double> adjustments,
        CancellationToken cancellationToken,
        bool supportsRectangularContour)
    {
        if (outerShadow is not { } shadow)
        {
            return;
        }

        graphics.SaveState();
        ClipSlideBoundsEvenOdd(document, graphics);
        if (transformed)
        {
            ApplyShapeTransform(graphics, x, y, width, height, bounds);
        }

        if (shadow.BlurRadius > 0d)
        {
            DrawRasterOuterShadow(graphics, x, y, width, height, shadow, images, ref imageIndex,
                preset, adjustments, cancellationToken, supportsRectangularContour);
        }
        else
        {
            DrawOuterShadow(graphics, preset, x, y, width, height, shadow, adjustments);
        }

        graphics.RestoreState();
    }

    private static void StrokePictureFrame(
        PptxDocument document,
        PdfGraphicsBuilder graphics,
        ShapeBounds bounds,
        double x,
        double y,
        double width,
        double height,
        LineStyle line,
        bool transformed,
        string preset,
        IReadOnlyDictionary<string, double> adjustments)
    {
        if (!line.HasLine)
        {
            return;
        }

        if (transformed)
        {
            graphics.SaveState();
            ClipSlideBoundsEvenOdd(document, graphics);
            ApplyShapeTransform(graphics, x, y, width, height, bounds);
        }
        else
        {
            ClipSlideBoundsEvenOdd(document, graphics);
        }

        bool transparentStroke = line.Alpha < 0.999d;
        if (transparentStroke)
        {
            graphics.SaveState();
            graphics.SetAlpha(1d, line.Alpha);
        }

        graphics.SetStrokeRgb(line.Color.Red, line.Color.Green, line.Color.Blue);
        graphics.SetLineWidth(line.Width);
        if (line.DashPattern is { Count: > 0 })
        {
            graphics.SetLineDash(line.DashPattern);
        }

        if (line.Cap is { } cap)
        {
            graphics.SetLineCap(cap);
        }

        bool restoreMiter = ApplyShapeStrokeJoin(graphics, line.Join, line.MiterLimit);

        double outlineOutset = line.Width / 2d;
        // Office's picture outline surrounds the frame: its centerline grows
        // by half the authored width on each side, including nonrectangular masks.
        StrokePresetShape(graphics, preset, x - outlineOutset, y - outlineOutset,
            width + line.Width, height + line.Width, adjustments);

        if (restoreMiter)
        {
            graphics.RestoreState();
        }

        if (line.DashPattern is { Count: > 0 })
        {
            graphics.ClearLineDash();
        }

        if (line.Cap is not null)
        {
            graphics.SetLineCap(0);
        }

        if (line.Join is not null)
        {
            graphics.SetLineJoin(0);
        }

        if (transparentStroke)
        {
            graphics.RestoreState();
        }

        if (transformed)
        {
            graphics.RestoreState();
        }
    }

    private static ShapeBounds ToShapeBounds(PptxSceneBounds bounds)
    {
        return new ShapeBounds(
            bounds.XEmu,
            bounds.YEmu,
            bounds.WidthEmu,
            bounds.HeightEmu,
            bounds.RotationDegrees,
            bounds.FlipHorizontal,
            bounds.FlipVertical);
    }

    private static CropRect ToCropRect(PptxSceneRect rect)
    {
        return new CropRect(rect.Left, rect.Top, rect.Right, rect.Bottom);
    }

    private static FillRect ToFillRect(PptxSceneRect rect)
    {
        return new FillRect(rect.Left, rect.Top, rect.Right, rect.Bottom);
    }

    private static (CropRect Crop, FillRect Fill) FitSourceIntersection(CropRect crop, FillRect fill)
    {
        if (crop.Left >= 0d && crop.Top >= 0d && crop.Right >= 0d && crop.Bottom >= 0d)
            return (crop, fill);

        // Keep the source-to-destination mapping and leave the part outside
        // the intrinsic image unpainted.
        var (left, right) = FitAxis(crop.Left, crop.Right, fill.Left, fill.Right);
        var (top, bottom) = FitAxis(crop.Top, crop.Bottom, fill.Top, fill.Bottom);
        return (new(Math.Max(0d, crop.Left), Math.Max(0d, crop.Top), Math.Max(0d, crop.Right), Math.Max(0d, crop.Bottom)),
            new(left, top, right, bottom));

        static (double Start, double End) FitAxis(double cropStart, double cropEnd, double fillStart, double fillEnd)
        {
            double fillSpan = 1d - fillStart - fillEnd;
            if ((cropStart >= 0d && cropEnd >= 0d) || fillSpan <= 0d)
                return (fillStart, fillEnd);
            double scale = fillSpan / (1d - cropStart - cropEnd);
            return (fillStart + Math.Max(0d, -cropStart) * scale, fillEnd + Math.Max(0d, -cropEnd) * scale);
        }
    }

    private static RasterPicture GetOrCreateImage(
        PptxSceneImageResource imageResource,
        PptxSceneImageRecolor recolor,
        Dictionary<string, RasterPicture>? imageCache,
        CancellationToken cancellationToken)
    {
        string cacheKey = imageResource.PartName + "\u001f" + ImageRecolorCacheKey(recolor);
        if (imageCache is not null && imageCache.TryGetValue(cacheKey, out RasterPicture? cached))
        {
            return cached;
        }

        RasterPicture image = DecodeRasterPicture(imageResource.PartName, imageResource.ContentType, imageResource.Bytes,
            recolor, cancellationToken);
        imageCache?.TryAdd(cacheKey, image);
        return image;
    }

    private static RasterPicture DecodeRasterPicture(
        string partName,
        string contentType,
        byte[] bytes,
        PptxSceneImageRecolor recolor,
        CancellationToken cancellationToken)
    {
        try
        {
            if (IsNoImageRecolor(recolor))
            {
                return new(OoxImageDecoder.Decode(contentType, bytes, cancellationToken));
            }

            if (OoxImageDecoder.IsJpegContentType(contentType))
            {
                JpegInfo info = JpegInfo.Read(bytes);
                if (info.IsBaselineDct && info.ComponentCount is 1 or 3)
                {
                    try
                    {
                        return new(RecolorImage());
                    }
                    catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or IndexOutOfRangeException)
                    {
                    }
                }

                string message = $"PPTX {ImageRecolorKindName()} image recolor could not be applied to {contentType} {info.FrameProfileName} image data and was ignored.";
                return new(OoxImageDecoder.CreateJpegPassthrough(bytes, info),
                    slideIndex => UnsupportedImageRecolor(partName, slideIndex, message));
            }

            return new(RecolorImage());
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException)
        {
            string message = $"Image '{contentType}' could not be rendered and was ignored: {ex.Message}";
            return new(null, slideIndex => new OoxPdfDiagnostic(
                "IMAGE_UNSUPPORTED_FORMAT",
                OoxPdfSeverity.Error,
                message,
                partName,
                PageIndex: null,
                SlideIndex: slideIndex,
                Feature: contentType,
                Fallback: "Ignored"));
        }

        PdfImageXObject RecolorImage()
        {
            using DecodedPixels decoded = OoxImageDecoder.DecodePixelsOwned(contentType, bytes, cancellationToken);
            RecolorOwnedPixels(decoded.Rgb, recolor, cancellationToken);
            return PdfImageXObject.RgbPng(decoded.Width, decoded.Height, decoded.Rgb, decoded.Alpha, cancellationToken);
        }

        string ImageRecolorKindName()
        {
            return recolor.Kind switch
            {
                PptxSceneImageRecolorKind.Luminance => "luminance",
                PptxSceneImageRecolorKind.Duotone => "duotone",
                PptxSceneImageRecolorKind.Grayscale => "grayscale",
                PptxSceneImageRecolorKind.BiLevel => "bi-level",
                _ => "none"
            };
        }
    }

    private static PdfImageXObject? CreateCroppedRgbImage(
        int width,
        int height,
        byte[] rgb,
        byte[]? alpha,
        PptxSceneImageRecolor recolor,
        CropRect crop,
        CancellationToken cancellationToken)
    {
        var (left, right) = ResolveCropAxis(width, crop.Left, crop.Right);
        var (top, bottom) = ResolveCropAxis(height, crop.Top, crop.Bottom);

        left = Math.Clamp(left, 0, width);
        top = Math.Clamp(top, 0, height);
        right = Math.Clamp(right, left + 1, width);
        bottom = Math.Clamp(bottom, top + 1, height);

        int croppedWidth = right - left;
        int croppedHeight = bottom - top;
        if (croppedWidth <= 0 || croppedHeight <= 0)
        {
            return null;
        }

        cancellationToken.ThrowIfCancellationRequested();
        using IMemoryReservation? storage = OoxMemory.Reserve(OoxConversionBudget.Current?.Memory,
            checked((long)croppedWidth * croppedHeight * (alpha is null ? 3 : 4)));
        cancellationToken.ThrowIfCancellationRequested();
        byte[] croppedRgb = new byte[croppedWidth * croppedHeight * 3];
        byte[]? croppedAlpha = alpha is null ? null : new byte[croppedWidth * croppedHeight];
        for (int y = 0; y < croppedHeight; y++)
        {
            if ((y & 255) == 0) { cancellationToken.ThrowIfCancellationRequested(); }
            int sourceY = top + y;
            Buffer.BlockCopy(rgb, (sourceY * width + left) * 3, croppedRgb, y * croppedWidth * 3, croppedWidth * 3);
            if (alpha is not null && croppedAlpha is not null)
            {
                Buffer.BlockCopy(alpha, sourceY * width + left, croppedAlpha, y * croppedWidth, croppedWidth);
            }
        }
        RecolorOwnedPixels(croppedRgb, recolor, cancellationToken);
        return PdfImageXObject.RgbPng(croppedWidth, croppedHeight, croppedRgb, croppedAlpha, cancellationToken);

        static (int Start, int End) ResolveCropAxis(int length, double startInset, double endInset)
        {
            double start = Math.Clamp(startInset, 0d, 1d);
            double end = Math.Clamp(endInset, 0d, 1d);
            int outwardStart = (int)Math.Floor(length * start);
            int outwardEnd = (int)Math.Ceiling(length * (1d - end));
            int first = ResolvePixelInset(start, length) ?? outwardStart;
            int last = ResolvePixelInset(end, length) is int endPixel ? length - endPixel : outwardEnd;
            if (first < last)
                return (first, last);

            return (outwardStart, outwardEnd);
        }

        static int? ResolvePixelInset(double ratio, int length)
        {
            const double percentageUnits = 100000d;
            double authored = Math.Round(ratio * percentageUnits);
            double pixel = Math.Round(ratio * length);
            // A pixel edge can round to either nearest DrawingML unit at a tie.
            // Finer authored percentages and axes with ambiguous edges keep their fractional crop.
            return length <= percentageUnits && ratio == authored / percentageUnits &&
                2d * Math.Abs(authored * length - pixel * percentageUnits) <= length
                ? (int)pixel : null;
        }
    }

    // Every caller supplies fresh private decoded/cropped planes. Recolor those
    // pixels under their existing owner; never mutate the encoded source/cache.
    private static void RecolorOwnedPixels(byte[] rgb, PptxSceneImageRecolor recolor, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (IsNoImageRecolor(recolor))
        {
            return;
        }

        const double Midpoint = 127.5d;
        double brightness = recolor.Brightness;
        double contrast = recolor.Contrast;
        bool usesExtremeContrastFallback = Math.Abs(contrast) == 1d;
        double contrastGain = usesExtremeContrastFallback ? 0d :
            contrast < 0d ? 1d + contrast : 1d / (1d - contrast);
        double brightnessOffset = brightness * Midpoint * (1d + contrastGain);

        for (int i = 0; i < rgb.Length; i += 3)
        {
            if (i % 12288 == 0) { cancellationToken.ThrowIfCancellationRequested(); }
            double red = rgb[i];
            double green = rgb[i + 1];
            double blue = rgb[i + 2];
            if (recolor.Kind == PptxSceneImageRecolorKind.Luminance)
            {
                rgb[i] = ApplyBrightnessContrast(red);
                rgb[i + 1] = ApplyBrightnessContrast(green);
                rgb[i + 2] = ApplyBrightnessContrast(blue);
                continue;
            }

            double luma = (0.2126d * red + 0.7152d * green + 0.0722d * blue) / 255d;
            if (recolor.Kind == PptxSceneImageRecolorKind.Grayscale)
            {
                byte gray = PptxColorResolver.ToByte(luma * 255d);
                rgb[i] = gray;
                rgb[i + 1] = gray;
                rgb[i + 2] = gray;
                continue;
            }

            if (recolor.Kind == PptxSceneImageRecolorKind.BiLevel)
            {
                byte value = luma >= recolor.Threshold ? (byte)255 : (byte)0;
                rgb[i] = value;
                rgb[i + 1] = value;
                rgb[i + 2] = value;
                continue;
            }

            rgb[i] = Interpolate(recolor.Dark.Red, recolor.Light.Red, luma);
            rgb[i + 1] = Interpolate(recolor.Dark.Green, recolor.Light.Green, luma);
            rgb[i + 2] = Interpolate(recolor.Dark.Blue, recolor.Light.Blue, luma);
        }

        byte ApplyBrightnessContrast(double channel)
        {
            // PowerPoint's finite contrast gain pivots around mid-gray and
            // also scales the brightness offset.
            if (!usesExtremeContrastFallback)
            {
                double value = contrastGain * (channel - Midpoint) + Midpoint + brightnessOffset;
                return PptxColorResolver.ToByte(Math.Clamp(value, 0d, 255d));
            }

            // Preserve the established behavior at the unmeasured endpoints.
            double endpointValue = contrast > 0d && channel >= Midpoint ? 1d : 0d;
            endpointValue = brightness < 0d ? endpointValue * (1d + brightness) : endpointValue + brightness;
            return PptxColorResolver.ToByte(endpointValue * 255d);
        }
    }

    private static bool IsNoImageRecolor(PptxSceneImageRecolor recolor)
    {
        return recolor.Kind == PptxSceneImageRecolorKind.None;
    }

    private static OoxPdfDiagnostic UnsupportedImageRecolor(string? partName, int slideIndex, string message) =>
        new("PPTX_UNSUPPORTED_IMAGE_RECOLOR", OoxPdfSeverity.Warning,
            message, partName, SlideIndex: slideIndex, Feature: "image recolor", Fallback: "Original image");

    private static string ImageRecolorCacheKey(PptxSceneImageRecolor recolor)
    {
        return recolor.Kind switch
        {
            PptxSceneImageRecolorKind.Luminance => FormattableString.Invariant($"lum:{recolor.Brightness:R}:{recolor.Contrast:R}"),
            PptxSceneImageRecolorKind.Duotone => FormattableString.Invariant($"duo:{recolor.Dark.Red:X2}{recolor.Dark.Green:X2}{recolor.Dark.Blue:X2}:{recolor.Light.Red:X2}{recolor.Light.Green:X2}{recolor.Light.Blue:X2}"),
            PptxSceneImageRecolorKind.Grayscale => "gray",
            PptxSceneImageRecolorKind.BiLevel => FormattableString.Invariant($"bi:{recolor.Threshold:0.#####}"),
            _ => "none"
        };
    }

    private static byte Interpolate(byte from, byte to, double ratio)
    {
        return PptxColorResolver.ToByte(from + (to - from) * Math.Clamp(ratio, 0d, 1d));
    }

    private static PdfImageResource? PrepareShapePictureFill(
        ShapePictureFill fill,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        int slideIndex,
        Dictionary<string, RasterPicture>? imageCache,
        ref int imageIndex,
        CancellationToken cancellationToken)
    {
        if (fill.Resource is null)
        {
            diagnosticSink?.Invoke(new OoxPdfDiagnostic(
                "IMAGE_MISSING_PART",
                OoxPdfSeverity.Error,
                "Referenced image part was missing and the image was ignored.",
                fill.TargetPartName,
                PageIndex: null,
                SlideIndex: slideIndex,
                Feature: "image",
                Fallback: "Ignored"));
            return null;
        }

        RasterPicture result = GetOrCreateImage(fill.Resource, fill.Recolor, imageCache, cancellationToken);
        result.ReportDiagnostic(diagnosticSink, slideIndex);
        return result.Image is { } image ? new PdfImageResource("Im" + imageIndex++, image) : null;
    }

    private static bool CanClipPresetFill(string preset)
    {
        return preset is "rect" or "ellipse" or "roundRect" or "heart" || HasPresetPolygonContour(preset);
    }

    private static (double X, double Y, double Width, double Height) ResolvePresetPictureDestination(
        FillRect fill, string? preset, double x, double y, double width, double height,
        double frameRotation = 0d)
    {
        double centerX = x + width / 2d;
        double centerY = y + height / 2d;
        if (preset == "heart")
        {
            // The cubic extrema define the bounding box used by a:fillRect.
            const double sideOutsetFraction = 0.0036453698232759d;
            const double topInsetFraction = 0.0123882090776197d;
            double sideOutset = width * sideOutsetFraction;
            x -= sideOutset;
            width += 2d * sideOutset;
            height *= 1d - topInsetFraction;
        }

        if (frameRotation != 0d)
        {
            PdfRectangle frame = TransformedRectangleBounds(new PdfRectangle(x, y, width, height),
                CenteredTransformMatrix(frameRotation, centerX, centerY, false, false));
            return fill.ResolveDestination(frame.X, frame.Y, frame.Width, frame.Height);
        }

        return fill.ResolveDestination(x, y, width, height);
    }

    private static void RenderShapePictureFill(
        PdfGraphicsBuilder graphics,
        List<PdfImageResource> images,
        PdfImageResource resource,
        ShapePictureFill fill,
        string preset,
        double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments,
        ShapeBounds sourceBounds,
        (PptxSceneCustomGeometry Geometry, PptxSceneCustomPath Path)? customMask = null)
    {
        double localRotation = sourceBounds.RotationDegrees % 360d;
        // The inverse turn runs after the shape's flips in its local frame.
        // A single local reflection reverses the sign of that turn.
        double undoTextureRotation = fill.KeepTextureOrientation && localRotation % 90d == 0d
            ? (sourceBounds.FlipHorizontal != sourceBounds.FlipVertical ? localRotation : -localRotation)
            : 0d;
        var (imageX, imageY, imageWidth, imageHeight) = ResolvePresetPictureDestination(
            fill.Fill, customMask is null && !fill.UsesGroupFrame ? preset : null,
            x, y, width, height, -undoTextureRotation);
        bool transparent = fill.Alpha < 0.999d;
        if (transparent)
        {
            graphics.SaveState();
            graphics.SetAlpha(fill.Alpha, 1d);
        }

        bool clippedToShape = customMask is not null || preset != "rect" || fill.Fill.HasOutset || undoTextureRotation != 0d;
        if (clippedToShape)
        {
            graphics.SaveState();
            if (customMask is { } mask)
            {
                ClipToCustomShape(graphics, mask.Geometry, mask.Path, x, y, width, height);
            }
            else
            {
                ClipToPresetShape(graphics, preset, x, y, width, height, adjustments);
            }
        }

        // The clip already exists in physical coordinates. The texture gets
        // its own basis while the enclosing shape and group keep their turns.
        if (undoTextureRotation != 0d)
        {
            var (a, b, c, d, e, f) = CenteredTransformMatrix(undoTextureRotation, x + width / 2d, y + height / 2d, false, false);
            graphics.Transform(a, b, c, d, e, f);
        }

        DrawImageFill(graphics, resource.ResourceName, imageX, imageY, imageWidth, imageHeight, fill.Crop);

        if (clippedToShape)
        {
            graphics.RestoreState();
        }

        if (transparent)
        {
            graphics.RestoreState();
        }

        images.Add(resource);
    }

    // Returns true for a stroked rectangular frame.
    private static bool StrokePresetShape(PdfGraphicsBuilder graphics, string preset,
        double x, double y, double width, double height, IReadOnlyDictionary<string, double>? adjustments)
    {
        if (preset == "ellipse") graphics.StrokeEllipse(x, y, width, height);
        else if (preset == "roundRect")
            graphics.StrokeRoundedRectangle(x, y, width, height, ReadRoundRectangleRadius(adjustments, width, height));
        else if (TryAppendPresetPath(graphics, preset, x, y, width, height, adjustments, forStroke: true))
        {
            graphics.StrokeCurrentPath();
        }
        else if (TryCreatePresetPolygonPoints(preset, x, y, width, height, adjustments, out (double X, double Y)[] points))
            graphics.StrokePolygon(points);
        else
        {
            graphics.StrokeRectangle(x, y, width, height);
            return true;
        }

        return false;
    }

    private static void ClipToPresetShape(
        PdfGraphicsBuilder graphics,
        string preset,
        double x,
        double y,
        double width,
        double height,
        IReadOnlyDictionary<string, double>? presetAdjustments)
    {
        if (preset == "ellipse")
        {
            graphics.ClipEllipse(x, y, width, height);
        }
        else if (preset == "roundRect")
        {
            graphics.ClipRoundedRectangle(x, y, width, height, ReadRoundRectangleRadius(presetAdjustments, width, height));
        }
        else if (TryAppendPresetPath(graphics, preset, x, y, width, height, presetAdjustments))
        {
            graphics.ClipCurrentPath(evenOdd: true);
        }
        else if (TryCreatePresetPolygonPoints(preset, x, y, width, height, presetAdjustments, out (double X, double Y)[] polygonPoints))
        {
            graphics.ClipPolygon(polygonPoints);
        }
        else
        {
            graphics.ClipRectangle(x, y, width, height);
        }
    }

    private static void DrawImageFill(PdfGraphicsBuilder graphics, string imageName, double x, double y, double width, double height, CropRect crop)
    {
        if (crop.IsEmpty)
        {
            graphics.DrawImage(imageName, x, y, width, height);
        }
        else
        {
            // The source crop scales up the full image. Keep the visible
            // portion inside the destination fill rectangle.
            graphics.SaveState();
            graphics.ClipRectangleEvenOdd(x, y, width, height);
            graphics.DrawImageCropped(imageName, x, y, width, height, crop.Left, crop.Top, crop.Right, crop.Bottom);
            graphics.RestoreState();
        }
    }
}
