using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static void DrawOuterShadow(
        PdfGraphicsBuilder graphics,
        double x,
        double y,
        double width,
        double height,
        OuterShadow shadow)
    {
        graphics.SaveState();
        graphics.SetAlpha(shadow.Alpha, 1d);
        graphics.SetFillRgb(shadow.Color.Red, shadow.Color.Green, shadow.Color.Blue);
        graphics.FillRectangleEvenOdd(x + shadow.OffsetX, y + shadow.OffsetY, width, height);
        graphics.RestoreState();
    }

    private static void DrawOuterShadow(
        PdfGraphicsBuilder graphics,
        string preset,
        double x,
        double y,
        double width,
        double height,
        OuterShadow shadow,
        IReadOnlyDictionary<string, double>? presetAdjustments)
    {
        graphics.SaveState();
        graphics.SetAlpha(shadow.Alpha, 1d);
        graphics.SetFillRgb(shadow.Color.Red, shadow.Color.Green, shadow.Color.Blue);
        DrawPresetFill(graphics, preset, x + shadow.OffsetX, y + shadow.OffsetY, width, height, presetAdjustments);
        graphics.RestoreState();
    }

    private static void DrawRasterOuterShadow(
        PdfGraphicsBuilder graphics,
        double x,
        double y,
        double width,
        double height,
        OuterShadow shadow,
        List<PdfImageResource> images,
        ref int imageIndex,
        string preset,
        IReadOnlyDictionary<string, double>? presetAdjustments,
        CancellationToken cancellationToken,
        bool supportsRectangularContour)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (shadow.BlurRadius <= 0d ||
            shadow.Alpha <= 0d ||
            width <= 0d ||
            height <= 0d)
        {
            return;
        }

        double shadowExtent = shadow.BlurRadius * OfficeOuterShadowRasterExtentFactor;
        var bounds = new PdfRectangle(x + shadow.OffsetX - shadowExtent, y + shadow.OffsetY - shadowExtent,
            width + 2d * shadowExtent, height + 2d * shadowExtent);
        // The existing preset walker supplies a bounded closed polygon, shared
        // with picture masks and vector shadows. PDF Y points upward; image rows
        // run downward, so samples map back into that same geometry.
        TryCreatePresetPolygonPoints(preset, 0d, 0d, width, height, presetAdjustments, out var polygon);
        double cornerRadius = preset == "roundRect" ? ReadRoundRectangleRadius(presetAdjustments, width, height) : 0d;
        bool isRectangle = supportsRectangularContour && preset == "rect";
        bool fadeAcrossContour = isRectangle || cornerRadius > 0d || polygon.Length != 0;

        DrawRasterShapeEffect(graphics, bounds, shadow.Color, shadow.Alpha, images, ref imageIndex, SampleShadow, cancellationToken);

        void SampleShadow(byte[] alpha, int pixelWidth, int pixelHeight, CancellationToken token)
        {
            double scaleX = pixelWidth / bounds.Width;
            double scaleY = pixelHeight / bounds.Height;
            for (int pixelY = 0; pixelY < pixelHeight; pixelY++)
            {
                token.ThrowIfCancellationRequested();
                double localY = (pixelY + 0.5d) / scaleY - shadowExtent;
                double dy = localY < 0d ? -localY : localY > height ? localY - height : 0d;
                for (int pixelX = 0; pixelX < pixelWidth; pixelX++)
                {
                    double localX = (pixelX + 0.5d) / scaleX - shadowExtent;
                    double dx = localX < 0d ? -localX : localX > width ? localX - width : 0d;
                    double distance;
                    if (preset == "ellipse")
                    {
                        double px = (localX - width / 2d) / (width / 2d);
                        double py = (localY - height / 2d) / (height / 2d);
                        double normalized = Math.Sqrt(px * px + py * py);
                        // First-order distance along the ellipse normal. Exact on
                        // both axes and at its boundary.
                        double gradient = Math.Sqrt(px * px / (width * width / 4d) + py * py / (height * height / 4d));
                        distance = normalized <= 1d ? 0d : normalized * (normalized - 1d) / gradient;
                    }
                    else if (preset == "roundRect")
                    {
                        double qx = Math.Abs(localX - width / 2d) - (width / 2d - cornerRadius);
                        double qy = Math.Abs(localY - height / 2d) - (height / 2d - cornerRadius);
                        double ox = Math.Max(qx, 0d), oy = Math.Max(qy, 0d);
                        distance = Math.Sqrt(ox * ox + oy * oy) + Math.Min(Math.Max(qx, qy), 0d) - cornerRadius;
                    }
                    else if (polygon.Length != 0)
                        distance = SignedDistanceToShadowPolygon(localX, height - localY, polygon);
                    else if (isRectangle && dx == 0d && dy == 0d)
                        distance = -Math.Min(Math.Min(localX, width - localX), Math.Min(localY, height - localY));
                    else distance = Math.Sqrt(dx * dx + dy * dy);
                    double blurDistance = fadeAcrossContour ? Math.Abs(distance) : Math.Max(0d, distance);
                    double t = Math.Clamp(blurDistance / shadow.BlurRadius, 0d, 1d);
                    byte coverage = RasterEffectFalloff(t);
                    if (fadeAcrossContour)
                    {
                        // Blur crosses both sides of the contour. Mirror
                        // the falloff about the half-covered boundary sample.
                        coverage = (byte)(distance < 0d ? 255 - coverage / 2 : (coverage + 1) / 2);
                    }
                    alpha[pixelY * pixelWidth + pixelX] = coverage;
                }
            }
        }
    }

    private static double SignedDistanceToShadowPolygon(double x, double y, ReadOnlySpan<(double X, double Y)> points)
    {
        bool inside = false;
        double nearestSquared = double.PositiveInfinity;
        var start = points[^1];
        foreach (var end in points)
        {
            double dx = end.X - start.X, dy = end.Y - start.Y;
            double lengthSquared = dx * dx + dy * dy;
            double t = lengthSquared == 0d ? 0d : Math.Clamp(((x - start.X) * dx + (y - start.Y) * dy) / lengthSquared, 0d, 1d);
            double gapX = x - (start.X + t * dx), gapY = y - (start.Y + t * dy);
            nearestSquared = Math.Min(nearestSquared, gapX * gapX + gapY * gapY);
            if ((start.Y > y) != (end.Y > y) && x < start.X + (y - start.Y) * dx / dy)
                inside = !inside;
            start = end;
        }
        double distance = Math.Sqrt(nearestSquared);
        return inside ? -distance : distance;
    }

    private static void DrawPresetFill(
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
            graphics.FillEllipseEvenOdd(x, y, width, height);
        }
        else if (preset == "roundRect")
        {
            graphics.FillRoundedRectangleEvenOdd(x, y, width, height, ReadRoundRectangleRadius(presetAdjustments, width, height));
        }
        else if (TryAppendPresetPath(graphics, preset, x, y, width, height, presetAdjustments))
        {
            graphics.FillCurrentPathEvenOdd();
        }
        else if (TryCreatePresetPolygonPoints(preset, x, y, width, height, presetAdjustments, out (double X, double Y)[] polygonPoints))
        {
            graphics.FillPolygonEvenOdd(polygonPoints);
        }
        else
        {
            graphics.FillRectangleEvenOdd(x, y, width, height);
        }
    }

    private static bool CanRenderGlowPreset(string preset)
    {
        return preset == "rect";
    }

    private static void DrawGlow(
        PdfGraphicsBuilder graphics,
        double x,
        double y,
        double width,
        double height,
        Glow glow)
    {
        graphics.SaveState();
        graphics.SetAlpha(glow.Alpha, 1d);
        graphics.SetFillRgb(glow.Color.Red, glow.Color.Green, glow.Color.Blue);
        graphics.FillRectangleEvenOdd(x - glow.Radius, y - glow.Radius, width + 2d * glow.Radius, height + 2d * glow.Radius);
        graphics.RestoreState();
    }

    private static void DrawRasterGlow(
        PdfGraphicsBuilder graphics,
        double x,
        double y,
        double width,
        double height,
        Glow glow,
        List<PdfImageResource> images,
        ref int imageIndex,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (glow.Radius <= 0d ||
            glow.Alpha <= 0d ||
            width <= 0d ||
            height <= 0d)
        {
            return;
        }

        var bounds = new PdfRectangle(x - glow.Radius, y - glow.Radius, width + 2d * glow.Radius, height + 2d * glow.Radius);
        DrawRasterShapeEffect(graphics, bounds, glow.Color, glow.Alpha, images, ref imageIndex, SampleGlow, cancellationToken);

        void SampleGlow(byte[] alpha, int pixelWidth, int pixelHeight, CancellationToken token)
        {
            double scaleX = pixelWidth / bounds.Width;
            double scaleY = pixelHeight / bounds.Height;
            for (int pixelY = 0; pixelY < pixelHeight; pixelY++)
            {
                token.ThrowIfCancellationRequested();
                double localY = (pixelY + 0.5d) / scaleY - glow.Radius;
                double dy = localY < 0d ? -localY : localY > height ? localY - height : 0d;
                for (int pixelX = 0; pixelX < pixelWidth; pixelX++)
                {
                    double localX = (pixelX + 0.5d) / scaleX - glow.Radius;
                    double dx = localX < 0d ? -localX : localX > width ? localX - width : 0d;
                    if (dx <= 0d && dy <= 0d) continue;

                    double distance = Math.Sqrt(dx * dx + dy * dy);
                    if (distance >= glow.Radius) continue;
                    alpha[pixelY * pixelWidth + pixelX] = RasterEffectFalloff(distance / glow.Radius);
                }
            }
        }
    }

    private static byte RasterEffectFalloff(double t)
    {
        double falloff = (1d - t) * (1d - t);
        return (byte)Math.Clamp((int)Math.Round(255d * falloff), 0, 255);
    }

    private static void DrawRasterShapeEffect(PdfGraphicsBuilder graphics, PdfRectangle bounds, RgbColor color, double opacity,
        List<PdfImageResource> images, ref int imageIndex, Action<byte[], int, int, CancellationToken> sampleAlpha,
        CancellationToken cancellationToken)
    {
        int pixelWidth = Math.Clamp((int)Math.Ceiling(bounds.Width * OfficeShapeEffectRasterPixelsPerPoint), 1, OfficeShapeEffectRasterMaxPixelsPerSide);
        int pixelHeight = Math.Clamp((int)Math.Ceiling(bounds.Height * OfficeShapeEffectRasterPixelsPerPoint), 1, OfficeShapeEffectRasterMaxPixelsPerSide);
        int pixelCount = pixelWidth * pixelHeight;
        using IMemoryReservation? storage = OoxMemory.Reserve(OoxConversionBudget.Current?.Memory, 4L * pixelCount);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] rgb = new byte[pixelCount * 3];
        byte[] alpha = new byte[pixelCount];
        int stride = pixelWidth * 3;
        for (int offset = 0; offset < stride; offset += 3)
        {
            rgb[offset] = color.Red;
            rgb[offset + 1] = color.Green;
            rgb[offset + 2] = color.Blue;
        }
        ReadOnlySpan<byte> firstRow = rgb.AsSpan(0, stride);
        for (int y = 1; y < pixelHeight; y++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            firstRow.CopyTo(rgb.AsSpan(y * stride, stride));
        }

        sampleAlpha(alpha, pixelWidth, pixelHeight, cancellationToken);
        var image = PdfImageXObject.RgbPng(pixelWidth, pixelHeight, rgb, alpha, cancellationToken);
        string name = "Im" + imageIndex++;
        graphics.SaveState();
        graphics.SetAlpha(opacity, 1d);
        graphics.DrawImage(name, bounds.X, bounds.Y, bounds.Width, bounds.Height);
        graphics.RestoreState();
        images.Add(new PdfImageResource(name, image));
    }

    private static void DrawLinearGradientFill(PdfGraphicsBuilder graphics, GradientFill gradient, double x, double y, double width, double height)
    {
        if (gradient.Stops.Count < 2)
        {
            return;
        }

        bool alphaState = PptxColorResolver.TryGetUniformGradientAlpha(gradient.Stops, static stop => stop.Alpha, out double alpha) && alpha < 0.999d;
        if (alphaState)
        {
            graphics.SaveState();
            graphics.SetAlpha(alpha, 1d);
        }

        graphics.PaintShading(CreateDrawingLinearShading(gradient, x, y, width, height));
        if (alphaState)
        {
            graphics.RestoreState();
        }
    }

    private static PdfAxialShading CreateDrawingLinearShading(GradientFill gradient, double x, double y, double width, double height)
    {
        double radians = DegreesToRadians(gradient.AngleDegrees);
        double dx = Math.Cos(radians);
        // Office places the first gradient stop at the top for a 90-degree linear gradient;
        // emission space is y-up PDF, so the sine component is negated to keep stop 0 at the Office end.
        double dy = -Math.Sin(radians);
        if (gradient.ScaleWithBounds && width > 0d && height > 0d && width != height && gradient.AngleDegrees % 90d != 0d)
        {
            // Expanding a unit-box shade scales the color-change normal inversely.
            double scaledX = dx * height;
            double scaledY = dy * width;
            double length = Math.Sqrt(scaledX * scaledX + scaledY * scaledY);
            dx = scaledX / length;
            dy = scaledY / length;
        }

        double half = Math.Abs(dx) * width / 2d + Math.Abs(dy) * height / 2d;
        double centerX = x + width / 2d;
        double centerY = y + height / 2d;
        return new PdfAxialShading(
            centerX - dx * half,
            centerY - dy * half,
            centerX + dx * half,
            centerY + dy * half,
            gradient.Stops.Select(stop => new PdfShadingStop(stop.Offset, stop.Color.Red, stop.Color.Green, stop.Color.Blue)).ToArray());
    }

    private static void DrawPresetArcStroke(
        PdfGraphicsBuilder graphics,
        double x,
        double y,
        double width,
        double height,
        IReadOnlyDictionary<string, double>? presetAdjustments)
    {
        (double startDegrees, double sweepDegrees) = ReadPresetArcAngles(presetAdjustments);

        double centerX = x + width / 2d;
        double centerY = y + height / 2d;
        double radiusX = width / 2d;
        double radiusY = height / 2d;
        double remaining = sweepDegrees;
        double current = startDegrees;
        bool first = true;
        while (remaining > 0.0001d)
        {
            double segment = Math.Min(90d, remaining);
            AppendEllipseArcSegment(graphics, centerX, centerY, radiusX, radiusY, current, segment, first);
            first = false;
            current += segment;
            remaining -= segment;
        }

        graphics.StrokeCurrentPath();
    }

    private static bool TryFillPresetArcLineEndOutline(
        PdfGraphicsBuilder graphics,
        double x,
        double y,
        double width,
        double height,
        double lineWidth,
        PptxSceneLineEnd tailEnd,
        IReadOnlyDictionary<string, double>? presetAdjustments)
    {
        if (width <= 0d || height <= 0d || lineWidth <= 0d)
        {
            return false;
        }

        (double startDegrees, double sweepDegrees) = ReadPresetArcAngles(presetAdjustments);

        double centerX = x + width / 2d;
        double centerY = y + height / 2d;
        double radiusX = width / 2d;
        double radiusY = height / 2d;
        List<CurveSample> samples = SamplePresetArc(centerX, centerY, radiusX, radiusY, startDegrees, sweepDegrees);
        return TryFillSampledCurveLineEndOutline(graphics, samples, lineWidth, tailEnd);
    }

    private static (double StartDegrees, double SweepDegrees) ReadPresetArcAngles(
        IReadOnlyDictionary<string, double>? presetAdjustments,
        double defaultStartGuide = OfficePresetArcDefaultStartGuide)
    {
        // The arc preset pins each guide to [0, 21599999] and adds one turn
        // only when end <= start. This also bounds stroke construction to four
        // segments. Invalid numeric literals retain the preset's default angle.
        double start = ReadAngle("adj1", defaultStartGuide);
        double end = ReadAngle("adj2", OfficePresetArcDefaultEndGuide);
        double sweep = end - start;
        return (start, sweep > 0d ? sweep : sweep + 360d);

        double ReadAngle(string name, double fallback)
        {
            double value = ReadPresetGeometryGuide(presetAdjustments, name, fallback);
            return Math.Clamp(double.IsFinite(value) ? value : fallback, 0d, 21599999d) / 60000d;
        }
    }

    private static List<CurveSample> SamplePresetArc(
        double centerX,
        double centerY,
        double radiusX,
        double radiusY,
        double startDegrees,
        double sweepDegrees)
    {
        double maxRadius = Math.Max(radiusX, radiusY);
        double sweepRadians = Math.Abs(DegreesToRadians(sweepDegrees));
        int flatnessSegments = maxRadius > OfficePresetArcFlatteningTolerance
            ? (int)Math.Ceiling(sweepRadians / (2d * Math.Acos(Math.Max(-1d, 1d - OfficePresetArcFlatteningTolerance / maxRadius))))
            : 1;
        int angularSegments = (int)Math.Ceiling(Math.Abs(sweepDegrees) / OfficePresetArcMaximumFlatteningDegrees);
        int segmentCount = Math.Clamp(Math.Max(flatnessSegments, angularSegments), 2, 128);
        var samples = new List<CurveSample>(segmentCount + 1);
        for (int i = 0; i <= segmentCount; i++)
        {
            double degrees = startDegrees + sweepDegrees * i / segmentCount;
            double parameter = ConvertVisualAngleToEllipseParameter(degrees, radiusX, radiusY);
            double sampleX = centerX + radiusX * Math.Cos(parameter);
            double sampleY = centerY - radiusY * Math.Sin(parameter);
            double tangentX = -radiusX * Math.Sin(parameter);
            double tangentY = -radiusY * Math.Cos(parameter);
            samples.Add(new CurveSample(sampleX, sampleY, tangentX, tangentY));
        }

        return samples;
    }

    private static double ReadPresetGeometryGuide(
        IReadOnlyDictionary<string, double>? presetAdjustments,
        string name,
        double fallback) => presetAdjustments?.GetValueOrDefault(name, fallback) ?? fallback;

    private static double ReadRoundRectangleRadius(
        IReadOnlyDictionary<string, double>? presetAdjustments,
        double width,
        double height)
    {
        double adjustment = ReadPresetGeometryGuide(presetAdjustments, "adj", 16667d);
        double factor = Math.Clamp(adjustment / 100000d, 0d, 0.5d);
        return Math.Min(width, height) * factor;
    }

    private static void AppendEllipseArcSegment(PdfGraphicsBuilder graphics, double centerX, double centerY, double radiusX, double radiusY, double startDegrees, double sweepDegrees, bool moveToStart)
    {
        (double start, double sweep) = ReadEllipseParameterArc(startDegrees, sweepDegrees, radiusX, radiusY);
        AppendEllipseParameterArcSegment(graphics, centerX, centerY, radiusX, radiusY, start, sweep, moveToStart);
    }

    private static (double Start, double Sweep) ReadEllipseParameterArc(double startDegrees, double sweepDegrees,
        double radiusX, double radiusY)
    {
        double start = ConvertVisualAngleToEllipseParameter(startDegrees, radiusX, radiusY);
        if (Math.Abs(sweepDegrees) == 360d)
            return (start, Math.CopySign(Math.Tau, sweepDegrees));
        double end = ConvertVisualAngleToEllipseParameter(startDegrees + sweepDegrees, radiusX, radiusY);
        double sweep = end - start;
        if (sweep == 0d)
            return (start, 0d);
        if (sweepDegrees >= 0d)
        {
            while (sweep <= 0d)
            {
                sweep += Math.Tau;
            }
        }
        else
        {
            while (sweep >= 0d)
            {
                sweep -= Math.Tau;
            }
        }
        return (start, sweep);
    }

    private static void AppendBoundedEllipseParameterArc(PdfGraphicsBuilder graphics, double centerX, double centerY,
        double radiusX, double radiusY, double start, double sweep, bool moveToStart)
    {
        double remaining = Math.Abs(sweep);
        do
        {
            double span = Math.Min(remaining, Math.PI / 2d);
            double signedSpan = Math.CopySign(span, sweep);
            AppendEllipseParameterArcSegment(graphics, centerX, centerY, radiusX, radiusY, start, signedSpan, moveToStart);
            moveToStart = false;
            start += signedSpan;
            remaining -= span;
        } while (remaining > 0d);
    }

    private static (double X, double Y) AppendEllipseParameterArcSegment(PdfGraphicsBuilder graphics, double centerX, double centerY,
        double radiusX, double radiusY, double start, double sweep, bool moveToStart)
    {
        double end = start + sweep;
        double tangentScale = 4d / 3d * Math.Tan(sweep / 4d);
        double startX = centerX + radiusX * Math.Cos(start);
        double startY = centerY - radiusY * Math.Sin(start);
        double endX = centerX + radiusX * Math.Cos(end);
        double endY = centerY - radiusY * Math.Sin(end);
        if (moveToStart)
            graphics.MoveTo(startX, startY);

        graphics.CurveTo(
            startX - radiusX * tangentScale * Math.Sin(start), startY - radiusY * tangentScale * Math.Cos(start),
            endX + radiusX * tangentScale * Math.Sin(end), endY + radiusY * tangentScale * Math.Cos(end), endX, endY);
        return (endX, endY);
    }

    private static double ConvertVisualAngleToEllipseParameter(double degrees, double radiusX, double radiusY)
    {
        double angle = DegreesToRadians(degrees);
        if (radiusX <= 0d || radiusY <= 0d)
        {
            return angle;
        }

        return Math.Atan2(Math.Sin(angle) / radiusY, Math.Cos(angle) / radiusX);
    }
}
