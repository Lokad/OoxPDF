using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static GroupTransform ReadGroupTransform(XElement group)
    {
        return ToGroupTransform(PptxSceneBuilder.ReadGroupTransform(group));
    }

    private static GroupTransform ToGroupTransform(PptxSceneGroupTransform group)
    {
        return new GroupTransform(
            group.OffsetX,
            group.OffsetY,
            group.Width,
            group.Height,
            group.ChildOffsetX,
            group.ChildOffsetY,
            group.ScaleX,
            group.ScaleY,
            group.RotationDegrees,
            group.FlipHorizontal,
            group.FlipVertical);
    }

    private static ShapeBounds? MeasureGroupGradientContentBounds(IReadOnlyList<PptxSceneNode> nodes,
        GroupTransform transform, CancellationToken cancellationToken)
    {
        if (nodes.Count == 0 || transform is not
            { ScaleX: 1d, ScaleY: 1d, RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false })
            return null;

        // A group shade spans the positioned contents, including siblings
        // with their own paint. Preserve the authored frame for other geometry.
        long left = long.MaxValue, top = long.MaxValue, right = long.MinValue, bottom = long.MinValue;
        foreach (PptxSceneNode node in nodes)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ShapeBounds? childBounds;
            try
            {
                if (node.Kind == PptxSceneNodeKind.Group)
                {
                    childBounds = MeasureGroupGradientContentBounds(node.Children,
                        transform.Combine(ToGroupTransform(node.GroupTransform)), cancellationToken);
                }
                else if (node is
                    {
                        Kind: PptxSceneNodeKind.Shape,
                        IsPlaceholder: false,
                        Shape: { Preset: "rect", HasCustomGeometry: false },
                        Bounds: { WidthEmu: > 0, HeightEmu: > 0, RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false } bounds
                    })
                {
                    childBounds = transform.Apply(ToShapeBounds(bounds));
                }
                else
                {
                    return null;
                }
            }
            catch (InvalidDataException)
            {
                // The normal paint pass still handles any invalid child in its own scope.
                return null;
            }

            if (childBounds is not { } child || child.X > long.MaxValue - child.Width ||
                child.Y > long.MaxValue - child.Height)
                return null;
            left = Math.Min(left, child.X);
            top = Math.Min(top, child.Y);
            right = Math.Max(right, child.X + child.Width);
            bottom = Math.Max(bottom, child.Y + child.Height);
        }

        Int128 width = (Int128)right - left, height = (Int128)bottom - top;
        if (width > long.MaxValue || height > long.MaxValue)
            return null;
        return new ShapeBounds(left, top, (long)width, (long)height, 0d, FlipHorizontal: false, FlipVertical: false);
    }

    private static ShapeBounds MapShapeLeafBounds(PptxSceneNode node, ShapeBounds bounds, GroupTransform transform)
    {
        bool swapScaleAxes = node is
            {
                Kind: PptxSceneNodeKind.Shape,
                IsPlaceholder: false,
                Bounds: not null,
                Shape: { HasCustomGeometry: false, PictureFill.HasPicture: false } shape
            } &&
            !IsStraightVectorLinePreset(shape.Preset) &&
            shape.Preset is not ("curvedConnector2" or "curvedConnector3") &&
            NormalizeRotationDegrees(bounds.RotationDegrees) % 180d is >= 45d and < 135d &&
            bounds is { Width: > 0, Height: > 0, FlipHorizontal: false, FlipVertical: false } &&
            transform is { ScaleX: > 0d, ScaleY: > 0d, FlipHorizontal: false, FlipVertical: false } &&
            transform.ScaleX != transform.ScaleY &&
            node.TextBody?.Paragraphs.Any(paragraph => paragraph.Runs.Count > 0) != true &&
            HasSingleEffectiveShapeGroup(node.Source);
        return transform.Apply(bounds, swapScaleAxes);
    }

    private static bool HasSingleEffectiveShapeGroup(XElement shape)
    {
        XName groupName = PresentationNamespace + "grpSp";
        XName propertiesName = PresentationNamespace + "grpSpPr";
        XName transformName = DrawingNamespace + "xfrm";
        XName childOffsetName = DrawingNamespace + "chOff";
        XName childExtentName = DrawingNamespace + "chExt";
        if (shape.Parent is not { } group || group.Name != groupName) return false;

        XElement? properties = group.Element(propertiesName);
        XElement? transform = properties?.Element(transformName);
        while (group.Parent is { } parent && parent.Name == groupName)
        {
            XElement? parentProperties = parent.Element(propertiesName);
            XElement? parentTransform = parentProperties?.Element(transformName);
            XElement? offset = parentTransform?.Element(childOffsetName);
            XElement? extent = parentTransform?.Element(childExtentName);
            // A plain uniform wrapper that covers the parent's child frame
            // keeps the leaf-axis bands. Its children can use their own origin.
            if (transform is null || properties is null || properties.Elements().Any(child => child != transform) ||
                properties.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
                OoxXml.ReadBool(transform, "flipH") || OoxXml.ReadBool(transform, "flipV") ||
                !SameCoordinates(transform.Element(DrawingNamespace + "off"), offset, "x", "y") ||
                ReadCoordinatePair(transform.Element(childOffsetName), "x", "y") is null ||
                !SameCoordinates(transform.Element(DrawingNamespace + "ext"), extent, "cx", "cy") ||
                !HasUniformScale(extent, transform.Element(childExtentName)) ||
                PptxSceneBuilder.ReadTransformRotationDegrees(transform) is not (0d or 180d or -180d))
                return false;

            group = parent;
            properties = parentProperties;
            transform = parentTransform;
        }

        return group.Parent?.Name == PresentationNamespace + "spTree" &&
            transform?.Element(childExtentName) is { } childExtents &&
            OoxXml.ParseOptionalLong(childExtents, "cx", 0) > 0 &&
            OoxXml.ParseOptionalLong(childExtents, "cy", 0) > 0;

        static bool SameCoordinates(XElement? first, XElement? second, string x, string y) =>
            ReadCoordinatePair(first, x, y) is { } coordinates && coordinates == ReadCoordinatePair(second, x, y);

        static (long X, long Y)? ReadCoordinatePair(XElement? element, string x, string y)
        {
            long left = OoxXml.ReadOptionalLong(element, x, long.MinValue);
            long top = OoxXml.ReadOptionalLong(element, y, long.MinValue);
            return left != long.MinValue && top != long.MinValue ? (left, top) : null;
        }

        static bool HasUniformScale(XElement? extent, XElement? childExtent)
        {
            long width = OoxXml.ReadOptionalLong(extent, "cx", 0);
            long height = OoxXml.ReadOptionalLong(extent, "cy", 0);
            long childWidth = OoxXml.ReadOptionalLong(childExtent, "cx", 0);
            long childHeight = OoxXml.ReadOptionalLong(childExtent, "cy", 0);
            return width > 0 && height > 0 && childWidth > 0 && childHeight > 0 &&
                (Int128)width * childHeight == (Int128)height * childWidth;
        }
    }

    private static void ApplyShapeTransform(PdfGraphicsBuilder graphics, double x, double y, double width, double height, ShapeBounds bounds)
    {
        var (a, b, c, d, e, f) = ShapeTransformMatrix(x, y, width, height, bounds);
        graphics.Transform(a, b, c, d, e, f);
    }

    private static (double A, double B, double C, double D, double E, double F) ShapeTransformMatrix(
        double x, double y, double width, double height, ShapeBounds bounds) =>
        CenteredTransformMatrix(bounds.RotationDegrees, x + width / 2d, y + height / 2d, bounds.FlipHorizontal, bounds.FlipVertical);

    private static bool TryAppendPresetPath(PdfGraphicsBuilder graphics, string preset,
        double x, double y, double width, double height, IReadOnlyDictionary<string, double>? adjustments, bool forStroke = false)
    {
        switch (preset)
        {
            case "heart":
                AppendHeartPath(graphics, x, y, width, height);
                return true;
            case "moon":
                AppendMoonPath(graphics, x, y, width, height, adjustments);
                return true;
            case "leftBrace":
                AppendLeftBracePath(graphics, x, y, width, height, adjustments);
                return true;
            case "blockArc":
                AppendBlockArcPath(graphics, x, y, width, height, adjustments);
                return true;
            case "can":
                double rimRadius = ReadCylinderRimRadius(width, height, adjustments);
                if (rimRadius <= 0d)
                    return false;
                AppendCylinderPath(graphics, x, y, width, height, rimRadius, forStroke ? CylinderPath.Stroke : CylinderPath.Exterior);
                return true;
            case "foldedCorner":
                double foldDepth = ReadFoldedCornerDepth(width, height, adjustments);
                if (foldDepth <= 0d)
                    return false;
                AppendFoldedCornerPath(graphics, x, y, width, height, foldDepth, forStroke);
                return true;
            case "bevel" when forStroke && ReadBevelInset(width, height, adjustments) is > 0d and var strokeInset:
                DrawBevel(graphics, x, y, width, height, strokeInset, fill: null);
                return true;
            case "donut":
                double shortSide = Math.Min(width, height);
                double inset = ReadShortSidePresetInset(shortSide, shortSide / 2d, adjustments, "adj", shortSide / 4d);
                graphics.AppendEllipsePath(x, y, width, height);
                if (width > 2d * inset && height > 2d * inset)
                    graphics.AppendEllipsePath(x + inset, y + inset, width - 2d * inset, height - 2d * inset);
                return true;
            default:
                return false;
        }
    }

    private static bool TryDrawOpaquePresetFaces(PdfGraphicsBuilder graphics, string preset, double x, double y,
        double width, double height, IReadOnlyDictionary<string, double>? adjustments, RgbColor fill)
    {
        switch (preset)
        {
            case "can" when ReadCylinderRimRadius(width, height, adjustments) is > 0d and var rimRadius:
                DrawCylinderFaces(graphics, x, y, width, height, rimRadius, fill);
                return true;
            case "foldedCorner" when ReadFoldedCornerDepth(width, height, adjustments) is > 0d and var foldDepth:
                AppendFoldedCornerPath(graphics, x, y, width, height, foldDepth, forStroke: false);
                graphics.FillCurrentPathEvenOdd();
                var (bottom, crease, side) = FoldedCornerFace(x + width, y, foldDepth);
                SetPresetFaceShade(graphics, fill, 0, 0.2d);
                graphics.FillPolygonEvenOdd([bottom, crease, side]);
                return true;
            case "bevel" when ReadBevelInset(width, height, adjustments) is > 0d and var fillInset:
                DrawBevel(graphics, x, y, width, height, fillInset, fill);
                return true;
            default:
                return false;
        }
    }

    private static double ReadBevelInset(double width, double height, IReadOnlyDictionary<string, double>? adjustments) =>
        Math.Min(width, height) * (ReadClampedPolygonAdjustment(adjustments, "adj", 50000d, defaultAdjustment: 12500d) / 100000d);

    private static void DrawBevel(PdfGraphicsBuilder graphics, double x, double y, double width, double height, double inset, RgbColor? fill)
    {
        double right = x + width;
        double top = y + height;
        var leftTop = (X: x, Y: top);
        var rightTop = (X: right, Y: top);
        var rightBottom = (X: right, Y: y);
        var leftBottom = (X: x, Y: y);
        var innerLeftTop = (X: x + inset, Y: top - inset);
        var innerRightTop = (X: right - inset, Y: top - inset);
        var innerRightBottom = (X: right - inset, Y: y + inset);
        var innerLeftBottom = (X: x + inset, Y: y + inset);
        double innerWidth = width - 2d * inset;
        double innerHeight = height - 2d * inset;
        if (fill is { } color)
        {
            if (innerWidth > 0d && innerHeight > 0d)
                graphics.FillRectangleEvenOdd(innerLeftBottom.X, innerLeftBottom.Y, innerWidth, innerHeight);

            SetPresetFaceShade(graphics, color, 255, 0.2d);
            graphics.FillPolygonEvenOdd([leftTop, rightTop, innerRightTop, innerLeftTop]);
            SetPresetFaceShade(graphics, color, 0, 0.2d);
            graphics.FillPolygonEvenOdd([leftBottom, innerLeftBottom, innerRightBottom, rightBottom]);
            SetPresetFaceShade(graphics, color, 255, 0.4d);
            graphics.FillPolygonEvenOdd([leftTop, innerLeftTop, innerLeftBottom, leftBottom]);
            SetPresetFaceShade(graphics, color, 0, 0.4d);
            graphics.FillPolygonEvenOdd([rightTop, rightBottom, innerRightBottom, innerRightTop]);
            return;
        }

        graphics.AppendPolygonPath([leftTop, rightTop, rightBottom, leftBottom]);
        if (innerWidth > 0d && innerHeight > 0d)
            graphics.AppendPolygonPath([innerLeftTop, innerRightTop, innerRightBottom, innerLeftBottom]);
        else if (innerWidth > 0d || innerHeight > 0d)
            AppendSeam(innerLeftTop, innerRightBottom);
        AppendSeam(leftTop, innerLeftTop);
        AppendSeam(leftBottom, innerLeftBottom);
        AppendSeam(rightTop, innerRightTop);
        AppendSeam(rightBottom, innerRightBottom);

        void AppendSeam((double X, double Y) start, (double X, double Y) end)
        {
            graphics.MoveTo(start.X, start.Y);
            graphics.LineTo(end.X, end.Y);
        }
    }

    private static void SetPresetFaceShade(PdfGraphicsBuilder graphics, RgbColor fill, byte endpoint, double amount)
    {
        // Approximate the preset path's lighten/darken mode on an opaque solid.
        graphics.SetFillRgb(Shade(fill.Red), Shade(fill.Green), Shade(fill.Blue));

        byte Shade(byte channel) => (byte)Math.Round(channel + (endpoint - channel) * amount);
    }

    private static double ReadFoldedCornerDepth(double width, double height, IReadOnlyDictionary<string, double>? adjustments) =>
        Math.Min(width, height) * (ReadClampedPolygonAdjustment(adjustments, "adj", 50000d, defaultAdjustment: 16667d) / 100000d);

    private static ((double X, double Y) Bottom, (double X, double Y) Crease, (double X, double Y) Side) FoldedCornerFace(
        double right, double bottom, double depth) =>
        ((right - depth, bottom), (right - 0.8d * depth, bottom + 0.8d * depth), (right, bottom + depth));

    private static void AppendFoldedCornerPath(PdfGraphicsBuilder graphics, double x, double y, double width, double height,
        double depth, bool forStroke)
    {
        double right = x + width;
        double top = y + height;
        var (bottom, crease, side) = FoldedCornerFace(right, y, depth);
        if (forStroke)
        {
            graphics.MoveTo(bottom.X, bottom.Y);
            graphics.LineTo(crease.X, crease.Y);
            graphics.LineTo(side.X, side.Y);
            graphics.LineTo(bottom.X, bottom.Y);
            graphics.LineTo(x, y);
            graphics.LineTo(x, top);
            graphics.LineTo(right, top);
            graphics.LineTo(side.X, side.Y);
            return;
        }

        graphics.AppendPolygonPath([(x, top), (right, top), side, bottom, (x, y)]);
    }

    private enum CylinderPath { Exterior, Body, Stroke }

    private static double ReadCylinderRimRadius(double width, double height, IReadOnlyDictionary<string, double>? adjustments)
    {
        // The ECMA-376 guide sets the full rim depth from the short side.
        double adjustment = Math.Max(0d, ReadFinitePolygonAdjustment(adjustments, "adj") ?? 25000d);
        return Math.Min(height / 4d, Math.Min(width, height) * (adjustment / 200000d));
    }

    private static void AppendCylinderPath(PdfGraphicsBuilder graphics, double x, double y, double width, double height,
        double rimRadius, CylinderPath path)
    {
        double centerX = x + width / 2d;
        double rimY = y + height - rimRadius;
        double baseY = y + rimRadius;
        double radiusX = width / 2d;
        double rimStart = path == CylinderPath.Stroke ? 0d : Math.PI;
        double rimSweep = path switch
        {
            CylinderPath.Body => -Math.PI,
            CylinderPath.Stroke => Math.Tau,
            _ => Math.PI
        };
        AppendBoundedEllipseParameterArc(graphics, centerX, rimY, radiusX, rimRadius, rimStart, rimSweep, moveToStart: true);
        graphics.LineTo(x + width, baseY);
        AppendBoundedEllipseParameterArc(graphics, centerX, baseY, radiusX, rimRadius, 0d, Math.PI, moveToStart: false);
        if (path == CylinderPath.Stroke)
            graphics.LineTo(x, rimY);
        else
            graphics.ClosePath();
    }

    private static void DrawCylinderFaces(PdfGraphicsBuilder graphics, double x, double y, double width, double height,
        double rimRadius, RgbColor fill)
    {
        AppendCylinderPath(graphics, x, y, width, height, rimRadius, CylinderPath.Body);
        graphics.FillCurrentPathEvenOdd();
        SetPresetFaceShade(graphics, fill, 255, 0.4d);
        graphics.FillEllipseEvenOdd(x, y + height - 2d * rimRadius, width, 2d * rimRadius);
    }

    private static void AppendHeartPath(PdfGraphicsBuilder graphics, double x, double y, double width, double height)
    {
        // ECMA-376 Part 1, Annex D preset geometry, expressed in PDF's y-up coordinates.
        double center = x + width / 2d;
        double notch = y + height * 3d / 4d;
        double nearControl = width * 10d / 48d;
        double farControl = width * 49d / 48d;
        double upperControl = y + height * 4d / 3d;
        graphics.MoveTo(center, notch);
        graphics.CurveTo(center + nearControl, upperControl, center + farControl, notch, center, y);
        graphics.CurveTo(center - farControl, notch, center - nearControl, upperControl, center, notch);
        graphics.ClosePath();
    }

    private static void AppendMoonPath(PdfGraphicsBuilder graphics, double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        // The ECMA-376 preset joins two ellipses at the right edge of the frame.
        double thickness = ReadClampedPolygonAdjustment(adjustments, "adj", 87500d) / 100000d;
        double scale = 1d + thickness * thickness / (2d * (1d - thickness));
        double halfHeight = height / 2d;
        double middleY = y + halfHeight;
        double quarterTurn = Math.PI / 2d;
        AppendEllipseParameterArcSegment(graphics, x + width, middleY, width, halfHeight, quarterTurn, quarterTurn, moveToStart: true);
        AppendEllipseParameterArcSegment(graphics, x + width, middleY, width, halfHeight, Math.PI, quarterTurn, moveToStart: false);

        double innerCenter = x + width * (thickness + scale);
        double radiusX = width * scale;
        double radiusY = halfHeight * scale;
        double halfSweep = Math.Atan2(1d, thickness + scale - 1d);
        AppendBoundedEllipseParameterArc(graphics, innerCenter, middleY, radiusX, radiusY,
            halfSweep - Math.PI, -2d * halfSweep, moveToStart: false);
        graphics.ClosePath();
    }

    private static void AppendLeftBracePath(PdfGraphicsBuilder graphics, double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        // The ECMA-376 guide limits the curves to the shorter side of the notch.
        double notchDepth = height * (ReadClampedPolygonAdjustment(adjustments, "adj2", 100000d) / 100000d);
        double shortSide = Math.Min(width, height);
        double maxRadiusY = Math.Min(notchDepth, height - notchDepth) / 2d;
        double radiusY = ReadShortSidePresetInset(shortSide, maxRadiusY, adjustments, "adj1", Math.Min(maxRadiusY, shortSide * 0.08333d));
        double radiusX = width / 2d;
        double right = x + width;
        double top = y + height;
        double notchY = top - notchDepth;
        double quarterTurn = Math.PI / 2d;

        AppendEllipseParameterArcSegment(graphics, right, y + radiusY, radiusX, radiusY, quarterTurn, quarterTurn, moveToStart: true);
        graphics.LineTo(x + radiusX, notchY - radiusY);
        AppendEllipseParameterArcSegment(graphics, x, notchY - radiusY, radiusX, radiusY, 0d, -quarterTurn, moveToStart: false);
        AppendEllipseParameterArcSegment(graphics, x, notchY + radiusY, radiusX, radiusY, quarterTurn, -quarterTurn, moveToStart: false);
        graphics.LineTo(x + radiusX, top - radiusY);
        AppendEllipseParameterArcSegment(graphics, right, top - radiusY, radiusX, radiusY, Math.PI, quarterTurn, moveToStart: false);
        // Fill and clip operators implicitly close the path. The stroke stays open.
    }

    private static void AppendBlockArcPath(PdfGraphicsBuilder graphics, double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        // ECMA-376 defines the sweep in visual angles, independently for each ellipse.
        (double angle, double sweep) = ReadPresetArcAngles(adjustments, defaultStartGuide: 10800000d);
        double radiusX = width / 2d;
        double radiusY = height / 2d;
        double centerX = x + radiusX;
        double centerY = y + radiusY;
        double inset = Math.Min(width, height) * (ReadClampedPolygonAdjustment(adjustments, "adj3", 50000d,
            defaultAdjustment: 25000d) / 100000d);

        (double outerStart, double outerSweep) = ReadEllipseParameterArc(angle, sweep, radiusX, radiusY);
        AppendBoundedEllipseParameterArc(graphics, centerX, centerY, radiusX, radiusY, outerStart, outerSweep, moveToStart: true);

        double innerRadiusX = radiusX - inset;
        double innerRadiusY = radiusY - inset;
        if (innerRadiusX > 0d && innerRadiusY > 0d)
        {
            (double innerStart, double innerSweep) = ReadEllipseParameterArc(angle + sweep, -sweep, innerRadiusX, innerRadiusY);
            graphics.LineTo(centerX + innerRadiusX * Math.Cos(innerStart), centerY - innerRadiusY * Math.Sin(innerStart));
            AppendBoundedEllipseParameterArc(graphics, centerX, centerY, innerRadiusX, innerRadiusY,
                innerStart, innerSweep, moveToStart: false);
        }
        else
        {
            graphics.LineTo(centerX, centerY);
        }
        graphics.ClosePath();
    }

    private static void PaintShapePatternFill(
        PdfGraphicsBuilder graphics,
        string preset,
        double x,
        double y,
        double width,
        double height,
        PptxScenePatternFill fill,
        IReadOnlyDictionary<string, double>? presetAdjustments)
    {
        if (fill.Preset == "cross")
        {
            RgbColor foreground = fill.Foreground;
            RgbColor background = fill.Background;
            var pattern = PdfTilingPattern.OfficeBitmapStripeLines(PdfStripePatternKind.Cross, thin: false,
                foreground.Red, foreground.Green, foreground.Blue, background.Red, background.Green, background.Blue);
            graphics.SaveState();
            graphics.FillRectangleWithTilingPattern(x, y, width, height, pattern);
            graphics.RestoreState();
            return;
        }

        graphics.SetFillRgb(fill.Background.Red, fill.Background.Green, fill.Background.Blue);
        DrawPresetFill(graphics, preset, x, y, width, height, presetAdjustments);
        if (width <= 0d || height <= 0d)
        {
            return;
        }

        graphics.SaveState();
        ClipToPresetShape(graphics, preset, x, y, width, height, presetAdjustments);
        graphics.SetStrokeRgb(fill.Foreground.Red, fill.Foreground.Green, fill.Foreground.Blue);
        graphics.SetLineWidth(IsDarkDiagonalPatternFill(fill.Preset) ? 1.0d : 0.5d);
        double spacing = IsDarkDiagonalPatternFill(fill.Preset) ? 4d : 5d;
        bool up = fill.Preset.Contains("UpDiag", StringComparison.OrdinalIgnoreCase);
        for (double offset = -height; offset <= width + height; offset += spacing)
        {
            if (up)
            {
                graphics.StrokeLine(x + offset, y, x + offset + height, y + height);
            }
            else
            {
                graphics.StrokeLine(x + offset, y + height, x + offset + height, y);
            }
        }

        graphics.RestoreState();
    }

    private static bool IsDarkDiagonalPatternFill(string preset)
    {
        return preset.StartsWith("dk", StringComparison.OrdinalIgnoreCase);
    }

    private static (RgbColor Color, double Alpha)? ReadShapeFontPaint(XElement shape, PptxTheme theme, PptxColorMap colorMap)
    {
        XElement? fontRef = shape
            .Element(PresentationNamespace + "style")
            ?.Element(DrawingNamespace + "fontRef");
        return PptxColorResolver.TryReadSolidColorWithAlpha(fontRef, theme, colorMap, out RgbColor color, out double alpha)
            ? (color, alpha) : null;
    }
}
