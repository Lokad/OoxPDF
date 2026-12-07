using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static GradientFill? ToGradientFill(PptxSceneGradientFill fill)
    {
        return fill.HasGradient
            ? new GradientFill(fill.AngleDegrees,
                fill.Stops.Select(stop => new GradientStop(stop.Offset, stop.Color, stop.Alpha)).ToArray(), fill.ScaleWithBounds)
            : null;
    }

    private static ShapePictureFill? ToShapePictureFill(PptxSceneShapePictureFill fill)
    {
        if (!fill.HasPicture)
            return null;
        var (crop, destination) = FitSourceIntersection(ToCropRect(fill.Crop), ToFillRect(fill.Fill));
        return new ShapePictureFill(fill.TargetPartName, fill.Resource, crop, destination, fill.Alpha, fill.Recolor,
            fill.KeepTextureOrientation, fill.UsesGroupFrame);
    }

    private static Glow? ToGlow(PptxSceneGlow glow)
    {
        return glow.HasGlow
            ? new Glow(glow.Color, glow.Alpha, glow.Radius)
            : null;
    }

    private static OuterShadow? ToOuterShadow(PptxSceneOuterShadow shadow)
    {
        return shadow.HasShadow
            ? new OuterShadow(shadow.Color, shadow.Alpha, shadow.OffsetX, shadow.OffsetY, shadow.BlurRadius)
            : null;
    }

    private static OuterShadow? ToDrawingOuterShadow(
        PptxSceneOuterShadow effect, PptxSceneNode node, ShapeBounds bounds, bool transformed)
    {
        OuterShadow? outerShadow = ToOuterShadow(effect);
        XElement? tree = node.Source.Parent;
        if (!transformed || !effect.KeepPageDirection || outerShadow is not { } shadow ||
            node.Bounds is null || node.IsPlaceholder ||
            (node.Source.Name != PresentationNamespace + "sp" && node.Source.Name != PresentationNamespace + "pic") ||
            tree?.Name != PresentationNamespace + "spTree" ||
            tree?.Parent?.Name != PresentationNamespace + "cSld" ||
            tree?.Parent?.Parent?.Name != PresentationNamespace + "sld")
        {
            return outerShadow;
        }

        // The contour keeps its transform: map only the page-space offset back to local axes.
        var (a, b, c, d, _, _) = CenteredTransformMatrix(bounds.RotationDegrees, 0d, 0d, bounds.FlipHorizontal, bounds.FlipVertical);
        return shadow with
        {
            OffsetX = a * shadow.OffsetX + b * shadow.OffsetY,
            OffsetY = c * shadow.OffsetX + d * shadow.OffsetY
        };
    }

    private static bool IsFilledTriangleArrow(PptxSceneLineEnd style)
    {
        return style.Kind is PptxSceneLineEndKind.Arrow or PptxSceneLineEndKind.Triangle;
    }

    private static bool HasPresetPolygonContour(string preset) =>
        ResolveAdjustedPresetPolygonFactory(preset) is not null || ResolvePresetPolygonFactory(preset) is not null;

    private static bool TryCreatePresetPolygonPoints(string preset, double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments, out (double X, double Y)[] points)
    {
        points = ResolveAdjustedPresetPolygonFactory(preset)?.Invoke(x, y, width, height, adjustments)
            ?? ResolvePresetPolygonFactory(preset)?.Invoke(x, y, width, height) ?? [];
        return points.Length != 0;
    }

    private delegate (double X, double Y)[] AdjustedPresetPolygonFactory(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments);

    private static AdjustedPresetPolygonFactory? ResolveAdjustedPresetPolygonFactory(string preset)
    {
        return preset switch
        {
            "rightArrow" => CreateRightArrowPoints,
            "chevron" => CreateChevronPoints,
            "triangle" => CreateTrianglePoints,
            "plus" => CreatePlusPoints,
            "trapezoid" => CreateTrapezoidPoints,
            "pentagon" => CreatePentagonPoints,
            "star5" => CreateStar5Points,
            _ => null
        };
    }

    private delegate (double X, double Y)[] PresetPolygonFactory(double x, double y, double width, double height);

    private static PresetPolygonFactory? ResolvePresetPolygonFactory(string preset)
    {
        return preset switch
        {
            "rtTriangle" => CreateRightTrianglePoints,
            "diamond" or "flowChartDecision" => CreateDiamondPoints,
            "hexagon" => CreateHexagonPoints,
            "octagon" => CreateOctagonPoints,
            "star4" => CreateStar4Points,
            "star6" => CreateStar6Points,
            "star8" => CreateStar8Points,
            "homePlate" => CreateHomePlatePoints,
            "parallelogram" => CreateParallelogramPoints,
            "downArrow" => CreateDownArrowPoints,
            "upArrow" => CreateUpArrowPoints,
            "leftArrow" => CreateLeftArrowPoints,
            "leftRightArrow" => CreateLeftRightArrowPoints,
            "upDownArrow" => CreateUpDownArrowPoints,
            "wedgeRectCallout" => CreateWedgeRectCalloutPoints,
            _ => null
        };
    }

    private static (double X, double Y)[] CreateTrianglePoints(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        double apexRatio = ReadClampedPolygonAdjustment(adjustments, "adj", 100000d) / 100000d;
        return
        [
            (x + width * apexRatio, y + height),
            (x + width, y),
            (x, y)
        ];
    }

    private static (double X, double Y)[] CreateRightTrianglePoints(double x, double y, double width, double height)
    {
        return
        [
            (x, y),
            (x, y + height),
            (x + width, y)
        ];
    }

    private static (double X, double Y)[] CreateDiamondPoints(double x, double y, double width, double height)
    {
        return
        [
            (x + width / 2d, y + height),
            (x + width, y + height / 2d),
            (x + width / 2d, y),
            (x, y + height / 2d)
        ];
    }

    private static (double X, double Y)[] CreateStar4Points(double x, double y, double width, double height)
    {
        double innerLeftX = RoundOfficeShapeCoordinate(width * 0.41161d);
        double innerRightX = RoundOfficeShapeCoordinate(width * 0.58839d);
        double innerBottomY = RoundOfficeShapeCoordinate(height * 0.41159d);
        double innerTopY = RoundOfficeShapeCoordinate(height * 0.58841d);
        return
        [
            (x, y + height / 2d),
            (x + innerLeftX, y + innerTopY),
            (x + width / 2d, y + height),
            (x + innerRightX, y + innerTopY),
            (x + width, y + height / 2d),
            (x + innerRightX, y + innerBottomY),
            (x + width / 2d, y),
            (x + innerLeftX, y + innerBottomY)
        ];
    }

    private static (double X, double Y)[] CreateStar5Points(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        double innerScale = ReadClampedPolygonAdjustment(adjustments, "adj", 50000d, defaultAdjustment: 19098d) / 50000d;
        // Use the preset's default hf/vf normalization for the outer ellipse.
        double centerX = width / 2d;
        double radiusX = centerX * 1.05146d;
        double radiusY = height / 2d * 1.10557d;
        double centerY = height - radiusY;
        var points = new (double X, double Y)[10];
        for (int i = 0; i < points.Length; i++)
        {
            // Start at the left shoulder and alternate the outer and inner radii.
            double angle = DegreesToRadians(-162d + 36d * i);
            double scale = i % 2 == 0 ? 1d : innerScale;
            points[i] = (x + RoundOfficeShapeCoordinate(centerX + radiusX * scale * Math.Cos(angle)),
                y + RoundOfficeShapeCoordinate(centerY - radiusY * scale * Math.Sin(angle)));
        }
        return points;
    }

    private static (double X, double Y)[] CreateStar6Points(double x, double y, double width, double height)
    {
        double quarterWidth = width / 6d;
        return
        [
            (x, y + height * 0.75d),
            (x + width / 3d, y + height * 0.75d),
            (x + width / 2d, y + height),
            (x + width * 2d / 3d, y + height * 0.75d),
            (x + width, y + height * 0.75d),
            (x + width - quarterWidth, y + height / 2d),
            (x + width, y + height * 0.25d),
            (x + width * 2d / 3d, y + height * 0.25d),
            (x + width / 2d, y),
            (x + width / 3d, y + height * 0.25d),
            (x, y + height * 0.25d),
            (x + quarterWidth, y + height / 2d)
        ];
    }

    private static (double X, double Y)[] CreateStar8Points(double x, double y, double width, double height)
    {
        return
        [
            (x, y + height / 2d),
            (x + RoundOfficeShapeCoordinate(width * 0.15356d), y + RoundOfficeShapeCoordinate(height * 0.64348d)),
            (x + RoundOfficeShapeCoordinate(width * 0.14644d), y + RoundOfficeShapeCoordinate(height * 0.85356d)),
            (x + RoundOfficeShapeCoordinate(width * 0.3565d), y + RoundOfficeShapeCoordinate(height * 0.84644d)),
            (x + width / 2d, y + height),
            (x + RoundOfficeShapeCoordinate(width * 0.6435d), y + RoundOfficeShapeCoordinate(height * 0.84644d)),
            (x + RoundOfficeShapeCoordinate(width * 0.85356d), y + RoundOfficeShapeCoordinate(height * 0.85356d)),
            (x + RoundOfficeShapeCoordinate(width * 0.84644d), y + RoundOfficeShapeCoordinate(height * 0.64348d)),
            (x + width, y + height / 2d),
            (x + RoundOfficeShapeCoordinate(width * 0.84644d), y + RoundOfficeShapeCoordinate(height * 0.35652d)),
            (x + RoundOfficeShapeCoordinate(width * 0.85356d), y + RoundOfficeShapeCoordinate(height * 0.14644d)),
            (x + RoundOfficeShapeCoordinate(width * 0.6435d), y + RoundOfficeShapeCoordinate(height * 0.15356d)),
            (x + width / 2d, y),
            (x + RoundOfficeShapeCoordinate(width * 0.3565d), y + RoundOfficeShapeCoordinate(height * 0.15356d)),
            (x + RoundOfficeShapeCoordinate(width * 0.14644d), y + RoundOfficeShapeCoordinate(height * 0.14644d)),
            (x + RoundOfficeShapeCoordinate(width * 0.15356d), y + RoundOfficeShapeCoordinate(height * 0.35652d))
        ];
    }

    private static (double X, double Y)[] CreatePentagonPoints(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        const double defaultHorizontalGuide = 105146d;
        double horizontalScale = ReadClampedPolygonAdjustment(adjustments, "hf", int.MaxValue,
            defaultHorizontalGuide) / defaultHorizontalGuide;
        double golden = (Math.Sqrt(5d) - 1d) / 2d;
        double shoulderInset = RoundOfficeShapeCoordinate(width * (1d - horizontalScale) / 2d);
        double bottomInset = RoundOfficeShapeCoordinate(width * (1d - golden * horizontalScale) / 2d);
        double shoulderY = RoundOfficeShapeCoordinate(y + height * golden);
        return
        [
            (x + shoulderInset, shoulderY),
            (x + width / 2d, y + height),
            (x + width - shoulderInset, shoulderY),
            (x + width - bottomInset, y),
            (x + bottomInset, y)
        ];
    }

    private static (double X, double Y)[] CreateHexagonPoints(double x, double y, double width, double height)
    {
        double inset = Math.Min(width / 2d, height / 4d);
        return
        [
            (x, y + height / 2d),
            (x + inset, y + height),
            (x + width - inset, y + height),
            (x + width, y + height / 2d),
            (x + width - inset, y),
            (x + inset, y)
        ];
    }

    private static (double X, double Y)[] CreateOctagonPoints(double x, double y, double width, double height)
    {
        double inset = RoundOfficeShapeCoordinate(Math.Min(width, height) * (1d - Math.Sqrt(0.5d)));
        return
        [
            (x, y + height - inset),
            (x + inset, y + height),
            (x + width - inset, y + height),
            (x + width, y + height - inset),
            (x + width, y + inset),
            (x + width - inset, y),
            (x + inset, y),
            (x, y + inset)
        ];
    }

    private static double RoundOfficeShapeCoordinate(double value)
    {
        return Math.Round(value, 2, MidpointRounding.AwayFromZero);
    }

    private static (double X, double Y)[] CreatePlusPoints(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        double shortSide = Math.Min(width, height);
        double armWidth = ReadShortSidePresetInset(shortSide, shortSide / 2d, adjustments, "adj", shortSide / 4d);
        double rightArmX = x + width - armWidth;
        double topArmY = y + height - armWidth;
        return
        [
            (x, topArmY),
            (x + armWidth, topArmY),
            (x + armWidth, y + height),
            (rightArmX, y + height),
            (rightArmX, topArmY),
            (x + width, topArmY),
            (x + width, y + armWidth),
            (rightArmX, y + armWidth),
            (rightArmX, y),
            (x + armWidth, y),
            (x + armWidth, y + armWidth),
            (x, y + armWidth)
        ];
    }

    private static (double X, double Y)[] CreateChevronPoints(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        double inset = ReadShortSidePresetInset(Math.Min(width, height), width, adjustments, "adj");
        return
        [
            (x, y + height),
            (x + width - inset, y + height),
            (x + width, y + height / 2d),
            (x + width - inset, y),
            (x, y),
            (x + inset, y + height / 2d)
        ];
    }

    private static (double X, double Y)[] CreateHomePlatePoints(double x, double y, double width, double height)
    {
        double inset = Math.Min(width, height / 2d);
        return
        [
            (x, y + height),
            (x + width - inset, y + height),
            (x + width, y + height / 2d),
            (x + width - inset, y),
            (x, y)
        ];
    }

    private static (double X, double Y)[] CreateParallelogramPoints(double x, double y, double width, double height)
    {
        double inset = Math.Min(width, height / 4d);
        return
        [
            (x + inset, y + height),
            (x + width, y + height),
            (x + width - inset, y),
            (x, y)
        ];
    }

    private static (double X, double Y)[] CreateTrapezoidPoints(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        double inset = ReadShortSidePresetInset(Math.Min(width, height), width / 2d, adjustments, "adj",
            Math.Min(width / 2d, height / 4d));
        return
        [
            (x + inset, y + height),
            (x + width - inset, y + height),
            (x + width, y),
            (x, y)
        ];
    }

    private static (double X, double Y)[] CreateDownArrowPoints(double x, double y, double width, double height)
    {
        double arrowShoulderY = y + Math.Min(height, width / 2d);
        return
        [
            (x + width * 0.25d, y + height),
            (x + width * 0.75d, y + height),
            (x + width * 0.75d, arrowShoulderY),
            (x + width, arrowShoulderY),
            (x + width * 0.5d, y),
            (x, arrowShoulderY),
            (x + width * 0.25d, arrowShoulderY)
        ];
    }

    private static (double X, double Y)[] CreateUpArrowPoints(double x, double y, double width, double height)
    {
        double arrowShoulderY = y + Math.Max(0d, height - width / 2d);
        return
        [
            (x + width * 0.25d, y),
            (x + width * 0.75d, y),
            (x + width * 0.75d, arrowShoulderY),
            (x + width, arrowShoulderY),
            (x + width * 0.5d, y + height),
            (x, arrowShoulderY),
            (x + width * 0.25d, arrowShoulderY)
        ];
    }

    private static (double X, double Y)[] CreateRightArrowPoints(double x, double y, double width, double height,
        IReadOnlyDictionary<string, double>? adjustments)
    {
        double shaftAdjustment = ReadClampedPolygonAdjustment(adjustments, "adj1", 100000d);
        double halfShaft = height * (shaftAdjustment / 200000d);
        double headDepth = ReadShortSidePresetInset(Math.Min(width, height), width, adjustments, "adj2");
        double shaftBottom = y + (height / 2d - halfShaft);
        double shaftTop = y + (height / 2d + halfShaft);
        double arrowShoulderX = x + (width - headDepth);
        return
        [
            (x, shaftBottom),
            (arrowShoulderX, shaftBottom),
            (arrowShoulderX, y),
            (x + width, y + height * 0.5d),
            (arrowShoulderX, y + height),
            (arrowShoulderX, shaftTop),
            (x, shaftTop)
        ];
    }

    private static double ReadShortSidePresetInset(double shortSide, double limit,
        IReadOnlyDictionary<string, double>? adjustments, string guide, double? defaultInset = null)
    {
        if (ReadFinitePolygonAdjustment(adjustments, guide) is not { } adjustment)
            return defaultInset ?? Math.Max(0d, shortSide / 2d);

        return shortSide > 0d ? Math.Min(limit, shortSide * (Math.Max(0d, adjustment) / 100000d)) : 0d;
    }

    private static double ReadClampedPolygonAdjustment(IReadOnlyDictionary<string, double>? adjustments, string guide,
        double maximum, double defaultAdjustment = 50000d) =>
        Math.Clamp(ReadFinitePolygonAdjustment(adjustments, guide) ?? defaultAdjustment, 0d, maximum);

    private static double? ReadFinitePolygonAdjustment(IReadOnlyDictionary<string, double>? adjustments, string guide)
    {
        double value = ReadPresetGeometryGuide(adjustments, guide, double.NaN);
        return double.IsFinite(value) ? value : null;
    }

    private static (double X, double Y)[] CreateLeftArrowPoints(double x, double y, double width, double height)
    {
        double arrowShoulderX = x + Math.Min(width, height / 2d);
        return
        [
            (x + width, y + height * 0.25d),
            (arrowShoulderX, y + height * 0.25d),
            (arrowShoulderX, y),
            (x, y + height * 0.5d),
            (arrowShoulderX, y + height),
            (arrowShoulderX, y + height * 0.75d),
            (x + width, y + height * 0.75d)
        ];
    }

    private static (double X, double Y)[] CreateLeftRightArrowPoints(double x, double y, double width, double height)
    {
        double headDepth = Math.Min(width / 2d, height / 2d);
        double shaftBottom = y + height * 0.25d;
        double shaftTop = y + height * 0.75d;
        return
        [
            (x, y + height / 2d),
            (x + headDepth, y + height),
            (x + headDepth, shaftTop),
            (x + width - headDepth, shaftTop),
            (x + width - headDepth, y + height),
            (x + width, y + height / 2d),
            (x + width - headDepth, y),
            (x + width - headDepth, shaftBottom),
            (x + headDepth, shaftBottom),
            (x + headDepth, y)
        ];
    }

    private static (double X, double Y)[] CreateUpDownArrowPoints(double x, double y, double width, double height)
    {
        double headDepth = Math.Min(height / 2d, width / 2d);
        double shaftLeft = x + width * 0.25d;
        double shaftRight = x + width * 0.75d;
        return
        [
            (x, y + height - headDepth),
            (x + width / 2d, y + height),
            (x + width, y + height - headDepth),
            (shaftRight, y + height - headDepth),
            (shaftRight, y + headDepth),
            (x + width, y + headDepth),
            (x + width / 2d, y),
            (x, y + headDepth),
            (shaftLeft, y + headDepth),
            (shaftLeft, y + height - headDepth)
        ];
    }

    private static (double X, double Y)[] CreateWedgeRectCalloutPoints(double x, double y, double width, double height)
    {
        double tailLeftX = x + width / 6d;
        double tailTipX = x + width * 7d / 24d;
        double tailRightX = x + width * 5d / 12d;
        double tailTipY = y - height / 8d;
        return
        [
            (x, y + height),
            (x + width, y + height),
            (x + width, y),
            (tailRightX, y),
            (tailTipX, tailTipY),
            (tailLeftX, y),
            (x, y)
        ];
    }

    internal enum TextVerticalAnchor
    {
        Unknown,
        Top,
        Middle,
        Bottom
    }

    internal enum PptxTextWrapMode
    {
        Unknown,
        Square,
        None
    }

    // RV19: autofit execution branches on this enum; the raw spelling stays on AutofitModeValue.
    internal enum PptxTextAutofitMode
    {
        Absent,
        None,
        Shape,
        Normal
    }

    internal enum PptxTextVerticalOverflow
    {
        Unknown,
        Overflow,
        Clip,
        Ellipsis
    }

    private enum PptxTextOrientation
    {
        Unknown,
        Horizontal,
        Vertical,
        Vertical270,
        EastAsianVertical,
        MongolianVertical,
        WordArtVertical,
        WordArtVerticalRightToLeft
    }

    private readonly record struct LineStyle(bool HasLine, RgbColor Color, double Width, double Alpha,
        IReadOnlyList<double> DashPattern, int? Cap, int? Join, double? MiterLimit)
    {
        public bool HasDash => DashPattern is { Count: > 0 };
        public bool Inset { get; init; }
        public GradientFill? OutlineGradient { get; init; }
    }

    private sealed record GradientFill(double AngleDegrees, IReadOnlyList<GradientStop> Stops, bool ScaleWithBounds);

    private readonly record struct GradientStop(double Offset, RgbColor Color, double Alpha);

    private readonly record struct CropRect(double Left, double Top, double Right, double Bottom)
    {
        public bool IsEmpty => Left == 0d && Top == 0d && Right == 0d && Bottom == 0d;
    }

    private readonly record struct FillRect(double Left, double Top, double Right, double Bottom)
    {
        public bool HasOutset => Left < 0d || Top < 0d || Right < 0d || Bottom < 0d;

        public (double X, double Y, double Width, double Height) ResolveDestination(double x, double y, double width, double height) =>
            (x + Left * width,
             y + Bottom * height,
             Math.Max(0.001d, width * (1d - Left - Right)),
             Math.Max(0.001d, height * (1d - Top - Bottom)));
    }

    private readonly record struct ShapePictureFill(
        string? TargetPartName,
        PptxSceneImageResource? Resource,
        CropRect Crop,
        FillRect Fill,
        double Alpha,
        PptxSceneImageRecolor Recolor,
        bool KeepTextureOrientation,
        bool UsesGroupFrame);

    private readonly record struct Glow(RgbColor Color, double Alpha, double Radius);

    private readonly record struct OuterShadow(RgbColor Color, double Alpha, double OffsetX, double OffsetY, double BlurRadius);

    private readonly record struct SvgPaint(RgbColor? Color, SvgGradient? Gradient, double Opacity);

    private enum SvgGradientSpread
    {
        Pad,
        Reflect,
        Repeat,
    }

    private sealed record SvgGradient(double X1, double Y1, double X2, double Y2, IReadOnlyList<SvgGradientStop> Stops, bool IsUserSpace, SvgGradientSpread Spread)
    {
        public bool HasHardStops { get; init; }
        public double? UniformStopOpacity { get; init; } = 1d;
        public bool HasNumericStopOpacity { get; init; }
        public bool HasPositiveUniformGradientTransform { get; init; }
        public int IgnoredStopOpacityCount { get; init; }
        public SvgGradientStop? ConstantStop { get; init; }
    }
    private sealed record SvgRadialGradient(double Cx, double Cy, double Radius, bool HasFocal, IReadOnlyList<SvgGradientStop> Stops, bool IsUserSpace, SvgGradientSpread Spread)
    {
        public double? UniformStopOpacity { get; init; } = 1d;
        public bool HasNumericStopOpacity { get; init; }
        public bool HasPositiveUniformGradientTransform { get; init; }
        public int IgnoredStopOpacityCount { get; init; }
        public SvgGradientStop? ConstantStop { get; init; }
    }

    private readonly record struct SvgGradientStop(double Offset, RgbColor Color, double? Opacity = 1d);

    private readonly record struct SvgPathBounds(double MinX, double MinY, double MaxX, double MaxY)
    {
        public double CenterX => (MinX + MaxX) / 2d;

        public double CenterY => (MinY + MaxY) / 2d;
    }

    private static LineStyle ToLineStyle(PptxSceneLineStyle line)
    {
        return new LineStyle(line.HasLine, line.Color, line.Width, line.Alpha, line.DashPattern ?? [],
            line.Cap, line.Join, line.MiterLimit) { Inset = line.Inset };
    }
}
