using System.Globalization;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static bool TryResolveCustomShapeFillPath(PptxSceneCustomGeometry geometry, out PptxSceneCustomPath? mask,
        bool requireNormalFill = false)
    {
        mask = null;
        if (geometry.HasUnsupportedGeometry)
        {
            return false;
        }

        foreach (PptxSceneCustomPath path in geometry.Paths)
        {
            if (!path.AllowsFill)
            {
                continue;
            }

            if (mask is not null || (requireNormalFill && !path.UsesNormalFill) || !HasClosedSubpaths(path))
            {
                return false;
            }

            mask = path;
        }

        // A stroke-only custom shape has no fill contour.
        return true;
    }

    private static void ClipToCustomShape(PdfGraphicsBuilder graphics, PptxSceneCustomGeometry geometry,
        PptxSceneCustomPath path, double x, double y, double width, double height)
    {
        AppendCustomGeometryPath(graphics, geometry, path, x, y, width, height);
        graphics.ClipCurrentPath(evenOdd: true);
    }

    private static bool HasClosedSubpaths(PptxSceneCustomPath path)
    {
        bool open = false;
        foreach (PptxSceneCustomCommand command in path.Commands)
        {
            switch (command.Kind)
            {
                case PptxSceneCustomCommandKind.MoveTo when !open:
                    open = true;
                    break;
                case PptxSceneCustomCommandKind.Close when open:
                    open = false;
                    break;
                case PptxSceneCustomCommandKind.MoveTo or PptxSceneCustomCommandKind.Close:
                    return false;
                default:
                    if (!open)
                    {
                        return false;
                    }
                    break;
            }
        }

        return path.Commands.Count != 0 && !open;
    }

    private static void RenderCustomGeometry(
        PptxSceneCustomGeometry customGeometry,
        PdfGraphicsBuilder graphics,
        double x,
        double y,
        double width,
        double height,
        bool hasFill,
        bool hasGradientFill,
        RgbColor fill,
        double fillAlpha,
        bool hasStroke,
        RgbColor stroke,
        double lineWidth,
        double strokeAlpha,
        bool hasDash,
        IReadOnlyList<double> dashPattern,
        int? lineCap,
        int? lineJoin,
        double? miterLimit,
        PptxSceneLineEnd headEnd,
        PptxSceneLineEnd tailEnd,
        CancellationToken cancellationToken)
    {
        if (hasFill)
        {
            bool transparentFill = fillAlpha < 0.999d;
            if (transparentFill)
            {
                graphics.SaveState();
                graphics.SetAlpha(fillAlpha, 1d);
            }

            graphics.SetFillRgb(fill.Red, fill.Green, fill.Blue);
            foreach (PptxSceneCustomPath path in customGeometry.Paths.Where(path => path.AllowsFill))
            {
                AppendCustomGeometryPath(graphics, customGeometry, path, x, y, width, height);
                graphics.FillCurrentPathEvenOdd();
            }

            if (transparentFill)
            {
                graphics.RestoreState();
            }
        }

        if (hasStroke)
        {
            bool transparentStroke = strokeAlpha < 0.999d;
            if (transparentStroke)
            {
                graphics.SaveState();
                graphics.SetAlpha(strokeAlpha, strokeAlpha);
            }

            bool hasMarkers = !headEnd.IsNone || !tailEnd.IsNone;
            graphics.SetStrokeRgb(stroke.Red, stroke.Green, stroke.Blue);
            if (hasMarkers)
            {
                graphics.SetFillRgb(stroke.Red, stroke.Green, stroke.Blue);
            }
            graphics.SetLineWidth(lineWidth);
            if (hasDash)
            {
                graphics.SetLineDash(dashPattern);
            }

            int? appliedLineJoin = lineJoin ?? (lineCap is null ? null : 1);
            if (lineCap is { } cap)
            {
                graphics.SetLineCap(cap);
            }

            bool restoreMiter = ApplyShapeStrokeJoin(graphics, appliedLineJoin, miterLimit);

            bool useFilledTail = !hasDash && lineCap is null && lineJoin is null && headEnd.IsNone &&
                tailEnd.Kind is PptxSceneLineEndKind.Triangle or PptxSceneLineEndKind.Arrow or PptxSceneLineEndKind.Stealth;
            foreach (PptxSceneCustomPath path in customGeometry.Paths.Where(path => path.AllowsStroke))
            {
                List<BezierSegment>? markerSegments = null;
                if (hasMarkers && TryCreateCustomGeometryBezierSegments(customGeometry, path, x, y, width, height, cancellationToken, out var segments))
                {
                    if (useFilledTail && !((hasFill || hasGradientFill) && path.AllowsFill) &&
                        TryFillBezierConnectorPath(graphics, segments, lineWidth, tailEnd))
                    {
                        continue;
                    }
                    markerSegments = segments;
                }

                AppendCustomGeometryPath(graphics, customGeometry, path, x, y, width, height);
                graphics.StrokeCurrentPath();
                if (markerSegments is not null)
                {
                    FillBezierEndpointMarker(graphics, headEnd, markerSegments[0], atStart: true, lineWidth);
                    FillBezierEndpointMarker(graphics, tailEnd, markerSegments[^1], atStart: false, lineWidth);
                }
            }

            if (restoreMiter)
            {
                graphics.RestoreState();
            }

            if (hasDash)
            {
                graphics.ClearLineDash();
            }

            if (lineCap is not null)
            {
                graphics.SetLineCap(0);
            }

            if (appliedLineJoin is not null)
            {
                graphics.SetLineJoin(0);
            }

            if (transparentStroke)
            {
                graphics.RestoreState();
            }
        }
    }

    private static bool TryCreateCustomGeometryBezierSegments(
        PptxSceneCustomGeometry geometry,
        PptxSceneCustomPath path,
        double x,
        double y,
        double width,
        double height,
        CancellationToken cancellationToken,
        out List<BezierSegment> segments)
    {
        double coordinateWidth = Math.Max(1d, path.Width);
        double coordinateHeight = Math.Max(1d, path.Height);
        IReadOnlyDictionary<string, double> guides = BuildCustomGeometryGuides(
            geometry.Guides,
            coordinateWidth,
            coordinateHeight);
        segments = [];
        (double X, double Y)? current = null;
        bool hasMove = false;

        foreach (PptxSceneCustomCommand command in path.Commands)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (command.Kind == PptxSceneCustomCommandKind.MoveTo)
            {
                if (hasMove)
                {
                    return false;
                }

                current = ReadCustomGeometryPoint(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                hasMove = true;
            }
            else if (command.Kind == PptxSceneCustomCommandKind.LineTo && current is { } lineStart)
            {
                (double X, double Y) end = ReadCustomGeometryPoint(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                segments.Add(CreateLineBezierSegment(lineStart, end));
                current = end;
            }
            else if (command.Kind == PptxSceneCustomCommandKind.CubicBezierTo && current is { } cubicStart)
            {
                List<(double X, double Y)> points = ReadCustomGeometryPoints(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                if (points.Count != 3)
                {
                    return false;
                }

                segments.Add(new BezierSegment(cubicStart.X, cubicStart.Y, points[0].X, points[0].Y, points[1].X, points[1].Y, points[2].X, points[2].Y));
                current = points[2];
            }
            else if (command.Kind == PptxSceneCustomCommandKind.QuadraticBezierTo && current is { } quadStart)
            {
                List<(double X, double Y)> points = ReadCustomGeometryPoints(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                if (points.Count != 2)
                {
                    return false;
                }

                segments.Add(CreateQuadraticBezierSegment(quadStart, points[0], points[1]));
                current = points[1];
            }
            else
            {
                return false;
            }
        }

        return hasMove && segments.Count > 0;
    }

    private static BezierSegment CreateLineBezierSegment((double X, double Y) start, (double X, double Y) end)
    {
        return new BezierSegment(
            start.X,
            start.Y,
            start.X + (end.X - start.X) / 3d,
            start.Y + (end.Y - start.Y) / 3d,
            start.X + (end.X - start.X) * 2d / 3d,
            start.Y + (end.Y - start.Y) * 2d / 3d,
            end.X,
            end.Y);
    }

    private static BezierSegment CreateQuadraticBezierSegment((double X, double Y) start, (double X, double Y) control, (double X, double Y) end)
    {
        return new BezierSegment(
            start.X,
            start.Y,
            start.X + (2d / 3d) * (control.X - start.X),
            start.Y + (2d / 3d) * (control.Y - start.Y),
            end.X + (2d / 3d) * (control.X - end.X),
            end.Y + (2d / 3d) * (control.Y - end.Y),
            end.X,
            end.Y);
    }

    private static void AppendCustomGeometryPath(
        PdfGraphicsBuilder graphics,
        PptxSceneCustomGeometry geometry,
        PptxSceneCustomPath path,
        double x,
        double y,
        double width,
        double height)
    {
        double coordinateWidth = Math.Max(1d, path.Width);
        double coordinateHeight = Math.Max(1d, path.Height);
        IReadOnlyDictionary<string, double> guides = BuildCustomGeometryGuides(
            geometry.Guides,
            coordinateWidth,
            coordinateHeight);
        (double X, double Y)? current = null;

        foreach (PptxSceneCustomCommand command in path.Commands)
        {
            if (command.Kind == PptxSceneCustomCommandKind.MoveTo)
            {
                current = ReadCustomGeometryPoint(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                graphics.MoveTo(current.Value.X, current.Value.Y);
            }
            else if (command.Kind == PptxSceneCustomCommandKind.LineTo)
            {
                current = ReadCustomGeometryPoint(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                graphics.LineTo(current.Value.X, current.Value.Y);
            }
            else if (command.Kind == PptxSceneCustomCommandKind.CubicBezierTo)
            {
                List<(double X, double Y)> points = ReadCustomGeometryPoints(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                if (points.Count == 3)
                {
                    graphics.CurveTo(points[0].X, points[0].Y, points[1].X, points[1].Y, points[2].X, points[2].Y);
                    current = points[2];
                }
            }
            else if (command.Kind == PptxSceneCustomCommandKind.QuadraticBezierTo)
            {
                List<(double X, double Y)> points = ReadCustomGeometryPoints(command, x, y, width, height, coordinateWidth, coordinateHeight, guides);
                if (points.Count == 2 && current is { } start)
                {
                    BezierSegment segment = CreateQuadraticBezierSegment(start, points[0], points[1]);
                    graphics.CurveTo(segment.Control1X, segment.Control1Y, segment.Control2X, segment.Control2Y, segment.EndX, segment.EndY);
                    current = points[1];
                }
            }
            else if (command.Kind == PptxSceneCustomCommandKind.ArcTo && current is { } arcStart)
            {
                current = AppendCustomGeometryArc(graphics, command, arcStart, width, height, coordinateWidth, coordinateHeight, guides);
            }
            else if (command.Kind == PptxSceneCustomCommandKind.Close)
            {
                graphics.ClosePath();
            }
        }
    }

    private static (double X, double Y) ReadCustomGeometryPoint(
        PptxSceneCustomCommand command,
        double x,
        double y,
        double width,
        double height,
        double coordinateWidth,
        double coordinateHeight,
        IReadOnlyDictionary<string, double> guides)
    {
        return command.Points.Count == 0
            ? (x, y + height)
            : MapCustomGeometryPoint(command.Points[0], x, y, width, height, coordinateWidth, coordinateHeight, guides);
    }

    private static List<(double X, double Y)> ReadCustomGeometryPoints(
        PptxSceneCustomCommand command,
        double x,
        double y,
        double width,
        double height,
        double coordinateWidth,
        double coordinateHeight,
        IReadOnlyDictionary<string, double> guides)
    {
        return command.Points
            .Select(point => MapCustomGeometryPoint(point, x, y, width, height, coordinateWidth, coordinateHeight, guides))
            .ToList();
    }

    private static (double X, double Y) MapCustomGeometryPoint(
        PptxSceneCustomPoint point,
        double x,
        double y,
        double width,
        double height,
        double coordinateWidth,
        double coordinateHeight,
        IReadOnlyDictionary<string, double> guides)
    {
        double pointX = ReadCustomGeometryValue(point.X, guides, allowPhysicalCoordinate: true);
        double pointY = ReadCustomGeometryValue(point.Y, guides, allowPhysicalCoordinate: true);
        return (x + pointX / coordinateWidth * width, y + height - pointY / coordinateHeight * height);
    }

    private static (double X, double Y) AppendCustomGeometryArc(
        PdfGraphicsBuilder graphics,
        PptxSceneCustomCommand arc,
        (double X, double Y) start,
        double width,
        double height,
        double coordinateWidth,
        double coordinateHeight,
        IReadOnlyDictionary<string, double> guides)
    {
        double pathRadiusX = Math.Abs(ReadCustomGeometryValue(arc.RadiusX, guides, allowPhysicalCoordinate: true));
        double pathRadiusY = Math.Abs(ReadCustomGeometryValue(arc.RadiusY, guides, allowPhysicalCoordinate: true));
        double radiusX = pathRadiusX / coordinateWidth * width;
        double radiusY = pathRadiusY / coordinateHeight * height;
        double startDegrees = ReadCustomGeometryValue(arc.StartAngle, guides) / 60000d;
        double sweepDegrees = ReadCustomGeometryValue(arc.SweepAngle, guides) / 60000d;
        if (radiusX <= PptxTextMetricRules.TextStateTolerance ||
            radiusY <= PptxTextMetricRules.TextStateTolerance ||
            !double.IsFinite(startDegrees) || !double.IsFinite(sweepDegrees))
        {
            return start;
        }

        // DrawingML angles describe rays in the path's own coordinates. Page
        // scaling applies only after the ellipse parameter has been resolved.
        var (startAngle, partialSweep) = ReadEllipseParameterArc(startDegrees, sweepDegrees % 360d, pathRadiusX, pathRadiusY);
        double sweepAngle = Math.Truncate(sweepDegrees / 360d) * Math.Tau + partialSweep;
        if (Math.Abs(sweepAngle) <= PptxTextMetricRules.TextStateTolerance) return start;

        double centerX = start.X - radiusX * Math.Cos(startAngle);
        double centerY = start.Y + radiusY * Math.Sin(startAngle);
        int segments = Math.Max(1, (int)Math.Ceiling(Math.Abs(sweepAngle) / (Math.PI / 2d)));
        double delta = sweepAngle / segments;
        double angle = startAngle;
        (double X, double Y) current = start;
        for (int i = 0; i < segments; i++)
        {
            current = AppendEllipseParameterArcSegment(graphics, centerX, centerY, radiusX, radiusY, angle, delta, moveToStart: false);
            angle += delta;
        }

        return current;
    }

    private static IReadOnlyDictionary<string, double> BuildCustomGeometryGuides(IReadOnlyList<PptxSceneCustomGuide> customGuides,
        double width, double height, bool requireResolvedOperands = false, CancellationToken cancellationToken = default)
    {
        const int angleUnitsPerDegree = 60000;
        double shortSide = Math.Min(width, height);
        var guides = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase)
        {
            ["w"] = width,
            ["h"] = height,
            ["l"] = 0d,
            ["t"] = 0d,
            ["r"] = width,
            ["b"] = height,
            ["hc"] = width / 2d,
            ["vc"] = height / 2d,
            ["ss"] = shortSide,
            ["ls"] = Math.Max(width, height),
            ["wd2"] = width / 2d,
            ["wd3"] = width / 3d,
            ["wd4"] = width / 4d,
            ["wd5"] = width / 5d,
            ["wd6"] = width / 6d,
            ["wd8"] = width / 8d,
            ["wd10"] = width / 10d,
            ["hd2"] = height / 2d,
            ["hd3"] = height / 3d,
            ["hd4"] = height / 4d,
            ["hd5"] = height / 5d,
            ["hd6"] = height / 6d,
            ["hd8"] = height / 8d,
            ["ssd2"] = shortSide / 2d,
            ["ssd4"] = shortSide / 4d,
            ["ssd6"] = shortSide / 6d,
            ["ssd8"] = shortSide / 8d,
            ["ssd16"] = shortSide / 16d,
            ["ssd32"] = shortSide / 32d,
            ["cd2"] = 180 * angleUnitsPerDegree,
            ["cd4"] = 90 * angleUnitsPerDegree,
            ["cd8"] = 45 * angleUnitsPerDegree,
            ["3cd4"] = 270 * angleUnitsPerDegree,
            ["3cd8"] = 135 * angleUnitsPerDegree,
            ["5cd8"] = 225 * angleUnitsPerDegree,
            ["7cd8"] = 315 * angleUnitsPerDegree
        };

        foreach (PptxSceneCustomGuide guide in customGuides)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!string.IsNullOrWhiteSpace(guide.Name) && !string.IsNullOrWhiteSpace(guide.Formula))
            {
                guides[guide.Name] = EvaluateCustomGeometryFormula(guide.Formula, guides, requireResolvedOperands);
            }
        }

        return guides;
    }

    private static double EvaluateCustomGeometryFormula(string formula, IReadOnlyDictionary<string, double> guides,
        bool requireResolvedOperands)
    {
        string[] parts = formula.Split(' ', StringSplitOptions.RemoveEmptyEntries);
        double unresolved = requireResolvedOperands ? double.NaN : 0d;
        if (parts.Length == 0) return unresolved;
        if (requireResolvedOperands)
        {
            foreach (string operand in parts.AsSpan(1))
                if (!double.IsFinite(ReadCustomGeometryValue(operand, guides, unresolvedValue: unresolved))) return unresolved;
        }

        return parts[0] switch
        {
            "val" when HasOperands(1) => ReadCustomGeometryValue(parts[1], guides),
            "+-" when HasOperands(3) => ReadCustomGeometryValue(parts[1], guides) +
                ReadCustomGeometryValue(parts[2], guides) -
                ReadCustomGeometryValue(parts[3], guides),
            "*/" or "+/" when HasOperands(3) => EvaluateQuotient(),
            "abs" when HasOperands(1) => Math.Abs(ReadCustomGeometryValue(parts[1], guides)),
            "min" when HasOperands(2) => Math.Min(ReadCustomGeometryValue(parts[1], guides), ReadCustomGeometryValue(parts[2], guides)),
            "max" when HasOperands(2) => Math.Max(ReadCustomGeometryValue(parts[1], guides), ReadCustomGeometryValue(parts[2], guides)),
            "pin" when HasOperands(3) => EvaluatePin(),
            "?:" when HasOperands(3) => ReadCustomGeometryValue(parts[1], guides) > 0d
                ? ReadCustomGeometryValue(parts[2], guides)
                : ReadCustomGeometryValue(parts[3], guides),
            "sin" when HasOperands(2) => ReadCustomGeometryValue(parts[1], guides) *
                Math.Sin(DegreesToRadians(ReadCustomGeometryValue(parts[2], guides) / 60000d)),
            "cos" when HasOperands(2) => ReadCustomGeometryValue(parts[1], guides) *
                Math.Cos(DegreesToRadians(ReadCustomGeometryValue(parts[2], guides) / 60000d)),
            _ => unresolved
        };

        bool HasOperands(int count) => requireResolvedOperands ? parts.Length == count + 1 : parts.Length > count;

        double EvaluatePin()
        {
            double minimum = ReadCustomGeometryValue(parts[1], guides);
            double value = ReadCustomGeometryValue(parts[2], guides);
            if (value < minimum)
            {
                return minimum;
            }

            double maximum = ReadCustomGeometryValue(parts[3], guides);
            return value > maximum ? maximum : value;
        }

        double EvaluateQuotient()
        {
            double divisor = ReadCustomGeometryValue(parts[3], guides);
            if (divisor == 0d)
            {
                return unresolved;
            }

            double left = ReadCustomGeometryValue(parts[1], guides);
            double right = ReadCustomGeometryValue(parts[2], guides);
            double numerator = parts[0] == "*/" ? left * right : left + right;
            return numerator / divisor;
        }
    }

    private static double ReadCustomGeometryValue(string? value, IReadOnlyDictionary<string, double> guides,
        bool allowPhysicalCoordinate = false, double unresolvedValue = 0d)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return unresolvedValue;
        }

        if (double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed))
        {
            return parsed;
        }

        if (guides.TryGetValue(value, out double guide))
        {
            return guide;
        }

        return allowPhysicalCoordinate && OoxUnits.ReadCoordinateEmus(value) is { } coordinate ? coordinate : unresolvedValue;
    }

    private static double DegreesToRadians(double degrees)
    {
        return degrees * Math.PI / 180d;
    }
}
