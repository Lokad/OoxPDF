using System.Globalization;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static bool ApplyShapeStrokeJoin(PdfGraphicsBuilder graphics, int? join, double? miterLimit)
    {
        if (join is { } value)
        {
            graphics.SetLineJoin(value);
        }

        if (join != 0 || miterLimit is not { } limit) return false;

        graphics.SaveState();
        graphics.SetMiterLimit(limit);
        return true;
    }

    private const int OfficeArrowTailConnectorSamplesPerSegment = 61;
    private const int OfficeTriangleTailConnectorSamplesPerSegment = 54;
    private const int OfficeStealthTailConnectorSamplesPerSegment = 66;
    private const double OfficeArrowheadLengthFactor = 4.423333d;
    private const double OfficeTriangleTailMinimumLength = 5d;
    private const double OfficeTriangleTailLengthFactor = 3.5d;
    private const double OfficeTriangleTailHalfWidthFactor = 0.45d;
    private const double OfficeStraightTriangleLineEndLengthFactor = 4d;
    private const double OfficeStraightTriangleLineEndHalfWidthFactor = 1.5d;
    private const double OfficeStraightConnectorTriangleLineEndHalfWidthFactor = 2d;
    private const double OfficeStraightTriangleLineEndOverlapFactor = 2d / 3d;
    private const double OfficeStraightStealthLineEndLengthFactor = 3d;
    private const double OfficeStraightStealthLineEndWidthFactor = 3d;
    private const double OfficeStraightStealthLineEndMinimumSize = 6d;
    private const double OfficeStraightStealthLineEndNotchFactor = 2d / 3d;
    private const double OfficePresetArcDefaultStartGuide = 16200000d;
    private const double OfficePresetArcDefaultEndGuide = 0d;
    private const double OfficePresetArcFlatteningTolerance = 0.015d;
    private const double OfficePresetArcMaximumFlatteningDegrees = 4.5d;
    private const double OfficeShapeEffectRasterPixelsPerPoint = 1d;
    private const int OfficeShapeEffectRasterMaxPixelsPerSide = 2048;
    private const double OfficeOuterShadowRasterExtentFactor = 1.25d;

    private static void RenderBackground(PptxRenderContext context, OoxPackage package, PdfGraphicsBuilder graphics,
        List<PdfImageResource> images, ref int imageIndex)
    {
        // Backgrounds are inherited alternatives, not composited source layers.
        // A transparent override must not reveal the overridden master/layout.
        var (background, owner) = context.BackgroundSelection;
        ShapePictureFill? picture = background.HasStretchPicture ? ToShapePictureFill(background.PictureFill) : null;
        PdfImageResource? image = null;
        if (picture is { } fill)
        {
            if (fill.TargetPartName is null)
                context.DiagnosticSink?.Invoke(new OoxPdfDiagnostic("IMAGE_MISSING_RELATIONSHIP", OoxPdfSeverity.Error,
                    "Slide background image relationship could not be resolved.", owner ?? context.SceneSlide.PartName,
                    SlideIndex: context.SlideNumber, Feature: "background image", Fallback: "White"));
            else
            {
                fill = fill with { Resource = PptxSceneBuilder.ReadImageResource(package, fill.TargetPartName) };
                image = PrepareShapePictureFill(fill, context.DiagnosticSink, context.SlideNumber, context.ImageCache,
                    ref imageIndex, context.CancellationToken);
            }
        }
        graphics.SaveState();
        ClipSlideBoundsEvenOdd(context.Document, graphics);
        double width = context.Document.SlideWidthPoints;
        double height = context.Document.SlideHeightPoints;
        if (image is not null && picture is { } pictureFill)
        {
            RenderShapePictureFill(graphics, images, image, pictureFill, "rect", 0d, 0d, width, height,
                adjustments: null, sourceBounds: default);
        }
        else if (background.GradientFill is { } sourceGradient && ToGradientFill(sourceGradient) is { } gradient)
        {
            DrawLinearGradientFill(graphics, gradient, 0d, 0d, width, height);
        }
        else
        {
            if (background.HasFill && background.Alpha < 0.999d)
            {
                graphics.SetAlpha(background.Alpha, 1d);
            }
            RgbColor color = background.SolidOrWhiteColor;
            graphics.SetFillRgb(color.Red, color.Green, color.Blue);
            graphics.FillRectangleEvenOdd(0, 0, width, height);
        }
        graphics.RestoreState();
    }

    private static bool IsStraightVectorLinePreset(string preset) =>
        preset is "line" or "lineInv" or "straightConnector1";

    private static PdfRectangle? RenderShape(
        PptxSceneNode shape,
        PptxRenderContext context,
        PdfGraphicsBuilder graphics,
        GroupTransform groupTransform,
        List<PdfImageResource>? images,
        Dictionary<string, RasterPicture>? imageCache,
        ref int imageIndex,
        CancellationToken cancellationToken,
        PptxSceneFillStyle? backgroundFill,
        PptxSceneGradientFill? backgroundGradient,
        ShapeBounds? groupFillBounds,
        string? sourcePartName)
    {
        cancellationToken.ThrowIfCancellationRequested();
        if (shape.Shape is null || shape.Source.Element(PresentationNamespace + "spPr") is not { } properties)
        {
            return null;
        }

        ShapeBounds? bounds = shape.Bounds is { } direct ? ToShapeBounds(direct) : null;
        if (bounds is null && shape.Kind == PptxSceneNodeKind.Shape && shape.IsPlaceholder &&
            PptxSceneBuilder.IsAbsentOrEmptyTransform(properties.Element(DrawingNamespace + "xfrm")))
        {
            // Only the frame comes from the same placeholder owner as the text.
            bounds = ReadInheritedSceneShapeBounds(shape, context);
        }
        if (bounds is null)
        {
            return null;
        }

        var sourceGradient = shape.Shape.GradientFill;
        GradientFill? gradient = backgroundFill is null && !shape.Shape.UsesGroupGradientFill &&
            !(shape.Shape.CustomGeometry.HasGeometry && sourceGradient.HasUnsupportedGradient)
            ? ToGradientFill(sourceGradient)
            : null;
        (GradientFill Fill, ShapeBounds? Owner)? independentGradient = null;
        if (backgroundGradient is { } slideGradient && ToGradientFill(slideGradient) is { } slideFill)
            independentGradient = (slideFill, null);
        else if (backgroundFill is null && shape.Shape.UsesGroupGradientFill && !sourceGradient.HasUnsupportedGradient &&
            groupFillBounds is { Width: > 0, Height: > 0 } owner && ToGradientFill(sourceGradient) is { } groupFill)
            independentGradient = (groupFill, owner);
        ShapeBounds physicalBounds = MapShapeLeafBounds(shape, bounds.Value, groupTransform);
        PptxSceneShapePictureFill sourcePicture = shape.Shape.PictureFill;
        ShapePictureFill? pictureFill = backgroundFill is null ? ToShapePictureFill(sourcePicture) : null;
        if (pictureFill is not null && sourcePicture.UsesGroupFrame &&
            (groupFillBounds != physicalBounds || sourcePicture.KeepTextureOrientation))
        {
            // The local picture painter can share the resolved frame when the
            // shape and group occupy the same geometry and sampling basis.
            context.DiagnosticSink?.Invoke(new OoxPdfDiagnostic(
                "PPTX_UNSUPPORTED_GROUP_PICTURE_FRAME", OoxPdfSeverity.Warning,
                "Group picture fills with distinct frames or fixed texture orientation were ignored.",
                sourcePartName ?? context.SceneSlide.PartName, PageIndex: null, SlideIndex: context.SlideNumber,
                Feature: "group picture fill", Fallback: "Ignored"));
            pictureFill = null;
        }
        if (sourcePicture.UsesGroupFrame && sourcePicture.HasTile)
            pictureFill = null;
        return RenderShape(
            context.Document,
            graphics,
            context.DiagnosticSink,
            context.SlideNumber,
            images,
            imageCache,
            ref imageIndex,
            bounds.Value,
            physicalBounds,
            shape.Shape.Preset,
            shape.Shape.PresetAdjustments,
            shape.Shape.HasCustomGeometry,
            shape.Shape.CustomGeometry,
            backgroundFill ?? shape.Shape.Fill,
            gradient,
            independentGradient,
            backgroundFill is null ? shape.Shape.PatternFill : default,
            pictureFill,
            ToGlow(shape.Shape.Glow),
            ToDrawingOuterShadow(shape.Shape.OuterShadow, shape, bounds.Value,
                bounds.Value.RotationDegrees != 0d || bounds.Value.FlipHorizontal || bounds.Value.FlipVertical),
            ToLineStyle(shape.Shape.Line) with
            {
                OutlineGradient = shape.Shape.OutlineGradient is { } outline ? ToGradientFill(outline) : null
            },
            shape.Shape.HeadEnd,
            shape.Shape.TailEnd,
            shape.HyperlinkClick.IsDefined,
            cancellationToken);
    }

    private static ShapeBounds? ReadInheritedSceneShapeBounds(PptxSceneNode node, PptxRenderContext context) =>
        ReadShapeBounds(node.Source, FindInheritedPlaceholderShapes(node.Source, context.InheritedXml), out _);

    private static PdfRectangle? RenderShape(
        PptxDocument document,
        PdfGraphicsBuilder graphics,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        int slideIndex,
        List<PdfImageResource>? images,
        Dictionary<string, RasterPicture>? imageCache,
        ref int imageIndex,
        ShapeBounds rawBounds,
        ShapeBounds bounds,
        string preset,
        IReadOnlyDictionary<string, double>? presetAdjustments,
        bool hasCustomGeometry,
        PptxSceneCustomGeometry? customGeometryOverride,
        PptxSceneFillStyle fillStyle,
        GradientFill? gradientFillOverride,
        (GradientFill Fill, ShapeBounds? Owner)? independentGradient,
        PptxScenePatternFill patternFill,
        ShapePictureFill? pictureFillOverride,
        Glow? glowOverride,
        OuterShadow? outerShadowOverride,
        LineStyle line,
        PptxSceneLineEnd headEnd,
        PptxSceneLineEnd tailEnd,
        bool hasHyperlink,
        CancellationToken cancellationToken)
    {
        double x = OoxUnits.EmuToPoints(bounds.X);
        double yTop = OoxUnits.EmuToPoints(bounds.Y);
        double width = OoxUnits.EmuToPoints(bounds.Width);
        double height = OoxUnits.EmuToPoints(bounds.Height);
        double y = document.SlideHeightPoints - yTop - height;
        bool transformed = bounds.RotationDegrees != 0d || bounds.FlipHorizontal || bounds.FlipVertical;
        bool isStraightLine = IsStraightVectorLinePreset(preset);

        RgbColor fill = fillStyle.Color;
        double fillAlpha = fillStyle.Alpha;
        bool hasFill = fillStyle.HasFill && !patternFill.IsFullyTransparent;
        GradientFill? gradientFill = gradientFillOverride;
        RgbColor stroke = line.Color;
        double lineWidth = line.Width;
        double strokeAlpha = line.Alpha;
        bool hasStroke = line.HasLine;
        bool hasDash = line.HasDash;
        IReadOnlyList<double> dashPattern = line.DashPattern;
        int? lineCap = line.Cap;
        int? lineJoin = line.Join;
        PptxSceneCustomGeometry? sceneCustomGeometry = customGeometryOverride is { HasGeometry: true } ? customGeometryOverride : null;
        PptxSceneCustomPath? customGradientPath = null;
        if (sceneCustomGeometry is not null && (gradientFill is not null || independentGradient is not null))
        {
            if (!TryResolveCustomShapeFillPath(sceneCustomGeometry, out customGradientPath, requireNormalFill: true))
                customGradientPath = null;
        }
        var framedGradient = independentGradient.HasValue &&
            (sceneCustomGeometry is null ? CanClipPresetFill(preset) : customGradientPath is not null)
            ? independentGradient : null;
        if (framedGradient is { } framedFill)
            gradientFill = framedFill.Fill;
        PptxSceneCustomPath? customPictureMask = null;
        PdfImageResource? pictureResource = null;
        if (framedGradient is null && images is not null && pictureFillOverride is { } pictureFill &&
            (sceneCustomGeometry is null
                ? CanClipPresetFill(preset)
                : TryResolveCustomShapeFillPath(sceneCustomGeometry, out customPictureMask) && customPictureMask is not null))
        {
            pictureResource = PrepareShapePictureFill(pictureFill, diagnosticSink, slideIndex, imageCache, ref imageIndex, cancellationToken);
        }

        if (transformed)
        {
            graphics.SaveState();
            ApplyShapeTransform(graphics, x, y, width, height, bounds);
        }

        bool hasOuterShadow = outerShadowOverride is not null;
        OuterShadow outerShadow;
        outerShadow = outerShadowOverride ?? default;

        if (glowOverride is { } glow &&
            CanRenderGlowPreset(preset) &&
            images is not null)
        {
            DrawRasterGlow(graphics, x, y, width, height, glow, images, ref imageIndex, cancellationToken);
        }

        if (hasOuterShadow && !isStraightLine && preset is not ("curvedConnector2" or "curvedConnector3") &&
            sceneCustomGeometry is null && !hasCustomGeometry)
        {
            if (outerShadow.BlurRadius > 0d && images is not null &&
                (preset is "rect" or "roundRect" || HasPresetPolygonContour(preset)))
            {
                DrawRasterOuterShadow(graphics, x, y, width, height, outerShadow, images, ref imageIndex,
                    preset, presetAdjustments, cancellationToken);
            }
            else
            {
                DrawOuterShadow(graphics, preset, x, y, width, height, outerShadow, presetAdjustments);
            }
        }

        if (sceneCustomGeometry is not null)
        {
            bool paintSolidFill = hasFill;
            bool paintedGradient = false;
            if (gradientFill is not null && customGradientPath is not null)
            {
                graphics.SaveState();
                ClipToCustomShape(graphics, sceneCustomGeometry, customGradientPath, x, y, width, height);
                DrawShapeGradient(gradientFill);
                graphics.RestoreState();
                paintSolidFill = false;
                paintedGradient = true;
            }
            else if (customPictureMask is not null && pictureResource is not null &&
                pictureFillOverride is { } customFill && images is not null)
            {
                RenderShapePictureFill(graphics, images, pictureResource, customFill, preset,
                    x, y, width, height, presetAdjustments, rawBounds, (sceneCustomGeometry, customPictureMask));
                paintSolidFill = false;
            }

            RenderCustomGeometry(
                sceneCustomGeometry,
                graphics,
                x,
                y,
                width,
                height,
                paintSolidFill,
                paintedGradient,
                fill,
                fillAlpha,
                hasStroke,
                stroke,
                lineWidth,
                strokeAlpha,
                hasDash,
                dashPattern,
                lineCap,
                lineJoin,
                line.MiterLimit,
                headEnd,
                tailEnd,
                cancellationToken);
            if (transformed)
            {
                graphics.RestoreState();
            }

            return null;
        }

        if (isStraightLine)
        {
            if (hasStroke)
            {
                bool transparentStroke = strokeAlpha < 0.999d;
                if (transparentStroke)
                {
                    graphics.SaveState();
                    graphics.SetAlpha(strokeAlpha, strokeAlpha);
                }

                double x1 = x;
                double y1 = document.SlideHeightPoints - yTop;
                double x2 = x + width;
                double y2 = document.SlideHeightPoints - yTop - height;
                if (preset == "lineInv")
                {
                    (y1, y2) = (y2, y1);
                }

                bool hasHeadArrow = IsFilledTriangleArrow(headEnd);
                bool hasTailArrow = IsFilledTriangleArrow(tailEnd);
                bool hasStealthEnd = headEnd.Kind == PptxSceneLineEndKind.Stealth || tailEnd.Kind == PptxSceneLineEndKind.Stealth;
                bool isStraightConnector = preset == "straightConnector1";
                double triangleHalfWidthFactor = isStraightConnector
                    ? OfficeStraightConnectorTriangleLineEndHalfWidthFactor
                    : OfficeStraightTriangleLineEndHalfWidthFactor;
                // Office fills stealth-tailed straight bodies (seven renders); unflipped straight
                // connectors take the filled body too while transformed (grouped or rotated)
                // shapes keep the legacy stroked path for lack of Office evidence there.
                bool useFilledStealthBody = !isStraightConnector || rawBounds.FlipHorizontal || rawBounds.FlipVertical || !transformed;
                // A zero-width stroke needs PDF hairline paint. Its filled shaft would have no area.
                bool canFillShaft = lineWidth > 0d && !hasDash && lineCap is null;
                if (canFillShaft && hasStealthEnd && useFilledStealthBody &&
                    headEnd.Kind is PptxSceneLineEndKind.None or PptxSceneLineEndKind.Stealth &&
                    tailEnd.Kind is PptxSceneLineEndKind.None or PptxSceneLineEndKind.Stealth)
                {
                    graphics.SetFillRgb(stroke.Red, stroke.Green, stroke.Blue);
                    FillStealthEndedLine(graphics, x1, y1, x2, y2, lineWidth, headEnd, tailEnd);
                }
                else if (canFillShaft && (hasHeadArrow || hasTailArrow) &&
                    headEnd.Kind is PptxSceneLineEndKind.None or PptxSceneLineEndKind.Triangle or PptxSceneLineEndKind.Arrow &&
                    tailEnd.Kind is PptxSceneLineEndKind.None or PptxSceneLineEndKind.Triangle or PptxSceneLineEndKind.Arrow)
                {
                    graphics.SetFillRgb(stroke.Red, stroke.Green, stroke.Blue);
                    FillStraightArrowedLine(graphics, x1, y1, x2, y2, lineWidth,
                        headEnd.Kind, tailEnd.Kind, triangleHalfWidthFactor);
                }
                else
                {
                    graphics.SetStrokeRgb(stroke.Red, stroke.Green, stroke.Blue);
                    graphics.SetLineWidth(lineWidth);
                    if (hasDash)
                    {
                        graphics.SetLineDash(dashPattern);
                    }

                    if (lineCap is { } cap)
                    {
                        graphics.SetLineCap(cap);
                        graphics.SetLineJoin(1);
                    }

                    graphics.StrokeLine(x1, y1, x2, y2);
                    graphics.SetFillRgb(stroke.Red, stroke.Green, stroke.Blue);
                    FillLineEndMarker(graphics, headEnd, x1, y1, (x1 - x2, y1 - y2), lineWidth, triangleHalfWidthFactor);
                    FillLineEndMarker(graphics, tailEnd, x2, y2, (x2 - x1, y2 - y1), lineWidth, triangleHalfWidthFactor);
                    if (hasDash)
                    {
                        graphics.ClearLineDash();
                    }

                    if (lineCap is not null)
                    {
                        graphics.SetLineCap(0);
                        graphics.SetLineJoin(0);
                    }
                }

                if (transparentStroke)
                {
                    graphics.RestoreState();
                }
            }

            if (transformed)
            {
                graphics.RestoreState();
            }

            return CollapsedStrokeLinkBounds(lineCap);
        }

        if (preset is "curvedConnector2" or "curvedConnector3")
        {
            if (hasStroke)
            {
                bool transparentStroke = strokeAlpha < 0.999d;
                if (transparentStroke)
                {
                    graphics.SaveState();
                    graphics.SetAlpha(strokeAlpha, strokeAlpha);
                }

                graphics.SetStrokeRgb(stroke.Red, stroke.Green, stroke.Blue);
                graphics.SetLineWidth(lineWidth);
                if (hasDash)
                {
                    graphics.SetLineDash(dashPattern);
                }

                if (lineCap is { } cap)
                {
                    graphics.SetLineCap(cap);
                    graphics.SetLineJoin(1);
                }

                if (!hasDash &&
                    lineCap is null &&
                    headEnd.IsNone &&
                    tailEnd.Kind is PptxSceneLineEndKind.Triangle or PptxSceneLineEndKind.Arrow or PptxSceneLineEndKind.Stealth)
                {
                    graphics.SetFillRgb(stroke.Red, stroke.Green, stroke.Blue);
                    if (!TryFillCurvedConnectorPreset(
                        graphics,
                        preset,
                        x,
                        yTop,
                        width,
                        height,
                        document.SlideHeightPoints,
                        lineWidth,
                        tailEnd,
                        presetAdjustments))
                    {
                        DrawCurvedConnectorPreset(
                            graphics,
                            preset,
                            x,
                            yTop,
                            width,
                            height,
                            document.SlideHeightPoints,
                            stroke,
                            lineWidth,
                            headEnd,
                            tailEnd,
                            presetAdjustments);
                    }
                }
                else
                {
                    DrawCurvedConnectorPreset(
                        graphics,
                        preset,
                        x,
                        yTop,
                        width,
                        height,
                        document.SlideHeightPoints,
                        stroke,
                        lineWidth,
                        headEnd,
                        tailEnd,
                        presetAdjustments);
                }

                if (hasDash)
                {
                    graphics.ClearLineDash();
                }

                if (lineCap is not null)
                {
                    graphics.SetLineCap(0);
                    graphics.SetLineJoin(0);
                }

                if (transparentStroke)
                {
                    graphics.RestoreState();
                }
            }

            if (transformed)
            {
                graphics.RestoreState();
            }

            return CollapsedStrokeLinkBounds(lineCap);
        }

        bool repeatSlideClipBeforeFill = hasStroke && hasFill && !transformed;
        if (repeatSlideClipBeforeFill)
        {
            ClipSlideBoundsEvenOdd(document, graphics);
        }

        if (gradientFill is not null)
        {
            graphics.SaveState();
            ClipToPresetShape(graphics, preset, x, y, width, height, presetAdjustments);

            DrawShapeGradient(gradientFill);

            graphics.RestoreState();
        }
        else if (pictureResource is not null && pictureFillOverride is { } presetFill && images is not null)
        {
            RenderShapePictureFill(graphics, images, pictureResource, presetFill, preset,
                x, y, width, height, presetAdjustments, rawBounds);
        }
        else if (patternFill is { HasPattern: true, IsFullyTransparent: false })
        {
            graphics.SetFillRgb(patternFill.Background.Red, patternFill.Background.Green, patternFill.Background.Blue);
            DrawPresetFill(graphics, preset, x, y, width, height, presetAdjustments);
            StrokeShapePatternFill(graphics, preset, x, y, width, height, patternFill, presetAdjustments);
        }
        else if (hasFill)
        {
            bool transparentFill = fillAlpha < 0.999d;
            if (transparentFill)
            {
                graphics.SaveState();
                graphics.SetAlpha(fillAlpha, 1d);
            }

            graphics.SetFillRgb(fill.Red, fill.Green, fill.Blue);
            if (transparentFill || !TryDrawOpaquePresetFaces(graphics, preset, x, y, width, height, presetAdjustments, fill))
            {
                DrawPresetFill(graphics, preset, x, y, width, height, presetAdjustments);
            }

            if (transparentFill)
            {
                graphics.RestoreState();
            }
        }

        bool strokedFrame = false;
        if (hasStroke)
        {
            if (hasFill && !repeatSlideClipBeforeFill)
            {
                if (transformed)
                {
                    graphics.RestoreState();
                    ClipSlideBoundsEvenOdd(document, graphics);
                    graphics.SaveState();
                    ApplyShapeTransform(graphics, x, y, width, height, bounds);
                }
                else
                {
                    ClipSlideBoundsEvenOdd(document, graphics);
                }
            }

            bool useFilledLineEndOutline = preset == "arc" &&
                !hasDash &&
                lineCap is null &&
                headEnd.IsNone &&
                tailEnd.Kind is PptxSceneLineEndKind.Triangle or PptxSceneLineEndKind.Arrow or PptxSceneLineEndKind.Stealth;
            bool insetRectangle = line.Inset && preset == "rect" && !hasCustomGeometry && !hasDash &&
                width > 0d && height > 0d && lineWidth > 0d;
            bool transparentStroke = strokeAlpha < 0.999d;
            bool gradientStroke = line.OutlineGradient is not null;
            if (insetRectangle || transparentStroke || gradientStroke)
                graphics.SaveState();
            if (insetRectangle)
                graphics.ClipRectangle(x, y, width, height);
            if (transparentStroke)
            {
                graphics.SetAlpha(useFilledLineEndOutline ? strokeAlpha : 1d, strokeAlpha);
            }

            if (line.OutlineGradient is { } outlineGradient)
            {
                // The centered stroke's outer bounds own its color axis.
                double outset = lineWidth / 2d;
                PdfAxialShading shading = CreateDrawingLinearShading(outlineGradient,
                    x - outset, y - outset, width + lineWidth, height + lineWidth);
                graphics.SetStrokeShadingPattern(new PdfShadingPattern(shading, new PdfPatternMatrix(1d, 0d, 0d, 1d, 0d, 0d)));
            }
            else
            {
                graphics.SetStrokeRgb(stroke.Red, stroke.Green, stroke.Blue);
            }
            // The interior half of a doubled inset stroke supplies the authored width.
            graphics.SetLineWidth(insetRectangle ? 2d * lineWidth : lineWidth);
            if (hasDash)
            {
                graphics.SetLineDash(dashPattern);
            }

            int? appliedLineJoin = lineJoin ?? (lineCap is null ? null : 1);
            if (lineCap is { } cap)
            {
                graphics.SetLineCap(cap);
            }

            bool restoreMiter = ApplyShapeStrokeJoin(graphics, appliedLineJoin, line.MiterLimit);

            if (preset == "arc")
            {
                if (useFilledLineEndOutline)
                {
                    graphics.SetFillRgb(stroke.Red, stroke.Green, stroke.Blue);
                }

                if (!useFilledLineEndOutline ||
                    !TryFillPresetArcLineEndOutline(graphics, x, y, width, height, lineWidth, tailEnd, presetAdjustments))
                {
                    DrawPresetArcStroke(graphics, x, y, width, height, presetAdjustments);
                }
            }
            else
            {
                strokedFrame = StrokePresetShape(graphics, preset, x, y, width, height, presetAdjustments);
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

            if (insetRectangle || transparentStroke || gradientStroke)
            {
                graphics.RestoreState();
            }
        }

        if (transformed)
        {
            graphics.RestoreState();
        }

        return strokedFrame ? CollapsedStrokeLinkBounds(cap: null) : null;

        void DrawShapeGradient(GradientFill gradient)
        {
            if (framedGradient is not { } framed)
            {
                DrawLinearGradientFill(graphics, gradient, x, y, width, height);
                return;
            }

            if (transformed)
            {
                // The clip already follows the shape. Restore the slide basis
                // before applying the shading owner's turn and reflection.
                var (a, b, c, d, e, f) = ShapeTransformMatrix(x, y, width, height, bounds);
                graphics.Transform(a, c, b, d, -a * e - b * f, -c * e - d * f);
            }

            if (framed.Owner is not { } owner)
            {
                DrawLinearGradientFill(graphics, gradient, 0d, 0d, document.SlideWidthPoints, document.SlideHeightPoints);
                return;
            }

            double ownerX = OoxUnits.EmuToPoints(owner.X);
            double ownerWidth = OoxUnits.EmuToPoints(owner.Width);
            double ownerHeight = OoxUnits.EmuToPoints(owner.Height);
            double ownerY = document.SlideHeightPoints - OoxUnits.EmuToPoints(owner.Y) - ownerHeight;
            if (owner.RotationDegrees != 0d || owner.FlipHorizontal || owner.FlipVertical)
                ApplyShapeTransform(graphics, ownerX, ownerY, ownerWidth, ownerHeight, owner);
            DrawLinearGradientFill(graphics, gradient, ownerX, ownerY, ownerWidth, ownerHeight);
        }

        PdfRectangle? CollapsedStrokeLinkBounds(int? cap)
        {
            if (!hasHyperlink || !hasStroke || strokeAlpha <= 0d || lineWidth <= 0d ||
                !((width == 0d && height > 0d) || (width > 0d && height == 0d)))
            {
                return null;
            }

            // A stroke supplies area around the collapsed frame. Use the
            // original frame as the pivot for the paint and link transforms.
            double halfStroke = lineWidth / 2d;
            double endCap = cap is 1 or 2 ? halfStroke : 0d;
            double padX = width == 0d ? halfStroke : endCap;
            double padY = height == 0d ? halfStroke : endCap;
            var frame = new PdfRectangle(x - padX, y - padY, width + 2d * padX, height + 2d * padY);
            return transformed ? TransformedRectangleBounds(frame, ShapeTransformMatrix(x, y, width, height, bounds)) : frame;
        }
    }
}
