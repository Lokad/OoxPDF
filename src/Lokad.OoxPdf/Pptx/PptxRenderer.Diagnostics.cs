using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    internal static void EmitUnsupportedFeatureDiagnostics(PptxSceneSlide sceneSlide, XDocument slideXml, string partName, int slideIndex, Action<OoxPdfDiagnostic>? diagnosticSink, HashSet<string> warnedParts,
        IReadOnlyDictionary<PptxTextSpanMemoKey, IReadOnlyList<PptxPositionedTextSpan>>? textSpanMemo, CancellationToken cancellationToken)
    {
        if (diagnosticSink is null)
        {
            return;
        }

        var emitted = new HashSet<string>(StringComparer.Ordinal);
        void Emit(string id, string feature, string? sourcePartName = null)
        {
            if (!emitted.Add(id))
            {
                return;
            }

            diagnosticSink(new OoxPdfDiagnostic(
                id,
                OoxPdfSeverity.Warning,
                $"Unsupported PPTX feature '{feature}' was detected and ignored.",
                sourcePartName ?? partName,
                PageIndex: null,
                SlideIndex: slideIndex,
                Feature: feature,
                Fallback: "Ignored"));
        }

        void EmitTextOverflow(string? sourcePartName = null)
        {
            const string id = "PPTX_UNSUPPORTED_TEXT_OVERFLOW";
            if (!emitted.Add(id))
            {
                return;
            }

            diagnosticSink(new OoxPdfDiagnostic(
                id,
                OoxPdfSeverity.Warning,
                "PPTX text vertical overflow uses ellipsis; local clipping was applied, but the ellipsis marker is not rendered.",
                sourcePartName ?? partName,
                PageIndex: null,
                SlideIndex: slideIndex,
                Feature: "text vertical overflow ellipsis marker",
                Fallback: "Local clip"));
        }

        if (sceneSlide.HasTransition)
        {
            Emit("PPTX_UNSUPPORTED_TRANSITION", "transition");
        }

        OoxMarkupCompatibility.WarnMustUnderstandOnce(slideXml, partName, diagnosticSink, warnedParts, slideIndex);

        if (sceneSlide.MasterXml is not null)
        {
            OoxMarkupCompatibility.WarnMustUnderstandOnce(sceneSlide.MasterXml, sceneSlide.MasterPartName ?? partName, diagnosticSink, warnedParts, slideIndex);
        }

        if (sceneSlide.LayoutXml is not null)
        {
            OoxMarkupCompatibility.WarnMustUnderstandOnce(sceneSlide.LayoutXml, sceneSlide.LayoutPartName ?? partName, diagnosticSink, warnedParts, slideIndex);
        }

        if (sceneSlide.HasTiming)
        {
            Emit("PPTX_UNSUPPORTED_ANIMATION", "animation");
        }

        if (HasVideo(sceneSlide.SlideNodes) ||
            VisibleSlideElements(PresentationNamespace + "video").Any() ||
            VisibleSlideElements(DrawingNamespace + "videoFile").Any())
        {
            Emit("PPTX_UNSUPPORTED_VIDEO", "video");
        }

        if (HasAudio(sceneSlide.SlideNodes) ||
            VisibleSlideElements(PresentationNamespace + "audio").Any() ||
            VisibleSlideElements(DrawingNamespace + "audioFile").Any())
        {
            Emit("PPTX_UNSUPPORTED_AUDIO", "audio");
        }

        if (sceneSlide.HasOleObject)
        {
            Emit("PPTX_UNSUPPORTED_OLE_OBJECT", "OLE object");
        }

        if (HasSmartArtGraphicFrame(sceneSlide.SlideNodes))
        {
            Emit("PPTX_UNSUPPORTED_SMARTART", "SmartArt");
        }

        if (HasUnsupportedGraphicFrame(sceneSlide.SlideNodes) ||
            VisibleSlideElements(PresentationNamespace + "graphicFrame").Any(IsUnsupportedGraphicFrame))
        {
            Emit("PPTX_UNSUPPORTED_GRAPHIC_FRAME", "graphic frame");
        }

        bool hasPictureBackground = sceneSlide.BackgroundCandidates().Any(candidate => candidate.Background.HasStretchPicture);
        HashSet<XElement>? paintedGradients = null;
        HashSet<XElement>? paintedPatterns = null;
        foreach (var source in EnumerateScenePaintSources(sceneSlide))
            EmitNodeDiagnostics(source.Nodes, source.ColorMap, source.RenderPlaceholders, source.PartName ?? partName);

        // Non-scene fallbacks retain background and orphan-content diagnostics,
        // while drawing-owned content shares scene visibility, including groups.
        // Part-level compatibility, timing and transition checks stay independent.
        if (VisibleSlideElements(DrawingNamespace + "gradFill").Any(gradient =>
            paintedGradients?.Contains(gradient) != true && IsUnsupportedNonShapeGradientFill(gradient)))
            Emit("PPTX_UNSUPPORTED_GRADIENT_FILL", "gradient fill");
        foreach (var (background, owner) in sceneSlide.BackgroundCandidates())
        {
            if (background.HasUnsupportedGradient)
                Emit("PPTX_UNSUPPORTED_GRADIENT_FILL", "gradient fill", owner);
            if (background.HasUnsupportedStyleReference)
                Emit("PPTX_UNSUPPORTED_BACKGROUND_STYLE", "background style reference", owner);
            if (background.PictureFill.HasTile)
                Emit("PPTX_UNSUPPORTED_IMAGE_TILE", "tiled background image fill", owner);
        }
        if (VisibleSlideElements(DrawingNamespace + "pattFill").Any(fill =>
            IsUnsupportedNonShapePatternFill(fill) &&
            (paintedPatterns?.Contains(fill) != true || HasNonShapeGroupFillRecipient(fill))))
            Emit("PPTX_UNSUPPORTED_PATTERN_FILL", "pattern fill");
        if (VisibleSlideElements(DrawingNamespace + "bodyPr").Any(IsUnsupportedNonShapeTextOrientation))
            Emit("PPTX_UNSUPPORTED_TEXT_ORIENTATION", "vertical text");
        if (VisibleSlideElements(DrawingNamespace + "bodyPr").Any(IsUnsupportedNonShapeTextVerticalOverflow))
            EmitTextOverflow();
        XElement? backgroundReference = slideXml.Root?.Element(PresentationNamespace + "cSld")?
            .Element(PresentationNamespace + "bg")?.Element(PresentationNamespace + "bgRef");
        if (PptxSceneBuilder.HasUnsupportedAlpha(slideXml, color =>
            (backgroundReference is null || !ReferenceEquals(color.Parent, backgroundReference)) &&
            (color.Parent?.Parent?.Parent is not { } gradient || paintedGradients?.Contains(gradient) != true) &&
            IsNonShapeColor(color)))
            Emit("PPTX_UNSUPPORTED_TRANSPARENCY", "transparency");

        IEnumerable<XElement> VisibleSlideElements(XName name) =>
            slideXml.Descendants(name).Where(PptxSceneBuilder.IsVisibleDrawingContent);

        void EmitNodeDiagnostics(IReadOnlyList<PptxSceneNode> nodes, PptxColorMap colorMap, bool renderPlaceholders, string nodePartName)
        {
            bool gradient = false, pattern = false, orientation = false, overflow = false;
            bool pictureFill = false, tile = false, transparency = false, effect = false;
            bool geometry = false, callout = false;
            foreach (PptxSceneNode node in EnumerateRenderedSceneNodes(nodes, renderPlaceholders))
            {
                var shape = node.Shape;
                if (shape?.OutlineGradient is not null &&
                    node.Source.Element(PresentationNamespace + "spPr")?
                        .Element(DrawingNamespace + "ln")?.Element(DrawingNamespace + "gradFill") is { } outlineGradient)
                    (paintedGradients ??= []).Add(outlineGradient);
                if (node.Table is { } table)
                {
                    foreach (PptxSceneTableRow row in table.Rows)
                    foreach (PptxSceneTableCell cell in row.Cells)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (cell.Gradient is { } cellGradient)
                            (paintedGradients ??= []).Add(cellGradient.Source);
                    }
                }
                gradient = gradient || shape is { GradientFill.HasUnsupportedGradient: true } ||
                    shape is { GradientFill.HasGradient: true, CustomGeometry.HasGeometry: true, UsesSlideBackgroundFill: false } &&
                    !TryResolveCustomShapeFillPath(shape.CustomGeometry, out _, requireNormalFill: true) ||
                    shape is { GradientFill.HasGradient: true, UsesGroupGradientFill: true,
                        CustomGeometry.HasGeometry: false, UsesSlideBackgroundFill: false } && !CanClipPresetFill(shape.Preset);
                if (shape is { PatternFill: { HasPattern: true, GroupSource: { } groupPattern } })
                    (paintedPatterns ??= []).Add(groupPattern);
                pattern = pattern || shape is { PatternFill.HasUnsupportedPattern: true };
                orientation = orientation || HasUnsupportedSceneTextOrientation(node);
                overflow = overflow || HasUnsupportedSceneTextVerticalOverflow(node, colorMap, renderPlaceholders, textSpanMemo);
                pictureFill = pictureFill || HasUnsupportedShapePictureFill(shape) ||
                    shape is { UsesSlideBackgroundFill: true } && hasPictureBackground;
                if ((!gradient || !pictureFill) && node.Chart is { } chart)
                {
                    foreach (PptxSceneChartShapeStyle style in EnumerateChartShapeStyles(chart))
                    {
                        gradient |= style.GradientFill?.HasUnsupportedGradient == true;
                        pictureFill |= style.PictureFill.HasPicture;
                        if (gradient && pictureFill) break;
                    }
                }
                tile = tile || node.Picture?.HasTile == true || shape?.PictureFill.HasTile == true;
                transparency = transparency || shape is { HasUnsupportedTransparency: true };
                effect = effect || HasUnsupportedEffect(node);
                geometry = geometry || shape?.CustomGeometry.HasUnsupportedGeometry == true;
                callout = callout || IsUnsupportedCalloutPreset(shape?.Preset);
            }

            // Emit in feature order within each part. The first visible part
            // that owns a feature supplies its diagnostic on this slide.
            if (gradient)
                Emit("PPTX_UNSUPPORTED_GRADIENT_FILL", "gradient fill", nodePartName);
            if (pattern)
                Emit("PPTX_UNSUPPORTED_PATTERN_FILL", "pattern fill", nodePartName);
            if (orientation)
                Emit("PPTX_UNSUPPORTED_TEXT_ORIENTATION", "vertical text", nodePartName);
            if (overflow)
                EmitTextOverflow(nodePartName);
            if (pictureFill)
                Emit("PPTX_UNSUPPORTED_PICTURE_FILL", "picture fill", nodePartName);
            if (tile)
                Emit("PPTX_UNSUPPORTED_IMAGE_TILE", "tiled image fill", nodePartName);
            if (transparency)
                Emit("PPTX_UNSUPPORTED_TRANSPARENCY", "transparency", nodePartName);
            if (effect)
                Emit("PPTX_UNSUPPORTED_EFFECT", "effect", nodePartName);
            if (geometry)
                Emit("PPTX_UNSUPPORTED_CUSTOM_GEOMETRY", "custom geometry", nodePartName);
            if (callout)
                Emit("PPTX_UNSUPPORTED_CALLOUT", "callout shape", nodePartName);
        }
    }

    private static bool HasUnsupportedShapePictureFill(PptxSceneShape? shape)
    {
        return shape is { PictureFill.HasPicture: true } &&
            (shape.CustomGeometry.HasGeometry
                ? !TryResolveCustomShapeFillPath(shape.CustomGeometry, out _)
                : !CanClipPresetFill(shape.Preset));
    }

    private static IEnumerable<PptxSceneChartShapeStyle> EnumerateChartShapeStyles(PptxSceneChart chart)
    {
        yield return chart.ChartAreaStyle;
        yield return chart.PlotAreaStyle;
        yield return chart.Title.ShapeStyle;
        yield return chart.Legend.ShapeStyle;
        foreach (PptxSceneChartStyleEntry entry in chart.StylePart.Entries)
            yield return entry.ShapeStyle;
        foreach (PptxSceneChartPlot plot in chart.Plots)
        {
            foreach (PptxSceneChartShapeStyle style in EnumerateLabelStyles(plot.DataLabels))
                yield return style;
            foreach (PptxSceneChartSeries series in plot.Series)
                foreach (PptxSceneChartShapeStyle style in EnumerateLabelStyles(series.DataLabels))
                    yield return style;
        }

        static IEnumerable<PptxSceneChartShapeStyle> EnumerateLabelStyles(PptxSceneChartDataLabels labels)
        {
            yield return labels.ShapeStyle;
            foreach (PptxSceneChartDataLabelOverride label in labels.Overrides)
                yield return label.ShapeStyle;
        }
    }

    private static bool IsUnsupportedCalloutPreset(string? preset)
    {
        return preset?.Contains("Callout", StringComparison.OrdinalIgnoreCase) == true &&
            !string.Equals(preset, "wedgeRectCallout", StringComparison.Ordinal);
    }

    private static bool HasVideo(IReadOnlyList<PptxSceneNode> nodes)
    {
        foreach (PptxSceneNode node in nodes)
        {
            if (node.Picture?.HasVideo == true ||
                HasVideo(node.Children))
            {
                return true;
            }
        }

        return false;
    }

    private static bool HasAudio(IReadOnlyList<PptxSceneNode> nodes)
    {
        foreach (PptxSceneNode node in nodes)
        {
            if (node.Picture?.HasAudio == true ||
                HasAudio(node.Children))
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsUnsupportedNonShapeGradientFill(XElement gradientFill)
    {
        XElement? properties = gradientFill.Parent;
        if (properties?.Name == PresentationNamespace + "spPr") return false;
        if (!PptxSceneBuilder.HasSupportedAuthoredGradientFill(gradientFill)) return true;

        return HasNonShapeGroupFillRecipient(gradientFill);
    }

    // Pictures and text runs may select the same declaration as an ordinary
    // shape even when their paint path cannot use that fill.
    private static bool HasNonShapeGroupFillRecipient(XElement source) =>
        source.Parent is { } properties && properties.Name == PresentationNamespace + "grpSpPr" &&
        properties.Parent is { } group && group.Descendants(DrawingNamespace + "grpFill").Any(fill =>
            fill.Parent is { } owner && owner.Name != PresentationNamespace + "grpSpPr" &&
            (owner.Name != PresentationNamespace + "spPr" ||
                owner.Parent?.Name != PresentationNamespace + "sp" && owner.Parent?.Name != PresentationNamespace + "cxnSp") &&
            PptxSceneBuilder.IsVisibleDrawingContent(fill) &&
            ReferenceEquals(PptxSceneBuilder.ReadInheritedGroupFill(owner), source));

    private static bool HasUnsupportedEffect(PptxSceneNode node)
    {
        return (node.Shape is { } shape && (shape.Effects.HasUnsupportedEffects ||
                (shape.Glow.HasGlow && !CanRenderGlowPreset(shape.Preset)))) ||
            (node.Chart is { } chart && HasUnsupportedEffect(chart));
    }

    private static bool HasUnsupportedEffect(PptxSceneChart chart)
    {
        return chart.ChartAreaStyle.Effects.HasUnsupportedEffects ||
            chart.PlotAreaStyle.Effects.HasUnsupportedEffects ||
            chart.Title.ShapeStyle.Effects.HasUnsupportedEffects ||
            chart.Legend.ShapeStyle.Effects.HasUnsupportedEffects ||
            chart.StylePart.Entries.Any(entry =>
                entry.ShapeStyle.Effects.HasUnsupportedEffects ||
                entry.EffectReferenceEffects.HasUnsupportedEffects) ||
            chart.Plots.Any(HasUnsupportedEffect);
    }

    private static bool HasUnsupportedEffect(PptxSceneChartPlot plot)
    {
        return HasUnsupportedEffect(plot.DataLabels) ||
            plot.Series.Any(HasUnsupportedEffect);
    }

    private static bool HasUnsupportedEffect(PptxSceneChartSeries series)
    {
        return series.Effects.HasUnsupportedEffects ||
            HasUnsupportedEffect(series.DataLabels) ||
            series.PointStyles.Any(point => point.Effects.HasUnsupportedEffects);
    }

    private static bool HasUnsupportedEffect(PptxSceneChartDataLabels labels)
    {
        return labels.ShapeStyle.Effects.HasUnsupportedEffects ||
            labels.Overrides.Any(label => label.ShapeStyle.Effects.HasUnsupportedEffects);
    }

    private static bool HasUnsupportedTextOrientation(XElement bodyProperties)
    {
        string? orientation = (string?)bodyProperties.Attribute("vert");
        return HasUnsupportedTextOrientation(orientation);
    }

    internal static bool HasUnsupportedTextOrientation(string? orientation) =>
        ParseTextOrientation(orientation) == PptxTextOrientation.Unknown;

    private static bool HasUnsupportedSceneTextOrientation(PptxSceneNode node)
    {
        return node.TextBody?.HasUnsupportedTextOrientation == true ||
            node.Table?.Rows.Any(row => row.Cells.Any(cell => cell.HasUnsupportedTextOrientation)) == true ||
            HasUnsupportedChartTextOrientation(node.Chart);

        static bool HasUnsupportedChartTextOrientation(PptxSceneChart? chart)
        {
            return chart is not null &&
                (HasUnsupportedTextOrientation(chart.Title.TextBodyProperties.OrientationValue) ||
                    HasUnsupportedTextOrientation(chart.Legend.TextBodyProperties.OrientationValue) ||
                    chart.Axes.Any(axis => HasUnsupportedTextOrientation(axis.Title.TextBodyProperties.OrientationValue)) ||
                    chart.Plots.Any(plot =>
                        HasUnsupportedTextOrientation(plot.DataLabels.TextBodyProperties.OrientationValue) ||
                        plot.DataLabels.Overrides.Any(label => HasUnsupportedTextOrientation(label.TextBodyProperties.OrientationValue)) ||
                        plot.Series.Any(series =>
                            HasUnsupportedTextOrientation(series.DataLabels.TextBodyProperties.OrientationValue) ||
                            series.DataLabels.Overrides.Any(label => HasUnsupportedTextOrientation(label.TextBodyProperties.OrientationValue)))));
        }
    }

    private static bool IsUnsupportedNonShapeTextOrientation(XElement bodyProperties)
    {
        return !IsSceneTextBodyProperties(bodyProperties) &&
            HasUnsupportedTextOrientation(bodyProperties);
    }

    private static bool HasUnsupportedSceneTextVerticalOverflow(PptxSceneNode node, PptxColorMap colorMap, bool renderPlaceholders,
        IReadOnlyDictionary<PptxTextSpanMemoKey, IReadOnlyList<PptxPositionedTextSpan>>? textSpanMemo)
    {
        return HasUnmarkedShapeTextOverflow() || HasUnsupportedTableTextVerticalOverflow(node.Table);

        bool HasUnmarkedShapeTextOverflow()
        {
            return node.TextBody is not null && textSpanMemo is not null &&
                textSpanMemo.TryGetValue(new PptxTextSpanMemoKey(node, colorMap, renderPlaceholders), out var spans) &&
                spans.Count > 0 && spans[0].FrameVerticalOverflowMode == PptxTextVerticalOverflow.Ellipsis &&
                spans.Any(UsesEllipsisClipFallback);
        }

        static bool HasUnsupportedTableTextVerticalOverflow(PptxSceneTable? table)
        {
            return table?.Rows.Any(row => row.Cells.Any(cell =>
                cell.HasUnsupportedVerticalOverflow &&
                TextBodyOrientationNeedsOverflowDiagnostic(cell.TextBody?.Element(DrawingNamespace + "bodyPr")))) == true;
        }
    }

    private static bool UsesEllipsisClipFallback(PptxPositionedTextSpan span)
    {
        TextRun run = span.Run;
        if (!HasTextTransform(run) || string.IsNullOrWhiteSpace(run.Text) ||
            (run.Alpha <= 0d && run.Outline is not { Alpha: > 0d }))
        {
            return false;
        }

        // Transformed text bypasses the ordinary ellipsis baseline filter. Its
        // baseline and the retained frame clip still share writing coordinates.
        double baseline = run.Y + run.BaselineOffset;
        return baseline < span.FrameClipY - PptxTextMetricRules.TextStateTolerance ||
            baseline > span.FrameClipY + span.FrameClipHeight + PptxTextMetricRules.TextStateTolerance;
    }

    private static bool TextBodyOrientationNeedsOverflowDiagnostic(XElement? bodyProperties)
    {
        string? orientation = (string?)bodyProperties?.Attribute("vert");
        return !string.IsNullOrEmpty(orientation) &&
            !orientation.Equals("horz", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsUnsupportedNonShapeTextVerticalOverflow(XElement bodyProperties)
    {
        return !IsSceneTextBodyProperties(bodyProperties) &&
            ParseTextVerticalOverflow((string?)bodyProperties.Attribute("vertOverflow")) == PptxTextVerticalOverflow.Ellipsis;
    }

    private static bool IsSceneTextBodyProperties(XElement bodyProperties)
    {
        XName? parentName = bodyProperties.Parent?.Name;
        return parentName == PresentationNamespace + "txBody" ||
            parentName == DrawingNamespace + "txBody";
    }

    private static bool IsUnsupportedNonShapePatternFill(XElement patternFill)
    {
        return patternFill.Parent?.Name != PresentationNamespace + "spPr" &&
            !PptxSceneBuilder.IsSupportedDiagonalPatternFill((string?)patternFill.Attribute("prst"));
    }

    private static bool IsUnsupportedGraphicFrame(XElement graphicFrame)
    {
        XElement? graphicData = PptxSceneBuilder.GetGraphicData(graphicFrame);
        return graphicData is not null &&
            PptxSceneBuilder.ReadGraphicFrameKind(graphicData) == PptxSceneNodeKind.UnknownGraphicFrame &&
            !PptxSceneBuilder.IsSmartArtGraphicData(graphicData);
    }

    private static bool HasSmartArtGraphicFrame(IReadOnlyList<PptxSceneNode> nodes)
    {
        foreach (PptxSceneNode node in nodes)
        {
            if (node.IsSmartArtGraphicFrame || HasSmartArtGraphicFrame(node.Children))
            {
                return true;
            }
        }

        return false;
    }

    private static bool HasUnsupportedGraphicFrame(IReadOnlyList<PptxSceneNode> nodes)
    {
        foreach (PptxSceneNode node in nodes)
        {
            if ((node.Kind == PptxSceneNodeKind.UnknownGraphicFrame && !node.IsSmartArtGraphicFrame) ||
                HasUnsupportedGraphicFrame(node.Children))
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsNonShapeColor(XElement color) =>
        !color.Ancestors().Any(ancestor =>
            ancestor.Name == PresentationNamespace + "sp" ||
            ancestor.Name == PresentationNamespace + "cxnSp");
}
