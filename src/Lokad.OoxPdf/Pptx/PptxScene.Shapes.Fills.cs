using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxSceneBuilder
{
    internal static PptxSceneGradientFill ReadLinearGradientFill(XElement? properties, PptxTheme theme,
        PptxColorMap colorMap, PptxFormatSchemeReference fillReference = default, bool useDefaultShade = false, bool useScaledShade = false)
    {
        XElement? localGradient = properties?.Element(DrawingNamespace + "gradFill");
        if (localGradient is null && fillReference.Style is { } referencedGradient &&
            referencedGradient.Name == DrawingNamespace + "gradFill" &&
            properties?.Elements().Any(IsLocalFill) != true)
        {
            PptxSceneGradientFill gradient = ReadLinearGradient(referencedGradient, theme, colorMap, fillReference.Reference);
            if (gradient is { HasGradient: true, HasUnsupportedGradient: false })
                return gradient;
        }

        return ReadLinearGradient(localGradient, theme, colorMap, useDefaultShade: useDefaultShade, useScaledShade: useScaledShade);
    }

    private static bool IsLocalFill(XElement element) => element.Name.Namespace == DrawingNamespace &&
        element.Name.LocalName is "noFill" or "solidFill" or "gradFill" or "blipFill" or "pattFill" or "grpFill";

    internal static XElement? ReadOwnGroupFill(XElement group) =>
        group.Element(PresentationNamespace + "grpSpPr")?.Elements().FirstOrDefault(IsLocalFill);

    internal static XElement? ReadInheritedGroupFill(XElement? shapeProperties)
    {
        if (shapeProperties?.Element(DrawingNamespace + "grpFill") is null)
            return null;

        // The nearest enclosing group with its own fill owns the paint.
        foreach (XElement group in shapeProperties.Ancestors(PresentationNamespace + "grpSp"))
        {
            if (ReadOwnGroupFill(group) is { } fill && fill.Name != DrawingNamespace + "grpFill")
                return fill;
        }

        return null;
    }

    private static PptxSceneGradientFill ReadLinearGradient(XElement? gradientFill, PptxTheme theme, PptxColorMap colorMap,
        XElement? placeholderColor = null, bool useDefaultShade = false, bool useScaledShade = false)
    {
        XElement? gradientStopList = gradientFill?.Element(DrawingNamespace + "gsLst");
        if (gradientFill is null)
        {
            return new PptxSceneGradientFill(false, false, 0d, []);
        }

        if (gradientStopList is null || UsesTitleShading(gradientFill.Parent))
        {
            return new PptxSceneGradientFill(false, true, 0d, []);
        }

        XElement[] rawStops = gradientStopList
            .Elements(DrawingNamespace + "gs")
            .ToArray();
        PptxSceneGradientStop[] stops = rawStops
            .Select(stop => TryReadGradientStop(stop, theme, colorMap, placeholderColor, out PptxSceneGradientStop parsed) ? parsed : (PptxSceneGradientStop?)null)
            .OfType<PptxSceneGradientStop>()
            .OrderBy(stop => stop.Offset)
            .ToArray();
        if (stops.Length < 2 || !TryReadLinearShade(gradientFill, useDefaultShade, out XElement? linear))
        {
            return new PptxSceneGradientFill(false, true, 0d, []);
        }

        double angleDegrees = linear is null ? 0d : OoxXml.ParseOptionalLong(linear, "ang", 0) / 60000d;
        bool hasUnsupportedGradient =
            stops.Length != rawStops.Length ||
            !PptxColorResolver.TryGetUniformGradientAlpha(stops, static stop => stop.Alpha, out _);
        bool scaleWithBounds = useScaledShade && !hasUnsupportedGradient &&
            OoxBoolean.IsXmlTrue((string?)linear?.Attribute("scaled")) &&
            gradientFill.Element(DrawingNamespace + "path") is null &&
            gradientFill.Element(DrawingNamespace + "tileRect") is null;
        return new PptxSceneGradientFill(true, hasUnsupportedGradient, angleDegrees, stops, scaleWithBounds);
    }

    private static bool TryReadLinearShade(XElement gradientFill, bool useDefaultShade, out XElement? linear)
    {
        linear = gradientFill.Element(DrawingNamespace + "lin");
        return linear is not null || gradientFill.Element(DrawingNamespace + "path") is null &&
            (useDefaultShade || HasAuthoredGroupFillFrame(gradientFill));
    }

    private static bool HasAuthoredGroupFillFrame(XElement fill) =>
        fill.Parent is { } properties && properties.Name == PresentationNamespace + "grpSpPr" &&
        properties.Parent is { } group && group.Name == PresentationNamespace + "grpSp" &&
        ReferenceEquals(ReadOwnGroupFill(group), fill) &&
        properties.Element(DrawingNamespace + "xfrm") is { } transform &&
        transform.Element(DrawingNamespace + "off") is not null &&
        transform.Element(DrawingNamespace + "ext") is { } extents &&
        OoxXml.ParseOptionalLong(extents, "cx", 0L) > 0L && OoxXml.ParseOptionalLong(extents, "cy", 0L) > 0L;

    internal static bool HasSupportedAuthoredGradientFill(XElement gradientFill, bool useDefaultShade = false)
    {
        XName? ownerName = gradientFill.Parent?.Name;
        if ((ownerName != PresentationNamespace + "spPr" && ownerName != PresentationNamespace + "bgPr" &&
             !HasAuthoredGroupFillFrame(gradientFill)) ||
            UsesTitleShading(gradientFill.Parent) ||
            !TryReadLinearShade(gradientFill, useDefaultShade, out _) ||
            gradientFill.Element(DrawingNamespace + "gsLst") is not { } stopList)
        {
            return false;
        }

        XElement[] stops = stopList.Elements(DrawingNamespace + "gs").ToArray();
        return stops.Length >= 2 &&
            stops.All(stop => stop.Elements().Any(PptxColorResolver.IsDrawingColorElement)) &&
            PptxColorResolver.HasSupportedGradientStopAlpha(stops);
    }

    private static bool UsesTitleShading(XElement? properties) =>
        properties?.Name == PresentationNamespace + "bgPr" &&
        OoxBoolean.ParseAttribute(properties, "shadeToTitle", false);

    private static bool TryReadGradientStop(XElement gradientStop, PptxTheme theme, PptxColorMap colorMap,
        XElement? placeholderColor, out PptxSceneGradientStop stop)
    {
        if (!PptxColorResolver.TryReadSolidColorWithAlpha(gradientStop, theme, colorMap, placeholderColor, out RgbColor color, out double alpha))
        {
            stop = default;
            return false;
        }

        double offset = gradientStop.Attribute("pos") is { } position
            ? Math.Clamp(OoxXml.ParsePercentage(position.Value), 0d, 1d) : 0d;
        stop = new PptxSceneGradientStop(offset, color, alpha);
        return true;
    }

    private static PptxScenePatternFill ReadShapePatternFill(XElement? shapeProperties, XElement? inheritedGroupFill,
        string? shapePreset, bool hasCustomGeometry, PptxSceneBounds? bounds, PptxTheme theme, PptxColorMap colorMap)
    {
        XElement? groupPattern = inheritedGroupFill?.Name == DrawingNamespace + "pattFill" &&
            (string?)inheritedGroupFill.Attribute("prst") == "cross" ? inheritedGroupFill : null;
        XElement? patternFill = shapeProperties?.Element(DrawingNamespace + "pattFill") ?? groupPattern;
        if (patternFill is null)
        {
            return default;
        }

        string? preset = (string?)patternFill.Attribute("prst");
        bool usesGroupPattern = ReferenceEquals(patternFill, groupPattern);
        if (preset == "cross" && shapePreset == "rect" && !hasCustomGeometry &&
            bounds is { WidthEmu: > 0L, HeightEmu: > 0L } &&
            shapeProperties?.Parent is { } shape &&
            IsUntransformedSlideShape(shape, bounds, allowTranslationGroups: true) &&
            !OoxBoolean.IsXmlTrue((string?)shape.Attribute("useBgFill")) &&
            shapeProperties.Elements().Count(IsLocalFill) == 1 &&
            (!usesGroupPattern || SharesPatternGroupFrame(shape, bounds, patternFill)))
        {
            return ReadPatternFill(patternFill, preset, theme, colorMap, requireOpaqueColors: true) with
            {
                GroupSource = usesGroupPattern ? patternFill : null
            };
        }

        if (preset is null || !IsSupportedDiagonalPatternFill(preset))
        {
            return new PptxScenePatternFill(false, true, preset ?? string.Empty, default, default);
        }

        return ReadPatternFill(patternFill, preset, theme, colorMap);
    }

    private static bool SharesPatternGroupFrame(XElement shape, PptxSceneBounds bounds, XElement patternFill)
    {
        if (shape.Parent is not { } group || patternFill.Parent?.Parent != group ||
            !HasAuthoredGroupFillFrame(patternFill)) return false;

        // The unscaled group maps its child viewport onto the authored frame.
        var frame = ReadGroupTransform(group);
        return (bounds.XEmu, bounds.YEmu, bounds.WidthEmu, bounds.HeightEmu) ==
            (frame.ChildOffsetX, frame.ChildOffsetY, frame.Width, frame.Height);
    }

    private static PptxScenePatternFill ReadPatternFill(
        XElement patternFill, string preset, PptxTheme theme, PptxColorMap colorMap, bool requireOpaqueColors = false)
    {
        bool hasForeground = PptxColorResolver.TryReadSolidColorWithAlpha(patternFill.Element(DrawingNamespace + "fgClr"),
            theme, colorMap, out RgbColor foreground, out double foregroundAlpha);
        bool hasBackground = PptxColorResolver.TryReadSolidColorWithAlpha(patternFill.Element(DrawingNamespace + "bgClr"),
            theme, colorMap, out RgbColor background, out double backgroundAlpha);
        if (requireOpaqueColors && (!hasForeground || !hasBackground || foregroundAlpha != 1d || backgroundAlpha != 1d))
            return new PptxScenePatternFill(false, true, preset, default, default);
        return new PptxScenePatternFill(true, false, preset,
            hasForeground ? foreground : new RgbColor(0, 0, 0),
            hasBackground ? background : new RgbColor(255, 255, 255),
            IsFullyTransparent: hasForeground && hasBackground && foregroundAlpha == 0d && backgroundAlpha == 0d);
    }

    internal static bool IsSupportedDiagonalPatternFill(string? preset)
    {
        return preset is not null &&
            (preset.Contains("UpDiag", StringComparison.OrdinalIgnoreCase) ||
             preset.Contains("DnDiag", StringComparison.OrdinalIgnoreCase));
    }

    private static bool TryReadShapeFill(
        XElement? shapeProperties,
        XElement? inheritedGroupFill,
        PptxTheme theme,
        PptxColorMap colorMap,
        PptxFormatSchemeReference fillReference,
        out RgbColor color,
        out double alpha)
    {
        if (shapeProperties?.Element(DrawingNamespace + "noFill") is not null)
        {
            color = default;
            alpha = 1d;
            return false;
        }

        if (PptxColorResolver.TryReadSolidColorWithAlpha(shapeProperties, theme, colorMap, out color, out alpha))
        {
            return true;
        }

        if (inheritedGroupFill is not null)
        {
            return inheritedGroupFill.Name == DrawingNamespace + "solidFill" &&
                PptxColorResolver.TryReadSolidColorWithAlpha(inheritedGroupFill, theme, colorMap, out color, out alpha);
        }

        if (fillReference.Style is not null &&
            PptxColorResolver.TryReadSolidColorWithAlpha(fillReference.Style, theme, colorMap, fillReference.Reference, out color, out alpha))
        {
            return true;
        }

        return fillReference.Index > 0 && PptxColorResolver.TryReadSolidColorWithAlpha(fillReference.Reference, theme, colorMap, out color, out alpha);
    }
}
