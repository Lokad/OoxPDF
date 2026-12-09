using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxSceneBuilder
{
    internal static PptxSceneGroupTransform ReadGroupTransform(XElement group)
    {
        XElement? transform = group
            .Element(PresentationNamespace + "grpSpPr")
            ?.Element(DrawingNamespace + "xfrm");
        XElement? offset = transform?.Element(DrawingNamespace + "off");
        XElement? extents = transform?.Element(DrawingNamespace + "ext");
        XElement? childOffset = transform?.Element(DrawingNamespace + "chOff");
        XElement? childExtents = transform?.Element(DrawingNamespace + "chExt");
        if (transform is null || offset is null || extents is null ||
            (childOffset is null && childExtents is not null))
        {
            return PptxSceneGroupTransform.Identity;
        }

        long width = OoxXml.ParseOptionalLong(extents, "cx", 0L);
        long height = OoxXml.ParseOptionalLong(extents, "cy", 0L);
        long childWidth = childExtents is null ? 0L : OoxXml.ParseOptionalLong(childExtents, "cx", -1L);
        long childHeight = childExtents is null ? 0L : OoxXml.ParseOptionalLong(childExtents, "cy", -1L);
        // A zero or omitted child extent leaves that axis unscaled.
        return new PptxSceneGroupTransform(
            OoxXml.ParseOptionalLong(offset, "x", 0L, allowPhysicalCoordinate: true),
            OoxXml.ParseOptionalLong(offset, "y", 0L, allowPhysicalCoordinate: true),
            width,
            height,
            childOffset is null ? 0L : OoxXml.ParseOptionalLong(childOffset, "x", 0L, allowPhysicalCoordinate: true),
            childOffset is null ? 0L : OoxXml.ParseOptionalLong(childOffset, "y", 0L, allowPhysicalCoordinate: true),
            childWidth == 0L ? 1d : width / (double)Math.Max(1L, childWidth),
            childHeight == 0L ? 1d : height / (double)Math.Max(1L, childHeight),
            ReadTransformRotationDegrees(transform),
            OoxXml.ReadBool(transform, "flipH"),
            OoxXml.ReadBool(transform, "flipV"));
    }

    private static PptxSceneShape ReadShape(
        XElement shape,
        PptxSceneBounds? bounds,
        PptxTheme theme,
        PptxColorMap colorMap,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships)
    {
        XElement? shapeProperties = shape.Element(PresentationNamespace + "spPr");
        PptxFormatSchemeReference fillReference = PptxFormatSchemeResolver.ResolveFillReference(shape, theme);
        PptxFormatSchemeReference lineReference = PptxFormatSchemeResolver.ResolveLineReference(shape, theme);
        XElement? inheritedGroupFill = ReadInheritedGroupFill(shapeProperties);
        PptxSceneFillStyle fill = TryReadShapeFill(shapeProperties, inheritedGroupFill, theme, colorMap, fillReference, out RgbColor fillColor, out double fillAlpha)
            ? new PptxSceneFillStyle(true, fillColor, fillAlpha)
            : default;
        // A style-linked gradient or placeholder can still supply an omitted
        // shade. Only a direct shape without those owners reaches the default.
        bool useDefaultGradientShade = shapeProperties?.Element(DrawingNamespace + "gradFill") is not null &&
            shape.Name == PresentationNamespace + "sp" && !IsPlaceholder(shape) &&
            (fillReference.Reference is null ||
             fillReference.Style is { } style && style.Name != DrawingNamespace + "gradFill");
        XElement? explicitLine = shapeProperties?.Element(DrawingNamespace + "ln");
        string? preset = OoxXml.ReadDrawingShapePreset(shapeProperties);
        bool hasCustomGeometry = shapeProperties?.Element(DrawingNamespace + "custGeom") is not null;
        bool noFill = shapeProperties?.Element(DrawingNamespace + "noFill") is not null;
        // PowerPoint leaves these closed contours unstroked when the direct line is empty.
        bool emptyClosedOutline = explicitLine is { HasElements: false } &&
            explicitLine.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            shape.Name == PresentationNamespace + "sp" && !hasCustomGeometry &&
            (preset == "rect" && noFill || preset == "chevron" && fill.HasFill);
        PptxSceneGradientFill? outlineGradient = ReadShapeOutlineGradient(
            shape, preset, hasCustomGeometry, bounds, explicitLine, lineReference.Style, theme, colorMap);
        PptxSceneLineStyle line = ReadShapeLine(explicitLine, theme, colorMap, lineReference,
            widthSpecifiedByDefault: true,
            allowImplicitSolidFill: explicitLine is not null && !IsPlaceholder(shape) && !emptyClosedOutline,
            hasLocalGradient: outlineGradient is not null);
        var (effectOwner, effectReference) = ResolveDrawingEffectSource(shape, shapeProperties, theme);
        bool inheritsGradient = inheritedGroupFill?.Name == DrawingNamespace + "gradFill" &&
            shapeProperties?.Elements().Any(element => IsLocalFill(element) && element.Name != DrawingNamespace + "grpFill") != true;
        bool useScaledGradientShade = preset == "rect" && !hasCustomGeometry && IsUntransformedSlideShape(shape, bounds);
        PptxSceneGradientFill gradient = inheritsGradient
            ? ReadLinearGradient(inheritedGroupFill, theme, colorMap)
            : ReadLinearGradientFill(shapeProperties, theme, colorMap, fillReference, useDefaultGradientShade, useScaledGradientShade);
        return new PptxSceneShape(
            preset ?? "rect",
            ReadPresetAdjustments(shapeProperties),
            hasCustomGeometry,
            ReadCustomGeometry(shapeProperties),
            noFill,
            fill,
            gradient,
            ReadShapePatternFill(shapeProperties, inheritedGroupFill, preset, hasCustomGeometry, bounds, theme, colorMap),
            ReadShapePictureFill(shapeProperties, inheritedGroupFill, package, relationships, theme, colorMap),
            HasUnsupportedAlpha(shapeProperties, useDefaultGradientShade: useDefaultGradientShade),
            TryReadGlow(effectOwner, theme, colorMap, out PptxSceneGlow glow, effectReference) ? glow : default,
            TryReadOuterShadow(effectOwner, theme, colorMap, out PptxSceneOuterShadow shadow, effectReference) ? shadow : default,
            ReadEffects(shapeProperties),
            line,
            ReadLineEnd(explicitLine, lineReference.Style, "headEnd"),
            ReadLineEnd(explicitLine, lineReference.Style, "tailEnd"))
        {
            OutlineGradient = outlineGradient,
            UsesGroupGradientFill = inheritsGradient,
            UsesSlideBackgroundFill = shape.Name == PresentationNamespace + "sp" &&
                OoxBoolean.IsXmlTrue((string?)shape.Attribute("useBgFill"))
        };
    }

    private static bool IsUntransformedSlideShape(XElement shape, PptxSceneBounds? bounds, bool allowTranslationGroups = false) =>
        shape.Name == PresentationNamespace + "sp" && !IsPlaceholder(shape) &&
        IsInSlideShapeTree(shape, allowTranslationGroups) &&
        bounds is { RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false };

    internal static bool IsInSlideShapeTree(XElement shape, bool allowTranslationGroups = false, bool requireAuthoredGroupExtents = false)
    {
        XElement? tree = shape.Parent;
        while (allowTranslationGroups && tree?.Name == PresentationNamespace + "grpSp")
        {
            var transform = ReadGroupTransform(tree);
            if (transform is not { ScaleX: 1d, ScaleY: 1d, RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false })
                return false;

            // Some shape paths admit the unscaled default for omitted child
            // sizes. Text needs to distinguish an authored translation.
            if (requireAuthoredGroupExtents)
            {
                XElement? childExtents = tree.Element(PresentationNamespace + "grpSpPr")?
                    .Element(DrawingNamespace + "xfrm")?.Element(DrawingNamespace + "chExt");
                if (childExtents is null || transform.Width <= 0L || transform.Height <= 0L ||
                    transform.Width != OoxXml.ParseOptionalLong(childExtents, "cx", 0L) ||
                    transform.Height != OoxXml.ParseOptionalLong(childExtents, "cy", 0L))
                    return false;
            }
            tree = tree.Parent;
        }

        return tree?.Name == PresentationNamespace + "spTree" &&
            tree.Parent?.Name == PresentationNamespace + "cSld" &&
            tree.Parent.Parent?.Name == PresentationNamespace + "sld";
    }

    internal static bool HasUnsupportedAlpha(XContainer? container, Func<XElement, bool>? includeColor = null,
        bool useDefaultGradientShade = false)
    {
        XElement? lastSupportedGradient = null;
        foreach (XElement color in container?.Descendants() ?? [])
        {
            if (PptxColorResolver.IsDrawingColorElement(color) &&
                includeColor?.Invoke(color) != false &&
                IsUnsupportedColorAlpha(color, ref lastSupportedGradient, useDefaultGradientShade))
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsUnsupportedColorAlpha(XElement color, ref XElement? lastSupportedGradient, bool useDefaultGradientShade)
    {
        if (PptxColorResolver.ReadAlpha(color) >= 1d || !IsVisibleDrawingContent(color))
        {
            return false;
        }

        XElement? fill = color.Parent;
        XElement? owner = fill?.Parent;
        XElement? lineOwner = owner?.Parent;
        if (fill?.Name == DrawingNamespace + "gs" &&
            owner?.Name == DrawingNamespace + "gsLst" &&
            lineOwner is { } gradient && gradient.Name == DrawingNamespace + "gradFill" &&
            (ReferenceEquals(gradient, lastSupportedGradient) || HasSupportedAuthoredGradientFill(gradient, useDefaultGradientShade)))
        {
            lastSupportedGradient = gradient;
            return false;
        }

        bool supportedShapeFill = fill?.Name == DrawingNamespace + "solidFill" &&
            owner?.Name == PresentationNamespace + "spPr";
        bool supportedBackgroundFill = fill?.Name == DrawingNamespace + "solidFill" &&
            owner?.Name == PresentationNamespace + "bgPr";
        bool supportedShapeLine = fill?.Name == DrawingNamespace + "solidFill" &&
            owner?.Name == DrawingNamespace + "ln" &&
            lineOwner?.Name == PresentationNamespace + "spPr";
        bool supportedTextFill = fill?.Name == DrawingNamespace + "solidFill" &&
            owner?.Name == DrawingNamespace + "rPr";
        bool supportedTableCellFill = fill?.Name == DrawingNamespace + "solidFill" &&
            owner?.Name == DrawingNamespace + "tcPr";
        bool supportedTableBorder = fill?.Name == DrawingNamespace + "solidFill" &&
            owner is not null &&
            owner.Name.Namespace == DrawingNamespace &&
            owner.Name.LocalName is "lnL" or "lnR" or "lnT" or "lnB" &&
            lineOwner?.Name == DrawingNamespace + "tcPr";
        bool supportedOuterShadow = fill?.Name == DrawingNamespace + "outerShdw" &&
            owner?.Name == DrawingNamespace + "effectLst";
        bool supportedGlow = fill?.Name == DrawingNamespace + "glow" &&
            owner?.Name == DrawingNamespace + "effectLst";
        return !supportedShapeFill && !supportedBackgroundFill && !supportedShapeLine && !supportedTextFill && !supportedTableCellFill && !supportedTableBorder && !supportedOuterShadow && !supportedGlow;
    }

    private static IReadOnlyDictionary<string, double> ReadPresetAdjustments(XElement? shapeProperties)
    {
        Dictionary<string, double> adjustments = new(StringComparer.Ordinal);
        foreach (XElement guide in shapeProperties
                     ?.Element(DrawingNamespace + "prstGeom")
                     ?.Element(DrawingNamespace + "avLst")
                     ?.Elements(DrawingNamespace + "gd") ?? [])
        {
            string? name = (string?)guide.Attribute("name");
            string? formula = (string?)guide.Attribute("fmla");
            if (!string.IsNullOrWhiteSpace(name) &&
                formula is not null &&
                formula.StartsWith("val ", StringComparison.Ordinal) &&
                double.TryParse(formula[4..], NumberStyles.Float, CultureInfo.InvariantCulture, out double value))
            {
                adjustments[name] = value;
            }
        }

        return adjustments;
    }

    private static PptxSceneCustomGeometry ReadCustomGeometry(XElement? shapeProperties)
    {
        XElement? customGeometry = shapeProperties?.Element(DrawingNamespace + "custGeom");
        if (customGeometry is null)
        {
            return new PptxSceneCustomGeometry(false, false, [], []);
        }

        XElement? pathList = customGeometry.Element(DrawingNamespace + "pathLst");
        var paths = new List<PptxSceneCustomPath>();
        bool hasUnsupportedGeometry = false;
        foreach (XElement path in pathList?.Elements(DrawingNamespace + "path") ?? [])
        {
            if (ReadCustomPath(path) is { } supportedPath)
                paths.Add(supportedPath);
            else
                hasUnsupportedGeometry = true;
        }

        return new PptxSceneCustomGeometry(paths.Count > 0, hasUnsupportedGeometry || paths.Count == 0,
            ReadCustomGeometryGuides(customGeometry), paths);
    }

    internal static IReadOnlyList<PptxSceneCustomGuide> ReadCustomGeometryGuides(XElement customGeometry)
    {
        XName guideName = DrawingNamespace + "gd";
        IEnumerable<XElement> adjustments = customGeometry.Element(DrawingNamespace + "avLst")?.Elements(guideName) ?? [];
        IEnumerable<XElement> formulas = customGeometry.Element(DrawingNamespace + "gdLst")?.Elements(guideName) ?? [];
        // Shape guide formulas can reference the authored adjustment values.
        return adjustments.Concat(formulas)
            .Select(guide => new PptxSceneCustomGuide(
                (string?)guide.Attribute("name") ?? string.Empty,
                (string?)guide.Attribute("fmla") ?? string.Empty))
            .Where(guide => !string.IsNullOrWhiteSpace(guide.Name) && !string.IsNullOrWhiteSpace(guide.Formula))
            .ToArray();
    }

    private static PptxSceneCustomPath? ReadCustomPath(XElement path)
    {
        var commands = new List<PptxSceneCustomCommand>();
        foreach (XElement element in path.Elements())
        {
            if (ReadCustomCommand(element) is not { } command) return null;
            commands.Add(command);
        }
        if (commands.Count == 0) return null;

        string? fill = OoxXml.TrimXmlToken((string?)path.Attribute("fill"));
        return new PptxSceneCustomPath(
            OoxXml.ReadOptionalDouble(path, "w", 21600d),
            OoxXml.ReadOptionalDouble(path, "h", 21600d),
            fill != "none",
            fill is null or "norm",
            OoxBoolean.ParseAttribute(path, "stroke", defaultValue: true),
            commands);
    }

    private static PptxSceneCustomCommand? ReadCustomCommand(XElement command)
    {
        return command.Name.LocalName switch
        {
            "moveTo" => new PptxSceneCustomCommand(
                PptxSceneCustomCommandKind.MoveTo,
                ReadCustomPoints(command, 1),
                string.Empty,
                string.Empty,
                string.Empty,
                string.Empty),
            "lnTo" => new PptxSceneCustomCommand(
                PptxSceneCustomCommandKind.LineTo,
                ReadCustomPoints(command, 1),
                string.Empty,
                string.Empty,
                string.Empty,
                string.Empty),
            "cubicBezTo" => new PptxSceneCustomCommand(
                PptxSceneCustomCommandKind.CubicBezierTo,
                ReadCustomPoints(command, 3),
                string.Empty,
                string.Empty,
                string.Empty,
                string.Empty),
            "quadBezTo" => new PptxSceneCustomCommand(
                PptxSceneCustomCommandKind.QuadraticBezierTo,
                ReadCustomPoints(command, 2),
                string.Empty,
                string.Empty,
                string.Empty,
                string.Empty),
            "arcTo" => new PptxSceneCustomCommand(
                PptxSceneCustomCommandKind.ArcTo,
                [],
                (string?)command.Attribute("wR") ?? string.Empty,
                (string?)command.Attribute("hR") ?? string.Empty,
                (string?)command.Attribute("stAng") ?? string.Empty,
                (string?)command.Attribute("swAng") ?? string.Empty),
            "close" => new PptxSceneCustomCommand(
                PptxSceneCustomCommandKind.Close,
                [],
                string.Empty,
                string.Empty,
                string.Empty,
                string.Empty),
            _ => null
        };
    }

    private static IReadOnlyList<PptxSceneCustomPoint> ReadCustomPoints(XElement command, int count)
    {
        var points = command.Elements(DrawingNamespace + "pt").Take(count).Select(ReadPoint).ToArray();
        if (points.Length == 0 && command.Name.LocalName is "moveTo" or "lnTo")
        {
            return [ReadPoint(command)];
        }

        return points;

        static PptxSceneCustomPoint ReadPoint(XElement point) => new(
            (string?)point.Attribute("x") ?? string.Empty,
            (string?)point.Attribute("y") ?? string.Empty);
    }

}
