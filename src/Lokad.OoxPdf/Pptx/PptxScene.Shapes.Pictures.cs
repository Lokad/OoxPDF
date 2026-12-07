using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxSceneBuilder
{
    private static PptxSceneShapePictureFill ReadShapePictureFill(
        XElement? shapeProperties,
        XElement? inheritedGroupFill,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        PptxTheme theme, PptxColorMap colorMap)
    {
        var (style, relationshipId, samplingBlip, blipFill) = ReadDrawingPictureFill(shapeProperties, inheritedGroupFill);
        if (!style.HasPicture) return style;
        string? targetPartName = ResolveRelationshipTarget(relationshipId, relationships);
        return style with
        {
            TargetPartName = targetPartName,
            Resource = ReadImageResource(package, targetPartName),
            KeepTextureOrientation = !style.HasTile && blipFill?.Element(DrawingNamespace + "stretch") is not null &&
                OoxBoolean.IsXmlFalse((string?)blipFill.Attribute("rotWithShape"), StringComparison.Ordinal),
            Recolor = ReadImageRecolor(samplingBlip, theme, colorMap)
        };
    }

    // Charts use the same source projection and resolve the relationship later.
    private static (PptxSceneShapePictureFill Style, string? RelationshipId, XElement? SamplingBlip, XElement? Fill)
        ReadDrawingPictureFill(XElement? shapeProperties, XElement? inheritedGroupFill = null)
    {
        XElement? localFill = shapeProperties?.Name == DrawingNamespace + "blipFill"
            ? shapeProperties : shapeProperties?.Element(DrawingNamespace + "blipFill");
        XElement? groupFill = localFill is null && inheritedGroupFill?.Name == DrawingNamespace + "blipFill"
            ? inheritedGroupFill : null;
        if ((localFill ?? groupFill) is not { } blipFill) return default;

        XElement samplingFill = groupFill is null
            ? shapeProperties?.Element(PresentationNamespace + "blipFill") ?? blipFill : blipFill;
        XElement? relationshipBlip = blipFill.Element(DrawingNamespace + "blip");
        XElement? samplingBlip = ReferenceEquals(samplingFill, blipFill)
            ? relationshipBlip : samplingFill.Element(DrawingNamespace + "blip");
        string? relationshipId = (string?)relationshipBlip?.Attribute(RelationshipsNamespace + "embed");
        var sampling = ReadPictureSampling(samplingFill, samplingBlip);
        var style = new PptxSceneShapePictureFill(true, relationshipId ?? string.Empty,
            null, null, sampling.Crop, sampling.Fill, sampling.Alpha, sampling.AlphaValue, sampling.HasTile)
        {
            UsesGroupFrame = groupFill is not null
        };
        return (style, relationshipId, samplingBlip, blipFill);
    }

    internal static PptxSceneImageResource? ReadImageResource(OoxPackage package, string? targetPartName)
    {
        if (targetPartName is null)
        {
            return null;
        }

        OoxPart? imagePart = package.GetPart(targetPartName);
        return imagePart is null
            ? null
            : new PptxSceneImageResource(imagePart.Name, imagePart.ContentType, imagePart.Bytes);
    }

    private static string? ResolveRelationshipTarget(
        string? relationshipId,
        IReadOnlyDictionary<string, OoxRelationship> relationships)
    {
        return relationshipId is not null &&
            relationships.TryGetValue(relationshipId, out OoxRelationship? relationship) &&
            !relationship.IsExternal
            ? relationship.ResolvedTarget
            : null;
    }

    internal static (PptxSceneRect Crop, PptxSceneRect Fill, double Alpha, string? AlphaValue, bool HasTile)
        ReadPictureSampling(XElement? blipFill, XElement? blip)
    {
        XElement? crop = blipFill?.Element(DrawingNamespace + "srcRect");
        XElement? fill = blipFill?.Element(DrawingNamespace + "stretch")?.Element(DrawingNamespace + "fillRect");
        bool hasTile = blipFill?.Element(DrawingNamespace + "tile") is not null;
        double alpha = OoxXml.ReadDrawingPictureOpacity(blip, out string? alphaValue);
        return (crop is null ? default : ReadPercentageRectangle(crop, allowOutset: !hasTile),
            fill is null ? default : ReadPercentageRectangle(fill, allowOutset: true), alpha, alphaValue, hasTile);
    }

    internal static PptxSceneImageRecolor ReadImageRecolor(XElement? blip, PptxTheme theme, PptxColorMap colorMap,
        XElement? placeholderColorContainer = null)
    {
        if (blip is null)
        {
            return default;
        }

        if (blip.Element(DrawingNamespace + "grayscl") is not null)
        {
            return new(PptxSceneImageRecolorKind.Grayscale);
        }

        XElement? biLevel = blip.Element(DrawingNamespace + "biLevel");
        if (biLevel is not null)
        {
            string? thresholdValue = (string?)biLevel.Attribute("thresh");
            double threshold = thresholdValue is not null
                ? Math.Clamp(OoxXml.ParsePercentage(thresholdValue), 0d, 1d)
                : 0.5d;
            return new(PptxSceneImageRecolorKind.BiLevel, Threshold: threshold);
        }

        PptxSceneImageRecolor luminanceRecolor = default;
        XElement? luminance = blip.Element(DrawingNamespace + "lum");
        if (luminance is not null)
        {
            string? brightnessValue = (string?)luminance.Attribute("bright");
            string? contrastValue = (string?)luminance.Attribute("contrast");
            double brightness = brightnessValue is not null
                ? Math.Clamp(OoxXml.ParsePercentage(brightnessValue), -1d, 1d)
                : 0d;
            double contrast = contrastValue is not null
                ? Math.Clamp(OoxXml.ParsePercentage(contrastValue), -1d, 1d)
                : 0d;
            luminanceRecolor = new(PptxSceneImageRecolorKind.Luminance, brightness, contrast);
            if (brightness != 0d || contrast != 0d)
            {
                return luminanceRecolor;
            }
        }

        XElement? duotone = blip.Element(DrawingNamespace + "duotone");
        if (duotone is not null)
        {
            XElement[] colors = duotone.Elements().Take(2).ToArray();
            if (colors.Length == 2 &&
                PptxColorResolver.TryReadColorDeclarationWithAlpha(colors[0], theme, colorMap, out RgbColor dark, out _, placeholderColorContainer) &&
                PptxColorResolver.TryReadColorDeclarationWithAlpha(colors[1], theme, colorMap, out RgbColor light, out _, placeholderColorContainer))
            {
                return new(PptxSceneImageRecolorKind.Duotone, Dark: dark, Light: light);
            }
        }

        return luminanceRecolor;
    }

    private static PptxSceneRect ReadPercentageRectangle(XElement element, bool allowOutset)
    {
        return new(ReadEdge("l"), ReadEdge("t"), ReadEdge("r"), ReadEdge("b"));

        double ReadEdge(string name)
        {
            double ratio = element.Attribute(name) is { } value
                ? Math.Min(OoxXml.ParsePercentage(value.Value), 0.999d)
                : 0d;
            return allowOutset ? ratio : Math.Max(0d, ratio);
        }
    }
}
