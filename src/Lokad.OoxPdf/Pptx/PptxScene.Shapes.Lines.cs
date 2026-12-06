using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxSceneBuilder
{
    private static PptxSceneGradientFill? ReadShapeOutlineGradient(XElement shape, string? preset, bool hasCustomGeometry,
        PptxSceneBounds? bounds, XElement? line, XElement? themeLine, PptxTheme theme, PptxColorMap colorMap)
    {
        XElement? tree = shape.Parent;
        if (line?.Element(DrawingNamespace + "gradFill") is not { } gradient ||
            preset is not ("rect" or "roundRect" or "ellipse") || hasCustomGeometry ||
            shape.Name != PresentationNamespace + "sp" || IsPlaceholder(shape) ||
            tree?.Name != PresentationNamespace + "spTree" ||
            tree.Parent?.Name != PresentationNamespace + "cSld" ||
            tree.Parent.Parent?.Name != PresentationNamespace + "sld" ||
            bounds is not { Width: >= 1d, Height: >= 1d, RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false } ||
            (string?)(line.Attribute("algn") ?? themeLine?.Attribute("algn")) is not (null or "ctr") ||
            (string?)(line.Attribute("cmpd") ?? themeLine?.Attribute("cmpd")) is not (null or "sng") ||
            PptxLineStyleReader.ReadWidth(line) is not > 0d ||
            line.Elements().Count(IsLocalFill) != 1 ||
            gradient.Element(DrawingNamespace + "path") is not null ||
            !long.TryParse((string?)gradient.Element(DrawingNamespace + "lin")?.Attribute("ang"),
                System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out long angle) ||
            angle is < 0L or >= 21600000L || angle % 5400000L != 0L)
            return null;

        var parsed = ReadLinearGradient(gradient, theme, colorMap);
        return parsed is { HasGradient: true, HasUnsupportedGradient: false } && parsed.Stops.All(stop => stop.Alpha == 1d)
            ? parsed : null;
    }

    private static PptxSceneLineStyle ReadShapeLine(
        XElement? explicitLine,
        PptxTheme theme,
        PptxColorMap colorMap,
        PptxFormatSchemeReference lineReference,
        bool widthSpecifiedByDefault,
        bool allowImplicitSolidFill = false,
        bool hasLocalGradient = false)
    {
        if (explicitLine?.Element(DrawingNamespace + "noFill") is not null)
        {
            return default;
        }

        XElement? themeLine = lineReference.Style;
        double? localWidth = PptxLineStyleReader.ReadWidth(explicitLine);
        bool hasLocalPaint = PptxColorResolver.TryReadSolidColorWithAlpha(explicitLine, theme, colorMap, out RgbColor color, out double alpha);
        if (hasLocalGradient)
        {
            hasLocalPaint = true;
            alpha = 1d;
        }
        if (!hasLocalPaint && !TryReadThemeLineColor(themeLine, lineReference.Reference, theme, colorMap, out color, out alpha))
        {
            // A direct outline with an omitted fill choice defaults to solid.
            // Shapes with style or placeholder owners retain their inherited paint.
            if (!allowImplicitSolidFill || localWidth is < 0d || lineReference.Reference is not null ||
                explicitLine?.Elements().Any(IsLocalFill) != false || !theme.TryResolveColor("bg1", colorMap, out color))
                return default;
            alpha = 1d;
            hasLocalPaint = true;
        }

        double lineWidth = localWidth ?? PptxLineStyleReader.ReadWidth(themeLine) ??
            (hasLocalPaint ? PptxLineStyleReader.OfficeDefaultLineWidthPoints : 1d);
        return ReadSceneLineStyle(explicitLine, color, lineWidth, alpha,
            widthSpecifiedByDefault || localWidth.HasValue, themeLine);
    }

    private static bool TryReadThemeLineReference(PptxFormatSchemeReference lineReference, PptxTheme theme, PptxColorMap colorMap, out PptxSceneLineStyle line)
    {
        XElement? lineStyle = lineReference.Style;
        if (lineStyle is null &&
            lineReference.Index > 0 &&
            theme.TryGetLineStyle(lineReference.Index, out XElement? resolvedLineStyle))
        {
            lineStyle = resolvedLineStyle;
        }

        if (!TryReadThemeLineColor(lineStyle, lineReference.Reference, theme, colorMap, out RgbColor color, out double alpha))
        {
            line = default;
            return false;
        }

        double lineWidth = PptxLineStyleReader.ReadWidth(lineStyle) ?? 1d;
        line = ReadSceneLineStyle(lineStyle, color, lineWidth, alpha, widthSpecified: true);
        return true;
    }

    private static bool TryReadThemeLineColor(XElement? line, XElement? reference, PptxTheme theme, PptxColorMap colorMap,
        out RgbColor color, out double alpha)
    {
        if (line?.Element(DrawingNamespace + "noFill") is not null)
        {
            color = default;
            alpha = 0d;
            return false;
        }

        return PptxColorResolver.TryReadSolidColorWithAlpha(line, theme, colorMap, reference, out color, out alpha);
    }

    private static PptxSceneLineStyle ReadSceneLineStyle(
        XElement? line, RgbColor color, double lineWidth, double alpha, bool widthSpecified, XElement? themeLine = null)
    {
        // Resolve the dash choice before scaling its segments to the effective width.
        XElement? dash = line?.Element(DrawingNamespace + "prstDash");
        XElement? customDash = line?.Element(DrawingNamespace + "custDash");
        if (dash is null && customDash is null)
        {
            dash = themeLine?.Element(DrawingNamespace + "prstDash");
            customDash = themeLine?.Element(DrawingNamespace + "custDash");
        }

        string? presetDash = (string?)dash?.Attribute("val");
        double w = Math.Max(lineWidth, MinimumStrokeWidth);
        IReadOnlyList<double> dashPattern = dash is null && customDash is not null ? ReadCustomDashPattern(customDash, w) : presetDash switch
        {
            "dot" or "sysDot" => [w, w * 2d],
            "dash" or "sysDash" => [w * 4d, w * 3d],
            "lgDash" => [w * 8d, w * 3d],
            "dashDot" or "sysDashDot" => [w * 4d, w * 3d, w, w * 3d],
            "lgDashDot" => [w * 8d, w * 3d, w, w * 3d],
            "lgDashDotDot" or "sysDashDotDot" => [w * 8d, w * 3d, w, w * 3d, w, w * 3d],
            _ => []
        };
        string? compoundValue = (string?)(line?.Attribute("cmpd") ?? themeLine?.Attribute("cmpd"));
        PptxSceneLineCompound? compound = compoundValue switch
        {
            "sng" => PptxSceneLineCompound.Single,
            "dbl" => PptxSceneLineCompound.Double,
            "thickThin" => PptxSceneLineCompound.ThickThin,
            "thinThick" => PptxSceneLineCompound.ThinThick,
            "tri" => PptxSceneLineCompound.Triple,
            _ => null
        };
        string? capValue = (string?)(line?.Attribute("cap") ?? themeLine?.Attribute("cap"));
        int? cap = capValue switch
        {
            "rnd" => 1,
            "sq" => 2,
            _ => null
        };
        var join = ReadJoin(line) ?? ReadJoin(themeLine);

        return new PptxSceneLineStyle(true, color, lineWidth, alpha, dashPattern, presetDash,
            compound, compoundValue, cap, capValue, join?.Number, join?.Token, widthSpecified)
        {
            MiterLimit = join?.Limit,
            Inset = (string?)(line?.Attribute("algn") ?? themeLine?.Attribute("algn")) == "in"
        };

        static (int Number, string Token, double? Limit)? ReadJoin(XElement? owner)
        {
            if (owner?.Element(DrawingNamespace + "round") is not null) return (1, "round", null);
            if (owner?.Element(DrawingNamespace + "bevel") is not null) return (2, "bevel", null);
            if (owner?.Element(DrawingNamespace + "miter") is not { } miter) return null;

            // Both Office and PDF measure the miter as a multiple of stroke width.
            // At a limit of one, every nonstraight miter becomes a bevel.
            double? limit = OoxXml.TryParsePercentage((string?)miter.Attribute("lim"), out double ratio) && ratio >= 0d
                ? Math.Max(1d, ratio)
                : null;
            return (0, "miter", limit);
        }
    }

    private static IReadOnlyList<double> ReadCustomDashPattern(XElement customDash, double lineWidth)
    {
        var lengths = new List<double>();
        double longest = 0d;
        foreach (XElement stop in customDash.Elements(DrawingNamespace + "ds"))
        {
            if (!OoxXml.TryParsePercentage((string?)stop.Attribute("d"), out double dash) || dash <= 0d ||
                !OoxXml.TryParsePercentage((string?)stop.Attribute("sp"), out double space) || space <= 0d)
            {
                return [];
            }

            double dashLength = dash * lineWidth;
            double spaceLength = space * lineWidth;
            lengths.Add(dashLength);
            lengths.Add(spaceLength);
            longest = Math.Max(longest, Math.Max(dashLength, spaceLength));
        }

        // A PDF dash array cannot round to all zero lengths at serialization precision.
        return Math.Round(longest, 3, MidpointRounding.AwayFromZero) > 0d ? lengths : [];
    }

    private static PptxSceneLineEnd ReadLineEnd(XElement? line, XElement? themeLine, string elementName)
    {
        XName name = DrawingNamespace + elementName;
        XElement? end = line?.Element(name);
        XElement? themeEnd = themeLine?.Element(name);
        return new PptxSceneLineEnd(
            ReadLineEndKind((string?)(end?.Attribute("type") ?? themeEnd?.Attribute("type"))),
            ReadLineEndScale((string?)(end?.Attribute("w") ?? themeEnd?.Attribute("w"))),
            ReadLineEndScale((string?)(end?.Attribute("len") ?? themeEnd?.Attribute("len"))));
    }

    private static PptxSceneLineEndKind ReadLineEndKind(string? type)
    {
        return OoxXml.TrimXmlToken(type) switch
        {
            "triangle" => PptxSceneLineEndKind.Triangle,
            "arrow" => PptxSceneLineEndKind.Arrow,
            "stealth" => PptxSceneLineEndKind.Stealth,
            "diamond" => PptxSceneLineEndKind.Diamond,
            "oval" => PptxSceneLineEndKind.Oval,
            _ => PptxSceneLineEndKind.None
        };
    }

    private static double ReadLineEndScale(string? value)
    {
        return value switch
        {
            "sm" => 0.5d,
            "lg" => 1.5d,
            _ => 1d
        };
    }
}
