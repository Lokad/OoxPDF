using System.Xml.Linq;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Pptx;

internal static class PptxColorResolver
{

    public static bool TryReadSolidColor(XElement? element, PptxTheme theme, PptxColorMap colorMap, out RgbColor color)
    {
        return TryReadSolidColorWithAlpha(element, theme, colorMap, out color, out _);
    }

    public static bool TryReadSolidColorWithAlpha(XElement? element, PptxTheme theme, out RgbColor color, out double alpha)
    {
        return TryReadSolidColorWithAlpha(element, theme, PptxColorMap.Default, placeholderColorContainer: null, out color, out alpha);
    }

    public static bool TryReadSolidColorWithAlpha(
        XElement? element,
        PptxTheme theme,
        PptxColorMap colorMap,
        out RgbColor color,
        out double alpha)
    {
        return TryReadSolidColorWithAlpha(element, theme, colorMap, placeholderColorContainer: null, out color, out alpha);
    }

    public static bool TryReadSolidColorWithAlpha(
        XElement? element,
        PptxTheme theme,
        XElement? placeholderColorContainer,
        out RgbColor color,
        out double alpha)
    {
        return TryReadSolidColorWithAlpha(element, theme, PptxColorMap.Default, placeholderColorContainer, out color, out alpha);
    }

    public static bool TryReadSolidColorWithAlpha(
        XElement? element,
        PptxTheme theme,
        PptxColorMap colorMap,
        XElement? placeholderColorContainer,
        out RgbColor color,
        out double alpha)
    {
        XElement? solidFill = element?.Element(DrawingNamespace + "solidFill");
        XElement? colorContainer = element?.Name == DrawingNamespace + "solidFill"
            ? element
            : solidFill ?? element;
        return TryReadColorWithAlpha(colorContainer, declaration: null, theme, colorMap, placeholderColorContainer, out color, out alpha);
    }

    public static bool TryReadColorDeclarationWithAlpha(
        XElement declaration,
        PptxTheme theme,
        PptxColorMap colorMap,
        out RgbColor color,
        out double alpha,
        XElement? placeholderColorContainer = null)
    {
        return TryReadColorWithAlpha(colorContainer: null, declaration, theme, colorMap, placeholderColorContainer, out color, out alpha);
    }

    private static bool TryReadColorWithAlpha(
        XElement? colorContainer,
        XElement? declaration,
        PptxTheme theme,
        PptxColorMap colorMap,
        XElement? placeholderColorContainer,
        out RgbColor color,
        out double alpha)
    {
        XElement? srgbColor = FindColor(DrawingNamespace + "srgbClr");
        if (RgbColor.TryParse((string?)srgbColor?.Attribute("val"), out color))
        {
            alpha = ReadAlpha(declaration ?? colorContainer);
            color = ApplyColorTransforms(srgbColor, color);
            return true;
        }

        XElement? schemeColorElement = FindColor(DrawingNamespace + "schemeClr");
        string? schemeColor = OoxXml.TrimXmlToken((string?)schemeColorElement?.Attribute("val"));
        if (schemeColor == "phClr" &&
            placeholderColorContainer is not null &&
            TryReadSolidColorWithAlpha(placeholderColorContainer, theme, colorMap, placeholderColorContainer: null, out color, out double placeholderAlpha))
        {
            color = ApplyColorTransforms(schemeColorElement, color);
            alpha = ReadAlpha(schemeColorElement, placeholderAlpha);
            return true;
        }

        alpha = ReadAlpha(declaration ?? colorContainer);
        if (schemeColor is not null && theme.TryResolveColor(schemeColor, colorMap, out color))
        {
            color = ApplyColorTransforms(schemeColorElement, color);
            return true;
        }

        XElement? systemColor = FindColor(DrawingNamespace + "sysClr");
        string? systemHex = (string?)systemColor?.Attribute("lastClr") ?? (string?)systemColor?.Attribute("val");
        if (RgbColor.TryParse(systemHex, out color))
        {
            color = ApplyColorTransforms(systemColor, color);
            return true;
        }

        XElement? presetColor = FindColor(DrawingNamespace + "prstClr");
        if (PptxPresetColors.TryResolve((string?)presetColor?.Attribute("val"), out color))
        {
            color = ApplyColorTransforms(presetColor, color);
            return true;
        }

        XElement? scRgbColor = FindColor(DrawingNamespace + "scrgbClr");
        if (scRgbColor is not null)
        {
            color = new RgbColor(
                ReadLinearChannelByte(scRgbColor, "r"),
                ReadLinearChannelByte(scRgbColor, "g"),
                ReadLinearChannelByte(scRgbColor, "b"));
            color = ApplyColorTransforms(scRgbColor, color);
            return true;
        }

        XElement? hslColor = FindColor(DrawingNamespace + "hslClr");
        if (hslColor is not null)
        {
            color = ReadHslColor(hslColor);
            color = ApplyColorTransforms(hslColor, color);
            return true;
        }

        return false;

        XElement? FindColor(XName name)
        {
            if (declaration is null)
            {
                return colorContainer?.Element(name);
            }

            return declaration.Name == name ? declaration : null;
        }
    }

    public static double ReadAlpha(XElement? colorContainer) => ReadAlpha(colorContainer, 1d);

    private static double ReadAlpha(XElement? colorContainer, double initialAlpha)
    {
        XElement? color = colorContainer is not null && IsDrawingColorElement(colorContainer)
            ? colorContainer : colorContainer?.Elements().FirstOrDefault(IsDrawingColorElement);
        double alpha = initialAlpha;
        foreach (XElement transform in color?.Elements() ?? [])
        {
            if (transform.Name.Namespace != DrawingNamespace) continue;
            // Each operation consumes the preceding effective opacity. Malformed
            // absolute alpha resets to the starting opacity. Malformed relative
            // transforms leave the preceding opacity intact.
            switch (transform.Name.LocalName)
            {
                case "alpha":
                    alpha = Math.Clamp(OoxXml.TryParsePercentage((string?)transform.Attribute("val"), out double value)
                        ? value : initialAlpha, 0d, 1d);
                    break;
                case "alphaMod":
                    alpha = Math.Clamp(alpha * (OoxXml.TryParsePercentage((string?)transform.Attribute("val"), out value)
                        ? value : 1d), 0d, 1d);
                    break;
                case "alphaOff":
                    alpha = Math.Clamp(alpha + (OoxXml.TryParsePercentage((string?)transform.Attribute("val"), out value)
                        ? value : 0d), 0d, 1d);
                    break;
            }
        }
        return alpha;
    }

    public static byte ToByte(double value)
    {
        return (byte)Math.Clamp((int)Math.Round(value, MidpointRounding.AwayFromZero), 0, 255);
    }

    private static byte ToTransformByte(double value)
    {
        double rounded = Math.Round(value, MidpointRounding.AwayFromZero);
        if (Math.Abs(value - Math.Floor(value) - 0.5d) < 1e-9)
        {
            rounded = Math.Floor(value);
        }

        return (byte)Math.Clamp((int)rounded, 0, 255);
    }

    public static RgbColor ApplyColorTransforms(XElement? colorElement, RgbColor color)
    {
        if (colorElement is null)
        {
            return color;
        }

        double red = color.Red;
        double green = color.Green;
        double blue = color.Blue;
        foreach (XElement transform in colorElement.Elements())
        {
            double value = OoxXml.ReadOptionalPercentage(transform, "val", 1d);
            switch (transform.Name.LocalName)
            {
                case "inv" when transform.Name.Namespace == DrawingNamespace:
                    red = 255d - red;
                    green = 255d - green;
                    blue = 255d - blue;
                    break;
                case "lum" when transform.Name.Namespace == DrawingNamespace &&
                    OoxXml.TryParsePercentage((string?)transform.Attribute("val"), out double luminance):
                    (red, green, blue) = SetLuminance(red, green, blue, luminance);
                    break;
                case "lumMod":
                    red *= value;
                    green *= value;
                    blue *= value;
                    break;
                case "shade":
                    red = TransformLinearLight(red, value, 0d);
                    green = TransformLinearLight(green, value, 0d);
                    blue = TransformLinearLight(blue, value, 0d);
                    break;
                case "lumOff":
                    red += 255d * value;
                    green += 255d * value;
                    blue += 255d * value;
                    break;
                case "tint":
                    red = TransformLinearLight(red, value, 1d - value);
                    green = TransformLinearLight(green, value, 1d - value);
                    blue = TransformLinearLight(blue, value, 1d - value);
                    break;
                case "satMod":
                    double maximum = Math.Max(red, Math.Max(green, blue));
                    double minimum = Math.Min(red, Math.Min(green, blue));
                    double chroma = maximum - minimum;
                    if (chroma > 0d)
                    {
                        double luminosity = (maximum + minimum) / 2d;
                        double limit = Math.Max(0d, 255d - Math.Abs(maximum + minimum - 255d));
                        double scale = Math.Clamp(chroma * value, 0d, limit) / chroma;
                        red = luminosity + (red - luminosity) * scale;
                        green = luminosity + (green - luminosity) * scale;
                        blue = luminosity + (blue - luminosity) * scale;
                    }
                    break;
            }
        }

        return new RgbColor(ToTransformByte(red), ToTransformByte(green), ToTransformByte(blue));

        // DrawingML tint retains val of the source and adds its complement in
        // linear light; shade multiplies by val. Keep continuous channels between
        // transforms so authored order is preserved without intermediate rounding.
        static double TransformLinearLight(double channel, double scale, double offset) =>
            255d * LinearLightColor.ToSrgb(LinearLightColor.ToLinear(channel) * scale + offset);
    }

    internal static (double Red, double Green, double Blue) SetLuminance(double red, double green, double blue, double luminance)
    {
        red = Math.Clamp(red, 0d, 255d);
        green = Math.Clamp(green, 0d, 255d);
        blue = Math.Clamp(blue, 0d, 255d);
        double maximum = Math.Max(red, Math.Max(green, blue));
        double minimum = Math.Min(red, Math.Min(green, blue));
        double target = 255d * Math.Clamp(luminance, 0d, 1d);
        if (maximum == minimum)
        {
            return (target, target, target);
        }

        // Keep hue and saturation by preserving the channel offsets relative to the HSL range.
        double midpoint = (maximum + minimum) / 2d;
        double scale = Math.Min(target, 255d - target) / Math.Min(midpoint, 255d - midpoint);
        return (target + (red - midpoint) * scale,
            target + (green - midpoint) * scale, target + (blue - midpoint) * scale);
    }

    private static byte ReadLinearChannelByte(XElement element, string attributeName)
    {
        double ratio = OoxXml.ReadOptionalPercentage(element, attributeName, 0d);
        return LinearLightColor.ToSrgbByte(ratio);
    }

    private static RgbColor ReadHslColor(XElement element)
    {
        double hue = (OoxXml.ReadOptionalLong(element, "hue", 0) / 60000d) % 360d;
        double saturation = Math.Clamp(OoxXml.ReadOptionalPercentage(element, "sat", 0d), 0d, 1d);
        double luminosity = Math.Clamp(OoxXml.ReadOptionalPercentage(element, "lum", 0d), 0d, 1d);
        return RgbColor.FromHsl(hue, saturation, luminosity);
    }

    public static bool IsDrawingColorElement(XElement element)
    {
        if (element.Name.Namespace != DrawingNamespace)
        {
            return false;
        }

        return element.Name.LocalName is "srgbClr" or "schemeClr" or "scrgbClr" or "prstClr" or "sysClr" or "hslClr";
    }

    public static bool HasSupportedGradientStopAlpha(IReadOnlyList<XElement> stops)
    {
        return TryGetUniformGradientAlpha(stops, ReadAlpha, out _);
    }

    public static bool TryGetUniformGradientAlpha<T>(IReadOnlyList<T> stops, Func<T, double> selector, out double alpha)
    {
        double first = selector(stops[0]);
        bool uniform = stops.All(stop => Math.Abs(selector(stop) - first) <= 0.001d);
        alpha = first;
        return uniform;
    }
}
