using System.Globalization;

namespace Lokad.OoxPdf.Pptx;

internal readonly record struct RgbColor(byte Red, byte Green, byte Blue)
{
    public static bool TryParse(string? hex, out RgbColor color)
    {
        if (hex is null || hex.Length != 6)
        {
            color = default;
            return false;
        }

        if (!byte.TryParse(hex.AsSpan(0, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte red) ||
            !byte.TryParse(hex.AsSpan(2, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte green) ||
            !byte.TryParse(hex.AsSpan(4, 2), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out byte blue))
        {
            color = default;
            return false;
        }
        color = new RgbColor(red, green, blue);
        return true;
    }
    public static bool TryParseCssColor(string? text, out RgbColor color, out double opacity)
    {
        color = default;
        opacity = 1d;
        if (string.IsNullOrWhiteSpace(text))
        {
            return false;
        }
        string trimmed = text.Trim();
        if (trimmed.StartsWith("#", StringComparison.Ordinal))
        {
            return TryParseCssHex(trimmed.AsSpan(1), out color, out opacity);
        }
        if (trimmed.Length == 6 && TryParse(trimmed, out color))
        {
            return true;
        }
        int functionLength = trimmed.StartsWith("rgb(", StringComparison.OrdinalIgnoreCase) ? 4 :
            trimmed.StartsWith("rgba(", StringComparison.OrdinalIgnoreCase) ? 5 : 0;
        if (functionLength != 0 && trimmed.EndsWith(')'))
        {
            return TryParseCssRgb(trimmed.AsSpan(functionLength, trimmed.Length - functionLength - 1), out color, out opacity);
        }
        functionLength = trimmed.StartsWith("hsl(", StringComparison.OrdinalIgnoreCase) ? 4 :
            trimmed.StartsWith("hsla(", StringComparison.OrdinalIgnoreCase) ? 5 : 0;
        if (functionLength != 0 && trimmed.EndsWith(')'))
        {
            return TryParseCssHsl(trimmed.AsSpan(functionLength, trimmed.Length - functionLength - 1), out color, out opacity);
        }
        return TryResolveColorKeyword(trimmed, out color);
    }

    internal static bool TryResolveColorKeyword(string name, out RgbColor color) =>
        CssColorKeywords.TryGetValue(name, out color);

    private static bool TryParseCssHex(ReadOnlySpan<char> digits, out RgbColor color, out double opacity)
    {
        color = default;
        opacity = 1d;
        if (digits.Length is not (3 or 4 or 6 or 8)) return false;

        int width = digits.Length < 6 ? 1 : 2;
        int count = digits.Length / width;
        Span<byte> components = stackalloc byte[4];
        for (int index = 0; index < count; index++)
        {
            if (!byte.TryParse(digits.Slice(index * width, width), NumberStyles.AllowHexSpecifier,
                    CultureInfo.InvariantCulture, out byte component))
                return false;
            components[index] = width == 1 ? (byte)(component * 17) : component;
        }

        color = new RgbColor(components[0], components[1], components[2]);
        if (count == 4) opacity = components[3] / 255d;
        return true;
    }

    private static bool TryParseCssRgb(ReadOnlySpan<char> arguments, out RgbColor color, out double opacity)
    {
        color = default;
        opacity = 1d;
        Span<Range> components = stackalloc Range[5];
        if (!TryReadCssColorArguments(arguments, components, out bool legacy, out double alpha)) return false;

        bool firstIsPercent = arguments[components[0]].EndsWith("%", StringComparison.Ordinal);
        Span<byte> channels = stackalloc byte[3];
        for (int index = 0; index < channels.Length; index++)
        {
            if (!TryReadCssNumber(arguments[components[index]], out double value, out bool percent) ||
                (legacy && percent != firstIsPercent))
                return false;

            double scaled = percent ? Math.Clamp(value, 0d, 100d) * 255d / 100d : Math.Clamp(value, 0d, 255d);
            channels[index] = (byte)Math.Round(scaled, MidpointRounding.AwayFromZero);
        }
        color = new RgbColor(channels[0], channels[1], channels[2]);
        opacity = alpha;
        return true;
    }

    private static bool TryParseCssHsl(ReadOnlySpan<char> arguments, out RgbColor color, out double opacity)
    {
        color = default;
        opacity = 1d;
        Span<Range> components = stackalloc Range[5];
        if (!TryReadCssColorArguments(arguments, components, out _, out double alpha) ||
            !TryReadCssHue(arguments[components[0]], out double hue) ||
            !TryReadCssNumber(arguments[components[1]], out double saturation, out bool saturationIsPercent) || !saturationIsPercent ||
            !TryReadCssNumber(arguments[components[2]], out double lightness, out bool lightnessIsPercent) || !lightnessIsPercent)
        {
            return false;
        }

        hue %= 360d;
        if (hue < 0d) hue += 360d;
        color = FromHsl(hue, Math.Clamp(saturation, 0d, 100d) / 100d, Math.Clamp(lightness, 0d, 100d) / 100d);
        opacity = alpha;
        return true;
    }

    private static bool TryReadCssHue(ReadOnlySpan<char> component, out double hue)
    {
        if (TryReadCssNumber(component, out hue, out bool percent)) return !percent;

        (int suffixLength, double fullTurn) =
            component.EndsWith("deg", StringComparison.OrdinalIgnoreCase) ? (3, 360d) :
            component.EndsWith("grad", StringComparison.OrdinalIgnoreCase) ? (4, 400d) :
            component.EndsWith("rad", StringComparison.OrdinalIgnoreCase) ? (3, Math.Tau) :
            component.EndsWith("turn", StringComparison.OrdinalIgnoreCase) ? (4, 1d) : (0, 0d);
        if (suffixLength == 0) return false;

        ReadOnlySpan<char> number = component[..^suffixLength];
        if (number.IsEmpty || char.IsWhiteSpace(number[^1]) ||
            !TryReadCssNumber(number, out hue, out percent) || percent) return false;

        // Reduce in the source unit before conversion to avoid overflowing large angles.
        hue = hue % fullTurn * (360d / fullTurn);
        return true;
    }

    private static bool TryReadCssColorArguments(ReadOnlySpan<char> arguments, Span<Range> components,
        out bool legacy, out double alpha)
    {
        alpha = 1d;
        legacy = arguments.Contains(',');
        int slash = legacy ? -1 : arguments.IndexOf('/');
        ReadOnlySpan<char> colorArguments = slash < 0 ? arguments : arguments[..slash];
        int count = legacy ? colorArguments.Split(components, ',', StringSplitOptions.TrimEntries) :
            colorArguments.SplitAny(components, " \t\r\n\f", StringSplitOptions.RemoveEmptyEntries);
        bool legacyAlpha = legacy && count == 4;
        if (count != 3 && !legacyAlpha) return false;
        if (!legacyAlpha && slash < 0) return true;

        ReadOnlySpan<char> component = legacyAlpha ? arguments[components[3]] : arguments[(slash + 1)..].Trim();
        if (!TryReadCssNumber(component, out double value, out bool percent)) return false;
        alpha = Math.Clamp(percent ? value / 100d : value, 0d, 1d);
        return true;
    }

    internal static RgbColor FromHsl(double hue, double saturation, double lightness)
    {
        double chroma = (1d - Math.Abs(2d * lightness - 1d)) * saturation;
        double segment = hue / 60d;
        double second = chroma * (1d - Math.Abs(segment % 2d - 1d));
        (double red, double green, double blue) = segment switch
        {
            >= 0d and < 1d => (chroma, second, 0d),
            >= 1d and < 2d => (second, chroma, 0d),
            >= 2d and < 3d => (0d, chroma, second),
            >= 3d and < 4d => (0d, second, chroma),
            >= 4d and < 5d => (second, 0d, chroma),
            _ => (chroma, 0d, second)
        };
        double match = lightness - chroma / 2d;
        return new RgbColor(ToByte(red + match), ToByte(green + match), ToByte(blue + match));

        static byte ToByte(double channel) =>
            (byte)Math.Clamp((int)Math.Round(channel * 255d, MidpointRounding.AwayFromZero), 0, 255);
    }

    private static bool TryReadCssNumber(ReadOnlySpan<char> component, out double value, out bool percent)
    {
        value = 0d;
        percent = component.EndsWith("%", StringComparison.Ordinal);
        if (percent && (component.Length == 1 || char.IsWhiteSpace(component[^2]))) return false;
        return double.TryParse(percent ? component[..^1] : component, NumberStyles.Float, CultureInfo.InvariantCulture,
            out value) && double.IsFinite(value);
    }

    private static readonly Dictionary<string, RgbColor> CssColorKeywords = new(StringComparer.OrdinalIgnoreCase)
    {
        ["aliceblue"] = new(0xF0, 0xF8, 0xFF),
        ["antiquewhite"] = new(0xFA, 0xEB, 0xD7),
        ["aqua"] = new(0x00, 0xFF, 0xFF),
        ["aquamarine"] = new(0x7F, 0xFF, 0xD4),
        ["azure"] = new(0xF0, 0xFF, 0xFF),
        ["beige"] = new(0xF5, 0xF5, 0xDC),
        ["bisque"] = new(0xFF, 0xE4, 0xC4),
        ["black"] = new(0x00, 0x00, 0x00),
        ["blanchedalmond"] = new(0xFF, 0xEB, 0xCD),
        ["blue"] = new(0x00, 0x00, 0xFF),
        ["blueviolet"] = new(0x8A, 0x2B, 0xE2),
        ["brown"] = new(0xA5, 0x2A, 0x2A),
        ["burlywood"] = new(0xDE, 0xB8, 0x87),
        ["cadetblue"] = new(0x5F, 0x9E, 0xA0),
        ["chartreuse"] = new(0x7F, 0xFF, 0x00),
        ["chocolate"] = new(0xD2, 0x69, 0x1E),
        ["coral"] = new(0xFF, 0x7F, 0x50),
        ["cornflowerblue"] = new(0x64, 0x95, 0xED),
        ["cornsilk"] = new(0xFF, 0xF8, 0xDC),
        ["crimson"] = new(0xDC, 0x14, 0x3C),
        ["cyan"] = new(0x00, 0xFF, 0xFF),
        ["darkblue"] = new(0x00, 0x00, 0x8B),
        ["darkcyan"] = new(0x00, 0x8B, 0x8B),
        ["darkgoldenrod"] = new(0xB8, 0x86, 0x0B),
        ["darkgray"] = new(0xA9, 0xA9, 0xA9),
        ["darkgreen"] = new(0x00, 0x64, 0x00),
        ["darkgrey"] = new(0xA9, 0xA9, 0xA9),
        ["darkkhaki"] = new(0xBD, 0xB7, 0x6B),
        ["darkmagenta"] = new(0x8B, 0x00, 0x8B),
        ["darkolivegreen"] = new(0x55, 0x6B, 0x2F),
        ["darkorange"] = new(0xFF, 0x8C, 0x00),
        ["darkorchid"] = new(0x99, 0x32, 0xCC),
        ["darkred"] = new(0x8B, 0x00, 0x00),
        ["darksalmon"] = new(0xE9, 0x96, 0x7A),
        ["darkseagreen"] = new(0x8F, 0xBC, 0x8F),
        ["darkslateblue"] = new(0x48, 0x3D, 0x8B),
        ["darkslategray"] = new(0x2F, 0x4F, 0x4F),
        ["darkslategrey"] = new(0x2F, 0x4F, 0x4F),
        ["darkturquoise"] = new(0x00, 0xCE, 0xD1),
        ["darkviolet"] = new(0x94, 0x00, 0xD3),
        ["deeppink"] = new(0xFF, 0x14, 0x93),
        ["deepskyblue"] = new(0x00, 0xBF, 0xFF),
        ["dimgray"] = new(0x69, 0x69, 0x69),
        ["dimgrey"] = new(0x69, 0x69, 0x69),
        ["dodgerblue"] = new(0x1E, 0x90, 0xFF),
        ["firebrick"] = new(0xB2, 0x22, 0x22),
        ["floralwhite"] = new(0xFF, 0xFA, 0xF0),
        ["forestgreen"] = new(0x22, 0x8B, 0x22),
        ["fuchsia"] = new(0xFF, 0x00, 0xFF),
        ["gainsboro"] = new(0xDC, 0xDC, 0xDC),
        ["ghostwhite"] = new(0xF8, 0xF8, 0xFF),
        ["gold"] = new(0xFF, 0xD7, 0x00),
        ["goldenrod"] = new(0xDA, 0xA5, 0x20),
        ["gray"] = new(0x80, 0x80, 0x80),
        ["green"] = new(0x00, 0x80, 0x00),
        ["greenyellow"] = new(0xAD, 0xFF, 0x2F),
        ["grey"] = new(0x80, 0x80, 0x80),
        ["honeydew"] = new(0xF0, 0xFF, 0xF0),
        ["hotpink"] = new(0xFF, 0x69, 0xB4),
        ["indianred"] = new(0xCD, 0x5C, 0x5C),
        ["indigo"] = new(0x4B, 0x00, 0x82),
        ["ivory"] = new(0xFF, 0xFF, 0xF0),
        ["khaki"] = new(0xF0, 0xE6, 0x8C),
        ["lavender"] = new(0xE6, 0xE6, 0xFA),
        ["lavenderblush"] = new(0xFF, 0xF0, 0xF5),
        ["lawngreen"] = new(0x7C, 0xFC, 0x00),
        ["lemonchiffon"] = new(0xFF, 0xFA, 0xCD),
        ["lightblue"] = new(0xAD, 0xD8, 0xE6),
        ["lightcoral"] = new(0xF0, 0x80, 0x80),
        ["lightcyan"] = new(0xE0, 0xFF, 0xFF),
        ["lightgoldenrodyellow"] = new(0xFA, 0xFA, 0xD2),
        ["lightgray"] = new(0xD3, 0xD3, 0xD3),
        ["lightgreen"] = new(0x90, 0xEE, 0x90),
        ["lightgrey"] = new(0xD3, 0xD3, 0xD3),
        ["lightpink"] = new(0xFF, 0xB6, 0xC1),
        ["lightsalmon"] = new(0xFF, 0xA0, 0x7A),
        ["lightseagreen"] = new(0x20, 0xB2, 0xAA),
        ["lightskyblue"] = new(0x87, 0xCE, 0xFA),
        ["lightslategray"] = new(0x77, 0x88, 0x99),
        ["lightslategrey"] = new(0x77, 0x88, 0x99),
        ["lightsteelblue"] = new(0xB0, 0xC4, 0xDE),
        ["lightyellow"] = new(0xFF, 0xFF, 0xE0),
        ["lime"] = new(0x00, 0xFF, 0x00),
        ["limegreen"] = new(0x32, 0xCD, 0x32),
        ["linen"] = new(0xFA, 0xF0, 0xE6),
        ["magenta"] = new(0xFF, 0x00, 0xFF),
        ["maroon"] = new(0x80, 0x00, 0x00),
        ["mediumaquamarine"] = new(0x66, 0xCD, 0xAA),
        ["mediumblue"] = new(0x00, 0x00, 0xCD),
        ["mediumorchid"] = new(0xBA, 0x55, 0xD3),
        ["mediumpurple"] = new(0x93, 0x70, 0xDB),
        ["mediumseagreen"] = new(0x3C, 0xB3, 0x71),
        ["mediumslateblue"] = new(0x7B, 0x68, 0xEE),
        ["mediumspringgreen"] = new(0x00, 0xFA, 0x9A),
        ["mediumturquoise"] = new(0x48, 0xD1, 0xCC),
        ["mediumvioletred"] = new(0xC7, 0x15, 0x85),
        ["midnightblue"] = new(0x19, 0x19, 0x70),
        ["mintcream"] = new(0xF5, 0xFF, 0xFA),
        ["mistyrose"] = new(0xFF, 0xE4, 0xE1),
        ["moccasin"] = new(0xFF, 0xE4, 0xB5),
        ["navajowhite"] = new(0xFF, 0xDE, 0xAD),
        ["navy"] = new(0x00, 0x00, 0x80),
        ["oldlace"] = new(0xFD, 0xF5, 0xE6),
        ["olive"] = new(0x80, 0x80, 0x00),
        ["olivedrab"] = new(0x6B, 0x8E, 0x23),
        ["orange"] = new(0xFF, 0xA5, 0x00),
        ["orangered"] = new(0xFF, 0x45, 0x00),
        ["orchid"] = new(0xDA, 0x70, 0xD6),
        ["palegoldenrod"] = new(0xEE, 0xE8, 0xAA),
        ["palegreen"] = new(0x98, 0xFB, 0x98),
        ["paleturquoise"] = new(0xAF, 0xEE, 0xEE),
        ["palevioletred"] = new(0xDB, 0x70, 0x93),
        ["papayawhip"] = new(0xFF, 0xEF, 0xD5),
        ["peachpuff"] = new(0xFF, 0xDA, 0xB9),
        ["peru"] = new(0xCD, 0x85, 0x3F),
        ["pink"] = new(0xFF, 0xC0, 0xCB),
        ["plum"] = new(0xDD, 0xA0, 0xDD),
        ["powderblue"] = new(0xB0, 0xE0, 0xE6),
        ["purple"] = new(0x80, 0x00, 0x80),
        ["rebeccapurple"] = new(0x66, 0x33, 0x99),
        ["red"] = new(0xFF, 0x00, 0x00),
        ["rosybrown"] = new(0xBC, 0x8F, 0x8F),
        ["royalblue"] = new(0x41, 0x69, 0xE1),
        ["saddlebrown"] = new(0x8B, 0x45, 0x13),
        ["salmon"] = new(0xFA, 0x80, 0x72),
        ["sandybrown"] = new(0xF4, 0xA4, 0x60),
        ["seagreen"] = new(0x2E, 0x8B, 0x57),
        ["seashell"] = new(0xFF, 0xF5, 0xEE),
        ["sienna"] = new(0xA0, 0x52, 0x2D),
        ["silver"] = new(0xC0, 0xC0, 0xC0),
        ["skyblue"] = new(0x87, 0xCE, 0xEB),
        ["slateblue"] = new(0x6A, 0x5A, 0xCD),
        ["slategray"] = new(0x70, 0x80, 0x90),
        ["slategrey"] = new(0x70, 0x80, 0x90),
        ["snow"] = new(0xFF, 0xFA, 0xFA),
        ["springgreen"] = new(0x00, 0xFF, 0x7F),
        ["steelblue"] = new(0x46, 0x82, 0xB4),
        ["tan"] = new(0xD2, 0xB4, 0x8C),
        ["teal"] = new(0x00, 0x80, 0x80),
        ["thistle"] = new(0xD8, 0xBF, 0xD8),
        ["tomato"] = new(0xFF, 0x63, 0x47),
        ["turquoise"] = new(0x40, 0xE0, 0xD0),
        ["violet"] = new(0xEE, 0x82, 0xEE),
        ["wheat"] = new(0xF5, 0xDE, 0xB3),
        ["white"] = new(0xFF, 0xFF, 0xFF),
        ["whitesmoke"] = new(0xF5, 0xF5, 0xF5),
        ["yellow"] = new(0xFF, 0xFF, 0x00),
        ["yellowgreen"] = new(0x9A, 0xCD, 0x32),
    };
}
