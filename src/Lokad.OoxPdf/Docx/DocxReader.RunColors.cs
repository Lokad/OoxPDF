using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static readonly (string Role, string DrawingRole, string? Mapping)[] RunColorSlots =
    [
        ("dark1", "dk1", null), ("light1", "lt1", null),
        ("dark2", "dk2", null), ("light2", "lt2", null),
        ("text1", "tx1", "t1"), ("background1", "bg1", "bg1"),
        ("text2", "tx2", "t2"), ("background2", "bg2", "bg2"),
        ("accent1", "accent1", "accent1"), ("accent2", "accent2", "accent2"),
        ("accent3", "accent3", "accent3"), ("accent4", "accent4", "accent4"),
        ("accent5", "accent5", "accent5"), ("accent6", "accent6", "accent6"),
        ("hyperlink", "hlink", "hyperlink"), ("followedHyperlink", "folHlink", "followedHyperlink")
    ];

    internal static bool IsThemeColorValue(string value) =>
        value == "none" || RunColorSlots.Any(slot => slot.Role == value);

    private static IReadOnlyDictionary<string, string>? ReadRunThemeColors(XDocument? theme, XDocument? settings,
        CancellationToken cancellationToken)
    {
        if (theme is null) return null;
        var colors = PptxTheme.ReadColors(theme, cancellationToken);
        if (colors.Count == 0) return null;

        XElement? mapping = settings?.Root?.Element(WordprocessingNamespace + "clrSchemeMapping");
        var roles = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var (role, drawingRole, attribute) in RunColorSlots)
        {
            string? mapped = attribute is null ? null : (string?)mapping?.Attribute(WordprocessingNamespace + attribute);
            string? slot = mapped switch
            {
                null => PptxColorMap.Default.ResolveSchemeColor(drawingRole),
                "dark1" => "dk1", "light1" => "lt1", "dark2" => "dk2", "light2" => "lt2",
                "hyperlink" => "hlink", "followedHyperlink" => "folHlink",
                "accent1" or "accent2" or "accent3" or "accent4" or "accent5" or "accent6" => mapped,
                _ => null
            };
            if (slot is not null && colors.TryGetValue(slot, out var color))
                roles.Add(role, $"{color.Red:X2}{color.Green:X2}{color.Blue:X2}");
        }
        return roles;
    }

    private static RgbColor? ReadDrawingThemeColor(string? drawingRole, IReadOnlyDictionary<string, string>? themeColors)
    {
        if (drawingRole is null || themeColors is null) return null;
        foreach (var slot in RunColorSlots)
        {
            if (slot.DrawingRole == drawingRole && themeColors.TryGetValue(slot.Role, out string? hex) &&
                RgbColor.TryParse(hex, out RgbColor color))
                return color;
        }
        return null;
    }

    private static RgbColor? ReadSolidPageBackground(XElement? document, XElement? settings,
        IReadOnlyDictionary<string, string>? themeColors)
    {
        XNamespace w = WordprocessingNamespace;
        if (ReadOnOff(settings?.Element(w + "displayBackgroundShape")) != true ||
            document?.Element(w + "background") is not { HasElements: false } background)
            return null;

        string? tint = (string?)background.Attribute(w + "themeTint");
        if ((tint is not null || background.Attribute(w + "themeShade") is null) && themeColors is not null &&
            (string?)background.Attribute(w + "themeColor") is { } role &&
            themeColors.TryGetValue(role, out string? hex) && RgbColor.TryParse(hex, out var themeColor))
        {
            if (tint is null) return themeColor;
            if (tint.Length == 2 && byte.TryParse(tint, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out byte retained))
            {
                if (retained == byte.MaxValue) return themeColor;
                // Word's background tint blends the HSL lightness with white.
                // The native PDF keeps the truncated sRGB byte components.
                double lightness = (Math.Max(themeColor.Red, Math.Max(themeColor.Green, themeColor.Blue)) +
                    Math.Min(themeColor.Red, Math.Min(themeColor.Green, themeColor.Blue))) / 510d;
                double tinted = 1d - (1d - lightness) * (retained / 255d);
                var (red, green, blue) = PptxColorResolver.SetLuminance(themeColor.Red, themeColor.Green, themeColor.Blue, tinted);
                return new RgbColor((byte)Math.Clamp(red, 0d, 255d), (byte)Math.Clamp(green, 0d, 255d), (byte)Math.Clamp(blue, 0d, 255d));
            }
        }

        return RgbColor.TryParse((string?)background.Attribute(w + "color"), out var literal) ? literal : null;
    }

    private static string? ReadRunColor(XElement? element, IReadOnlyDictionary<string, string>? themeColors) =>
        ReadUnadjustedThemeColor(element, themeColors, "themeColor", "themeTint", "themeShade") ??
        (string?)element?.Attribute(WordprocessingNamespace + "val");

    private static string? ReadShadingFill(XElement? element, IReadOnlyDictionary<string, string>? themeColors) =>
        ReadUnadjustedThemeColor(element, themeColors, "themeFill", "themeFillTint", "themeFillShade") ??
        (string?)element?.Attribute(WordprocessingNamespace + "fill");

    // Keep Word's saved literal for unresolved slots and explicit tint or shade.
    private static string? ReadUnadjustedThemeColor(XElement? element, IReadOnlyDictionary<string, string>? themeColors,
        string roleName, string tintName, string shadeName) =>
        element is not null && themeColors is not null &&
        (string?)element.Attribute(WordprocessingNamespace + roleName) is { } role &&
        element.Attribute(WordprocessingNamespace + tintName) is null &&
        element.Attribute(WordprocessingNamespace + shadeName) is null &&
        themeColors.TryGetValue(role, out string? color) ? color : null;
}
