using System.Xml.Linq;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static readonly (string Role, string? Mapping, string DefaultSlot)[] RunColorSlots =
    [
        ("dark1", null, "dk1"), ("light1", null, "lt1"),
        ("dark2", null, "dk2"), ("light2", null, "lt2"),
        ("text1", "t1", "dk1"), ("background1", "bg1", "lt1"),
        ("text2", "t2", "dk2"), ("background2", "bg2", "lt2"),
        ("accent1", "accent1", "accent1"), ("accent2", "accent2", "accent2"),
        ("accent3", "accent3", "accent3"), ("accent4", "accent4", "accent4"),
        ("accent5", "accent5", "accent5"), ("accent6", "accent6", "accent6"),
        ("hyperlink", "hyperlink", "hlink"), ("followedHyperlink", "followedHyperlink", "folHlink")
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
        foreach (var (role, attribute, defaultSlot) in RunColorSlots)
        {
            string? mapped = attribute is null ? null : (string?)mapping?.Attribute(WordprocessingNamespace + attribute);
            string? slot = mapped switch
            {
                null => defaultSlot,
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

    private static string? ReadRunColor(XElement? element, IReadOnlyDictionary<string, string>? themeColors) =>
        ReadUnadjustedThemeColor(element, themeColors, "themeColor", "themeTint", "themeShade") ??
        (string?)element?.Attribute(WordprocessingNamespace + "val");

    private static string? ReadCellShadingFill(XElement? element, IReadOnlyDictionary<string, string>? themeColors) =>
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
