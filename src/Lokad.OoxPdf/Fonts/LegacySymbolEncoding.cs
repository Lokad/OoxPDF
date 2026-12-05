namespace Lokad.OoxPdf.Fonts;

internal static class LegacySymbolEncoding
{
    // Windows symbol cmaps store the original font byte in the U+F000 range.
    // Keep mappings limited to the font and character verified in authored lists.
    public static (char Encoded, char Unicode) GetMapping(string? family)
    {
        if (string.Equals(family, "Symbol", StringComparison.OrdinalIgnoreCase)) return ('\uF02D', '\u2212');
        if (string.Equals(family, "Wingdings", StringComparison.OrdinalIgnoreCase)) return ('\uF0FC', '\u2713');
        return default;
    }
}
