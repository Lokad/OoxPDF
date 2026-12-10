namespace Lokad.OoxPdf.Fonts;

internal static class LegacySymbolEncoding
{
    // Windows symbol cmaps store the original font byte in the U+F000 range.
    // These mappings have matching glyphs in authored lists.
    private static readonly (char Encoded, char Unicode)[] symbol = [('\uF02D', '\u2212'), ('\uF0B7', '\u2022')];
    private static readonly (char Encoded, char Unicode)[] wingdings = [('\uF0FC', '\u2713')];

    public static ReadOnlySpan<(char Encoded, char Unicode)> GetMappings(string? family)
    {
        if (string.Equals(family, "Symbol", StringComparison.OrdinalIgnoreCase)) return symbol;
        if (string.Equals(family, "Wingdings", StringComparison.OrdinalIgnoreCase)) return wingdings;
        return [];
    }
}
