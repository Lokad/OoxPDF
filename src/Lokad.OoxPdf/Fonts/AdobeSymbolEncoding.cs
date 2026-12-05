namespace Lokad.OoxPdf.Fonts;

internal static class AdobeSymbolEncoding
{
    // Adobe Symbol byte 0x2D is MINUS SIGN. Windows symbol cmaps store
    // the byte in the U+F000 private-use range.
    public const char EncodedMinus = '\uF02D';
    public const char UnicodeMinus = '\u2212';

    public static bool IsSymbolFamily(string? family) =>
        string.Equals(family, "Symbol", StringComparison.OrdinalIgnoreCase);
}
