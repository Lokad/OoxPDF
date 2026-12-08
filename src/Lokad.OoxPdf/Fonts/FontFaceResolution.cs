namespace Lokad.OoxPdf.Fonts;

public sealed record FontFaceResolution(
    string RequestedFamily,
    string ResolvedFamily,
    FontStyleKey Style,
    IFontProgramSource Source,
    bool IsFallback)
{
    internal string FamilyName => ResolvedFamily;
    internal bool Bold => Style.Bold;
    internal bool Italic => Style.Italic;
    internal int WeightClass => Style.WeightClass;
    internal int FontFaceIndex => Style.FaceIndex;
    internal bool HasMathTable => Style.HasMathTable;
    internal OpenTypeFallbackLayout FallbackLayout { get; init; }
}

public sealed record FontStyleKey(
    bool Bold = false,
    bool Italic = false,
    int WeightClass = 400,
    int FaceIndex = 0,
    bool HasMathTable = false);
