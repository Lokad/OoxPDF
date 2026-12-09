using System.Text;
using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Docx;

internal static class DocxFontFallbackRules
{
    public const string DefaultDocumentTypefaceRequest = "OOXPDF_DOCUMENT_DEFAULT";

    private static readonly string[] DefaultLatinTypefaceCandidates =
    [
        // Stable library fallback for undeclared Latin typefaces. Office's
        // application default varies; it is not always Times New Roman.
        // Explicit/theme families and a resolver's document default come first.
        "Times New Roman",
        "Aptos",
        "Calibri",
        "Arial"
    ];

    public static FontFaceResolution ResolveDefaultDocumentTypeface(
        IFontResolver fontResolver,
        bool bold,
        bool italic)
    {
        FontFaceResolution defaultResolution = fontResolver.Resolve(new FontRequest(DefaultDocumentTypefaceRequest, bold, italic));
        if (!defaultResolution.IsFallback ||
            defaultResolution.FamilyName.Equals(DefaultDocumentTypefaceRequest, StringComparison.OrdinalIgnoreCase))
        {
            return defaultResolution;
        }

        foreach (string family in DefaultLatinTypefaceCandidates)
        {
            FontFaceResolution resolution = fontResolver.Resolve(new FontRequest(family, bold, italic));
            if (!resolution.IsFallback)
            {
                return resolution;
            }
        }

        return defaultResolution;
    }

    private static readonly string[] PerCharacterFallbackOrder =
    [
        "Symbol",
        "Segoe UI Symbol",
        "Aptos",
        "Calibri",
        "Arial"
    ];

    private static readonly string[] EastAsianFallbackOrder =
    [
        "MS Mincho",
        "MS Gothic",
        "Microsoft YaHei",
        "WenQuanYi Zen Hei",
        "IPAGothic",
        "Noto Sans JP"
    ];

    internal static bool NeedsEastAsianFallback(string text, OpenTypeFont primary, CancellationToken cancellationToken)
    {
        foreach (Rune rune in text.EnumerateRunes())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (DocxScriptClassifier.IsEastAsianRune(rune.Value) && primary.MapCodePoint(rune.Value) == 0)
                return true;
        }
        return false;
    }

    public static IReadOnlyList<FontFaceResolution> ResolveCandidateResolutions(IFontResolver fontResolver, DocxTextRun? run,
        string? primaryFamily, FontFaceResolution primaryResolution, FontFaceResolution? documentFallback, bool includeEastAsian)
    {
        var resolutions = new List<FontFaceResolution> { primaryResolution };
        bool bold = run is not null && run.Bold;
        bool italic = run is not null && run.Italic;
        foreach (string family in PerCharacterFallbackOrder)
            AddFamily(family);
        if (includeEastAsian)
        {
            foreach (string family in EastAsianFallbackOrder)
                AddFamily(family);
        }

        if (documentFallback is not null && !ContainsResolution(resolutions, documentFallback))
        {
            resolutions.Add(documentFallback);
        }

        // A portable prose face can cover symbols omitted by the selected text
        // face even when its MATH table excludes it from generic resolution.
        const string portableProseFamily = "DejaVu Sans";
        FontFaceResolution portableProse = fontResolver.Resolve(new FontRequest(portableProseFamily, bold, italic));
        if (!portableProse.IsFallback &&
            portableProse.ResolvedFamily.Equals(portableProseFamily, StringComparison.OrdinalIgnoreCase) &&
            !ContainsResolution(resolutions, portableProse))
        {
            resolutions.Add(portableProse);
        }

        return resolutions;

        void AddFamily(string family)
        {
            if (family.Equals(primaryFamily, StringComparison.OrdinalIgnoreCase)) return;
            FontFaceResolution candidate = fontResolver.Resolve(new FontRequest(family, bold, italic));
            if (!ContainsResolution(resolutions, candidate))
                resolutions.Add(candidate);
        }
    }

    private static bool ContainsResolution(IReadOnlyList<FontFaceResolution> resolutions, FontFaceResolution candidate)
    {
        foreach (FontFaceResolution existing in resolutions)
        {
            if (existing.Source.StableId == candidate.Source.StableId && existing.FontFaceIndex == candidate.FontFaceIndex)
            {
                return true;
            }
        }

        return false;
    }
}
