using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Tests;

internal static partial class FontTests
{
    private const string PinnedMathFamily = "DejaVu Math TeX Gyre";
    private const string PinnedLatinFamily = "DejaVu Sans";

    public static void WindowsFontResolverSeparatesOrdinaryAndMathFallbackInAllMathCatalog()
    {
        string directory = CreatePinnedAllMathCatalog();
        using var resolver = new WindowsFontResolver(directory);
        var ordinaryFirst = new FontRequest("Missing Ordinary First");
        var mathFirst = new FontRequest("Missing Math First");

        // The narrow fallback preference applies when both contenders have the same style.
        IReadOnlyList<FontFaceResolution> faces = resolver.GetDiscoveredFonts();
        TestAssert.Equal(2, faces.Count);
        TestAssert.Equal(PinnedMathFamily, faces[0].ResolvedFamily);
        TestAssert.Equal(faces[0].Style, faces[1].Style);

        CheckResolution(resolver.Resolve(ordinaryFirst), ordinaryFirst, PinnedLatinFamily, fallback: true);
        CheckResolution(resolver.ResolveForMath(ordinaryFirst), ordinaryFirst, PinnedMathFamily, fallback: true);
        CheckResolution(resolver.Resolve(ordinaryFirst), ordinaryFirst, PinnedLatinFamily, fallback: true);

        CheckResolution(resolver.ResolveForMath(mathFirst), mathFirst, PinnedMathFamily, fallback: true);
        CheckResolution(resolver.Resolve(mathFirst), mathFirst, PinnedLatinFamily, fallback: true);
        CheckResolution(resolver.ResolveForMath(mathFirst), mathFirst, PinnedMathFamily, fallback: true);

        foreach (string family in new[] { PinnedMathFamily, PinnedLatinFamily })
        {
            var exact = new FontRequest(family);
            CheckResolution(resolver.Resolve(exact), exact, family, fallback: false);
            CheckResolution(resolver.ResolveForMath(exact), exact, family, fallback: false);
        }
    }

    public static void WindowsFontResolverRetainsMixedAndAmbiguousFontFallback()
    {
        const string plainFamily = "Fixture Prose";
        const string plainAlias = "Fixture Prose Alias";
        var missing = new FontRequest("Missing Family");

        string mixedDirectory = CreatePinnedAllMathCatalog();
        byte[] plain = TestFontBuilder.CreateFontWithFamilyNames((0x0409, plainFamily), (0x040C, plainAlias));
        File.WriteAllBytes(Path.Combine(mixedDirectory, "prose.ttf"), plain);
        using var mixed = new WindowsFontResolver(mixedDirectory);
        CheckResolution(mixed.Resolve(missing), missing, plainFamily, fallback: true);
        CheckResolution(mixed.ResolveForMath(missing), missing, PinnedMathFamily, fallback: true);

        var alias = new FontRequest(plainAlias);
        CheckResolution(mixed.Resolve(alias), alias, plainFamily, fallback: false);
        CheckResolution(mixed.ResolveForMath(alias), alias, plainFamily, fallback: false);

        const string ambiguousFamily = "A Fixture Math";
        string ambiguousDirectory = CreatePinnedAllMathCatalog();
        byte[] math = File.ReadAllBytes(Path.Combine(ambiguousDirectory, "DejaVuMathTeXGyre.ttf"));
        var (mathOffset, mathLength) = TestFontBuilder.GetTableRange(math, "MATH");
        byte[] withoutGsub = TestFontBuilder.CreateMathFont(math.AsSpan(mathOffset, mathLength).ToArray());
        byte[] named = TestFontBuilder.CreateFontWithFamilyNames((0x0409, ambiguousFamily));
        var (nameOffset, nameLength) = TestFontBuilder.GetTableRange(named, "name");
        // Discovery sees a MATH table on the first face but has no GSUB evidence for its role.
        byte[] ambiguous = TestFontBuilder.ReplaceTable(withoutGsub, "name", named.AsSpan(nameOffset, nameLength).ToArray());
        File.WriteAllBytes(Path.Combine(ambiguousDirectory, "ambiguous.ttf"), ambiguous);
        using var allMath = new WindowsFontResolver(ambiguousDirectory);
        IReadOnlyList<FontFaceResolution> ambiguousFaces = allMath.GetDiscoveredFonts();
        TestAssert.Equal(3, ambiguousFaces.Count);
        TestAssert.True(ambiguousFaces.All(face => face.HasMathTable),
            "The ambiguous control must exercise the all-MATH fallback.");
        CheckResolution(allMath.Resolve(missing), missing, ambiguousFamily, fallback: true);
    }

    private static string CreatePinnedAllMathCatalog()
    {
        string directory = Directory.CreateTempSubdirectory("all-math-fonts-").FullName;
        foreach (string filename in new[] { "DejaVuMathTeXGyre.ttf", "DejaVuSans.ttf" })
        {
            File.Copy(TestFixtures.PublicCasePath("PortableFonts/" + filename), Path.Combine(directory, filename));
        }

        return directory;
    }

    private static void CheckResolution(FontFaceResolution face, FontRequest request, string family, bool fallback)
    {
        TestAssert.Equal(family, face.ResolvedFamily);
        TestAssert.Equal(request.FamilyName, face.RequestedFamily);
        TestAssert.Equal(fallback, face.IsFallback);
    }
}
