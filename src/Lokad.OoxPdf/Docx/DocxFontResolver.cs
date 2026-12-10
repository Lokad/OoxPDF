using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Docx;

internal sealed record DocxTypefaceCandidates(
    string? Primary,
    string? Alternate,
    string? Theme,
    bool PreferTheme = false);

internal static class DocxFontResolver
{
    public static DocxTypefaceCandidates ResolveTypeface(DocxTextRun run, DocxFontCatalog catalog)
    {
        DocxEffectiveRunProperties effective = run.EffectiveProperties;
        DocxFontSlot slot = effective.ForceComplexScript ? DocxFontSlot.ComplexScript : DocxScriptClassifier.FontSlot(run.Text);
        if (effective.ForceComplexScript && effective.Fonts.ComplexScript is null &&
            ResolveThemeTypeface(effective.Fonts.ComplexScriptTheme, catalog.ThemeFonts) is { } scriptTheme)
            return new DocxTypefaceCandidates(null, null, scriptTheme);
        var (primary, themeToken, preferTheme) = SelectSlot(effective.Fonts, effective.FontFamily, slot);
        string? alternate = ResolveAlternate(primary, catalog);
        string? theme = ResolveThemeTypeface(themeToken, catalog.ThemeFonts);
        return new DocxTypefaceCandidates(primary, alternate, theme, preferTheme && theme is not null);
    }

    internal static char? DecodeExplicitSymbol(DocxTextRun run, char marker)
    {
        DocxEffectiveRunProperties effective = run.EffectiveProperties;
        var (family, theme, preferTheme) = SelectSlot(effective.Fonts, effective.FontFamily, DocxFontSlot.HighAnsi);
        if (effective.ForceComplexScript || preferTheme && theme is not null) return null;
        foreach (var (encoded, unicode) in LegacySymbolEncoding.GetMappings(family))
            if (marker == encoded) return unicode;
        return null;
    }

    public static bool SameTypefaceSelection(DocxRunFonts fonts, string? fontFamily, DocxFontSlot left, DocxFontSlot right)
    {
        // Complex-script fragments also own their bold/italic overrides. Other
        // slots need no artificial boundary when their declared choices agree.
        if ((left == DocxFontSlot.ComplexScript) != (right == DocxFontSlot.ComplexScript)) return false;
        var a = SelectSlot(fonts, fontFamily, left);
        var b = SelectSlot(fonts, fontFamily, right);
        return string.Equals(a.Family, b.Family, StringComparison.OrdinalIgnoreCase) &&
            string.Equals(a.Theme, b.Theme, StringComparison.Ordinal) &&
            a.PreferTheme == b.PreferTheme;
    }

    private static (string? Family, string? Theme, bool PreferTheme) SelectSlot(DocxRunFonts fonts, string? fontFamily, DocxFontSlot slot)
    {
        string? primary = slot switch {
            DocxFontSlot.ComplexScript => FirstNonEmpty(fonts.ComplexScript, fontFamily, fonts.Ascii, fonts.HighAnsi),
            DocxFontSlot.EastAsia => FirstNonEmpty(fonts.EastAsia, fontFamily, fonts.HighAnsi, fonts.Ascii),
            DocxFontSlot.HighAnsi => FirstNonEmpty(fonts.HighAnsi, fonts.Ascii, fontFamily),
            _ => FirstNonEmpty(fonts.Ascii, fonts.HighAnsi, fontFamily)
        };
        string? themeToken = slot switch {
            DocxFontSlot.ComplexScript => FirstNonEmpty(fonts.ComplexScriptTheme, fonts.AsciiTheme, fonts.HighAnsiTheme),
            DocxFontSlot.EastAsia => FirstNonEmpty(fonts.EastAsiaTheme, fonts.AsciiTheme, fonts.HighAnsiTheme),
            DocxFontSlot.HighAnsi => FirstNonEmpty(fonts.HighAnsiTheme, fonts.AsciiTheme),
            _ => FirstNonEmpty(fonts.AsciiTheme, fonts.HighAnsiTheme)
        };
        return (primary, themeToken, fonts.PrefersTheme(slot));
    }

    private static string? ResolveAlternate(string? primary, DocxFontCatalog catalog)
    {
        if (string.IsNullOrWhiteSpace(primary))
        {
            return null;
        }

        string? alternate = catalog.Entries
            .FirstOrDefault(entry => entry.Name.Equals(primary, StringComparison.OrdinalIgnoreCase))
            ?.AlternateName;
        return string.IsNullOrWhiteSpace(alternate) ? null : alternate;
    }

    private static string? ResolveThemeTypeface(string? themeToken, DocxThemeFonts themeFonts)
    {
        string? family = themeToken switch
        {
            "majorAscii" or "majorHAnsi" => themeFonts.MajorLatinTypeface,
            "minorAscii" or "minorHAnsi" => themeFonts.MinorLatinTypeface,
            "majorBidi" => themeFonts.MajorComplexScriptTypeface,
            "minorBidi" => themeFonts.MinorComplexScriptTypeface,
            "majorEastAsia" => themeFonts.MajorEastAsiaTypeface,
            "minorEastAsia" => themeFonts.MinorEastAsiaTypeface,
            _ => null
        };
        return string.IsNullOrWhiteSpace(family) ? null : family;
    }

    private static string? FirstNonEmpty(params string?[] values)
    {
        return values.FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
    }
}
