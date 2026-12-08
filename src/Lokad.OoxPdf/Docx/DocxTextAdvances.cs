using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal readonly record struct DocxTextAdvances(bool PairKerningEnabled, bool UseLogicalSizeForPdfAdvances)
{
    // Coverage selects the face. Both measurement and paint must use its
    // replacement glyph when no prepared face covers the original rune.
    internal static ushort ResolveEmbeddedGlyph(OpenTypeFont font, Rune rune, out Rune paintedRune)
    {
        ushort glyph = font.MapCodePoint(rune.Value);
        if (glyph != 0 || PdfFallbackFont.IsNonRenderedControl(rune))
        {
            paintedRune = rune;
            return glyph;
        }

        paintedRune = new Rune('?');
        return font.MapCodePoint(paintedRune.Value);
    }

    internal static double MeasureEmbeddedGlyphAdvance(OpenTypeFont font, ReadOnlySpan<char> text, double fontSize,
        bool pairKerningEnabled, CancellationToken cancellationToken)
    {
        double units = 0d;
        ushort previousGlyph = 0;
        foreach (Rune rune in text.EnumerateRunes())
        {
            cancellationToken.ThrowIfCancellationRequested();
            ushort glyph = ResolveEmbeddedGlyph(font, rune, out _);
            if (pairKerningEnabled && previousGlyph != 0 && glyph != 0)
            {
                units += font.GetKerning(previousGlyph, glyph);
            }

            units += font.GetAdvanceWidth(glyph);
            previousGlyph = glyph;
        }

        return units * fontSize / font.UnitsPerEm;
    }

    internal static string SubstituteUncoveredGlyphs(OpenTypeFont font, string text)
    {
        int start = 0;
        foreach (Rune rune in text.EnumerateRunes())
        {
            ResolveEmbeddedGlyph(font, rune, out Rune paintedRune);
            if (paintedRune != rune)
            {
                var builder = new StringBuilder(text.Length);
                builder.Append(text.AsSpan(0, start));
                builder.Append(paintedRune.ToString());
                foreach (Rune remaining in text.AsSpan(start + rune.Utf16SequenceLength).EnumerateRunes())
                {
                    ResolveEmbeddedGlyph(font, remaining, out Rune replacement);
                    builder.Append(replacement.ToString());
                }
                return builder.ToString();
            }

            start += rune.Utf16SequenceLength;
        }

        return text;
    }

    // Resolve a rendering purpose without rewriting source runs or the state
    // consumed by existing note/numbering eligibility. Shifted glyph sizes and
    // automatic marker owners retain their separately qualified purposes.
    internal static DocxTextAdvances Resolve(DocxTextRun run)
    {
        if (run.SourceRunIndex < 0 || run.VerticalAlignment != DocxRunVerticalAlignment.Baseline ||
            run.IsAutomaticNoteReferenceMarker || run.IsAutomaticNoteStoryMarker ||
            !DocxKerningThreshold.TryResolve(run, out bool enabled))
            return new(run.PairKerningEnabled, run.UseLogicalSizeForPdfAdvances);

        return new(run.PairKerningEnabled && enabled, true);
    }
}
