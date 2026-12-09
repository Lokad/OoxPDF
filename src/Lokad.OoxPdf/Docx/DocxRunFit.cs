using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Docx;

internal readonly record struct DocxRunFitSpec(int Id, double Width)
{
    public static DocxRunFitSpec? Read(XElement property, XNamespace word)
    {
        const int maximumTwips = 31680;
        string? value = (string?)property.Attribute(word + "val");
        decimal? width = long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long twips)
            ? twips / 20m
            : OoxUnits.ReadUniversalMeasurePoints(value.AsSpan());
        int id = 0;
        if (width is not (>= 0m and <= maximumTwips / 20m) ||
            property.Attribute(word + "id") is { } authoredId &&
            !int.TryParse(authoredId.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out id) ||
            property.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                attribute.Name != word + "val" && attribute.Name != word + "id"))
            return null;
        return new(id, (double)width.Value);
    }
}

internal sealed record DocxFittedRun(DocxTextRun Source, DocxTextRun GroupStart, double Scale);

internal static class DocxRunFit
{
    public static DocxDocument Apply(DocxDocument document, DocxFontResources fonts, CancellationToken token)
    {
        if (fonts.TextMeasurer is not { } measurer) return document;
        List<DocxBodyElement>? elements = null;
        for (int index = 0; index < document.BodyElements.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var source = document.BodyElements[index];
            var updated = source;
            if (source is DocxParagraphElement element && FitParagraph(element.Paragraph, measurer, fonts, token) is { } fitted)
                updated = element with { Paragraph = fitted };
            if (!ReferenceEquals(source, updated) && elements is null)
                elements = [.. document.BodyElements.Take(index)];
            elements?.Add(updated);
        }
        return elements is null ? document : document with { BodyElements = elements };
    }

    private static DocxParagraph? FitParagraph(DocxParagraph paragraph, IDocxTextMeasurer measurer,
        DocxFontResources fonts, CancellationToken token)
    {
        var source = paragraph.Runs;
        DocxTextRun[]? fitted = null;
        for (int start = 0; start < source.Count;)
        {
            token.ThrowIfCancellationRequested();
            int end = start + 1;
            if (source[start] is { FitText: { } spec, FittedRun: null })
            {
                while (end < source.Count && source[end].FitText?.Id == spec.Id &&
                    source[end].SourceRunIndex == source[end - 1].SourceRunIndex + 1)
                {
                    token.ThrowIfCancellationRequested();
                    end++;
                }
                if (TryMeasureGroup(source, start, end, spec.Width, measurer, fonts, token, out double scale, out double spacing))
                {
                    fitted ??= source.ToArray();
                    for (int i = start; i < end; i++)
                    {
                        token.ThrowIfCancellationRequested();
                        fitted[i] = source[i] with
                        {
                            CharacterSpacingPoints = spacing,
                            FittedRun = new(source[i], source[start], scale)
                        };
                    }
                }
            }
            start = end;
        }
        if (fitted is null) return null;

        var items = paragraph.InlineContent;
        if (items is null) return paragraph with { Runs = fitted };
        var replacements = new Dictionary<DocxTextRun, DocxTextRun>(ReferenceEqualityComparer.Instance);
        foreach (var run in fitted)
        {
            token.ThrowIfCancellationRequested();
            if (run.FittedRun is { } fit) replacements.Add(fit.Source, run);
        }
        return paragraph with
        {
            Runs = fitted,
            InlineContent = items.Select(item =>
            {
                token.ThrowIfCancellationRequested();
                return item is DocxInlineText text && replacements.TryGetValue(text.Run, out var updated)
                    ? text with { Run = updated } : item;
            }).ToArray()
        };
    }

    private static bool TryMeasureGroup(IReadOnlyList<DocxTextRun> runs, int start, int end, double target,
        IDocxTextMeasurer measurer, DocxFontResources fonts, CancellationToken token, out double scale, out double spacing)
    {
        scale = 1d;
        spacing = 0d;
        double natural = 0d;
        int count = 0;
        for (int i = start; i < end; i++)
        {
            token.ThrowIfCancellationRequested();
            var run = runs[i];
            if (run.FitText?.Width != target || run.FontSize <= 0d || run.Hidden || run.ForceComplexScript ||
                run.FieldKind is not null || run.VerticalAlignment != DocxRunVerticalAlignment.Baseline ||
                run.Text.Length == 0 || !HasSingleEmbeddedFace(run, measurer, fonts, token))
                return false;
            int glyphs = 0;
            foreach (Rune rune in run.Text.EnumerateRunes())
            {
                token.ThrowIfCancellationRequested();
                // This path uses independent glyph advances. Shaping controls,
                // combining marks and line separators keep their ordinary treatment.
                if (Rune.IsWhiteSpace(rune) || DocxScriptClassifier.IsComplexScriptRune(rune.Value) ||
                    Rune.GetUnicodeCategory(rune) is UnicodeCategory.Control or UnicodeCategory.Format or
                        UnicodeCategory.NonSpacingMark or UnicodeCategory.SpacingCombiningMark or UnicodeCategory.EnclosingMark)
                    return false;
                glyphs++;
            }
            // Same-ID acquisition can cross formatting runs, but ambiguous
            // kerning across their boundary keeps the ordinary layout for now.
            if (i > start)
            {
                var previous = runs[i - 1];
                Rune.DecodeLastFromUtf16(previous.Text, out var last, out _);
                Rune.DecodeFromUtf16(run.Text, out var first, out _);
                if (Math.Abs(measurer.MeasureTextBoundary(previous, last, run, first, previous.FontSize) -
                        previous.CharacterSpacingPoints) > .0001d)
                    return false;
            }
            natural += measurer.MeasureText(run, run.Text, run.FontSize) - (glyphs - 1) * run.CharacterSpacingPoints;
            count += glyphs;
        }
        if (target <= 0d || !double.IsFinite(natural) || natural <= 0d || target > natural && count < 2)
            return false;
        if (target < natural) scale = target / natural;
        else if (target > natural) spacing = (target - natural) / (count - 1);
        return scale >= .000000001d;
    }

    private static bool HasSingleEmbeddedFace(DocxTextRun run, IDocxTextMeasurer measurer,
        DocxFontResources fonts, CancellationToken token)
    {
        if (measurer.HasPrimaryGlyphCoverage(run, run.Text)) return true;
        if (!fonts.FallbackChains.TryGetValue(run, out var chain)) return false;
        // Use the same first covering face as paint. Retain the ordinary path
        // when a run needs multiple faces or a missing glyph replacement.
        var spans = FontCoverageFallback.SplitByCoverage(run.Text, chain.Select(entry => entry.Font).ToArray(), token);
        return spans is [{ FontIndex: >= 0 }];
    }
}
