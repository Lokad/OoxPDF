using System.Globalization;
using System.Text;
using System.Xml.Linq;

using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    // Chart text calls share a page-level name scope for unique font names.
    // Font preparation returns its new resources; this caller appends them once.
    private static async ValueTask<(IReadOnlyList<TextRun> Runs, IReadOnlyDictionary<FontRequest, RenderedFont> Fonts)> RenderChartTextRunsAsync(
        List<TextRun> runs,
        PdfGraphicsBuilder graphics,
        List<PdfFontResource> chartFonts,
        string resourcePrefix,
        PresentationFontResolver? fontResolver,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        List<ChartTextRunLink>? links = null,
        OoxPdfDiagnostic? verticalClipWarning = null)
    {
        if (runs.Count == 0)
        {
            return (runs, new Dictionary<FontRequest, RenderedFont>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily));
        }
        fontResolver ??= new PresentationFontResolver(null);
        CancellationToken cancellationToken = fontResolver.CancellationToken;
        var estimator = new TextAdvanceEstimator(fontResolver, cancellationToken);
        foreach (TextRun run in runs)
            await estimator.PrepareAsync(run.FontFamily, run.Bold, run.Italic, run.Text).ConfigureAwait(false);
        runs = await SplitRunsByResolvedTypefaceAsync(runs, fontResolver, diagnosticSink, cancellationToken, links).ConfigureAwait(false);

        RenderedFonts renderedFonts = await CreateRenderedFontsAsync(runs, fontResolver, resourcePrefix, cancellationToken, diagnosticSink, chartFonts).ConfigureAwait(false);
        bool clipped = DrawTextRunsWithFonts(runs, graphics, renderedFonts.Fonts, cancellationToken,
            verticalClipWarning is not null && diagnosticSink is not null);
        if (clipped) diagnosticSink?.Invoke(verticalClipWarning!);
        chartFonts.AddRange(renderedFonts.Resources);
        return (runs, renderedFonts.Fonts);
    }

    // Chart measurement and paint must use the same allowed per-glyph face.
    // Rewrite CFF and incomplete TrueType runs through the existing estimator;
    // fully covered or unavailable primary faces retain their original handling.
    private static async ValueTask<List<TextRun>> SplitRunsByResolvedTypefaceAsync(
        IReadOnlyList<TextRun> runs,
        PresentationFontResolver fontResolver,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken,
        List<ChartTextRunLink>? links)
    {
        var rewritten = new List<TextRun>(runs.Count);
        // T01: family-name keys are typed FontRequests with explicit case-insensitive
        // family comparison (opaque source IDs are never normalized; see
        // FontRequestKeyComparer and PresentationFontResolver).
        var verdicts = new Dictionary<FontRequest, OpenTypeFont?>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily);
        var reported = new HashSet<FontRequest>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily);
        TextAdvanceEstimator? estimator = null;
        int linkIndex = 0;
        for (int runIndex = 0; runIndex < runs.Count; runIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            TextRun run = runs[runIndex];
            int firstPart = rewritten.Count;
            string requestedFamily = PptxFontFallbackRules.ResolveDefaultLatinTypeface(run.FontFamily);
            FontRequest familyKey = new(requestedFamily, run.Bold, run.Italic);
            if (!verdicts.TryGetValue(familyKey, out OpenTypeFont? primary))
            {
                primary = (await fontResolver.ResolvePresentationOpenTypeFontAsync(new FontRequest(requestedFamily, run.Bold, run.Italic), cancellationToken).ConfigureAwait(false))?.Font;
                verdicts[familyKey] = primary;
            }

            if (primary is null || primary.HasTrueTypeOutlines &&
                FontCoverageFallback.IsFullyCovered(run.Text, primary, cancellationToken))
            {
                rewritten.Add(run);
            }
            else
            {
                estimator ??= new TextAdvanceEstimator(fontResolver, cancellationToken);
                await estimator.PrepareAsync(run.FontFamily, run.Bold, run.Italic, run.Text).ConfigureAwait(false);
                // An unresolved glyph in a usable primary keeps that family's existing
                // diagnosed substitution, including when another glyph needs a fallback.
                List<(string? Typeface, string Text)> segments = SplitRunByFallbackTypeface(run, estimator, cancellationToken,
                    primary.HasTrueTypeOutlines ? requestedFamily : null);
                if (segments.Count == 1)
                {
                    rewritten.Add(run with { FontFamily = segments[0].Typeface });
                }
                else
                {
                    double naturalWidth = estimator.Measure(run.Text, run.FontSize, run.FontFamily,
                        run.Bold, run.Italic, run.CharacterSpacing, run.KerningEnabled);
                    double cursorX = run.X + (run.Alignment switch
                    {
                        TextAlignment.Center => Math.Max(0d, run.Width - naturalWidth) / 2d,
                        TextAlignment.Right => Math.Max(0d, run.Width - naturalWidth),
                        _ => 0d
                    });
                    bool first = true;
                    foreach ((string? typeface, string text) in segments)
                    {
                        if (!first) cursorX += run.CharacterSpacing;
                        double width = estimator.Measure(text, run.FontSize, typeface, run.Bold, run.Italic, run.CharacterSpacing, run.KerningEnabled);
                        rewritten.Add(run with
                        {
                            Text = text,
                            X = cursorX,
                            Width = width,
                            FontFamily = typeface,
                            Alignment = TextAlignment.Left,
                            PreventCoalesce = true
                        });
                        cursorX += width;
                        first = false;
                    }
                }

                if (!primary.HasTrueTypeOutlines && reported.Add(familyKey))
                {
                    diagnosticSink?.Invoke(new OoxPdfDiagnostic(
                        "FONT_UNSUPPORTED_OUTLINES",
                        OoxPdfSeverity.Warning,
                        "Font '" + requestedFamily + "' has no embeddable TrueType outlines (CFF/OpenType-CFF); affected runs were substituted with fallback typefaces.",
                        PartName: null,
                        SlideIndex: null,
                        PageIndex: null,
                        Feature: requestedFamily,
                        Fallback: "Per-glyph fallback typeface"));
                }
            }

            // Navigation follows the same resolved fragments and their final
            // source order. Only rich runs with authored links carry a range.
            if (links is not null && linkIndex < links.Count && links[linkIndex].RunIndex == runIndex)
            {
                links[linkIndex] = links[linkIndex] with { RunIndex = firstPart, RunCount = rewritten.Count - firstPart };
                linkIndex++;
            }
        }

        return rewritten;
    }

    private static List<(string? Typeface, string Text)> SplitRunByFallbackTypeface(TextRun run, TextAdvanceEstimator estimator,
        CancellationToken cancellationToken, string? unresolvedTypeface)
    {
        var segments = new List<(string? Typeface, string Text)>();
        string? segmentTypeface = null;
        var segmentText = new StringBuilder();
        void FlushSegment()
        {
            if (segmentText.Length != 0)
            {
                // Unresolved CFF text keeps its default-family substitution; a
                // usable TrueType primary retains its own substitution and identity.
                segments.Add((segmentTypeface, segmentText.ToString()));
                segmentText.Clear();
            }
        }

        foreach (Rune rune in run.Text.EnumerateRunes())
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? typeface = estimator.ResolveGlyphFont(run.FontFamily, run.Bold, run.Italic, rune.Value)?.Typeface ?? unresolvedTypeface;
            bool sameFamily = segmentTypeface is null ? typeface is null : typeface is not null && typeface.Equals(segmentTypeface, StringComparison.OrdinalIgnoreCase);
            if (!sameFamily)
            {
                FlushSegment();
                segmentTypeface = null;
            }

            segmentTypeface = typeface;
            segmentText.Append(char.ConvertFromUtf32(rune.Value));
        }

        FlushSegment();
        return segments;
    }

    // Counts page-level names of the form prefix + digits so chart text parts
    // that render through separate calls share one numbering sequence per page.
    private static int CountPrefixedResourceNames(List<PdfFontResource>? nameScope, string prefix)
    {
        if (nameScope is null)
        {
            return 0;
        }

        string sanitizedPrefix = PdfEmbeddedFont.SanitizeName(prefix);
        int count = 0;
        foreach (PdfFontResource resource in nameScope)
        {
            string name = PdfEmbeddedFont.SanitizeName(resource.ResourceName);
            if (name.Length > sanitizedPrefix.Length &&
                name.StartsWith(sanitizedPrefix, StringComparison.Ordinal))
            {
                bool digitsOnly = true;
                for (int i = sanitizedPrefix.Length; i < name.Length; i++)
                {
                    if (!char.IsAsciiDigit(name[i]))
                    {
                        digitsOnly = false;
                        break;
                    }
                }

                if (digitsOnly)
                {
                    count++;
                }
            }
        }

        return count;
    }

    private static async ValueTask<RenderedFonts> CreateRenderedFontsAsync(
        IReadOnlyList<PptxPositionedTextSpan> textSpans,
        PresentationFontResolver fontResolver,
        string resourcePrefix,
        CancellationToken cancellationToken,
        Action<OoxPdfDiagnostic>? diagnosticSink = null,
        bool includeFallbackFaces = true)
    {
        var uses = new List<TextFontUse>();
        foreach (PptxPositionedTextSpan span in textSpans)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // Measurement has prepared the source face. Keep CFF source uses
            // with the existing substitution owner so its warning is retained.
            FontFaceResolution source = fontResolver.Resolve(FontRequestForRun(span.Run));
            if (fontResolver.GetPreparedOpenTypeFont(source, cancellationToken) is { HasTrueTypeOutlines: false })
            {
                uses.Add(new TextFontUse(PptxFontFallbackRules.ResolveDefaultLatinTypeface(span.Run.FontFamily),
                    span.Run.Bold, span.Run.Italic, span.Run.Text.EnumerateRunes().Select(rune => rune.Value).ToArray()));
                continue;
            }
            foreach (IGrouping<string, PptxTextGlyphLayout> group in span.GlyphSpan.Glyphs.GroupBy(
                        glyph => string.IsNullOrWhiteSpace(glyph.Typeface) ? PptxFontFallbackRules.ResolveDefaultLatinTypeface(span.Run.FontFamily) : glyph.Typeface,
                         StringComparer.OrdinalIgnoreCase))
            {
                uses.Add(new TextFontUse(group.Key, span.GlyphSpan.Bold, span.GlyphSpan.Italic, group.Select(glyph => glyph.CodePoint).ToArray()));
            }
        }

        return await CreateRenderedFontsAsync(uses, fontResolver, resourcePrefix, cancellationToken,
            diagnosticSink, includeFallbackFaces: includeFallbackFaces).ConfigureAwait(false);
    }


    private static async ValueTask<RenderedFonts> CreateRenderedFontsAsync(IReadOnlyList<TextRun> textRuns, PresentationFontResolver fontResolver, string resourcePrefix, CancellationToken cancellationToken, Action<OoxPdfDiagnostic>? diagnosticSink = null, List<PdfFontResource>? nameScope = null, bool includeFallbackFaces = true)
    {
        if (textRuns.Count == 0)
        {
            return new RenderedFonts(new Dictionary<FontRequest, RenderedFont>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily), []);
        }

        return await CreateRenderedFontsAsync(textRuns
            .Where(run => run.Text.Length != 0)
            .Select(run => new TextFontUse(
                PptxFontFallbackRules.ResolveDefaultLatinTypeface(run.FontFamily),
                run.Bold,
                run.Italic,
                run.Text.EnumerateRunes().Select(rune => rune.Value).ToArray()))
            .ToArray(), fontResolver, resourcePrefix, cancellationToken, diagnosticSink, nameScope, includeFallbackFaces).ConfigureAwait(false);
    }

    // RV02: complex-script runs render without shaping; report each behavior family
    // once per conversion across slide and chart preparation.
    private static void ReportComplexScriptApproximation(
        IReadOnlyList<TextFontUse> uses,
        PresentationFontResolver fontResolver,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken)
    {
        if (diagnosticSink is null)
        {
            return;
        }

        OoxComplexScriptKind seen = OoxComplexScriptKind.None;
        foreach (TextFontUse use in uses)
        {
            cancellationToken.ThrowIfCancellationRequested();
            seen |= OoxComplexScript.DetectCodepoints(use.CodePoints);
        }

        OoxComplexScriptKind unreported = seen & ~fontResolver.ReportedComplexScripts;
        fontResolver.ReportedComplexScripts |= seen;
        OoxComplexScript.ReportApproximations(unreported, diagnosticSink);
    }

    // RV01: slide preparation passes includeFallbackFaces: false and covers split-run
    // families separately (emission looks those up); chart preparation keeps the
    // inline behavior for its run families.
    private static async ValueTask<RenderedFonts> CreateRenderedFontsAsync(IReadOnlyList<TextFontUse> uses, PresentationFontResolver fontResolver, string resourcePrefix, CancellationToken cancellationToken, Action<OoxPdfDiagnostic>? diagnosticSink = null, List<PdfFontResource>? nameScope = null, bool includeFallbackFaces = true)
    {
        if (uses.Count == 0)
        {
            return new RenderedFonts(new Dictionary<FontRequest, RenderedFont>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily), []);
        }

        ReportComplexScriptApproximation(uses, fontResolver, diagnosticSink, cancellationToken);

        uses = await SubstituteUnembeddableFontUsesAsync(uses, fontResolver, diagnosticSink, cancellationToken).ConfigureAwait(false);

        var fonts = new Dictionary<FontRequest, RenderedFont>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily);
        var resources = new List<PdfFontResource>();
        foreach (IGrouping<FontRequest, TextFontUse> group in uses.GroupBy(use => new FontRequest(use.FamilyName, use.Bold, use.Italic), FontRequestKeyComparer.OrdinalIgnoreCaseFamily))
        {
            cancellationToken.ThrowIfCancellationRequested();
            TextFontUse first = group.First();
            (FontFaceResolution Resolution, OpenTypeFont Font)? resolved = await fontResolver.ResolvePresentationOpenTypeFontAsync(new FontRequest(first.FamilyName, first.Bold, first.Italic), cancellationToken).ConfigureAwait(false);
            if (resolved is null || !resolved.Value.Font.HasTrueTypeOutlines)
            {
                if (!includeFallbackFaces)
                {
                    continue;
                }

                // RV01: uses without a usable embeddable face render with the diagnosed
                // built-in fallback instead of vanishing.
                int[] fallbackCodepoints = group.SelectMany(use => use.CodePoints).Where(code => !PdfFallbackFont.IsNonRenderedControl(code)).ToArray();
                if (fallbackCodepoints.Length == 0)
                {
                    continue;
                }

                PdfFallbackFont face = PdfFallbackFont.ForStyle(first.Bold, first.Italic);
                string fallbackName = PdfFallbackFont.ResourceNameFor(first.Bold, first.Italic);
                var fallbackResolution = new FontFaceResolution(first.FamilyName, face.FaceName, new FontStyleKey(first.Bold, first.Italic), new MemoryFontProgramSource("fallback:" + face.FaceName, ReadOnlyMemory<byte>.Empty), IsFallback: true);
                fonts[group.Key] = new RenderedFont(fallbackName, null, fallbackResolution, false, false, new PdfFallbackFontResource(fallbackName, face));
                ReportMissingFontFallback(first.FamilyName, fontResolver, diagnosticSink);
                continue;
            }

            FontFaceResolution resolution = resolved.Value.Resolution;
            OpenTypeFont font = resolved.Value.Font;
            int[] codepoints = AddQuestionMarkForUncoveredCodepoints(group, font, fontResolver, diagnosticSink, cancellationToken);
            PdfEmbeddedFont embedded = fontResolver.GetOrCreateSubset(font, codepoints, cancellationToken);
            string resourceName = resourcePrefix + (CountPrefixedResourceNames(nameScope, resourcePrefix) + resources.Count + 1).ToString(CultureInfo.InvariantCulture);
            fonts[group.Key] = new RenderedFont(resourceName, embedded, resolution, first.Bold && !resolution.Bold, first.Italic && !resolution.Italic);
            resources.Add(new PdfFontResource(resourceName, embedded));
        }

        return new RenderedFonts(fonts, resources);
    }

    // RV01: reports a family whose text has no usable embeddable face once per
    // conversion (preparation runs per slide and per chart part).
    private static void ReportMissingFontFallback(string familyName, PresentationFontResolver fontResolver, Action<OoxPdfDiagnostic>? diagnosticSink)
    {
        if (!fontResolver.ReportedMissingFontDiagnostics.Add("face:" + familyName))
        {
            return;
        }

        diagnosticSink?.Invoke(new OoxPdfDiagnostic(
            "FONT_NO_USABLE_FACE",
            OoxPdfSeverity.Warning,
            "No usable embeddable font for " + familyName + "; text renders with the built-in fallback typeface. Characters outside WinAnsi appear as question mark.",
            PartName: null,
            SlideIndex: null,
            PageIndex: null,
            Feature: familyName,
            Fallback: "Built-in fallback typeface"));
    }

    // Report uncovered code points once per family and include the face's
    // question mark in the subset when available.
    private static int[] AddQuestionMarkForUncoveredCodepoints(IGrouping<FontRequest, TextFontUse> group, OpenTypeFont font, PresentationFontResolver fontResolver, Action<OoxPdfDiagnostic>? diagnosticSink, CancellationToken cancellationToken)
    {
        int[] codepoints = group.SelectMany(use => use.CodePoints).ToArray();
        List<int>? missing = null;
        foreach (int codePoint in codepoints)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!PdfFallbackFont.IsNonRenderedControl(codePoint) && font.MapCodePoint(codePoint) == 0)
            {
                missing ??= new List<int>();
                if (!missing.Contains(codePoint))
                {
                    missing.Add(codePoint);
                }
            }
        }

        if (missing is null)
        {
            return codepoints;
        }

        ReportMissingGlyphSubstitution(group.Key.FamilyName, missing, fontResolver, diagnosticSink);

        if (font.MapCodePoint(0x3F) == 0)
        {
            return codepoints;
        }

        var withQuestionMark = new int[codepoints.Length + 1];
        Array.Copy(codepoints, withQuestionMark, codepoints.Length);
        withQuestionMark[codepoints.Length] = 0x3F;
        return withQuestionMark;
    }

    private static void ReportMissingGlyphSubstitution(string familyName, List<int> missing, PresentationFontResolver fontResolver, Action<OoxPdfDiagnostic>? diagnosticSink)
    {
        if (diagnosticSink is not null && fontResolver.ReportedMissingFontDiagnostics.Add("glyph:" + familyName))
        {
            missing.Sort();
            diagnosticSink(FontDiagnostics.MissingGlyphs(familyName, missing));
        }
    }

    // RV01: emission splits spans by glyph typeface, so families that only appear on
    // split runs need coverage when preparation skipped them: unresolvable families
    // take the diagnosed built-in fallback, while resolvable families gain embedded
    // subsets so their glyphs do not vanish at the emission lookup.
    private static async ValueTask AddSplitFallbackFacesAsync(
        Dictionary<FontRequest, RenderedFont> fonts,
        IEnumerable<PptxPositionedTextSpan> spans,
        PresentationFontResolver fontResolver,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken,
        List<PdfFontResource> resources,
        string resourcePrefix)
    {
        var embeddableUses = new List<TextFontUse>();
        foreach (PptxPositionedTextSpan span in spans)
        {
            cancellationToken.ThrowIfCancellationRequested();
            TextRun run = span.Run;
            IReadOnlyList<PptxTextGlyphLayout> glyphs = span.GlyphSpan.Glyphs;
            foreach (var (typeface, start, count) in GlyphTypefaceRanges(glyphs, run.FontFamily))
            {
                cancellationToken.ThrowIfCancellationRequested();
                var key = new FontRequest(PptxFontFallbackRules.ResolveDefaultLatinTypeface(typeface), run.Bold, run.Italic);
                if (fonts.ContainsKey(key))
                {
                    continue;
                }

                IEnumerable<int> codePoints = Enumerable.Range(start, count).Select(index => glyphs[index].CodePoint);
                bool hasRenderable = count == 0
                    ? run.Text.EnumerateRunes().Any(rune => !PdfFallbackFont.IsNonRenderedControl(rune))
                    : codePoints.Any(codePoint => !PdfFallbackFont.IsNonRenderedControl(codePoint));
                if (!hasRenderable)
                {
                    continue;
                }

                (FontFaceResolution Resolution, OpenTypeFont Font)? resolved = await fontResolver.ResolvePresentationOpenTypeFontAsync(key, cancellationToken).ConfigureAwait(false);
                if (resolved is not null && resolved.Value.Font.HasTrueTypeOutlines)
                {
                    embeddableUses.Add(new TextFontUse(key.FamilyName, key.Bold, key.Italic, codePoints.ToArray()));
                    continue;
                }

                PdfFallbackFont face = PdfFallbackFont.ForStyle(key.Bold, key.Italic);
                string fallbackName = PdfFallbackFont.ResourceNameFor(key.Bold, key.Italic);
                var fallbackResolution = new FontFaceResolution(key.FamilyName, face.FaceName, new FontStyleKey(key.Bold, key.Italic), new MemoryFontProgramSource("fallback:" + face.FaceName, ReadOnlyMemory<byte>.Empty), IsFallback: true);
                fonts[key] = new RenderedFont(fallbackName, null, fallbackResolution, false, false, new PdfFallbackFontResource(fallbackName, face));
                ReportMissingFontFallback(key.FamilyName, fontResolver, diagnosticSink);
            }
        }

        if (embeddableUses.Count != 0)
        {
            RenderedFonts embeddedSplitFonts = await CreateRenderedFontsAsync(embeddableUses, fontResolver, resourcePrefix, cancellationToken, diagnosticSink, resources, includeFallbackFaces: true).ConfigureAwait(false);
            foreach (KeyValuePair<FontRequest, RenderedFont> entry in embeddedSplitFonts.Fonts)
            {
                fonts[entry.Key] = entry.Value;
            }

            resources.AddRange(embeddedSplitFonts.Resources);
        }
    }

    // CFF/OpenType-CFF fonts have valid metrics but no TrueType outlines, so the
    // PDF subsetter cannot embed them. Rewrite affected uses to the fallback faces
    // the measurement estimator resolves for the same code points, so measured and
    // emitted glyphs use the same face (F03); report each substituted group once.
    private static async ValueTask<IReadOnlyList<TextFontUse>> SubstituteUnembeddableFontUsesAsync(
        IReadOnlyList<TextFontUse> uses,
        PresentationFontResolver fontResolver,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken)
    {
        var groupFonts = new Dictionary<FontRequest, OpenTypeFont?>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily);
        bool needsSubstitution = false;
        foreach (IGrouping<FontRequest, TextFontUse> group in uses.GroupBy(use => new FontRequest(use.FamilyName, use.Bold, use.Italic), FontRequestKeyComparer.OrdinalIgnoreCaseFamily))
        {
            cancellationToken.ThrowIfCancellationRequested();
            TextFontUse first = group.First();
            OpenTypeFont? font = (await fontResolver.ResolvePresentationOpenTypeFontAsync(new FontRequest(first.FamilyName, first.Bold, first.Italic), cancellationToken).ConfigureAwait(false))?.Font;
            groupFonts[group.Key] = font;
            if (font is not null && !font.HasTrueTypeOutlines)
            {
                needsSubstitution = true;
            }
        }

        if (!needsSubstitution)
        {
            return uses;
        }

        var estimator = new TextAdvanceEstimator(fontResolver, cancellationToken);
        var reported = new HashSet<FontRequest>(FontRequestKeyComparer.OrdinalIgnoreCaseFamily);
        var substituted = new List<TextFontUse>(uses.Count);
        foreach (TextFontUse use in uses)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (groupFonts[new FontRequest(use.FamilyName, use.Bold, use.Italic)] is not { } font || font.HasTrueTypeOutlines)
            {
                substituted.Add(use);
                continue;
            }
            var resolvedCodepoints = new (int CodePoint, string? Typeface)[use.CodePoints.Count];
            for (int index = 0; index < use.CodePoints.Count; index++)
            {
                int codePoint = use.CodePoints[index];
                ResolvedGlyphFont? glyph = await estimator.ResolveGlyphFontAsync(use.FamilyName, use.Bold, use.Italic, codePoint).ConfigureAwait(false);
                resolvedCodepoints[index] = (codePoint, glyph?.Typeface);
            }
            List<int>? droppedCodepoints = null;
            foreach ((int CodePoint, string? Typeface) resolved in resolvedCodepoints)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!string.IsNullOrEmpty(resolved.Typeface) || PdfFallbackFont.IsNonRenderedControl(resolved.CodePoint))
                {
                    continue;
                }

                droppedCodepoints ??= new List<int>();
                if (!droppedCodepoints.Contains(resolved.CodePoint))
                {
                    droppedCodepoints.Add(resolved.CodePoint);
                }
            }

            foreach (IGrouping<string, (int CodePoint, string? Typeface)> split in resolvedCodepoints
                         .Where(resolved => !string.IsNullOrEmpty(resolved.Typeface))
                         .GroupBy(resolved => resolved.Typeface!, StringComparer.OrdinalIgnoreCase))
            {
                cancellationToken.ThrowIfCancellationRequested();
                substituted.Add(new TextFontUse(split.Key, use.Bold, use.Italic, split.Select(resolved => resolved.CodePoint).ToArray()));
            }

            if (droppedCodepoints is not null)
            {
                // RV01 residual: runes no usable face covers are named with the
                // substitution diagnostic instead of vanishing from preparation.
                ReportMissingGlyphSubstitution(use.FamilyName, droppedCodepoints, fontResolver, diagnosticSink);
            }

            if (reported.Add(new FontRequest(use.FamilyName, use.Bold, use.Italic)))
            {
                diagnosticSink?.Invoke(new OoxPdfDiagnostic(
                    "FONT_UNSUPPORTED_OUTLINES",
                    OoxPdfSeverity.Warning,
                    "Font '" + use.FamilyName + "' has no embeddable TrueType outlines (CFF/OpenType-CFF); affected runs were substituted with fallback typefaces.",
                    PartName: null,
                    SlideIndex: null,
                    PageIndex: null,
                    Feature: use.FamilyName,
                    Fallback: "Per-glyph fallback typeface"));
            }
        }

        return substituted;
    }

    private static bool DrawTextRunsWithFonts(IReadOnlyList<TextRun> textRuns, PdfGraphicsBuilder graphics,
        IReadOnlyDictionary<FontRequest, RenderedFont> fonts, CancellationToken cancellationToken, bool checkVerticalClip)
    {
        DrawHighlightRunsWithFonts();
        textRuns = CoalesceAdjacentTextRuns(textRuns, highlightsOnly: false);
        textRuns = CoalesceUnderlineRuns(textRuns);
        bool clipped = false;
        foreach (TextRun run in textRuns)
        {
            if (fonts.TryGetValue(FontRequestForRun(run), out RenderedFont rendered))
            {
                if (rendered.FallbackFace is { } fallback)
                {
                    DrawFallbackWrappedText(graphics, fallback, run, cancellationToken);
                }
                else if (rendered.Font is { } embedded)
                {
                    graphics.SaveState();
                    PrepareTextPaint(graphics, run);
                    var glyphRun = BuildTextGlyphRun(rendered.ResourceName, embedded, run,
                        rendered.SyntheticBold, rendered.SyntheticItalic);
                    DrawEmbeddedGlyphs(graphics, glyphRun);
                    graphics.RestoreState();
                    if (checkVerticalClip && !clipped && glyphRun is not null)
                        clipped = HasVerticallyClippedGlyphs(glyphRun, cancellationToken);
                }
            }
        }
        return clipped;

        void DrawHighlightRunsWithFonts()
        {
            foreach (TextRun run in CoalesceAdjacentTextRuns(textRuns, highlightsOnly: true))
            {
                if (run.HighlightPaint is not { } highlight || !fonts.TryGetValue(FontRequestForRun(run), out RenderedFont rendered))
                {
                    continue;
                }

                double baselineY = run.Y + run.BaselineOffset;
                // RV01: fallback highlights use the measured run width with diagnosed
                // constants instead of vanishing.
                if (rendered.FallbackFace is not null)
                {
                    FillFallbackHighlight(graphics, run, highlight, baselineY, run.Width);
                }
                else if (rendered.Font is { } highlightEmbedded)
                {
                    double lineWidth = MeasureRenderedText(highlightEmbedded, run.Text, run.FontSize, run.CharacterSpacing, run.KerningEnabled);
                    DrawHighlightRectangle(graphics, highlightEmbedded, run, highlight, baselineY, lineWidth);
                }
            }
        }
    }

    private static bool HasVerticallyClippedGlyphs(TextGlyphRun glyphRun, CancellationToken cancellationToken,
        (double Width, double Height)? slide = null)
    {
        TextRun run = glyphRun.Source;
        if ((run.Alpha <= 0d && run.Outline is not { Alpha: > 0d }) || run.GlyphRotationQuarterTurns != 0) return false;

        // A rotated title clips in physical coordinates. Otherwise the clip and
        // glyph ink share the run's local coordinates, including unrotated flips.
        var (_, b, _, d, _, f) = TextClipUsesPhysicalCoordinates(run) ? TextTransformMatrix(run) : (1d, 0d, 0d, 1d, 0d, 0d);
        var font = glyphRun.Font.Font;
        double scale = glyphRun.PdfFontSize / font.UnitsPerEm;
        double shear = glyphRun.SyntheticItalic ? PdfGraphicsBuilder.SyntheticItalicShear : 0d;
        double xScale = b * scale;
        double yScale = (d + b * shear) * scale;
        double tolerance = PptxTextMetricRules.CoordinateTolerance;
        double bottom = run.ClipY - tolerance;
        double top = run.ClipY + run.ClipHeight + tolerance;
        double left = double.NegativeInfinity;
        double right = double.PositiveInfinity;
        if (slide is { } viewport)
        {
            // Report the physical slide edge for untransformed shape text.
            // An earlier shape clip can own either edge instead.
            if (HasTextTransform(run) || run.ClipHeight <= 0d) return false;
            bottom = run.ClipY <= tolerance ? -tolerance : double.NegativeInfinity;
            top = run.ClipY + run.ClipHeight >= viewport.Height - tolerance ? viewport.Height + tolerance : double.PositiveInfinity;
            left = Math.Max(0d, run.ClipX);
            right = Math.Min(viewport.Width, run.ClipX + run.ClipWidth);
            if (right <= left || (glyphRun.BaselineY + font.Bounds.YMin * scale >= bottom &&
                glyphRun.BaselineY + font.Bounds.YMax * scale <= top)) return false;
        }
        double cursor = glyphRun.X;
        foreach (TextGlyphAtom glyph in glyphRun.Glyphs)
        {
            cancellationToken.ThrowIfCancellationRequested();
            cursor += glyph.AdjustmentBefore;
            if (font.TryGetGlyphBounds(glyph.GlyphId, out var bounds) && bounds.YMin < bounds.YMax)
            {
                double baseline = b * cursor + d * glyphRun.BaselineY + f;
                double x0 = bounds.XMin * xScale, x1 = bounds.XMax * xScale;
                double y0 = bounds.YMin * yScale, y1 = bounds.YMax * yScale;
                if (baseline + Math.Min(x0, x1) + Math.Min(y0, y1) < bottom ||
                    baseline + Math.Max(x0, x1) + Math.Max(y0, y1) > top)
                {
                    double shear0 = bounds.YMin * shear;
                    double shear1 = bounds.YMax * shear;
                    if (slide is null || (cursor + (bounds.XMin + Math.Min(shear0, shear1)) * scale < right &&
                        cursor + (bounds.XMax + Math.Max(shear0, shear1)) * scale > left)) return true;
                }
            }
            cursor += glyph.Advance;
        }
        return false;
    }

    private static bool DrawTextSpansWithFonts(IReadOnlyList<PptxPositionedTextSpan> textSpans, PdfGraphicsBuilder graphics,
        IReadOnlyDictionary<FontRequest, RenderedFont> fonts, PptxTextHyperlinkScope? hyperlinkScope,
        CancellationToken cancellationToken, (double Width, double Height)? slideClip = null)
    {
        DrawHighlightSpansWithFonts();
        textSpans = SplitLeadingSpacesAtHighlightBoundaries(textSpans);
        textSpans = CoalesceAdjacentTextSpans(textSpans, compareHighlight: true);
        textSpans = CoalesceUnderlineSpans(textSpans);
        textSpans = ApplyOfficePdfCharacterSpacing(textSpans);
        bool clipped = false;
        foreach (PptxPositionedTextSpan span in textSpans)
        {
            foreach (PptxPositionedTextSpan emissionSpan in SplitSpanByGlyphTypeface(span))
            {
                TextRun run = emissionSpan.Run;
                if (fonts.TryGetValue(FontRequestForRun(run), out RenderedFont rendered))
                {
                    if (rendered.FallbackFace is { } fallback)
                    {
                        DrawFallbackWrappedText(graphics, fallback, run, cancellationToken);
                        hyperlinkScope?.CollectEmissionSpan(emissionSpan, null);
                    }
                    else if (rendered.Font is { } embedded)
                    {
                        graphics.SaveState();
                        PrepareTextPaint(graphics, run);
                        var glyphRun = BuildTextGlyphRun(rendered.ResourceName, embedded, emissionSpan,
                            rendered.SyntheticBold, rendered.SyntheticItalic);
                        DrawEmbeddedGlyphs(graphics, glyphRun);
                        graphics.RestoreState();
                        if (!clipped && slideClip is not null && glyphRun is not null)
                            clipped = HasVerticallyClippedGlyphs(glyphRun, cancellationToken, slideClip);
                        hyperlinkScope?.CollectEmissionSpan(emissionSpan, embedded);
                    }
                }
            }
        }
        return clipped;

        void DrawHighlightSpansWithFonts()
        {
            foreach (PptxPositionedTextSpan span in CoalesceHighlightSpans())
            {
                TextRun run = span.Run;
                if (run.HighlightPaint is not { } highlight || !fonts.TryGetValue(FontRequestForRun(run), out RenderedFont rendered))
                {
                    continue;
                }

                double baselineY = span.LineBox?.BaselineY ?? run.Y + run.BaselineOffset;
                // Fallback highlights use the positioned advance and fallback font metrics.
                if (rendered.FallbackFace is not null)
                {
                    FillFallbackHighlight(graphics, run, highlight, baselineY, span.GlyphSpan.NaturalWidth);
                }
                else if (rendered.Font is { } highlightEmbedded)
                {
                    DrawHighlightRectangle(graphics, highlightEmbedded, run, highlight, baselineY, span.GlyphSpan.NaturalWidth);
                }
            }

            IReadOnlyList<PptxPositionedTextSpan> CoalesceHighlightSpans()
            {
                var coalesced = new List<PptxPositionedTextSpan>();
                foreach (PptxPositionedTextSpan span in textSpans)
                {
                    TextRun run = span.Run;
                    if (run.Text.Length == 0 || run.HighlightPaint is null)
                    {
                        continue;
                    }

                    if (coalesced.Count != 0 && CanCoalesceTextRun(coalesced[^1].Run, run, true, true))
                    {
                        PptxPositionedTextSpan previous = coalesced[^1];
                        double width = run.X + run.Width - previous.Run.X;
                        coalesced[^1] = MergePositionedSpans(previous, span, width, keepAtoms: false);
                    }
                    else
                    {
                        coalesced.Add(span);
                    }
                }

                return coalesced;
            }
        }
    }

    private static void DrawEmbeddedGlyphs(PdfGraphicsBuilder graphics, TextGlyphRun? glyphRun)
    {
        if (glyphRun is null)
        {
            return;
        }

        TextRun run = glyphRun.Source;
        bool alphaApplied = BeginTextAlpha(graphics, run);
        DrawGlyphText(graphics, glyphRun);

        if (run.Underline)
        {
            graphics.SetFillRgb(run.Color.Red, run.Color.Green, run.Color.Blue);
            if (TryGetUnderlineRectangle(glyphRun.Font, glyphRun, out TextDecorationRectangle underline))
            {
                FillTextDecorationRectangleEvenOdd(graphics, underline);
            }
        }

        if (run.Strike)
        {
            graphics.SetFillRgb(run.Color.Red, run.Color.Green, run.Color.Blue);
            if (TryGetStrikeRectangle(glyphRun.Font, glyphRun, out TextDecorationRectangle strike))
            {
                FillTextDecorationRectangleEvenOdd(graphics, strike);
            }
        }

        if (alphaApplied)
        {
            graphics.RestoreState();
        }
    }

    private static void DrawFallbackWrappedText(PdfGraphicsBuilder graphics, PdfFallbackFontResource fallback, TextRun run,
        CancellationToken cancellationToken)
    {
        graphics.SaveState();
        PrepareTextPaint(graphics, run);
        double baselineY = run.Y + run.BaselineOffset;
        if (run.Text.Length != 0 && BaselineIntersectsClip(run, baselineY))
        {
            bool alphaApplied = BeginTextAlpha(graphics, run);
            double pdfFontSize = OfficePdfTextEmissionProfile.FontSize(run.FontSize);
            var glyphs = fallback.Font.PositionGlyphs(run.Text, run.X, baselineY, run.FontSize,
                run.CharacterSpacing, run.Width, cancellationToken);
            graphics.DrawFallbackText(fallback.ResourceName, pdfFontSize, run.Color.Red, run.Color.Green, run.Color.Blue,
                glyphs, cancellationToken);
            if (run.Underline || run.Strike)
            {
                graphics.SetFillRgb(run.Color.Red, run.Color.Green, run.Color.Blue);
                FillFallbackTextDecoration(graphics, run.X, baselineY, run.Width, pdfFontSize, run.Underline, run.Strike);
            }

            if (alphaApplied)
            {
                graphics.RestoreState();
            }
        }

        graphics.RestoreState();
    }

    private static bool BeginTextAlpha(PdfGraphicsBuilder graphics, TextRun run)
    {
        bool needsTextAlpha = run.Alpha < 1d - PptxTextMetricRules.TextStateTolerance ||
            (run.Outline is { } outline && outline.Alpha < 1d - PptxTextMetricRules.TextStateTolerance);
        if (needsTextAlpha)
        {
            graphics.SaveState();
            graphics.SetAlpha(run.Alpha, run.Outline?.Alpha ?? 1d);
        }

        return needsTextAlpha;
    }

    private static FontRequest FontRequestForRun(TextRun run)
    {
        return new FontRequest(PptxFontFallbackRules.ResolveDefaultLatinTypeface(run.FontFamily), run.Bold, run.Italic);
    }

    // RV01: mirrors the atom substitution so hex encoding sees the same runes.
    private static string SubstituteUncoveredRunes(PdfEmbeddedFont embedded, string text)
    {
        bool clean = true;
        foreach (Rune rune in text.EnumerateRunes())
        {
            if (!PdfFallbackFont.IsNonRenderedControl(rune) && embedded.Font.MapCodePoint(rune.Value) == 0 && embedded.Font.MapCodePoint(0x3F) != 0)
            {
                clean = false;
                break;
            }
        }

        if (clean)
        {
            return text;
        }

        var builder = new StringBuilder(text.Length);
        foreach (Rune rune in text.EnumerateRunes())
        {
            builder.Append(!PdfFallbackFont.IsNonRenderedControl(rune) && embedded.Font.MapCodePoint(rune.Value) == 0 ? "?" : rune.ToString());
        }

        return builder.ToString();
    }

    private static TextGlyphRun? BuildTextGlyphRun(string resourceName, PdfEmbeddedFont embedded, TextRun run, bool syntheticBold, bool syntheticItalic)
    {
        string emissionText = SubstituteUncoveredRunes(embedded, run.Text);
        string glyphHex = embedded.EncodeGlyphHex(emissionText);
        double baselineY = run.Y + run.BaselineOffset;
        if (glyphHex.Length == 0 || !BaselineIntersectsClip(run, baselineY))
        {
            return null;
        }

        IReadOnlyList<TextGlyphAtom> glyphs = BuildTextGlyphAtoms();
        // RV01: substituted markers take zero advance at emission, so alignment
        // measures the emitted atoms instead of the unmapped advances.
        double lineWidth = string.Equals(emissionText, run.Text, StringComparison.Ordinal)
            ? MeasureRenderedText(embedded, run.Text, run.FontSize, run.CharacterSpacing, run.KerningEnabled)
            : glyphs.Sum(atom => atom.Advance + atom.AdjustmentBefore);
        double x = run.Alignment switch
        {
            TextAlignment.Center => run.X + Math.Max(0, run.Width - lineWidth) / 2d,
            TextAlignment.Right => run.X + Math.Max(0, run.Width - lineWidth),
            _ => run.X
        };
        double pdfFontSize = OfficePdfTextEmissionProfile.FontSize(run.FontSize);
        double pdfCharacterSpacing = run.CharacterSpacing;
        string? positioningArray = EncodeGlyphPositioningArray(embedded, glyphs, run.FontSize, pdfFontSize, pdfCharacterSpacing);
        return new TextGlyphRun(run, resourceName, embedded, glyphHex, positioningArray, glyphs, x, baselineY, lineWidth, pdfFontSize, pdfCharacterSpacing, syntheticBold, syntheticItalic);

        IReadOnlyList<TextGlyphAtom> BuildTextGlyphAtoms()
        {
            var atoms = new List<TextGlyphAtom>();
            ushort previousGlyph = 0;
            foreach (Rune rune in run.Text.EnumerateRunes())
            {
                // Use an available question mark with zero advance and no
                // kerning, matching the layout of the uncovered character.
                ushort glyph = embedded.Font.MapCodePoint(rune.Value);
                bool substituted = false;
                if (glyph == 0 && !PdfFallbackFont.IsNonRenderedControl(rune))
                {
                    glyph = embedded.Font.MapCodePoint(0x3F);
                    substituted = glyph != 0;
                }

                if (glyph == 0)
                {
                    continue;
                }

                double adjustmentBefore = 0d;
                if (atoms.Count > 0)
                {
                    adjustmentBefore += run.CharacterSpacing;
                    if (!substituted && run.KerningEnabled && previousGlyph != 0)
                    {
                        adjustmentBefore += embedded.Font.GetKerning(previousGlyph, glyph) * run.FontSize / embedded.Font.UnitsPerEm;
                    }
                }

                double advance = substituted ? 0d : embedded.Font.GetAdvanceWidth(glyph) * run.FontSize / embedded.Font.UnitsPerEm;
                atoms.Add(new TextGlyphAtom(substituted ? 0x3F : rune.Value, run.FontFamily, PptxGlyphTypefaceResolutionSource.Primary, glyph, advance, adjustmentBefore));
                previousGlyph = substituted ? (ushort)0 : glyph;
            }

            return atoms;
        }
    }

    private static TextGlyphRun? BuildTextGlyphRun(string resourceName, PdfEmbeddedFont embedded, PptxPositionedTextSpan span, bool syntheticBold, bool syntheticItalic)
    {
        TextRun run = span.Run;
        string glyphHex = EncodeGlyphHex(embedded, span.GlyphSpan);
        double baselineY = run.Y + run.BaselineOffset;
        if (glyphHex.Length == 0 || !BaselineIntersectsClip(run, baselineY))
        {
            return null;
        }

        double lineWidth = span.GlyphSpan.NaturalWidth;
        double x = run.Alignment switch
        {
            TextAlignment.Center => run.X + Math.Max(0, run.Width - lineWidth) / 2d,
            TextAlignment.Right => run.X + Math.Max(0, run.Width - lineWidth),
            _ => run.X
        };
        double pdfFontSize = OfficePdfTextEmissionProfile.FontSize(run.FontSize);
        double pdfCharacterSpacing = span.PdfCharacterSpacingOverride
            ?? span.GlyphSpan.CharacterSpacing;
        string? positioningArray = EncodeGlyphPositioningArray(embedded, span.GlyphSpan, pdfFontSize, pdfCharacterSpacing);
        IReadOnlyList<TextGlyphAtom> glyphs = span.GlyphSpan.Glyphs
            .Select(glyph => new TextGlyphAtom(glyph.CodePoint, glyph.Typeface, glyph.TypefaceResolutionSource, glyph.GlyphId, glyph.Advance, glyph.AdjustmentBefore))
            .ToArray();
        return new TextGlyphRun(run, resourceName, embedded, glyphHex, positioningArray, glyphs, x, baselineY, lineWidth, pdfFontSize, pdfCharacterSpacing, syntheticBold, syntheticItalic);


    }

    // RV01 residual: estimator-unresolvable runes render the prepared question mark
    // instead of vanishing (diagnosed at preparation). Resolved through the same
    // ToUnicode-backed map the extractor reads.
    private static bool TryGetMarkerQuestionCid(PdfEmbeddedFont embedded, PptxTextGlyphLayout glyph, out ushort cid)
    {
        cid = 0;
        if (glyph.GlyphId != 0 || glyph.TypefaceResolutionSource != PptxGlyphTypefaceResolutionSource.Unresolved)
        {
            return false;
        }

        foreach (KeyValuePair<ushort, int> unicodeEntry in embedded.UnicodeByCid)
        {
            if (unicodeEntry.Value == 0x3F && unicodeEntry.Key != 0)
            {
                cid = unicodeEntry.Key;
                return true;
            }
        }

        return false;
    }

    private static string EncodeGlyphHex(PdfEmbeddedFont embedded, PptxTextGlyphSpanLayout span)
    {
        var builder = new StringBuilder(span.Glyphs.Count * 4);
        foreach (PptxTextGlyphLayout glyph in span.Glyphs)
        {
            if (TryGetMarkerQuestionCid(embedded, glyph, out ushort markerCid))
            {
                builder.Append(markerCid.ToString("X4", CultureInfo.InvariantCulture));
                continue;
            }

            if (embedded.TryGetEncodedCid(glyph.GlyphId, glyph.CodePoint, out ushort cid))
            {
                builder.Append(cid.ToString("X4", CultureInfo.InvariantCulture));
            }
        }

        return builder.ToString();
    }

    private static string? EncodeGlyphPositioningArray(PdfEmbeddedFont embedded, PptxTextGlyphSpanLayout span, double pdfFontSize, double pdfCharacterSpacing)
    {
        if (span.Glyphs.Count == 0)
        {
            return null;
        }

        var builder = new StringBuilder("[");
        for (int i = 0; i < span.Glyphs.Count; i++)
        {
            PptxTextGlyphLayout glyph = span.Glyphs[i];
            if (TryGetMarkerQuestionCid(embedded, glyph, out ushort markerCid))
            {
                builder.Append('<').Append(markerCid.ToString("X4", CultureInfo.InvariantCulture)).Append('>');
                continue;
            }

            if (i > 0)
            {
                PptxTextGlyphLayout previousGlyph = span.Glyphs[i - 1];
                AppendPositioningAdjustment(builder, glyph.AdjustmentBefore - pdfCharacterSpacing,
                    previousGlyph.Advance, span.FontSize, pdfFontSize);
            }

            if (embedded.TryGetEncodedCid(glyph.GlyphId, glyph.CodePoint, out ushort cid))
            {
                builder.Append('<').Append(cid.ToString("X4", CultureInfo.InvariantCulture)).Append('>');
            }
        }

        builder.Append(']');
        return builder.ToString();
    }

    private static string? EncodeGlyphPositioningArray(PdfEmbeddedFont embedded, IReadOnlyList<TextGlyphAtom> glyphs, double layoutFontSize, double pdfFontSize, double characterSpacing)
    {
        if (glyphs.Count == 0)
        {
            return null;
        }

        var builder = new StringBuilder("[");
        for (int i = 0; i < glyphs.Count; i++)
        {
            TextGlyphAtom glyph = glyphs[i];
            if (i > 0)
            {
                TextGlyphAtom previousGlyph = glyphs[i - 1];
                AppendPositioningAdjustment(builder, glyph.AdjustmentBefore - characterSpacing,
                    previousGlyph.Advance, layoutFontSize, pdfFontSize);
            }

            if (embedded.TryGetEncodedCid(glyph.GlyphId, glyph.CodePoint, out ushort cid))
            {
                builder.Append('<').Append(cid.ToString("X4", CultureInfo.InvariantCulture)).Append('>');
            }
        }

        builder.Append(']');
        return builder.ToString();
    }

    private static void AppendPositioningAdjustment(StringBuilder builder, double layoutAdjustmentBefore,
        double previousLayoutAdvance, double layoutFontSize, double pdfFontSize)
    {
        double adjustmentBefore = PdfTextAdjustmentBefore(layoutAdjustmentBefore, previousLayoutAdvance, layoutFontSize, pdfFontSize);
        double adjustment = pdfFontSize <= 0d ? 0d : -adjustmentBefore * 1000d / pdfFontSize;
        if (Math.Abs(adjustment) > PptxTextMetricRules.TextStateTolerance)
        {
            builder.Append(' ').Append(adjustment.ToString("0.###", CultureInfo.InvariantCulture)).Append(' ');
        }
    }

    private static double PdfTextAdjustmentBefore(double layoutAdjustmentBefore, double previousLayoutAdvance, double layoutFontSize, double pdfFontSize)
    {
        if (layoutFontSize <= 0d || pdfFontSize <= 0d)
        {
            return layoutAdjustmentBefore;
        }

        double previousPdfAdvance = previousLayoutAdvance * pdfFontSize / layoutFontSize;
        return layoutAdjustmentBefore + previousLayoutAdvance - previousPdfAdvance;
    }

    private static void DrawGlyphText(PdfGraphicsBuilder graphics, TextGlyphRun glyphRun)
    {
        if (ShouldDrawGlyphOutlinePath(glyphRun))
        {
            DrawGlyphOutlinePath();
            return;
        }

        TextRun run = glyphRun.Source;
        int renderingMode = TextRenderingMode(glyphRun);
        RgbColor strokeColor = renderingMode == 0 ? default : run.Outline?.Color ?? run.Color;
        double strokeWidth = renderingMode == 0 ? 0d
            : run.Outline?.Width ?? PptxTextMetricRules.SyntheticBoldStrokeWidth(run.FontSize);
        graphics.DrawGlyphText(
            glyphRun.ResourceName,
            glyphRun.PdfFontSize,
            glyphRun.X,
            glyphRun.BaselineY,
            run.Color.Red,
            run.Color.Green,
            run.Color.Blue,
            glyphRun.PositioningArray ?? glyphRun.GlyphHex,
            glyphRun.SyntheticItalic,
            characterSpacing: glyphRun.PdfCharacterSpacing,
            textRenderingMode: renderingMode,
            strokeRed: strokeColor.Red,
            strokeGreen: strokeColor.Green,
            strokeBlue: strokeColor.Blue,
            strokeWidth: strokeWidth,
            textRotationQuarterTurns: run.GlyphRotationQuarterTurns,
            isPositioned: glyphRun.PositioningArray is not null);

        void DrawGlyphOutlinePath()
        {
            TextRun outlineRun = glyphRun.Source;
            graphics.SetFillRgb(outlineRun.Color.Red, outlineRun.Color.Green, outlineRun.Color.Blue);
            double shear = glyphRun.SyntheticItalic ? PdfGraphicsBuilder.SyntheticItalicShear : 0d;

            double cursorX = glyphRun.X;
            bool hasPath = false;
            for (int i = 0; i < glyphRun.Glyphs.Count; i++)
            {
                TextGlyphAtom glyph = glyphRun.Glyphs[i];
                if (i > 0)
                {
                    cursorX += glyph.AdjustmentBefore;
                }

                if (PdfGlyphOutlinePath.TryAppendGlyphPath(
                    graphics,
                    glyphRun.Font.Font,
                    glyph.GlyphId,
                    cursorX,
                    glyphRun.BaselineY,
                    glyphRun.PdfFontSize,
                    shear))
                {
                    hasPath = true;
                }

                cursorX += glyph.Advance;
            }

            if (hasPath)
            {
                graphics.FillCurrentPath();
            }
        }
    }

    private static bool ShouldDrawGlyphOutlinePath(TextGlyphRun glyphRun)
    {
        TextRun run = glyphRun.Source;
        if (run.Alpha >= 1d - PptxTextMetricRules.TextStateTolerance ||
            run.Outline is not null ||
            glyphRun.Glyphs.Count == 0)
        {
            return false;
        }

        bool hasDrawableGlyph = false;
        foreach (TextGlyphAtom glyph in glyphRun.Glyphs)
        {
            if (!glyphRun.Font.Font.TryReadGlyphOutline(glyph.GlyphId, out var outline) ||
                outline.Contours.Count == 0)
            {
                if (IsAdvanceOnlyGlyph(glyph))
                {
                    continue;
                }

                return false;
            }

            hasDrawableGlyph = true;
        }

        return hasDrawableGlyph;

        bool IsAdvanceOnlyGlyph(TextGlyphAtom glyph)
        {
            return Rune.IsWhiteSpace(new Rune(glyph.CodePoint));
        }
    }

    private static int TextRenderingMode(TextGlyphRun glyphRun)
    {
        TextRun run = glyphRun.Source;
        if (run.Outline is null)
        {
            return glyphRun.SyntheticBold ? 2 : 0;
        }

        return run.Alpha <= PptxTextMetricRules.TextStateTolerance ? 1 : 2;
    }

    private static double MeasureRenderedText(PdfEmbeddedFont embedded, string text, double fontSize, double characterSpacing, bool kerningEnabled)
    {
        double width = embedded.MeasureTextPoints(text, fontSize, kerningEnabled);
        int runeCount = text.EnumerateRunes().Count();
        return Math.Max(0d, width + Math.Max(0, runeCount - 1) * characterSpacing);
    }
}
