using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using System.Text;

namespace Lokad.OoxPdf.Docx;

internal enum DocxTypefaceResolutionSource
{
    Primary,
    FontTableAlternate,
    Theme,
    ResolverFallback
}

internal sealed record DocxResolvedRunTypeface(
    DocxTextRun Run,
    IReadOnlyList<string> CandidateFamilies,
    string? RequestedFamily,
    string? ResolvedFamily,
    DocxTypefaceResolutionSource Source,
    FontFaceResolution? Resolution);

internal sealed record DocxFontPlan(IReadOnlyList<DocxResolvedRunTypeface> Runs, string SectionNumberGlyphs = "")
{
    public static DocxFontPlan Create(DocxDocument document, IFontResolver fontResolver, CancellationToken cancellationToken, bool includeReviewSources = false)
    {
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<DocxTextRun> runs = DocxBlockTraversal.EnumerateResourceParagraphs(document, cancellationToken)
            .SelectMany(paragraph => GetParagraphFontRuns(paragraph, includeReviewSources))
            // Body column-break marks consume a font-dependent pitch after the
            // frame turn, even though their empty text never emits glyphs.
            .Concat(document.BodyElements.OfType<DocxManualBreakElement>()
                .Where(element => element.Value?.Equals("column", StringComparison.OrdinalIgnoreCase) == true)
                .SelectMany(element => element.BreakParagraph is { } paragraph ? GetParagraphFontRuns(paragraph) : []))
            .Concat(document.BodyElements
                .OfType<DocxImplicitParagraphElement>()
                .Select(element => DocxImplicitParagraphElement.CreateParagraphMarkRun(element.MarkFontSizePoints)))
            .ToArray();

        var resolvedRuns = new DocxResolvedRunTypeface[runs.Count];
        DocxResolvedRunTypeface ResolveRunTypeface(DocxTextRun run, DocxFontCatalog fontCatalog)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxEffectiveRunProperties effective = run.EffectiveProperties;
            DocxTypefaceCandidates candidates = DocxFontResolver.ResolveTypeface(run, fontCatalog);
            IReadOnlyList<string> DistinctFamilies(params string?[] families)
            {
                return families
                    .OfType<string>()
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToArray();
            }
    
            IReadOnlyList<string> families = candidates.PreferTheme
                ? DistinctFamilies(candidates.Theme, candidates.Primary, candidates.Alternate)
                : DistinctFamilies(candidates.Primary, candidates.Alternate, candidates.Theme);
            if (families.Count == 0)
            {
                FontFaceResolution resolution = DocxFontFallbackRules.ResolveDefaultDocumentTypeface(fontResolver, effective.Bold, effective.Italic);
                return new DocxResolvedRunTypeface(
                    run,
                    families,
                    DocxFontFallbackRules.DefaultDocumentTypefaceRequest,
                    resolution.FamilyName,
                    DocxTypefaceResolutionSource.ResolverFallback,
                    resolution);
            }
    
            for (int i = 0; i < families.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                string family = families[i];
                FontFaceResolution resolution = fontResolver.Resolve(new FontRequest(family, effective.Bold, effective.Italic));
                if (!resolution.IsFallback)
                {
                    DocxTypefaceResolutionSource SourceForCandidate(DocxTypefaceCandidates candidates, string family)
                    {
                        if (candidates.PreferTheme && EqualsCandidate(candidates.Theme, family))
                        {
                            return DocxTypefaceResolutionSource.Theme;
                        }
                        if (EqualsCandidate(candidates.Primary, family))
                        {
                            return DocxTypefaceResolutionSource.Primary;
                        }
                
                        if (EqualsCandidate(candidates.Alternate, family))
                        {
                            return DocxTypefaceResolutionSource.FontTableAlternate;
                        }
                
                        return DocxTypefaceResolutionSource.Theme;
                    }
    
                    return new DocxResolvedRunTypeface(run, families, family, resolution.FamilyName, SourceForCandidate(candidates, family), resolution);
                }
            }
    
            // A missing theme changes the ordering of exact candidates only.
            string requested = candidates.Primary ?? candidates.Alternate ?? families[0];
            FontFaceResolution fallback = fontResolver.Resolve(new FontRequest(requested, effective.Bold, effective.Italic));
            return new DocxResolvedRunTypeface(run, families, requested, fallback.FamilyName, DocxTypefaceResolutionSource.ResolverFallback, fallback);
        }

        bool needsSectionNumberGlyphs = false;
        for (int i = 0; i < runs.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var run = runs[i];
            needsSectionNumberGlyphs |= run.FieldKind == DocxFieldKind.Page && run.CounterFormat is null;
            resolvedRuns[i] = ResolveRunTypeface(run, document.FontCatalog);
        }

        string sectionNumberGlyphs = needsSectionNumberGlyphs
            ? ReadSectionNumberGlyphs(document, cancellationToken) : string.Empty;
        return new DocxFontPlan(resolvedRuns, sectionNumberGlyphs);
    }

    private static string ReadSectionNumberGlyphs(DocxDocument document, CancellationToken token)
    {
        var formats = new SortedSet<DocxCounterFormat> { document.PageSettings.PageNumberFormat };
        foreach (var element in document.BodyElements)
        {
            token.ThrowIfCancellationRequested();
            if (element is DocxSectionBreakElement section)
                formats.Add(section.PageSettings.PageNumberFormat);
        }

        return string.Concat(formats.Select(DocxFieldText.FormatGlyphs));
    }

    private static bool EqualsCandidate(string? candidate, string family)
    {
        return candidate is not null && candidate.Equals(family, StringComparison.OrdinalIgnoreCase);
    }

    private static IEnumerable<DocxTextRun> GetParagraphFontRuns(DocxParagraph paragraph, bool includeReviewSources = false)
    {
        HashSet<DocxTextRun>? pictureOwners = includeReviewSources && paragraph.Images.Any(image => image.SourceRunStyle is not null)
            ? new(ReferenceEqualityComparer.Instance) : null;
        foreach (DocxTextRun run in paragraph.Runs)
        {
            pictureOwners?.Add(run);
            yield return run;
        }

        // Glyphless picture rows still measure their paragraph-mark strut.
        // Its font participates in layout even when it paints no glyphs.
        if ((includeReviewSources || DocxPlainBodyFrame.IsPlainPictureOnlyParagraph(paragraph)) &&
            paragraph.ParagraphMarkRun is { } markRun)
        {
            yield return markRun;
        }

        if (pictureOwners is not null)
            foreach (var image in paragraph.Images)
                if (image.SourceRunStyle is { } imageStyle && pictureOwners.Add(imageStyle)) yield return imageStyle;

        if (paragraph.ListLabel is not null)
        {
            DocxTextRun? firstRun = paragraph.Runs.FirstOrDefault();
            var labelRun = DocxLayoutEngine.CreateListLabelRun(
                paragraph.ListLabel, firstRun,
                firstRun?.EffectiveProperties.FontSize ?? DocxDefaults.FontSizePoints);
            yield return labelRun;
            if (paragraph.ListLabel.NumberingChange is { } change)
                yield return DocxLayoutEngine.CreatePreviousListLabelRun(labelRun, change.PreviousText);
        }
    }

}

internal sealed class DocxFontPlanTextMeasurer : IDocxTextMeasurer, IDocxLineMetricsProvider, IDocxStaticTextMetricsProvider, IDocxTypographicMetricsProvider, IDocxHheaLineGapProvider, IDocxHheaDescenderProvider
{
    private readonly IReadOnlyList<DocxResolvedRunTypeface> runs;
    private readonly FontFaceResolution? fallbackResolution;
    private readonly CancellationToken cancellationToken;
    private readonly Dictionary<(string StableId, int FaceIndex), OpenTypeFont?> fonts;
    private readonly IFontResolver? fontResolver;
    private readonly bool resolveSourceAdvances;
    private readonly Dictionary<(string StableId, int FaceIndex, string? PrimaryFamily, bool Bold, bool Italic, bool EastAsian), IReadOnlyList<OpenTypeFont?>> candidateChains = new();
    private readonly Dictionary<DocxTextRun, DocxResolvedRunTypeface> runsByReference = new(ReferenceEqualityComparer.Instance);
    private readonly HashSet<DocxTextRun> eastAsianFallbackRuns = new(ReferenceEqualityComparer.Instance);

    private DocxFontPlanTextMeasurer(DocxFontPlan plan, FontFaceResolution? fallbackResolution, CancellationToken cancellationToken, IFontResolver? fontResolver = null, Dictionary<(string StableId, int FaceIndex), OpenTypeFont?>? sharedFonts = null, bool resolveSourceAdvances = false)
    {
        runs = plan.Runs;
        foreach (DocxResolvedRunTypeface resolved in plan.Runs)
        {
            runsByReference.TryAdd(resolved.Run, resolved);
        }
        this.fallbackResolution = fallbackResolution;
        this.cancellationToken = cancellationToken;
        this.fontResolver = fontResolver;
        this.resolveSourceAdvances = resolveSourceAdvances;
        fonts = sharedFonts ?? new();
    }

    // Acquisition is separate from synchronous fragment measurement. A complete
    // primary run avoids loading any fallback programs, as in resource preparation.
    public static async ValueTask<DocxFontPlanTextMeasurer> CreateAsync(DocxFontPlan plan,
        FontFaceResolution? fallbackResolution, CancellationToken cancellationToken,
        IFontResolver? fontResolver = null,
        Dictionary<(string StableId, int FaceIndex), OpenTypeFont?>? sharedFonts = null,
        bool resolveSourceAdvances = false)
    {
        var result = new DocxFontPlanTextMeasurer(plan, fallbackResolution, cancellationToken,
            fontResolver, sharedFonts, resolveSourceAdvances);
        foreach (var run in plan.Runs)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if ((run.Resolution ?? fallbackResolution) is not { } resolution) continue;
            OpenTypeFont? font = await result.PrepareFontAsync(resolution).ConfigureAwait(false);
            if (font is null) continue;
            string coverageText = DocxFieldText.FontCoverageText(run.Run, plan.SectionNumberGlyphs);
            if (!FontCoverageFallback.IsFullyCovered(coverageText, font, cancellationToken))
            {
                bool includeEastAsian = DocxFontFallbackRules.NeedsEastAsianFallback(coverageText, font, cancellationToken);
                if (includeEastAsian) result.eastAsianFallbackRuns.Add(run.Run);
                _ = await result.PrepareCandidateFontsAsync(run.Run, run, resolution, font, includeEastAsian).ConfigureAwait(false);
            }
        }
        if (fallbackResolution is not null)
            _ = await result.PrepareFontAsync(fallbackResolution).ConfigureAwait(false);
        return result;
    }

    internal bool TryMeasurePlainTextInkDescent(DocxTextSpan span, out double descent) =>
        TryMeasurePlainTextInkVerticalBounds(span, out _, out descent);

    internal bool TryMeasurePlainTextInkVerticalBounds(DocxTextSpan span, out double ascent, out double descent) =>
        TryMeasurePlainTextInkExtents(span, out ascent, out descent, out _, out _);

    internal bool TryMeasurePlainTextInkRightReach(DocxTextSpan span, out double right)
    {
        right = 0d;
        return span.StyleRun.EffectiveProperties is { Bold: false, Italic: false, CharacterSpacingPoints: 0d } &&
            TryMeasurePlainTextInkExtents(span, out _, out _, out _, out right);
    }

    internal bool TryMeasurePlainTextInkExtents(DocxTextSpan span, out double ascent, out double descent,
        out double left, out double right)
    {
        left = 0d;
        right = 0d;
        ascent = 0d;
        descent = 0d;
        var style = span.StyleRun.EffectiveProperties;
        if (span.IsInlineObjectMarker ||
            style is not { FontSize: > 0d, VerticalAlignment: DocxRunVerticalAlignment.Baseline,
                Hidden: false, AllCaps: false, SmallCaps: false, Underline: false, Strike: false, DoubleStrike: false,
                HighlightValue: null, ShadingFillHex: null, ShadingValue: null, ShadingColor: null } ||
            !runsByReference.TryGetValue(span.StyleRun, out var owner) || owner.Resolution is not { } resolution ||
            LoadFont(resolution) is not { HasTrueTypeOutlines: true, UnitsPerEm: > 0 } font)
            return false;

        // Unit-scale ordinary text uses this same PDF size. Keep the existing
        // flow if the prepared primary does not own every painted glyph.
        double size = Math.Round(OfficePdfTextEmissionProfile.FontSize(style.FontSize), 3);
        if (!double.IsFinite(size) || size <= 0d) return false;
        foreach (Rune rune in span.Text.EnumerateRunes())
        {
            cancellationToken.ThrowIfCancellationRequested();
            ushort glyph = font.MapCodePoint(rune.Value);
            if (glyph == 0) return false;
            if (font.TryGetGlyphBounds(glyph, out var bounds))
            {
                ascent = Math.Max(ascent, bounds.YMax * size / font.UnitsPerEm);
                descent = Math.Max(descent, -bounds.YMin * size / font.UnitsPerEm);
                left = Math.Min(left, bounds.XMin * size / font.UnitsPerEm * style.HorizontalTextScale);
                right = Math.Max(right, bounds.XMax * size / font.UnitsPerEm * style.HorizontalTextScale);
            }
            else if (!font.IsEmptyTrueTypeGlyph(glyph)) return false;
        }
        return true;
    }

    public bool TryGetUnderlineRuleMetrics(DocxTextRun? run, out double positionEm, out double thicknessEm)
    {
        positionEm = thicknessEm = 0d;
        OpenTypeFont? font = ResolveFont(run);
        if (font is null || font.UnitsPerEm == 0) return false;
        positionEm = (double)font.Post.UnderlinePosition / font.UnitsPerEm;
        thicknessEm = Math.Abs((double)font.Post.UnderlineThickness) / font.UnitsPerEm;
        return true;
    }

    public bool TryGetStrikeoutRuleMetrics(DocxTextRun? run, out double positionEm, out double thicknessEm)
    {
        positionEm = 0d;
        thicknessEm = 0d;
        OpenTypeFont? font = ResolveFont(run);
        if (font is null || font.UnitsPerEm == 0)
        {
            return false;
        }

        positionEm = (double)font.Os2.StrikeoutPosition / font.UnitsPerEm;
        thicknessEm = (double)font.Os2.StrikeoutSize / font.UnitsPerEm;
        return positionEm > 0d && thicknessEm > 0d;
    }

    public bool TryGetSingleLineEm(DocxTextRun? run, out double singleLineEm)
    {
        singleLineEm = 0d;
        OpenTypeFont? font = ResolveFont(run);
        if (font is null || font.UnitsPerEm == 0)
        {
            return false;
        }

        singleLineEm = DocxLineMetrics.MeasureOpenTypeSingleLineHeight(font, 1d);
        return singleLineEm > 0d;
    }

    public bool HasPrimaryGlyphCoverage(DocxTextRun run, string text) =>
        ResolveFont(run) is { HasTrueTypeOutlines: true, UnitsPerEm: > 0 } font &&
        FontCoverageFallback.IsFullyCovered(text, font, cancellationToken);

    internal double? MeasureAgreedBodyLineHeight(IEnumerable<DocxTextSpan> spans, double fontSize, double currentHeight)
    {
        OpenTypeFont? lineFont = null;
        double height = 0d;
        foreach (var span in spans)
        {
            if (span.Text.Length == 0) continue;
            if (span.StyleRun.EffectiveProperties.FontSize != fontSize ||
                ResolveRun(span.StyleRun)?.Resolution is not { IsFallback: false } resolution ||
                LoadFont(resolution) is not { UnitsPerEm: > 0 } font ||
                lineFont is not null && !ReferenceEquals(lineFont, font))
                return null;

            if (lineFont is null)
            {
                var header = font.Hhea;
                var os2 = font.Os2;
                int horizontalBox = header.HorizontalAscender - header.HorizontalDescender + header.HorizontalLineGap;
                int windowsBox = os2.WindowsAscender + os2.WindowsDescender;
                int typographicBox = os2.TypographicAscender - os2.TypographicDescender + os2.TypographicLineGap;
                // A measured Windows box and horizontal header can establish
                // the same line advance, including below the fallback floor.
                if ((os2.SelectionFlags & 0x80) != 0 || windowsBox <= 0 ||
                    horizontalBox != windowsBox || typographicBox > horizontalBox)
                    return null;
                height = horizontalBox * fontSize / font.UnitsPerEm;
                if (height >= currentHeight) return null;
                lineFont = font;
            }

            if (!FontCoverageFallback.IsFullyCovered(span.Text, font, cancellationToken)) return null;
        }

        return lineFont is null ? null : height;
    }

    public double MeasureText(DocxTextRun? run, string text, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        DocxResolvedRunTypeface? resolved = ResolveRun(run);
        if ((resolved?.Resolution ?? fallbackResolution) is not FontFaceResolution resolution)
        {
            return 0d;
        }

        OpenTypeFont? font = LoadFont(resolution);
        if (font is null || font.UnitsPerEm == 0)
        {
            return 0d;
        }

        // Primary-covered text measures identically without the split; skipping
        // candidate loads leaves measurement unchanged (G04).
        if (FontCoverageFallback.IsFullyCovered(text, font, cancellationToken))
        {
            return MeasureSingleFontText(run, text, fontSize, font);
        }

        IReadOnlyList<OpenTypeFont?> candidates = ResolveCandidateFonts(run, resolved, resolution);
        if (candidates.Count <= 1)
        {
            return MeasureSingleFontText(run, text, fontSize, font);
        }

        double widthPoints = 0d;
        bool pairKerningEnabled = UsesPairKerning(run);
        foreach (FontCoverageSpan span in FontCoverageFallback.SplitByCoverage(text, candidates, cancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();
            OpenTypeFont? spanFont = span.FontIndex < 0 ? font : candidates[span.FontIndex];
            if (spanFont is null || spanFont.UnitsPerEm == 0)
            {
                continue;
            }

            widthPoints += DocxTextAdvances.MeasureEmbeddedGlyphAdvance(spanFont, text.AsSpan(span.Start, span.Length),
                fontSize, pairKerningEnabled, cancellationToken);
        }

        return DocxTextSpacing.AddCharacterSpacing(widthPoints, run, text);
    }

    public double MeasureTextBoundary(DocxTextRun left, Rune last, DocxTextRun right, Rune first, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        double spacing = DocxTextSpacing.CharacterSpacingAfter(left, right);
        if (left.FittedRun is not null || right.FittedRun is not null) return spacing;
        if (left.HorizontalTextScale != right.HorizontalTextScale) return spacing;
        if (!UsesPairKerning(left) || !UsesPairKerning(right)) return spacing;

        // The coverage chain for one run need not include the next run's
        // scalar. Kerning belongs to the two glyphs only when they share a face.
        var (leftFont, leftGlyph) = ResolveMeasuredGlyph(left, last);
        if (leftFont is null) return spacing;
        var (rightFont, rightGlyph) = ResolveMeasuredGlyph(right, first);
        return ReferenceEquals(leftFont, rightFont)
            ? spacing + leftFont.GetKerning(leftGlyph, rightGlyph) * fontSize / leftFont.UnitsPerEm * left.HorizontalTextScale
            : spacing;
    }

    private (OpenTypeFont? Font, ushort Glyph) ResolveMeasuredGlyph(DocxTextRun run, Rune rune)
    {
        DocxResolvedRunTypeface? resolved = ResolveRun(run);
        if ((resolved?.Resolution ?? fallbackResolution) is not { } resolution ||
            LoadFont(resolution) is not { UnitsPerEm: > 0 } primary) return default;

        ushort glyph = primary.MapCodePoint(rune.Value);
        if (glyph != 0) return (primary, glyph);

        IReadOnlyList<OpenTypeFont?> candidates = ResolveCandidateFonts(run, resolved, resolution);
        for (int i = 1; i < candidates.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (candidates[i] is not { } candidate) continue;
            glyph = candidate.MapCodePoint(rune.Value);
            if (glyph != 0) return candidate.UnitsPerEm == 0 ? default : (candidate, glyph);
        }

        glyph = DocxTextAdvances.ResolveEmbeddedGlyph(primary, rune, out _);
        return glyph == 0 ? default : (primary, glyph);
    }

    private double MeasureSingleFontText(DocxTextRun? run, string text, double fontSize, OpenTypeFont font)
    {
        double advance = DocxTextAdvances.MeasureEmbeddedGlyphAdvance(font, text, fontSize, UsesPairKerning(run), cancellationToken);
        return DocxTextSpacing.AddCharacterSpacing(advance, run, text);
    }

    private bool UsesPairKerning(DocxTextRun? run) => run is null ||
        (resolveSourceAdvances ? DocxTextAdvances.Resolve(run).PairKerningEnabled : run.PairKerningEnabled);

    public double MeasureSingleLineHeight(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null
            ? fontSize
            : DocxLineMetrics.MeasureOpenTypeSingleLineHeight(font, fontSize);
    }

    public double MeasureEastAsianLineHeight(DocxTextRun run, string text)
    {
        DocxResolvedRunTypeface? resolved = ResolveRun(run);
        if (resolved is null || (resolved.Resolution ?? fallbackResolution) is not { } resolution ||
            LoadFont(resolution) is not { } font)
            return 0d;

        // A system substitute for a missing Latin face keeps the normal Latin
        // line box. Otherwise the face's declared code pages select its box.
        bool hasEastAsianFallback = eastAsianFallbackRuns.Contains(resolved.Run);
        bool eastAsianFace = HasEastAsianCodePage(font);
        double height = eastAsianFace && resolved.Source != DocxTypefaceResolutionSource.ResolverFallback
            ? MeasureFace(font) : 0d;
        if (!hasEastAsianFallback)
        {
            if (height > 0d || !eastAsianFace) return height;
            foreach (Rune rune in text.EnumerateRunes())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (DocxScriptClassifier.IsEastAsianRune(rune.Value) && font.MapCodePoint(rune.Value) != 0)
                    return MeasureFace(font);
            }
            return 0d;
        }

        // Use the glyph coverage chosen for this fragment. The line takes the
        // maximum across fragments, so dividing a run keeps the same height.
        IReadOnlyList<OpenTypeFont?> candidates = ResolveCandidateFonts(run, resolved, resolution);
        foreach (FontCoverageSpan span in FontCoverageFallback.SplitByCoverage(text, candidates, cancellationToken))
        {
            if (span.FontIndex >= 0 && candidates[span.FontIndex] is { } candidate && HasEastAsianCodePage(candidate))
            {
                foreach (Rune rune in text.AsSpan(span.Start, span.Length).EnumerateRunes())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!DocxScriptClassifier.IsEastAsianRune(rune.Value)) continue;
                    height = Math.Max(height, MeasureFace(candidate));
                    break;
                }
            }
        }
        return height;

        // Windows rendering measures the gap-free hhea box of East Asian
        // faces. The paragraph's automatic spacing factor is applied later.
        double MeasureFace(OpenTypeFont face) => face.UnitsPerEm == 0 ? 0d :
            (face.Hhea.HorizontalAscender - face.Hhea.HorizontalDescender) * run.EffectiveProperties.FontSize / face.UnitsPerEm * (83d / 64d);

        // OS/2 code page bits 17–20 identify Japanese, Simplified Chinese,
        // Korean Wansung and Traditional Chinese faces.
        static bool HasEastAsianCodePage(OpenTypeFont face) => (face.Os2.CodePageRange & 0x001E0000u) != 0;
    }

    public double MeasureHheaLineHeight(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null
            ? fontSize
            : DocxLineMetrics.MeasureHheaLineHeight(font, fontSize);
    }
    public double MeasureTypographicLineHeight(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null
            ? 0d
            : DocxLineMetrics.MeasureTypographicLineHeight(font, fontSize);
    }

    public double MeasureHheaAscender(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null
            ? 0d
            : DocxLineMetrics.MeasureHheaAscender(font, fontSize);
    }

    public double MeasureHheaLineGap(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null
            ? 0d
            : DocxLineMetrics.MeasureHheaLineGap(font, fontSize);
    }

    public double MeasureHheaDescender(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null
            ? 0d
            : DocxLineMetrics.MeasureHheaDescender(font, fontSize);
    }

    public double MeasureWindowsAscender(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null ? fontSize : DocxLineMetrics.MeasureWindowsAscender(font, fontSize);
    }

    public double MeasureWindowsDescender(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null ? 0d : DocxLineMetrics.MeasureWindowsDescender(font, fontSize);
    }

    public bool UseTypographicMetrics(DocxTextRun? run)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is not null && (font.Os2.SelectionFlags & 0x80) != 0;
    }

    public double MeasureTypographicBaselineInset(DocxTextRun? run, double fontSize)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OpenTypeFont? font = ResolveFont(run);
        return font is null ? 0d : DocxLineMetrics.MeasureTypographicBaselineInset(font, fontSize);
    }

    private IReadOnlyList<OpenTypeFont?> ResolveCandidateFonts(DocxTextRun? run,
        DocxResolvedRunTypeface? resolved, FontFaceResolution resolution)
    {
        cancellationToken.ThrowIfCancellationRequested();
        bool includeEastAsian = resolved is not null && eastAsianFallbackRuns.Contains(resolved.Run);
        var key = GetCandidateChainKey(run, resolved, resolution, includeEastAsian);
        return candidateChains.TryGetValue(key, out var chain) ? chain
            : throw new InvalidOperationException("Fallback fonts must be prepared before text measurement.");
    }

    private async ValueTask<IReadOnlyList<OpenTypeFont?>> PrepareCandidateFontsAsync(DocxTextRun? run,
        DocxResolvedRunTypeface? resolved, FontFaceResolution resolution, OpenTypeFont primary, bool includeEastAsian)
    {
        var key = GetCandidateChainKey(run, resolved, resolution, includeEastAsian);
        if (candidateChains.TryGetValue(key, out IReadOnlyList<OpenTypeFont?>? cached))
        {
            return cached;
        }

        var candidates = new List<OpenTypeFont?>();
        if (fontResolver is null)
        {
            candidates.Add(primary);
        }
        else
        {
            foreach (FontFaceResolution candidate in DocxFontFallbackRules.ResolveCandidateResolutions(fontResolver,
                run, key.PrimaryFamily, resolution, fallbackResolution, includeEastAsian))
            {
                cancellationToken.ThrowIfCancellationRequested();
                OpenTypeFont? candidateFont = candidates.Count == 0 ? primary : await PrepareFontAsync(candidate).ConfigureAwait(false);
                if (candidateFont is not null && (candidates.Count == 0 || candidateFont.HasTrueTypeOutlines) &&
                    !candidates.Contains(candidateFont))
                {
                    candidates.Add(candidateFont);
                }
            }
        }

        IReadOnlyList<OpenTypeFont?> chain = candidates;
        candidateChains[key] = chain;
        return chain;
    }

    private static (string StableId, int FaceIndex, string? PrimaryFamily, bool Bold, bool Italic, bool EastAsian) GetCandidateChainKey(
        DocxTextRun? run, DocxResolvedRunTypeface? resolved, FontFaceResolution resolution, bool includeEastAsian) =>
        (resolution.Source.StableId, resolution.FontFaceIndex, resolved?.ResolvedFamily, run?.Bold == true, run?.Italic == true, includeEastAsian);

    private DocxResolvedRunTypeface? ResolveRun(DocxTextRun? run)
    {
        if (run is null)
        {
            return null;
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (runsByReference.TryGetValue(run, out DocxResolvedRunTypeface? fast))
        {
            return fast;
        }
        if (run.FittedRun is { } fit && runsByReference.TryGetValue(fit.Source, out fast))
        {
            return fast;
        }

        foreach (DocxResolvedRunTypeface resolved in runs)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (resolved.Run.Equals(run))
            {
                // cloned runs miss the reference-identity index and pay the
                // linear record-equality fallback every measurement. Memoize confirmed
                // matches so each distinct clone falls back once; the fallback stays as
                // the correctness backstop for unseen runs.
                runsByReference[run] = resolved;
                return resolved;
            }
        }

        return null;
    }

    private OpenTypeFont? ResolveFont(DocxTextRun? run)
    {
        DocxResolvedRunTypeface? resolved = ResolveRun(run);
        return (resolved?.Resolution ?? fallbackResolution) is FontFaceResolution resolution
            ? LoadFont(resolution)
            : null;
    }

    private OpenTypeFont? LoadFont(FontFaceResolution resolution)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var key = (resolution.Source.StableId, resolution.FontFaceIndex);
        if (fonts.TryGetValue(key, out OpenTypeFont? cached))
        {
            return cached;
        }

        throw new InvalidOperationException("Fonts must be prepared before text measurement.");
    }
    private async ValueTask<OpenTypeFont?> PrepareFontAsync(FontFaceResolution resolution)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var key = (resolution.Source.StableId, resolution.FontFaceIndex);
        if (fonts.TryGetValue(key, out var font)) return font;
        font = await FontProgramLoader.LoadAsync(resolution, cancellationToken).ConfigureAwait(false);
        fonts[key] = font;
        return font;
    }

}

internal sealed record DocxFontPlanSnapshot(
    int RunCount,
    int PrimaryCount,
    int FontTableAlternateCount,
    int ThemeCount,
    int ResolverFallbackCount,
    int MissingCount,
    int DistinctCandidateFamilyCount,
    int DistinctResolvedFamilyCount,
    IReadOnlyList<DocxFontMetricBucketSnapshot> MetricBuckets)
{
    public static DocxFontPlanSnapshot FromPlan(DocxFontPlan plan, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var counts = new int[(int)DocxTypefaceResolutionSource.ResolverFallback + 1];
        var candidateFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var resolvedFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var familyHashes = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var run in plan.Runs)
        {
            cancellationToken.ThrowIfCancellationRequested();
            counts[(int)run.Source]++;
            candidateFamilies.UnionWith(run.CandidateFamilies);
            if (!string.IsNullOrWhiteSpace(run.ResolvedFamily))
                resolvedFamilies.Add(run.ResolvedFamily);
        }

        var metricBuckets = plan.Runs
            .GroupBy(run => new
            {
                run.Source,
                FontSize = Math.Round(run.Run.EffectiveProperties.FontSize, 3),
                ResolvedFamilyHash = HashFamily(run.ResolvedFamily)
            })
            .OrderByDescending(group => group.Count())
            .ThenBy(group => group.Key.Source.ToString(), StringComparer.Ordinal)
            .ThenBy(group => group.Key.FontSize)
            .Select(group => ToMetricBucketSnapshot(
                group.Key.Source.ToString(),
                group.Key.FontSize,
                group.Key.ResolvedFamilyHash,
                group.Count(),
                group.First().Resolution,
                cancellationToken))
            .ToArray();

        return new DocxFontPlanSnapshot(
            plan.Runs.Count,
            counts[(int)DocxTypefaceResolutionSource.Primary],
            counts[(int)DocxTypefaceResolutionSource.FontTableAlternate],
            counts[(int)DocxTypefaceResolutionSource.Theme],
            counts[(int)DocxTypefaceResolutionSource.ResolverFallback],
            MissingCount: 0, // Preserve the existing inspector JSON field.
            candidateFamilies.Count,
            resolvedFamilies.Count,
            metricBuckets);

        string? HashFamily(string? family)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(family))
                return null;

            string normalized = family.ToUpperInvariant();
            if (!familyHashes.TryGetValue(normalized, out string? hash))
            {
                byte[] bytes = Encoding.UTF8.GetBytes(normalized);
                byte[] digest = System.Security.Cryptography.SHA256.HashData(bytes);
                hash = Convert.ToHexString(digest).Substring(0, 12).ToLowerInvariant();
                familyHashes.Add(normalized, hash);
            }
            return hash;
        }
    }

    private static DocxFontMetricBucketSnapshot ToMetricBucketSnapshot(
        string source,
        double fontSize,
        string? resolvedFamilyHash,
        int runCount,
        FontFaceResolution? resolution,
        CancellationToken cancellationToken)
    {
        OpenTypeFont? font = FontProgramLoader.Load(resolution, cancellationToken);
        if (font is null)
        {
            return new DocxFontMetricBucketSnapshot(
                source,
                fontSize,
                resolvedFamilyHash,
                runCount,
                UnitsPerEm: null,
                TypographicAscender: null,
                TypographicDescender: null,
                TypographicLineGap: null,
                WindowsAscender: null,
                WindowsDescender: null,
                SingleLineHeightPoints: null,
                WindowsAscenderPoints: null,
                WindowsDescenderPoints: null);
        }

        return new DocxFontMetricBucketSnapshot(
            source,
            fontSize,
            resolvedFamilyHash,
            runCount,
            font.UnitsPerEm,
            font.Os2.TypographicAscender,
            font.Os2.TypographicDescender,
            font.Os2.TypographicLineGap,
            font.Os2.WindowsAscender,
            font.Os2.WindowsDescender,
            DocxLineMetrics.MeasureOpenTypeSingleLineHeight(font, fontSize),
            DocxLineMetrics.MeasureWindowsAscender(font, fontSize),
            DocxLineMetrics.MeasureWindowsDescender(font, fontSize));
    }

}

internal sealed record DocxFontMetricBucketSnapshot(
    string Source,
    double FontSize,
    string? ResolvedFamilyHash,
    int RunCount,
    int? UnitsPerEm,
    int? TypographicAscender,
    int? TypographicDescender,
    int? TypographicLineGap,
    int? WindowsAscender,
    int? WindowsDescender,
    double? SingleLineHeightPoints,
    double? WindowsAscenderPoints,
    double? WindowsDescenderPoints);
