using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private sealed record PptxTextFlowModel(IReadOnlyList<PptxTextFlowFrame> Frames);

    private sealed record PptxTextFlowFrame(
        PptxTextFrameModel Model,
        PptxTextFlowBox Box,
        IReadOnlyList<PptxTextFlowParagraph> Paragraphs,
        bool WrapAtVisibleEnd,
        bool StackVerticalLinesLeftToRight);

    private sealed record PptxTextFlowBox(
        double YTop,
        double CursorTop,
        double TextX,
        double TextWidth,
        double TextWrapWidth,
        double TextHeight,
        double ClipX,
        double ClipWidth,
        double ClipY,
        double ClipHeight,
        double RotationCenterX,
        double RotationCenterY);

    private sealed record PptxTextFlowParagraph(
        PptxTextParagraphModel Model,
        ResolvedParagraphTextStyle Style,
        IReadOnlyList<PptxTextFlowRun> Runs);

    private sealed record PptxTextFlowRun(
        PptxTextRunModel Source,
        ResolvedRunTextStyle Style,
        IReadOnlyList<PptxTextFlowSegment> Segments);

    private sealed record PptxTextLayoutModel(IReadOnlyList<PptxTextFrameLayout> Frames);

    private sealed record PptxTextFrameLayout(
        PptxTextFrameModel Model,
        IReadOnlyList<PptxTextParagraphLayout> Paragraphs,
        bool HasCulledVisibleTableText,
        double OuterParagraphSpacing);

    private sealed record PptxTextParagraphLayout(
        PptxTextParagraphModel Model,
        IReadOnlyList<PptxTextLineLayout> Lines);

    private sealed record PptxTextLineLayout(
        PptxTextLineBoxLayout Box,
        double StartX,
        double EndX,
        double NaturalEndX,
        TextAlignment Alignment,
        IReadOnlyList<PptxTextSpanLayout> Spans);

    internal sealed record PptxTextLineBoxLayout(
        double TopY,
        double BaselineY,
        double Advance,
        double BaselineOffset,
        double MaxFontSize,
        LineSpacing LineSpacing,
        PptxTextBaselineMetricLayout BaselineMetric);

    internal sealed record PptxTextBaselineMetricLayout(
        string Source,
        string? Typeface,
        bool Bold,
        bool Italic,
        double FontSize,
        double Ratio,
        int UnitsPerEm,
        int WindowsAscender,
        int WindowsDescender,
        int TypographicAscender,
        int TypographicDescender,
        int TypographicLineGap)
    {
        // RV18: single typed baseline result for paint and inspection.
        public double Value => FontSize * Ratio;
    }

    private sealed record PptxTextSpanLayout(
        PptxTextRunModel? SourceRun,
        TextRun Run,
        double EndX,
        IReadOnlyList<PptxTextAtomLayout> Atoms,
        PptxTextGlyphSpanLayout GlyphSpan);

    internal sealed record PptxTextGlyphSpanLayout(
        string Text,
        string? Typeface,
        bool Bold,
        bool Italic,
        double FontSize,
        double CharacterSpacing,
        bool KerningEnabled,
        double LeadingAdjustment,
        double NaturalWidth,
        double LayoutWidth,
        IReadOnlyList<PptxTextGlyphLayout> Glyphs)
    {
        public static PptxTextGlyphSpanLayout Empty(TextRun run)
        {
            return new PptxTextGlyphSpanLayout(
                run.Text,
                run.FontFamily,
                run.Bold,
                run.Italic,
                run.FontSize,
                run.CharacterSpacing,
                run.KerningEnabled,
                0d,
                run.Width,
                run.Width,
                []);
        }
    }

    internal sealed record PptxTextGlyphLayout(
        int CodePoint,
        string? Typeface,
        PptxGlyphTypefaceResolutionSource TypefaceResolutionSource,
        ushort GlyphId,
        double Advance,
        double AdjustmentBefore);

    internal sealed record PptxTextAtomLayout(
        PptxTextAtomKind Kind,
        string Text,
        double X,
        double Width,
        bool Draw);

    internal enum PptxTextAtomKind
    {
        Word,
        Space,
        Tab,
        HiddenAdvance
    }

    private enum PptxTextFlowSegmentKind
    {
        Text,
        Tab,
        HiddenAdvance,
        NoBreakHiddenAdvance,
        SoftHyphen,
        BoundaryPunctuation,
        Break
    }

    internal enum PptxTextRunKind
    {
        Text,
        Break,
        Field
    }

    private sealed class TextLayoutLine(double startX)
    {
        private double startX = startX;

        public List<PptxTextSpanLayout> Spans { get; } = [];

        public double EndX { get; private set; } = startX;

        public void Add(PptxTextRunModel? sourceRun, TextRun run, double endX, IReadOnlyList<PptxTextAtomLayout>? atoms, PptxTextGlyphSpanLayout? glyphSpan)
        {
            Spans.Add(new PptxTextSpanLayout(
                sourceRun,
                run,
                endX,
                atoms ?? [new PptxTextAtomLayout(PptxTextAtomKind.Word, run.Text, run.X, run.Width, Draw: true)],
                glyphSpan ?? PptxTextGlyphSpanLayout.Empty(run)));
            AdvanceTo(endX);
        }

        public void AdvanceTo(double x)
        {
            EndX = Math.Max(EndX, x);
        }

        public List<PptxTextSpanLayout> RemoveTail(int startSpan)
        {
            int count = Spans.Count - startSpan;
            var tail = Spans.GetRange(startSpan, count);
            Spans.RemoveRange(startSpan, count);
            EndX = Spans.Count == 0 ? startX : Spans.Max(item => item.EndX);
            return tail;
        }

        public void Reset(double startX)
        {
            this.startX = startX;
            Spans.Clear();
            EndX = startX;
        }
    }

    internal readonly record struct TextInsets(double Left, double Right, double Top, double Bottom)
    {
        public static TextInsets Empty { get; } = new(0d, 0d, 0d, 0d);

        public bool IsEmpty => Left == 0d && Right == 0d && Top == 0d && Bottom == 0d;
    }

    private readonly record struct ParagraphIndent(double MarginLeft, double MarginRight, double Hanging);

    private readonly record struct RenderedFont(
        string ResourceName,
        PdfEmbeddedFont? Font,
        FontFaceResolution Resolution,
        bool SyntheticBold,
        bool SyntheticItalic,
        PdfFallbackFontResource? FallbackFace = null);

    private readonly record struct RenderedFonts(IReadOnlyDictionary<FontRequest, RenderedFont> Fonts, IReadOnlyList<PdfFontResource> Resources);

    private readonly record struct BulletStyle(double FontSize, RgbColor Color, double Alpha, string? Typeface);

    internal readonly record struct LineSpacing(double Value, bool IsAbsolute, bool IsExplicit, bool UseNormalLineAdvance)
    {
        public static LineSpacing Absolute(double points) => new(points, true, true, false);

        public static LineSpacing Multiple(double factor, bool isExplicit, bool useNormalLineAdvance) => new(factor, false, isExplicit, useNormalLineAdvance);

        public LineSpacing ScaleExplicit(double factor)
        {
            return IsExplicit
                ? new LineSpacing(Value * factor, IsAbsolute, IsExplicit, UseNormalLineAdvance)
                : this;
        }

        public double Resolve(double fontSize)
        {
            return IsAbsolute ? Value : fontSize * Value;
        }
    }

    private readonly record struct TextAdvanceOptions(string? FontFamily, bool Bold, bool Italic, double CharacterSpacing, bool KerningEnabled);

    private sealed class TextAdvanceEstimator
    {
        private readonly PresentationFontResolver resolver;
        private readonly CancellationToken cancellationToken;
        private readonly Dictionary<string, FontFaceResolution?> resolutions = new(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, ResolvedGlyphFont?> glyphFonts = new(StringComparer.OrdinalIgnoreCase);

        public TextAdvanceEstimator(PresentationFontResolver? resolver, CancellationToken cancellationToken)
        {
            this.resolver = resolver ?? new PresentationFontResolver(null);
            this.cancellationToken = cancellationToken;
        }

        public CancellationToken CancellationToken => cancellationToken;

        public double Measure(string text, double fontSize, string? familyName, bool bold, bool italic, double characterSpacing, bool kerningEnabled)
        {
            if (fontSize <= 0d)
            {
                return 0d;
            }

            double points = 0d;
            OpenTypeFont? previousFont = null;
            ushort previousGlyph = 0;
            int runeCount = 0;
            foreach (Rune rune in text.EnumerateRunes())
            {
                cancellationToken.ThrowIfCancellationRequested();
                runeCount++;
                ResolvedGlyphFont? resolved = ResolveGlyphFont(familyName, bold, italic, rune.Value);
                if (resolved is null)
                {
                    points += MeasureFallbackAdvance(rune, fontSize, familyName, bold, italic);
                    previousFont = null;
                    previousGlyph = 0;
                    continue;
                }

                OpenTypeFont font = resolved.Font;
                ushort glyph = font.MapCodePoint(rune.Value);
                if (glyph == 0)
                {
                    continue;
                }

                if (kerningEnabled && previousFont == font && previousGlyph != 0)
                {
                    points += font.GetKerning(previousGlyph, glyph) * fontSize / font.UnitsPerEm;
                }

                if (previousFont == font && previousGlyph != 0 && resolved.SyntheticBold)
                {
                    points -= PptxTextMetricRules.OfficeSyntheticBoldAdvanceTightening(fontSize);
                }

                points += font.GetAdvanceWidth(glyph) * fontSize / font.UnitsPerEm;
                previousFont = font;
                previousGlyph = glyph;
            }

            return Math.Max(0d, points + Math.Max(0, runeCount - 1) * characterSpacing);
        }

        public double MeasureFallbackAdvance(Rune rune, double fontSize, string? familyName, bool bold, bool italic)
        {
            // Preparation paints an available primary TrueType face with its
            // diagnosed missing-glyph substitution. Keep that separate legacy
            // estimate; an unavailable face paints the declared standard font.
            return ResolveOpenTypeFont(familyName, bold, italic) is not null
                ? PptxTextMetricRules.FallbackAdvanceWidth(rune.Utf16SequenceLength, 1, fontSize, 0d)
                : PdfFallbackFont.ForStyle(bold, italic).MeasureAdvanceEm(rune) * fontSize / PdfFallbackFont.UnitsPerEm;
        }

        public double MeasureBoundaryAdvance(int previousCodePoint, int nextCodePoint, double fontSize, string? familyName, bool bold, bool italic, double characterSpacing, bool kerningEnabled)
        {
            ResolvedGlyphFont? previousResolved = ResolveGlyphFont(familyName, bold, italic, previousCodePoint);
            ResolvedGlyphFont? nextResolved = ResolveGlyphFont(familyName, bold, italic, nextCodePoint);
            if (previousResolved is null || nextResolved is null || previousResolved.Font != nextResolved.Font)
            {
                return characterSpacing;
            }

            OpenTypeFont font = previousResolved.Font;
            ushort previousGlyph = font.MapCodePoint(previousCodePoint);
            ushort nextGlyph = font.MapCodePoint(nextCodePoint);
            double units = kerningEnabled && previousGlyph != 0 && nextGlyph != 0
                ? font.GetKerning(previousGlyph, nextGlyph)
                : 0d;
            return units * fontSize / font.UnitsPerEm + characterSpacing;
        }

        public double MeasureBoundaryAdvance(int previousCodePoint, int nextCodePoint, double fontSize, TextAdvanceOptions options)
        {
            return MeasureBoundaryAdvance(previousCodePoint, nextCodePoint, fontSize, options.FontFamily, options.Bold, options.Italic, options.CharacterSpacing, options.KerningEnabled);
        }

        public ResolvedGlyphFont? ResolveGlyphFont(string? familyName, bool bold, bool italic, int codePoint)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string requestedFamily = PptxFontFallbackRules.ResolveDefaultLatinTypeface(familyName);
            string key = GlyphCacheKey(requestedFamily, bold, italic, codePoint);
            if (glyphFonts.TryGetValue(key, out ResolvedGlyphFont? cached)) return cached;
            foreach (var candidate in GlyphCandidates(requestedFamily, bold, italic))
            {
                cached = MatchGlyph(requestedFamily, bold, codePoint, candidate, LoadFont(candidate.Resolution));
                if (cached is not null) return glyphFonts[key] = cached;
            }
            return glyphFonts[key] = null;
        }

        public async ValueTask<ResolvedGlyphFont?> ResolveGlyphFontAsync(string? familyName, bool bold, bool italic, int codePoint)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string requestedFamily = PptxFontFallbackRules.ResolveDefaultLatinTypeface(familyName);
            string key = GlyphCacheKey(requestedFamily, bold, italic, codePoint);
            if (glyphFonts.TryGetValue(key, out ResolvedGlyphFont? cached)) return cached;
            foreach (var candidate in GlyphCandidates(requestedFamily, bold, italic))
            {
                OpenTypeFont? font = await LoadFontAsync(candidate.Resolution).ConfigureAwait(false);
                cached = MatchGlyph(requestedFamily, bold, codePoint, candidate, font);
                if (cached is not null) return glyphFonts[key] = cached;
            }
            return glyphFonts[key] = null;
        }

        private static string GlyphCacheKey(string requestedFamily, bool bold, bool italic, int codePoint) =>
            requestedFamily + "\u001f" + bold.ToString(CultureInfo.InvariantCulture) + "\u001f" +
            italic.ToString(CultureInfo.InvariantCulture) + "\u001f" + codePoint.ToString(CultureInfo.InvariantCulture);

        // Both acquisition and CPU lookup share the candidate ordering and glyph
        // acceptance rule. Only the acquisition path may read a program source.
        private IEnumerable<(FontFaceResolution Resolution, bool Primary)> GlyphCandidates(string requestedFamily, bool bold, bool italic)
        {
            FontFaceResolution? primary = ResolveFontResolution(requestedFamily, bold, italic);
            if (primary is not null) yield return (primary, true);
            // Some text faces also contain a MATH table. Compare their cmap
            // only after exhausting the existing text fallbacks.
            foreach (FontFaceResolution resolution in resolver.GetDiscoveredFonts()
                         .Where(f => !f.HasMathTable || f.FallbackLayout == OpenTypeFallbackLayout.Latin)
                         .OrderBy(f => f.HasMathTable)
                         .ThenBy(f => f.Bold == bold ? 0 : 1000)
                         .ThenBy(f => f.Italic == italic ? 0 : 1000)
                         .ThenBy(f => Math.Abs(f.WeightClass - (bold ? 700 : 400)))
                         .ThenBy(f => f.FamilyName, StringComparer.OrdinalIgnoreCase)
                         .ThenBy(f => f.Source.StableId, StringComparer.Ordinal)
                         .ThenBy(f => f.FontFaceIndex))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (primary is null || !resolver.IsPrimaryProgram(primary, resolution))
                    yield return (resolution, false);
            }
        }

        private static ResolvedGlyphFont? MatchGlyph(string requestedFamily, bool bold, int codePoint,
            (FontFaceResolution Resolution, bool Primary) candidate, OpenTypeFont? font) =>
            font is not null && font.MapCodePoint(codePoint) != 0
                ? new ResolvedGlyphFont(requestedFamily, candidate.Primary ? requestedFamily : candidate.Resolution.FamilyName,
                    candidate.Primary ? PptxGlyphTypefaceResolutionSource.Primary : PptxGlyphTypefaceResolutionSource.Fallback,
                    font, bold && !candidate.Resolution.Bold)
                : null;

        public OpenTypeFont? ResolveOpenTypeFont(string? familyName, bool bold, bool italic)
        {
            return ResolveFont(PptxFontFallbackRules.ResolveDefaultLatinTypeface(familyName), bold, italic);
        }

        public async ValueTask PrepareAsync(string? familyName, bool bold, bool italic, string text)
        {
            // Baselines and empty paragraphs need the selected face even when
            // there are no drawable glyphs. Fallback candidates stay demand-driven.
            string typeface = PptxFontFallbackRules.ResolveDefaultLatinTypeface(familyName);
            await LoadFontAsync(ResolveFontResolution(typeface, bold, italic, retryRecoverableFailure: true)).ConfigureAwait(false);
            foreach (Rune rune in text.EnumerateRunes())
                await ResolveGlyphFontAsync(familyName, bold, italic, rune.Value).ConfigureAwait(false);
        }

        public bool RequestedStyleRequiresSyntheticBold(string? familyName, bool bold, bool italic)
        {
            if (!bold)
            {
                return false;
            }

            FontFaceResolution? resolution = ResolveFontResolution(PptxFontFallbackRules.ResolveDefaultLatinTypeface(familyName), bold, italic);
            return resolution is not null && !resolution.Bold;
        }

        public bool RequestedStyleRequiresSyntheticItalic(string? familyName, bool bold, bool italic)
        {
            if (!italic)
            {
                return false;
            }

            FontFaceResolution? resolution = ResolveFontResolution(PptxFontFallbackRules.ResolveDefaultLatinTypeface(familyName), bold, italic);
            return resolution is not null && !resolution.Italic;
        }

        private OpenTypeFont? ResolveFont(string familyName, bool bold, bool italic)
        {
            return LoadFont(ResolveFontResolution(familyName, bold, italic));
        }

        private FontFaceResolution? ResolveFontResolution(string familyName, bool bold, bool italic, bool retryRecoverableFailure = false)
        {
            cancellationToken.ThrowIfCancellationRequested();
            string key = familyName + "\u001f" + bold.ToString(CultureInfo.InvariantCulture) + "\u001f" + italic.ToString(CultureInfo.InvariantCulture);
            if (resolutions.TryGetValue(key, out FontFaceResolution? cached))
            {
                return cached;
            }

            var request = new FontRequest(familyName, bold, italic);
            cached = TryResolveFontResolution(request);
            // Recover the requested face before measuring. A fixed frame may have only one layout pass.
            if (cached is null && retryRecoverableFailure)
            {
                cancellationToken.ThrowIfCancellationRequested();
                cached = TryResolveFontResolution(request);
            }

            resolutions[key] = cached;
            return cached;
        }

        private FontFaceResolution? TryResolveFontResolution(FontRequest request)
        {
            try
            {
                return resolver.Resolve(request);
            }
            catch (Exception ex) when (ex is not OoxPdfLimitExceededException &&
                (ex is IOException or InvalidDataException or NotSupportedException or ArgumentOutOfRangeException))
            {
                return null;
            }
        }

        private OpenTypeFont? LoadFont(FontFaceResolution? resolution)
        {
            OpenTypeFont? font = resolution is null ? null : resolver.GetPreparedOpenTypeFont(resolution, cancellationToken);
            return font is { HasTrueTypeOutlines: true } ? font : null;
        }

        private async ValueTask<OpenTypeFont?> LoadFontAsync(FontFaceResolution? resolution)
        {
            if (resolution is null)
            {
                return null;
            }

            // Share the owning resolver's program cache so per-frame estimators
            // do not reload already-loaded faces (G04).
            OpenTypeFont? cached = await resolver.GetOrLoadOpenTypeFontAsync(resolution, cancellationToken).ConfigureAwait(false);
            if (cached is not null && !cached.HasTrueTypeOutlines)
            {
                // CFF/OpenType-CFF fonts have valid metrics but no TrueType outlines,
                // so the PDF subsetter cannot embed them. Treat them as unavailable here
                // so measurement and per-glyph fallback share the embeddable faces that
                // emission uses (F03: measured and emitted glyphs use the same face).
                cached = null;
            }

            return cached;
        }
    }

    private sealed record ResolvedGlyphFont(
        string RequestedTypeface,
        string Typeface,
        PptxGlyphTypefaceResolutionSource Source,
        OpenTypeFont Font,
        bool SyntheticBold);

    internal enum PptxGlyphTypefaceResolutionSource
    {
        Primary,
        Fallback,
        // RV01: estimator-unresolvable runes keep a marker so emission substitutes
        // a diagnosed question mark instead of dropping them.
        Unresolved
    }

    internal enum TextAlignment
    {
        Left,
        Center,
        Right,
        Justify,
        Distributed,
        JustLow,
        ThaiDistributed
    }
}
