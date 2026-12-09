using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxLayoutEngine
{
    private static double ResolveLineHeight(DocxParagraph paragraph, double fontSize, IDocxTextMeasurer? textMeasurer)
    {
        return ResolveLineHeightProfile(paragraph, fontSize, textMeasurer).LineHeight;
    }

    private static DocxLineHeightProfile ResolveLineHeightProfile(DocxParagraph paragraph, double fontSize, IDocxTextMeasurer? textMeasurer, bool selectMaxAcrossRuns = false, double minimumScale = 1d)
    {
        DocxEffectiveParagraphProperties effective = paragraph.EffectiveProperties;
        if (effective.LineSpacingPoints is { } exactLineHeight && IsExactLineSpacing(effective))
        {
            return new DocxLineHeightProfile(
                exactLineHeight,
                SingleLineHeight: null,
                ListLabelSingleLineHeight: null,
                BodyWindowsLineHeight: null,
                ListLabelWindowsLineHeight: null,
                EffectiveLineSpacingFactor: null,
                Source: DocxLineHeightSource.ExactLineSpacing);
        }

        DocxTextRun? bodyRun = DocxLineMetrics.GetMetricRuns(paragraph).FirstOrDefault();
        DocxTextRun? listLabelRun = paragraph.ListLabel is null
            ? null
            : CreateListLabelRun(paragraph.ListLabel, bodyRun, fontSize);
        IDocxLineMetricsProvider? metricsProvider = textMeasurer as IDocxLineMetricsProvider;
        IDocxStaticTextMetricsProvider? staticMetrics = textMeasurer as IDocxStaticTextMetricsProvider;
        double singleLineHeight = metricsProvider is not null
            ? ResolveProfileSingleLineHeight(paragraph, fontSize, metricsProvider, bodyRun, selectMaxAcrossRuns)
            : fontSize;
        double? listLabelSingleLineHeight = metricsProvider is not null && listLabelRun is not null
            ? metricsProvider.MeasureSingleLineHeight(listLabelRun, listLabelRun.EffectiveProperties.FontSize)
            : null;
        double? bodyWindowsLineHeight = staticMetrics is not null
            ? staticMetrics.MeasureWindowsAscender(bodyRun, fontSize) + staticMetrics.MeasureWindowsDescender(bodyRun, fontSize)
            : null;
        double? listLabelWindowsLineHeight = staticMetrics is not null && listLabelRun is not null
            ? staticMetrics.MeasureWindowsAscender(listLabelRun, listLabelRun.EffectiveProperties.FontSize) +
                staticMetrics.MeasureWindowsDescender(listLabelRun, listLabelRun.EffectiveProperties.FontSize)
            : null;
        if (effective.LineSpacingPoints is { } minimumLineHeight &&
            effective.Spacing.LineRuleValue?.Equals("atLeast", StringComparison.OrdinalIgnoreCase) == true)
        {
            double naturalLineHeight = Math.Max(singleLineHeight, listLabelSingleLineHeight ?? 0d);
            return new DocxLineHeightProfile(
                Math.Max(minimumLineHeight * minimumScale, naturalLineHeight),
                singleLineHeight,
                listLabelSingleLineHeight,
                bodyWindowsLineHeight,
                listLabelWindowsLineHeight,
                EffectiveLineSpacingFactor: null,
                DocxLineHeightSource.AtLeastLineSpacing);
        }

        double effectiveLineSpacingFactor = effective.LineSpacingFactor;
        // Word 16.0 body-grid probes (Times/Tahoma/Segoe UI 10/12/14pt plus the Aptos
        // take discriminator): Office auto single-spaced line boxes take
        // max(horizontal-header sum, singleLineEm) (Segoe pitch 23.40 vs 21.32 with
        // hhea at 1.33 over singleLine floored at 1.15; Aptos take 24 keeps hhea at
        // 1.22 where Windows extents at 1.28 would take 23), while the renderer boxed
        // singleLineEm alone. Providers without hhea metrics fall back to the single
        // line, so test doubles stay byte-identical. At-least lines keep the legacy
        // natural height (unprobed for hhea-dominant fonts).
        double hheaLineHeight = metricsProvider is not null
            ? ResolveProfileHheaLineHeight(paragraph, fontSize, metricsProvider, bodyRun, singleLineHeight, selectMaxAcrossRuns)
            : singleLineHeight;
        // RV06 line-box probes (Word 16.0, 20 fitting-shape families plus Elephant body): Office auto line boxes take max(Windows ascender plus descender, hhea box) with ties moot, so the Windows box joins the base maximum; runs whose resolved face requests typographic metrics box the unfloored typo box alone (Abadi pitches track typoFull 1.0698 against hhea 1.3047; Aptos and Gabriola agree either way), and providers without static or line metrics keep the legacy maximum bit-identically (the Windows box only joins measured maxima).
        double measuredTypographicBox = 0d;
        bool requestTypographicBox = false;
        if (textMeasurer is IDocxTypographicMetricsProvider typographic && typographic.UseTypographicMetrics(bodyRun))
        {
            requestTypographicBox = true;
            measuredTypographicBox = typographic.MeasureTypographicLineHeight(bodyRun, fontSize);
        }
        bool skipWindowsBox = metricsProvider is null || requestTypographicBox;
        double? windowsBaseBox = staticMetrics is not null && !skipWindowsBox ? bodyWindowsLineHeight : null;
        double autoLineHeight = ((requestTypographicBox && measuredTypographicBox > 0d) ? measuredTypographicBox : Math.Max(Math.Max(singleLineHeight, hheaLineHeight), windowsBaseBox ?? double.NegativeInfinity)) * effectiveLineSpacingFactor;
        if (selectMaxAcrossRuns)
        {
            (double relatedBase, double relatedExtra, _) = ResolveRelatedStoryBoxAndDeficit(paragraph, singleLineHeight, hheaLineHeight, metricsProvider, staticMetrics);
            autoLineHeight = (relatedBase + relatedExtra) * effectiveLineSpacingFactor;
        }
        return new DocxLineHeightProfile(
            autoLineHeight,
            singleLineHeight,
            listLabelSingleLineHeight,
            bodyWindowsLineHeight,
            listLabelWindowsLineHeight,
            effectiveLineSpacingFactor,
            DocxLineHeightSource.BodySingleLineAuto);
    }

    // Source-owned notes share the natural font box under minimum and
    // automatic flow. A larger first box also returns its measured bearing;
    // exact boxes and providers lacking face metric semantics retain their
    // qualified treatment.
    private static DocxLineHeightProfile ResolveNoteContentLineHeightProfile(
        DocxParagraph paragraph, double fontSize, IDocxTextMeasurer textMeasurer) =>
        ResolveNoteContentLineHeightProfile(paragraph, fontSize, textMeasurer, out _);

    private static DocxLineHeightProfile ResolveNoteContentLineHeightProfile(
        DocxParagraph paragraph, double fontSize, IDocxTextMeasurer textMeasurer, out double? naturalFirstInset)
    {
        naturalFirstInset = null;
        DocxLineHeightProfile profile = ResolveLineHeightProfile(paragraph, fontSize, textMeasurer, selectMaxAcrossRuns: true);
        if (profile.Source != DocxLineHeightSource.AtLeastLineSpacing ||
            profile.SingleLineHeight is not { } singleLineHeight ||
            textMeasurer is not IDocxLineMetricsProvider metrics ||
            textMeasurer is not IDocxStaticTextMetricsProvider staticMetrics ||
            textMeasurer is not IDocxTypographicMetricsProvider)
            return profile;
        double hhea = ResolveProfileHheaLineHeight(paragraph, fontSize, metrics, DocxLineMetrics.GetMetricRuns(paragraph).FirstOrDefault(),
            singleLineHeight, selectMaxAcrossRuns: true);
        (double box, double deficit, double? ascender) = ResolveRelatedStoryBoxAndDeficit(paragraph, singleLineHeight, hhea, metrics, staticMetrics);
        double natural = Math.Max(singleLineHeight, box + deficit);
        naturalFirstInset = ascender;
        return double.IsFinite(natural) && natural > 0d
            ? profile with { SingleLineHeight = natural, LineHeight = Math.Max(profile.LineHeight, natural) } : profile;
    }

    private static double ResolveProfileSingleLineHeight(DocxParagraph paragraph, double fontSize, IDocxLineMetricsProvider? metricsProvider, DocxTextRun? bodyRun, bool selectMaxAcrossRuns)
    {
        if (metricsProvider is null)
        {
            return fontSize;
        }

        if (selectMaxAcrossRuns == false || paragraph.Runs.Count == 0)
        {
            return metricsProvider.MeasureSingleLineHeight(bodyRun, fontSize);
        }

        double maxHeight = 0d;
        foreach (DocxTextRun run in DocxLineMetrics.GetMetricRuns(paragraph))
        {
            if (string.IsNullOrWhiteSpace(run.Text))
            {
                continue;
            }

            double height = metricsProvider.MeasureSingleLineHeight(run, run.EffectiveProperties.FontSize);
            if (height > maxHeight)
            {
                maxHeight = height;
            }
        }

        return maxHeight > 0d ? maxHeight : metricsProvider.MeasureSingleLineHeight(bodyRun, fontSize);
    }

    private static double ResolveProfileHheaLineHeight(DocxParagraph paragraph, double fontSize, IDocxLineMetricsProvider? metricsProvider, DocxTextRun? bodyRun, double singleLineHeight, bool selectMaxAcrossRuns)
    {
        if (metricsProvider is null)
        {
            return singleLineHeight;
        }

        if (selectMaxAcrossRuns == false || paragraph.Runs.Count == 0)
        {
            return metricsProvider.MeasureHheaLineHeight(bodyRun, fontSize);
        }

        double maxHeight = 0d;
        foreach (DocxTextRun run in DocxLineMetrics.GetMetricRuns(paragraph))
        {
            if (string.IsNullOrWhiteSpace(run.Text))
            {
                continue;
            }

            double height = metricsProvider.MeasureHheaLineHeight(run, run.EffectiveProperties.FontSize);
            if (height > maxHeight)
            {
                maxHeight = height;
            }
        }

        return maxHeight > 0d ? maxHeight : singleLineHeight;
    }

    private const double RelatedStoryDescDeficitSlope = 0.84d;

    private static (double BaseBox, double ExtraPoints, double? WindowsAscender) ResolveRelatedStoryBoxAndDeficit(
        DocxParagraph paragraph,
        double legacySingleLineHeight,
        double legacyHheaLineHeight,
        IDocxLineMetricsProvider? metricsProvider,
        IDocxStaticTextMetricsProvider? staticMetrics)
    {
        double legacyBase = System.Math.Max(legacySingleLineHeight, legacyHheaLineHeight);
        if (staticMetrics is null || paragraph.Runs.Count == 0)
        {
            return (legacyBase, 0d, null);
        }

        bool anyTextRun = false;
        double maxAscPoints = double.NegativeInfinity;
        double maxAscOwnBox = legacyBase;
        double maxAscOwnDesc = 0d;
        double maxDescPoints = 0d;
        foreach (DocxTextRun run in DocxLineMetrics.GetMetricRuns(paragraph))
        {
            if (string.IsNullOrWhiteSpace(run.Text))
            {
                continue;
            }

            anyTextRun = true;
            double size = run.EffectiveProperties.FontSize;
            double hhea = metricsProvider is not null ? metricsProvider.MeasureHheaLineHeight(run, size) : size;
            // RV06 shape probes (Word 16.0, Corsiva/YiBaiti/Haett/Arial/Ebrima): Office
            // uniform pitches follow the per-family hhea box with no single-line floor,
            // so the max-ascender own box is the hhea box; the legacy max stands where
            // static metrics are absent.
            double asc = staticMetrics.MeasureWindowsAscender(run, size);
            double desc = staticMetrics.MeasureWindowsDescender(run, size);
            // RV06 line-box probes (Word 16.0): Office per-run line boxes take max(Windows ascender plus descender, hhea box), so the Windows extents join each run candidate; runs whose resolved face requests typographic metrics box the unfloored typo box alone (Abadi pitches track typoFull 1.0698 against hhea 1.3047), and families with Windows extents inside the hhea box resolve bit-identically, as do runs measured without line metrics.
            double measuredRunTypographicBox = 0d;
            bool requestRunTypographicBox = false;
            if (metricsProvider is IDocxTypographicMetricsProvider runTypographic && runTypographic.UseTypographicMetrics(run))
            {
                requestRunTypographicBox = true;
                measuredRunTypographicBox = runTypographic.MeasureTypographicLineHeight(run, size);
            }
            bool skipRunWindowsBox = metricsProvider is null || requestRunTypographicBox;
            double ownBox = (requestRunTypographicBox && measuredRunTypographicBox > 0d) ? measuredRunTypographicBox : ((metricsProvider is null || skipRunWindowsBox) ? hhea : System.Math.Max(hhea, asc + desc));
            if (desc > maxDescPoints)
            {
                maxDescPoints = desc;
            }

            if (asc > maxAscPoints)
            {
                maxAscPoints = asc;
                maxAscOwnBox = ownBox;
                maxAscOwnDesc = desc;
            }
        }

        if (anyTextRun == false)
        {
            return (legacyBase, 0d, null);
        }

        double deficit = maxDescPoints - maxAscOwnDesc;
        double extra = deficit > 0d ? deficit * RelatedStoryDescDeficitSlope : 0d;
        return (maxAscOwnBox, extra, double.IsFinite(maxAscPoints) && maxAscPoints > 0d ? maxAscPoints : null);
    }

    private static bool IsExactLineSpacing(DocxEffectiveParagraphProperties effective)
    {
        return effective.LineSpacingPoints is not null &&
            !string.Equals(effective.Spacing.LineRuleValue, "atLeast", StringComparison.OrdinalIgnoreCase);
    }

    // Word reserves extra top leading on the first line of a list item when the label ascender exceeds the body ascender
    // (style-line probe 2026-09-06: Symbol-bullet first-line gaps pitch 16.32 vs 15.84 body-predicted at 10pt;
    // Calibri-bullet first-line gaps match body prediction, so the excess is label-specific, not per-list).
    private static double ResolveListLabelFirstLineExtraLeading(DocxParagraph paragraph, double fontSize, IDocxTextMeasurer? textMeasurer)
    {
        if (paragraph.ListLabel is null ||
            textMeasurer is not IDocxStaticTextMetricsProvider staticMetrics)
        {
            return 0d;
        }

        if (paragraph.EffectiveProperties.LineSpacingPoints is not null)
        {
            return 0d;
        }

        DocxTextRun? bodyRun = paragraph.Runs.FirstOrDefault();
        DocxTextRun labelRun = CreateListLabelRun(paragraph.ListLabel, bodyRun, fontSize);
        double bodyAscender = staticMetrics.MeasureWindowsAscender(bodyRun, fontSize);
        double labelAscender = staticMetrics.MeasureWindowsAscender(labelRun, labelRun.EffectiveProperties.FontSize);
        return Math.Max(0d, labelAscender - bodyAscender);
    }

    private static double QuantizeTableCellWrappedLineHeight(double lineHeight, int wrappedLineCount)
    {
        double RoundToTwips()
        {
            return Math.Round(lineHeight * 20d, MidpointRounding.AwayFromZero) / 20d;
        }

        return wrappedLineCount > 1 ? RoundToTwips() : lineHeight;
    }

    // Ordinary automatic body text takes its metrics from the runs on this
    // wrapped line. The original paragraph still owns source ranges and layout.
    // List spacing remains paragraph-owned; the label has separate first-line
    // leading. Declared slots, inline objects and unmeasured content keep their
    // existing metric contracts.
    private static bool UsesBodyTextLineMetrics(DocxParagraph paragraph,
        DocxLineHeightProfile profile, IDocxTextMeasurer textMeasurer) =>
        profile.Source == DocxLineHeightSource.BodySingleLineAuto &&
        textMeasurer is IDocxLineMetricsProvider &&
        DocxInlineContent.HasSupportedReferences(paragraph.InlineReferences, paragraph.Runs) &&
        DocxPlainBodyFrame.HasPlainTextContent(paragraph.ListLabel is null ? paragraph : paragraph with { ListLabel = null });

    private static DocxParagraph? GetBodyTextLineMetricParagraph(DocxParagraph paragraph, DocxWrappedTextLine line)
        => GetBodyTextLineMetricParagraph(paragraph, line.RowSpans.Select(span => span.StyleRun));

    private static (DocxParagraph Paragraph, DocxLineHeightProfile Profile, double FontSize) ResolveWrappedBodyLineProfile(
        DocxParagraph paragraph, DocxLineHeightProfile paragraphProfile, double paragraphFontSize,
        DocxWrappedTextLine line, IDocxTextMeasurer textMeasurer, bool useLineMetrics)
    {
        DocxParagraph metricParagraph = useLineMetrics ? GetBodyTextLineMetricParagraph(paragraph, line) ?? paragraph : paragraph;
        double fontSize = ReferenceEquals(metricParagraph, paragraph) ? paragraphFontSize : GetParagraphFontSize(metricParagraph);
        var profile = ReferenceEquals(metricParagraph, paragraph) ? paragraphProfile :
            ResolveLineHeightProfile(metricParagraph, fontSize, textMeasurer);
        if (useLineMetrics && paragraph.ListLabel is null && paragraph.InlineReferences.Count == 0 &&
            profile.EffectiveLineSpacingFactor is > 0d and var factor &&
            textMeasurer is DocxFontPlanTextMeasurer fontPlan &&
            fontPlan.MeasureAgreedBodyLineHeight(line.RowSpans, fontSize, profile.LineHeight / factor) is { } measured)
        {
            profile = profile with { LineHeight = measured * factor, SingleLineHeight = measured };
        }
        return (metricParagraph, ApplyEastAsianLineHeight(metricParagraph, profile, line.RowSpans, textMeasurer), fontSize);
    }

    private static DocxLineHeightProfile ApplyEastAsianLineHeight(DocxParagraph paragraph, DocxLineHeightProfile profile,
        IEnumerable<DocxTextSpan> spans, IDocxTextMeasurer measurer)
    {
        if (profile.EffectiveLineSpacingFactor is not { } factor || paragraph.EffectiveProperties.SnapToGrid == true ||
            measurer is not IDocxLineMetricsProvider metrics)
            return profile;

        double naturalHeight = 0d;
        foreach (DocxTextSpan span in spans)
        {
            if (!span.IsInlineObjectMarker && !string.IsNullOrWhiteSpace(span.Text))
                naturalHeight = Math.Max(naturalHeight, metrics.MeasureEastAsianLineHeight(span.StyleRun, span.Text));
        }

        double height = naturalHeight * factor;
        return double.IsFinite(height) && height > profile.LineHeight
            ? profile with { LineHeight = height, SingleLineHeight = Math.Max(profile.SingleLineHeight ?? 0d, naturalHeight) }
            : profile;
    }

    private static DocxParagraph? GetBodyTextLineMetricParagraph(DocxParagraph paragraph, IEnumerable<DocxTextRun> sourceRuns)
    {
        var runs = sourceRuns.ToArray();
        if (runs.Length == 0) return null;

        // An automatic marker owns its generated run even when it shares an
        // OOXML run with ordinary text. Each row retains only its owned markers
        // and measures their actual runs. Unknown/custom owners stay conservative;
        // original references and annotations are never replaced for painting.
        foreach (var reference in paragraph.InlineReferences)
        {
            if (reference.Kind == DocxRelatedStoryKind.Comment) continue;
            if (!DocxInlineContent.TryGetAutomaticNoteRun(reference, out var marker) ||
                marker.SourceRunIndex < 0 || marker.SourceRunIndex != reference.SourceRunIndex ||
                marker.SourceTextOffsetInRun != reference.TextOffsetInRun ||
                !paragraph.Runs.Any(run => ReferenceEquals(run, marker))) return null;
        }

        bool sameRuns = runs.Length == paragraph.Runs.Count;
        for (int index = 0; sameRuns && index < runs.Length; index++)
            sameRuns = ReferenceEquals(runs[index], paragraph.Runs[index]);
        if (sameRuns) return paragraph;

        return paragraph with { Runs = runs,
            InlineReferences = paragraph.InlineReferences.Where(reference => reference.Kind == DocxRelatedStoryKind.Comment ||
                reference.DisplayRun is { } marker && runs.Any(run => ReferenceEquals(run, marker))).ToArray() };
    }

    private static double ResolveBodyGridAdvance(double naturalHeight, double? bodyGridPitch) =>
        bodyGridPitch is > 0d and var pitch && naturalHeight > 0d && double.IsFinite(naturalHeight)
            ? Math.Max(1d, Math.Ceiling(naturalHeight / pitch - 1e-9)) * pitch : naturalHeight;

    private static bool ShouldMoveParagraphForWidowControl(
        DocxParagraph paragraph,
        IReadOnlyList<DocxWrappedTextLine> lines,
        double cursorY,
        bool useLineMetrics,
        DocxLineHeightProfile paragraphProfile,
        double paragraphFontSize,
        double fallbackLineHeight,
        IDocxTextMeasurer textMeasurer,
        double marginBottom,
        bool hasPageContent,
        CancellationToken cancellationToken,
        bool canSplitTail = false,
        double? bodyGridPitch = null)
    {
        if (!DocxParagraphFragmentPolicy.HasWidowControl(paragraph) ||
            lines.Count <= 1 ||
            !hasPageContent)
        {
            return false;
        }

        double remaining = Math.Max(0d, cursorY - marginBottom);
        int fittingLineCount = 0;
        foreach (var line in lines)
        {
            cancellationToken.ThrowIfCancellationRequested();
            double height = paragraphProfile.Source == DocxLineHeightSource.BodySingleLineAuto
                ? ResolveBodyGridAdvance(ResolveWrappedBodyLineProfile(paragraph, paragraphProfile, paragraphFontSize,
                    line, textMeasurer, useLineMetrics).Profile.LineHeight, bodyGridPitch)
                : fallbackLineHeight;
            if (!FitsLineAdvance(height, remaining)) break;
            remaining -= height;
            fittingLineCount++;
        }
        int takeCount = DocxParagraphFragmentPolicy.ResolveLineCount(paragraph, lines.Count,
            fittingLineCount, deferSingleHead: true);
        return fittingLineCount > 0 && takeCount == 0 || !canSplitTail && takeCount < fittingLineCount;
    }

    private static string NormalizeContextualSpacingStyleId(string? styleId)
    {
        return string.IsNullOrWhiteSpace(styleId) ? string.Empty : styleId;
    }

    internal static bool HasSameContextualSpacingStyle(DocxParagraph? previous, DocxParagraph current,
        bool resolveDefaultStyle = true) =>
        previous is not null &&
        (string.Equals(NormalizeContextualSpacingStyleId(previous.StyleId),
            NormalizeContextualSpacingStyleId(current.StyleId), StringComparison.Ordinal) ||
         resolveDefaultStyle && string.Equals(
            NormalizeContextualSpacingStyleId(previous.StyleId ?? previous.ContextualSpacingDefaultStyleId),
            NormalizeContextualSpacingStyleId(current.StyleId ?? current.ContextualSpacingDefaultStyleId),
            StringComparison.Ordinal));

    internal static string? ResolveTableContextualStyle(DocxParagraph paragraph, string? defaultStyle) =>
        paragraph.StyleResolution.StyleFound ? paragraph.StyleResolution.StyleId : defaultStyle;

    internal static DocxParagraph? ResolveContextualCellBoundaryParagraph(DocxTableCell cell, bool first)
    {
        if (cell.Revisions.Count != 0 || !cell.HasHorizontalTextDirection || cell.HideEndCellMark) return null;
        var elements = DocxTableCellContent.GetBodyElements(cell);
        DocxBodyElement? boundary = first ? elements.FirstOrDefault() : elements.LastOrDefault();
        return boundary is DocxParagraphElement { Revisions.Count: 0, Paragraph: { } paragraph } &&
            !paragraph.PageBreakBefore && !paragraph.HasStyleSeparator && !paragraph.HasDeletedParagraphMark &&
            IsPlainContextualSpacingParagraph(paragraph) ? paragraph : null;
    }

    internal static bool HasDistanceBasedParagraphSpacing(DocxParagraph paragraph) =>
        double.IsFinite(paragraph.SpacingBeforePoints) && double.IsFinite(paragraph.SpacingAfterPoints) &&
        paragraph.SpacingBeforePoints >= 0d && paragraph.SpacingAfterPoints >= 0d &&
        HasDistanceBasedSpacing(paragraph.Spacing.BeforeLinesValue, paragraph.Spacing.BeforeAutoSpacingValue) &&
        HasDistanceBasedSpacing(paragraph.Spacing.AfterLinesValue, paragraph.Spacing.AfterAutoSpacingValue);

    private static bool HasDistanceBasedSpacing(string? lines, string? automatic) =>
        lines is null && (automatic is null || OoxBoolean.IsOff(automatic));

    // Navigation ranges do not own paragraph spacing. Their run formatting is
    // measured normally; callers retain their content/clip/ownership contracts.
    internal static bool IsPlainContextualSpacingParagraph(DocxParagraph paragraph,
        bool allowSourceAffinedImages = false, bool measuredTextInsertions = false) =>
        paragraph.InlineTextBoxes.Count == 0 &&
        HasStableContextualSpacingSource(paragraph, allowSourceAffinedImages, measuredTextInsertions);

    private static bool HasStableContextualSpacingSource(DocxParagraph paragraph,
        bool allowSourceAffinedImages, bool measuredTextInsertions = false) =>
        HasDistanceBasedParagraphSpacing(paragraph) &&
        // Source-affined pictures own spacing without requiring adjacent text.
        // Measured-content callers still prove the complete painted frames.
        (paragraph.Images.Count == 0 || allowSourceAffinedImages &&
            paragraph.Images.All(i => i.SourceRunIndex >= 0 && i.Revisions.Count == 0 &&
                double.IsFinite(i.WidthPoints) && i.WidthPoints > 0d &&
                double.IsFinite(i.HeightPoints) && i.HeightPoints > 0d)) &&
        DocxInlineContent.HasCounterFieldResults(paragraph.FieldReferences, paragraph.Runs) &&
        paragraph.CommentRanges.Count == 0 && (paragraph.Revisions.Count == 0 || measuredTextInsertions) &&
        !DocxInlineContent.HasContentRevisionRanges(paragraph) &&
        paragraph.ListLabel is null &&
        paragraph.Runs.All(r => !r.Text.Contains('\n') && !r.Text.Contains('\r') && !r.Text.Contains('\t'));

    private static DocxParagraphSpacingProfile ResolveExplicitPageStartSpacing(
        DocxParagraphSpacingProfile spacing, DocxBreakSourceKind breakKind, double precedingAfter,
        bool modernPageStartInSameSection, double? followingParagraphBeforeSpacing)
    {
        // Word 2013+ also consumes the whole before-gap at a paragraph page
        // break inside the same section. Earlier modes retain the difference.
        // Keep authored before/after metadata; only consumed advance changes.
        return breakKind switch
        {
            DocxBreakSourceKind.RunBreak => spacing with
            {
                AppliedBeforeSpacing = followingParagraphBeforeSpacing ?? 0d,
                ParagraphBeforeSpacing = followingParagraphBeforeSpacing ?? spacing.ParagraphBeforeSpacing,
                PendingAfterSpacing = 0d
            },
            DocxBreakSourceKind.PageBreakBefore => spacing with
            {
                AppliedBeforeSpacing = modernPageStartInSameSection ? 0d : Math.Max(0d, spacing.ParagraphBeforeSpacing - precedingAfter),
                PendingAfterSpacing = 0d
            },
            _ => spacing
        };
    }

    private static DocxParagraphSpacingProfile ResolveParagraphSpacingProfile(
        DocxParagraph? previousParagraph,
        DocxParagraph paragraph,
        double pendingAfterSpacing,
        double spacingScale,
        bool resolveContextualContributions = true,
        bool allowSourceAffinedImages = false,
        bool sharesTableBoundaryStyle = false,
        bool atFrameStart = false,
        bool atFrameEnd = false)
    {
        DocxEffectiveParagraphProperties effective = paragraph.EffectiveProperties;
        // Inline boxes keep their existing spacing arithmetic. Their presence
        // does not change the resolved paragraph style at a stable boundary.
        bool stableBoundary = resolveContextualContributions && previousParagraph is not null &&
            HasStableContextualSpacingSource(previousParagraph, allowSourceAffinedImages) &&
            HasStableContextualSpacingSource(paragraph, allowSourceAffinedImages);
        bool sameStyle = sharesTableBoundaryStyle || HasSameContextualSpacingStyle(previousParagraph, paragraph,
            resolveDefaultStyle: stableBoundary);
        bool suppressBefore = sameStyle && effective.Spacing.ContextualSpacing == true;
        bool suppressAfter = sameStyle && previousParagraph?.Spacing.ContextualSpacing == true;
        bool admitted = sharesTableBoundaryStyle || stableBoundary && sameStyle &&
            previousParagraph!.InlineTextBoxes.Count == 0 && paragraph.InlineTextBoxes.Count == 0;
        double spacingBefore = effective.SpacingBeforePoints * spacingScale;
        double spacingAfter = effective.SpacingAfterPoints * spacingScale;
        double previousAfter = pendingAfterSpacing;
        double currentBefore = spacingBefore;
        if (paragraph.SpacingMode == DocxParagraphSpacingMode.HtmlAutomatic)
        {
            bool sharesList = paragraph.ListLabel?.AbstractNumberId is { } abstractNumberId &&
                previousParagraph?.ListLabel?.AbstractNumberId == abstractNumberId;
            if (sharesList && OoxBoolean.IsTrue(previousParagraph?.Spacing.AfterAutoSpacingValue)) previousAfter = 0d;
            if ((atFrameStart || sharesList) && OoxBoolean.IsTrue(effective.Spacing.BeforeAutoSpacingValue)) currentBefore = 0d;
            if (atFrameEnd && OoxBoolean.IsTrue(effective.Spacing.AfterAutoSpacingValue)) spacingAfter = 0d;
        }

        // Collapse the ordinary gap before contextual suppression. The
        // compatibility setting keeps the two explicit contributions.
        bool additive = paragraph.SpacingMode == DocxParagraphSpacingMode.Additive;
        double beforeContribution = additive ? currentBefore : Math.Max(0d, currentBefore - previousAfter);
        double ordinaryGap = additive ? previousAfter + currentBefore : Math.Max(previousAfter, currentBefore);
        double appliedBefore = !admitted || !suppressBefore && !suppressAfter
            ? (suppressBefore ? 0d : ordinaryGap)
            : (suppressAfter ? 0d : previousAfter) + (suppressBefore ? 0d : beforeContribution);
        return new DocxParagraphSpacingProfile(
            pendingAfterSpacing,
            spacingBefore,
            spacingAfter,
            appliedBefore,
            admitted ? suppressBefore || suppressAfter : suppressBefore);
    }

    private static bool ShouldScaleExactBodyAdvance(DocxParagraph paragraph, DocxLineHeightProfile profile, double fontSize)
    {
        if (profile.Source != DocxLineHeightSource.ExactLineSpacing ||
            paragraph.Images.Count != 0 || paragraph.InlineTextBoxes.Count != 0) return false;
        // Use the font size actually painted by the shared script metrics.
        // A superscript's unscaled base size must not change paragraph capacity.
        double renderedFontSize = DocxLineMetrics.GetMetricRuns(paragraph).Select(run =>
            DocxVerticalAlignMetrics.ResolveFontSize(run.EffectiveProperties.FontSize, run)).DefaultIfEmpty(fontSize).Max();
        return profile.LineHeight > renderedFontSize;
    }

    private static double EstimateKeepChainHeight(
        IReadOnlyList<DocxBodyElement> elements,
        IReadOnlyList<int> keepBlocks,
        DocxParagraph paragraph,
        double availableWidth,
        IDocxTextMeasurer textMeasurer,
        double defaultTabStopPoints,
        DocxPageNumber? pageNumber,
        double paragraphSpacingScale,
        bool scaleExactBodyAdvances,
        double availableHeight,
        double pageContentHeight,
        bool allowAutomaticMinimumGridPlacement,
        CancellationToken cancellationToken, bool allowLegacyTableKeepFlow, out bool flowsThroughLegacyTable,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null, int? pageCount = null,
        bool scaleMinimumBodyAdvances = false, bool fitStandaloneBodyPictures = false, bool allowJustifiedSpaceCompression = false,
        bool unobstructedBodyFlow = false, bool allowSpacedDisplayWrap = false, double? physicalPageWidth = null,
        bool allowSplitKeepFollower = false)
    {
        flowsThroughLegacyTable = false;
        bool canFlowThroughTable = allowLegacyTableKeepFlow && IsPlainKeepChainParagraph(paragraph);
        bool canKeepOpening = allowSplitKeepFollower && unobstructedBodyFlow &&
            keepBlocks is [var first, var second] && second == first + 1 &&
            paragraph.KeepRules.KeepLines == true && HasIndependentKeepTextFrame(paragraph);
        double height = ParagraphHeight(paragraph);
        for (int index = 1; index < keepBlocks.Count; index++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxBodyElement next = elements[keepBlocks[index]];
            if (next is DocxParagraphElement nextParagraph)
            {
                canFlowThroughTable = canFlowThroughTable && IsPlainKeepChainParagraph(nextParagraph.Paragraph);
                DocxParagraphSpacingProfile spacingProfile = ResolveParagraphSpacingProfile(
                    paragraph,
                    nextParagraph.Paragraph,
                    paragraph.EffectiveProperties.SpacingAfterPoints * paragraphSpacingScale,
                    paragraphSpacingScale);
                height += spacingProfile.AppliedBeforeSpacing;
                var follower = nextParagraph.Paragraph;
                double? followerCapacity = canKeepOpening && follower.KeepRules is { KeepLines: not true, KeepNext: not true } &&
                    HasIndependentKeepTextFrame(follower) ? availableHeight - height : null;
                height += ParagraphHeight(follower, followerCapacity);
                paragraph = nextParagraph.Paragraph;
                continue;
            }

            if (next is DocxTableElement nextTable && nextTable.Table.Rows.FirstOrDefault()?.PageBreakBefore != true)
            {
                height += paragraph.EffectiveProperties.SpacingAfterPoints * paragraphSpacingScale;
                height += EstimateFirstTableRowHeight(nextTable.Table, availableHeight - height, pageContentHeight - height,
                    out flowsThroughLegacyTable);
            }

            break;
        }

        return height;

        double ParagraphHeight(DocxParagraph value, double? openingCapacity = null)
        {
            if (DocxMathParagraphPolicy.NeedsOrderedInlineLayout(value, mathEquations))
            {
                double inlineSize = GetParagraphFontSize(value);
                double inlineHeight = ResolveLineHeightProfile(value, inlineSize, textMeasurer).LineHeight;
                double inlineInset = ResolveOrderedBodyBaselineInset(value, inlineSize, inlineHeight, textMeasurer);
                double right = GetParagraphRightInset(value, paragraphSpacingScale);
                double first = Math.Max(1d, availableWidth - right -
                    GetParagraphFirstLineTextStartOffset(value, inlineSize, textMeasurer, paragraphSpacingScale, defaultTabStopPoints));
                double next = Math.Max(1d, availableWidth - right - GetParagraphTextStartOffset(value, paragraphSpacingScale));
                if (TryMeasureOrderedInlineContent(value, mathEquations, textMeasurer, inlineSize, first, next,
                    inlineInset, inlineHeight, paragraphSpacingScale, cancellationToken, out var measured,
                    physicalTextBaselineInset: DocxPlainBodyFrame.HasFixedLineFlow(value) ? inlineInset * paragraphSpacingScale : null,
                    defaultTabStopPoints: defaultTabStopPoints, pageNumber: pageNumber, pageCount: pageCount,
                    fitStandaloneBodyPictures: fitStandaloneBodyPictures,
                    inlinePicturePositionFlow: unobstructedBodyFlow
                        ? DocxInlinePicturePositionFlow.ContentDriven : DocxInlinePicturePositionFlow.Disabled))
                    return measured.Sum(line => ResolveOrderedBodyLine(value, line, textMeasurer,
                        paragraphSpacingScale, inlineInset).Line.OccupiedHeight);
            }
            double regular = EstimateParagraphContentHeight(value, availableWidth, textMeasurer, defaultTabStopPoints, pageNumber,
                paragraphSpacingScale, scaleExactBodyAdvances, scaleMinimumBodyAdvances, cancellationToken,
                mathEquations: mathEquations, pageCount: pageCount, allowJustifiedSpaceCompression: allowJustifiedSpaceCompression,
                wrapDefaultTabsAtEdge: unobstructedBodyFlow, openingCapacity: openingCapacity);
            if (!TryGetSinglePreparedMath(value, mathEquations, out DocxPreparedMathParagraph? math)) { return regular; }
            if (DocxMathParagraphPolicy.GetStandaloneRow(value) is not null)
                return TryFitBodyDisplayMath(value, math, availableWidth, paragraphSpacingScale, pageContentHeight,
                    allowSpacedDisplayWrap, cancellationToken, out var display) ? display.LineHeight * paragraphSpacingScale : regular;
            double size = GetParagraphFontSize(value);
            double firstWidth = Math.Max(1d, availableWidth - GetParagraphFirstLineTextStartOffset(value, size, textMeasurer, paragraphSpacingScale, defaultTabStopPoints) - GetParagraphRightInset(value, paragraphSpacingScale));
            double nextWidth = Math.Max(1d, availableWidth - GetParagraphTextStartOffset(value, paragraphSpacingScale) - GetParagraphRightInset(value, paragraphSpacingScale));
            IReadOnlyList<DocxTextSpan> spans = CreateTextSpans(value.Runs, pageNumber, null);
            var tabStops = ScaleTabStopPositions(value.TabStops, paragraphSpacingScale);
            DocxWrappedTextLine[] lines = WrapTextLines(spans, firstWidth, nextWidth, size, textMeasurer,
                tabStops, defaultTabStopPoints * paragraphSpacingScale, ShouldAllowCharacterLevelWordWrap(value), pageNumber,
                cancellationToken, firstLineTabStops: ResolveFirstLineHangingTabStops(value, tabStops, paragraphSpacingScale)).ToArray();
            int proseLineCount = lines.Length;
            if (WrapInlineMath(value, math, spans, ref lines, firstWidth, nextWidth, size, textMeasurer, paragraphSpacingScale,
                defaultTabStopPoints, pageNumber ?? 1, cancellationToken) is null) { return regular; }
            double lineHeight = ResolveLineHeightProfile(value, size, textMeasurer).LineHeight;
            var expansion = ResolveInlineMathExpansion(math, size, lineHeight, lineHeight, paragraphSpacingScale, IsExactLineSpacing(value.EffectiveProperties));
            return regular + (lines.Length - proseLineCount) * lineHeight + expansion.Above + expansion.Below;
        }

        static bool HasIndependentKeepTextFrame(DocxParagraph value) =>
            IsPlainKeepChainParagraph(value) && value.InlineReferences.Count == 0 &&
            !value.HasParagraphBorders && HasDistanceBasedParagraphSpacing(value);

        double EstimateFirstTableRowHeight(DocxTable table, double remainingHeight, double freshHeight, out bool continues)
        {
            continues = false;
            DocxTableRow? row = table.Rows.FirstOrDefault();
            if (row is null)
            {
                return 0d;
            }

            // Use the same complete-frame admission and occupied row extent as
            // body layout. Fragmented/complex tables keep that frame's fallback.
            DocxTableLayoutFrame frame = CreateTableLayoutFrame(table,
                tableIndex: -1, sourceBlockIndex: -1, x: 0d, availableWidth,
                pageContentHeight: double.MaxValue / 4d, textMeasurer, defaultTabStopPoints,
                cancellationToken, pageNumber, pageCount: pageCount, paragraphSpacingScale,
                adjustAlignedMinimumMargins: true, alignedMinimumAvailableHeight: Math.Max(0d, remainingHeight),
                allowAutomaticMinimumGridPlacement: allowAutomaticMinimumGridPlacement,
                mathEquations: mathEquations, physicalPageWidth: physicalPageWidth, isBodyTable: true);
            if (canFlowThroughTable && frame.RowHeights[0] <= remainingHeight &&
                TryMeasureFullyLinkedExactTable(table, frame.RowHeights, cancellationToken, out double tableHeight))
            {
                // In legacy Word modes, an earlier paragraph chain that is
                // longer than a fresh page can flow through fully linked rows.
                // There must be a real split available at the current edge.
                continues = tableHeight <= pageContentHeight && tableHeight > freshHeight && tableHeight > remainingHeight;
            }
            return ResolveInitialTableRowGroupHeight(table, frame.RowHeights, freshHeight, cancellationToken);
        }
    }

    private static bool IsPlainKeepChainParagraph(DocxParagraph paragraph) =>
        !paragraph.PageBreakBefore && !paragraph.HasStyleSeparator && DocxPlainBodyFrame.IsPlainParagraph(paragraph);

    private static bool FitsMathDisplayWidth(DocxParagraph paragraph, DocxPreparedMathParagraph math, double width, double scale) =>
        math.Box.Width * scale <= width - GetParagraphTextStartOffset(paragraph, scale) - GetParagraphRightInset(paragraph, scale);

    private static bool TryFitBodyDisplayMath(DocxParagraph paragraph, DocxPreparedMathParagraph candidate,
        double width, double scale, double pageHeight, bool allowWrap, CancellationToken token,
        [NotNullWhen(true)] out DocxPreparedMathParagraph? math)
    {
        math = null;
        if (FitsMathDisplayWidth(paragraph, candidate, width, scale))
        {
            math = candidate;
            return true;
        }
        double textWidth = width - GetParagraphTextStartOffset(paragraph, scale) - GetParagraphRightInset(paragraph, scale);
        if (!allowWrap || textWidth <= 0d || paragraph.LineSpacingPoints is not null ||
            !DocxMathParagraphPolicy.TryGetDisplayLineSpacingFactor(paragraph, out double factor) ||
            !DocxMathLayout.TryWrapSpacedDisplayGroups(candidate, textWidth / scale, factor, token, out var wrapped) ||
            wrapped is null || wrapped.LineHeight * scale > pageHeight)
            return false;
        math = wrapped;
        return true;
    }

    internal static List<int> KeepChainBlockIndexes(IReadOnlyList<DocxBodyElement> elements, int elementIndex,
        CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var chain = new List<int> { elementIndex };
        if (elements[elementIndex] is not DocxParagraphElement paragraphElement)
        {
            return chain;
        }

        DocxParagraph paragraph = paragraphElement.Paragraph;
        int nextSearchIndex = elementIndex + 1;
        while (paragraph.EffectiveProperties.KeepRules.KeepNext == true &&
            TryFindNextKeepTarget(elements, nextSearchIndex, out int nextIndex, out DocxBodyElement? next))
        {
            cancellationToken.ThrowIfCancellationRequested();
            chain.Add(nextIndex);
            if (next is not DocxParagraphElement nextParagraph)
            {
                break;
            }

            paragraph = nextParagraph.Paragraph;
            nextSearchIndex = nextIndex + 1;
        }

        return chain;
    }

    private static bool TryFindNextKeepTarget(IReadOnlyList<DocxBodyElement> elements, int startIndex, out int targetIndex, out DocxBodyElement? target)
    {
        for (int i = startIndex; i < elements.Count; i++)
        {
            if (elements[i] is DocxParagraphElement or DocxTableElement)
            {
                targetIndex = i;
                target = elements[i];
                return true;
            }

            if (elements[i] is DocxPageBreakElement or DocxManualBreakElement or DocxSectionBreakElement)
            {
                break;
            }
        }

        targetIndex = -1;
        target = null;
        return false;
    }

    private static double EstimateParagraphContentHeight(DocxParagraph paragraph, double availableWidth, IDocxTextMeasurer textMeasurer, double defaultTabStopPoints, DocxPageNumber? pageNumber, double fixedScale, bool scaleExactBodyAdvances,
        bool scaleMinimumBodyAdvances = false, CancellationToken cancellationToken = default,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? mathEquations = null, int? pageCount = null,
        bool allowJustifiedSpaceCompression = false, bool wrapDefaultTabsAtEdge = false,
        bool requireCompleteTextWidth = false, double? rightInkLimit = null, double? openingCapacity = null)
    {
        double height = 0d;
        double fontSize = GetParagraphFontSize(paragraph);
        double minimumScale = scaleMinimumBodyAdvances && DocxMinimumBodyLineLeading.HasSupportedPrintedSource(paragraph, cancellationToken)
            ? fixedScale : 1d;
        DocxLineHeightProfile profile = ResolveLineHeightProfile(paragraph, fontSize, textMeasurer, minimumScale: minimumScale);
        double? bodyGridPitch = fixedScale == 1d ? paragraph.CharacterGridLinePitch : null;
        double lineHeight = scaleExactBodyAdvances && ShouldScaleExactBodyAdvance(paragraph, profile, fontSize)
            ? profile.LineHeight * fixedScale : ResolveBodyGridAdvance(profile.LineHeight, bodyGridPitch);
        IReadOnlyList<DocxTextSpan> textSpans = CreateTextSpans(paragraph.Runs, pageNumber, pageCount);
        DocxMidLinePlan? imagePlan = null;
        if (textSpans.Count != 0)
        {
            bool useLineMetrics = UsesBodyTextLineMetrics(paragraph, profile, textMeasurer);
            double textStartOffset = ResolveParagraphFirstLineOffsets(paragraph, fontSize, textMeasurer, fixedScale,
                defaultTabStopPoints, alignBodyListMarker: true).Text;
            double firstParagraphWidth = Math.Max(1d, availableWidth - textStartOffset - GetParagraphRightInset(paragraph, fixedScale));
            double continuationParagraphWidth = Math.Max(1d, availableWidth - GetParagraphTextStartOffset(paragraph, fixedScale) - GetParagraphRightInset(paragraph, fixedScale));
            var tabStops = ResolveBodyTabStops(paragraph, fixedScale);
            var lines = WrapTextLines(textSpans, firstParagraphWidth, continuationParagraphWidth, fontSize, textMeasurer,
                tabStops, defaultTabStopPoints * fixedScale,
                allowOverwideTokenBreaks: ShouldAllowCharacterLevelWordWrap(paragraph), dynamicFieldPageNumber: pageNumber,
                cancellationToken: cancellationToken, inlineImageWidths: ResolveInlineImageWrapWidths(paragraph, textSpans, fixedScale),
                sourceParagraph: paragraph, firstLineTabStops: ResolveFirstLineHangingTabStops(paragraph, tabStops, fixedScale),
                allowJustifiedSpaceCompression: allowJustifiedSpaceCompression, unobstructedBodyFlow: wrapDefaultTabsAtEdge).ToArray();
            // Keep admission consumes the same occupied picture lines as body
            // placement, including the maximum expansion of adjacent pictures.
            // Exact fallback overhangs retain their conservative admission until
            // their picture/line contract has independent qualification.
            if (lines.Length != 0 && !IsExactLineSpacing(paragraph.EffectiveProperties))
                imagePlan = CreateMidLinePlan(paragraph, textSpans, lines, firstParagraphWidth, continuationParagraphWidth,
                    DocxLineMetrics.ResolveBodyBaselineOffset(fontSize, profile.LineHeight, hasExplicitLineSpacing: false),
                    fixedScale, textMeasurer);
            int minimumHead = openingCapacity.HasValue && DocxParagraphFragmentPolicy.HasWidowControl(paragraph) ? 2 : 1;
            int openingLines = openingCapacity.HasValue && minimumHead < lines.Length
                ? DocxParagraphFragmentPolicy.ResolveLineCount(paragraph, lines.Length, minimumHead, deferSingleHead: true) : 0;
            double openingHeight = 0d;
            if (lines.Length != 0) height += ResolveListLabelFirstLineExtraLeading(paragraph, fontSize, textMeasurer);
            for (int index = 0; index < lines.Length; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (requireCompleteTextWidth || rightInkLimit.HasValue)
                {
                    var spans = lines[index].Spans;
                    double drawableWidth = MeasureDrawableTextSpansForLayout(spans, fontSize, textMeasurer,
                        lines[index].TabStopsOverride ?? tabStops, defaultTabStopPoints * fixedScale, pageNumber);
                    if (!FitsLineAdvance(drawableWidth, index == 0 ? firstParagraphWidth : continuationParagraphWidth))
                        return double.PositiveInfinity;
                    if (rightInkLimit is double limit)
                    {
                        if (textMeasurer is not DocxFontPlanTextMeasurer fontPlan) return double.PositiveInfinity;
                        double reach = 0d;
                        foreach (var span in spans)
                        {
                            if (string.IsNullOrWhiteSpace(span.Text)) continue;
                            if (!fontPlan.TryMeasurePlainTextInkRightReach(span, out double ink))
                                return double.PositiveInfinity;
                            reach = Math.Max(reach, ink);
                        }
                        // Every glyph origin is within this left-aligned line's occupied
                        // advance. Include the largest measured reach from a glyph origin
                        // so trailing ink cannot extend into foreground rectangle paint.
                        double lineStart = index == 0 ? textStartOffset : GetParagraphTextStartOffset(paragraph, fixedScale);
                        if (lineStart + drawableWidth + reach > limit) return double.PositiveInfinity;
                    }
                }
                height += profile.Source == DocxLineHeightSource.BodySingleLineAuto
                    ? ResolveBodyGridAdvance(ResolveWrappedBodyLineProfile(paragraph, profile, fontSize, lines[index],
                        textMeasurer, useLineMetrics).Profile.LineHeight, bodyGridPitch)
                    : lineHeight;
                height += (imagePlan?.ShiftAboveHeights[index] ?? 0d) + (imagePlan?.ExtraBelow(index) ?? 0d);
                if (index + 1 == openingLines) openingHeight = height;
            }
            if (openingCapacity is double capacity && height > capacity && openingHeight > 0d && openingHeight <= capacity)
                return openingHeight;
        }
        else if (paragraph.Images.Count == 0 && paragraph.InlineTextBoxes.Count == 0)
        {
            height += lineHeight;
        }

        for (int index = 0; index < paragraph.Images.Count; index++)
        {
            if (imagePlan?.PlacedMask[index] == true) continue;
            DocxInlineImage image = paragraph.Images[index];
            var (imageWidth, imageHeight) = ResolveInlineImageSize(image, availableWidth, fixedScale);

            height += imageHeight;
        }

        foreach (DocxInlineTextBox textBox in paragraph.InlineTextBoxes)
        {
            // Keep admission owns the same complete frame that body placement paints.
            DocxInlineTextBoxLayout? measuredBox = CreateInlineTextBoxLayout(
                textBox, sourceBlockIndex: null, 0d, availableWidth, 0d,
                paragraph.EffectiveProperties.Alignment, textMeasurer, defaultTabStopPoints,
                fixedScale, pageNumber ?? 1, cancellationToken,
                mathEquations: mathEquations, pageCount: pageCount);
            height += measuredBox?.BoxHeight ?? 0d;
        }

        return height;
    }

    // W6-a1: fixed horizontal text offsets join scaled space; fixedScale reuses the
    // layout spacing scale (identical in every mode).
    private static double GetParagraphTextStartOffset(DocxParagraph paragraph, double fixedScale)
    {
        return Math.Max(0d, paragraph.ResolveLeftIndent(paragraph.ListLabel?.Indent).Points ?? 0d) * fixedScale;
    }

    private static double GetParagraphFirstLineTextStartOffset(DocxParagraph paragraph, double fontSize,
        IDocxTextMeasurer? textMeasurer, double fixedScale, double defaultTabStopPoints) =>
        ResolveParagraphFirstLineOffsets(paragraph, fontSize, textMeasurer, fixedScale, defaultTabStopPoints).Text;

    private static (double Text, double Label) ResolveParagraphFirstLineOffsets(DocxParagraph paragraph, double fontSize,
        IDocxTextMeasurer? textMeasurer, double fixedScale, double defaultTabStopPoints, bool alignBodyListMarker = false)
    {
        if (paragraph.ListLabel is not { } label || textMeasurer is null)
            return (GetParagraphFirstLineIndentOffset(paragraph, fixedScale), 0d);

        double anchor = GetParagraphLabelStartOffset(paragraph, fixedScale);
        double labelWidth = MeasureListLabel(label, paragraph.Runs.FirstOrDefault(), fontSize, textMeasurer);
        bool alignsRight = alignBodyListMarker &&
            (OoxXml.TrimXmlToken(label.JustificationValue) is "right" or "end") &&
            !label.RightToLeft && label.NumberingChange is null && label.DecorationSource?.Revision is null &&
            paragraph.Revisions.Count == 0 && !DocxInlineContent.HasContentRevisionRanges(paragraph) &&
            paragraph.Equations.Count == 0 && paragraph.Images.Count == 0 && paragraph.InlineTextBoxes.Count == 0;
        double labelStart = alignsRight ? anchor - labelWidth : anchor;
        double labelEnd = alignsRight ? anchor : anchor + labelWidth;

        bool IsNumberingTabSuffix(DocxListLabel label)
        {
            return string.IsNullOrEmpty(label.SuffixValue) ||
                label.SuffixValue.Equals("tab", StringComparison.OrdinalIgnoreCase);
        }

        bool IsNumberingSpaceSuffix(DocxListLabel label)
        {
            return label.SuffixValue.Equals("space", StringComparison.OrdinalIgnoreCase);
        }

        if (IsNumberingTabSuffix(label))
        {
            var (left, firstLine, _) = ResolveListStartIndent(paragraph, label.Indent);
            double textStart = Math.Max(0d, left + firstLine) * fixedScale;
            double preferred = Math.Max(textStart, GetNumberingTabPosition() ?? 0d);
            // The suffix follows the measured right edge of the painted marker.
            double text = labelEnd < preferred - .001d ? preferred : Math.Max(preferred,
                ResolveNextTabStop(labelEnd, ScaleTabStopPositions(paragraph.TabStops, fixedScale),
                    defaultTabStopPoints * fixedScale).PositionPoints);
            return (text, labelStart);
        }

        double gap = IsNumberingSpaceSuffix(label)
            ? textMeasurer.MeasureText(paragraph.Runs.FirstOrDefault(), " ", fontSize)
            : 0d;
        return (Math.Max(0d, labelEnd + gap), labelStart);

        double? GetNumberingTabPosition()
        {
            double? paragraphNumberingTab = paragraph.EffectiveProperties.TabStops
                .Where(tab => tab.Kind == DocxTabStopKind.Numbering)
                .Select(tab => tab.PositionPoints)
                .FirstOrDefault(position => position is not null);
            return (paragraphNumberingTab ?? paragraph.ListLabel?.Indent.NumberingTabPositionPoints) * fixedScale;
        }
    }

    private static double GetParagraphLabelStartOffset(DocxParagraph paragraph, double fixedScale)
    {
        if (paragraph.ListLabel is null)
        {
            return 0d;
        }

        var (left, firstLine, hanging) = ResolveListStartIndent(paragraph, paragraph.ListLabel.Indent);
        return Math.Max(0d, left - hanging + firstLine) * fixedScale;
    }

    private static (double Left, double FirstLine, double Hanging) ResolveListStartIndent(
        DocxParagraph paragraph, DocxNumberingIndent listIndent)
    {
        var (firstLine, hanging) = paragraph.ResolveListFirstLineIndent(listIndent);
        return (paragraph.ResolveLeftIndent(listIndent).Points ?? 0d, firstLine, hanging);
    }

    private static double GetParagraphStartOffset(DocxParagraph paragraph, double fixedScale)
    {
        return paragraph.ListLabel is null
            ? GetParagraphFirstLineIndentOffset(paragraph, fixedScale)
            : GetParagraphLabelStartOffset(paragraph, fixedScale);
    }

    private static double GetParagraphRightInset(DocxParagraph paragraph, double fixedScale)
    {
        return (paragraph.ResolveRightIndent(paragraph.ListLabel?.Indent).Points ?? 0d) * fixedScale;
    }

    private static double GetParagraphFirstLineIndentOffset(DocxParagraph paragraph, double fixedScale)
    {
        DocxParagraphIndent indent = paragraph.EffectiveProperties.Indent;
        double left = paragraph.ResolveLeftIndent(numberingIndent: null).Points ?? 0d;
        double firstLine = indent.FirstLinePoints ?? 0d;
        double hanging = indent.HangingPoints ?? 0d;
        return Math.Max(0d, left + firstLine - hanging) * fixedScale;
    }

    private static DocxParagraphLineShape CreateParagraphLineShape(
        DocxParagraph paragraph,
        DocxWrappedTextLine line,
        DocxTextRun firstRun,
        bool firstLine,
        bool finalWrappedLine,
        double labelX,
        double lineX,
        double paragraphWidth,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        DocxPageNumber? dynamicFieldPageNumber,
        double lineImageWidth = 0d,
        double? leadingTabAdvance = null)
    {
        tabStops = line.TabStopsOverride ?? tabStops;
        double lineWidth = MeasureTextSpansForLayout(line.Spans, fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber);
        double drawableLineWidth = MeasureDrawableTextSpansForLayout(line.Spans, fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber);
        bool justifyLine = leadingTabAdvance is null && (paragraph.ListLabel is null || !firstLine) &&
            ShouldJustifyTextLine(paragraph.EffectiveProperties.Alignment, finalWrappedLine, drawableLineWidth, paragraphWidth, line.Spans);
        IReadOnlyList<DocxTextSegmentLayout> segments = firstLine && paragraph.ListLabel is not null
            ? CreateNumberedLineSegments(paragraph.ListLabel, line.Spans, firstRun)
            : justifyLine
                ? CreateJustifiedTextSegments(line.Spans, lineX, drawableLineWidth, paragraphWidth, lineImageWidth, fontSize, textMeasurer, tabStops, defaultTabStopPoints)
                : CreateTextSegments(line.Spans, lineX + (leadingTabAdvance ?? 0d), fontSize, textMeasurer, tabStops, defaultTabStopPoints);
        double effectiveX = firstLine && paragraph.ListLabel is not null ? labelX : lineX;
        double effectiveWidth = firstLine && paragraph.ListLabel is not null
            ? Math.Max(lineX + lineWidth, labelX + MeasureListLabel(paragraph.ListLabel, firstRun, fontSize, textMeasurer)) - labelX
            : justifyLine
                ? paragraphWidth
                : lineWidth + (leadingTabAdvance ?? 0d);
        string GetListLabelTextSeparator(DocxListLabel label)
        {
            return label.SuffixValue switch
            {
                "nothing" => string.Empty,
                "space" => " ",
                _ => "\t"
            };
        }

        string text = firstLine && paragraph.ListLabel is not null
            ? paragraph.ListLabel.DisplayText + GetListLabelTextSeparator(paragraph.ListLabel) + line.Text
            : line.Text;
        return new DocxParagraphLineShape(text, effectiveX, effectiveWidth, segments);

        IReadOnlyList<DocxTextSegmentLayout> CreateNumberedLineSegments(DocxListLabel label, IReadOnlyList<DocxTextSpan> lineSpans, DocxTextRun styleRun)
        {
            var numberedSegments = CreateListLabelSegments(label, styleRun, fontSize, labelX, textMeasurer, lineX).ToList();
            numberedSegments.AddRange(CreateTextSegments(lineSpans, lineX, fontSize, textMeasurer, tabStops, defaultTabStopPoints));
            return numberedSegments;
        }
    }

    private static IReadOnlyList<DocxTextSegmentLayout> CreateListLabelSegments(
        DocxListLabel label, DocxTextRun styleRun, double fontSize, double labelX,
        IDocxTextMeasurer textMeasurer, double textStartX)
    {
        DocxTextRun labelRun = CreateListLabelRun(label, styleRun, fontSize);
        var segments = new List<DocxTextSegmentLayout>();
        double cursor = labelX;
        if (label.NumberingChange is { } change)
            AddLabel(CreatePreviousListLabelRun(labelRun, change.PreviousText), DocxTextSegmentRole.NumberingChange);
        AddLabel(labelRun, label.NumberingChange is null ? DocxTextSegmentRole.ListLabel : DocxTextSegmentRole.NumberingChange);
        if (!label.SuffixValue.Equals("nothing", StringComparison.OrdinalIgnoreCase))
        {
            bool ownsReviewPrefix = label.NumberingChange is not null ||
                label.DecorationSource is { Revision.Kind: DocxRevisionKind.Insertion, Underline: true };
            DocxTextRun separatorRun = ownsReviewPrefix ? labelRun : ResolveListLabelBaseRun(label, styleRun)!;
            double separatorSize = separatorRun.EffectiveProperties.FontSize;
            double width = textMeasurer.MeasureText(separatorRun, " ", separatorSize);
            if (ownsReviewPrefix) width = Math.Max(0d, textStartX - cursor);
            segments.Add(new(" ", separatorRun, cursor, width, separatorSize,
                SourceTextRunIndex: -1, BaselineOffsetY: 0d, PdfCharacterSpacing: 0d,
                PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.None,
                CompensatePdfCharacterSpacing: true, SourceTextOffsetInRun: 0,
                Role: label.NumberingChange is null ? DocxTextSegmentRole.ListSeparator : DocxTextSegmentRole.NumberingChange));
        }
        return segments;

        void AddLabel(DocxTextRun run, DocxTextSegmentRole role)
        {
            double size = run.EffectiveProperties.FontSize;
            double width = textMeasurer.MeasureText(run, run.Text, size);
            var plan = DocxTextEmissionPlanner.CreateForListLabel(run, label);
            segments.Add(new(run.Text, run, cursor, width, size,
                PdfCharacterSpacing: plan.PdfCharacterSpacing, PdfCharacterSpacingSource: plan.PdfCharacterSpacingSource,
                CompensatePdfCharacterSpacing: plan.CompensatePdfCharacterSpacing, SourceTextRunIndex: -1,
                BaselineOffsetY: 0d, SourceTextOffsetInRun: 0, Role: role));
            cursor += width;
        }
    }

    private static double MeasureListLabel(DocxListLabel label, DocxTextRun? baseRun, double fontSize, IDocxTextMeasurer textMeasurer)
    {
        DocxTextRun run = CreateListLabelRun(label, baseRun, fontSize);
        double width = textMeasurer.MeasureText(run, run.Text, run.EffectiveProperties.FontSize);
        if (label.NumberingChange is { } change)
        {
            var previous = CreatePreviousListLabelRun(run, change.PreviousText);
            width += textMeasurer.MeasureText(previous, previous.Text, previous.EffectiveProperties.FontSize);
        }
        return width;
    }

    internal static DocxTextRun CreatePreviousListLabelRun(DocxTextRun run, string text) => run with
    {
        Text = DocxTextRun.ResolveDisplayText(text, run.AllCaps), Underline = false, UnderlineValue = null, UnderlineColorHex = null,
        Strike = true, StrikeValue = "true", DoubleStrike = false, DoubleStrikeValue = null,
        Revision = null, Revisions = []
    };

    internal static DocxTextRun CreateListLabelRun(DocxListLabel label, DocxTextRun? baseRun, double fontSize)
    {
        // Typeface slots belong to the resolved label, including absent slots.
        // Merging them with the first text run would leak its direct formatting
        // into otherwise inherited or theme-based numbering faces.
        var run = label.Style.ApplyTo(ResolveListLabelBaseRun(label, baseRun), label.Text, fontSize) with
        {
            FontFamily = label.Style.FontFamily,
            Fonts = label.Style.Fonts
        };
        // Give measurement and PDF emission the semantic character while
        // keeping the legacy code in the numbering model.
        if (run.Text.Length == 1 && label.FormatValue.Equals("bullet", StringComparison.OrdinalIgnoreCase) &&
            DocxFontResolver.DecodeExplicitSymbol(run, run.Text[0]) is { } unicode)
            run = run with { Text = unicode.ToString() };
        run = run with { Text = DocxTextRun.ResolveDisplayText(run.Text, run.AllCaps) };
        return label.NumberingChange is null ? run : run with
        {
            Underline = true, UnderlineValue = "single", UnderlineColorHex = null,
            Strike = false, StrikeValue = null, DoubleStrike = false, DoubleStrikeValue = null,
            Revision = null, Revisions = []
        };
    }

    private static DocxTextRun? ResolveListLabelBaseRun(DocxListLabel label, DocxTextRun? baseRun)
    {
        if (baseRun is null || label.DecorationSource is not { } source) return baseRun;
        // Keep placement-time font/size/spacing decisions while taking ink and
        // revision ownership from the marker's own source, including null color.
        return baseRun with
        {
            ColorHex = source.ColorHex,
            Underline = source.Underline,
            UnderlineValue = source.UnderlineValue,
            UnderlineColorHex = source.UnderlineColorHex,
            Strike = source.Strike,
            StrikeValue = source.StrikeValue,
            DoubleStrike = source.DoubleStrike,
            DoubleStrikeValue = source.DoubleStrikeValue,
            Revision = source.Revision,
            Revisions = source.Revisions
        };
    }

}
