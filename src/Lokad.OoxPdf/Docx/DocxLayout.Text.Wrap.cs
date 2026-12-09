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
    // Insets and measured advances can reach the same frame edge through
    // different sums. Allow roundoff well below one authored twip.
    private const double LineFitRoundoff = 0.0000001d;

    private static bool FitsLineAdvance(double measured, double available) => measured <= available + LineFitRoundoff;

    // RV05: image-driven breaking. Character offset of an affined image in the concatenated
    // paragraph text, shared by wrapping and mid-line placement.
    private static int ResolveInlineImageCharOffset(
        IReadOnlyList<DocxTextSpan> textSpans,
        DocxInlineImage image)
    {
        int position = 0;
        foreach (DocxTextSpan span in textSpans)
        {
            // Span identities are source run numbers, not indexes into the
            // filtered text-run collection. A drawing can also split one run.
            if (span.SourceTextRunIndex < image.SourceRunIndex)
            {
                position += span.Text.Length;
            }
            else if (span.SourceTextRunIndex == image.SourceRunIndex)
            {
                position += Math.Clamp(image.SourceTextOffsetInRun - span.SourceTextOffsetInRun, 0, span.Text.Length);
            }
        }

        return position;
    }

    // RV05: image-driven breaking. Affined image widths by character offset, stably sorted
    // (OrderBy is stable, so same-offset images keep document order). Callers pass the list
    // into wrapping; the range index requires sorted offsets.
    private static List<(int CharOffset, double Width)> ResolveInlineImageWrapWidths(
        DocxParagraph paragraph,
        IReadOnlyList<DocxTextSpan> textSpans, double imageScale = 1d)
    {
        var widths = new List<(int CharOffset, double Width)>();
        for (int i = 0; i < paragraph.Images.Count; i++)
        {
            if (paragraph.Images[i].SourceRunIndex >= 0)
            {
                widths.Add((ResolveInlineImageCharOffset(textSpans, paragraph.Images[i]), paragraph.Images[i].WidthPoints * imageScale));
            }
        }

        return widths.OrderBy(entry => entry.CharOffset).ToList();
    }

    // RV05: image-driven breaking. Sorted offsets with prefix sums backing range width
    // lookups shared by the body and static wrappers.
    private static (int[] Offsets, double[] PrefixSums) BuildInlineImageWrapIndex(
        IReadOnlyList<(int CharOffset, double Width)>? inlineImageWidths)
    {
        if (inlineImageWidths is null || inlineImageWidths.Count == 0)
        {
            return ([], [0d]);
        }

        var offsets = new int[inlineImageWidths.Count];
        var prefixSums = new double[inlineImageWidths.Count + 1];
        for (int i = 0; i < inlineImageWidths.Count; i++)
        {
            offsets[i] = inlineImageWidths[i].CharOffset;
            prefixSums[i + 1] = prefixSums[i] + inlineImageWidths[i].Width;
        }

        return (offsets, prefixSums);
    }

    private static double ImageWidthInRange((int[] Offsets, double[] PrefixSums) index, int rangeStart, int rangeEnd)
    {
        if (index.Offsets.Length == 0 || rangeEnd <= rangeStart)
        {
            return 0d;
        }

        int lo = FindInlineImageBoundary(index.Offsets, rangeStart);
        int hi = FindInlineImageBoundary(index.Offsets, rangeEnd);
        return index.PrefixSums[hi] - index.PrefixSums[lo];
    }

    private static int FindInlineImageBoundary(int[] offsets, int position)
    {
        int low = 0, high = offsets.Length;
        while (low < high)
        {
            int middle = low + (high - low) / 2;
            if (offsets[middle] < position) low = middle + 1;
            else high = middle;
        }
        return low;
    }

    // Pictures own source boundaries even when no following word causes a width
    // check. Both wrapping paths use the same admission rule; an object that fits
    // no line keeps its existing overflow fallback.
    private static int FindInlineImageWrapBreak(
        (int[] Offsets, double[] PrefixSums) images, int start, int end,
        double available, double nextAvailable, Func<int, double> measurePrefix,
        CancellationToken token = default, bool includeEnd = false, DocxParagraph? sourceParagraph = null)
    {
        // A new terminal-object row needs an owned occupied height. Fitting
        // declared rows use ordered measurement; the unmeasured fixed-line
        // fallback cannot grow that frame and retains its existing placement.
        if (includeEnd && sourceParagraph is not null && DocxPlainBodyFrame.HasFixedLineFlow(sourceParagraph)) return -1;
        int first = FindInlineImageBoundary(images.Offsets, start);
        for (int index = first; index < images.Offsets.Length; index++)
        {
            token.ThrowIfCancellationRequested();
            int offset = images.Offsets[index];
            if (offset <= start) continue;
            if (offset > end || offset == end && !includeEnd) break;
            // Adjacent drawings can have one text offset. Their shared source
            // boundary owns the full advance, including range-end lookups.
            int after = index + 1;
            while (after < images.Offsets.Length && images.Offsets[after] == offset)
            {
                token.ThrowIfCancellationRequested();
                after++;
            }
            double width = images.PrefixSums[after] - images.PrefixSums[index];
            index = after - 1;
            double before = measurePrefix(offset) + ImageWidthInRange(images, start, offset);
            if (FitsLineAdvance(before, available) && !FitsLineAdvance(before + width, available) &&
                FitsLineAdvance(width, nextAvailable)) return offset;
        }
        return -1;
    }

    private static IEnumerable<DocxWrappedTextLine> WrapTextLines(
        IReadOnlyList<DocxTextSpan> spans,
        double firstLineMaxWidth,
        double continuationLineMaxWidth,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        bool allowOverwideTokenBreaks,
        DocxPageNumber? dynamicFieldPageNumber,
        CancellationToken cancellationToken = default,
        IReadOnlyList<(int CharOffset, double Width)>? inlineImageWidths = null,
        int sourceStartOffset = 0, DocxParagraph? sourceParagraph = null, bool firstLineHasContent = false,
        IReadOnlyList<double>? followingIntervalWidths = null, bool allowEastAsianBreaks = true,
        IReadOnlyList<DocxTabStop>? firstLineTabStops = null, bool allowJustifiedSpaceCompression = false,
        bool unobstructedBodyFlow = false, bool softBreaksUseFollowingInterval = false)
    {
        string text = string.Concat(spans.Select(span => span.Text));
        int lineIndex = 0;
        int fragmentsPerRow = 1 + (followingIntervalWidths?.Count ?? 0);
        List<DocxWrappedTextLine>? fragments = fragmentsPerRow == 1 ? null : [];
        int segmentStart = sourceStartOffset;
        while (segmentStart <= text.Length)
        {
            int breakIndex = text.IndexOf('\n', segmentStart);
            int segmentLength = breakIndex < 0 ? text.Length - segmentStart : breakIndex - segmentStart;
            bool firstSegment = lineIndex == 0;
            double Width(int fragmentIndex)
            {
                int interval = fragmentIndex % fragmentsPerRow;
                return interval > 0 ? followingIntervalWidths![interval - 1] :
                    fragmentIndex == 0 && firstSegment ? firstLineMaxWidth : continuationLineMaxWidth;
            }
            int firstInterval = fragments?.Count ?? 0;
            bool yielded = false;
            foreach (DocxWrappedTextLine line in WrapWords(text, spans, segmentStart, segmentLength, Width,
                fontSize, textMeasurer, tabStops, defaultTabStopPoints, allowOverwideTokenBreaks,
                dynamicFieldPageNumber, cancellationToken, inlineImageWidths, sourceParagraph,
                firstLineHasContent && firstSegment, fragmentsPerRow, firstInterval, allowEastAsianBreaks,
                firstSegment && sourceStartOffset == 0 ? firstLineTabStops : null,
                allowJustifiedSpaceCompression && sourceParagraph is { Images.Count: 0, InlineTextBoxes.Count: 0, Equations.Count: 0 } &&
                sourceParagraph.EffectiveProperties.Alignment == DocxTextAlignment.Justified,
                unobstructedBodyFlow))
            {
                yielded = true;
                if (fragments is not null)
                {
                    fragments.Add(line);
                    if (fragments.Count < fragmentsPerRow) continue;
                }
                yield return fragments is null ? line : PackWrappedRow(fragments);
                fragments?.Clear();
                lineIndex++;
            }
            // An ordinary break can advance within a side band. A blank
            // segment still consumes its own row, including a terminal break.
            if (fragments is { Count: > 0 } && (!softBreaksUseFollowingInterval || !yielded || breakIndex < 0))
            {
                yield return PackWrappedRow(fragments);
                fragments.Clear();
                lineIndex++;
            }

            if (!yielded && segmentLength == 0)
            {
                yield return new DocxWrappedTextLine(string.Empty, [], false) { SourceTextStart = segmentStart };
                lineIndex++;
            }

            if (breakIndex < 0)
            {
                yield break;
            }

            segmentStart = breakIndex + 1;
        }

        static DocxWrappedTextLine PackWrappedRow(List<DocxWrappedTextLine> fragments) =>
            fragments.Count == 1 ? fragments[0] :
                fragments[0] with { FollowingFragments = fragments.Skip(1).ToArray() };
    }

    private static bool ShouldAllowCharacterLevelWordWrap(DocxParagraph paragraph)
    {
        return paragraph.EffectiveProperties.WordWrap == false;
    }

    private static IEnumerable<DocxWrappedTextLine> WrapWords(
        string text,
        IReadOnlyList<DocxTextSpan> spans,
        int segmentStart,
        int segmentLength,
        Func<int, double> maxWidth,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        bool allowOverwideTokenBreaks,
        DocxPageNumber? dynamicFieldPageNumber,
        CancellationToken cancellationToken,
        IReadOnlyList<(int CharOffset, double Width)>? inlineImageWidths = null, DocxParagraph? sourceParagraph = null,
        bool firstLineHasContent = false, int fragmentsPerRow = 1, int firstInterval = 0, bool allowEastAsianBreaks = true,
        IReadOnlyList<DocxTabStop>? firstLineTabStops = null, bool allowJustifiedSpaceCompression = false,
        bool unobstructedBodyFlow = false)
    {
        if (unobstructedBodyFlow && sourceParagraph is not null &&
            (firstLineTabStops ?? tabStops).Any(stop => stop.Kind == DocxTabStopKind.Right) &&
            text.AsSpan(segmentStart, segmentLength).Contains('\t') && DocxPlainBodyFrame.HasPlainTextContent(sourceParagraph))
        {
            int offset = FindOverwideRightTab(SliceTextSpans(spans, segmentStart, segmentLength),
                maxWidth(firstInterval), fontSize, textMeasurer, firstLineTabStops ?? tabStops, defaultTabStopPoints,
                cancellationToken);
            if (offset >= 0)
            {
                int tab = segmentStart + offset;
                // Retain the source character for slicing and range offsets. Measurement and paint skip its advance.
                spans = [.. SliceTextSpans(spans, 0, tab), SliceTextSpans(spans, tab, 1)[0] with { IsCollapsedTab = true },
                    .. SliceTextSpans(spans, tab + 1, text.Length - tab - 1)];
            }
        }
        // slice widths are memoized by text coordinates for this segment so
        // repeated measures of the same slice (whole-token checks, preferred/overwide
        // overlap, re-examined tokens) shape once. A slice value depends only on its
        // content here: every measure starts at width zero, and fontSize, tab stops,
        // and field state are fixed for the call. Binary search is deliberately NOT
        // used: prefix widths are not provably monotonic (kerning, negative tracking,
        // dynamic fields), and emergency tokens structurally contain no tabs (they
        // split tokens), which still does not certify shaping monotonicity.
        var measureMemo = new Dictionary<(int Start, int Length, bool PreserveTerminalSoftHyphen), double>();
        Dictionary<(int Start, int Length, bool PreserveTerminalSoftHyphen), double>? firstLineMeasureMemo = null;
        // RV13: per-token-chain average advance keyed by token end. Remainders
        // produced while wrapping one chain share its end, so the first full
        // measure of a chain lets later remainders skip their full measure.
        var chainAverages = new Dictionary<int, double>();
        Dictionary<int, bool>? emergencyWordChains = null;
        // R07.2: index span start offsets once per segment so slice lookups seek
        // instead of restarting traversal from the first span on every measure.
        int[] spanStarts = new int[spans.Count + 1];
        for (int spanIndex = 0; spanIndex < spans.Count; spanIndex++)
        {
            spanStarts[spanIndex + 1] = spanStarts[spanIndex] + spans[spanIndex].Text.Length;
        }
        // per-measure normalization scans (soft-hyphen and NUMPAGES checks over
        // every slice) cost O(slice) each with zero reuse. Hoist the absence checks to the
        // segment once: slices inside a clean segment skip them exactly (both normalizers
        // return their input unchanged when there is nothing to rewrite).
        bool segmentHasHiddenBreaks = text.AsSpan(segmentStart, segmentLength).ContainsAny("\u00AD\u200B");
        bool segmentHasDynamicFields = SpansOverlapDynamicField(spans, segmentStart, segmentLength);
        List<TextToken> tokens = TokenizeSpaces(text, segmentStart, segmentLength);
        // Layout markers represent atomic objects. Split their token boundaries
        // so an object can move without splitting or reordering adjacent prose.
        int markerStart = 0;
        foreach (DocxTextSpan span in spans)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (span.IsInlineObjectMarker && markerStart >= segmentStart && markerStart < segmentStart + segmentLength)
            {
                int tokenIndex = tokens.FindIndex(token => token.Start <= markerStart && token.Start + token.Length > markerStart);
                TextToken token = tokens[tokenIndex];
                var replacement = new List<TextToken>(3);
                if (token.Start < markerStart) { replacement.Add(token with { Length = markerStart - token.Start }); }
                replacement.Add(new TextToken(markerStart, 1, false));
                int after = markerStart + 1;
                if (after < token.Start + token.Length) { replacement.Add(token with { Start = after, Length = token.Start + token.Length - after }); }
                tokens.RemoveAt(tokenIndex);
                tokens.InsertRange(tokenIndex, replacement);
            }
            markerStart += span.Text.Length;
        }
        if (tokens.Count == 0)
        {
            yield break;
        }
        // RV13: index break opportunities once per segment so preferred-break
        // searches binary-search instead of walking the remainder per line.
        // A non-left tab needs its entire field when choosing the anchor.
        // Keep the existing break opportunities for segments using such tabs.
        bool useEastAsianBreaks = allowEastAsianBreaks && (!text.AsSpan(segmentStart, segmentLength).Contains('\t') ||
            !tabStops.Any(tab => tab.Kind is DocxTabStopKind.Center or DocxTabStopKind.Right or DocxTabStopKind.Decimal));
        int[] breakOpportunities = FindBreakOpportunities(text, segmentStart, segmentLength, useEastAsianBreaks, cancellationToken);

        int lineStart = tokens[0].Start;
        int lineLength = 0;
        // HasNonWhitespace rescanned the whole line per token (quadratic
        // char scans). Maintain it incrementally instead: each token extent is scanned
        // once when added, and extents chain contiguously (lineStart always sits at a
        // token boundary or inside the re-examined remainder token), so the running OR
        // equals a fresh scan exactly.
        // RV05: image-driven breaking. Sorted image offsets with prefix sums make range
        // width lookups logarithmic; text measurement and memoization stay untouched.
        var imageWrapIndex = BuildInlineImageWrapIndex(inlineImageWidths);
        int[] imageOffsets = imageWrapIndex.Offsets;
        bool lineHasNonWhitespace = false;
        int lineIndex = firstInterval;
        bool canCompress = allowJustifiedSpaceCompression && fragmentsPerRow == 1 && imageOffsets.Length == 0 &&
            !segmentHasHiddenBreaks && !segmentHasDynamicFields;
        bool canWrapDefaultTabs = unobstructedBodyFlow && fragmentsPerRow == 1 && imageOffsets.Length == 0 &&
            defaultTabStopPoints > 0d && tabStops.Count == 0 && firstLineTabStops is null or { Count: 0 } &&
            !segmentHasHiddenBreaks && !segmentHasDynamicFields &&
            sourceParagraph is { EffectiveProperties.Alignment: DocxTextAlignment.Left, ListLabel: null,
                FieldReferences.Count: 0, InlineReferences.Count: 0,
                Images.Count: 0, InlineTextBoxes.Count: 0, Equations.Count: 0 };
        IReadOnlyList<DocxTextSpan>? compressedSpans = null;
        int compressedStart = -1;
        int compressedEnd = -1;
        Func<int, double>? measureImagePrefix = imageOffsets.Length == 0 ? null : offset => MeasureLineSlice(offset - lineStart);
        for (int tokenIndex = 0; tokenIndex < tokens.Count; tokenIndex++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            TextToken token = tokens[tokenIndex];
            int candidateLength = token.Start + token.Length - lineStart;
            if (canWrapDefaultTabs && lineHasNonWhitespace && token.IsBreakableWhitespace &&
                token.Length > 1 && tokenIndex + 1 < tokens.Count &&
                text.AsSpan(token.Start, token.Length).IndexOfAnyExcept('\t') < 0 &&
                DefaultTabsThroughEdge(token, tokens[tokenIndex + 1]) is int tabsThroughEdge)
            {
                // The tab reaching the right edge belongs to this line. Later tabs
                // keep their source indices and advance from the next line's origin.
                int nextStart = token.Start + tabsThroughEdge;
                yield return MakeLine(lineStart, nextStart - lineStart);
                tokens[tokenIndex] = token with { Start = nextStart, Length = token.Length - tabsThroughEdge };
                lineStart = nextStart;
                lineLength = 0;
                lineHasNonWhitespace = false;
                lineIndex++;
                tokenIndex--;
                continue;
            }

            if ((lineLength > 0 && lineHasNonWhitespace || lineLength == 0 && imageOffsets.Length != 0) &&
                !token.IsBreakableWhitespace &&
                !TryFitCandidateLine(tokenIndex, token, candidateLength))
            {
                // RV05: image-driven breaking. A line-owning image that overflows the remainder
                // breaks onto the next line at its own offset (words stay whole); overwide images
                // that fit no line keep the overwide-text convention and overflow.
                int imageBreakOffset = measureImagePrefix is null ? -1 : FindInlineImageWrapBreak(imageWrapIndex,
                    lineStart, lineStart + candidateLength, maxWidth(lineIndex), maxWidth(lineIndex + 1),
                    measureImagePrefix, cancellationToken);

                if (imageBreakOffset > lineStart)
                {
                    yield return MakeLine(lineStart, imageBreakOffset - lineStart);
                    lineIndex++;
                    lineStart = imageBreakOffset;
                    lineLength = 0;
                    lineHasNonWhitespace = false;
                    if (imageBreakOffset > token.Start)
                        tokens[tokenIndex] = token with { Start = imageBreakOffset,
                            Length = token.Start + token.Length - imageBreakOffset };
                    tokenIndex--;
                    continue;
                }

                if (lineLength > 0)
                {
                    // Word also breaks an overlong token after a hyphen (or slash) when the prefix fits the remaining width; previously only line-leading overwide tokens used preferred breaks.
                    double usedWidth = MeasureLineSlice(lineLength) + ImageWidthInRange(imageWrapIndex, lineStart, lineStart + lineLength);
                    double remainingWidth = maxWidth(lineIndex) - usedWidth;
                    if (remainingWidth > 0d &&
                        TryFindPreferredTokenBreak(text, spans, token, remainingWidth, fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber, measureMemo, segmentHasHiddenBreaks, segmentHasDynamicFields, cancellationToken, spanStarts, chainAverages, breakOpportunities, out int preferredBreakLength, out _))
                    {
                        yield return MakeLine(lineStart, lineLength + preferredBreakLength, endsWithIntraTokenBreak: true);
                        lineIndex++;
                        lineStart = token.Start + preferredBreakLength;
                        lineLength = 0;
                        lineHasNonWhitespace = false;
                        // R07.2: remainder stays a range over the original text; no suffix copy.
                        tokens[tokenIndex] = new TextToken(lineStart, token.Length - preferredBreakLength, false);
                        tokenIndex--;
                        continue;
                    }

                    yield return MakeLine(lineStart, lineLength);
                    lineIndex++;
                    lineStart = token.Start;
                    lineLength = 0;
                    lineHasNonWhitespace = false;
                    tokenIndex--;
                    continue;
                }
            }

            if (lineLength == 0 && !token.IsBreakableWhitespace)
            {
                double lineWidth = maxWidth(lineIndex);
                int remainingIntervals = fragmentsPerRow - 1 - lineIndex % fragmentsPerRow;
                if (remainingIntervals > 0)
                {
                    double tokenWidth = MeasureWrapSlice(measureMemo, segmentHasHiddenBreaks, segmentHasDynamicFields,
                        spans, token.Start, token.Length, fontSize, textMeasurer, tabStops, defaultTabStopPoints,
                        preserveTerminalSoftHyphen: false, dynamicFieldPageNumber, spanStarts);
                    if (!FitsLineAdvance(tokenWidth, lineWidth))
                    {
                        int endOfRow = lineIndex + remainingIntervals;
                        for (int interval = lineIndex + 1; interval <= endOfRow; interval++)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (!FitsLineAdvance(tokenWidth, maxWidth(interval))) continue;
                            // Empty slots reserve horizontal space without
                            // consuming the source before its fitting interval.
                            for (; lineIndex < interval; lineIndex++)
                                yield return new DocxWrappedTextLine(string.Empty, [], false) { SourceTextStart = lineStart };
                            lineWidth = maxWidth(lineIndex);
                            break;
                        }
                    }
                }
                bool hasPreferredBreak = TryFindPreferredTokenBreak(text, spans, token, lineWidth, fontSize, textMeasurer,
                    tabStops, defaultTabStopPoints, dynamicFieldPageNumber, measureMemo, segmentHasHiddenBreaks,
                    segmentHasDynamicFields, cancellationToken, spanStarts, chainAverages, breakOpportunities,
                    out int breakLength, out double? overflowAverage);
                if (!hasPreferredBreak && overflowAverage is not null && fragmentsPerRow > 1 &&
                    lineIndex % fragmentsPerRow == fragmentsPerRow - 1 &&
                    FitsLineAdvance(MeasureWrapSlice(measureMemo, segmentHasHiddenBreaks, segmentHasDynamicFields,
                        spans, token.Start, token.Length, fontSize, textMeasurer, tabStops, defaultTabStopPoints,
                        preserveTerminalSoftHyphen: false, dynamicFieldPageNumber, spanStarts), maxWidth(lineIndex + 1)))
                {
                    // The next row can start with the whole word. Leave the
                    // narrower final interval empty and keep the source unconsumed.
                    yield return new DocxWrappedTextLine(string.Empty, [], false) { SourceTextStart = lineStart };
                    lineIndex++;
                    tokenIndex--;
                    continue;
                }
                if (hasPreferredBreak ||
                    ((lineIndex != 0 || !firstLineHasContent) && overflowAverage is double average &&
                     (allowOverwideTokenBreaks || CanEmergencyBreakWord(token)) &&
                     TryFindEmergencyTokenBreak(text, spans, token, lineWidth, average, fontSize, textMeasurer,
                         tabStops, defaultTabStopPoints, dynamicFieldPageNumber, measureMemo, segmentHasHiddenBreaks,
                         segmentHasDynamicFields, cancellationToken, spanStarts, out breakLength)))
                {
                    yield return MakeLine(token.Start, breakLength, endsWithIntraTokenBreak: true);
                    lineIndex++;
                    lineStart = token.Start + breakLength;
                    lineHasNonWhitespace = false;
                    // The remainder stays a range over the original text.
                    tokens[tokenIndex] = new TextToken(lineStart, token.Length - breakLength, false);
                    tokenIndex--;
                    continue;
                }
            }

            int addedStart = Math.Max(token.Start, lineStart);
            lineHasNonWhitespace = lineHasNonWhitespace || HasNonWhitespace(text, addedStart, token.Start + token.Length - addedStart);
            lineLength = candidateLength;
        }

        if (lineLength > 0)
        {
            // Finish the source row, including pictures at its final boundary or
            // followed only by whitespace. No synthetic text marker is needed:
            // an empty wrapped row can own the picture through SourceTextStart.
            while (measureImagePrefix is not null)
            {
                int imageBreakOffset = FindInlineImageWrapBreak(imageWrapIndex, lineStart, lineStart + lineLength,
                    maxWidth(lineIndex), maxWidth(lineIndex + 1), measureImagePrefix, cancellationToken, includeEnd: true,
                    sourceParagraph: sourceParagraph);
                if (imageBreakOffset <= lineStart) break;
                yield return MakeLine(lineStart, imageBreakOffset - lineStart);
                lineIndex++;
                lineLength -= imageBreakOffset - lineStart;
                lineStart = imageBreakOffset;
            }
            yield return MakeLine(lineStart, lineLength);
        }

        double MeasureLineSlice(int length)
        {
            // The first-line list changes the width of slices containing a tab.
            // Whole-token measures contain no tabs and keep the ordinary memo.
            var stops = lineIndex == 0 ? firstLineTabStops : null;
            var memo = stops is null ? measureMemo : firstLineMeasureMemo ??= new();
            return MeasureWrapSlice(memo, segmentHasHiddenBreaks, segmentHasDynamicFields, spans, lineStart, length,
                fontSize, textMeasurer, stops ?? tabStops, defaultTabStopPoints, preserveTerminalSoftHyphen: false,
                dynamicFieldPageNumber, spanStarts);
        }

        int? DefaultTabsThroughEdge(TextToken tabs, TextToken following)
        {
            double limit = maxWidth(lineIndex);
            double continuationLimit = maxWidth(lineIndex + 1);
            if (following.IsBreakableWhitespace || Math.Abs(continuationLimit - limit) > LineFitRoundoff)
                return null;

            double firstStop = ResolveNextTabStop(MeasureLineSlice(lineLength), tabStops, defaultTabStopPoints).PositionPoints;
            double stopIndex = Math.Round((limit - firstStop) / defaultTabStopPoints);
            if (!(stopIndex >= 0d && stopIndex < tabs.Length - 1) ||
                Math.Abs(firstStop + stopIndex * defaultTabStopPoints - limit) > LineFitRoundoff)
                return null;

            int consumedTabs = (int)stopIndex + 1;
            int nextStart = tabs.Start + consumedTabs;
            if (Math.Abs(MeasureLineSlice(nextStart - lineStart) - limit) > LineFitRoundoff)
                return null;

            // Measure the first continuation token with the remaining tabs. A
            // line-leading tab field would otherwise bypass normal overflow checks.
            double advance = MeasureWrapSlice(measureMemo, segmentHasHiddenBreaks, segmentHasDynamicFields, spans,
                nextStart, following.Start + following.Length - nextStart, fontSize, textMeasurer, tabStops,
                defaultTabStopPoints, preserveTerminalSoftHyphen: false, dynamicFieldPageNumber, spanStarts);
            return FitsLineAdvance(advance, continuationLimit) ? consumedTabs : null;
        }

        bool TryFitCandidateLine(int tokenIndex, TextToken token, int length)
        {
            double natural = MeasureLineSlice(length) + ImageWidthInRange(imageWrapIndex, lineStart, lineStart + length);
            double limit = maxWidth(lineIndex);
            if (FitsLineAdvance(natural, limit)) return true;
            if (!canCompress || tokenIndex == 0 || !tokens[tokenIndex - 1].IsBreakableWhitespace) return false;

            int gapStart = tokens[tokenIndex - 1].Start - lineStart;
            int lastTab = text.AsSpan(lineStart, length).LastIndexOf('\t');
            if (gapStart <= 0 || gapStart <= lastTab) return false;
            var stops = lineIndex == 0 ? firstLineTabStops ?? tabStops : tabStops;
            if (lastTab >= 0 && ResolveNextTabStop(MeasureLineSlice(lastTab), stops, defaultTabStopPoints).Kind != DocxTabStopKind.Left)
                return false;
            // A wrapped line can own the separator after the fitted word.
            // Leave that preceding field natural if the separator opens a tab field.
            if (tokenIndex + 1 < tokens.Count && tokens[tokenIndex + 1] is { IsBreakableWhitespace: true } following &&
                text.AsSpan(following.Start, following.Length).Contains('\t')) return false;

            double finalWordAndGap = natural - MeasureLineSlice(gapStart);
            if (natural - limit > finalWordAndGap) return false;

            var candidate = SliceTextSpans(spans, lineStart, length, spanStarts);
            var adjusted = CompressJustifiedSpaces(candidate, lastTab + 1, gapStart, finalWordAndGap,
                natural - limit, limit, fontSize, textMeasurer, stops, defaultTabStopPoints, cancellationToken);
            if (adjusted is null) return false;

            compressedSpans = adjusted;
            compressedStart = lineStart;
            compressedEnd = token.Start + token.Length;
            return true;
        }

        DocxWrappedTextLine MakeLine(int start, int length, bool endsWithIntraTokenBreak = false)
        {
            var line = CreateWrappedTextLine(text, spans, start, length, endsWithIntraTokenBreak, spanStarts);
            // A wrapped line can keep its source trailing blanks after the last fitted word.
            if (!endsWithIntraTokenBreak && compressedSpans is not null && start == compressedStart &&
                start + length >= compressedEnd && (start + length == compressedEnd ||
                    text.AsSpan(compressedEnd, start + length - compressedEnd).IsWhiteSpace()))
            {
                line = line with { Spans = compressedEnd == start + length ? compressedSpans :
                    [.. compressedSpans, .. SliceTextSpans(spans, compressedEnd, start + length - compressedEnd, spanStarts)] };
            }
            return lineIndex == 0 && firstLineTabStops is not null ? line with { TabStopsOverride = firstLineTabStops } : line;
        }

        bool CanEmergencyBreakWord(TextToken token)
        {
            // Word still breaks an ordinary word which fits no line, including
            // with wordWrap on/default. Keep the existing non-breaking-span
            // fallback; those compounds need their own independent geometry.
            // Remainders share a token end: scan a long chain only once.
            int end = token.Start + token.Length;
            emergencyWordChains ??= new();
            if (emergencyWordChains.TryGetValue(end, out bool allowed)) return allowed;
            cancellationToken.ThrowIfCancellationRequested();
            allowed = text.AsSpan(token.Start, token.Length).IndexOfAny("\u2011\u00A0\u2007\u202F\u2060\uFEFF".AsSpan()) < 0;
            emergencyWordChains.Add(end, allowed);
            return allowed;
        }
    }

    private static int FindOverwideRightTab(IReadOnlyList<DocxTextSpan> spans, double availableWidth,
        double fontSize, IDocxTextMeasurer textMeasurer, IReadOnlyList<DocxTabStop> stops, double defaultTab,
        CancellationToken cancellationToken)
    {
        double advance = 0d;
        foreach (DocxTabField field in SplitTabFields(spans))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (field.TabRun is null)
            {
                advance = MeasureTextFieldSpans(field.Spans, fontSize, textMeasurer).Width;
                continue;
            }
            if (!FitsLineAdvance(advance, availableWidth)) break;

            var stop = ResolveNextTabStop(advance, stops, defaultTab);
            var (width, anchor) = MeasureTextFieldSpans(field.Spans, fontSize, textMeasurer,
                alignDecimal: stop.Kind == DocxTabStopKind.Decimal);
            var bounds = GetAlignedTabFieldBounds(stop, width, anchor);
            // A right tab whose complete field starts before the line origin cannot align even on a fresh line.
            if (stop.Kind == DocxTabStopKind.Right && bounds.Start < -LineFitRoundoff && FitsLineAdvance(bounds.End, availableWidth))
                return field.TabOffset;
            if (bounds.Start + LineFitRoundoff < advance) break;
            advance = bounds.End;
        }
        return -1;
    }

    private static IReadOnlyList<DocxTextSpan>? CompressJustifiedSpaces(IReadOnlyList<DocxTextSpan> spans,
        int fieldStart, int finalGapStart, double finalWordAndGap, double overflow, double limit, double fontSize,
        IDocxTextMeasurer textMeasurer, IReadOnlyList<DocxTabStop> tabStops, double defaultTabStopPoints,
        CancellationToken cancellationToken)
    {
        var pieces = new List<DocxTextSpan>(spans.Count);
        var spaces = new List<(int Index, double Width)>();
        double total = 0d;
        double finalGap = 0d;
        int offset = 0;
        bool seenText = false;
        foreach (DocxTextSpan span in spans)
        {
            cancellationToken.ThrowIfCancellationRequested();
            int start = 0;
            double spaceWidth = 0d;
            for (int i = Math.Max(0, fieldStart - offset); i < span.Text.Length; i++)
            {
                if ((i & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (span.Text[i] != ' ')
                {
                    seenText |= !char.IsWhiteSpace(span.Text[i]);
                    continue;
                }
                if (!seenText) continue;

                if (spaceWidth == 0d)
                {
                    spaceWidth = textMeasurer.MeasureText(span.StyleRun, " ", GetTextSpanFontSize(span, fontSize)) +
                        span.StyleRun.EffectiveProperties.CharacterSpacingPoints;
                    if (!(spaceWidth > 0d) || !double.IsFinite(spaceWidth)) return null;
                }
                if (i > start) AddPiece(span, start, i);
                spaces.Add((pieces.Count, spaceWidth));
                AddPiece(span, i, i + 1);
                total += spaceWidth;
                if (offset + i >= finalGapStart) finalGap += spaceWidth;
                start = i + 1;
            }
            if (start < span.Text.Length) AddPiece(span, start, span.Text.Length);
            offset += span.Text.Length;
        }

        // The last word can stay if shrinking costs at most half as much as
        // stretching the preceding line, subject to a quarter of space width.
        if (!(finalGap > 0d)) return null;
        double room = Math.Min(.25d * total, finalWordAndGap * total / (3d * total - 2d * finalGap));
        if (!(overflow <= room)) return null;

        // Measure the split spans with their original fonts and tracking. This
        // accounts for shaping differences at the new text/space boundaries.
        double widthAfterSplit = fieldStart == 0 ? MeasureTextFieldSpans(pieces, fontSize, textMeasurer).Width :
            MeasureTextSpans(pieces, fontSize, textMeasurer, tabStops, defaultTabStopPoints);
        double required = widthAfterSplit - limit;
        if (!(required > 0d && required <= room)) return null;
        double fraction = required / total;
        foreach (var (index, width) in spaces)
            pieces[index] = pieces[index] with { SpaceAdvanceAdjustment = -width * fraction };
        return pieces;

        void AddPiece(DocxTextSpan span, int start, int end) => pieces.Add(span with
        {
            Text = span.Text[start..end],
            SourceTextOffsetInRun = span.SourceTextOffsetInRun + start
        });
    }

    private static bool TryFindEmergencyTokenBreak(
        string text,
        IReadOnlyList<DocxTextSpan> spans,
        TextToken token,
        double maxWidth,
        double averageCharWidth,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        DocxPageNumber? dynamicFieldPageNumber,
        Dictionary<(int Start, int Length, bool PreserveTerminalSoftHyphen), double> measureMemo,
        bool segmentHasHiddenBreaks,
        bool segmentHasDynamicFields,
        CancellationToken cancellationToken,
        int[] spanStarts,
        out int breakLength)
    {
        // R07: estimate fit via average char width to avoid O(N) prefix measures per line.
        // Prefix widths are not provably monotonic, so local grow/shrink finds the longest
        // fitting safe prefix under monotonic assumption; non-monotonic longer fits beyond
        // the first overflow are accepted as shorter safe breaks (still fitting) to bound work.
        int estimatedFit = averageCharWidth > 0d
            ? Math.Clamp((int)(maxWidth / averageCharWidth), 1, token.Length - 1)
            : 1;
        int candidate = estimatedFit;
        while (candidate > 1 && !IsSafeEmergencyTokenBreak(text, token, candidate))
        {
            cancellationToken.ThrowIfCancellationRequested();
            candidate--;
        }

        if (!IsSafeEmergencyTokenBreak(text, token, candidate))
        {
            breakLength = 0;
            return false;
        }

        breakLength = FindFittingTokenBreak(text, spans, token, maxWidth, candidate, preferredBreaks: null,
            fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber, measureMemo,
            segmentHasHiddenBreaks, segmentHasDynamicFields, cancellationToken, spanStarts, out _);
        return breakLength != 0;
    }

    private static bool IsSafeEmergencyTokenBreak(string text, TextToken token, int length)
    {
        if (length <= 0 || length >= token.Length)
        {
            return false;
        }

        int breakIndex = token.Start + length;
        char before = text[breakIndex - 1];
        char after = text[breakIndex];
        if (char.IsHighSurrogate(before) && char.IsLowSurrogate(after))
        {
            return false;
        }

        if (before == '\u2011' ||
            after == '\u2011' ||
            OoxTextBreakRules.IsWordJoiner(before) ||
            OoxTextBreakRules.IsWordJoiner(after) ||
            OoxTextBreakRules.IsNoBreakWhitespaceChar(before) ||
            OoxTextBreakRules.IsNoBreakWhitespaceChar(after))
        {
            return false;
        }

        UnicodeCategory afterCategory = CharUnicodeInfo.GetUnicodeCategory(text, breakIndex);
        return afterCategory is not UnicodeCategory.NonSpacingMark and
            not UnicodeCategory.SpacingCombiningMark and
            not UnicodeCategory.EnclosingMark;
    }

    private static int[] FindBreakOpportunities(string text, int segmentStart, int segmentLength, bool useEastAsianBreaks,
        CancellationToken cancellationToken)
    {
        var positions = new List<int>();
        int end = segmentStart + segmentLength;
        for (int i = segmentStart; i < end; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (DocxLineBreakOpportunities.IsOpportunityAt(text, i + 1) ||
                useEastAsianBreaks && i + 1 < end && DocxLineBreakOpportunities.IsEastAsianBoundary(text, i + 1))
            {
                positions.Add(i);
            }
        }

        return positions.ToArray();
    }

    private static bool TryFindLastOpportunityAtOrBelow(int[] opportunities, int lowerBoundInclusive, int upperBoundInclusive, out int found)
    {
        found = 0;
        if (upperBoundInclusive < lowerBoundInclusive)
        {
            return false;
        }

        int index = Array.BinarySearch(opportunities, upperBoundInclusive);
        if (index < 0)
        {
            index = ~index - 1;
        }

        if (index < 0 || opportunities[index] < lowerBoundInclusive)
        {
            return false;
        }

        found = opportunities[index];
        return true;
    }

    private static bool TryFindFirstOpportunityAtOrAbove(int[] opportunities, int lowerBoundInclusive, int upperBoundInclusive, out int found)
    {
        found = 0;
        if (upperBoundInclusive < lowerBoundInclusive)
        {
            return false;
        }

        int index = Array.BinarySearch(opportunities, lowerBoundInclusive);
        if (index < 0)
        {
            index = ~index;
        }

        if (index >= opportunities.Length || opportunities[index] > upperBoundInclusive)
        {
            return false;
        }

        found = opportunities[index];
        return true;
    }

    private static bool TryFindPreferredTokenBreak(
        string text,
        IReadOnlyList<DocxTextSpan> spans,
        TextToken token,
        double maxWidth,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        DocxPageNumber? dynamicFieldPageNumber,
        Dictionary<(int Start, int Length, bool PreserveTerminalSoftHyphen), double> measureMemo,
        bool segmentHasHiddenBreaks,
        bool segmentHasDynamicFields,
        CancellationToken cancellationToken,
        int[] spanStarts,
        Dictionary<int, double> chainAverages,
        int[] breakOpportunities,
        out int breakLength,
        out double? overflowAverage)
    {
        breakLength = 0;
        overflowAverage = null;
        double averagePreferredCharWidth;
        if (!TryEstimateChainOverflow(chainAverages, token, maxWidth, out averagePreferredCharWidth))
        {
            double tokenWidth = MeasureWrapSlice(measureMemo, segmentHasHiddenBreaks, segmentHasDynamicFields, spans, token.Start, token.Length, fontSize, textMeasurer, tabStops, defaultTabStopPoints, preserveTerminalSoftHyphen: false, dynamicFieldPageNumber, spanStarts);
            RecordChainAverageWidth(chainAverages, token, tokenWidth);
            if (FitsLineAdvance(tokenWidth, maxWidth))
            {
                return false;
            }

            averagePreferredCharWidth = token.Length > 0 ? tokenWidth / token.Length : 0d;
        }

        if (token.Length <= 1)
        {
            breakLength = 0;
            return false;
        }

        // Carry the same overflow decision into emergency wrapping. A fitting
        // measured token must not be reclassified from its cached average.
        overflowAverage = averagePreferredCharWidth;
        int estimatedPreferredFit = averagePreferredCharWidth > 0d
            ? Math.Clamp((int)(maxWidth / averagePreferredCharWidth), 1, token.Length - 1)
            : 1;
        // The down search is bounded by the estimate and the up search was unbounded
        // (it walked to the token end on every line without an opportunity ahead); both
        // resolve through the segment index with identical break decisions.
        int preferredCandidate;
        if (TryFindLastOpportunityAtOrBelow(breakOpportunities, token.Start, token.Start + estimatedPreferredFit - 1, out int foundBelow))
        {
            preferredCandidate = foundBelow - token.Start + 1;
        }
        else if (TryFindFirstOpportunityAtOrAbove(breakOpportunities, token.Start + estimatedPreferredFit, token.Start + token.Length - 2, out int foundAbove))
        {
            preferredCandidate = foundAbove - token.Start + 1;
        }
        else
        {
            breakLength = 0;
            return false;
        }

        breakLength = FindFittingTokenBreak(text, spans, token, maxWidth, preferredCandidate, breakOpportunities,
            fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber, measureMemo,
            segmentHasHiddenBreaks, segmentHasDynamicFields, cancellationToken, spanStarts, out bool wholeTokenFits);
        if (wholeTokenFits)
        {
            overflowAverage = null;
        }

        return breakLength != 0;
    }

    private static int FindFittingTokenBreak(
        string text,
        IReadOnlyList<DocxTextSpan> spans,
        TextToken token,
        double maxWidth,
        int candidate,
        int[]? preferredBreaks,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        DocxPageNumber? dynamicFieldPageNumber,
        Dictionary<(int Start, int Length, bool PreserveTerminalSoftHyphen), double> measureMemo,
        bool segmentHasHiddenBreaks,
        bool segmentHasDynamicFields,
        CancellationToken cancellationToken,
        int[] spanStarts,
        out bool wholeTokenFits)
    {
        wholeTokenFits = false;
        int preferredIndex = preferredBreaks is null ? 0 :
            Array.BinarySearch(preferredBreaks, token.Start + candidate - 1);
        if (!PrefixFits(candidate, atBreak: true))
        {
            for (int length = NextCandidate(candidate, -1); length > 0; length = NextCandidate(length, -1))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if ((preferredBreaks is not null || IsSafeEmergencyTokenBreak(text, token, length)) &&
                    PrefixFits(length, atBreak: true))
                {
                    return length;
                }
            }

            return 0;
        }

        int best = candidate;
        for (int length = NextCandidate(candidate, 1); length < token.Length; length = NextCandidate(length, 1))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (preferredBreaks is null && !IsSafeEmergencyTokenBreak(text, token, length))
            {
                continue;
            }

            if (!PrefixFits(length, atBreak: true))
            {
                return best;
            }

            best = length;
        }

        // An estimate can flag a fitting mixed-width remainder as overwide.
        // Measure the full token with any terminal discretionary hyphen hidden.
        wholeTokenFits = PrefixFits(token.Length, atBreak: false);
        return wholeTokenFits ? 0 : best;

        int NextCandidate(int length, int direction)
        {
            if (preferredBreaks is null) return length + direction;
            preferredIndex += direction;
            return preferredIndex >= 0 && preferredIndex < preferredBreaks.Length
                ? preferredBreaks[preferredIndex] - token.Start + 1
                : direction < 0 ? 0 : token.Length;
        }

        bool PrefixFits(int length, bool atBreak)
        {
            bool preserve = atBreak && text[token.Start + length - 1] == '\u00AD';
            double width = MeasureWrapSlice(measureMemo, segmentHasHiddenBreaks, segmentHasDynamicFields,
                spans, token.Start, length, fontSize, textMeasurer, tabStops, defaultTabStopPoints, preserve,
                dynamicFieldPageNumber, spanStarts);
            return FitsLineAdvance(width, maxWidth);
        }
    }

    private static double MeasureWrapSlice(
        Dictionary<(int Start, int Length, bool PreserveTerminalSoftHyphen), double> measureMemo,
        bool segmentHasHiddenBreaks,
        bool segmentHasDynamicFields,
        IReadOnlyList<DocxTextSpan> spans,
        int start,
        int length,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        bool preserveTerminalSoftHyphen,
        DocxPageNumber? dynamicFieldPageNumber,
        int[]? spanStarts = null)
    {
        var key = (start, length, preserveTerminalSoftHyphen);
        if (measureMemo.TryGetValue(key, out double cached))
        {
            return cached;
        }

        IReadOnlyList<DocxTextSpan> sliced = SliceTextSpans(spans, start, length, spanStarts);
        // Clean segments skip both normalizers exactly: each returns its input unchanged
        // when there is nothing to rewrite, so slicing straight into field measurement
        // computes the identical width without the per-slice scans.
        double width = segmentHasHiddenBreaks || segmentHasDynamicFields
            ? MeasureTextSpansForWrapping(sliced, fontSize, textMeasurer, tabStops, defaultTabStopPoints, preserveTerminalSoftHyphen, dynamicFieldPageNumber)
            : MeasureTextSpans(sliced, fontSize, textMeasurer, tabStops, defaultTabStopPoints);
        measureMemo[key] = width;
        return width;
    }

    private static bool SpansOverlapDynamicField(IReadOnlyList<DocxTextSpan> spans, int start, int length)
    {
        int spanStart = 0;
        int end = start + length;
        foreach (DocxTextSpan span in spans)
        {
            int spanEnd = spanStart + span.Text.Length;
            if (spanEnd > start && spanStart < end && span.StyleRun.FieldKind == DocxFieldKind.NumPages)
            {
                return true;
            }

            if (spanEnd >= end)
            {
                break;
            }

            spanStart = spanEnd;
        }

        return false;
    }

    // RV13: per-token-chain average advance used to skip repeat full-remainder
    // measures. Remainders produced while wrapping one token chain share the
    // chain end (token.Start + token.Length), which uniquely identifies the
    // chain within a segment, while font size, tab stops and field state are
    // fixed for the wrapping call. An estimated overflow skips the full
    // measure and proceeds to the break search; an estimated fit always falls
    // through to a confirming real measure, so break decisions match full
    // measurement. Like the slice memo, averages live for one segment only.
    private static bool TryEstimateChainOverflow(
        Dictionary<int, double> chainAverages,
        TextToken token,
        double maxWidth,
        out double averageCharWidth)
    {
        if (chainAverages.TryGetValue(token.Start + token.Length, out averageCharWidth) &&
            averageCharWidth * token.Length > maxWidth + LineFitRoundoff)
        {
            return true;
        }

        averageCharWidth = 0d;
        return false;
    }

    private static void RecordChainAverageWidth(
        Dictionary<int, double> chainAverages,
        TextToken token,
        double tokenWidth)
    {
        if (token.Length > 0)
        {
            chainAverages[token.Start + token.Length] = tokenWidth / token.Length;
        }
    }

    private static DocxWrappedTextLine CreateWrappedTextLine(
        string text,
        IReadOnlyList<DocxTextSpan> spans,
        int start,
        int length,
        bool endsWithIntraTokenBreak,
        int[]? spanStarts = null)
    {
        string lineText = text.Substring(start, length);
        bool preserveTerminalSoftHyphen = endsWithIntraTokenBreak && lineText.EndsWith('\u00AD');
        IReadOnlyList<DocxTextSpan> sliced = SliceTextSpans(spans, start, length, spanStarts);
        IReadOnlyList<DocxTextSpan> normalized = NormalizeHiddenBreakSpans(sliced, preserveTerminalSoftHyphen);
        int? objectOffset = null;
        if (normalized.Any(span => span.IsInlineObjectMarker))
        {
            int visibleLength = 0;
            foreach (DocxTextSpan span in normalized)
            {
                if (span.IsInlineObjectMarker) { objectOffset = visibleLength; }
                else { visibleLength += span.Text.Length; }
            }
        }
        return new DocxWrappedTextLine(
            ReferenceEquals(normalized, sliced) ? lineText : string.Concat(normalized.Select(span => span.Text)),
            normalized,
            endsWithIntraTokenBreak) { InlineObjectCharOffset = objectOffset, SourceTextStart = start };
    }

    private static int FindSpanIndex(int[] spanStarts, int position)
    {
        // Binary search for the span containing position; spanStarts holds one
        // cumulative start per span plus the total.
        int index = Array.BinarySearch(spanStarts, 0, spanStarts.Length - 1, position);
        return index >= 0 ? Math.Min(index, spanStarts.Length - 2) : Math.Max(0, ~index - 1);
    }

    private static IReadOnlyList<DocxTextSpan> SliceTextSpans(
        IReadOnlyList<DocxTextSpan> spans,
        int start,
        int length,
        int[]? spanStarts = null)
    {
        if (length == 0)
        {
            return [];
        }

        var sliced = new List<DocxTextSpan>();
        int spanIndex = 0;
        int spanStart = 0;
        if (spanStarts is not null)
        {
            // R07.2: seek the first overlapping span instead of re-walking.
            spanIndex = FindSpanIndex(spanStarts, start);
            spanStart = spanStarts[spanIndex];
        }

        int end = start + length;
        for (int i = spanIndex; i < spans.Count; i++)
        {
            DocxTextSpan span = spans[i];
            int spanEnd = spanStart + span.Text.Length;
            int sliceStart = Math.Max(start, spanStart);
            int sliceEnd = Math.Min(end, spanEnd);
            if (sliceStart < sliceEnd)
            {
                int spanOffset = sliceStart - spanStart;
                sliced.Add(span with
                {
                    Text = span.Text[spanOffset..(sliceEnd - spanStart)],
                    SourceTextOffsetInRun = span.SourceTextOffsetInRun + spanOffset
                });
            }

            if (spanEnd >= end)
            {
                break;
            }

            spanStart = spanEnd;
        }

        return sliced;
    }

    private static double MeasureTextSpansForWrapping(
        IReadOnlyList<DocxTextSpan> spans,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        bool preserveTerminalSoftHyphen,
        DocxPageNumber? dynamicFieldPageNumber)
    {
        return MeasureTextSpans(
            NormalizeDynamicFieldMeasurementSpans(NormalizeHiddenBreakSpans(spans, preserveTerminalSoftHyphen), dynamicFieldPageNumber),
            fontSize,
            textMeasurer,
            tabStops,
            defaultTabStopPoints);
    }

    private static IReadOnlyList<DocxTextSpan> NormalizeDynamicFieldMeasurementSpans(
        IReadOnlyList<DocxTextSpan> spans,
        DocxPageNumber? pageNumber)
    {
        if (pageNumber is null ||
            !spans.Any(span => span.StyleRun.FieldKind == DocxFieldKind.NumPages))
        {
            return spans;
        }

        return spans
            .Select(span => span.StyleRun.FieldKind == DocxFieldKind.NumPages
                ? span with { Text = DocxFieldText.Resolve(span.StyleRun, span.Text, pageNumber, pageNumber.Value.Physical) }
                : span)
            .ToArray();
    }

    private static IReadOnlyList<DocxTextSpan> NormalizeHiddenBreakSpans(
        IReadOnlyList<DocxTextSpan> spans,
        bool preserveTerminalSoftHyphen)
    {
        if (!spans.Any(span => span.Text.IndexOf('\u00AD') >= 0 || span.Text.IndexOf('\u200B') >= 0))
        {
            return spans;
        }

        var normalized = new List<DocxTextSpan>(spans.Count);
        for (int index = 0; index < spans.Count; index++)
        {
            DocxTextSpan span = spans[index];
            AddHiddenBreakNormalizedSpans(span, preserveTerminalSoftHyphen && index == spans.Count - 1 && span.Text.EndsWith('\u00AD'));
        }

        return normalized;

        void AddHiddenBreakNormalizedSpans(DocxTextSpan span, bool preserveTerminalSoftHyphen)
        {
            int chunkStart = 0;
            for (int index = 0; index < span.Text.Length; index++)
            {
                if (span.StyleRun.LiteralNoteMarkerOffset == span.SourceTextOffsetInRun + index ||
                    !IsHiddenBreakCharacter(span.Text[index], preserveTerminalSoftHyphen && index == span.Text.Length - 1))
                {
                    continue;
                }

                AddHiddenBreakNormalizedSpan(normalized, span, chunkStart, index);
                chunkStart = index + 1;
            }

            AddHiddenBreakNormalizedSpan(normalized, span, chunkStart, span.Text.Length);
        }
    }

    private static void AddHiddenBreakNormalizedSpan(
        List<DocxTextSpan> normalized,
        DocxTextSpan span,
        int start,
        int end)
    {
        if (end <= start)
        {
            return;
        }

        normalized.Add(span with
        {
            Text = span.Text[start..end],
            SourceTextOffsetInRun = span.SourceTextOffsetInRun + start
        });
    }

    private static bool IsHiddenBreakCharacter(char value, bool preserveTerminalSoftHyphen)
    {
        return OoxTextBreakRules.IsOptionalBreakMarker(value) &&
            (value != '\u00AD' || !preserveTerminalSoftHyphen);
    }

    private static List<TextToken> TokenizeSpaces(string text, int start, int length)
    {
        // Keep source ranges, including spaces that a joiner binds to adjacent text.
        var tokens = new List<TextToken>();
        int end = start + length;
        for (int index = start; index < end;)
        {
            int next;
            bool space = OoxTextBreakRules.IsBreakableWhitespaceChar(text[index]);
            if (space)
            {
                next = OoxTextBreakRules.EndOfBreakableSpaces(text, index, end);
                space = next == end || !OoxTextBreakRules.IsWordJoiner(text[next]);
            }
            else
            {
                next = index + 1;
                while (next < end && !OoxTextBreakRules.IsBreakableWhitespaceChar(text[next])) next++;
            }

            if (tokens.Count > 0 && tokens[^1].IsBreakableWhitespace == space)
            {
                var preceding = tokens[^1];
                tokens[^1] = preceding with { Length = next - preceding.Start };
            }
            else
            {
                tokens.Add(new TextToken(index, next - index, space));
            }
            index = next;
        }

        return tokens;
    }

    private static bool HasNonWhitespace(string text, int start, int length)
    {
        for (int i = start; i < start + length; i++)
        {
            if (!char.IsWhiteSpace(text[i]))
            {
                return true;
            }
        }

        return false;
    }


    private static class DocxLineBreakOpportunities
    {
        private const string Characters = "-/\\\u00AD\u200B\u2010\u2012\u2013\u2014";

        public static bool IsOpportunityAt(string text, int boundary)
        {
            char before = text[boundary - 1];
            // An explicit zero-width space takes precedence over a word joiner.
            return Characters.Contains(before) &&
                (before == '\u200B' || boundary == text.Length || !OoxTextBreakRules.IsWordJoiner(text[boundary]));
        }

        public static bool ContainsOpportunity(string text) => text.AsSpan().ContainsAny(Characters);

        public static bool IsEastAsianBoundary(string text, int boundary)
        {
            char before = text[boundary - 1];
            char after = text[boundary];
            if (char.IsAscii(before) && char.IsAscii(after)) return false;
            if (char.IsHighSurrogate(before) || char.IsLowSurrogate(after)) return false;
            if (IsHangulSyllable(before) && IsHangulSyllable(after)) return true;

            if (IsKanaNonstarter(after)) return false;
            bool beforeIdeograph = IsHan(before) || IsKana(before) || char.IsLowSurrogate(before) && boundary >= 2 &&
                Rune.TryCreate(text[boundary - 2], before, out var previousRune) && IsHan(previousRune.Value);
            bool afterIdeograph = IsHan(after) || IsKana(after) || char.IsHighSurrogate(after) && boundary + 1 < text.Length &&
                Rune.TryCreate(after, text[boundary + 1], out var followingRune) && IsHan(followingRune.Value);
            bool beforeLatin = char.IsAsciiLetterOrDigit(before);
            bool afterLatin = char.IsAsciiLetterOrDigit(after);
            // Opening punctuation stays with what follows it. Closing punctuation
            // stays with what precedes it. Latin and digit chains remain whole.
            return beforeIdeograph && (afterIdeograph || afterLatin) ||
                afterIdeograph && beforeLatin ||
                (beforeIdeograph || beforeLatin) && IsWideOpeningPunctuation(after) ||
                (afterIdeograph || afterLatin) && IsWideClosingPunctuation(before);
        }

        // The ordered path checks spans individually only to decide whether it
        // needs to join them. WrapWords checks the resulting source boundaries.
        public static bool MayHaveEastAsianBoundary(string text)
        {
            foreach (char character in text)
                if (IsHan(character) || IsKana(character) || IsHangulSyllable(character) || char.IsSurrogate(character) ||
                    IsWideOpeningPunctuation(character) || IsWideClosingPunctuation(character)) return true;
            return false;
        }

        private static bool IsHan(int value) => value is >= 0x3400 and <= 0x4DBF or
            >= 0x4E00 and <= 0x9FFF or >= 0xF900 and <= 0xFAFF or
            >= 0x20000 and <= 0x2FA1F or >= 0x30000 and <= 0x323AF;

        private static bool IsKana(char value) => value is >= '\u3041' and <= '\u3096' or
            >= '\u30A1' and <= '\u30FA' || IsKanaNonstarter(value);

        // These Japanese starters stay with their preceding character in strict
        // line breaking (Unicode UAX #14 CJ and NS).
        private static bool IsKanaNonstarter(char value) => value is
            'ぁ' or 'ぃ' or 'ぅ' or 'ぇ' or 'ぉ' or 'っ' or 'ゃ' or 'ゅ' or 'ょ' or 'ゎ' or 'ゕ' or 'ゖ' or
            'ァ' or 'ィ' or 'ゥ' or 'ェ' or 'ォ' or 'ッ' or 'ャ' or 'ュ' or 'ョ' or 'ヮ' or 'ヵ' or 'ヶ' or
            'ー' or 'ゝ' or 'ゞ' or 'ヽ' or 'ヾ' or >= '\u31F0' and <= '\u31FF' or >= '\uFF67' and <= '\uFF70';

        private static bool IsHangulSyllable(char value) => value is >= '\uAC00' and <= '\uD7A3';

        private static bool IsWideOpeningPunctuation(char character) =>
            DocxScriptClassifier.IsEastAsianRune(character) && char.GetUnicodeCategory(character) == UnicodeCategory.OpenPunctuation;

        // Unicode's closing class also includes East Asian commas and stops.
        private static bool IsWideClosingPunctuation(char character) =>
            character is '\u3001' or '\u3002' or '\uFE10' or '\uFE11' or '\uFE12' or '\uFE50' or '\uFE52' or
                '\uFF0C' or '\uFF0E' or '\uFF61' or '\uFF64' ||
            DocxScriptClassifier.IsEastAsianRune(character) && char.GetUnicodeCategory(character) == UnicodeCategory.ClosePunctuation;
    }

    private readonly record struct TextToken(int Start, int Length, bool IsBreakableWhitespace);
}
