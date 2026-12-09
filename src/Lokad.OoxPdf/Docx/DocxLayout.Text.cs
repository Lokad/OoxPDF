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
    private static DocxTextSpan[] CreateTextSpans(IReadOnlyList<DocxTextRun> runs, DocxPageNumber? pageNumber, int? pageCount)
    {
        if (runs.Count != 0 && runs.All(run => run.Text.Length == 0 || run.EffectiveProperties.Hidden))
        {
            for (int i = 0; i < runs.Count; i++)
            {
                if (!runs[i].EffectiveProperties.Hidden)
                {
                    return [CreateTextSpan(" ", runs[i], i)];
                }
            }

            return [];
        }

        return runs
            .Select((run, index) => (run, index))
            .Where(item => item.run.Text.Length != 0 && !item.run.EffectiveProperties.Hidden)
            .Select(item => CreateTextSpan(DocxFieldText.Resolve(item.run, item.run.Text, pageNumber, pageCount), item.run, item.index))
            .ToArray();
    }

    private static DocxTextSpan CreateTextSpan(string text, DocxTextRun run, int fallbackSourceRunIndex)
    {
        return new DocxTextSpan(
            text,
            run,
            run.SourceRunIndex >= 0 ? run.SourceRunIndex : fallbackSourceRunIndex,
            Math.Max(0, run.SourceTextOffsetInRun));
    }

    private static void AppendRowEndSpace(List<DocxTextLineLayout> lines, DocxParagraph paragraph,
        DocxTextRun firstRun, double fontSize, IDocxTextMeasurer textMeasurer)
    {
        for (int index = lines.Count - 1; index >= 0; index--)
        {
            DocxTextLineLayout line = lines[index];
            if (!ReferenceEquals(line.SourceParagraph, paragraph) || line.Text.Length == 0)
                continue;

            double width = textMeasurer.MeasureText(firstRun, " ", fontSize);
            lines[index] = line with
            {
                Text = line.Text + " ",
                Width = line.Width + width,
                Segments =
                [
                    .. line.Segments,
                    new DocxTextSegmentLayout(" ", firstRun, line.X + line.Width, width, fontSize,
                        BaselineOffsetY: 0d, PdfCharacterSpacing: 0d,
                        PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.None,
                        CompensatePdfCharacterSpacing: true, SourceTextRunIndex: -1, SourceTextOffsetInRun: 0,
                        Role: DocxTextSegmentRole.BreakSpill),
                ],
            };
            return;
        }
    }

    private static double GetParagraphFontSize(DocxParagraph paragraph)
    {
        // Object-only and empty paragraphs still have an authored metric owner.
        return DocxLineMetrics.GetMetricRuns(paragraph).Select(run => run.EffectiveProperties.FontSize)
            .DefaultIfEmpty(paragraph.ParagraphMarkFontSize ?? DocxDefaults.FontSizePoints).Max();
    }

    // W6-e: tab-stop positions join scaled space (Office: margin-relative design offsets
    // scale uniformly - explicit stops per the w6-tabstop probe, default intervals per the
    // w6-deftab probe); fixedScale reuses the layout spacing scale (identical in every mode).
    private static IReadOnlyList<DocxTabStop> ScaleTabStopPositions(IReadOnlyList<DocxTabStop> tabStops, double fixedScale)
    {
        if (Math.Abs(fixedScale - 1d) < 0.000000001d)
        {
            return tabStops;
        }

        return tabStops
            .Select(tabStop => tabStop.PositionPoints is null
                ? tabStop
                : tabStop with { PositionPoints = tabStop.PositionPoints * fixedScale })
            .ToArray();
    }

    private static IReadOnlyList<DocxTabStop> ResolveBodyTabStops(DocxParagraph paragraph, double scale)
    {
        var stops = ScaleTabStopPositions(paragraph.EffectiveProperties.TabStops, scale);
        double inset = GetParagraphTextStartOffset(paragraph, scale);
        if (stops.Count == 0 || inset <= 0d || inset != GetParagraphFirstLineIndentOffset(paragraph, scale) ||
            !DocxPlainBodyFrame.HasPlainTextContent(paragraph)) return stops;

        // The authored stops use the body margin. Wrapping and painting measure from the indented line origin.
        return stops.Select(stop => stop.PositionPoints is { } position
            ? stop with { PositionPoints = position - inset }
            : stop).ToArray();
    }

    private static IReadOnlyList<DocxTabStop>? ResolveFirstLineHangingTabStops(DocxParagraph paragraph,
        IReadOnlyList<DocxTabStop> authoredStops, double scale)
    {
        if (paragraph.SuppressHangingIndentTab || paragraph.ListLabel is not null ||
            paragraph.EffectiveProperties.Indent.HangingPoints is not > 0d ||
            !paragraph.Runs.Any(run => run.Text.Contains('\t')))
            return null;

        // The implicit stop lies at the continuation origin in the first
        // line's coordinates. The authored stop list retains its own basis.
        double position = GetParagraphTextStartOffset(paragraph, scale) - GetParagraphFirstLineIndentOffset(paragraph, scale);
        if (position <= .001d || authoredStops.Any(stop => stop.PositionPoints is { } authored &&
            Math.Abs(authored - position) <= .001d && (IsPositioningTabStop(stop.Kind) || stop.Kind == DocxTabStopKind.Clear)))
            return null;

        return [.. authoredStops, new DocxTabStop(position, null, "left", null)];
    }

    private static IReadOnlyList<DocxTextSegmentLayout> CreateTextSegments(
        IReadOnlyList<DocxTextSpan> spans,
        double lineX,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints)
    {
        IReadOnlyList<DocxTabField> fields = SplitTabFields(spans);
        var segments = new List<DocxTextSegmentLayout>(spans.Count);
        double currentWidth = 0d;
        foreach (DocxTabField field in fields)
        {
            if (field.TabRun is null)
            {
                currentWidth = AddTextFieldSegments(segments, field.Spans, lineX + currentWidth, fontSize, textMeasurer) - lineX;
                continue;
            }

            DocxResolvedTabStop tabStop = ResolveNextTabStop(currentWidth, tabStops, defaultTabStopPoints);
            var (fieldWidth, decimalAlignmentWidth) = MeasureTextFieldSpans(field.Spans, fontSize, textMeasurer,
                alignDecimal: tabStop.Kind == DocxTabStopKind.Decimal);
            var (fieldStart, fieldEnd) = GetAlignedTabFieldBounds(tabStop, fieldWidth, decimalAlignmentWidth);
            int firstSegment = segments.Count;
            AddTextFieldSegments(segments, field.Spans, lineX + fieldStart, fontSize, textMeasurer);
            if (segments.Count > firstSegment &&
                DocxTabLeader.Create(tabStop.LeaderValue, field.TabRun, fieldStart - currentWidth) is { } leader)
            {
                segments[firstSegment] = segments[firstSegment] with { TabLeader = leader };
            }
            currentWidth = fieldEnd;
        }

        return segments;


    }

    private static IReadOnlyList<(double EndOffset, DocxTabLeader Leader)> ResolveBlankTabLeaders(
        DocxParagraph paragraph, DocxWrappedTextLine line, double availableWidth,
        IReadOnlyList<DocxTabStop> tabStops, double defaultTabStopPoints, CancellationToken cancellationToken)
    {
        tabStops = line.TabStopsOverride ?? tabStops;
        if (line.Text.Length == 0 || line.Text.AsSpan().ContainsAnyExcept('\t') ||
            !tabStops.Any(stop => stop.LeaderValue == "underscore") ||
            paragraph.InlineReferences.Count != 0 || !DocxPlainBodyFrame.IsPlainParagraph(paragraph)) return [];

        List<(double EndOffset, DocxTabLeader Leader)>? leaders = null;
        double advance = 0d;
        foreach (var span in line.Spans)
        foreach (char _ in span.Text)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var stop = ResolveNextTabStop(advance, tabStops, defaultTabStopPoints);
            var (start, end) = GetAlignedTabFieldBounds(stop, 0d, null);
            if (end > availableWidth || stop.Kind is not (DocxTabStopKind.Left or DocxTabStopKind.Right)) return [];
            if (stop.LeaderValue == "underscore" && DocxTabLeader.Create(stop.LeaderValue, span.StyleRun, start - advance) is { } leader)
                (leaders ??= []).Add((start, leader));
            else if (!HasNoTabLeader(stop.LeaderValue)) return [];
            advance = end;
        }
        return leaders is null ? [] : leaders;
    }

    private static (double EndOffset, DocxTabLeader? Leader)? ResolveTerminalBodyTab(
        DocxWrappedTextLine line, double availableWidth,
        double fontSize, IDocxTextMeasurer textMeasurer, IReadOnlyList<DocxTabStop> tabStops)
    {
        int tab = line.Text.IndexOf('\t');
        if (tab <= 0 || tab != line.Text.Length - 1 || string.IsNullOrWhiteSpace(line.Text)) return null;

        var fields = SplitTabFields(line.Spans);
        if (fields.Count != 2 || fields[1].TabRun is not { } tabRun) return null;
        double advance = MeasureTextFieldSpans(fields[0].Spans, fontSize, textMeasurer).Width;
        var authored = FindNextAuthoredTabStop(advance, line.TabStopsOverride ?? tabStops);
        if (authored is not { Kind: DocxTabStopKind.Left or DocxTabStopKind.Right } stop ||
            !(HasNoTabLeader(stop.LeaderValue) || stop.LeaderValue == "dot") ||
            !TryFitAlignedTabField(stop, 0d, null, advance, availableWidth, out double end)) return null;

        return (end, DocxTabLeader.Create(stop.LeaderValue, tabRun, end - advance));
    }

    private static double MeasureTextSpans(
        IReadOnlyList<DocxTextSpan> spans,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints)
    {
        IReadOnlyList<DocxTabField> fields = SplitTabFields(spans);
        double currentWidth = 0d;
        foreach (DocxTabField field in fields)
        {
            if (field.TabRun is null)
            {
                currentWidth += MeasureTextFieldSpans(field.Spans, fontSize, textMeasurer).Width;
                continue;
            }

            DocxResolvedTabStop tabStop = ResolveNextTabStop(currentWidth, tabStops, defaultTabStopPoints);
            var (fieldWidth, decimalAlignmentWidth) = MeasureTextFieldSpans(field.Spans, fontSize, textMeasurer,
                alignDecimal: tabStop.Kind == DocxTabStopKind.Decimal);
            currentWidth = GetAlignedTabFieldBounds(tabStop, fieldWidth, decimalAlignmentWidth).End;
        }

        return currentWidth;
    }

    private static double MeasureTextSpansForLayout(
        IReadOnlyList<DocxTextSpan> spans,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        DocxPageNumber? dynamicFieldPageNumber)
    {
        return MeasureTextSpans(
            NormalizeDynamicFieldMeasurementSpans(spans, dynamicFieldPageNumber),
            fontSize,
            textMeasurer,
            tabStops,
            defaultTabStopPoints);
    }

    private static double MeasureDrawableTextSpansForLayout(
        IReadOnlyList<DocxTextSpan> spans,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        DocxPageNumber? dynamicFieldPageNumber)
    {
        int length = spans.Sum(span => span.Text.Length);
        int drawableLength = FindDrawableTextLength(spans);
        IReadOnlyList<DocxTextSpan> drawableSpans = drawableLength == length
            ? spans
            : SliceTextSpans(spans, 0, drawableLength);
        return MeasureTextSpansForLayout(drawableSpans, fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber);
    }

    // RV05: justified-stretch X refinement. Mid-line images on justified lines sit at
    // the stretched run position: the unjustified prefix measurement plus the distributed
    // stretch of every justification space before the image offset. Numbered first lines
    // keep the plain measurement (their segments are not stretched).
    private static double MeasureMidLineBeforeWidth(
        IReadOnlyList<DocxTextSpan> lineSpans,
        int lineCharOffset,
        DocxParagraph paragraph,
        bool firstLine,
        bool finalWrappedLine,
        double paragraphWidth,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints,
        DocxPageNumber? dynamicFieldPageNumber,
        double lineImageWidth = 0d)
    {
        double plainWidth = MeasureTextSpansForLayout(SliceTextSpans(lineSpans, 0, lineCharOffset), fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber);
        if (firstLine && paragraph.ListLabel is not null)
        {
            return plainWidth;
        }

        double drawableLineWidth = MeasureDrawableTextSpansForLayout(lineSpans, fontSize, textMeasurer, tabStops, defaultTabStopPoints, dynamicFieldPageNumber);
        if (!ShouldJustifyTextLine(paragraph.EffectiveProperties.Alignment, finalWrappedLine, drawableLineWidth, paragraphWidth, lineSpans))
        {
            return plainWidth;
        }

        int stretchableSpaces = CountStretchableJustificationSpaces(lineSpans);
        double extraPerSpace = Math.Max(0d, paragraphWidth - lineImageWidth - drawableLineWidth) / stretchableSpaces;
        int drawableLength = FindDrawableTextLength(lineSpans);
        int prefixLength = Math.Min(lineCharOffset, drawableLength);
        int seen = 0;
        int prefixSpaces = 0;
        foreach (DocxTextSpan span in lineSpans)
        {
            foreach (char c in span.Text)
            {
                if (seen++ >= prefixLength)
                {
                    break;
                }

                if (IsJustificationSpace(c))
                {
                    prefixSpaces++;
                }
            }
        }

        return plainWidth + prefixSpaces * extraPerSpace;
    }

    // RV05: true inline flow. Segments starting at or past a placed image move right by its
    // width, so following text starts after the image instead of overlapping it. Numbered
    // first lines and tabbed lines keep unshifted segments.
    private static IReadOnlyList<DocxTextSegmentLayout> ShiftSegmentsPastMidLineImages(
        IReadOnlyList<DocxTextSegmentLayout> segments,
        IReadOnlyList<DocxTextSpan> lineSpans,
        DocxParagraph paragraph,
        bool firstLine,
        double lineX,
        IReadOnlyList<(double BoundaryX, double Shift)> imageShifts)
    {
        if (imageShifts.Count == 0 || (firstLine && paragraph.ListLabel is not null))
        {
            return segments;
        }

        foreach (DocxTextSpan span in lineSpans)
        {
            if (span.Text.IndexOf((char)9) >= 0)
            {
                return segments;
            }
        }

        var shifted = new List<DocxTextSegmentLayout>(segments.Count);
        foreach (DocxTextSegmentLayout segment in segments)
        {
            double start = segment.X - lineX;
            double delta = 0d;
            foreach ((double boundaryX, double shift) in imageShifts)
            {
                if (start >= boundaryX - 0.01)
                {
                    delta += shift;
                }
            }

            shifted.Add(delta == 0d ? segment : segment with { X = segment.X + delta });
        }

        return shifted;
    }

    private static bool ShouldJustifyTextLine(
        DocxTextAlignment alignment,
        bool isLastLine,
        double drawableLineWidth,
        double paragraphWidth,
        IReadOnlyList<DocxTextSpan> spans)
    {
        return alignment == DocxTextAlignment.Justified &&
            !isLastLine &&
            paragraphWidth - drawableLineWidth > 0.001d &&
            CountStretchableJustificationSpaces(spans) > 0 &&
            !spans.Any(span => span.Text.IndexOf('\t') >= 0);
    }

    private static IReadOnlyList<DocxTextSegmentLayout> CreateJustifiedTextSegments(
        IReadOnlyList<DocxTextSpan> spans,
        double lineX,
        double drawableLineWidth,
        double paragraphWidth,
        double lineImageWidth,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        IReadOnlyList<DocxTabStop> tabStops,
        double defaultTabStopPoints)
    {
        int stretchableSpaces = CountStretchableJustificationSpaces(spans);
        if (stretchableSpaces == 0 || spans.Any(span => span.Text.IndexOf('\t') >= 0))
        {
            return CreateTextSegments(spans, lineX, fontSize, textMeasurer, tabStops, defaultTabStopPoints);
        }

        // RV05 calibration (Word 16.0 justimg probe): justification stretch fills only the
        // text share of the line, so placed image widths leave the stretch budget before spaces
        // share it (stacking full-width text stretch under image shifts overflowed the margin).
        double extraPerSpace = Math.Max(0d, paragraphWidth - lineImageWidth - drawableLineWidth) / stretchableSpaces;
        int drawableLength = FindDrawableTextLength(spans);
        IReadOnlyList<DocxTextSpan> drawableSpans = SliceTextSpans(spans, 0, drawableLength);
        var segments = new List<DocxTextSegmentLayout>(drawableSpans.Count);
        double segmentX = lineX;
        bool hasPrecedingContent = false;
        for (int i = 0; i < drawableSpans.Count; i++)
        {
            DocxTextSpan span = drawableSpans[i];
            segmentX = AddJustifiedSpanSegments(span, segmentX, extraPerSpace, fontSize, textMeasurer, segments, ref hasPrecedingContent);
            if (i + 1 < drawableSpans.Count)
            {
                segmentX += DocxTextSpacing.BoundarySpacing(span.StyleRun, span.Text,
                    drawableSpans[i + 1].StyleRun, drawableSpans[i + 1].Text);
            }
        }

        return segments;
    }

    private static double AddJustifiedSpanSegments(DocxTextSpan span, double segmentX, double extraPerSpace,
        double fontSize, IDocxTextMeasurer textMeasurer, List<DocxTextSegmentLayout> segments, ref bool hasPrecedingContent)
    {
        double spanFontSize = GetTextSpanFontSize(span, fontSize);
        double baselineOffset = GetTextSpanBaselineOffset(span, fontSize);
        int start = 0;
        while (start < span.Text.Length)
        {
            bool isSpace = IsJustificationSpace(span.Text[start]);
            int end = start + 1;
            while (end < span.Text.Length && IsJustificationSpace(span.Text[end]) == isSpace)
            {
                end++;
            }

            string text = span.Text[start..end];
            double width = textMeasurer.MeasureText(span.StyleRun, text, spanFontSize);
            if (!isSpace || hasPrecedingContent)
            {
                segments.Add(new DocxTextSegmentLayout(
                    text,
                    span.StyleRun,
                    segmentX,
                    isSpace ? 0d : width,
                    spanFontSize,
                    baselineOffset,
                    SourceTextRunIndex: isSpace ? -1 : span.SourceTextRunIndex,
                    SourceTextOffsetInRun: span.SourceTextOffsetInRun + start, PdfCharacterSpacing: 0d,
                    PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.None, CompensatePdfCharacterSpacing: !isSpace,
                    Role: isSpace ? DocxTextSegmentRole.JustificationSpace : DocxTextSegmentRole.Text));
                hasPrecedingContent = true;
            }
            segmentX += isSpace ? width + text.Length * extraPerSpace : width;

            start = end;
        }

        return segmentX;
    }

    private static int CountStretchableJustificationSpaces(IReadOnlyList<DocxTextSpan> spans)
    {
        int drawableLength = FindDrawableTextLength(spans);
        int seen = 0;
        int count = 0;
        foreach (DocxTextSpan span in spans)
        {
            foreach (char c in span.Text)
            {
                if (seen++ >= drawableLength)
                {
                    return count;
                }

                if (IsJustificationSpace(c))
                {
                    count++;
                }
            }
        }

        return count;
    }

    private static int FindDrawableTextLength(IReadOnlyList<DocxTextSpan> spans)
    {
        int length = spans.Sum(span => span.Text.Length);
        int index = length;
        for (int spanIndex = spans.Count - 1; spanIndex >= 0; spanIndex--)
        {
            string text = spans[spanIndex].Text;
            for (int i = text.Length - 1; i >= 0; i--)
            {
                index--;
                if (!OoxTextBreakRules.IsBreakableWhitespaceChar(text[i]))
                {
                    return index + 1;
                }
            }
        }

        return 0;
    }

    private static bool IsJustificationSpace(char c)
    {
        return c == ' ';
    }

    private sealed class DocxTabField(DocxTextRun? tabRun, int tabOffset = -1)
    {
        public DocxTextRun? TabRun { get; } = tabRun;
        public int TabOffset { get; } = tabOffset;

        public List<DocxTextSpan> Spans { get; } = [];
    }

    private readonly record struct DocxResolvedTabStop(double PositionPoints, DocxTabStopKind Kind, string? LeaderValue = null);

    private static IReadOnlyList<DocxTabField> SplitTabFields(IReadOnlyList<DocxTextSpan> spans)
    {
        var fields = new List<DocxTabField> { new(tabRun: null) };
        int spanOffset = 0;
        foreach (DocxTextSpan span in spans)
        {
            if (span.IsCollapsedTab)
            {
                spanOffset += span.Text.Length;
                continue;
            }
            int start = 0;
            for (int i = 0; i < span.Text.Length; i++)
            {
                if (span.Text[i] != '\t')
                {
                    continue;
                }

                AddTabFieldSpan(fields[^1], span, start, i);
                fields.Add(new DocxTabField(span.StyleRun, spanOffset + i));
                start = i + 1;
            }

            AddTabFieldSpan(fields[^1], span, start, span.Text.Length);
            spanOffset += span.Text.Length;
        }

        return fields;
    }

    private static void AddTabFieldSpan(DocxTabField field, DocxTextSpan source, int start, int end)
    {
        if (end <= start)
        {
            return;
        }

        field.Spans.Add(new DocxTextSpan(
            source.Text[start..end],
            source.StyleRun,
            source.SourceTextRunIndex,
            source.SourceTextOffsetInRun + start) { SpaceAdvanceAdjustment = source.SpaceAdvanceAdjustment });
    }

    private static double AddTextFieldSegments(
        List<DocxTextSegmentLayout> segments,
        IReadOnlyList<DocxTextSpan> spans,
        double segmentX,
        double fontSize,
        IDocxTextMeasurer textMeasurer)
    {
        for (int i = 0; i < spans.Count; i++)
        {
            DocxTextSpan span = spans[i];
            double spanFontSize = GetTextSpanFontSize(span, fontSize);
            double baselineOffset = GetTextSpanBaselineOffset(span, fontSize);
            segmentX = AddTextSegment(
                span.StyleRun,
                span.SourceTextRunIndex,
                span.SourceTextOffsetInRun,
                span.Text,
                segmentX,
                spanFontSize,
                baselineOffset,
                span.SpaceAdvanceAdjustment);
            if (i + 1 < spans.Count)
            {
                segmentX += DocxTextSpacing.BoundarySpacing(span.StyleRun, span.Text, spans[i + 1].StyleRun, spans[i + 1].Text);
            }
        }

        return segmentX;

        double AddTextSegment(DocxTextRun styleRun, int sourceTextRunIndex, int sourceTextOffsetInRun,
            string text, double segmentX, double fontSize, double baselineOffset, double spaceAdvanceAdjustment)
        {
            int leadingSpaces = CountLeadingOfficeSeparatedSpaces();
            if (leadingSpaces == 0 || leadingSpaces == text.Length)
            {
                double width = textMeasurer.MeasureText(styleRun, text, fontSize) + spaceAdvanceAdjustment;
                segments.Add(new DocxTextSegmentLayout(
                    text,
                    styleRun,
                    segmentX,
                    width,
                    fontSize,
                    baselineOffset,
                    SourceTextRunIndex: sourceTextRunIndex,
                    SourceTextOffsetInRun: sourceTextOffsetInRun, PdfCharacterSpacing: 0d, PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.None, CompensatePdfCharacterSpacing: true, Role: DocxTextSegmentRole.Text));
                return segmentX + width;
            }

            string spaceText = text[..leadingSpaces];
            double spaceWidth = textMeasurer.MeasureText(styleRun, spaceText, fontSize);
            segments.Add(new DocxTextSegmentLayout(
                spaceText,
                styleRun,
                segmentX,
                spaceWidth,
                fontSize,
                baselineOffset,
                SourceTextRunIndex: sourceTextRunIndex,
                SourceTextOffsetInRun: sourceTextOffsetInRun, PdfCharacterSpacing: 0d, PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.None, CompensatePdfCharacterSpacing: true, Role: DocxTextSegmentRole.Text));
            segmentX += spaceWidth + DocxTextSpacing.BoundarySpacing(styleRun, spaceText, styleRun, text[leadingSpaces..]);

            string bodyText = text[leadingSpaces..];
            double bodyWidth = textMeasurer.MeasureText(styleRun, bodyText, fontSize);
            segments.Add(new DocxTextSegmentLayout(
                bodyText,
                styleRun,
                segmentX,
                bodyWidth,
                fontSize,
                baselineOffset,
                SourceTextRunIndex: sourceTextRunIndex,
                SourceTextOffsetInRun: sourceTextOffsetInRun + leadingSpaces, PdfCharacterSpacing: 0d, PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.None, CompensatePdfCharacterSpacing: true, Role: DocxTextSegmentRole.Text));
            return segmentX + bodyWidth;

            int CountLeadingOfficeSeparatedSpaces()
            {
                int count = 0;
                while (count < text.Length && text[count] == ' ')
                {
                    count++;
                }

                return count;
            }
        }
    }

    private static (double Width, double? DecimalAnchor) MeasureTextFieldSpans(
        IReadOnlyList<DocxTextSpan> spans,
        double fontSize,
        IDocxTextMeasurer textMeasurer,
        bool alignDecimal = false)
    {
        double width = 0d;
        double? decimalAnchor = null;
        for (int i = 0; i < spans.Count; i++)
        {
            DocxTextSpan span = spans[i];
            double spanFontSize = GetTextSpanFontSize(span, fontSize);
            if (alignDecimal && decimalAnchor is null)
            {
                int separator = FindDecimalTabSeparator(span.Text);
                if (separator >= 0)
                    decimalAnchor = width + textMeasurer.MeasureText(span.StyleRun, span.Text[..separator], spanFontSize);
            }

            width += textMeasurer.MeasureText(span.StyleRun, span.Text, spanFontSize) + span.SpaceAdvanceAdjustment;
            if (i + 1 < spans.Count)
            {
                width += DocxTextSpacing.BoundarySpacing(span.StyleRun, span.Text, spans[i + 1].StyleRun, spans[i + 1].Text);
            }
        }

        // A decimal field without a separator aligns its trailing edge.
        return (width, alignDecimal ? decimalAnchor ?? width : null);
    }

    private static int FindDecimalTabSeparator(ReadOnlySpan<char> text) => text.IndexOfAny('.', ',');

    private static (double Start, double End) GetAlignedTabFieldBounds(
        DocxResolvedTabStop tabStop, double fieldWidth, double? decimalAlignmentWidth)
    {
        double stop = tabStop.PositionPoints;
        if (tabStop.Kind == DocxTabStopKind.Right)
        {
            return (stop - fieldWidth, stop);
        }

        if (decimalAlignmentWidth is { } anchor)
        {
            double start = stop - anchor;
            return (start, start + fieldWidth);
        }

        return tabStop.Kind == DocxTabStopKind.Center
            ? (stop - (fieldWidth / 2d), stop + (fieldWidth / 2d))
            : (stop, stop + fieldWidth);
    }

    private static bool TryFitAlignedTabField(DocxResolvedTabStop stop, double fieldWidth, double? decimalAnchor,
        double previousAdvance, double availableWidth, out double start)
    {
        var bounds = GetAlignedTabFieldBounds(stop, fieldWidth, decimalAnchor);
        start = bounds.Start;
        return double.IsFinite(start) && start >= previousAdvance && FitsLineAdvance(bounds.End, availableWidth);
    }

    private static double? ResolveImplicitCellDecimalStop(DocxParagraph paragraph, bool fitText,
        double scale, CancellationToken cancellationToken)
    {
        // The cell supplies a leading tab for one effective decimal positioning stop.
        // Explicit tabs and numbered or fitted text retain their own layout.
        if (fitText || paragraph.ListLabel is not null) return null;
        double? position = null;
        foreach (var stop in paragraph.EffectiveProperties.TabStops)
        {
            cancellationToken.ThrowIfCancellationRequested();
            DocxTabStopKind kind = stop.Kind;
            if (!IsPositioningTabStop(kind)) continue;
            if (position is not null || kind != DocxTabStopKind.Decimal ||
                stop.PositionPoints is not { } points || !HasNoTabLeader(stop.LeaderValue)) return null;
            double scaled = points * scale;
            if (!double.IsFinite(scaled) || scaled <= .001d) return null;
            position = scaled;
        }
        if (position is null) return null;
        foreach (var run in paragraph.Runs)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (run.Text.Contains('\t')) return null;
        }
        return position;
    }

    private static bool HasNoTabLeader(string? leader) =>
        leader is null || string.Equals(leader, "none", StringComparison.OrdinalIgnoreCase);

    private static bool IsPositioningTabStop(DocxTabStopKind kind) =>
        kind is not (DocxTabStopKind.Bar or DocxTabStopKind.Clear);

    private static double GetTextSpanFontSize(DocxTextSpan span, double fallbackFontSize)
    {
        double fontSize = span.StyleRun.EffectiveProperties.FontSize;
        double nominalFontSize = fontSize > 0d ? fontSize : fallbackFontSize;
        return DocxVerticalAlignMetrics.ResolveFontSize(nominalFontSize, span.StyleRun);
    }

    private static double GetTextSpanBaselineOffset(DocxTextSpan span, double fallbackFontSize)
    {
        double fontSize = span.StyleRun.EffectiveProperties.FontSize;
        double nominalFontSize = fontSize > 0d ? fontSize : fallbackFontSize;
        return DocxVerticalAlignMetrics.ResolveBaselineOffset(nominalFontSize, span.StyleRun);
    }

    private static DocxResolvedTabStop ResolveNextTabStop(double width, IReadOnlyList<DocxTabStop> tabStops, double defaultTabStopPoints)
    {
        if (FindNextAuthoredTabStop(width, tabStops) is { } stop) return stop;
        double defaultStop = defaultTabStopPoints > 0d ? defaultTabStopPoints : WordDefaultTabStopPoints;
        return new DocxResolvedTabStop((Math.Floor(width / defaultStop) + 1d) * defaultStop, DocxTabStopKind.Left);
    }

    private static DocxResolvedTabStop? FindNextAuthoredTabStop(double width, IReadOnlyList<DocxTabStop> tabStops)
    {
        foreach (DocxTabStop tabStop in tabStops.OrderBy(tabStop => tabStop.PositionPoints))
        {
            if (tabStop.PositionPoints is { } position && position > width + 0.001d)
            {
                DocxTabStopKind kind = tabStop.Kind;
                if (IsPositioningTabStop(kind))
                {
                    return new DocxResolvedTabStop(position, kind, tabStop.LeaderValue);
                }
            }
        }

        return null;
    }

    // RV05: ordered inline atoms (body path). Images carrying a recorded source run
    // in a text-mixed paragraph attach to the wrapped line spanning their character
    // offset instead of emitting as blocks after paragraph text.
    // Use the container's print scale before width fitting, in both measurement
    // and placement. Natural static stories map their complete frame afterward.
    private static (double Width, double Height) ResolveInlineImageSize(DocxInlineImage image, double availableWidth, double scale) =>
        ResolveInlineExtentSize(image.WidthPoints, image.HeightPoints, availableWidth, scale);

    private static (double Width, double Height) ResolveInlineExtentSize(
        double widthPoints, double heightPoints, double availableWidth, double scale)
    {
        double width = Math.Min(availableWidth, widthPoints * scale);
        double height = widthPoints > 0d ? heightPoints * width / widthPoints : heightPoints * scale;
        return (width, height);
    }

    private static double ResolveInlineImageExtraBelow(DocxInlineImage image, double textDescender,
        IDocxStaticTextMetricsProvider? metrics) =>
        metrics is not null && image.SourceRunStyle is { } owner
            ? Math.Max(0d, metrics.MeasureWindowsDescender(owner, owner.EffectiveProperties.FontSize) - textDescender) : 0d;

    private sealed record DocxMidLineImage(DocxInlineImage Image, int LineCharOffset, double Width, double Height,
        double AdvanceBefore, double ExtraBelow, bool KeepsFixedTextBoxExtent);
    private sealed record DocxMidLinePlan(List<DocxMidLineImage>[] ImagesByLine, double[] LineImageWidths, double[] ShiftAboveHeights, double[] SourceShiftAboveHeights, bool[] PlacedMask)
    {
        public double ExtraBelow(int lineIndex) => ImagesByLine[lineIndex].Select(image => image.ExtraBelow).DefaultIfEmpty(0d).Max();
    }
    private static DocxMidLinePlan? CreateMidLinePlan(
        DocxParagraph paragraph,
        IReadOnlyList<DocxTextSpan> textSpans,
        DocxWrappedTextLine[] lines,
        double firstLineMaxWidth,
        double continuationLineMaxWidth,
        double baselineOffset,
        double imageScale = 1d,
        IDocxTextMeasurer? textMeasurer = null,
        bool hasFixedTextBoxFlowClip = false)
    {
        List<(int ImageIndex, DocxInlineImage Image)> affined = new List<(int ImageIndex, DocxInlineImage Image)>();
        for (int i = 0; i < paragraph.Images.Count; i++)
        {
            if (paragraph.Images[i].SourceRunIndex >= 0)
            {
                affined.Add((i, paragraph.Images[i]));
            }
        }
        bool hasText = false;
        foreach (DocxTextSpan span in textSpans)
        {
            if (span.Text.Length != 0)
            {
                hasText = true;
                break;
            }
        }
        if (!hasText || affined.Count == 0)
        {
            return null;
        }
        List<DocxMidLineImage>[] imagesByLine = new List<DocxMidLineImage>[lines.Length];
        double[] lineImageWidths = new double[lines.Length];
        double[] shiftAboveHeights = new double[lines.Length];
        double[] sourceShiftAboveHeights = new double[lines.Length];
        bool[] placedMask = new bool[paragraph.Images.Count];
        for (int lineIndex = 0; lineIndex < lines.Length; lineIndex++)
        {
            imagesByLine[lineIndex] = new List<DocxMidLineImage>();
            shiftAboveHeights[lineIndex] = 0d;
        }
        var metrics = textMeasurer as IDocxStaticTextMetricsProvider;
        double textDescender = metrics is null ? 0d : textSpans.Select(span =>
            metrics.MeasureWindowsDescender(span.StyleRun, span.StyleRun.EffectiveProperties.FontSize)).DefaultIfEmpty(0d).Max();
        foreach ((int imageIndex, DocxInlineImage image) in affined
            .OrderBy(item => item.Image.SourceRunIndex)
            .ThenBy(item => item.Image.SourceTextOffsetInRun)
            .ThenBy(item => item.Image.SourceOrderInRun))
        {
            int position = ResolveInlineImageCharOffset(textSpans, image);
            // Wrapping owns source starts, including explicit breaks and hidden
            // characters omitted from paint. An image at the next start belongs
            // to that next line. Resolve its visible offset from that line's spans.
            int targetLine = lines.Length - 1;
            for (int lineIndex = 0; lineIndex + 1 < lines.Length; lineIndex++)
            {
                if (position < lines[lineIndex + 1].SourceTextStart)
                {
                    targetLine = lineIndex;
                    break;
                }
            }
            int lineOffset = ResolveInlineImageCharOffset(lines[targetLine].Spans, image);
            double maxWidth = targetLine == 0 ? firstLineMaxWidth : continuationLineMaxWidth;
            // A terminal picture on its own soft-break line uses the authored extent under the textbox clip.
            bool keepsFixedTextBoxExtent = hasFixedTextBoxFlowClip && lineOffset == 0 && targetLine > 0 &&
                lines[targetLine].Text.Length == 0 && !FitsLineAdvance(image.WidthPoints * imageScale, maxWidth) &&
                paragraph is { Images.Count: 1, Equations.Count: 0, InlineTextBoxes.Count: 0,
                    InlineContent: [.., DocxInlineBreak, DocxInlinePicture { Image: var ownedPicture }] } &&
                ReferenceEquals(ownedPicture, image) && DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph) &&
                SupportsAuthoredRasterPictureExtent(image);
            var (width, height) = ResolveInlineImageSize(image, keepsFixedTextBoxExtent ? double.PositiveInfinity : maxWidth, imageScale);
            // Text-prefix measurement excludes pictures. Retain their preceding
            // advance once, so every container places the ordered objects alike.
            double extraBelow = ResolveInlineImageExtraBelow(image, textDescender, metrics);
            imagesByLine[targetLine].Add(new DocxMidLineImage(image, lineOffset, width, height,
                lineImageWidths[targetLine], extraBelow, keepsFixedTextBoxExtent));
            lineImageWidths[targetLine] += width;
            // RV05 calibration (Word 16.0): the image top pins to the natural line top,
            // so the baseline drops by image height minus ascent; the advance below never grows.
            shiftAboveHeights[targetLine] = Math.Max(shiftAboveHeights[targetLine], height - baselineOffset);
            sourceShiftAboveHeights[targetLine] = Math.Max(sourceShiftAboveHeights[targetLine], height / imageScale - baselineOffset);
            placedMask[imageIndex] = true;
        }
        return new DocxMidLinePlan(imagesByLine, lineImageWidths, shiftAboveHeights, sourceShiftAboveHeights, placedMask);
    }
}
