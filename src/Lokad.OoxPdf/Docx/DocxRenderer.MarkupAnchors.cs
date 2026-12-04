using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private static bool OwnsCommentTextEndpoint(DocxParagraph paragraph, DocxCommentRange range,
        DocxTextLineLayout line, DocxPageNumber pageNumber, int pageCount, bool closing, CancellationToken token)
    {
        // A selected run or inline item can wrap. Its endpoint belongs to the
        // fragment containing the first/last visible source character.
        var endpoint = ResolveCommentTextEndpoint(paragraph, range, line.InlineFrame is not null,
            pageNumber, pageCount, closing, token);
        return endpoint is not { } source || line.Segments.Any(segment =>
            segment.SourceTextRunIndex == source.Run && segment.SourceTextOffsetInRun <= source.Offset &&
            source.Offset - segment.SourceTextOffsetInRun < segment.Text.Length);
    }

    private static (int Run, int Offset)? ResolveCommentTextEndpoint(DocxParagraph paragraph,
        DocxCommentRange range, bool hasOrderedFrame, DocxPageNumber pageNumber, int pageCount, bool closing,
        CancellationToken token)
    {
        if (range.StartInlineItemIndex is int first && range.EndInlineItemIndex is int end &&
            paragraph.InlineContent is { } items)
        {
            if (first < 0 || end <= first || end > items.Count) return null;
            for (int step = 0; step < end - first; step++)
            {
                token.ThrowIfCancellationRequested();
                switch (items[closing ? end - step - 1 : first + step])
                {
                    case DocxInlineText text when IsLiteral(text.Run):
                        if (FindCharacter(text.Run, text.Run.Text.AsSpan(text.Start, text.Length), text.Start) is { } source)
                            return source;
                        break;
                    case DocxInlineText text when text.Run.EffectiveProperties.Hidden:
                    case DocxInlineTab:
                    case DocxInlineBreak:
                        break;
                    case DocxInlineText text when hasOrderedFrame && text.Run.SourceRunIndex >= 0 && text.Run.FieldKind is not null:
                        // Ordered layout measures the expanded counter at the
                        // placeholder's source offset.
                        return DocxFieldText.TryResolve(text.Run, text.Run.Text.Substring(text.Start, text.Length),
                            pageNumber, pageCount, out string value) ? FindCharacter(text.Run, value, text.Start) : null;
                    default:
                        // An object or generated value needs its own placed
                        // endpoint. Keep the existing bracket in that case.
                        return null;
                }
            }
            return null;
        }

        if (range.StartSourceRunIndex is not int firstRun || range.EndSourceRunIndex is not int lastRun ||
            firstRun < 0 || lastRun < firstRun || paragraph.Equations.Count != 0 || paragraph.Images.Count != 0 ||
            paragraph.InlineTextBoxes.Count != 0) return null;
        int firstOffset = range.StartTextOffset ?? 0;
        int lastOffset = range.EndTextOffset ?? int.MaxValue;
        for (int step = 0; step < paragraph.Runs.Count; step++)
        {
            token.ThrowIfCancellationRequested();
            DocxTextRun run = paragraph.Runs[closing ? paragraph.Runs.Count - step - 1 : step];
            if (run.SourceRunIndex < firstRun || run.SourceRunIndex > lastRun || run.EffectiveProperties.Hidden) continue;
            int from = run.SourceRunIndex == firstRun ? Math.Clamp(firstOffset - run.SourceTextOffsetInRun, 0, run.Text.Length) : 0;
            int through = run.SourceRunIndex == lastRun ? Math.Clamp(lastOffset - run.SourceTextOffsetInRun, 0, run.Text.Length) : run.Text.Length;
            if (through <= from) continue;
            if (!IsLiteral(run)) return null;
            if (FindCharacter(run, run.Text.AsSpan(from, through - from), from) is { } source) return source;
        }
        return null;

        (int Run, int Offset)? FindCharacter(DocxTextRun run, ReadOnlySpan<char> text, int start)
        {
            for (int step = 0; step < text.Length; step++)
            {
                if ((step & 1023) == 0) token.ThrowIfCancellationRequested();
                int offset = closing ? text.Length - step - 1 : step;
                char character = text[offset];
                if (!char.IsWhiteSpace(character) && !char.IsControl(character) && character != '\u00ad')
                    return (run.SourceRunIndex, run.SourceTextOffsetInRun + start + offset);
            }
            return null;
        }

        static bool IsLiteral(DocxTextRun run) => run.SourceRunIndex >= 0 && !run.EffectiveProperties.Hidden &&
            run.FieldKind is null && run.SourceDrawingIndexInRun is null && !run.IsAutomaticNoteReferenceMarker;
    }

    private static DocxTextLineLayout ResolveCommentAnchorLine(
        DocxTextLineLayout fallbackLine,
        IReadOnlyList<DocxTextLineLayout> anchorTextLines,
        DocxParagraph paragraph,
        DocxInlineReference reference,
        DocxMarkupContext markupContext)
    {
        DocxCommentRange? range = paragraph.CommentRanges.FirstOrDefault(range =>
            string.Equals(range.Id, reference.Id, StringComparison.Ordinal));
        if (range is not null &&
            TryResolveCommentRangeEndAnchor(fallbackLine, anchorTextLines, paragraph, range,
                UsesWordCompatibleAllMarkupTextProfile(markupContext), out DocxTextLineLayout anchorLine, out _))
        {
            return anchorLine;
        }

        foreach (DocxTextLineLayout candidateLine in EnumerateCommentAnchorSearchLines(fallbackLine, anchorTextLines, paragraph))
        {
            if (TryResolveSourceOffsetAnchorX(candidateLine, reference.SourceRunIndex, reference.TextOffsetInRun, out _) ||
                TryResolvePreviousSourceRunEndAnchorX(candidateLine, reference.SourceRunIndex, minimumSourceRunIndex: null, out _))
            {
                return candidateLine;
            }
        }

        return fallbackLine;
    }

    private static bool TryResolveCommentRangeEndAnchor(
        DocxTextLineLayout line,
        IReadOnlyList<DocxTextLineLayout> anchorTextLines,
        DocxParagraph paragraph,
        DocxCommentRange range,
        bool preferCompleteSourceRunEnd,
        out DocxTextLineLayout anchorLine,
        out double anchorX)
    {
        // Ordered extents include formulas and pictures, so source annotations
        // consume the final placed geometry instead of reconstructing it from prose.
        if (range.StartInlineItemIndex is int start && range.EndInlineItemIndex is int end && end > start)
        {
            DocxTextLineLayout? last = null;
            int lastItem = -1;
            double lastEnd = 0d;
            foreach (var candidate in EnumerateCommentAnchorSearchLines(line, anchorTextLines, paragraph))
                foreach (var extent in candidate.InlineSourceExtents)
                    if (extent.ItemIndex >= start && extent.ItemIndex < end &&
                        (extent.ItemIndex > lastItem || extent.ItemIndex == lastItem &&
                         (candidate.SourceLineIndex ?? -1) >= (last?.SourceLineIndex ?? -1)))
                    {
                        if (!ReferenceEquals(last, candidate) || lastItem != extent.ItemIndex) lastEnd = 0d;
                        last = candidate;
                        lastItem = extent.ItemIndex;
                        lastEnd = Math.Max(lastEnd, extent.EndOffset);
                    }
            if (last is not null)
            {
                anchorLine = last;
                anchorX = last.X + lastEnd;
                return true;
            }
        }
        foreach (DocxTextLineLayout candidateLine in EnumerateCommentAnchorSearchLines(line, anchorTextLines, paragraph))
        {
            if (TryResolveSourceOffsetAnchorX(candidateLine, range.EndSourceRunIndex, range.EndTextOffset, out anchorX))
            {
                anchorLine = candidateLine;
                return true;
            }
        }

        if (preferCompleteSourceRunEnd &&
            TryResolveCompletePreviousSourceRunEnd(line, anchorTextLines, paragraph, range, out anchorLine, out anchorX))
        {
            return true;
        }

        foreach (DocxTextLineLayout candidateLine in EnumerateCommentAnchorSearchLines(line, anchorTextLines, paragraph))
        {
            if (TryResolvePreviousSourceRunEndAnchorX(candidateLine, range.EndSourceRunIndex, range.StartSourceRunIndex, out anchorX))
            {
                anchorLine = candidateLine;
                return true;
            }
        }

        foreach (DocxTextLineLayout candidateLine in EnumerateCommentAnchorSearchLines(line, anchorTextLines, paragraph))
        {
            if (TryResolveSourceRunEndAnchorX(candidateLine, range.StartSourceRunIndex, out anchorX))
            {
                anchorLine = candidateLine;
                return true;
            }
        }

        anchorLine = line;
        anchorX = 0d;
        return false;
    }

    private static bool TryResolveCompletePreviousSourceRunEnd(
        DocxTextLineLayout line,
        IReadOnlyList<DocxTextLineLayout> anchorTextLines,
        DocxParagraph paragraph,
        DocxCommentRange range,
        out DocxTextLineLayout anchorLine,
        out double anchorX)
    {
        anchorLine = line;
        anchorX = 0d;
        if (line.Story?.Kind is not (DocxStoryKind.Body or DocxStoryKind.TableCell) || range.EndSourceRunIndex is not { } endRun ||
            endRun <= 0 || range.EndTextOffset != 0)
        {
            return false;
        }

        // An end marker between source runs has no visible segment of its own.
        // Find the terminal fragment across the paragraph, then require the
        // complete preceding source run on this page before moving the anchor.
        var fragments = EnumerateCommentAnchorSearchLines(line, anchorTextLines, paragraph)
            .SelectMany(candidate => candidate.Segments.Select(segment => (Line: candidate, Segment: segment)))
            .Where(item => item.Segment.SourceTextRunIndex >= 0 && item.Segment.SourceTextRunIndex < endRun &&
                (range.StartSourceRunIndex is null || item.Segment.SourceTextRunIndex >= range.StartSourceRunIndex.Value))
            .ToArray();
        if (fragments.Length == 0)
        {
            return false;
        }

        int runIndex = fragments.Max(item => item.Segment.SourceTextRunIndex);
        int expectedRunIndex = paragraph.Runs.Where(run => run.SourceRunIndex >= 0 && run.SourceRunIndex < endRun &&
                (range.StartSourceRunIndex is null || run.SourceRunIndex >= range.StartSourceRunIndex.Value))
            .Select(run => run.SourceRunIndex).DefaultIfEmpty(-1).Max();
        if (runIndex != expectedRunIndex)
        {
            return false;
        }
        DocxTextRun[] sourceRuns = paragraph.Runs.Where(run => run.SourceRunIndex == runIndex).ToArray();
        if (sourceRuns.Length == 0)
        {
            return false;
        }
        int expectedEnd = sourceRuns.Max(run => run.SourceTextOffsetInRun + run.Text.Length);
        var terminal = fragments.Where(item => item.Segment.SourceTextRunIndex == runIndex)
            .OrderByDescending(item => item.Segment.SourceTextOffsetInRun + item.Segment.Text.Length).First();
        if (terminal.Segment.SourceTextOffsetInRun + terminal.Segment.Text.Length != expectedEnd)
        {
            return false;
        }

        anchorLine = terminal.Line;
        anchorX = terminal.Segment.X + Math.Max(0d, terminal.Segment.Width);
        return true;
    }

    private static (double? Depth, double? Top) ResolveCommentAnchorFrame(
        DocxTextLineLayout line, DocxParagraph paragraph, DocxInlineReference reference,
        DocxMarkupContext markupContext, DocxOccupiedLineBox? measuredBodyBox = null)
    {
        if (!UsesWordCompatibleAllMarkupTextProfile(markupContext)) return (null, null);
        bool exact = DocxInlineLineGeometry.TryGetExactBodyLineBox(line, out var authored);
        if (line.InlineFrame is null && !exact && measuredBodyBox is null)
            return (null, null);
        DocxCommentRange? range = paragraph.CommentRanges.FirstOrDefault(range =>
            string.Equals(range.Id, reference.Id, StringComparison.Ordinal));
        if (range is null || !TryResolveWordCompatibleCommentRangeBounds(line, range,
                ResolveTextEmissionXOffset(markupContext), out _, out _, out _))
            return (null, null);
        // Source selection tops own balloon placement, independently of the
        // connector. Natural body struts include unselected runs on the line;
        // exact slots retain their authored bounds. Other/unmeasured anchors
        // keep the established connector and placement contracts.
        if (exact) return (authored.Height - authored.BaselineInset,
            line.BaselineY - ResolveTextEmissionBaselineOffset(markupContext) + authored.BaselineInset);
        if (measuredBodyBox is { } bodyBox) return (null,
            line.BaselineY - ResolveTextEmissionBaselineOffset(markupContext) + bodyBox.BaselineInset);
        return (Math.Max(-WordCompatibleAllMarkupCommentRangeFillBaselineYOffsetPoints,
            DocxInlineLineGeometry.VerticalExtents(line).Below), null);
    }

    private static double ResolveCommentAnchorX(
        DocxTextLineLayout line,
        IReadOnlyList<DocxTextLineLayout> anchorTextLines,
        DocxParagraph paragraph,
        DocxInlineReference reference,
        DocxMarkupContext markupContext)
    {
        DocxCommentRange? range = paragraph.CommentRanges.FirstOrDefault(range =>
            string.Equals(range.Id, reference.Id, StringComparison.Ordinal));
        if (range is not null)
        {
            if (UsesWordCompatibleAllMarkupTextProfile(markupContext))
            {
                if (TryResolveFractionNumeratorCommentPoint(line, range, out double pointX))
                    return pointX + ResolveTextEmissionXOffset(markupContext);
                if (TryResolveCommentRangeEndAnchor(line, anchorTextLines, paragraph, range, true,
                    out _, out double wordCompatibleRangeEndX))
                    return wordCompatibleRangeEndX + ResolveTextEmissionXOffset(markupContext) -
                        WordCompatibleAllMarkupConnectorBodyAnchorInsetPoints;
            }

            if (TryResolveSourceOffsetAnchorX(line, range.StartSourceRunIndex, range.StartTextOffset, out double startX))
            {
                return startX + ResolveTextEmissionXOffset(markupContext);
            }

            if (TryResolveSourceOffsetAnchorX(line, range.EndSourceRunIndex, range.EndTextOffset, out double endX))
            {
                return endX + ResolveTextEmissionXOffset(markupContext);
            }
        }

        return ResolveInlineReferenceAnchorX(line, reference) + ResolveTextEmissionXOffset(markupContext);
    }

    private static bool TryResolveFractionNumeratorCommentPoint(DocxTextLineLayout line, DocxCommentRange range, out double x)
    {
        x = 0d;
        // A standalone inline fraction has a measured leading edge owned by
        // the whole fraction. Compound equations need argument-local geometry.
        if (!range.InFractionNumerator || range.StartInlineItemIndex is not int sourceIndex ||
            line.SourceParagraph?.InlineContent is not { } items || sourceIndex < 0 || sourceIndex >= items.Count ||
            items[sourceIndex] is not DocxInlineEquation { Equation.Content.Children: [DocxMathFraction] })
            return false;

        foreach (var extent in line.InlineSourceExtents)
        {
            if (extent.ItemIndex != sourceIndex || !extent.IsMath || extent.EndOffset <= extent.StartOffset) continue;
            x = line.X + extent.StartOffset;
            return double.IsFinite(x);
        }
        return false;
    }

    private static IEnumerable<DocxTextLineLayout> EnumerateCommentAnchorSearchLines(
        DocxTextLineLayout line,
        IReadOnlyList<DocxTextLineLayout> anchorTextLines,
        DocxParagraph paragraph)
    {
        yield return line;
        foreach (DocxTextLineLayout candidateLine in anchorTextLines)
        {
            if (!ReferenceEquals(candidateLine, line) &&
                ReferenceEquals(candidateLine.SourceParagraph, paragraph))
            {
                yield return candidateLine;
            }
        }
    }

    private static double ResolveInlineReferenceAnchorX(DocxTextLineLayout line, DocxInlineReference reference)
    {
        if (reference.SourceRunIndex < 0)
        {
            return line.X + Math.Max(0d, line.Width) * 0.5d;
        }

        if (TryResolveSourceOffsetAnchorX(line, reference.SourceRunIndex, reference.TextOffsetInRun, out double anchorX))
        {
            return anchorX;
        }

        return line.X + Math.Max(0d, line.Width) * 0.5d;
    }

    private static bool TryResolveSourceOffsetAnchorX(
        DocxTextLineLayout line,
        int? sourceRunIndex,
        int? textOffsetInRun,
        out double anchorX)
    {
        anchorX = 0d;
        if (sourceRunIndex is not { } runIndex || runIndex < 0)
        {
            return false;
        }

        int offset = Math.Max(0, textOffsetInRun ?? 0);
        foreach (DocxTextSegmentLayout segment in line.Segments)
        {
            if (segment.SourceTextRunIndex != runIndex)
            {
                continue;
            }

            int segmentStart = Math.Max(0, segment.SourceTextOffsetInRun);
            int segmentEnd = segmentStart + segment.Text.Length;
            if (offset < segmentStart || offset > segmentEnd)
            {
                continue;
            }

            if (segment.Text.Length == 0)
            {
                anchorX = segment.X;
                return true;
            }

            double ratio = Math.Clamp((offset - segmentStart) / (double)segment.Text.Length, 0d, 1d);
            anchorX = segment.X + Math.Max(0d, segment.Width) * ratio;
            return true;
        }

        return false;
    }

    private static bool TryResolvePreviousSourceRunEndAnchorX(
        DocxTextLineLayout line,
        int? sourceRunIndex,
        int? minimumSourceRunIndex,
        out double anchorX)
    {
        anchorX = 0d;
        if (sourceRunIndex is not { } runIndex)
        {
            return false;
        }

        int previousRunIndex = line.Segments
            .Where(segment =>
                segment.SourceTextRunIndex < runIndex &&
                (minimumSourceRunIndex is null || segment.SourceTextRunIndex >= minimumSourceRunIndex.Value))
            .Select(segment => segment.SourceTextRunIndex)
            .DefaultIfEmpty(-1)
            .Max();
        return previousRunIndex >= 0 &&
            TryResolveSourceRunEndAnchorX(line, previousRunIndex, out anchorX);
    }

    private static bool TryResolveSourceRunEndAnchorX(
        DocxTextLineLayout line,
        int? sourceRunIndex,
        out double anchorX)
    {
        anchorX = 0d;
        if (sourceRunIndex is not { } runIndex)
        {
            return false;
        }

        DocxTextSegmentLayout[] segments = line.Segments
            .Where(segment => segment.SourceTextRunIndex == runIndex)
            .ToArray();
        if (segments.Length == 0)
        {
            return false;
        }

        anchorX = segments.Max(segment => segment.X + Math.Max(0d, segment.Width));
        return true;
    }

    private static IEnumerable<(DocxTableRowLayout Row, double AnchorYOffset)> EnumerateMarkupBalloonTableRows(
        DocxLayoutPage page,
        IReadOnlyList<DocxFloatingDrawingLayout> floatingDrawings,
        DocxMarkupContext markupContext, CancellationToken cancellationToken)
    {
        foreach (DocxTableRowLayout row in EnumerateTableRows(page.StaticTableRows))
        {
            yield return (row, 0d);
        }

        foreach (DocxInlineTextBoxLayout box in page.StaticInlineTextBoxes)
        {
            foreach (DocxTableRowLayout row in box.TableRows)
            {
                foreach (DocxTableRowLayout nested in EnumerateTableRows(row))
                {
                    yield return (nested, 0d);
                }
            }
        }

        foreach (DocxTableRowLayout row in EnumerateTableRows(page.Items))
        {
            yield return (row, 0d);
        }

        foreach (DocxPlacedRelatedStoryLayout story in page.PlacedRelatedStories)
        {
            var frame = ResolvePlacedStoryPaintFrame(story, markupContext, page.Height);
            // Notes expose physical row bounds to both marker painters. Only
            // balloon-anchor resolution subsequently consumes the body Y offset.
            // Keep that adapter explicit, sharing the row painter's fitting proof.
            FloatingTextBoxEmissionMap? map = frame.Map is { } mapping ? mapping with { XOffset = 0d, YOffset = 0d } : null;
            foreach (DocxTableRowLayout row in story.TableRows)
            {
                var painted = ResolvePlacedStoryTablePaintFrame(story, row, map, cancellationToken);
                double offset = ReferenceEquals(painted, row) ? 0d : markupContext.WordCompatibleTextYOffset;
                foreach (var nested in EnumerateTableRows(painted)) yield return (nested, offset);
            }
        }

        foreach (DocxTableRowLayout row in EnumerateFloatingDrawingTextBoxTableRows(floatingDrawings))
        {
            yield return (row, 0d);
        }

        foreach (DocxLayoutItem item in page.Items)
        {
            if (item is not DocxInlineTextBoxLayout box)
            {
                continue;
            }

            foreach (DocxTableRowLayout row in box.TableRows)
            {
                foreach (DocxTableRowLayout nested in EnumerateTableRows(row))
                {
                    yield return (nested, 0d);
                }
            }
        }

        foreach (DocxPlacedRelatedStoryLayout story in page.PlacedRelatedStories)
        {
            foreach (DocxTableRowLayout row in EnumerateFloatingDrawingTextBoxTableRows(story.FloatingDrawings))
            {
                yield return (row, 0d);
            }
        }
    }

    private static IEnumerable<DocxTableRowLayout> EnumerateTableRows(IEnumerable<DocxLayoutItem> items)
    {
        foreach (DocxLayoutItem item in items)
        {
            if (item is DocxTableRowLayout row)
            {
                foreach (DocxTableRowLayout nested in EnumerateTableRows(row))
                {
                    yield return nested;
                }
            }
        }
    }

    private static IEnumerable<DocxTableRowLayout> EnumerateTableRows(IEnumerable<DocxTableRowLayout> rows)
    {
        foreach (DocxTableRowLayout row in rows)
        {
            foreach (DocxTableRowLayout nested in EnumerateTableRows(row))
            {
                yield return nested;
            }
        }
    }

    private static IEnumerable<DocxTableRowLayout> EnumerateTableRows(DocxTableRowLayout row)
    {
        yield return row;
        foreach (DocxTableCellLayout cell in row.Cells)
        {
            foreach (DocxTableRowLayout nestedRow in cell.NestedRows)
            {
                foreach (DocxTableRowLayout nested in EnumerateTableRows(nestedRow))
                {
                    yield return nested;
                }
            }

            foreach (DocxInlineTextBoxLayout box in cell.InlineTextBoxes)
            {
                foreach (DocxTableRowLayout boxRow in box.TableRows)
                {
                    foreach (DocxTableRowLayout nested in EnumerateTableRows(boxRow))
                    {
                        yield return nested;
                    }
                }
            }
        }
    }

    private static string TableBalloonKey(DocxTableRowLayout row)
    {
        return (row.Story?.ToKindString() ?? string.Empty) +
            ":" + (row.Story?.VariantType ?? string.Empty) +
            ":" + row.Table.SourceBlockIndex.ToString(CultureInfo.InvariantCulture) +
            ":" + row.Table.TableIndex.ToString(CultureInfo.InvariantCulture);
    }

    private static string TableRowBalloonKey(DocxTableRowLayout row)
    {
        return TableBalloonKey(row) +
            ":" + row.RowIndex.ToString(CultureInfo.InvariantCulture);
    }

    private static string TableCellBalloonKey(DocxTableRowLayout row, int cellIndex)
    {
        return TableRowBalloonKey(row) +
            ":" + cellIndex.ToString(CultureInfo.InvariantCulture);
    }
}
