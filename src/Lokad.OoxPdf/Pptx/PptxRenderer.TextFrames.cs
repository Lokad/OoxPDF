using System.Globalization;
using System.Text;
using System.Xml.Linq;

using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static async ValueTask<TableVerticalSlots?> MeasureTableVerticalSlotsAsync(
        PptxTextFrameModel frame, string value, double rowHeight, PptxRenderContext context)
    {
        PptxTextOrientation orientation = ParseTextOrientation(value);
        bool mixed = orientation is PptxTextOrientation.EastAsianVertical or PptxTextOrientation.MongolianVertical;
        if ((!mixed && orientation is not (PptxTextOrientation.WordArtVertical or PptxTextOrientation.WordArtVerticalRightToLeft)) ||
            frame is not { Orientation: PptxTextOrientation.Horizontal, TextRotationDegrees: 0d, ColumnCount: 1,
                BodyProperties: { OrientationValue: null, VerticalAnchor: TextVerticalAnchor.Top,
                    AnchorCenter: not true, RightToLeftColumns: false } } ||
            !(HasAbsentAutofit(frame.BodyProperties) || HasNoAutoFit(frame.BodyProperties)) ||
            !HasNoTextWarp(frame.TextBody) ||
            frame.Paragraphs is not [var paragraph] || !UsesUnindentedVisibleParagraph(paragraph) ||
            paragraph.Style is not { LineSpacing: { IsAbsolute: true, IsExplicit: true } spacing, SpacingBefore: 0d, SpacingAfter: 0d } ||
            paragraph.Runs.Count == 0)
            return null;

        var style = paragraph.Runs[0].Style;
        double advance = ReadLineAdvance(spacing, style.FontSize);
        double height = rowHeight - frame.Insets.Top - frame.Insets.Bottom;
        if (!double.IsFinite(advance) || advance <= 0d || Math.Abs(height - advance) > PptxTextMetricRules.CoordinateTolerance)
            return null;

        var estimator = new TextAdvanceEstimator(context.FontResolver, context.CancellationToken);
        var flow = await BuildTextFlowFrameAsync(frame, context.Document, estimator).ConfigureAwait(false);
        double baseline = ReadBaselineMetric(style.FontSize, style, estimator, frame.UseOfficeBaselineFloor, spacing).Value;
        if (baseline <= 0d || baseline > height) return null;
        var runs = flow.Paragraphs[0].Runs;
        int glyphCount = 0;
        bool followsText = false;
        List<TableVerticalGlyph>? mixedGlyphs = mixed ? new() : null;
        TableVerticalGlyph? previousGlyph = null;
        foreach (var run in runs)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (run.Source.Kind == PptxTextRunKind.Break && followsText)
            {
                followsText = false;
                previousGlyph = null;
                continue;
            }

            if (!TryReadUnscaledVerticalTextSegment(run, style, out var segment))
                return null;
            foreach (char character in segment.Text)
            {
                if (!char.IsAsciiLetterOrDigit(character) || ++glyphCount * advance > frame.TextWidth)
                    return null;
                double width = estimator.Measure(character.ToString(), style.FontSize, style.Typeface,
                    style.Bold, style.Italic, characterSpacing: 0d, kerningEnabled: false);
                if (width <= 0d || width > advance) return null;

                if (mixedGlyphs is not null)
                {
                    if (MeasureMixedVerticalGlyph(character, style, width, advance, height, baseline, estimator) is not { } glyph ||
                        previousGlyph is { } previous && (previous.Sideways == glyph.Sideways ||
                            previous.Advance + glyph.Advance <= height + PptxTextMetricRules.CoordinateTolerance))
                        return null;
                    mixedGlyphs.Add(glyph);
                    previousGlyph = glyph;
                    continue;
                }

                // Exact line spacing can be shorter than the painted font.
                // Keep ordinary row sizing if the slot would clip its glyphs.
                double above = style.FontSize * PdfFallbackFont.AscentEm;
                double below = style.FontSize * PdfFallbackFont.DescentEm;
                if (estimator.ResolveGlyphFont(style.Typeface, style.Bold, style.Italic, character) is { Font: { } font })
                {
                    if (font.UnitsPerEm == 0 || !font.TryGetGlyphBounds(font.MapCodePoint(character), out var bounds))
                        return null;
                    double scale = style.FontSize / font.UnitsPerEm;
                    above = bounds.YMax * scale;
                    below = -bounds.YMin * scale;
                }
                if (baseline - above < -PptxTextMetricRules.CoordinateTolerance ||
                    baseline + below > height + PptxTextMetricRules.CoordinateTolerance)
                    return null;
            }
            followsText = true;
        }

        // At one slot high, a break after a glyph starts the next column.
        // There is no unoccupied slot to skip.
        if (!followsText || glyphCount == 0 || mixedGlyphs is not null &&
            (!mixedGlyphs.Any(glyph => glyph.Sideways) || !mixedGlyphs.Any(glyph => !glyph.Sideways)))
            return null;
        return new(orientation, value, advance, glyphCount, mixedGlyphs);
    }

    private static TableVerticalGlyph? MeasureMixedVerticalGlyph(char character, ResolvedRunTextStyle style, double width,
        double slotWidth, double slotHeight, double sidewaysBaseline, TextAdvanceEstimator estimator)
    {
        if (estimator.ResolveGlyphFont(style.Typeface, style.Bold, style.Italic, character) is not { Font: { UnitsPerEm: > 0 } font } ||
            !font.TryGetGlyphBounds(font.MapCodePoint(character), out var bounds)) return null;

        double scale = style.FontSize / font.UnitsPerEm;
        double left = bounds.XMin * scale, right = bounds.XMax * scale;
        double bottom = bounds.YMin * scale, top = bounds.YMax * scale;
        if (left >= right || bottom >= top) return null;

        bool sideways = char.IsAsciiLetter(character);
        double x = sideways ? slotWidth - sidewaysBaseline : (slotWidth - width) / 2d;
        double baseline = sideways ? 0d : font.Os2.WindowsAscender * scale;
        double inkLeft = x + (sideways ? bottom : left);
        double inkRight = x + (sideways ? top : right);
        double inkTop = sideways ? left : baseline - top;
        double inkBottom = sideways ? right : baseline - bottom;
        const double tolerance = PptxTextMetricRules.CoordinateTolerance;
        if (inkLeft < -tolerance || inkRight > slotWidth + tolerance ||
            inkTop < -tolerance || inkBottom > slotHeight + tolerance) return null;

        // A sideways letter advances by its horizontal metrics. An upright
        // digit uses at least one em along the vertical line.
        double verticalAdvance = sideways ? width : Math.Max(style.FontSize, top - bottom);
        return verticalAdvance > slotHeight + tolerance ? null : new(x, baseline, verticalAdvance, sideways);
    }

    private static PptxTextFrameLayout? TryBuildStackedVerticalLayout(
        PptxTextFlowFrame flowFrame, PptxDocument document, TextAdvanceEstimator advanceEstimator, bool allowWrapping)
    {
        PptxTextFrameModel frame = flowFrame.Model;
        TableVerticalSlots? slots = frame.VerticalSlots;
        if (slots is null && (frame.Orientation is not (PptxTextOrientation.WordArtVertical or PptxTextOrientation.WordArtVerticalRightToLeft) ||
                !UsesOrdinaryTopAnchoredSlideTextFrame(frame, allowTranslationGroup: true)) ||
            flowFrame.Paragraphs.Count == 0 ||
            flowFrame.Paragraphs[0].Runs.Count == 0)
        {
            return null;
        }

        bool paragraphColumns = flowFrame.Paragraphs.Count > 1;
        if (paragraphColumns && frame.BodyProperties.WrapMode != PptxTextWrapMode.None)
            return null;

        var firstParagraph = flowFrame.Paragraphs[0];
        TextInsets insets = frame.Insets;
        double left = OoxUnits.EmuToPoints(frame.Bounds.X) + insets.Left;
        double top = OoxUnits.EmuToPoints(frame.Bounds.Y) + insets.Top;
        double width = OoxUnits.EmuToPoints(frame.Bounds.Width) - insets.Left - insets.Right;
        double height = OoxUnits.EmuToPoints(frame.Bounds.Height) - insets.Top - insets.Bottom;
        var commonStyle = firstParagraph.Runs[0].Style;
        LineSpacing spacing = firstParagraph.Style.LineSpacing;
        // Retain the established geometry for the fitting stack.
        double advance = slots?.Advance ?? ReadLineAdvance(spacing, commonStyle.FontSize);
        bool allowsMixedSizes = slots is null && !paragraphColumns &&
            frame.Orientation == PptxTextOrientation.WordArtVertical &&
            frame.BodyProperties.WrapMode == PptxTextWrapMode.None && !spacing.IsExplicit;
        bool mixedSizes = false;
        int glyphCount = slots?.GlyphCount ?? 0;
        int largestParagraphGlyphCount = 0;
        double sumOfGlyphSizes = 0d;
        double largestFontSize = commonStyle.FontSize;
        if (slots is null)
        {
            foreach (var paragraph in flowFrame.Paragraphs)
            {
                if (!UsesOrdinaryUnindentedParagraph(paragraph.Model) || paragraph.Runs.Count == 0)
                    return null;

                int paragraphGlyphCount = 0;
                foreach (var run in paragraph.Runs)
                {
                    advanceEstimator.CancellationToken.ThrowIfCancellationRequested();
                    var matchingStyle = allowsMixedSizes ? commonStyle with { FontSize = run.Style.FontSize } : commonStyle;
                    if (!TryReadUnscaledVerticalTextSegment(run, matchingStyle, out var segment) ||
                        !segment.Text.All(char.IsAsciiLetterOrDigit))
                    {
                        return null;
                    }
                    paragraphGlyphCount += segment.Text.Length;
                    if (allowsMixedSizes)
                    {
                        mixedSizes |= run.Style.FontSize != commonStyle.FontSize;
                        sumOfGlyphSizes += segment.Text.Length * run.Style.FontSize;
                        largestFontSize = Math.Max(largestFontSize, run.Style.FontSize);
                    }
                }
                glyphCount += paragraphGlyphCount;
                largestParagraphGlyphCount = Math.Max(largestParagraphGlyphCount, paragraphGlyphCount);
            }
        }
        if (!mixedSizes && advance > width)
            return null;

        var baseline = ReadBaselineMetric(commonStyle.FontSize, commonStyle, advanceEstimator, frame.UseOfficeBaselineFloor, spacing);
        int glyphsPerColumn = slots is null ? glyphCount : 1;
        bool wrapsWord = slots is null && !paragraphColumns && !mixedSizes && glyphCount > height / advance;
        if (wrapsWord && (!allowWrapping || frame.BodyProperties.WrapMode != PptxTextWrapMode.Square))
            return null;

        double cellPitchEm = 0d;
        double columnWidth = advance;
        if (mixedSizes || paragraphColumns || wrapsWord)
        {
            if (baseline.UnitsPerEm == 0 || baseline.WindowsAscender <= 0 || baseline.WindowsDescender <= 0)
            {
                return null;
            }

            // Native WordArt columns use square cells sized to seven sixths
            // of the resolved face's Windows font box (T11).
            double fontScale = commonStyle.FontSize / baseline.UnitsPerEm;
            double descender = baseline.WindowsDescender * fontScale;
            advance = (baseline.WindowsAscender * fontScale + descender) * 7d / 6d;
            if (height < advance || left < 0d || top < 0d ||
                left + width > document.SlideWidthPoints || top + height > document.SlideHeightPoints)
            {
                return null;
            }

            baseline = baseline with
            {
                Source = "OS/2 WordArt cell",
                Ratio = (advance - descender) / commonStyle.FontSize
            };

            if (mixedSizes)
            {
                // In one fitting column, glyphs use their own cell pitch and
                // center in the widest participating cell (T11).
                cellPitchEm = advance / commonStyle.FontSize;
                columnWidth = largestFontSize * cellPitchEm;
                if (sumOfGlyphSizes * cellPitchEm > height || columnWidth > width)
                    return null;
            }
            else
            {
                columnWidth = advance;
                glyphsPerColumn = (int)Math.Min(glyphCount, Math.Floor(height / advance));
                if (paragraphColumns && largestParagraphGlyphCount > glyphsPerColumn)
                    return null;

                int columnCount = paragraphColumns ? flowFrame.Paragraphs.Count : 1 + (glyphCount - 1) / glyphsPerColumn;
                if (columnCount < 2 || columnCount * advance > width)
                    return null;
            }
        }

        bool stacksRight = frame.Orientation is PptxTextOrientation.WordArtVertical or PptxTextOrientation.MongolianVertical;
        double firstStackLeft = stacksRight ? left : left + width - columnWidth;
        double stackLeft = firstStackLeft;
        double firstLineTop = document.SlideHeightPoints - top;
        double lineTop = firstLineTop;
        int column = 0;
        int columnGlyphCount = 0;
        int mixedGlyphIndex = 0;
        var paragraphLayouts = new List<PptxTextParagraphLayout>(flowFrame.Paragraphs.Count);
        foreach (var paragraph in flowFrame.Paragraphs)
        {
            if (paragraphLayouts.Count > 0)
                AdvanceColumn();

            var lines = new List<PptxTextLineLayout>(paragraphColumns ? 0 : glyphCount);
            foreach (var run in paragraph.Runs)
            {
                if (slots is not null && run.Source.Kind == PptxTextRunKind.Break) continue;
                var style = run.Style;
                var runBaseline = mixedSizes ? baseline with { FontSize = style.FontSize } : baseline;
                double runAdvance = mixedSizes ? style.FontSize * cellPitchEm : advance;
                foreach (char character in run.Segments[0].Text)
                {
                    advanceEstimator.CancellationToken.ThrowIfCancellationRequested();
                    if (columnGlyphCount == glyphsPerColumn)
                        AdvanceColumn();

                    var glyphRun = new TextRun(character.ToString(), stackLeft, lineTop - runBaseline.Value, runAdvance, height,
                        frame.TextClipX, frame.TextClipY, frame.TextClipWidth, frame.TextClipHeight,
                        style.FontSize, 0d, 0d, style.Color, style.Alpha, style.Highlight, style.Bold, style.Italic,
                        style.Underline, style.Strike, KerningEnabled: false, TextAlignment.Left, style.Typeface,
                        0d, frame.RotationCenterX, frame.RotationCenterY, FlipHorizontal: false, FlipVertical: false,
                        PreventCoalesce: true, style.Outline, StrictClip: false);
                    var glyphSpan = BuildGlyphSpan(glyphRun, advanceEstimator, 0d);
                    double glyphWidth = glyphSpan.NaturalWidth;
                    if (glyphWidth <= 0d || glyphWidth > runAdvance)
                        return null;

                    if (slots?.MixedGlyphs is { } mixedGlyphs)
                    {
                        TableVerticalGlyph glyph = mixedGlyphs[mixedGlyphIndex++];
                        double x = stackLeft + glyph.X, y = lineTop - glyph.Baseline;
                        glyphRun = glyphRun with { X = x, Y = y, Width = glyphWidth, RotationDegrees = glyph.Sideways ? 90d : 0d,
                            RotationCenterX = x, RotationCenterY = y };
                    }
                    else
                    {
                        glyphRun = glyphRun with { X = stackLeft + (columnWidth - glyphWidth) / 2d, Width = glyphWidth };
                    }
                    double endX = glyphRun.X + glyphWidth;
                    double offset = slots?.MixedGlyphs is null ? runBaseline.Value : lineTop - glyphRun.Y;
                    var box = new PptxTextLineBoxLayout(lineTop, glyphRun.Y, runAdvance, offset, style.FontSize, spacing, runBaseline);
                    var span = new PptxTextSpanLayout(run.Source, glyphRun, endX,
                        [new PptxTextAtomLayout(PptxTextAtomKind.Word, glyphRun.Text, glyphRun.X, glyphWidth, Draw: true)],
                        glyphSpan with { LayoutWidth = glyphWidth });
                    lines.Add(new PptxTextLineLayout(box, glyphRun.X, endX, endX, TextAlignment.Left, [span]));
                    lineTop -= runAdvance;
                    columnGlyphCount++;
                }
            }

            paragraphLayouts.Add(new PptxTextParagraphLayout(paragraph.Model, lines));
        }

        var physicalFrame = frame with
        {
            TextX = left, FlowYTop = top, TextWidth = width, TextWrapWidth = width,
            TextHeight = height, TextRotationDegrees = 0d
        };
        return new PptxTextFrameLayout(physicalFrame, paragraphLayouts, false, 0d);

        void AdvanceColumn()
        {
            column++;
            stackLeft = firstStackLeft + (stacksRight ? columnWidth : -columnWidth) * column;
            lineTop = firstLineTop;
            columnGlyphCount = 0;
        }
    }

    private static async ValueTask<PptxTextFrameLayout> BuildTextFrameLayoutAsync(PptxTextFlowFrame flowFrame, PptxDocument document, TextAdvanceEstimator advanceEstimator, bool allowWrapping)
    {
        if (TryBuildStackedVerticalLayout(flowFrame, document, advanceEstimator, allowWrapping) is { } stacked)
            return stacked;

        PptxTextFrameLayout layout = (await BuildTextFrameLayoutAsync(flowFrame, document, advanceEstimator, allowWrapping, PptxTextColumnBreakMode.StrictFit, 0, 0).ConfigureAwait(false));
        var (mode, lineBalanceTarget, lineBalanceStartColumn) = ResolveOverflowColumnBalance(layout);
        if (mode != PptxTextColumnBreakMode.StrictFit)
            layout = await BuildTextFrameLayoutAsync(flowFrame, document, advanceEstimator, allowWrapping, mode, lineBalanceTarget, lineBalanceStartColumn).ConfigureAwait(false);
        return CenterTextBlock(layout, advanceEstimator.CancellationToken);
    }

    private static PptxTextFrameLayout CenterTextBlock(PptxTextFrameLayout layout, CancellationToken cancellationToken)
    {
        PptxTextFrameModel frame = layout.Model;
        if (frame.BodyProperties.AnchorCenter != true || !frame.GroupPreservesTextAxes)
            return layout;

        if ((frame.Orientation != PptxTextOrientation.Horizontal || IsPlaceholder(frame.Shape)) &&
            frame.Shape.Ancestors(PresentationNamespace + "grpSp").Any())
            return layout;

        bool canCenterVerticalText = frame.BodyProperties is
        {
            AnchorCenterSource: PptxTextBodyPropertySource.DirectBodyPr,
            Upright: false,
            RightToLeftColumns: false,
            ClipsTextHorizontally: false,
            VerticalOverflow: PptxTextVerticalOverflow.Overflow
        };
        if (!UsesOrdinaryRectangularTextFlow(frame, allowVertical: canCenterVerticalText))
            return layout;

        // The aligned lines keep their relative positions. Center the enclosing
        // text block against the inset frame, excluding trailing spaces.
        double left = double.PositiveInfinity;
        double right = double.NegativeInfinity;
        foreach (var paragraph in layout.Paragraphs)
        foreach (var line in paragraph.Lines)
        foreach (var span in line.Spans)
        {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (var atom in span.Atoms)
            {
                if (!atom.Draw || atom.Kind != PptxTextAtomKind.Word) continue;
                left = Math.Min(left, atom.X);
                right = Math.Max(right, atom.X + atom.Width);
            }
        }
        if (!(right > left) || right - left > frame.TextWidth) return layout;
        double offset = frame.TextX - left + (frame.TextWidth - (right - left)) / 2d;
        if (Math.Abs(offset) <= PptxTextMetricRules.TextStateTolerance) return layout;

        return layout with
        {
            Paragraphs = layout.Paragraphs.Select(paragraph => paragraph with
            {
                Lines = paragraph.Lines.Select(line => line with
                {
                    StartX = line.StartX + offset,
                    EndX = line.EndX + offset,
                    NaturalEndX = line.NaturalEndX + offset,
                    Spans = line.Spans.Select(span => span with
                    {
                        Run = span.Run with { X = span.Run.X + offset },
                        EndX = span.EndX + offset,
                        Atoms = OffsetAtoms(span.Atoms, offset)
                    }).ToArray()
                }).ToArray()
            }).ToArray()
        };
    }

    // RV03: word glue across run seams. A segment continues the current word
    // when the previous advance ends in a word char and the segment starts
    // with one. Letters, digits, apostrophes and no-break spaces glue; spaces,
    // tabs, punctuation and breaks start new words. Astral code points glue
    // conservatively so surrogate pairs are never split.
    private static bool WordContinuesOntoLine(int? previousCodePoint, string advanceText)
    {
        if (previousCodePoint is not { } previous || advanceText.Length == 0)
        {
            return false;
        }

        return IsWordGlueCodePoint(previous) && StartsWithWordGlue(advanceText);
    }

    private static bool IsWordGlueCodePoint(int codePoint)
    {
        if (codePoint == 0xA0 || codePoint == 0x27 || codePoint == 0x2019 || codePoint > 0xFFFF)
        {
            return true;
        }

        return Rune.IsLetterOrDigit(new Rune(codePoint));
    }

    private static bool StartsWithWordGlue(string advanceText)
    {
        foreach (Rune rune in advanceText.EnumerateRunes())
        {
            int value = rune.Value;
            return value == 0xA0 || value == 0x27 || value == 0x2019 || value > 0xFFFF || Rune.IsLetterOrDigit(rune);
        }
        return false;
    }
    // RV03: backward word scan over emitted line spans. Locates the trailing
    // word start (span index plus char offset within it) for pullback. Only
    // space-led splits proceed: the word must start after spaces, so the head
    // stays drawn with unchanged neighbors while the tail moves whole.
    private static bool TryFindTrailingWordStart(
        IReadOnlyList<PptxTextSpanLayout> spans,
        out int spanIndex,
        out int charOffset)
    {
        spanIndex = -1;
        charOffset = 0;
        bool inWord = false;
        for (int i = 0; i < spans.Count; i++)
        {
            string text = spans[i].Run.Text;
            int offset = 0;
            foreach (Rune rune in text.EnumerateRunes())
            {
                if (IsWordGlueCodePoint(rune.Value))
                {
                    if (!inWord)
                    {
                        spanIndex = i;
                        charOffset = offset;
                    }
                    inWord = true;
                }
                else
                {
                    inWord = false;
                }
                offset += rune.Utf16SequenceLength;
            }
        }
        if (!inWord || spanIndex < 0)
        {
            return false;
        }
        string head = spans[spanIndex].Run.Text[..charOffset];
        foreach (char c in head)
        {
            if (c != (char)32)
            {
                return false;
            }
        }
        return true;
    }
    // RV03: detaches the trailing-word spans from the line for re-emission
    // after the break. A space-only head stays drawn at the old line end
    // (mirroring leading-space emission); tails return without leading spaces
    // for the caller to re-add on the fresh line.
    private static List<PptxTextSpanLayout>? DetachTrailingWordSpans(
        TextLayoutLine line,
        int wordStartSpan,
        int wordLeadingSpaces,
        ref double cursorX,
        ref int? previousAdvanceCodePoint,
        TextAdvanceEstimator advanceEstimator)
    {
        if (wordStartSpan <= 0 || wordStartSpan >= line.Spans.Count)
        {
            return null;
        }
        var tails = line.RemoveTail(wordStartSpan);
        PptxTextSpanLayout first = tails[0];
        TextRun firstRun = first.Run;
        string tailText = firstRun.Text[wordLeadingSpaces..];
        if (wordLeadingSpaces > 0)
        {
            string headText = firstRun.Text[..wordLeadingSpaces];
            int? headPrevious = LastCodePoint(line.Spans[wordStartSpan - 1].Run.Text);
            double headIntrinsic = advanceEstimator.Measure(headText, firstRun.FontSize, firstRun.FontFamily, firstRun.Bold, firstRun.Italic, firstRun.CharacterSpacing, firstRun.KerningEnabled);
            double headBoundary = MeasureFlowSegmentBoundaryAdjustment(advanceEstimator, headText, headPrevious, firstRun.FontSize, new TextAdvanceOptions(firstRun.FontFamily, firstRun.Bold, firstRun.Italic, firstRun.CharacterSpacing, firstRun.KerningEnabled));
            double headWidth = Math.Max(0d, headIntrinsic + headBoundary);
            TextRun headRun = firstRun with { Text = headText, X = line.EndX, Width = headWidth };
            line.Add(first.SourceRun, headRun, line.EndX + headWidth, BuildTextAtoms(headRun, advanceEstimator, PptxTextAtomKind.Space), BuildGlyphSpan(headRun, advanceEstimator, 0d));
            cursorX = line.EndX;
            previousAdvanceCodePoint = LastCodePoint(headText);
        }
        tails[0] = first with { Run = firstRun with { Text = tailText } };
        return tails;
    }

    private static async ValueTask<PptxTextFrameLayout> BuildTextFrameLayoutAsync(PptxTextFlowFrame flowFrame, PptxDocument document, TextAdvanceEstimator advanceEstimator, bool allowWrapping, PptxTextColumnBreakMode columnBreakMode, int lineBalanceTarget, int lineBalanceStartColumn)
    {
        PptxTextFrameModel frame = flowFrame.Model;
        allowWrapping &= TextBodyAllowsWrapping(frame.BodyProperties);
        double cursorLineTop = flowFrame.Box.CursorTop;
        int columnIndex = 0;
        int linesInCurrentColumn = 0;
        double totalColumnSpacing = frame.ColumnSpacing * (frame.ColumnCount - 1);
        double columnWidth = frame.ColumnCount <= 1
            ? frame.TextWidth
            : Math.Max(1d, (frame.TextWidth - totalColumnSpacing) / frame.ColumnCount);
        double columnWrapWidth = frame.ColumnCount <= 1
            ? frame.TextWrapWidth
            : Math.Max(1d, (frame.TextWrapWidth - totalColumnSpacing) / frame.ColumnCount);
        double columnStartX = ColumnStartX(0);
        bool clipsColumnsIndividually = !frame.TableRowIndex.HasValue && (frame.TextClipX != 0d ||
            frame.TextClipWidth < document.SlideWidthPoints - PptxTextMetricRules.CoordinateTolerance);
        bool strictClip = ClipsTextVerticalOverflow(frame.BodyProperties.VerticalOverflow);
        bool cullOutOfFrameLines = frame.BodyProperties.VerticalOverflow == PptxTextVerticalOverflow.Clip;
        bool chunksOrdinaryWrappedWords = allowWrapping && frame.Orientation == PptxTextOrientation.Horizontal &&
            UsesOrdinaryTopAnchoredSlideTextFrame(frame);
        bool clipFullLines = cullOutOfFrameLines && frame.BodyProperties.VerticalAnchor == TextVerticalAnchor.Top &&
            UsesOrdinaryRectangularTextFlow(frame) && frame.Paragraphs.All(UsesOrdinaryLineSpacing);
        bool usesImplicitTableCellClip = frame.TableRowIndex.HasValue &&
            frame.Orientation == PptxTextOrientation.Horizontal && frame.TextRotationDegrees == 0d &&
            frame.BodyProperties.VerticalAnchor == TextVerticalAnchor.Top &&
            !ClipsTextVerticalOverflow(ParseTextVerticalOverflow((string?)frame.TextBody
                .Element(DrawingNamespace + "bodyPr")?.Attribute("vertOverflow")));
        bool hasCulledVisibleTableText = false;
        int autoNumberValue = 1;
        var autoNumberSequences = new Dictionary<int, (string Type, int Start, int Next)>();
        bool hasPlacedParagraph = false;
        bool useParagraphSpacing = frame.BodyProperties.UseParagraphSpacing;
        double leadingParagraphSpacing = 0d;
        double trailingParagraphSpacing = 0d;
        var paragraphLayouts = new List<PptxTextParagraphLayout>();

        foreach (PptxTextFlowParagraph flowParagraph in flowFrame.Paragraphs)
        {
            PptxTextParagraphModel paragraph = flowParagraph.Model;
            var lineLayouts = new List<PptxTextLineLayout>();
            ResolvedParagraphTextStyle paragraphStyle = flowParagraph.Style;
            bool suppressNoWrapDistribution = UsesNoWrapAsciiDistribution(frame, paragraph);
            bool useNumberSequence = !frame.TableRowIndex.HasValue && UsesOfficeAutoNumberSequence(paragraph.Bullet, paragraph.Level);
            bool emptyNumber = useNumberSequence && !paragraph.Runs.Any(run => run.Kind == PptxTextRunKind.Break || run.Text.Length > 0);
            if (emptyNumber)
            {
                ReadBulletText(paragraph.Bullet, paragraph.Level, ref autoNumberValue, autoNumberSequences, useNumberSequence, advanceSequence: false);
            }
            if (!paragraph.HasVisibleContent && paragraph.Bullet.Kind != PptxParagraphBulletKind.AutoNumber)
            {
                autoNumberSequences.Clear();
            }
            if (!paragraph.HasVisibleContent || emptyNumber)
            {
                if (paragraph.HasLayoutContent)
                {
                    double emptyFontSize = paragraph.EndParagraphStyle.FontSize;
                    RecordParagraphSpacing(paragraph.EmptySpacingBefore, paragraph.EmptySpacingAfter);
                    cursorLineTop -= (hasPlacedParagraph || useParagraphSpacing ? paragraph.EmptySpacingBefore : 0d) +
                        ReadParagraphAdvance(paragraphStyle.LineSpacing, emptyFontSize) + paragraph.EmptySpacingAfter;
                    hasPlacedParagraph = true;
                }

                paragraphLayouts.Add(new PptxTextParagraphLayout(paragraph, lineLayouts));
                continue;
            }

            if (paragraph.Bullet.Kind != PptxParagraphBulletKind.AutoNumber)
            {
                autoNumberValue = 1;
                autoNumberSequences.Clear();
            }

            string? bulletText = ReadBulletText(paragraph.Bullet, paragraph.Level, ref autoNumberValue, autoNumberSequences, useNumberSequence, advanceSequence: true);
            bool bulletPending = bulletText is not null;
            bool canChunkWrappedWord = chunksOrdinaryWrappedWords && bulletText is null &&
                paragraphStyle.Alignment == TextAlignment.Left && paragraphStyle.Indent == default &&
                !OoxBoolean.IsTrue((string?)paragraph.Properties?.Attribute("latinLnBrk"));
            double effectiveTextWidth = frame.Orientation == PptxTextOrientation.Horizontal
                ? Math.Max(1d, columnWrapWidth - paragraphStyle.Indent.MarginRight)
                : columnWrapWidth;
            bool useCharacterBulletFirstLine = bulletText is not null && paragraph.Bullet.Kind == PptxParagraphBulletKind.Character &&
                paragraphStyle.Indent.Hanging >= 0d && paragraphStyle.Alignment == TextAlignment.Left &&
                UsesOrdinaryRectangularTextFlow(frame) && frame.GroupPreservesTextAxes;
            // The positive first-line indent belongs to the text after a fixed
            // character, while the marker and later lines use the paragraph margin.
            double bulletInset = PptxTextMetricRules.ClampNonNegative(paragraphStyle.Indent.MarginLeft +
                (useCharacterBulletFirstLine ? 0d : paragraphStyle.Indent.Hanging));
            double paragraphInset = bulletText is null ? bulletInset : PptxTextMetricRules.ClampNonNegative(paragraphStyle.Indent.MarginLeft);
            RecordParagraphSpacing(paragraphStyle.SpacingBefore, paragraphStyle.SpacingAfter);
            if (hasPlacedParagraph || useParagraphSpacing)
            {
                cursorLineTop -= paragraphStyle.SpacingBefore;
            }
            if (hasPlacedParagraph)
            {
                double nextLineAdvance = ReadLineAdvance(paragraphStyle.LineSpacing, paragraphStyle.FontSize);
                MoveColumn(nextLineAdvance, linePlaced: false);
            }
            double bulletX = columnStartX + bulletInset;
            double paragraphTextX = columnStartX + paragraphInset;
            (double columnClipX, double columnClipWidth) = ReadColumnClip();

            bool afterManualLineBreak = false;
            bool afterLeadingManualLineBreak = false;
            bool shapeAutoFit = HasShapeAutoFit(frame.BodyProperties);
            bool useExplicitMultipleBaselineOffset = ShouldUseExplicitMultipleBaselineOffset(frame, paragraphStyle.LineSpacing);
            PptxTextRunModel? firstRun = paragraph.Runs.FirstOrDefault(run => run.Kind != PptxTextRunKind.Break);
            bool startsWithManualBreak = paragraph.Runs.FirstOrDefault()?.Kind == PptxTextRunKind.Break;
            double cursorY = cursorLineTop - ReadBaseline(firstRun?.Style.NominalFontSize ?? paragraph.FirstLineFallbackFontSize,
                firstRun?.Style, startsWithManualBreak || paragraph.HasManualLineBreak);
            double firstLineIndent = useCharacterBulletFirstLine ? paragraphStyle.Indent.Hanging : 0d;
            double cursorX = paragraphTextX + firstLineIndent;
            double maxFontSize = 0d;
            var line = new TextLayoutLine(paragraphTextX);
            int? previousAdvanceCodePoint = null;
            (PptxTextRunModel Source, ResolvedRunTextStyle Style, double FontSize)? pendingSoftHyphen = null;
            double pendingVisibleLeadingAdjustment = 0d;
            int trailingStartSpan = 0;
            bool trailingHasNoBreakSpace = false;
            int remainingDrawableSegments = CountDrawableTextSegments(flowParagraph);
            bool useNumberingWordWrap = false;
            for (int runIndex = 0; runIndex < flowParagraph.Runs.Count; runIndex++)
            {
                PptxTextFlowRun flowRun = flowParagraph.Runs[runIndex];
                PptxTextRunModel modelRun = flowRun.Source;
                if (modelRun.Kind == PptxTextRunKind.Break)
                {
                    CommitManualBreak(flowRun.Style.FontSize);
                    continue;
                }

                ResolvedRunTextStyle runStyle = flowRun.Style;
                ResumeAfterManualBreak(runStyle);

                if (bulletPending && bulletText is not null)
                {
                    BulletStyle bulletStyle = ReadBulletStyle(paragraph.Bullet, runStyle.FontSize, runStyle.Color, runStyle.Typeface);
                    if (!useNumberSequence)
                    {
                        maxFontSize = Math.Max(maxFontSize, bulletStyle.FontSize);
                    }
                    double bulletWidth = PptxTextMetricRules.MinimumWidth(effectiveTextWidth - (bulletX - columnStartX));
                    bool useNumberingLabelLayout = useNumberSequence &&
                        paragraphStyle.Indent.Hanging <= PptxTextMetricRules.CoordinateTolerance &&
                        paragraphStyle.Alignment == TextAlignment.Left &&
                        paragraphStyle.TabStops.Count == 0 &&
                        frame.Orientation == PptxTextOrientation.Horizontal &&
                        Math.Abs(frame.TypographyRotationDegrees) <= PptxTextMetricRules.CoordinateTolerance &&
                        frame.ColumnCount == 1 && !frame.TableRowIndex.HasValue &&
                        frame.BodyProperties.AutofitMode != PptxTextAutofitMode.Normal;
                    if (useNumberingLabelLayout)
                        await advanceEstimator.PrepareAsync(runStyle.Typeface, runStyle.Bold, runStyle.Italic, bulletText).ConfigureAwait(false);
                    double numberingEndX = useNumberingLabelLayout
                        ? bulletX + advanceEstimator.Measure(bulletText, bulletStyle.FontSize, runStyle.Typeface, runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, false) + runStyle.CharacterSpacing
                        : 0d;
                    useNumberingLabelLayout &= numberingEndX <= columnStartX + effectiveTextWidth;
                    if (useNumberingLabelLayout &&
                        (paragraph.Bullet.SizeKind != PptxParagraphBulletSizeKind.Text || paragraph.Bullet.FontTypeface is not null))
                    {
                        // Keep narrow override frames on their existing fallback
                        // when the first body fragment cannot fit after the label.
                        PptxTextFlowSegment firstBodyFragment = flowRun.Segments.FirstOrDefault(segment =>
                            segment.Draw && !string.IsNullOrWhiteSpace(segment.AdvanceText));
                        double fragmentWidth = advanceEstimator.Measure(firstBodyFragment.AdvanceText ?? string.Empty,
                            runStyle.FontSize * firstBodyFragment.FontScale, runStyle.Typeface,
                            runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, runStyle.KerningEnabled);
                        useNumberingLabelLayout &= numberingEndX + fragmentWidth <= columnStartX + effectiveTextWidth;
                    }
                    if (useNumberingLabelLayout)
                    {
                        // Office automatic numbering follows the body face even
                        // when a bullet font is authored. The label keeps its size.
                        bulletStyle = bulletStyle with { Typeface = runStyle.Typeface };
                    }
                    useNumberingWordWrap = useNumberingLabelLayout && allowWrapping && HasNoAutoFit(frame.BodyProperties) &&
                        paragraph.Runs.All(run => run.Kind == PptxTextRunKind.Text &&
                            run.Text.All(character => character is >= ' ' and <= '~'));
                    if (useNumberingWordWrap)
                    {
                        // Strict word fitting must not introduce an empty body
                        // line when the first word already exceeds the frame.
                        PptxTextFlowSegment firstBodyFragment = flowRun.Segments.FirstOrDefault(segment =>
                            segment.Draw && !string.IsNullOrWhiteSpace(segment.AdvanceText));
                        double fragmentWidth = advanceEstimator.Measure(firstBodyFragment.AdvanceText ?? string.Empty,
                            runStyle.FontSize * firstBodyFragment.FontScale, runStyle.Typeface,
                            runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, runStyle.KerningEnabled);
                        useNumberingWordWrap &= Math.Max(cursorX, numberingEndX) + fragmentWidth <= columnStartX + effectiveTextWidth;
                    }
                    // The authored bullet face can be overridden by numbering
                    // placement. Acquire only after that existing choice is final.
                    await advanceEstimator.PrepareAsync(bulletStyle.Typeface, runStyle.Bold, runStyle.Italic, bulletText).ConfigureAwait(false);
                    double bulletEndX = useNumberingLabelLayout ? numberingEndX : bulletX + advanceEstimator.Measure(bulletText, bulletStyle.FontSize, bulletStyle.Typeface, runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, true);
                    TextRun bulletRun = new(bulletText, bulletX, cursorY, bulletWidth, frame.TextHeight, columnClipX, frame.TextClipY, columnClipWidth, frame.TextClipHeight, bulletStyle.FontSize, runStyle.CharacterSpacing, 0d, bulletStyle.Color, bulletStyle.Alpha, null, runStyle.Bold, runStyle.Italic, runStyle.Underline, runStyle.Strike, useNumberingLabelLayout ? false : runStyle.KerningEnabled, paragraphStyle.Alignment, bulletStyle.Typeface, frame.TextRotationDegrees, frame.RotationCenterX, frame.RotationCenterY, FlipHorizontal: false, FlipVertical: false, PreventCoalesce: false, Outline: null, StrictClip: strictClip);
                    var bulletGlyphs = BuildGlyphSpan(bulletRun, advanceEstimator, 0d);
                    if (usesImplicitTableCellClip && frame.TableTop is double tableTop && bulletRun.Alpha > 0d)
                        bulletRun = IncludeTableMarkerTopInk(bulletRun, bulletGlyphs, Math.Min(document.SlideHeightPoints, tableTop), advanceEstimator);
                    line.Add(modelRun, bulletRun, bulletEndX, BuildTextAtoms(bulletRun, advanceEstimator, PptxTextAtomKind.Word), bulletGlyphs);
                    if (useNumberingLabelLayout || useCharacterBulletFirstLine)
                    {
                        // Keep the continuation indent. The first body fragment
                        // starts at or after the marker's measured end.
                        cursorX = Math.Max(cursorX, bulletEndX);
                    }
                    bulletPending = false;
                    EndWrapTail();
                }

                for (int segmentIndex = 0; segmentIndex < flowRun.Segments.Count; segmentIndex++)
                {
                    PptxTextFlowSegment flowSegment = flowRun.Segments[segmentIndex];
                    if (flowSegment.Kind == PptxTextFlowSegmentKind.SoftHyphen)
                    {
                        if (allowWrapping && frame.Orientation == PptxTextOrientation.Horizontal && line.Spans.Count > 0)
                            pendingSoftHyphen = (modelRun, runStyle, runStyle.FontSize * flowSegment.FontScale);
                        continue;
                    }

                    var softHyphen = pendingSoftHyphen;
                    pendingSoftHyphen = null;
                    if (flowSegment.Kind == PptxTextFlowSegmentKind.Break)
                    {
                        CommitManualBreak(runStyle.FontSize);
                        continue;
                    }

                    ResumeAfterManualBreak(runStyle);

                    if (flowSegment.Kind == PptxTextFlowSegmentKind.Tab)
                    {
                        double lineEnd = columnStartX + effectiveTextWidth;
                        if (ResolveTabFieldStop(cursorX, paragraphTextX, lineEnd, allowWrapping,
                            paragraphStyle, flowParagraph.Runs, runIndex, segmentIndex, advanceEstimator) is not { } stop)
                            continue;
                        double tabSpaceWidth = advanceEstimator.Measure(" ", runStyle.FontSize, runStyle.Typeface, runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, runStyle.KerningEnabled);
                        if (allowWrapping && frame.TableRowIndex.HasValue && frame.Orientation == PptxTextOrientation.Horizontal &&
                            TabNeedsOwnLine(stop, tabSpaceWidth, cursorX, paragraphTextX, lineEnd))
                        {
                            double lineFontSize = ResolveLineFontSize(maxFontSize, paragraphStyle.FontSize);
                            CommitParagraphLine(lineFontSize, columnStartX, effectiveTextWidth, justify: false, distribute: false);
                            AdvanceTextLine(ReadLineAdvance(paragraphStyle.LineSpacing, lineFontSize));
                            cursorY = cursorLineTop - ReadBaseline(runStyle.NominalFontSize, runStyle);
                            cursorX = paragraphTextX;
                            line.Reset(cursorX);
                            maxFontSize = 0d;
                            if (ResolveNextTab(cursorX, paragraphTextX, paragraphStyle) is not { } firstStop) continue;
                            stop = firstStop;
                        }

                        TextRun tabRun = CreateFragmentRun(" ", cursorX, tabSpaceWidth, runStyle.FontSize, runStyle, preventCoalesce: true);
                        line.Add(modelRun, tabRun, cursorX + tabSpaceWidth, BuildTextAtoms(tabRun, advanceEstimator, PptxTextAtomKind.Tab), BuildGlyphSpan(tabRun, advanceEstimator, 0d));
                        cursorX = stop.Position;
                        line.AdvanceTo(cursorX);
                        previousAdvanceCodePoint = null;
                        pendingVisibleLeadingAdjustment = 0d;
                        EndWrapTail();
                        continue;
                    }

                    double fragmentFontSize = runStyle.FontSize * flowSegment.FontScale;
                    string currentSegment = flowSegment.Text;
                    string currentAdvanceText = flowSegment.AdvanceText;
                    bool isNoBreakHiddenAdvance = flowSegment.Kind == PptxTextFlowSegmentKind.NoBreakHiddenAdvance;
                    if (currentAdvanceText.StartsWith(' ') || (previousAdvanceCodePoint == '-' && !isNoBreakHiddenAdvance))
                    {
                        EndWrapTail();
                    }
                    bool isDrawableTextSegment = flowSegment.Draw && currentAdvanceText.TrimStart().Length > 0;
                    bool isFinalShortWordSegment = isDrawableTextSegment &&
                        remainingDrawableSegments == 1 &&
                        lineLayouts.Count == 0 &&
                        IsShortWordSegment(currentAdvanceText);
                    var (segmentIntrinsicWidth, segmentBoundaryAdjustment) = MeasureFlowText(advanceEstimator, currentAdvanceText, previousAdvanceCodePoint, fragmentFontSize, runStyle);
                    double segmentWidth = Math.Max(0d, segmentIntrinsicWidth + segmentBoundaryAdjustment);
                    double wrapFitWidth = segmentWidth;
                    if (flowFrame.WrapAtVisibleEnd && isDrawableTextSegment && currentAdvanceText.EndsWith(' '))
                    {
                        // A final break space stays with the draw record but does not
                        // consume wrap capacity. Its advance still separates words
                        // if another word fits on this line.
                        var (visibleWidth, boundary) = MeasureFlowText(advanceEstimator, currentAdvanceText.TrimEnd(' '),
                            previousAdvanceCodePoint, fragmentFontSize, runStyle);
                        wrapFitWidth = Math.Max(0d, visibleWidth + boundary);
                    }
                    bool splitOverwideFirstSegment = allowWrapping && line.Spans.Count == 0 &&
                        IsOverwideDrawableTextSegment(flowSegment, wrapFitWidth, effectiveTextWidth);
                    if ((frame.Orientation != PptxTextOrientation.Horizontal &&
                            flowSegment.Kind == PptxTextFlowSegmentKind.Text &&
                            flowSegment.Draw &&
                            currentSegment == currentAdvanceText &&
                            currentSegment.Length > 1 &&
                            wrapFitWidth > frame.TextWidth) ||
                        splitOverwideFirstSegment)
                    {
                        AppendOverwideTextChunks();
                        continue;
                    }

                    bool usesCenteredShapeAutoFit = shapeAutoFit &&
                        paragraphStyle.Alignment == TextAlignment.Center;
                    double wrapTolerance = usesCenteredShapeAutoFit
                        ? PptxTextMetricRules.CoordinateTolerance
                        : IsCenteredTableCellText(frame, paragraphStyle)
                        ? PptxTextMetricRules.CenteredTableCellWrapTolerance(fragmentFontSize, effectiveTextWidth)
                        : useNumberingWordWrap
                        ? PptxTextMetricRules.CoordinateTolerance
                        : bulletText is not null
                        ? PptxTextMetricRules.BulletWrapFitTolerance(fragmentFontSize)
                        : shapeAutoFit
                        ? PptxTextMetricRules.ShapeAutoFitWrapTolerance(fragmentFontSize, effectiveTextWidth)
                        : PptxTextMetricRules.CoordinateTolerance;
                    if (isFinalShortWordSegment && shapeAutoFit && !usesCenteredShapeAutoFit)
                    {
                        wrapTolerance = PptxTextMetricRules.FinalWordWrapTolerance(fragmentFontSize, effectiveTextWidth);
                    }

                    // Check a no-break space with the following fragment so a
                    // fitting phrase can move together.
                    bool overflowsLine = allowWrapping && !isNoBreakHiddenAdvance &&
                        cursorX > paragraphTextX &&
                        cursorX + wrapFitWidth > columnStartX + effectiveTextWidth + wrapTolerance;
                    if (overflowsLine)
                    {
                        bool startsOrdinaryWord = !trailingHasNoBreakSpace && softHyphen is null &&
                            (currentAdvanceText.StartsWith(' ') || previousAdvanceCodePoint == ' ');
                        List<PptxTextSpanLayout>? movedNoBreakSpans = null;
                        double movedNoBreakAdvance = 0d;
                        if (isDrawableTextSegment && trailingHasNoBreakSpace &&
                            trailingStartSpan > 0 && trailingStartSpan < line.Spans.Count)
                        {
                            movedNoBreakAdvance = cursorX - line.Spans[trailingStartSpan].Run.X;
                            double continuationWidth = columnStartX + effectiveTextWidth - paragraphTextX;
                            if (movedNoBreakAdvance + segmentWidth <= continuationWidth + wrapTolerance)
                            {
                                movedNoBreakSpans = line.RemoveTail(trailingStartSpan);
                                cursorX = line.EndX;
                            }
                        }

                        if (flowSegment.Draw)
                        {
                            int leadingSpaceCount = CountLeadingSpaces(currentSegment);
                            if (leadingSpaceCount > 0)
                            {
                                string lineEndSpaces = currentSegment[..leadingSpaceCount];
                                double lineEndSpaceWidth = advanceEstimator.Measure(lineEndSpaces, fragmentFontSize, runStyle.Typeface, runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, runStyle.KerningEnabled);
                                TextRun spaceRun = new(lineEndSpaces, cursorX, cursorY, PptxTextMetricRules.MinimumWidth(lineEndSpaceWidth), frame.TextHeight, columnClipX, frame.TextClipY, columnClipWidth, frame.TextClipHeight, fragmentFontSize, runStyle.CharacterSpacing, runStyle.BaselineOffset, runStyle.Color, runStyle.Alpha, runStyle.Highlight, runStyle.Bold, runStyle.Italic, runStyle.Underline, runStyle.Strike, runStyle.KerningEnabled, paragraphStyle.Alignment, runStyle.Typeface, frame.TextRotationDegrees, frame.RotationCenterX, frame.RotationCenterY, FlipHorizontal: false, FlipVertical: false, PreventCoalesce: false, Outline: runStyle.Outline, StrictClip: strictClip);
                                line.Add(modelRun, spaceRun, cursorX + lineEndSpaceWidth, BuildTextAtoms(spaceRun, advanceEstimator, PptxTextAtomKind.Space), BuildGlyphSpan(spaceRun, advanceEstimator, 0d));
                                cursorX += lineEndSpaceWidth;
                                line.AdvanceTo(cursorX);
                            }
                        }

                        // RV03: words split across runs break at word boundaries, not run
                        // seams. When the overflowing segment continues a word begun on this
                        // line and the whole word fits the line, detach the word tail so the
                        // standard break below emits without it; re-added after the break.
                        List<PptxTextSpanLayout>? pulledWordSpans = null;
                        // The no-break phrase owns the trailing spans, even when
                        // it is too wide to fit on the next line.
                        if (!trailingHasNoBreakSpace && flowSegment.Draw &&
                            currentAdvanceText.Length != 0 &&
                            WordContinuesOntoLine(previousAdvanceCodePoint, currentAdvanceText) &&
                            TryFindTrailingWordStart(line.Spans, out int wordStartSpan, out int wordLeadingSpaces) &&
                            wordStartSpan > 0 &&
                            cursorX - line.Spans[wordStartSpan].Run.X + segmentWidth <= effectiveTextWidth + wrapTolerance)
                        {
                            pulledWordSpans = DetachTrailingWordSpans(line, wordStartSpan, wordLeadingSpaces, ref cursorX, ref previousAdvanceCodePoint, advanceEstimator);
                        }

                        if (softHyphen is { } hyphen && pulledWordSpans is null && movedNoBreakSpans is null &&
                            flowSegment.Kind == PptxTextFlowSegmentKind.Text &&
                            WordContinuesOntoLine(previousAdvanceCodePoint, currentAdvanceText))
                        {
                            const string hyphenText = "-";
                            await advanceEstimator.PrepareAsync(hyphen.Style.Typeface, hyphen.Style.Bold, hyphen.Style.Italic, hyphenText).ConfigureAwait(false);
                            var (width, adjustment) = MeasureFlowText(advanceEstimator, hyphenText, previousAdvanceCodePoint, hyphen.FontSize, hyphen.Style);
                            double endX = cursorX + Math.Max(0d, width + adjustment);
                            if (endX <= columnStartX + effectiveTextWidth + PptxTextMetricRules.CoordinateTolerance)
                            {
                                TextRun hyphenRun = CreateFragmentRun(hyphenText, cursorX + adjustment, width,
                                    hyphen.FontSize, hyphen.Style, preventCoalesce: false);
                                line.Add(hyphen.Source, hyphenRun, endX, BuildTextAtoms(hyphenRun, advanceEstimator, null),
                                    BuildGlyphSpan(hyphenRun, advanceEstimator, pendingVisibleLeadingAdjustment + adjustment));
                                maxFontSize = Math.Max(maxFontSize, hyphen.FontSize);
                            }
                        }

                        double lineFontSize = ResolveLineFontSize(maxFontSize, paragraphStyle.FontSize);
                        CommitParagraphLine(lineFontSize, columnStartX, effectiveTextWidth,
                            justify: IsWordJustifiedAlignment(paragraphStyle.Alignment),
                            distribute: paragraphStyle.Alignment == TextAlignment.Distributed);
                        double lineAdvance = ReadLineAdvance(paragraphStyle.LineSpacing, lineFontSize);
                        AdvanceTextLine(lineAdvance);
                        cursorY = cursorLineTop - ReadBaseline(fragmentFontSize, runStyle);
                        cursorX = paragraphTextX;
                        line.Reset(paragraphTextX);
                        maxFontSize = 0d;
                        int? movedPreviousCodePoint = previousAdvanceCodePoint;
                        double movedLeadingAdjustment = pendingVisibleLeadingAdjustment;
                        previousAdvanceCodePoint = null;
                        pendingVisibleLeadingAdjustment = 0d;
                        EndWrapTail();
                        if (movedNoBreakSpans is not null)
                        {
                            // Translate the measured spans and the gaps between
                            // them, including advances owned by other source runs.
                            double shiftX = cursorX - movedNoBreakSpans[0].Run.X;
                            for (int index = 0; index < movedNoBreakSpans.Count; index++)
                            {
                                PptxTextSpanLayout span = movedNoBreakSpans[index];
                                TextRun movedRun = span.Run with { X = span.Run.X + shiftX, Y = cursorY, ClipX = columnClipX, ClipWidth = columnClipWidth };
                                var atoms = span.Atoms.Select(atom => atom with { X = atom.X + shiftX }).ToArray();
                                var glyphs = index == 0 ? span.GlyphSpan with { LeadingAdjustment = 0d } : span.GlyphSpan;
                                line.Add(span.SourceRun, movedRun, span.EndX + shiftX, atoms, glyphs);
                                maxFontSize = Math.Max(maxFontSize, movedRun.FontSize);
                            }

                            cursorX += movedNoBreakAdvance;
                            line.AdvanceTo(cursorX);
                            previousAdvanceCodePoint = movedPreviousCodePoint;
                            pendingVisibleLeadingAdjustment = movedLeadingAdjustment;
                            trailingHasNoBreakSpace = true;
                        }

                        if (pulledWordSpans is not null)
                        {
                            foreach (PptxTextSpanLayout wordSpan in pulledWordSpans)
                            {
                                TextRun wordRun = wordSpan.Run;
                                double wordBoundary = MeasureFlowSegmentBoundaryAdjustment(advanceEstimator, wordRun.Text, previousAdvanceCodePoint, wordRun.FontSize, new TextAdvanceOptions(wordRun.FontFamily, wordRun.Bold, wordRun.Italic, wordRun.CharacterSpacing, wordRun.KerningEnabled));
                                double wordIntrinsic = advanceEstimator.Measure(wordRun.Text, wordRun.FontSize, wordRun.FontFamily, wordRun.Bold, wordRun.Italic, wordRun.CharacterSpacing, wordRun.KerningEnabled);
                                double wordWidth = Math.Max(0d, wordIntrinsic + wordBoundary);
                                double wordLeading = pendingVisibleLeadingAdjustment + wordBoundary;
                                TextRun placedRun = wordRun with { X = cursorX + wordBoundary, Y = cursorY, Width = wordWidth, ClipX = columnClipX, ClipWidth = columnClipWidth };
                                double wordEndX = cursorX + wordWidth;
                                line.Add(wordSpan.SourceRun, placedRun, wordEndX, BuildTextAtoms(placedRun, advanceEstimator, null), BuildGlyphSpan(placedRun, advanceEstimator, wordLeading));
                                maxFontSize = Math.Max(maxFontSize, placedRun.FontSize);
                                cursorX = wordEndX;
                                line.AdvanceTo(cursorX);
                                pendingVisibleLeadingAdjustment = 0d;
                                previousAdvanceCodePoint = LastCodePoint(wordRun.Text);
                            }
                        }

                        currentSegment = currentSegment.TrimStart();
                        currentAdvanceText = currentAdvanceText.TrimStart();
                        (segmentIntrinsicWidth, segmentBoundaryAdjustment) = MeasureFlowText(advanceEstimator, currentAdvanceText, previousAdvanceCodePoint, fragmentFontSize, runStyle);
                        segmentWidth = Math.Max(0d, segmentIntrinsicWidth + segmentBoundaryAdjustment);
                        // A word moved by the normal break now owns an empty line.
                        // Use the same chunking rule as a word that started there.
                        if (canChunkWrappedWord && startsOrdinaryWord && line.Spans.Count == 0 &&
                            !currentSegment.Any(char.IsWhiteSpace) &&
                            IsOverwideDrawableTextSegment(flowSegment with { Text = currentSegment, AdvanceText = currentAdvanceText },
                                segmentWidth, effectiveTextWidth))
                        {
                            AppendOverwideTextChunks();
                            continue;
                        }
                    }

                    if (currentAdvanceText.Length == 0)
                    {
                        continue;
                    }

                    if (flowSegment.Draw && currentSegment.Length != 0)
                    {
                        maxFontSize = Math.Max(maxFontSize, fragmentFontSize);
                        double textRunX = cursorX + segmentBoundaryAdjustment;
                        TextRun textRun = CreateFragmentRun(currentSegment, textRunX, segmentIntrinsicWidth,
                            fragmentFontSize, runStyle, flowSegment.PreventCoalesce);
                        double leadingAdjustment = pendingVisibleLeadingAdjustment + segmentBoundaryAdjustment;
                        line.Add(modelRun, textRun, cursorX + segmentWidth, BuildTextAtoms(textRun, advanceEstimator, null), BuildGlyphSpan(textRun, advanceEstimator, leadingAdjustment));
                        pendingVisibleLeadingAdjustment = 0d;
                    }
                    else
                    {
                        pendingVisibleLeadingAdjustment += segmentBoundaryAdjustment;
                    }

                    cursorX += segmentWidth;
                    line.AdvanceTo(cursorX);
                    previousAdvanceCodePoint = LastCodePoint(currentAdvanceText);
                    if (isNoBreakHiddenAdvance && trailingStartSpan < line.Spans.Count)
                    {
                        trailingHasNoBreakSpace = true;
                    }
                    if (currentAdvanceText.EndsWith(' '))
                    {
                        EndWrapTail();
                    }
                    if (isDrawableTextSegment)
                    {
                        remainingDrawableSegments--;
                    }

                    void AppendOverwideTextChunks()
                    {
                        // Office starts every vertical chunk run on a fresh pitch row instead
                        // of gluing it after the previous segment on one line. This mirrors the
                        // manual-break path (no leading-space shuffling: observed vertical chunk
                        // runs carry trailing spaces, never leading ones).
                        if (frame.Orientation == PptxTextOrientation.Vertical && line.Spans.Count > 0)
                        {
                            double freshLineFontSize = ResolveLineFontSize(maxFontSize, paragraphStyle.FontSize);
                            CommitParagraphLine(freshLineFontSize, columnStartX, effectiveTextWidth, justify: false,
                                distribute: paragraphStyle.Alignment == TextAlignment.Distributed);
                            double freshLineAdvance = ReadLineAdvance(paragraphStyle.LineSpacing, freshLineFontSize);
                            AdvanceTextLine(freshLineAdvance);
                            cursorY = cursorLineTop - ReadBaseline(fragmentFontSize, runStyle);
                            cursorX = paragraphTextX;
                            line.Reset(paragraphTextX);
                            maxFontSize = 0d;
                            previousAdvanceCodePoint = null;
                            pendingVisibleLeadingAdjustment = 0d;
                            EndWrapTail();
                        }

                        double chunkMaxWidth = frame.Orientation == PptxTextOrientation.Horizontal
                            ? effectiveTextWidth
                            : frame.TextWidth;
                        // Vertical and qualified two/three-column chunks split at the column edge.
                        // A font-sized allowance changes the character boundary of unbroken
                        // column text and displaces its following lines.
                        double chunkFitTolerance = frame.Orientation == PptxTextOrientation.Vertical ||
                            (frame.Orientation == PptxTextOrientation.Horizontal && frame.ColumnCount is 2 or 3)
                            ? PptxTextMetricRules.CoordinateTolerance
                            : PptxTextMetricRules.WrapFitTolerance(fragmentFontSize);
                        // Office glues trailing spaces to the final vertical chunk ('al ')
                        // instead of stranding them on their own pitch step.
                        string chunkSourceText = currentSegment;
                        string chunkTrailingSpaces = string.Empty;
                        if (frame.Orientation == PptxTextOrientation.Vertical)
                        {
                            int chunkContentEnd = chunkSourceText.Length;
                            while (chunkContentEnd > 0 && chunkSourceText[chunkContentEnd - 1] == ' ')
                            {
                                chunkContentEnd--;
                            }

                            if (chunkContentEnd > 0 && chunkContentEnd < chunkSourceText.Length)
                            {
                                chunkTrailingSpaces = chunkSourceText[chunkContentEnd..];
                                chunkSourceText = chunkSourceText[..chunkContentEnd];
                            }
                        }

                        string[] chunks = SplitTextIntoFittingChunks(chunkSourceText, chunkMaxWidth + chunkFitTolerance, fragmentFontSize, runStyle, advanceEstimator);
                        if (chunkTrailingSpaces.Length != 0 && chunks.Length != 0)
                        {
                            chunks[^1] += chunkTrailingSpaces;
                        }
                        for (int chunkIndex = 0; chunkIndex < chunks.Length; chunkIndex++)
                        {
                            string chunk = chunks[chunkIndex];
                            double chunkWidth = advanceEstimator.Measure(chunk, fragmentFontSize, runStyle.Typeface, runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, runStyle.KerningEnabled);
                            double chunkBoundaryAdjustment = chunkIndex == 0
                                ? MeasureFlowSegmentBoundaryAdjustment(advanceEstimator, chunk, previousAdvanceCodePoint, fragmentFontSize, new TextAdvanceOptions(runStyle.Typeface, runStyle.Bold, runStyle.Italic, runStyle.CharacterSpacing, runStyle.KerningEnabled))
                                : 0d;
                            double chunkTotalWidth = Math.Max(0d, chunkWidth + chunkBoundaryAdjustment);
                            maxFontSize = Math.Max(maxFontSize, fragmentFontSize);
                            double chunkX = cursorX + chunkBoundaryAdjustment;
                            double chunkClipX = frame.Orientation == PptxTextOrientation.Horizontal ? columnClipX : frame.TextClipX;
                            double chunkClipWidth = frame.Orientation == PptxTextOrientation.Horizontal ? columnClipWidth : frame.TextClipWidth;
                            TextRun textRun = new(chunk, chunkX, cursorY, PptxTextMetricRules.MinimumWidth(chunkWidth), frame.TextHeight, chunkClipX, frame.TextClipY, chunkClipWidth, frame.TextClipHeight, fragmentFontSize, runStyle.CharacterSpacing, runStyle.BaselineOffset, runStyle.Color, runStyle.Alpha, runStyle.Highlight, runStyle.Bold, runStyle.Italic, runStyle.Underline, runStyle.Strike, runStyle.KerningEnabled, paragraphStyle.Alignment, runStyle.Typeface, frame.TextRotationDegrees, frame.RotationCenterX, frame.RotationCenterY, FlipHorizontal: false, FlipVertical: false, flowSegment.PreventCoalesce, Outline: runStyle.Outline, StrictClip: strictClip);
                            double chunkLeadingAdjustment = pendingVisibleLeadingAdjustment + chunkBoundaryAdjustment;
                            EndWrapTail();
                            line.Add(modelRun, textRun, cursorX + chunkTotalWidth, BuildTextAtoms(textRun, advanceEstimator, null), BuildGlyphSpan(textRun, advanceEstimator, chunkLeadingAdjustment));
                            pendingVisibleLeadingAdjustment = 0d;
                            cursorX += chunkTotalWidth;
                            line.AdvanceTo(cursorX);
                            if (chunkIndex < chunks.Length - 1)
                            {
                                double lineFontSize = ResolveLineFontSize(maxFontSize, paragraphStyle.FontSize);
                                double lineTextX = frame.Orientation == PptxTextOrientation.Horizontal ? columnStartX : frame.TextX;
                                double lineTextWidth = frame.Orientation == PptxTextOrientation.Horizontal ? effectiveTextWidth : frame.TextWidth;
                                CommitParagraphLine(lineFontSize, lineTextX, lineTextWidth, justify: false,
                                    distribute: paragraphStyle.Alignment == TextAlignment.Distributed);
                                double lineAdvance = ReadLineAdvance(paragraphStyle.LineSpacing, lineFontSize);
                                AdvanceTextLine(lineAdvance);
                                cursorY = cursorLineTop - ReadBaseline(fragmentFontSize, runStyle);
                                cursorX = paragraphTextX;
                                line.Reset(paragraphTextX);
                                maxFontSize = 0d;
                                previousAdvanceCodePoint = null;
                                pendingVisibleLeadingAdjustment = 0d;
                            }
                        }

                        previousAdvanceCodePoint = LastCodePoint(currentAdvanceText);
                        if (currentAdvanceText.EndsWith(' '))
                        {
                            EndWrapTail();
                        }
                        if (isDrawableTextSegment)
                        {
                            remainingDrawableSegments--;
                        }
                    }
                }
            }

            double paragraphLineFontSize = ResolveLineFontSize(maxFontSize, paragraphStyle.FontSize);
            if (afterManualLineBreak && line.Spans.Count == 0)
            {
                paragraphLineFontSize = paragraph.EndParagraphProperties is null
                    ? paragraphLineFontSize
                    : paragraph.EndParagraphStyle.FontSize;
            }

            if (double.IsNaN(cursorY))
            {
                cursorY = cursorLineTop - ReadBaseline(paragraphLineFontSize, style: null, manualBreak: afterManualLineBreak);
            }

            CommitParagraphLine(paragraphLineFontSize, columnStartX, effectiveTextWidth, justify: false,
                distribute: paragraphStyle.Alignment == TextAlignment.Distributed);
            double paragraphAdvance = ReadParagraphAdvance(paragraphStyle.LineSpacing, paragraphLineFontSize);
            cursorLineTop -= paragraphAdvance + paragraphStyle.SpacingAfter;
            MoveColumn(paragraphAdvance, linePlaced: true);
            hasPlacedParagraph = true;
            paragraphLayouts.Add(new PptxTextParagraphLayout(paragraph, lineLayouts));

            TextRun CreateFragmentRun(string text, double x, double width, double size, ResolvedRunTextStyle style, bool preventCoalesce) =>
                new(text, x, cursorY, PptxTextMetricRules.MinimumWidth(width), frame.TextHeight,
                    columnClipX, frame.TextClipY, columnClipWidth, frame.TextClipHeight, size,
                    style.CharacterSpacing, style.BaselineOffset, style.Color, style.Alpha, style.Highlight,
                    style.Bold, style.Italic, style.Underline, style.Strike, style.KerningEnabled, paragraphStyle.Alignment,
                    style.Typeface, frame.TextRotationDegrees, frame.RotationCenterX, frame.RotationCenterY,
                    FlipHorizontal: false, FlipVertical: false, PreventCoalesce: preventCoalesce,
                    Outline: style.Outline, StrictClip: strictClip);

            void CommitParagraphLine(double fontSize, double textX, double textWidth, bool justify, bool distribute)
            {
                // The baseline still governs other frame and spacing modes.
                if (cullOutOfFrameLines && (cursorY < frame.TextClipY || cursorY > frame.TextClipY + frame.TextClipHeight))
                {
                    if (frame.TableRowIndex.HasValue && !hasCulledVisibleTableText)
                    {
                        hasCulledVisibleTableText = line.Spans.Any(span => IsVisibleTableText(span.Run));
                    }
                    return;
                }

                var box = CreateLineBox(cursorLineTop, cursorY, paragraphStyle.LineSpacing, fontSize, line,
                    advanceEstimator, frame.UseOfficeBaselineFloor);
                // The top-anchored ordinary rectangle admits whole line boxes strictly.
                if (clipFullLines && !FitsStrictVerticalLineBudget(box, flowFrame.Box.CursorTop - frame.TextHeight))
                    return;
                int count = lineLayouts.Count;
                AddAlignedParagraphLine(lineLayouts, line, box, paragraphStyle.Alignment, textX, textWidth,
                    justify, distribute && !suppressNoWrapDistribution, advanceEstimator);
                if (lineLayouts.Count > count && usesImplicitTableCellClip)
                    lineLayouts[^1] = IncludeAdmittedTableCellInk(lineLayouts[^1], IsCompactCellLine(fontSize),
                        document.SlideHeightPoints, advanceEstimator);
            }

            bool IsCompactCellLine(double fontSize) => usesImplicitTableCellClip &&
                paragraphStyle.LineSpacing.IsAbsolute && paragraphStyle.LineSpacing.Value < fontSize;

            double ReadBaseline(double fontSize, ResolvedRunTextStyle? style, bool manualBreak = false)
            {
                LineSpacing spacing = paragraphStyle.LineSpacing;
                if (IsCompactCellLine(fontSize))
                {
                    // Place the face baseline proportionally within the contracted line grid.
                    double naturalAdvance = fontSize * PptxTextMetricRules.CssNormalLineHeightFallback;
                    double baseline = BaselineOffset(fontSize, style, advanceEstimator, useOfficeBaselineFloor: false, spacing);
                    return spacing.Value * Math.Min(1d, baseline / naturalAdvance);
                }

                return manualBreak
                    ? ManualBreakBaselineOffset(fontSize, spacing, useExplicitMultipleBaselineOffset)
                    : LineBaselineOffset(fontSize, spacing, style, advanceEstimator, frame.UseOfficeBaselineFloor, useExplicitMultipleBaselineOffset);
            }

            void AdvanceTextLine(double advance)
            {
                cursorLineTop += flowFrame.StackVerticalLinesLeftToRight ? advance : -advance;
                MoveColumn(advance, linePlaced: true);
                (columnClipX, columnClipWidth) = ReadColumnClip();
                paragraphTextX = columnStartX + paragraphInset;
            }

            void CommitManualBreak(double breakFontSize)
            {
                pendingSoftHyphen = null;
                double lineFontSize = ResolveLineFontSize(maxFontSize, breakFontSize);
                bool leadingManualBreak = line.Spans.Count == 0;
                bool useManualBreakFallback = (leadingManualBreak || !shapeAutoFit) && !frame.BodyProperties.CompatibleLineSpacing;
                CommitParagraphLine(lineFontSize, columnStartX, effectiveTextWidth, justify: false, distribute: false);
                double lineAdvance = useManualBreakFallback
                    ? ReadManualBreakLineAdvance(paragraphStyle.LineSpacing, lineFontSize)
                    : ReadLineAdvance(paragraphStyle.LineSpacing, lineFontSize);
                AdvanceTextLine(lineAdvance);
                cursorY = double.NaN;
                afterManualLineBreak = true;
                afterLeadingManualLineBreak = useManualBreakFallback;
                cursorX = paragraphTextX;
                line.Reset(paragraphTextX);
                maxFontSize = 0d;
                previousAdvanceCodePoint = null;
                pendingVisibleLeadingAdjustment = 0d;
                EndWrapTail();
            }

            void EndWrapTail()
            {
                trailingStartSpan = line.Spans.Count;
                trailingHasNoBreakSpace = false;
            }

            void ResumeAfterManualBreak(ResolvedRunTextStyle runStyle)
            {
                if (!double.IsNaN(cursorY)) return;

                cursorY = cursorLineTop - ReadBaseline(runStyle.NominalFontSize, runStyle, afterLeadingManualLineBreak);
                afterManualLineBreak = false;
                afterLeadingManualLineBreak = false;
            }
        }

        return new PptxTextFrameLayout(frame, paragraphLayouts, hasCulledVisibleTableText, leadingParagraphSpacing + trailingParagraphSpacing);

        void RecordParagraphSpacing(double before, double after)
        {
            if (!useParagraphSpacing) return;
            if (!hasPlacedParagraph) leadingParagraphSpacing = before;
            trailingParagraphSpacing = after;
        }

        (double X, double Width) ReadColumnClip() => clipsColumnsIndividually
            ? (columnStartX, columnWidth)
            : (frame.TextClipX, frame.TextClipWidth);

        double ColumnStartX(int logicalIndex)
        {
            int physicalIndex = frame.BodyProperties.RightToLeftColumns ? frame.ColumnCount - 1 - logicalIndex : logicalIndex;
            return frame.TextX + physicalIndex * (columnWidth + frame.ColumnSpacing);
        }

        void MoveColumn(double advance, bool linePlaced)
        {
            MoveToNextColumnIfNeeded(
                ref cursorLineTop, ref columnIndex, ref linesInCurrentColumn, frame.ColumnCount,
                flowFrame.Box, frame.BodyProperties.VerticalOverflow, columnBreakMode, advance,
                lineBalanceTarget, lineBalanceStartColumn, linePlaced);
            columnStartX = ColumnStartX(columnIndex);
        }
    }
}
