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
    private static async ValueTask<IReadOnlyList<PptxPositionedTextSpan>> ReadSceneShapeTextSpansAsync(PptxRenderContext context)
    {
        var textSpans = new List<PptxPositionedTextSpan>();
        foreach (var source in EnumerateScenePaintSources(context.SceneSlide))
        foreach (var node in EnumerateRenderedSceneNodes(source.Nodes, source.RenderPlaceholders))
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            if (node.Kind == PptxSceneNodeKind.Shape)
                textSpans.AddRange(await ReadTextSpansForSceneNodeAsync(node, context, source.ColorMap, source.RenderPlaceholders).ConfigureAwait(false));
        }
        return textSpans;
    }

    private static async ValueTask<PptxTextLayoutModel> BuildTextLayoutModelAsync(
        PptxRenderContext context, IReadOnlyList<PptxTextFrameModel> frameModels)
    {
        var advanceEstimator = new TextAdvanceEstimator(context.FontResolver, context.CancellationToken);
        var frames = new List<PptxTextFrameLayout>(frameModels.Count);
        foreach (PptxTextFrameModel frameModel in frameModels)
        {
            context.CancellationToken.ThrowIfCancellationRequested();
            frames.Add(await BuildTextFrameLayoutAsync(frameModel, context.Document, advanceEstimator).ConfigureAwait(false));
        }

        return new PptxTextLayoutModel(frames);
    }

    private static async ValueTask<PptxTextFrameLayout> BuildTextFrameLayoutAsync(PptxTextFrameModel frameModel, PptxDocument document, TextAdvanceEstimator advanceEstimator)
    {
        frameModel = ResetEstimatedVerticalAnchorOffset(frameModel);
        PptxTextFlowFrame flowFrame = (await BuildTextFlowFrameAsync(frameModel, document, advanceEstimator).ConfigureAwait(false));
        PptxTextFrameLayout layout = (await BuildTextFrameLayoutAsync(flowFrame, document, advanceEstimator, true).ConfigureAwait(false));
        if (HasShapeAutoFit(frameModel.BodyProperties) && UsesRotatedFrameAutoFit(frameModel.Orientation))
        {
            // spAutoFit grows the shape around overflowing text, so under the non-clipping
            // overflow mode the wrapped layout stands at full size: unwrapping plus font shrink
            // models shrink-to-fit, which dropped vertical-text-port row 2 to 4.08pt against
            // Office 24pt and the vert-oriented 270 case to 8.04pt against Office 20.04pt.
            // Clipping modes and true vert270 keep the legacy shrink path below (vert270 behavior
            // is unobserved; PptxSyntheticVerticalShapeAutoFitPrefersSingleLine pins it).
            if (frameModel.Orientation == PptxTextOrientation.Vertical &&
                !ClipsTextVerticalOverflow(frameModel.BodyProperties.VerticalOverflow))
            {
                return (await ApplyActualVerticalAnchorOffsetIfNeededAsync(layout, document, advanceEstimator, allowWrapping: true).ConfigureAwait(false));
            }

            PptxTextFrameLayout unwrappedLayout = (await BuildTextFrameLayoutAsync(flowFrame, document, advanceEstimator, allowWrapping: false).ConfigureAwait(false));
            if (TextLayoutOverflows(unwrappedLayout, flowFrame.Box))
            {
                PptxTextFrameModel fitted = (await FitShapeAutoFitFrameAsync(frameModel, document, advanceEstimator, allowWrapping: false).ConfigureAwait(false));
                return (await ApplyActualVerticalAnchorOffsetIfNeededAsync(
                    (await BuildTextFrameLayoutAsync((await BuildTextFlowFrameAsync(fitted, document, advanceEstimator).ConfigureAwait(false)), document, advanceEstimator, allowWrapping: false).ConfigureAwait(false)),
                    document,
                    advanceEstimator,
                    allowWrapping: false).ConfigureAwait(false));
            }

            return (await ApplyActualVerticalAnchorOffsetIfNeededAsync(unwrappedLayout, document, advanceEstimator, allowWrapping: false).ConfigureAwait(false));
        }

        if (HasShapeAutoFit(frameModel.BodyProperties) &&
            frameModel.Orientation == PptxTextOrientation.Horizontal &&
            TextLayoutOverflowsHorizontally(layout, flowFrame.Box, PptxTextMetricRules.ShapeAutoFitWrapTolerance(ResolveLayoutMaxFontSize(layout), flowFrame.Box.TextWidth)))
        {
            PptxTextFrameModel fitted = (await FitShapeAutoFitFrameAsync(frameModel, document, advanceEstimator, allowWrapping: true).ConfigureAwait(false));
            return (await ApplyActualVerticalAnchorOffsetIfNeededAsync(
                (await BuildTextFrameLayoutAsync((await BuildTextFlowFrameAsync(fitted, document, advanceEstimator).ConfigureAwait(false)), document, advanceEstimator, true).ConfigureAwait(false)),
                document,
                advanceEstimator,
                allowWrapping: true).ConfigureAwait(false));
        }

        return (await ApplyActualVerticalAnchorOffsetIfNeededAsync(layout, document, advanceEstimator, allowWrapping: true).ConfigureAwait(false));
    }

    private static PptxTextFrameModel ResetEstimatedVerticalAnchorOffset(PptxTextFrameModel frame)
    {
        if (frame.VerticalOffset <= PptxTextMetricRules.CoordinateTolerance ||
            frame.Orientation != PptxTextOrientation.Horizontal ||
            frame.ColumnCount != 1 ||
            !UsesActualLineBoxVerticalAnchor(frame) ||
            IsTableCellVerticalAnchorSource(frame.BodyProperties.VerticalAnchorSource) ||
            frame.BodyProperties.VerticalAnchor is not (TextVerticalAnchor.Middle or TextVerticalAnchor.Bottom))
        {
            return frame;
        }

        return frame with { VerticalOffset = 0d };
    }

    private static bool UsesActualLineBoxVerticalAnchor(PptxTextFrameModel frame)
    {
        if (HasNoAutoFit(frame.BodyProperties))
        {
            return true;
        }

        return HasShapeAutoFit(frame.BodyProperties) &&
            frame.BodyProperties.CompatibleLineSpacing &&
            frame.Paragraphs.Any(paragraph => paragraph.HasManualLineBreak && HasExplicitParagraphSpacing(paragraph.Properties));
    }

    private static async ValueTask<PptxTextFlowModel> BuildTextFlowModelAsync(
        PptxRenderContext context)
    {
        IReadOnlyList<PptxTextFrameModel> frames = await ReadSceneShapeTextFramesAsync(context).ConfigureAwait(false);
        var advanceEstimator = new TextAdvanceEstimator(context.FontResolver, context.CancellationToken);
        var flowFrames = new List<PptxTextFlowFrame>(frames.Count);
        foreach (PptxTextFrameModel frame in frames)
            flowFrames.Add(await BuildTextFlowFrameAsync(frame, context.Document, advanceEstimator).ConfigureAwait(false));
        return new PptxTextFlowModel(flowFrames.ToArray());
    }

    private static async ValueTask<PptxTextFlowFrame> BuildTextFlowFrameAsync(PptxTextFrameModel frame, PptxDocument document, TextAdvanceEstimator advanceEstimator)
    {
        await PrepareParagraphFontsAsync(frame.Paragraphs, advanceEstimator, advanceEstimator.CancellationToken).ConfigureAwait(false);
        bool attachSpacesToFollowingWord = UsesOfficeFollowingSpaceFlow(frame);
        var paragraphs = frame.Paragraphs.Select(paragraph => BuildTextFlowParagraph(paragraph, attachSpacesToFollowingWord, advanceEstimator)).ToArray();
        bool wrapAtVisibleEnd;
        bool stackVerticalLinesLeftToRight;
        (frame, wrapAtVisibleEnd, stackVerticalLinesLeftToRight) = ResolveOrdinaryVerticalFlow(frame, paragraphs, advanceEstimator);
        var box = new PptxTextFlowBox(
            frame.FlowYTop,
            ReadFlowFrameCursorTop(frame, document),
            frame.TextX,
            frame.TextWidth,
            frame.TextWrapWidth,
            frame.TextHeight,
            frame.TextClipX,
            frame.TextClipWidth,
            frame.TextClipY,
            frame.TextClipHeight,
            frame.RotationCenterX,
            frame.RotationCenterY);
        return new PptxTextFlowFrame(frame, box, paragraphs, wrapAtVisibleEnd, stackVerticalLinesLeftToRight);
    }

    private static (PptxTextFrameModel Model, bool WrapAtVisibleEnd, bool StackLeftToRight) ResolveOrdinaryVerticalFlow(
        PptxTextFrameModel frame, IReadOnlyList<PptxTextFlowParagraph> paragraphs, TextAdvanceEstimator advanceEstimator)
    {
        if (frame.Orientation is not (PptxTextOrientation.Vertical or PptxTextOrientation.Vertical270 or
                PptxTextOrientation.EastAsianVertical or PptxTextOrientation.MongolianVertical) ||
            !UsesOrdinaryTopAnchoredSlideTextFrame(frame) ||
            paragraphs is not [var paragraph] ||
            !UsesOrdinaryUnindentedParagraph(paragraph.Model) ||
            paragraph.Runs.Count == 0)
        {
            return (frame, false, false);
        }

        bool wraps = TextBodyAllowsWrapping(frame.BodyProperties);
        bool usesLeftLane = frame.Orientation == PptxTextOrientation.MongolianVertical;
        TextInsets insets = frame.Insets;
        bool fitsRightLane = frame.Orientation == PptxTextOrientation.EastAsianVertical && !insets.IsEmpty;
        double flowLength = OoxUnits.EmuToPoints(frame.Bounds.Height) - insets.Top - insets.Bottom;
        double rightLaneFitWidth = Math.Min(flowLength, frame.TextWrapWidth);
        double physicalWidth = OoxUnits.EmuToPoints(frame.Bounds.Width);
        double stackingRoom = physicalWidth - insets.Left - insets.Right;
        var commonStyle = paragraph.Runs[0].Style;
        double lineAdvance = ReadLineAdvance(paragraph.Style.LineSpacing, commonStyle.FontSize);
        if (flowLength <= 0d || lineAdvance > stackingRoom)
            return (frame, false, false);

        double width = 0d;
        int? previousCodePoint = null;
        foreach (var run in paragraph.Runs)
        {
            advanceEstimator.CancellationToken.ThrowIfCancellationRequested();
            if (!UsesUnscaledVerticalTextRun(run, commonStyle) || run.Segments.Count == 0)
                return (frame, false, false);

            foreach (var segment in run.Segments)
            {
                if (segment is not { Kind: PptxTextFlowSegmentKind.Text, Draw: true, FontScale: 1d } ||
                    !segment.Text.All(character => char.IsAsciiLetterOrDigit(character) || wraps && character == ' '))
                {
                    return (frame, false, false);
                }

                if (!usesLeftLane && !fitsRightLane)
                    continue;

                bool fitsIndividualWords = usesLeftLane && wraps;
                string textToFit = fitsIndividualWords ? segment.AdvanceText.Trim(' ') : segment.AdvanceText;
                var (advance, boundary) = MeasureFlowText(advanceEstimator, textToFit, previousCodePoint, commonStyle.FontSize, run.Style);
                width = fitsIndividualWords ? advance : width + Math.Max(0d, advance + boundary);
                if (usesLeftLane && width > flowLength)
                    return (frame, false, false);
                fitsRightLane &= width <= rightLaneFitWidth;
                previousCodePoint = LastCodePoint(segment.AdvanceText);
            }
        }

        if (!usesLeftLane)
        {
            if (fitsRightLane)
            {
                // Native eaVert Latin has the same inset basis as vert when
                // the run fits in either frame. Keep its authored orientation.
                var (oldLineStart, _, oldStackStart) = ReadShapeTextFlowInsets(insets, frame.Orientation);
                var (lineStart, _, stackStart) = ReadShapeTextFlowInsets(insets, PptxTextOrientation.Vertical);
                frame = frame with
                {
                    TextX = frame.TextX + lineStart - oldLineStart,
                    TextWidth = flowLength,
                    TextWrapWidth = flowLength,
                    FlowYTop = frame.FlowYTop + stackStart - oldStackStart
                };
            }
            return (frame, wraps, false);
        }

        // Keep the 90-degree basis for the Latin run. Its flow begins at the
        // physical top inset. The first line's box ends at the physical left
        // inset, so the existing descent places its baseline inside that lane.
        var leftLane = frame with
        {
            TextX = frame.TextX - insets.Left + insets.Top,
            TextWidth = flowLength,
            TextWrapWidth = flowLength,
            TextHeight = stackingRoom,
            FlowYTop = frame.FlowYTop + physicalWidth - insets.Left - lineAdvance - insets.Top
        };
        return (leftLane, wraps, true);
    }

    private static bool UsesUnscaledVerticalTextRun(PptxTextFlowRun run, ResolvedRunTextStyle commonStyle) =>
        run.Source.Kind == PptxTextRunKind.Text &&
        run.Style is { CharacterSpacing: 0d, BaselineOffset: 0d } &&
        run.Style.FontSize == commonStyle.FontSize && run.Style.Bold == commonStyle.Bold && run.Style.Italic == commonStyle.Italic &&
        string.Equals(run.Style.Typeface, commonStyle.Typeface, StringComparison.OrdinalIgnoreCase);

    private static bool TryReadUnscaledVerticalTextSegment(
        PptxTextFlowRun run, ResolvedRunTextStyle commonStyle, out PptxTextFlowSegment segment)
    {
        if (UsesUnscaledVerticalTextRun(run, commonStyle) &&
            run.Segments is [{ Kind: PptxTextFlowSegmentKind.Text, Draw: true, FontScale: 1d } text])
        {
            segment = text;
            return true;
        }

        segment = default;
        return false;
    }

    private static double ReadFlowFrameCursorTop(PptxTextFrameModel frame, PptxDocument document)
    {
        // For vertical text the flow stacking axis maps onto the shape horizontal axis with
        // the first line at the shape-right side, so the stack origin consumes the right
        // inset, not the top one. Three asymmetric-inset Office probes prove it (ignored
        // vprobe-* artifacts, all 20pt Cambria): zero insets put the first token at 328.61
        // (ours 328.52), killing the Cambria-baseline rival; l14.4/r0 keeps 328.61, killing
        // Top; l14.4/r7.2 keeps 321.41 unchanged, killing Left. A uniform -0.09 start
        // residual stands across all five vertical samples. Vertical270 keeps legacy Top
        // (unobserved).
        var (_, _, stackOriginInset) = ReadShapeTextFlowInsets(frame.Insets, frame.Orientation);
        return document.SlideHeightPoints - frame.FlowYTop - stackOriginInset - frame.VerticalOffset;
    }

    private static bool UsesOfficeFollowingSpaceFlow(PptxTextFrameModel frame)
    {
        return HasNoAutoFit(frame.BodyProperties) || frame.TableRowIndex.HasValue;
    }

    private static bool HasShapeAutoFit(PptxTextBodyProperties bodyProperties)
    {
        return bodyProperties.AutofitMode == PptxTextAutofitMode.Shape;
    }

    private static bool HasNoAutoFit(PptxTextBodyProperties bodyProperties)
    {
        return bodyProperties.AutofitMode == PptxTextAutofitMode.None;
    }

    // Office default when bodyPr carries no autofit element (North-clone probes 2026-09-06: absent-autofit content centers by line advances).
    private static bool HasAbsentAutofit(PptxTextBodyProperties bodyProperties)
    {
        return bodyProperties.AutofitMode == PptxTextAutofitMode.Absent;
    }

    private static (XElement? Element, string Mode, PptxTextBodyPropertySource Source) ReadTextAutofit(
        XElement? bodyProperties,
        XElement? inheritedBodyProperties)
    {
        if (TryReadTextAutofit(bodyProperties) is { } directAutofit)
        {
            return (directAutofit.Element, directAutofit.Mode, PptxTextBodyPropertySource.DirectBodyPr);
        }

        if (TryReadTextAutofit(inheritedBodyProperties) is { } inheritedAutofit)
        {
            return (inheritedAutofit.Element, inheritedAutofit.Mode, PptxTextBodyPropertySource.InheritedBodyPr);
        }

        return (null, string.Empty, PptxTextBodyPropertySource.DefaultValue);
    }

    private static (XElement Element, string Mode)? TryReadTextAutofit(XElement? bodyProperties)
    {
        if (bodyProperties?.Element(DrawingNamespace + "spAutoFit") is { } shapeAutofit)
        {
            return (shapeAutofit, "spAutoFit");
        }

        if (bodyProperties?.Element(DrawingNamespace + "noAutofit") is { } noAutofit)
        {
            return (noAutofit, "noAutofit");
        }

        if (bodyProperties?.Element(DrawingNamespace + "normAutofit") is { } normalAutofit)
        {
            return (normalAutofit, "normAutofit");
        }

        return null;
    }

    private static bool TextBodyAllowsWrapping(PptxTextBodyProperties bodyProperties)
    {
        return bodyProperties.WrapMode != PptxTextWrapMode.None;
    }

    private static bool IsCenteredTableCellText(PptxTextFrameModel frame, ResolvedParagraphTextStyle paragraphStyle)
    {
        return frame.TableRowIndex.HasValue &&
            paragraphStyle.Alignment == TextAlignment.Center &&
            TextBodyAllowsWrapping(frame.BodyProperties);
    }

    private static async ValueTask<PptxTextFrameModel> FitShapeAutoFitFrameAsync(
        PptxTextFrameModel frame,
        PptxDocument document,
        TextAdvanceEstimator advanceEstimator,
        bool allowWrapping)
    {
        double high = frame.FontScale;
        double low = PptxTextMetricRules.MinimumAutofitScale;
        PptxTextFrameModel best = ScaleTextFrameModel(frame, low);
        for (int i = 0; i < PptxTextMetricRules.ShapeAutoFitSearchIterations; i++)
        {
            double candidateScale = (low + high) / 2d;
            PptxTextFrameModel candidate = ScaleTextFrameModel(frame, candidateScale);
            PptxTextFlowFrame candidateFlow = (await BuildTextFlowFrameAsync(candidate, document, advanceEstimator).ConfigureAwait(false));
            PptxTextFrameLayout candidateLayout = (await BuildTextFrameLayoutAsync(candidateFlow, document, advanceEstimator, allowWrapping).ConfigureAwait(false));
            if (TextLayoutOverflows(candidateLayout, candidateFlow.Box))
            {
                high = candidateScale;
            }
            else
            {
                low = candidateScale;
                best = candidate;
            }
        }

        return best;
    }

    private static bool TextLayoutOverflows(PptxTextFrameLayout layout, PptxTextFlowBox box)
    {
        double bottom = box.CursorTop - box.TextHeight;
        double right = box.TextX + box.TextWidth;
        return layout.Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .Any(line =>
                line.Box.TopY - line.Box.Advance < bottom - PptxTextMetricRules.TextStateTolerance ||
                line.EndX > right + PptxTextMetricRules.TextStateTolerance);
    }

    private static bool TextLayoutOverflowsHorizontally(PptxTextFrameLayout layout, PptxTextFlowBox box, double tolerance)
    {
        double right = box.TextX + box.TextWidth;
        return layout.Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .Any(line => line.EndX > right + Math.Max(PptxTextMetricRules.TextStateTolerance, tolerance));
    }

    private static async ValueTask<PptxTextFrameLayout> ApplyActualVerticalAnchorOffsetIfNeededAsync(
        PptxTextFrameLayout layout,
        PptxDocument document,
        TextAdvanceEstimator advanceEstimator,
        bool allowWrapping)
    {
        if (!TryResolveActualVerticalAnchorOffset(layout, advanceEstimator, out double verticalOffset) ||
            Math.Abs(verticalOffset - layout.Model.VerticalOffset) <= PptxTextMetricRules.CoordinateTolerance)
        {
            return layout;
        }

        PptxTextFrameModel anchored = layout.Model with { VerticalOffset = verticalOffset };
        return (await BuildTextFrameLayoutAsync((await BuildTextFlowFrameAsync(anchored, document, advanceEstimator).ConfigureAwait(false)), document, advanceEstimator, allowWrapping).ConfigureAwait(false));
    }

    private static bool TryResolveActualVerticalAnchorOffset(PptxTextFrameLayout layout,
        TextAdvanceEstimator advanceEstimator, out double verticalOffset)
    {
        verticalOffset = 0d;
        PptxTextFrameModel frame = layout.Model;
        // Vertical middle/bottom anchors center the laid-out stack in the left/right-based
        // text height (the stacking extent spans the shape width) with unclamped negatives
        // (Office middle-anchor probe sits +6.77 off the top baseline, bottom +13.56).
        bool verticalAnchorPath = frame.Orientation == PptxTextOrientation.Vertical;
        if ((frame.Orientation != PptxTextOrientation.Horizontal && !verticalAnchorPath) ||
            frame.ColumnCount != 1 ||
            frame.VerticalOffset > PptxTextMetricRules.CoordinateTolerance ||
            IsTableCellVerticalAnchorSource(frame.BodyProperties.VerticalAnchorSource))
        {
            return false;
        }

        double multiplier = frame.BodyProperties.VerticalAnchor switch
        {
            TextVerticalAnchor.Middle => PptxTextMetricRules.MiddleVerticalAnchorSlackMultiplier,
            TextVerticalAnchor.Bottom => 1d,
            _ => 0d
        };
        if (multiplier <= 0d)
        {
            return false;
        }

        PptxTextLineLayout[] lines = layout.Paragraphs.SelectMany(paragraph => paragraph.Lines).ToArray();
        if (lines.Length == 0)
        {
            return false;
        }

        double top = lines.Max(line => line.Box.TopY);
        double bottom = lines.Min(line => line.Box.TopY - line.Box.Advance);
        double occupiedHeight = Math.Max(0d, top - bottom) + layout.OuterParagraphSpacing;
        double anchorBoxHeight = verticalAnchorPath
            ? OoxUnits.EmuToPoints(frame.Bounds.Width) - frame.Insets.Left - frame.Insets.Right
            : frame.TextHeight;
        double slack = anchorBoxHeight - occupiedHeight;
        if (Math.Abs(slack) <= PptxTextMetricRules.CoordinateTolerance)
        {
            return false;
        }

        verticalOffset = slack * multiplier;
        if (verticalOffset > 0d && frame.BodyProperties.VerticalAnchor == TextVerticalAnchor.Bottom &&
            frame.BodyProperties.VerticalOverflow == PptxTextVerticalOverflow.Clip &&
            !verticalAnchorPath && !frame.TableRowIndex.HasValue &&
            frame.TextRotationDegrees == 0d)
        {
            verticalOffset = LimitBottomAnchorOffsetToInk(lines, frame.TextClipY, verticalOffset, advanceEstimator);
        }
        return true;
    }

    private static double LimitBottomAnchorOffsetToInk(IReadOnlyList<PptxTextLineLayout> lines,
        double clipBottom, double offset, TextAdvanceEstimator advanceEstimator)
    {
        // Fixed spacing advances the line grid but can leave less room beneath
        // the baseline than the glyphs need. Offset only ink that fits before
        // alignment and keep the authored clip and interline spacing.
        double limited = offset;
        foreach (PptxTextLineLayout line in lines)
        {
            if (!line.Box.LineSpacing.IsAbsolute)
                continue;

            foreach (PptxTextSpanLayout span in line.Spans)
            {
                TextRun run = span.Run;
                if (run.Alpha <= 0d || run.GlyphRotationQuarterTurns != 0)
                    continue;

                foreach (PptxTextGlyphLayout glyph in span.GlyphSpan.Glyphs)
                {
                    if (!TryReadVerticalGlyphInk(run, glyph, run.FontSize, advanceEstimator, out double bottom, out _))
                        continue;

                    double room = bottom - clipBottom;
                    if (room >= 0d)
                        limited = Math.Min(limited, room);
                }
            }
        }
        return limited;
    }

    private static PptxTextLineLayout IncludeAdmittedTableCellInk(PptxTextLineLayout line, bool compactLine,
        double slideHeight, TextAdvanceEstimator advanceEstimator)
    {
        // The row admits the line. Its implicit paint clip can also include
        // ink displaced by a compact grid or an authored downward shift.
        PptxTextSpanLayout[]? adjusted = null;
        for (int i = 0; i < line.Spans.Count; i++)
        {
            PptxTextSpanLayout span = line.Spans[i];
            TextRun run = span.Run;
            if ((!compactLine && run.BaselineOffset >= 0d) || run.Alpha <= 0d || run.GlyphRotationQuarterTurns != 0)
                continue;

            double bottom = run.ClipY;
            double originalTop = bottom + run.ClipHeight;
            double top = originalTop;
            double pdfFontSize = OfficePdfTextEmissionProfile.FontSize(run.FontSize);
            foreach (PptxTextGlyphLayout glyph in span.GlyphSpan.Glyphs)
            {
                if (!TryReadVerticalGlyphInk(run, glyph, pdfFontSize, advanceEstimator, out double inkBottom, out double inkTop))
                    continue;

                bottom = Math.Min(bottom, inkBottom);
                if (compactLine)
                    top = Math.Max(top, inkTop);
            }

            double y = Math.Max(0d, bottom);
            top = Math.Min(slideHeight, top);
            if (y >= run.ClipY && top <= originalTop)
                continue;

            adjusted ??= line.Spans.ToArray();
            adjusted[i] = span with { Run = run with { ClipY = y, ClipHeight = top - y } };
        }
        return adjusted is null ? line : line with { Spans = adjusted };
    }

    private static TextRun IncludeTableMarkerTopInk(TextRun run, PptxTextGlyphSpanLayout glyphs,
        double tableTop, TextAdvanceEstimator advanceEstimator)
    {
        // A list marker can paint into the preceding row. Its clip stays
        // within the table, and the admitted line keeps the original row.
        double originalTop = run.ClipY + run.ClipHeight;
        double top = originalTop;
        double pdfFontSize = OfficePdfTextEmissionProfile.FontSize(run.FontSize);
        foreach (var glyph in glyphs.Glyphs)
        {
            if (TryReadVerticalGlyphInk(run, glyph, pdfFontSize, advanceEstimator, out _, out double inkTop))
                top = Math.Max(top, Math.Min(inkTop, tableTop));
        }
        return top > originalTop ? run with { ClipHeight = top - run.ClipY } : run;
    }

    private static bool TryReadVerticalGlyphInk(TextRun run, PptxTextGlyphLayout glyph, double fontSize,
        TextAdvanceEstimator advanceEstimator, out double bottom, out double top)
    {
        bottom = top = 0d;
        if (glyph.GlyphId == 0 ||
            advanceEstimator.ResolveGlyphFont(run.FontFamily, run.Bold, run.Italic, glyph.CodePoint) is not { Font: { } font } ||
            !font.TryGetGlyphBounds(glyph.GlyphId, out var bounds))
            return false;

        double baseline = run.Y + run.BaselineOffset;
        double scale = fontSize / font.UnitsPerEm;
        bottom = baseline + bounds.YMin * scale;
        top = baseline + bounds.YMax * scale;
        return true;
    }

    private static double ResolveLayoutMaxFontSize(PptxTextFrameLayout layout)
    {
        return layout.Paragraphs
            .SelectMany(paragraph => paragraph.Lines)
            .SelectMany(line => line.Spans)
            .Select(span => span.Run.FontSize)
            .DefaultIfEmpty(18d)
            .Max();
    }

    private static PptxTextFrameModel ScaleTextFrameModel(PptxTextFrameModel frame, double fontScale)
    {
        if (Math.Abs(frame.FontScale - fontScale) <= PptxTextMetricRules.TextStateTolerance)
        {
            return frame;
        }

        double ratio = frame.FontScale <= 0d ? fontScale : fontScale / frame.FontScale;
        return frame with
        {
            FontScale = fontScale,
            Paragraphs = frame.Paragraphs.Select(paragraph => ScaleTextParagraphModel(paragraph, ratio)).ToArray()
        };
    }

    private static PptxTextParagraphModel ScaleTextParagraphModel(PptxTextParagraphModel paragraph, double ratio)
    {
        return paragraph with
        {
            FirstLineFallbackFontSize = paragraph.FirstLineFallbackFontSize * ratio,
            Style = ScaleParagraphStyle(paragraph.Style, ratio),
            Runs = paragraph.Runs.Select(run => run with { Style = ScaleRunStyle(run.Style, ratio) }).ToArray()
        };
    }

    private static ResolvedParagraphTextStyle ScaleParagraphStyle(ResolvedParagraphTextStyle style, double ratio)
    {
        return style with
        {
            FontSize = style.FontSize * ratio,
            SpacingBefore = style.SpacingBefore * ratio,
            SpacingAfter = style.SpacingAfter * ratio,
            LineSpacing = style.LineSpacing.ScaleExplicit(ratio)
        };
    }

    private static ResolvedRunTextStyle ScaleRunStyle(ResolvedRunTextStyle style, double ratio)
    {
        return style with
        {
            NominalFontSize = style.NominalFontSize * ratio,
            FontSize = style.FontSize * ratio,
            CharacterSpacing = style.CharacterSpacing * ratio,
            BaselineOffset = style.BaselineOffset * ratio
        };
    }

    private static PptxTextFlowParagraph BuildTextFlowParagraph(PptxTextParagraphModel paragraph, bool attachSpacesToFollowingWord, TextAdvanceEstimator advanceEstimator)
    {
        var runs = new List<PptxTextFlowRun>(paragraph.Runs.Count);
        PptxTextFlowRun? previousDrawableRun = null;
        bool hideLeadingSpacesAfterBoundary = false;
        foreach (PptxTextRunModel run in paragraph.Runs)
        {
            bool StartsWithDrawableRegularSpace(IReadOnlyList<PptxTextFlowSegment> segments)
            {
            foreach (PptxTextFlowSegment segment in segments)
            {
                if (!segment.Draw)
                {
                    continue;
                }
    
                return segment.Kind == PptxTextFlowSegmentKind.Text &&
                    segment.Text.Length != 0 &&
                    segment.AdvanceText.Length != 0 &&
                    segment.Text[0] == ' ' &&
                    segment.AdvanceText[0] == ' ';
            }
    
            return false;
            }

            PptxTextFlowRun flowRun = BuildTextFlowRun(run, paragraph.Style.DefaultRunProperties);
            bool hideLeadingSpacesAfterStyleBoundary =
                previousDrawableRun is not null &&
                StartsWithDrawableRegularSpace(flowRun.Segments) &&
                !CanCoalesceFlowRunStyles(previousDrawableRun.Style, flowRun.Style);
            if (hideLeadingSpacesAfterStyleBoundary)
            {
                hideLeadingSpacesAfterBoundary = true;
            }

            PptxTextFlowRun rewritten = flowRun with { Segments = HideSpacesAfterBoundaryPunctuation(flowRun.Segments, ref hideLeadingSpacesAfterBoundary) };
            runs.Add(rewritten);
            if (HasDrawableText(rewritten.Segments))
            {
                previousDrawableRun = rewritten;
            }
        }

        if (UsesHighlightedSyntheticBoldItalicParagraphSpacing(runs, advanceEstimator))
        {
            for (int i = 0; i < runs.Count; i++)
            {
                PptxTextFlowRun run = runs[i];
                if (UsesSyntheticBoldItalicSpacing(run.Style, advanceEstimator))
                {
                    runs[i] = run with
                    {
                        Style = run.Style with
                        {
                            CharacterSpacing = PptxTextMetricRules.OfficeSyntheticBoldItalicCharacterSpacing(run.Style.FontSize)
                        }
                    };
                }
            }
        }

        return new PptxTextFlowParagraph(paragraph, paragraph.Style, runs.ToArray());

        IReadOnlyList<PptxTextFlowSegment> HideSpacesAfterBoundaryPunctuation(IReadOnlyList<PptxTextFlowSegment> segments, ref bool hideLeadingSpaces)
        {
            var rewritten = new List<PptxTextFlowSegment>(segments.Count);
            foreach (PptxTextFlowSegment segment in segments)
            {
                foreach (PptxTextFlowSegment current in HideLeadingSpacesIfNeeded(segment, hideLeadingSpaces))
                {
                    rewritten.Add(current);
                    if (current.Kind == PptxTextFlowSegmentKind.BoundaryPunctuation)
                    {
                        hideLeadingSpaces = true;
                    }
                    else if (current.AdvanceText.Any(static c => c != ' '))
                    {
                        hideLeadingSpaces = false;
                    }
                }
            }

            return rewritten.ToArray();

            IReadOnlyList<PptxTextFlowSegment> HideLeadingSpacesIfNeeded(PptxTextFlowSegment segment, bool hideLeadingSpaces)
            {
                if (!hideLeadingSpaces ||
                    !segment.Draw ||
                    segment.Kind != PptxTextFlowSegmentKind.Text ||
                    segment.Text.Length == 0 ||
                    segment.AdvanceText.Length == 0 ||
                    segment.Text[0] != ' ' ||
                    segment.AdvanceText[0] != ' ')
                {
                    return [segment];
                }

                int hiddenLength = 0;
                while (hiddenLength < segment.AdvanceText.Length &&
                    hiddenLength < segment.Text.Length &&
                    segment.AdvanceText[hiddenLength] == ' ' &&
                    segment.Text[hiddenLength] == ' ')
                {
                    hiddenLength++;
                }

                string hiddenAdvance = segment.AdvanceText[..hiddenLength];
                PptxTextFlowSegment hidden = new(string.Empty, hiddenAdvance, PptxTextFlowSegmentKind.HiddenAdvance, Draw: false, PreventCoalesce: true, segment.FontScale);
                if (hiddenLength < segment.Text.Length)
                {
                    return
                    [
                        hidden,
                        segment with
                        {
                            Text = segment.Text[hiddenLength..],
                            AdvanceText = segment.AdvanceText[hiddenLength..]
                        }
                    ];
                }

                return [hidden];
            }
        }

        PptxTextFlowRun BuildTextFlowRun(PptxTextRunModel run, XElement? defaultRunProperties)
        {
            if (run.Kind == PptxTextRunKind.Break)
            {
                return new PptxTextFlowRun(run, run.Style, [new PptxTextFlowSegment("\n", "\n", PptxTextFlowSegmentKind.Break, Draw: false, PreventCoalesce: true, FontScale: 1d)]);
            }

            var segments = new List<PptxTextFlowSegment>();
            string[] tabParts = run.Text.Split('\t');
            for (int tabPartIndex = 0; tabPartIndex < tabParts.Length; tabPartIndex++)
            {
                if (tabPartIndex > 0)
                {
                    segments.Add(new PptxTextFlowSegment(" ", " ", PptxTextFlowSegmentKind.Tab, Draw: true, PreventCoalesce: true, FontScale: 1d));
                }

                foreach (TextCapsFragment fragment in ApplyTextCaps(tabParts[tabPartIndex], run.Properties, defaultRunProperties))
                {
                    if (fragment.Text.Length == 0)
                    {
                        continue;
                    }

                    foreach (PptxTextFlowSegment segment in SplitFlowSegments(fragment.Text, attachSpacesToFollowingWord))
                    {
                        segments.Add(segment with
                        {
                            FontScale = fragment.FontScale
                        });
                    }
                }
            }

            return new PptxTextFlowRun(run, run.Style, segments);
        }

        bool CanCoalesceFlowRunStyles(ResolvedRunTextStyle left, ResolvedRunTextStyle right)
        {
            return Math.Abs(left.FontSize - right.FontSize) < PptxTextMetricRules.CoordinateTolerance &&
                Math.Abs(left.CharacterSpacing - right.CharacterSpacing) < PptxTextMetricRules.CoordinateTolerance &&
                Math.Abs(left.BaselineOffset - right.BaselineOffset) < PptxTextMetricRules.CoordinateTolerance &&
                left.Color.Equals(right.Color) &&
                Math.Abs(left.Alpha - right.Alpha) < PptxTextMetricRules.TextStateTolerance &&
                TextOutlinesEqual(left.Outline, right.Outline) &&
                left.Bold == right.Bold &&
                left.Italic == right.Italic &&
                left.Underline == right.Underline &&
                string.Equals(left.UnderlineValue, right.UnderlineValue, StringComparison.OrdinalIgnoreCase) &&
                left.Strike == right.Strike &&
                string.Equals(left.StrikeValue, right.StrikeValue, StringComparison.OrdinalIgnoreCase) &&
                left.KerningEnabled == right.KerningEnabled &&
                string.Equals(left.Typeface, right.Typeface, StringComparison.OrdinalIgnoreCase);
        }
    }

    private static bool UsesHighlightedSyntheticBoldItalicParagraphSpacing(IReadOnlyList<PptxTextFlowRun> runs, TextAdvanceEstimator advanceEstimator)
    {
        bool hasHighlightedRun = false;
        bool hasMatchingDrawableRun = false;
        foreach (PptxTextFlowRun run in runs)
        {
            bool hasDrawableText = HasDrawableText(run.Segments);
            if (!hasDrawableText)
            {
                continue;
            }

            hasHighlightedRun |= run.Style.Highlight is not null;
            hasMatchingDrawableRun |= UsesSyntheticBoldItalicSpacing(run.Style, advanceEstimator);
        }

        return hasHighlightedRun && hasMatchingDrawableRun;
    }

    private static bool UsesSyntheticBoldItalicSpacing(ResolvedRunTextStyle style, TextAdvanceEstimator advanceEstimator)
    {
        return Math.Abs(style.CharacterSpacing) <= PptxTextMetricRules.TextStateTolerance &&
            style.Bold &&
            style.Italic &&
            (advanceEstimator.RequestedStyleRequiresSyntheticBold(style.Typeface, style.Bold, style.Italic) ||
             advanceEstimator.RequestedStyleRequiresSyntheticItalic(style.Typeface, style.Bold, style.Italic));
    }

    private static bool HasDrawableText(IReadOnlyList<PptxTextFlowSegment> segments)
    {
        return segments.Any(static segment => segment.Draw && segment.Kind == PptxTextFlowSegmentKind.Text && segment.Text.Length != 0);
    }

    private static bool UsesOrdinaryRectangularTextFlow(PptxTextFrameModel frame, bool allowVertical = false) =>
        UsesOrdinaryRectangularTextFrame(frame) &&
        (frame.Orientation == PptxTextOrientation.Horizontal ||
            allowVertical && frame.Orientation is PptxTextOrientation.Vertical or PptxTextOrientation.Vertical270);

    private static bool UsesOrdinaryRectangularTextFrame(PptxTextFrameModel frame) =>
        frame is { TableRowIndex: null, ColumnCount: 1, Bounds: { RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false } } &&
        frame.TextRotationDegrees == TextOrientationRotationDegrees(frame.Orientation) &&
        (HasAbsentAutofit(frame.BodyProperties) || HasNoAutoFit(frame.BodyProperties)) &&
        (string?)frame.Shape.Element(PresentationNamespace + "spPr")?.Element(DrawingNamespace + "prstGeom")?.Attribute("prst") == "rect";

    private static bool UsesOrdinaryTopAnchoredSlideTextFrame(PptxTextFrameModel frame, bool allowTranslationGroup = false) =>
        UsesOrdinaryRectangularTextFrame(frame) &&
        frame.InheritedPlaceholderCount == 0 &&
        frame.Shape.Name == PresentationNamespace + "sp" &&
        (frame.Shape.Parent?.Name == PresentationNamespace + "spTree" ||
            allowTranslationGroup && !IsPlaceholder(frame.Shape) &&
            PptxSceneBuilder.IsInSlideShapeTree(frame.Shape, allowTranslationGroups: true, requireAuthoredGroupExtents: true)) &&
        frame.Shape.Document?.Root?.Name == PresentationNamespace + "sld" &&
        HasNoTextWarp(frame.TextBody) &&
        frame.BodyProperties is
        {
            VerticalAnchor: TextVerticalAnchor.Top, AnchorCenter: not true, RightToLeftColumns: false,
            ClipsTextHorizontally: false, VerticalOverflow: PptxTextVerticalOverflow.Overflow
        };

    private static bool HasNoTextWarp(XElement textBody) =>
        textBody.Element(DrawingNamespace + "bodyPr")?.Element(DrawingNamespace + "prstTxWarp") is not { } warp ||
        OoxXml.TrimXmlToken((string?)warp.Attribute("prst")) == "textNoShape";

    private static bool UsesOrdinaryLineSpacing(PptxTextParagraphModel paragraph) =>
        !paragraph.HasManualLineBreak && paragraph.Style is { LineSpacing.IsExplicit: false, SpacingBefore: 0d, SpacingAfter: 0d };

    private static bool FitsStrictVerticalLineBudget(PptxTextLineBoxLayout line, double bottom) =>
        line.TopY - line.Advance > bottom + PptxTextMetricRules.TextStateTolerance;

    private static bool UsesOrdinaryUnindentedParagraph(PptxTextParagraphModel paragraph) =>
        UsesOrdinaryLineSpacing(paragraph) && UsesUnindentedVisibleParagraph(paragraph);

    private static bool UsesUnindentedVisibleParagraph(PptxTextParagraphModel paragraph) =>
        paragraph.HasVisibleContent && paragraph.Bullet.Kind == PptxParagraphBulletKind.None &&
        paragraph.Style is { Alignment: TextAlignment.Left, Indent: { MarginLeft: 0d, MarginRight: 0d, Hanging: 0d }, TabStops.Count: 0 };

    private static bool CanPlaceStandaloneEllipsis(PptxTextParagraphModel paragraph) =>
        UsesOrdinaryUnindentedParagraph(paragraph) && paragraph.Runs.All(run => !run.Text.Contains('\t'));

    private static async ValueTask<IReadOnlyList<PptxPositionedTextSpan>> FlattenTextLayoutToSpansAsync(PptxTextLayoutModel layout, PresentationFontResolver fontResolver, PptxDocument document)
    {
        PptxPositionedTextSpan[] spans = layout.Frames
            .SelectMany((frame, frameIndex) => frame.Paragraphs.Select((paragraph, paragraphIndex) => new
            {
                Frame = frame,
                FrameIndex = frameIndex,
                Paragraph = paragraph,
                ParagraphIndex = paragraphIndex
            }))
            .SelectMany(paragraphState => paragraphState.Paragraph.Lines.Select((line, lineIndex) => new
            {
                paragraphState.Frame,
                paragraphState.FrameIndex,
                paragraphState.Paragraph,
                paragraphState.ParagraphIndex,
                Line = line,
                LineIndex = lineIndex
            }))
            .SelectMany(lineState => lineState.Line.Spans.Select((span, spanIndex) => new PptxPositionedTextSpan(
                span.SourceRun,
                lineState.Line.Box,
                lineState.FrameIndex,
                lineState.ParagraphIndex,
                span.SourceRun?.RunIndex,
                lineState.Paragraph.Model.Bullet.Kind,
                lineState.Paragraph.Model.Bullet.AutoNumberType,
                lineState.Paragraph.Model.Bullet.AutoNumberStartAt,
                lineState.LineIndex,
                spanIndex,
                lineState.Line.Spans.Count,
                lineState.Frame.Model.FontScale,
                OoxUnits.EmuToPoints(lineState.Frame.Model.Bounds.X),
                OoxUnits.EmuToPoints(lineState.Frame.Model.Bounds.Y),
                OoxUnits.EmuToPoints(lineState.Frame.Model.Bounds.Width),
                OoxUnits.EmuToPoints(lineState.Frame.Model.Bounds.Height),
                lineState.Frame.Model.TableRowIndex,
                lineState.Frame.Model.TableColumnIndex,
                lineState.Frame.Model.TableRowSpan,
                lineState.Frame.Model.TableColumnSpan,
                lineState.Frame.Model.Insets.Left,
                lineState.Frame.Model.Insets.Right,
                lineState.Frame.Model.Insets.Top,
                lineState.Frame.Model.Insets.Bottom,
                lineState.Frame.Model.BodyProperties.WrapMode,
                lineState.Frame.Model.BodyProperties.WrapValue,
                lineState.Frame.Model.BodyProperties.VerticalOverflow,
                lineState.Frame.Model.BodyProperties.VerticalOverflowValue,
                lineState.Frame.Model.BodyProperties.VerticalOverflowSource,
                lineState.Frame.Model.BodyProperties.AutofitMode,
                lineState.Frame.Model.BodyProperties.AutofitModeValue,
                lineState.Frame.Model.TextX,
                lineState.Frame.Model.TextWidth,
                lineState.Frame.Model.TextWrapWidth,
                lineState.Frame.Model.TextHeight,
                lineState.Frame.Model.TextClipX,
                lineState.Frame.Model.TextClipWidth,
                lineState.Frame.Model.TextClipY,
                lineState.Frame.Model.TextClipHeight,
                lineState.Frame.Model.ColumnCount,
                lineState.Frame.Model.ColumnSpacing,
                lineState.Line.Alignment,
                PlaceTextClip(span.Run with
                {
                    DoubleStrike = span.Run.Strike && span.SourceRun?.Style.StrikeValue == "dblStrike"
                }, lineState.Frame.Model, document),
                span.EndX,
                span.Atoms,
                span.GlyphSpan,
                PdfCharacterSpacingOverride: null)))
            .ToArray();
        if (layout.Frames.All(frame => frame.Model.BodyProperties.VerticalOverflow != PptxTextVerticalOverflow.Ellipsis))
        {
            return spans;
        }
        return await AddEllipsisOverflowMarkersAsync().ConfigureAwait(false);

        async ValueTask<IReadOnlyList<PptxPositionedTextSpan>> AddEllipsisOverflowMarkersAsync()
        {
            if (spans.Length == 0)
            {
                return spans;
            }

            var result = new List<PptxPositionedTextSpan>(spans.Length);
            var advanceEstimator = new TextAdvanceEstimator(fontResolver, fontResolver.CancellationToken);
            foreach (IGrouping<int, PptxPositionedTextSpan> frameSpans in spans.GroupBy(span => span.FrameIndex))
            {
                PptxPositionedTextSpan[] frame = frameSpans.ToArray();
                if (!frame.Any(span => span.FrameVerticalOverflowMode == PptxTextVerticalOverflow.Ellipsis))
                {
                    result.AddRange(frame);
                    continue;
                }

                PptxTextFrameModel model = layout.Frames[frameSpans.Key].Model;
                bool usesStandaloneMarker = (model.BodyProperties.VerticalAnchor == TextVerticalAnchor.Middle && model.VerticalOffset < 0d) ||
                    (model.GroupPreservesTextAxes && !IsTextBox(model.Shape) && !IsPlaceholder(model.Shape));
                // Fit a source prefix against the line budget before applying
                // the anchor. Paint it at the already anchored positions and
                // replace the first excess line with a standalone marker.
                if (usesStandaloneMarker &&
                    UsesOrdinaryRectangularTextFlow(model) && model.Paragraphs.All(CanPlaceStandaloneEllipsis))
                {
                    double lineBudgetBottom = ReadFlowFrameCursorTop(model, document) - model.TextHeight;
                    int firstExcess = Array.FindIndex(frame, span => !FitsStrictVerticalLineBudget(span.LineBox!, lineBudgetBottom));
                    if (firstExcess > 0)
                    {
                        for (int index = 0; index < firstExcess; index++)
                            result.Add(UseSlideHeightClip(frame[index]));
                        result.Add(await CreateEllipsisOverflowMarkerAsync(UseSlideHeightClip(frame[firstExcess]), standalone: true).ConfigureAwait(false));
                        continue;
                    }
                }

                // Office drops ellipsis lines whose baseline sits outside the text rectangle
                // and appends the marker inline after the last kept line: the ellipsis
                // reference emits Visible plus U+2026 on one baseline with no second line.
                PptxPositionedTextSpan[] strictVisible = frame
                    .Where(span => BaselineInsideVerticalClip(span.Run, span.Run.Y + span.Run.BaselineOffset))
                    .ToArray();
                if (strictVisible.Length != 0 && strictVisible.Length != frame.Length)
                {
                    result.AddRange(strictVisible);
                    result.Add(await CreateEllipsisOverflowMarkerAsync(strictVisible
                        .OrderBy(span => span.ParagraphIndex)
                        .ThenBy(span => span.LineIndex)
                        .ThenBy(span => span.SpanIndex)
                        .Last()).ConfigureAwait(false));
                    continue;
                }

                result.AddRange(frame);

                PptxPositionedTextSpan[] visible = frame
                    .Where(span => BaselineIntersectsClip(span.Run, span.Run.Y + span.Run.BaselineOffset))
                    .ToArray();
                if (visible.Length == 0 || visible.Length == frame.Length)
                {
                    continue;
                }

                PptxPositionedTextSpan last = visible
                    .OrderBy(span => span.ParagraphIndex)
                    .ThenBy(span => span.LineIndex)
                    .ThenBy(span => span.SpanIndex)
                    .Last();
                result.Add(await CreateEllipsisOverflowMarkerAsync(last).ConfigureAwait(false));
            }

            return result
                .OrderBy(span => span.FrameIndex)
                .ThenBy(span => span.ParagraphIndex)
                .ThenBy(span => span.LineIndex)
                .ThenBy(span => span.SpanIndex)
                .ToArray();

            PptxPositionedTextSpan UseSlideHeightClip(PptxPositionedTextSpan span) => span with
            {
                Run = span.Run with { ClipY = 0d, ClipHeight = document.SlideHeightPoints }
            };

            async ValueTask<PptxPositionedTextSpan> CreateEllipsisOverflowMarkerAsync(PptxPositionedTextSpan anchor, bool standalone = false)
            {
                const string ellipsis = "…";
                await advanceEstimator.PrepareAsync(anchor.Run.FontFamily, anchor.Run.Bold, anchor.Run.Italic, ellipsis).ConfigureAwait(false);
                double width = PptxTextMetricRules.MinimumWidth(
                    advanceEstimator.Measure(ellipsis, anchor.Run.FontSize, anchor.Run.FontFamily, anchor.Run.Bold, anchor.Run.Italic, anchor.Run.CharacterSpacing, anchor.Run.KerningEnabled));
                TextRun run = anchor.Run with
                {
                    Text = ellipsis,
                    X = standalone ? anchor.FrameTextX : anchor.EndX,
                    Width = width,
                    PreventCoalesce = true,
                    HighlightPaint = null,
                    Underline = false,
                    Strike = false,
                    DoubleStrike = false,
                    Outline = null
                };

                return anchor with
                {
                    SourceRun = standalone ? null : anchor.SourceRun,
                    SourceRunIndex = standalone ? null : anchor.SourceRunIndex,
                    SpanIndex = standalone ? 0 : anchor.LineSpanCount,
                    LineSpanCount = standalone ? 1 : anchor.LineSpanCount + 1,
                    Run = run,
                    EndX = run.X + width,
                    Atoms = BuildTextAtoms(run, advanceEstimator, PptxTextAtomKind.Word),
                    GlyphSpan = BuildGlyphSpan(run, advanceEstimator, 0d)
                };
            }
        }
    }

    private static TextRun PlaceTextClip(TextRun run, PptxTextFrameModel frame, PptxDocument document)
    {
        // Source frames describe local crop axes; the paint primitive accepts a
        // physical rectangle for rotated text. Resolve that contract here when
        // the transformed crop is still exactly a rectangle. Oblique source
        // clipping retains its existing fallback rather than enlarging a polygon.
        // An explicit bodyPr rotation rotates only the glyphs. A shape's
        // writing mode exchanges the crop axes as well as the flow axes.
        var bounds = frame.Bounds;
        if (frame.TableRowIndex.HasValue &&
            frame.Orientation is (PptxTextOrientation.Vertical or PptxTextOrientation.Vertical270) &&
            frame.BodyProperties.RotationDegrees.GetValueOrDefault() == 0d)
        {
            // Vertical cell flow swaps width and height around the cell center.
            // The glyph transform already positions the text in the physical
            // cell, so both paint and links need that cell's unswapped clip.
            double cellHeight = OoxUnits.EmuToPoints(bounds.Height);
            TryIntersectWithSlideBounds(OoxUnits.EmuToPoints(bounds.X),
                document.SlideHeightPoints - OoxUnits.EmuToPoints(bounds.Y) - cellHeight,
                OoxUnits.EmuToPoints(bounds.Width), cellHeight, document,
                out double cellX, out double cellY, out double clipWidth, out double clipHeight);
            return run with { ClipX = cellX, ClipY = cellY, ClipWidth = clipWidth, ClipHeight = clipHeight };
        }

        if (!frame.TableRowIndex.HasValue)
        {
            double writingModeRotation = ShapeWritingModeClipRotation(bounds, frame.Orientation);
            if (writingModeRotation != 0d)
            {
                // The writing frame shares the default text rotation and keeps its
                // inset edges in reading order even when the shape is reflected.
                bounds = bounds with
                {
                    RotationDegrees = DefaultShapeTextRotationDegrees(bounds) + writingModeRotation,
                    FlipHorizontal = false,
                    FlipVertical = false
                };
            }
        }
        double frameHeight = OoxUnits.EmuToPoints(bounds.Height);
        var matrix = ShapeTransformMatrix(OoxUnits.EmuToPoints(bounds.X),
            document.SlideHeightPoints - OoxUnits.EmuToPoints(bounds.Y) - frameHeight,
            OoxUnits.EmuToPoints(bounds.Width), frameHeight, bounds);
        if (matrix == (1d, 0d, 0d, 1d, 0d, 0d)) return run;
        const double roundoff = 1e-12;
        bool rectangle = Math.Abs(matrix.B) < roundoff && Math.Abs(matrix.C) < roundoff ||
            Math.Abs(matrix.A) < roundoff && Math.Abs(matrix.D) < roundoff;
        if (!rectangle) return run;
        bool localX = frame.BodyProperties.ClipsTextHorizontally;
        bool localY = ClipsTextVerticalOverflow(frame.BodyProperties.VerticalOverflow) || frame.TableRowIndex.HasValue;
        if (!localX && !localY) return run; // A slide viewport already uses physical coordinates.

        double determinant = matrix.A * matrix.D - matrix.B * matrix.C;
        var inverse = (matrix.D / determinant, -matrix.B / determinant, -matrix.C / determinant, matrix.A / determinant,
            (matrix.C * matrix.F - matrix.D * matrix.E) / determinant,
            (matrix.B * matrix.E - matrix.A * matrix.F) / determinant);
        var viewport = TransformedRectangleBounds(new PdfRectangle(0, 0, document.SlideWidthPoints, document.SlideHeightPoints), inverse);
        // Overflow on an unconstrained source axis must cover the inverse slide
        // viewport, not the old unrotated page extent on that axis.
        var local = new PdfRectangle(localX ? run.ClipX : viewport.X, localY ? run.ClipY : viewport.Y,
            localX ? run.ClipWidth : viewport.Width, localY ? run.ClipHeight : viewport.Height);
        var physical = TransformedRectangleBounds(local, matrix);
        TryIntersectWithSlideBounds(physical.X, physical.Y, physical.Width, physical.Height, document,
            out double x, out double y, out double width, out double height);
        return run with { ClipX = x, ClipY = y, ClipWidth = width, ClipHeight = height };
    }

}
