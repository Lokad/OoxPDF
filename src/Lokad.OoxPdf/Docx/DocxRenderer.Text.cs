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
    private const double SyntheticBoldTextShiftPoints = 0.35d;

    private static bool RenderTextEmissionSegment(
        DocxTextEmissionSegment segment,
        PdfGraphicsBuilder graphics,
        DocxMarkupContext markupContext,
        CancellationToken cancellationToken,
        double? checkBelow,
        TableTextClip? textClip,
        PdfRectangle? paper)
    {
        DocxTextRun style = segment.StyleRun;
        bool ShouldUseWordCompatibleRevisionDecorationProfile()
        {
            return UsesWordCompatibleAllMarkupTextProfile(markupContext) &&
                HasTextContentRevision(segment.StyleRun);
        }

        RgbColor color = ResolvePaintedRevisionColor(segment, markupContext);
        if (segment.TabLeader is { } leaderPaint)
            PaintTabLeader(graphics, segment.X, segment.FontSize, segment.FontScale, leaderPaint);
        if (segment.Role == DocxTextSegmentRole.JustificationSpace)
        {
            if (segment.Resource is { } spaceResource)
                DrawRunGlyphText(graphics, spaceResource, segment.Text, segment.X, segment.BaselineY, color,
                    DocxTextEmissionPlanner.CreateForEmissionSegment(segment), segment.SyntheticItalic);
            return false;
        }
        if (segment.FallbackFace is { } fallback)
        {
            DrawFallbackTextEmissionSegment(segment, fallback, graphics, color, cancellationToken);
            return false;
        }

        DocxRunFontResource? resource = segment.Resource;
        if (resource is null)
        {
            return false;
        }

        if (!segment.IsTerminalLineSpace)
        {
            OpenTypeFont font = resource.Embedded.Font;
            RenderRunBackground(style, DocxLineMetrics.MeasureWindowsAscender(font, segment.FontSize), DocxLineMetrics.MeasureWindowsDescender(font, segment.FontSize), segment.X, segment.Width, segment.BaselineY, graphics);
        }

        DocxTextEmissionPlan plan = DocxTextEmissionPlanner.CreateForEmissionSegment(
            style,
            segment.FontSize,
            segment.PdfCharacterSpacing,
            segment.PdfCharacterSpacingSource,
            segment.CompensatePdfCharacterSpacing,
            segment.IsTerminalLineSpace,
            segment.FontScale);
        var glyphProbe = textClip?.CreateGlyphProbe(resource.Embedded, segment, plan, cancellationToken);
        Func<bool>? hasInkOutsidePaper = null;
        if (glyphProbe is null && !segment.IsTerminalLineSpace && (checkBelow.HasValue || paper.HasValue))
        {
            var face = resource.Embedded.Font;
            double scale = face.UnitsPerEm > 0 ? WrittenPoint(plan.PdfFontSize) / face.UnitsPerEm : 0d;
            double baseline = WrittenPoint(segment.BaselineY);
            double bottom = paper?.Y ?? checkBelow ?? double.NegativeInfinity;
            double top = paper is { } vertical ? vertical.Y + vertical.Height : double.PositiveInfinity;
            double left = paper?.X ?? double.NegativeInfinity;
            double right = paper is { } horizontal ? horizontal.X + horizontal.Width : double.PositiveInfinity;
            double shear = segment.SyntheticItalic ? PdfGraphicsBuilder.SyntheticItalicShear : 0d;
            double boldShift = segment.SyntheticBold ? SyntheticBoldTextShiftPoints : 0d;
            double horizontalScale = scale * plan.HorizontalScale;
            double laidOutLeft = segment.X + Math.Min(0d, face.Bounds.XMin + shear * face.Bounds.YMin) * horizontalScale;
            double laidOutRight = segment.X + segment.Width + Math.Max(0d, face.Bounds.XMax + shear * face.Bounds.YMax) *
                horizontalScale + boldShift;
            const double tolerance = .000001d;
            // Use the layout and font extents to select edge runs. The warning uses positioned glyph ink.
            if (scale > 0d && (baseline + Math.Min(0d, face.Bounds.YMin) * scale < bottom - tolerance ||
                baseline + Math.Max(0d, face.Bounds.YMax) * scale > top + tolerance ||
                laidOutLeft < left || laidOutRight > right))
            {
                bool clipped = false;
                glyphProbe = ObserveGlyphInk(resource.Embedded, segment, plan, cancellationToken, (paint, _, _) => clipped =
                    paint is { } bounds && (bounds.Y + bounds.Height < bottom - tolerance || bounds.Y > top + tolerance ||
                        bounds.X + bounds.Width < left - tolerance || bounds.X > right + tolerance));
                hasInkOutsidePaper = () => clipped;
            }
        }
        DrawRunGlyphText(graphics, resource, segment.Text, segment.X, segment.BaselineY, color, plan, segment.SyntheticItalic,
            glyphProbe);
        if (!segment.IsTerminalLineSpace && segment.SyntheticBold)
        {
            graphics.BeginActualText(sourceCodePoint: null);
            DrawRunGlyphText(graphics, resource, segment.Text, segment.X + SyntheticBoldTextShiftPoints,
                segment.BaselineY, color, plan, segment.SyntheticItalic);
            graphics.EndActualText();
        }

        if (!segment.IsTerminalLineSpace)
        {
            bool useWordCompatibleRevisionDecorationProfile = ShouldUseWordCompatibleRevisionDecorationProfile();
            RgbColor decorationColor = color;
            double ResolveRevisionDecorationWidth()
            {
                if (!useWordCompatibleRevisionDecorationProfile || segment.Role != DocxTextSegmentRole.Text ||
                    !HasInsertionLikeRevisionKind(segment.StyleRun) ||
                    segment.Text.EnumerateRunes().Count() > 8)
                {
                    return segment.Width;
                }
        
                return Math.Max(0d, segment.Width - WordCompatibleAllMarkupShortInsertionDecorationWidthInsetPoints);
            }

            double decorationWidth = ResolveRevisionDecorationWidth();
            RenderTextDecorations(
                style,
                resource.Embedded,
                segment.Text,
                segment.X,
                decorationWidth,
                segment.FontSize,
                segment.BaselineY,
                decorationColor,
                plan,
                useWordCompatibleRevisionDecorationProfile,
                graphics);
        }

        return hasInkOutsidePaper?.Invoke() == true;
    }

    private static DocxRunFontResource? ResolveFontResource(DocxTextRun run, DocxFontResources fontResources)
    {
        return (fontResources.RunResources.TryGetValue(run, out DocxRunFontResource? resource) ||
            run.FittedRun is { } fit && fontResources.RunResources.TryGetValue(fit.Source, out resource))
            ? resource
            : fontResources.Fallback;
    }

    private static PdfRectangle? RenderInlineImage(
        DocxInlineImageLayout image,
        PdfGraphicsBuilder graphics,
        List<PdfImageResource> pageImages,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken,
        Dictionary<string, PdfImageXObject?> imageCache,
        ref int imageIndex, DocxFontResources fontResources, DocxMarkupContext markupContext,
        PictureNavigation navigation)
    {
        cancellationToken.ThrowIfCancellationRequested();
        // A resolved rotation uses the whole paragraph line frame.
        var frame = new PdfRectangle(image.X, image.Y, image.Width, image.Height);
        PdfRectangle? rotatedFrame = ResolveInlineRotatedPictureFrame(image, frame);
        bool usesRotatedLineFrame = rotatedFrame.HasValue;
        bool clipped = !usesRotatedLineFrame && image.ClipBounds.HasValue;
        PdfRectangle? emittedFrame = null;
        if (clipped) graphics.SaveState();
        try
        {
            if (clipped && image.ClipBounds is { } clip) graphics.ClipRectangle(clip.X, clip.Y, clip.Width, clip.Height);
            if (RenderImage(image.Image, frame, rotatedFrame, graphics, pageImages,
                diagnosticSink, image.PageIndex, cancellationToken, imageCache, ref imageIndex, out var paintedFrame,
                image.LineFrame, svgTextFonts: fontResources.SvgTextFonts))
            {
                navigation.RecordInline(image, paintedFrame, clipped, usesRotatedLineFrame);
                emittedFrame = paintedFrame;
            }
        }
        finally { if (clipped) graphics.RestoreState(); }
        // Review ink sits outside the picture clip, within its container's clip.
        RenderInsertedPictureIndicator(image, fontResources, graphics, markupContext);
        return emittedFrame;
    }

    private static PdfRectangle? ResolveInlineRotatedPictureFrame(DocxInlineImageLayout image, PdfRectangle frame) =>
        image.LineFrame is { IsUsable: true } ? ResolveRotatedPictureFrame(image.Image, frame) : null;

    private static void RenderInsertedPictureIndicator(DocxInlineImageLayout image, DocxFontResources fonts,
        PdfGraphicsBuilder graphics, DocxMarkupContext context)
    {
        if (!UsesWordCompatibleAllMarkupTextProfile(context) || image.Image.RotationDegrees != 0d ||
            image.Width <= 0d || image.Image.SourceRunStyle is not { } style) return;
        var owner = image.Image.Revisions.FirstOrDefault(revision => revision.Kind == DocxRevisionKind.Insertion);
        if (owner is null || !TryResolveReviewAuthorColor(owner, context, out var color)) return;
        double size = style.EffectiveProperties.FontSize * ResolveTextEmissionFontScale(context);
        if (fonts.TextMeasurer is { } measurer && measurer.TryGetUnderlineRuleMetrics(style, out double positionEm, out double thicknessEm))
        {
            double thickness = ResolveDecorationThickness(thicknessEm * size, true);
            double y = image.Y + positionEm * size;
            graphics.SetFillRgb(color.Red, color.Green, color.Blue);
            graphics.FillRectangle(image.X, y - thickness / 2d, image.Width, thickness);
        }
        else
            RenderFallbackTextDecorations(style with { Underline = true, UnderlineValue = "single", UnderlineColorHex = null,
                Strike = false, DoubleStrike = false }, image.X, image.Width, size, image.Y, color, graphics);
    }

    private static void AddEmissionSegmentWithFontFallback(
        List<DocxTextEmissionSegment> emissionSegments,
        DocxTextEmissionSegment segment,
        DocxFontResources fontResources,
        CancellationToken cancellationToken)
    {
        if (segment.IsTerminalLineSpace ||
            string.IsNullOrEmpty(segment.Text) ||
            !(fontResources.FallbackChains.TryGetValue(segment.StyleRun, out IReadOnlyList<DocxFallbackFontEntry>? chain) ||
                segment.StyleRun.FittedRun is { } fit && fontResources.FallbackChains.TryGetValue(fit.Source, out chain)) ||
            chain.Count <= 1)
        {
            emissionSegments.Add(segment);
            return;
        }

        var fonts = new OpenTypeFont?[chain.Count];
        for (int i = 0; i < chain.Count; i++)
        {
            fonts[i] = chain[i].Font;
        }

        IReadOnlyList<FontCoverageSpan> spans = FontCoverageFallback.SplitByCoverage(segment.Text, fonts, cancellationToken);
        bool needsFallback = false;
        foreach (FontCoverageSpan span in spans)
        {
            if (span.FontIndex > 0)
            {
                needsFallback = true;
                break;
            }
        }

        if (!needsFallback)
        {
            emissionSegments.Add(segment);
            return;
        }

        IDocxTextMeasurer? measurer = fontResources.TextMeasurer;
        if (measurer is null)
        {
            emissionSegments.Add(segment);
            return;
        }

        var measuredSpans = new (string Text, double Width)[spans.Count];
        double total = 0d;
        for (int i = 0; i < spans.Count; i++)
        {
            FontCoverageSpan span = spans[i];
            string text = segment.Text.Substring(span.Start, span.Length);
            double width = measurer.MeasureText(segment.StyleRun, text, segment.FontSize);
            measuredSpans[i] = (text, width);
            total += width;
        }

        if (total <= 0d)
        {
            emissionSegments.Add(segment);
            return;
        }

        bool italic = segment.StyleRun.EffectiveProperties.Italic;
        double scale = segment.Width / total;
        double x = segment.X;
        for (int i = 0; i < spans.Count; i++)
        {
            FontCoverageSpan span = spans[i];
            DocxFallbackFontEntry entry = span.FontIndex < 0 ? chain[0] : chain[span.FontIndex];
            var (text, width) = measuredSpans[i];
            double spanWidth = i == spans.Count - 1 ? segment.X + segment.Width - x : width * scale;
            emissionSegments.Add(segment with
            {
                Text = text,
                Resource = entry.Resource,
                X = x,
                Width = spanWidth,
                SyntheticBold = ShouldApplySyntheticBold(segment.StyleRun, entry.Resource),
                SyntheticItalic = italic && !entry.Resource.Resolution.Italic,
                SourceTextOffsetInRun = segment.SourceTextOffsetInRun + span.Start
            });
            x += spanWidth;
        }
    }

    private static IReadOnlyList<DocxTextEmissionSegment> CreateTextEmissionSegments(
        DocxTextLineLayout line,
        DocxFontResources fontResources,
        DocxPageNumber pageNumber,
        int pageCount,
        double fontScale,
        double baselineOffsetY,
        double xOffset,
        bool useWordCompatibleTextProfile,
        CancellationToken cancellationToken = default,
        RgbColor? background = null,
        bool includePaintOnlySegments = false)
    {
        cancellationToken.ThrowIfCancellationRequested();
        IReadOnlyList<DocxTextSegmentLayout> segments = line.Segments.Count == 0
            ? [new DocxTextSegmentLayout(line.Text, line.StyleRun, line.X, line.Width, null, 0d, 0d, DocxTextStateCharacterSpacingSource.None, true, -1, 0, DocxTextSegmentRole.Text)]
            : line.Segments;
        DocxTextSegmentLayout? terminalSource = FindTerminalSpaceSource(line, segments);
        DocxRunFontResource? terminalResource = null;
        PdfFallbackFontResource? terminalFallback = null;
        if (terminalSource is not null)
        {
            terminalResource = ResolveFontResource(terminalSource.StyleRun, fontResources);
            if (line.EmitsTerminalParagraphMark)
            {
                fontResources.FallbackFaces.TryGetValue(terminalSource.StyleRun, out terminalFallback);
            }
        }

        bool measureTerminalAdvance = (terminalResource is not null || terminalFallback is not null) &&
            ShouldUseWordCompatibleAllMarkupEmittedTerminalAdvance(segments, line, fontScale, useWordCompatibleTextProfile);
        double terminalTextEnd = double.NegativeInfinity;
        var emissionSegments = new List<DocxTextEmissionSegment>(segments.Count + 1);
        double substitutedFieldXAdjustment = 0d;
        foreach (DocxTextSegmentLayout segment in segments)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (segment.Role == DocxTextSegmentRole.JustificationSpace)
            {
                if (includePaintOnlySegments && ResolveFontResource(segment.StyleRun, fontResources) is { } spaceResource &&
                    CanEmitBlankJustificationSpace(spaceResource.Embedded))
                {
                    emissionSegments.Add(new DocxTextEmissionSegment(segment.Text, segment.StyleRun, spaceResource,
                        ResolveRunTextColor(segment.StyleRun.EffectiveProperties, background),
                        segment.X + xOffset + substitutedFieldXAdjustment, GetSegmentBaselineY(segment, line.BaselineY) - baselineOffsetY,
                        0d, ResolveTextEmissionSegmentFontSize(segment, line, fontScale),
                        0d, DocxTextStateCharacterSpacingSource.None, false, false, false, false,
                        segment.SourceTextRunIndex, segment.SourceTextOffsetInRun, segment.Role, FontScale: fontScale));
                }
                continue;
            }

            DocxRunFontResource? resource = ResolveFontResource(segment.StyleRun, fontResources);
            PdfFallbackFontResource? fallbackFace = null;
            if (resource is null)
            {
                fontResources.FallbackFaces.TryGetValue(segment.StyleRun, out fallbackFace);
            }

            if (resource is null && fallbackFace is null)
            {
                continue;
            }

            int firstEmission = emissionSegments.Count;
            double fontSize = ResolveTextEmissionSegmentFontSize(segment, line, fontScale);
            double baselineY = GetSegmentBaselineY(segment, line.BaselineY) - baselineOffsetY;
            int partSourceTextOffset = segment.SourceTextOffsetInRun;
            foreach (DocxTextEmissionPart part in DocxTextEmissionPlanner.SplitOfficeTextOperationParts(segment, fontSize, fontResources.TextMeasurer))
            {
                double partX = part.X + xOffset;
                if (measureTerminalAdvance)
                {
                    // The Review terminal uses the original part and base face, before
                    // counter substitution, shifting, and coverage fallback.
                    double advance = part.Width;
                    if (resource is not null)
                    {
                        var plan = DocxTextEmissionPlanner.CreateForEmissionSegment(
                            segment.StyleRun, fontSize, segment.PdfCharacterSpacing, segment.PdfCharacterSpacingSource,
                            segment.CompensatePdfCharacterSpacing, isTerminalLineSpace: false, fontScale);
                        advance = DocxTextEmissionPlanner.MeasureAdvanceProfile(part.Text, resource.Embedded, part.Width, plan).PlannedEmittedAdvance;
                    }
                    terminalTextEnd = Math.Max(terminalTextEnd, partX + advance);
                }

                int currentPartSourceTextOffset = partSourceTextOffset;
                partSourceTextOffset += part.Text.Length;
                DocxEffectiveRunProperties emissionEffective = segment.StyleRun.EffectiveProperties;
                RgbColor textColor = ResolveTextEmissionColor(
                    segment.StyleRun,
                    useWordCompatibleTextProfile,
                    ResolveRunTextColor(emissionEffective, background), segment.Role);
                string emittedText = DocxFieldText.Resolve(segment.StyleRun, part.Text, pageNumber, pageCount);
                double emittedWidth = ResolveSubstitutedFieldEmissionWidth(part.Text, emittedText, segment.StyleRun, fontSize, fontResources.TextMeasurer, part.Width);
                AddEmissionSegmentWithFontFallback(emissionSegments, new DocxTextEmissionSegment(
                    emittedText,
                    segment.StyleRun,
                    resource,
                    textColor,
                    partX + substitutedFieldXAdjustment,
                    baselineY,
                    emittedWidth,
                    fontSize,
                    segment.PdfCharacterSpacing,
                    segment.PdfCharacterSpacingSource,
                    segment.CompensatePdfCharacterSpacing,
                    resource is not null && ShouldApplySyntheticBold(segment.StyleRun, resource),
                    resource is not null && emissionEffective.Italic && !resource.Resolution.Italic,
                    IsTerminalLineSpace: false,
                    segment.SourceTextRunIndex,
                    currentPartSourceTextOffset,
                    segment.Role,
                    FallbackFace: fallbackFace,
                    FontScale: fontScale), fontResources, cancellationToken);
                substitutedFieldXAdjustment += emittedWidth - part.Width;
            }
            if (includePaintOnlySegments && segment.TabLeader is { } leader && emissionSegments.Count > firstEmission)
            {
                emissionSegments[firstEmission] = emissionSegments[firstEmission] with
                {
                    TabLeader = ResolveTabLeaderPaint(leader, fontResources, line.BaselineY - baselineOffsetY, background)
                };
            }
        }

        if (terminalSource is { } terminal && (terminalResource is not null || terminalFallback is not null))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (double.IsNegativeInfinity(terminalTextEnd))
            {
                var lastPositioned = segments.Last(segment => segment.Role != DocxTextSegmentRole.JustificationSpace);
                terminalTextEnd = lastPositioned.X + lastPositioned.Width + xOffset;
            }
            if (line.InlineObjectEndOffsetX is double objectEnd)
            {
                terminalTextEnd = Math.Max(terminalTextEnd, line.X + objectEnd + xOffset);
            }

            DocxEffectiveRunProperties effective = terminal.StyleRun.EffectiveProperties;
            RgbColor color = ResolveRunTextColor(effective, background);
            if (!line.EmitsTerminalParagraphMark)
            {
                color = ResolveTextEmissionColor(terminal.StyleRun, useWordCompatibleTextProfile, color, terminal.Role);
            }

            emissionSegments.Add(new DocxTextEmissionSegment(
                " ",
                terminal.StyleRun,
                terminalResource,
                color,
                terminalTextEnd,
                GetSegmentBaselineY(terminal, line.BaselineY) - baselineOffsetY,
                0d,
                ResolveTerminalLineSpaceFontSize(terminal, line, fontScale, useWordCompatibleTextProfile),
                PdfCharacterSpacing: 0d,
                PdfCharacterSpacingSource: DocxTextStateCharacterSpacingSource.TerminalLineSpace,
                CompensatePdfCharacterSpacing: true,
                SyntheticBold: false,
                SyntheticItalic: terminalResource is not null && effective.Italic && !terminalResource.Resolution.Italic,
                IsTerminalLineSpace: true,
                terminal.SourceTextRunIndex,
                terminal.SourceTextOffsetInRun + terminal.Text.Length,
                terminal.Role,
                FallbackFace: terminalFallback,
                FontScale: fontScale));
        }

        return emissionSegments;
    }

    private static DocxTabLeaderPaint ResolveTabLeaderPaint(DocxTabLeader leader, DocxFontResources fontResources,
        double baseline, RgbColor? background) =>
        new(leader, ResolveFontResource(leader.Run, fontResources)?.Embedded.Font, baseline,
            ResolveRunTextColor(leader.Run.EffectiveProperties, background));

    private static void PaintTabLeader(PdfGraphicsBuilder graphics, double fieldX, double fallbackSize,
        double fontScale, DocxTabLeaderPaint paint)
    {
        var (leader, font, lineBaseline, color) = paint;
        double nominalSize = leader.Run.EffectiveProperties.FontSize;
        double fontSize = nominalSize > 0d ? DocxVerticalAlignMetrics.ResolveFontSize(nominalSize, leader.Run) * fontScale : fallbackSize;
        double baseline = lineBaseline + DocxVerticalAlignMetrics.ResolveBaselineOffset(nominalSize, leader.Run) * fontScale;
        bool roundDots = leader.Glyph == '.';
        double width = leader.Width;
        // The tab run supplies the glyph advance and its ink position. Paint
        // the marks without adding any text or navigation to the following field.
        double pitch = .25d * fontSize, inkWidth = .1d * fontSize, inkHeight = inkWidth;
        double centerX = pitch / 2d, centerY = inkHeight / 2d;
        ushort glyph = font?.MapCodePoint(leader.Glyph) ?? 0;
        if (glyph != 0 && font is not null &&
            font.TryGetGlyphBounds(glyph, out var bounds) && bounds.XMin < bounds.XMax && bounds.YMin < bounds.YMax)
        {
            double units = fontSize / font.UnitsPerEm;
            pitch = font.GetAdvanceWidth(glyph) * units;
            inkWidth = (bounds.XMax - bounds.XMin) * units;
            inkHeight = (bounds.YMax - bounds.YMin) * units;
            centerX = (bounds.XMin + bounds.XMax) * .5d * units;
            centerY = (bounds.YMin + bounds.YMax) * .5d * units;
        }
        else if (!roundDots)
        {
            return;
        }

        double weight = roundDots ? Math.Min(inkWidth, inkHeight) : inkHeight;
        double dash = roundDots ? Math.Max(.001d, inkWidth - weight) : inkWidth;
        if (!double.IsFinite(width) || pitch <= 0d || width < pitch || weight < .001d ||
            roundDots && pitch <= dash + weight) return;
        double last = fieldX - pitch + centerX;
        double first = last - (Math.Floor(width / pitch) - 1d) * pitch;
        double y = baseline + centerY;
        if (roundDots && (first - inkWidth / 2d < fieldX - width || last + inkWidth / 2d > fieldX)) return;

        graphics.SaveState();
        if (!roundDots && (first - inkWidth / 2d < fieldX - width || last + inkWidth / 2d > fieldX))
            graphics.ClipRectangle(fieldX - width, y - weight / 2d, width, weight);
        if (!roundDots && pitch <= dash)
        {
            graphics.SetFillRgb(color.Red, color.Green, color.Blue);
            graphics.FillRectangle(first - dash / 2d, y - weight / 2d, last - first + dash, weight);
        }
        else
        {
            graphics.SetStrokeRgb(color.Red, color.Green, color.Blue);
            graphics.SetLineCap(roundDots ? 1 : 0);
            graphics.SetLineWidth(weight);
            graphics.SetLineDash(dash, pitch - dash);
            graphics.MoveTo(first - dash / 2d, y);
            graphics.LineTo(last + dash / 2d, y);
            graphics.StrokeCurrentPath();
        }
        graphics.RestoreState();
    }

    private static bool CanEmitBlankJustificationSpace(PdfEmbeddedFont embedded)
    {
        OpenTypeFont font = embedded.Font;
        ushort glyph = font.MapCodePoint(' ');
        return glyph != 0 && embedded.TryGetEncodedCid(glyph, ' ', out _) &&
            (font.IsEmptyTrueTypeGlyph(glyph) || font.TryGetGlyphBounds(glyph, out var bounds) &&
             (bounds.XMin >= bounds.XMax || bounds.YMin >= bounds.YMax));
    }

    private static RgbColor ResolvePaintedRevisionColor(DocxTextEmissionSegment segment, DocxMarkupContext context)
    {
        if (!UsesWordCompatibleAllMarkupTextProfile(context) ||
            segment.Role == DocxTextSegmentRole.NumberingChange ||
            context.WordReviewAuthorPalette is null) return segment.Color;
        var run = segment.StyleRun;
        DocxRevisionInfo? owner = run.Revision is { Kind: DocxRevisionKind.Insertion or DocxRevisionKind.Deletion } primary
            ? primary : run.Revisions.FirstOrDefault(revision => revision.Kind is DocxRevisionKind.Insertion or DocxRevisionKind.Deletion);
        return owner is not null && TryResolveReviewAuthorColor(owner, context, out var color) ? color : segment.Color;
    }

    private static bool TryResolveReviewAuthorColor(DocxRevisionInfo owner, DocxMarkupContext context, out RgbColor color)
    {
        color = default;
        if (context.WordReviewAuthorPalette is not { } palette ||
            !palette.AuthorSlots.TryGetValue(NormalizeReviewAuthorIdentity(owner.Author), out int slot)) return false;
        var rgb = CommentAuthorStrokePalette[PositivePaletteIndex(slot, CommentAuthorStrokePalette.Length)];
        color = new(rgb.Red, rgb.Green, rgb.Blue);
        return true;
    }

    private static RgbColor ResolveTextEmissionColor(
        DocxTextRun styleRun,
        bool useWordCompatibleTextProfile,
        RgbColor fallbackColor, DocxTextSegmentRole role)
    {
        if (role == DocxTextSegmentRole.NumberingChange)
            return useWordCompatibleTextProfile ? new RgbColor(0, 120, 212) : new RgbColor(0, 0, 255);
        if (!useWordCompatibleTextProfile || !HasTextContentRevision(styleRun))
        {
            return fallbackColor;
        }

        return new RgbColor(
            WordCompatibleAllMarkupReviewStrokeRgb.Red,
            WordCompatibleAllMarkupReviewStrokeRgb.Green,
            WordCompatibleAllMarkupReviewStrokeRgb.Blue);
    }

    private static bool HasRevisionKind(DocxTextRun styleRun, DocxRevisionKind kind)
    {
        return IsRevisionKind(styleRun.Revision, kind) ||
            styleRun.Revisions.Any(revision => IsRevisionKind(revision, kind));
    }

    private static bool HasInsertionLikeRevisionKind(DocxTextRun styleRun)
    {
        return HasRevisionKind(styleRun, DocxRevisionKind.Insertion) ||
            HasRevisionKind(styleRun, DocxRevisionKind.MoveTo);
    }

    // Property revisions retain authored glyph/decorative ink. Their metadata
    // still drives formatting balloons and change bars independently.
    private static bool HasTextContentRevision(DocxTextRun styleRun) =>
        HasInsertionLikeRevisionKind(styleRun) || HasDeletionLikeRevisionKind(styleRun);

    private static bool HasDeletionLikeRevisionKind(DocxTextRun styleRun)
    {
        return HasRevisionKind(styleRun, DocxRevisionKind.Deletion) ||
            HasRevisionKind(styleRun, DocxRevisionKind.MoveFrom);
    }

    private static bool IsRevisionKind(DocxRevisionInfo? revision, DocxRevisionKind kind)
    {
        return revision is not null &&
            revision.Kind == kind;
    }

    private static double ResolveTextEmissionSegmentFontSize(
        DocxTextSegmentLayout segment,
        DocxTextLineLayout line,
        double fontScale)
    {
        // Office A/B (W5-C1 size probe w5-cap1422): a 22pt run prints at full lane-fit scale
        // (16.656), not the 15pt-design cap. Large body text scales uniformly; the cap only
        // ever bound above 15pt design and is removed (terminal spacing keeps its own rule).
        return GetSegmentFontSize(segment, line.FontSize) * fontScale;
    }

    private static double ResolveTerminalLineSpaceFontSize(
        DocxTextSegmentLayout segment,
        DocxTextLineLayout line,
        double fontScale,
        bool useWordCompatibleTextProfile)
    {
        // Spill sizing probes (Word COM references edge-spillsrc-break14/docdef16):
        // emission-appended terminal line spaces resolve at pilcrow size through the
        // style cascade (12pt trailing for a 9pt marker), not at the last layout
        // segment size. Resolved pilcrows retain their size even for large marks;
        // the legacy cap remains only for model-only paragraphs without a mark size.
        double fontSize = (line.SourceParagraph?.ParagraphMarkFontSize ?? GetSegmentFontSize(segment, line.FontSize)) * fontScale;
        return line.SourceParagraph?.ParagraphMarkFontSize is null &&
            ShouldCapWordCompatibleAllMarkupTextFontSize(fontSize, useWordCompatibleTextProfile)
            ? 11d * fontScale
            : fontSize;
    }

    private static DocxTextSegmentLayout? FindTerminalSpaceSource(
        DocxTextLineLayout line,
        IReadOnlyList<DocxTextSegmentLayout> segments)
    {
        if (line.EndsWithIntraTokenBreak || segments.Count == 0)
        {
            return null;
        }
        for (int i = segments.Count - 1; i >= 0; i--)
        {
            DocxTextSegmentLayout segment = segments[i];
            if (segment.Role == DocxTextSegmentRole.JustificationSpace) continue;
            if (line.EmitsTerminalParagraphMark) return segment;
            if (!string.IsNullOrWhiteSpace(segment.Text))
            {
                return char.IsWhiteSpace(segment.Text[^1]) ? null : segment;
            }
        }

        return null;
    }

    private static bool ShouldUseWordCompatibleAllMarkupEmittedTerminalAdvance(
        IReadOnlyList<DocxTextSegmentLayout> segments,
        DocxTextLineLayout line,
        double fontScale,
        bool useWordCompatibleTextProfile)
    {
        return useWordCompatibleTextProfile &&
            segments.Any(segment => segment.Role != DocxTextSegmentRole.JustificationSpace &&
                ShouldCapWordCompatibleAllMarkupTextFontSize(GetSegmentFontSize(segment, line.FontSize) * fontScale, useWordCompatibleTextProfile));
    }

    private static bool ShouldCapWordCompatibleAllMarkupTextFontSize(double fontSize, bool useWordCompatibleTextProfile)
    {
        return useWordCompatibleTextProfile && fontSize > WordCompatibleAllMarkupMaxBodyTextFontSizePoints;
    }

    // RV01: diagnosed fallback emission: background from fallback constants, every
    // rune positioned absolutely with fallback advances, decorations as solid
    // constant-metric rectangles. Terminal spaces draw their space glyph like the
    // embedded path.
    private static void DrawFallbackTextEmissionSegment(
        DocxTextEmissionSegment segment,
        PdfFallbackFontResource fallback,
        PdfGraphicsBuilder graphics,
        RgbColor color,
        CancellationToken cancellationToken)
    {
        if (!segment.IsTerminalLineSpace)
        {
            RenderRunBackground(
                segment.StyleRun,
                segment.FontSize * PdfFallbackFont.AscentEm,
                segment.FontSize * PdfFallbackFont.DescentEm,
                segment.X,
                segment.Width,
                segment.BaselineY,
                graphics);
        }

        DocxTextEmissionPlan plan = DocxTextEmissionPlanner.CreateForEmissionSegment(segment);
        DrawFallbackRunGlyphText(
            graphics,
            fallback,
            segment.Text,
            segment.X,
            segment.BaselineY,
            color,
            plan.PdfFontSize,
            plan.PositioningCharacterSpacing,
            cancellationToken,
            plan.HorizontalScale);

        if (!segment.IsTerminalLineSpace)
        {
            RenderFallbackTextDecorations(
                segment.StyleRun,
                segment.X,
                segment.Width,
                segment.FontSize,
                segment.BaselineY,
                color,
                graphics);
        }
    }

    private static bool RenderTextLine(
        DocxTextLineLayout line,
        PdfGraphicsBuilder graphics,
        DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        DocxPageNumber pageNumber,
        int pageCount,
        CancellationToken cancellationToken,
        RgbColor? background = null,
        double? checkBelow = null,
        MathTableClip? mathClip = null,
        TableTextClip? textClip = null,
        PdfRectangle? paper = null)
    {
        if (DocxInlineLineGeometry.IsNonPaintingSourceCarrier(line)) return false;
        background = ResolveParagraphBackground(line, background);
        if (line.Math is { } math && !line.IsInlineMath)
        {
            PaintMath(math, line.X, line.BaselineY, line.MathScale, graphics, markupContext, cancellationToken, background, mathClip);
            return false;
        }
        RenderMarkupIndicators(line, graphics, fontResources, markupContext, pageNumber, pageCount, cancellationToken);
        double fontScale = ResolveTextEmissionFontScale(markupContext);
        double baselineOffset = ResolveTextEmissionBaselineOffset(markupContext);
        double xOffset = ResolveTextEmissionXOffset(markupContext);
        foreach (var (endOffset, leader) in line.LineEndTabLeaders)
        {
            cancellationToken.ThrowIfCancellationRequested();
            PaintTabLeader(graphics, line.X + endOffset + xOffset, line.FontSize * fontScale, fontScale,
                ResolveTabLeaderPaint(leader, fontResources, line.BaselineY - baselineOffset, background));
        }
        bool hasInkOutside = false;
        foreach (DocxTextEmissionSegment segment in CreateTextEmissionSegments(
            line,
            fontResources,
            pageNumber,
            pageCount,
            fontScale,
            baselineOffset,
            xOffset,
            UsesWordCompatibleAllMarkupTextProfile(markupContext), cancellationToken, background, includePaintOnlySegments: true))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (RenderTextEmissionSegment(segment, graphics, markupContext, cancellationToken, checkBelow, textClip, paper))
            {
                hasInkOutside = true;
                checkBelow = null;
                paper = null;
            }
        }
        if (line.IsInlineMath && line.Math is { } inlineMath)
            PaintMath(inlineMath, line.X + line.InlineMathOffsetX, line.BaselineY, line.MathScale,
                graphics, markupContext, cancellationToken, background, mathClip);
        foreach (var placement in line.InlineMath)
        {
            cancellationToken.ThrowIfCancellationRequested();
            PaintMath(placement.Math, line.X + placement.OffsetX, line.BaselineY, line.MathScale,
                graphics, markupContext, cancellationToken, background, mathClip);
        }
        return hasInkOutside;
    }

    private static void RenderMarkupIndicators(
        DocxTextLineLayout line,
        PdfGraphicsBuilder graphics,
        DocxFontResources fontResources,
        DocxMarkupContext markupContext,
        DocxPageNumber pageNumber,
        int pageCount,
        CancellationToken cancellationToken)
    {
        if (!markupContext.DrawsChangeBars && !markupContext.DrawsCommentMarkers)
        {
            return;
        }

        IReadOnlyList<DocxRevisionInfo> lineRevisions = markupContext.DrawsChangeBars && !UsesWordCompatibleAllMarkupTextProfile(markupContext)
            ? CollectTextLineRevisions(line, markupContext)
            : [];
        if (markupContext.DrawsChangeBars &&
            lineRevisions.Count != 0 &&
            !UsesWordCompatibleAllMarkupTextProfile(markupContext))
        {
            double scaledFontSize = line.FontSize * ResolveTextEmissionFontScale(markupContext);
            double height = Math.Max(6d, line.LineHeight ?? scaledFontSize * 1.2d);
            double baselineY = line.BaselineY - ResolveTextEmissionBaselineOffset(markupContext);
            double y = baselineY - height * 0.25d;
            DocxMarkupBalloonRgb color = ResolveRevisionAuthorColor(lineRevisions);
            graphics.SetFillRgb(color.Red, color.Green, color.Blue);
            graphics.FillRectangle(Math.Max(0d, line.X - 7d), y, 1.5d, height);
        }

        if (line.SourceParagraph is not { } paragraph)
        {
            return;
        }

        if (markupContext.DrawsCommentMarkers && markupContext.IsCommentMarkupVisible(paragraph) &&
            (paragraph.InlineReferences.Any(reference => reference.Kind == DocxRelatedStoryKind.Comment) ||
             UsesWordCompatibleAllMarkupTextProfile(markupContext) && paragraph.SplitComments is not null))
        {
            if (UsesWordCompatibleAllMarkupTextProfile(markupContext))
            {
                RenderWordCompatibleCommentRangeMarkers(line, paragraph, graphics, fontResources, markupContext,
                    pageNumber, pageCount, cancellationToken);
                return;
            }

            double scaledFontSize = line.FontSize * ResolveTextEmissionFontScale(markupContext);
            string label = ResolveCommentMarkerLabel(paragraph);
            double labelFontSize = Math.Max(4.5d, Math.Min(7d, scaledFontSize * 0.55d));
            double markerHeight = Math.Max(6d, labelFontSize + 2d);
            double markerWidth = Math.Max(markerHeight, label.Length * labelFontSize * 0.55d + 3d);
            double markerX = line.X + Math.Max(0d, line.Width) + 2d;
            double baselineY = line.BaselineY - ResolveTextEmissionBaselineOffset(markupContext);
            double markerY = baselineY + markerHeight * 0.15d;
            graphics.SetFillRgb(255, 192, 0);
            graphics.FillRectangle(markerX, markerY, markerWidth, markerHeight);
            graphics.SetStrokeRgb(217, 151, 0);
            graphics.SetLineWidth(0.5d);
            graphics.StrokeRectangle(markerX, markerY, markerWidth, markerHeight);
            if (!ShouldDrawCommentMarkerLabel(markupContext))
            {
                return;
            }

            DocxRunFontResource? labelResource = fontResources.Fallback ??
                line.Segments
                    .Select(segment => ResolveFontResource(segment.StyleRun, fontResources))
                    .FirstOrDefault(resource => resource is not null);
            if (labelResource is not null)
            {
                string glyphHex = labelResource.Embedded.EncodeGlyphHex(DocxTextAdvances.SubstituteUncoveredGlyphs(labelResource.Embedded.Font, label));
                if (glyphHex.Length != 0)
                {
                    graphics.DrawGlyphText(labelResource.Name, labelFontSize, markerX + 1.5d, markerY + 1.4d, 0, 0, 0, glyphHex, italic: false, characterSpacing: 0d, textRenderingMode: 0, strokeRed: 0, strokeGreen: 0, strokeBlue: 0, strokeWidth: 0d);
                }
            }
            else
            {
                // RV01: marker labels without any embedded resource use the first
                // fallback face of the line instead of vanishing.
                PdfFallbackFontResource? fallbackLabel = line.Segments
                    .Select(segment => fontResources.FallbackFaces.TryGetValue(segment.StyleRun, out PdfFallbackFontResource? face) ? face : null)
                    .FirstOrDefault(face => face is not null);
                if (fallbackLabel is not null)
                {
                    DrawFallbackRunGlyphText(graphics, fallbackLabel, label, markerX + 1.5d, markerY + 1.4d,
                        new RgbColor(0, 0, 0), labelFontSize, 0d, cancellationToken);
                }
            }
        }
    }
}
