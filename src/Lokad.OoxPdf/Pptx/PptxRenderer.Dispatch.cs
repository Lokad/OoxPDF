using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    private static IEnumerable<(IReadOnlyList<PptxSceneNode> Nodes, PptxColorMap ColorMap, string? PartName, bool RenderPlaceholders)>
        EnumerateScenePaintSources(PptxSceneSlide slide)
    {
        if (slide.ShowMasterShapes)
            yield return (slide.MasterNodes, slide.MasterColorMap, slide.MasterPartName, false);
        yield return (slide.LayoutNodes, slide.LayoutColorMap, slide.LayoutPartName, false);
        yield return (slide.SlideNodes, slide.SlideColorMap, slide.PartName, true);
    }

    private static bool ShouldRenderSceneNode(PptxSceneNode node, bool renderPlaceholders)
    {
        return node.Kind != PptxSceneNodeKind.Shape || renderPlaceholders || !node.IsPlaceholder;
    }

    private static IEnumerable<PptxSceneNode> EnumerateRenderedSceneNodes(IReadOnlyList<PptxSceneNode> nodes, bool renderPlaceholders)
    {
        foreach (PptxSceneNode node in nodes)
        {
            if (!ShouldRenderSceneNode(node, renderPlaceholders))
                continue;
            yield return node;
            if (node.Kind == PptxSceneNodeKind.Group)
            {
                foreach (PptxSceneNode child in EnumerateRenderedSceneNodes(node.Children, renderPlaceholders))
                    yield return child;
            }
        }
    }

    private static async ValueTask<int> RenderOrderedSceneNodesAsync(
        IReadOnlyList<PptxSceneNode> nodes,
        PptxRenderContext context,
        PdfGraphicsBuilder graphics,
        IReadOnlyDictionary<FontRequest, RenderedFont> fonts,
        List<PdfImageResource> images,
        List<PdfFontResource> chartFonts,
        List<PdfLinkAnnotation> linkAnnotations,
        HashSet<string> reportedHyperlinkIds,
        string? sourcePartName,
        PptxColorMap sourceColorMap,
        int imageIndex,
        GroupTransform transform,
        bool renderPlaceholders,
        CancellationToken cancellationToken,
        ShapeBounds? groupFillBounds = null)
    {
        foreach (PptxSceneNode node in nodes)
        {
            cancellationToken.ThrowIfCancellationRequested();
            PdfGraphicsBuilder.ContentMark contentMark = graphics.MarkContent();
            // Image registrations are appended only when the image is painted.
            int imageCount = images.Count;
            int annotationCount = linkAnnotations.Count;
            try
            {
                if (node.Kind == PptxSceneNodeKind.Chart)
                {
                    BeginSlideNodeClip(context, graphics);
                    cancellationToken.ThrowIfCancellationRequested();
                    // Node-level links go first so chart run links sit above them.
                    AddNodeHyperlinkAnnotation(node, context, sourcePartName, transform, linkAnnotations, reportedHyperlinkIds);
                    await RenderChartFrameAsync(context, graphics, chartFonts, node, transform, linkAnnotations, reportedHyperlinkIds).ConfigureAwait(false);
                    EndSlideNodeClip(graphics);
                }
                else if (node.Kind == PptxSceneNodeKind.Group)
                {
                    AddNodeHyperlinkAnnotation(node, context, sourcePartName, transform, linkAnnotations, reportedHyperlinkIds);
                    XElement? ownFill = PptxSceneBuilder.ReadOwnGroupFill(node.Source);
                    GroupTransform childTransform = transform.Combine(ToGroupTransform(node.GroupTransform));
                    ShapeBounds? childFillBounds = ownFill?.Name.LocalName switch
                    {
                        "gradFill" or "blipFill" => node.Bounds is { Width: > 0, Height: > 0 } bounds
                            ? transform.Apply(ToShapeBounds(bounds)) : null,
                        null or "grpFill" => groupFillBounds,
                        _ => null
                    };
                    if (ownFill?.Name == DrawingNamespace + "gradFill" &&
                        childFillBounds is { HasTransform: false } &&
                        OoxXml.ReadOptionalLong(ownFill.Element(DrawingNamespace + "lin"), "ang", 0L) % 5400000L == 0L)
                    {
                        childFillBounds = MeasureGroupGradientContentBounds(node.Children, childTransform, cancellationToken)
                            ?? childFillBounds;
                    }
                    imageIndex = await RenderOrderedSceneNodesAsync(
                        node.Children,
                        context,
                        graphics,
                        fonts,
                        images,
                        chartFonts,
                        linkAnnotations,
                        reportedHyperlinkIds,
                        sourcePartName,
                        sourceColorMap,
                        imageIndex,
                        childTransform,
                        renderPlaceholders,
                        cancellationToken,
                        childFillBounds).ConfigureAwait(false);
                }
                else
                {
                    RenderOrderedLeafNode(
                        node,
                        context,
                        graphics,
                        fonts,
                        images,
                        linkAnnotations,
                        reportedHyperlinkIds,
                        sourcePartName,
                        sourceColorMap,
                        ref imageIndex,
                        transform,
                        renderPlaceholders,
                        cancellationToken,
                        groupFillBounds);
                }
            }
            catch (Exception ex) when (IsRecoverableNodeRenderException(ex))
            {
                graphics.TruncateContent(contentMark);
                images.RemoveRange(imageCount, images.Count - imageCount);
                linkAnnotations.RemoveRange(annotationCount, linkAnnotations.Count - annotationCount);
                EmitNodeRenderFailureDiagnostic(node, ex);
            }
        }

        return imageIndex;

        // Q02: preserve the failure category (exception type only, never the message,
        // which can carry document text) so repeated failures stay triageable without
        // leaking content. Budget and cancellation failures never reach here: they are
        // outside the recoverable whitelist below and abort the conversion.
        void EmitNodeRenderFailureDiagnostic(PptxSceneNode node, Exception cause)
        {
            context.DiagnosticSink?.Invoke(new OoxPdfDiagnostic(
                "PPTX_NODE_RENDER_FAILED",
                OoxPdfSeverity.Warning,
                "PPTX node rendering failed and the node was ignored while rendering continued. Cause: " + cause.GetType().Name + ".",
                sourcePartName ?? context.SceneSlide.PartName,
                PageIndex: null,
                SlideIndex: context.SlideNumber,
                Feature: node.Kind.ToString(),
                Fallback: "Ignored"));
        }

        bool IsRecoverableNodeRenderException(Exception exception) =>
            exception is FormatException or InvalidDataException or NotSupportedException or ArgumentException;
    }

    private static void RenderOrderedLeafNode(
        PptxSceneNode node,
        PptxRenderContext context,
        PdfGraphicsBuilder graphics,
        IReadOnlyDictionary<FontRequest, RenderedFont> fonts,
        List<PdfImageResource> images,
        List<PdfLinkAnnotation> linkAnnotations,
        HashSet<string> reportedHyperlinkIds,
        string? sourcePartName,
        PptxColorMap sourceColorMap,
        ref int imageIndex,
        GroupTransform transform,
        bool renderPlaceholders,
        CancellationToken cancellationToken,
        ShapeBounds? groupFillBounds)
    {
        cancellationToken.ThrowIfCancellationRequested();
        switch (node.Kind)
        {
            case PptxSceneNodeKind.Shape:
                if (ShouldRenderSceneNode(node, renderPlaceholders))
                {
                    PptxSceneBackground? background = node.Shape is { UsesSlideBackgroundFill: true } ? context.Background : null;
                    PptxSceneFillStyle? backgroundFill = background?.OpaqueShapeFill;
                    PptxSceneGradientFill? backgroundGradient = background?.OpaqueShapeGradient;
                    var shapeLinkBounds = backgroundFill is not null || backgroundGradient is not null || HasDrawableShape()
                        ? PaintClippedShape(ref imageIndex, backgroundFill, backgroundGradient)
                        : null;

                    // Node-level links go first so run-level links sit above them.
                    AddNodeHyperlinkAnnotation(node, context, sourcePartName, transform, linkAnnotations, reportedHyperlinkIds, shapeLinkBounds);
                    RenderTextNode(
                        node,
                        context,
                        graphics,
                        fonts,
                        sourceColorMap,
                        renderPlaceholders,
                        linkAnnotations,
                        reportedHyperlinkIds,
                        sourcePartName,
                        cancellationToken);
                }

                break;
            case PptxSceneNodeKind.Connector:
                var connectorLinkBounds = PaintClippedShape(ref imageIndex);
                AddNodeHyperlinkAnnotation(node, context, sourcePartName, transform, linkAnnotations, reportedHyperlinkIds, connectorLinkBounds);
                break;
            case PptxSceneNodeKind.Picture:
                if (TryRenderPicture(
                    node,
                    context,
                    graphics,
                    transform,
                    images,
                    ref imageIndex,
                    sourcePartName))
                {
                    AddNodeHyperlinkAnnotation(node, context, sourcePartName, transform, linkAnnotations, reportedHyperlinkIds);
                }
                break;
            case PptxSceneNodeKind.Table:
                BeginSlideNodeClip(context, graphics);
                ShapeBounds? tableBounds = GetTableFrameBounds(node, transform);
                TableFrameLayout? tableLayout = GetPreparedTableFrameLayout(context, node, tableBounds, sourceColorMap);
                // A zero-height standalone frame can still own a painted table.
                PdfRectangle? tableLinkBounds = tableBounds is { Height: 0 } &&
                    tableLayout is { Width: > 0d, GridHeight: > 0d } && IsStandaloneTableFrame(node, transform)
                    ? new PdfRectangle(tableLayout.X, tableLayout.YTop - tableLayout.GridHeight, tableLayout.Width, tableLayout.GridHeight)
                    : null;
                // Frame-level links go first so cell-run links sit above them.
                AddNodeHyperlinkAnnotation(node, context, sourcePartName, transform, linkAnnotations, reportedHyperlinkIds, tableLinkBounds);
                RenderTableFrame(context, node, graphics, tableBounds, tableLayout, sourcePartName);
                var tableHyperlinkScope = new PptxTextHyperlinkScope(context, sourcePartName, linkAnnotations, reportedHyperlinkIds);
                DrawTextSpansWithFonts(tableLayout?.TextSpans ?? [], graphics, fonts, tableHyperlinkScope, cancellationToken);
                EndSlideNodeClip(graphics);
                break;
            case PptxSceneNodeKind.UnknownGraphicFrame:
                AddNodeHyperlinkAnnotation(node, context, sourcePartName, transform, linkAnnotations, reportedHyperlinkIds);
                RenderUnsupportedGraphicFrame(node, context, sourcePartName);
                break;

        }

        PdfRectangle? PaintClippedShape(ref int nextImageIndex, PptxSceneFillStyle? backgroundFill = null,
            PptxSceneGradientFill? backgroundGradient = null)
        {
            BeginSlideNodeClip(context, graphics);
            PdfRectangle? linkBounds = RenderShape(
                node,
                context,
                graphics,
                transform,
                images,
                context.ImageCache,
                ref nextImageIndex,
                cancellationToken,
                backgroundFill,
                backgroundGradient,
                groupFillBounds,
                sourcePartName);
            EndSlideNodeClip(graphics);
            return linkBounds;
        }

        bool HasDrawableShape()
        {
            return node.Shape is
            {
                Fill.HasFill: true
            } or
            {
                GradientFill.HasGradient: true
            } or
            {
                PatternFill.HasPattern: true
            } or
            {
                PictureFill.HasPicture: true
            } or
            {
                Glow.HasGlow: true
            } or
            {
                OuterShadow.HasShadow: true
            } or
            {
                Line.HasLine: true
            };
        }
    }

    private static void BeginSlideNodeClip(PptxRenderContext context, PdfGraphicsBuilder graphics)
    {
        graphics.SaveState();
        ClipSlideBoundsEvenOdd(context.Document, graphics);
    }

    private static void EndSlideNodeClip(PdfGraphicsBuilder graphics)
    {
        graphics.RestoreState();
    }

    private static void RenderTextNode(
        PptxSceneNode node,
        PptxRenderContext context,
        PdfGraphicsBuilder graphics,
        IReadOnlyDictionary<FontRequest, RenderedFont> fonts,
        PptxColorMap sourceColorMap,
        bool renderPlaceholders,
        List<PdfLinkAnnotation> linkAnnotations,
        HashSet<string> reportedHyperlinkIds,
        string? sourcePartName,
        CancellationToken cancellationToken)
    {
        if (node.TextBody is null)
        {
            return;
        }

        var hyperlinkScope = new PptxTextHyperlinkScope(context, sourcePartName, linkAnnotations, reportedHyperlinkIds);
        var key = new PptxTextSpanMemoKey(node, sourceColorMap, renderPlaceholders);
        if (context.TextSpanMemo is null || !context.TextSpanMemo.TryGetValue(key, out var spans))
            throw new InvalidOperationException("Shape text must be prepared before painting.");
        var sink = context.DiagnosticSink;
        bool clipped = DrawTextSpansWithFonts(spans, graphics, fonts, hyperlinkScope, cancellationToken,
            sink is null ? null : (context.Document.SlideWidthPoints, context.Document.SlideHeightPoints));
        if (clipped)
            sink?.Invoke(new OoxPdfDiagnostic(
                "PPTX_SHAPE_TEXT_CLIPPED",
                OoxPdfSeverity.Warning,
                "Visible shape text extends past a vertical edge of the slide and is clipped.",
                sourcePartName ?? context.SceneSlide.PartName,
                SlideIndex: context.SlideNumber,
                Feature: "shape text",
                Fallback: "Slide clip"));
    }

    private static void RenderUnsupportedGraphicFrame(PptxSceneNode node, PptxRenderContext context, string? sourcePartName)
    {
        string effectivePartName = sourcePartName ?? context.SceneSlide.PartName;
        if (context.DiagnosticSink is null || effectivePartName == context.SceneSlide.PartName || node.IsSmartArtGraphicFrame)
        {
            return;
        }

        context.DiagnosticSink(new OoxPdfDiagnostic(
            "PPTX_UNSUPPORTED_GRAPHIC_FRAME",
            OoxPdfSeverity.Warning,
            "Unsupported PPTX graphic frame was detected and ignored.",
            effectivePartName,
            PageIndex: null,
            SlideIndex: context.SlideNumber,
            Feature: "graphic frame",
            Fallback: "Ignored"));
    }

}

