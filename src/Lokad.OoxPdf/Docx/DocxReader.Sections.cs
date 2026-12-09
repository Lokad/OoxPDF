using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static DocxSectionBreakElement ReadSectionBreak(
        XElement sectionProperties,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        XDocument? settings,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        RelatedStoryPartCache storyCache,
        DocxRevisionInfo? inheritedRevision)
    {
        cancellationToken.ThrowIfCancellationRequested();
        XElement? columns = sectionProperties.Element(WordprocessingNamespace + "cols");
        return new DocxSectionBreakElement(
            ReadPageSettings(
                sectionProperties,
                settings,
                package,
                relationships,
                styles,
                numbering,
                markupMode,
                cancellationToken,
                storyCache),
            DocxSectionBreakTypeExtensions.FromValue((string?)sectionProperties
                .Element(WordprocessingNamespace + "type")
                ?.Attribute(WordprocessingNamespace + "val")),
            (string?)columns?.Attribute(WordprocessingNamespace + "num"),
            (string?)columns?.Attribute(WordprocessingNamespace + "equalWidth"),
            (string?)columns?.Attribute(WordprocessingNamespace + "space"),
            ReadSectionColumns(columns))
        {
            Revisions = MergeRevisionLists(inheritedRevision, ReadPropertyChangeRevisions(sectionProperties))
        };
    }

    private static DocxBodyCharacterMetrics ReadBodyCharacterMetrics(XElement? section, DocxStyleSet styles)
    {
        XNamespace w = WordprocessingNamespace;
        if ((string?)section?.Element(w + "textDirection")?.Attribute(w + "val") is not (null or "lrTb"))
            return default;

        XElement? grid = section?.Element(w + "docGrid");
        string? kind = (string?)grid?.Attribute(w + "type");
        if (kind is null or "default" or "lines")
            return DocxBodyCharacterMetrics.Ordinary;
        if (kind is not ("linesAndChars" or "snapToChars"))
            return default;

        string? spacing = (string?)grid?.Attribute(w + "charSpace");
        int offset = 0;
        if (spacing is not null && !int.TryParse(spacing, NumberStyles.Integer, CultureInfo.InvariantCulture, out offset))
            return default;

        const double characterSpaceUnitsPerPoint = 4096d;
        double tracking = offset / characterSpaceUnitsPerPoint;
        double pitch = NormalCharacterFontSize(styles) + tracking;
        if (!(pitch > 0d))
            return default;

        // snapToChars changes glyph placement beyond adding character spacing.
        return kind == "linesAndChars"
            ? new(true, pitch, tracking, ReadLineGridPitch(grid))
            : new(true, pitch);
    }

    private static IReadOnlyList<DocxSectionColumn> ReadSectionColumns(XElement? columns)
    {
        return columns
            ?.Elements(WordprocessingNamespace + "col")
            .Select(column => new DocxSectionColumn(
                (string?)column.Attribute(WordprocessingNamespace + "w"),
                (string?)column.Attribute(WordprocessingNamespace + "space")))
            .ToArray() ?? [];
    }

    private static double ReadSectionDimension(XElement pageSize, XName name)
    {
        long twips = OoxUnits.ReadSectionTwipsMeasure((string?)pageSize.Attribute(name))
            ?? OoxXml.ParseRequiredLong(pageSize, name, "DOCX");
        return OoxUnits.TwipsToPoints(twips);
    }

    private static double ReadSectionMargin(XElement? margins, XName name, double defaultValue,
        bool allowNegativeMeasure = false)
    {
        if (margins?.Attribute(name) is not { } margin)
            return defaultValue;

        long twips = OoxUnits.ReadSectionTwipsMeasure(margin.Value, allowNegativeMeasure)
            ?? long.Parse(margin.Value, CultureInfo.InvariantCulture);
        return OoxUnits.TwipsToPoints(twips);
    }

    private static List<DocxBodyElement> ReadRelatedStoryBodyElements(
        IEnumerable<XElement> elements,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxNumberingCounters numberingCounters,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxDocumentSettings? documentSettings,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        bool retainBalloonParagraphMark = false,
        Dictionary<XElement, int>? floatingBlocks = null, string? headerPartName = null)
    {
        var bodyElements = new List<DocxBodyElement>();
        var flowFields = new List<DocxComplexFieldState>();
        bool mergeDeletedMarks = !DocxMarkupContext.FromMode(markupMode).IncludesDeletions;
        bool followsOrdinarySeparator = false;
        foreach (var (scopedElement, tableFragments) in EnumerateLogicalTableBlocks(elements, styles, markupMode, cancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();
            bool canConsumeStyleSeparator = followsOrdinarySeparator;
            followsOrdinarySeparator = false;
            XElement element = scopedElement.Element;
            DocxRevisionInfo? inheritedRevision = scopedElement.Revision;
            if (element.Name == WordprocessingNamespace + "p")
            {
                DocxParagraph? paragraph = ReadParagraph(element, styles, numbering, numberingCounters, package, relationships, tableCellStyle: null, inlineReferenceCounters: null, documentSettings: documentSettings, inheritedRevision: inheritedRevision, markupMode: markupMode, cancellationToken: cancellationToken, retainBalloonParagraphMark: retainBalloonParagraphMark,
                    leadingBookmarks: scopedElement.LeadingBookmarks, flowFields: flowFields);
                if (paragraph is not null)
                {
                    if (headerPartName is not null && ReadHeaderMarginTabSource(element, cancellationToken) is { } tab)
                        paragraph = paragraph with { HeaderMarginTab = new(headerPartName, tab.RunIndex, tab.Alignment) };
                    if (ReadStaticPageFrame(element, cancellationToken) is { } frame)
                        paragraph = paragraph with { StaticPageFrame = frame };
                    bool VisibleBreak(XElement source) => IsPageOrColumnBreak(source) && !IsHiddenHardRunBreak(source, styles, null);
                    bool allowStyleSeparator = !retainBalloonParagraphMark && (paragraph.HasStyleSeparator || canConsumeStyleSeparator) &&
                        CanUseStyleSeparatorBoundary(element.Element(WordprocessingNamespace + "pPr"), inheritedRevision,
                            scopedElement.LeadingCommentBoundaries) &&
                        !element.Elements().Any(child => HasVisibleRunBreak(child, VisibleBreak, markupMode));
                    int blockIndex = AppendFlowParagraph(bodyElements, paragraph,
                        mergeDeletedMarks, flowFields, cancellationToken,
                        allowStyleSeparator: allowStyleSeparator && canConsumeStyleSeparator);
                    followsOrdinarySeparator = allowStyleSeparator && paragraph.HasStyleSeparator;
                    BindFloatingDrawingBlocks(element, null, floatingBlocks, blockIndex, cancellationToken);
                }
            }
            else
            {
                flowFields.Clear();
                if (element.Name == WordprocessingNamespace + "tbl")
                {
                    DocxTable? table = ReadTable(scopedElement, styles, numbering, numberingCounters, package, relationships, inlineReferenceCounters: null, documentSettings: documentSettings, markupMode: markupMode, cancellationToken: cancellationToken, fragments: tableFragments);
                    if (table is not null)
                    {
                        if (tableFragments is not { Count: > 1 } &&
                            (table.HasFloatingPosition || documentSettings?.CompatibilityMode == 15))
                        {
                            XName? owner = DocxSourceXml.FindStoredSourceOwner(element, cancellationToken, inlineContent: false)?.Name;
                            bool footer = owner == WordprocessingNamespace + "ftr";
                            if (!table.HasFloatingPosition && footer)
                                table = table with { AllowsCenteredFooterTopBorder = true };
                            else if (table.HasFloatingPosition && (footer || owner == WordprocessingNamespace + "hdr") &&
                                element.Element(WordprocessingNamespace + "tblPr")?.Element(WordprocessingNamespace + "tblpPr") is { } position)
                                table = table with { PagePosition = ReadPageTablePosition(position, allowVerticalMargin: footer) };
                        }
                        BindFloatingDrawingBlocks(element, tableFragments, floatingBlocks, bodyElements.Count, cancellationToken);
                        bodyElements.Add(DocxBodyElementFactory.CreateTable(table));
                    }
                }
            }
        }

        return bodyElements;
    }

    private static (int RunIndex, string Alignment)? ReadHeaderMarginTabSource(XElement paragraph, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        if (paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name != w + "hdr") return null;
        int runIndex = 0;
        (int RunIndex, string Alignment)? candidate = null;
        foreach (XElement run in paragraph.Elements())
        {
            token.ThrowIfCancellationRequested();
            if (run.Name == w + "pPr") continue;
            if (run.Name != w + "r") return null;

            foreach (XElement child in run.Elements())
            {
                token.ThrowIfCancellationRequested();
                if (child.Name == w + "rPr" || child.Name == w + "t") continue;
                string? alignment = OoxXml.TrimXmlToken((string?)child.Attribute(w + "alignment"));
                if (child.Name != w + "ptab" || candidate is not null || child.HasElements ||
                    run.Elements().Any(other => other != child && other.Name != w + "rPr") ||
                    OoxXml.TrimXmlToken(child.Value) != "" ||
                    child.Attributes().Count(attribute => !attribute.IsNamespaceDeclaration) != 3 ||
                    OoxXml.TrimXmlToken((string?)child.Attribute(w + "relativeTo")) != "margin" ||
                    alignment is not ("center" or "right") ||
                    OoxXml.TrimXmlToken((string?)child.Attribute(w + "leader")) != "none")
                    return null;
                candidate = (runIndex, alignment);
            }
            runIndex++;
        }
        return candidate;
    }

    private static DocxInlineDiagramFootprint? ReadInlineDiagramFootprint(XElement run)
    {
        XElement? drawing = run.Element(WordprocessingNamespace + "drawing");
        XElement? inline = drawing?.Element(WordprocessingDrawingNamespace + "inline");
        XElement? graphic = inline?.Element(DrawingNamespace + "graphic")?.Element(DrawingNamespace + "graphicData");
        if ((string?)graphic?.Attribute("uri") != DiagramNamespace.NamespaceName ||
            graphic?.Element(DiagramNamespace + "relIds") is null ||
            drawing!.Elements().Any(other => other != inline) ||
            run.Elements().Any(other => other != drawing && other.Name != WordprocessingNamespace + "rPr"))
            return null;

        XElement? extent = inline!.Element(WordprocessingDrawingNamespace + "extent");
        long width = OoxXml.ReadOptionalLong(extent, "cx", 0);
        long height = OoxXml.ReadOptionalLong(extent, "cy", 0);
        // Keep only the authored occupied frame. Diagram data and paint remain
        // unsupported and are not needed for this layout.
        return width > 0 && height > 0
            ? new(OoxUnits.EmuToPoints(width), OoxUnits.EmuToPoints(height)) : null;
    }

    private readonly record struct RunDrawings(
        IReadOnlyList<DocxInlineImage> Pictures,
        IReadOnlyList<DocxInlineTextBox> TextBoxes,
        IReadOnlyDictionary<XElement, (int Offset, int Order)>? Positions);

    // Inline DrawingML textboxes retain the same drawing order as pictures.
    // Layout can consume the measured frame or keep the existing block fallback.
    private static RunDrawings ReadInlineDrawings(
        XElement run,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxDocumentSettings? documentSettings,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        OoxPdfDocxMarkupMode markupMode,
        DocxRevisionInfo? revision,
        CancellationToken cancellationToken,
        int sourceRunIndex,
        double baselinePositionPoints,
        Action<XElement>? recordSource,
        Action? reportUnsupportedRectangleEffect)
    {
        List<DocxInlineImage>? images = null;
        List<DocxInlineTextBox>? textBoxes = null;
        Dictionary<XElement, (int Offset, int Order)>? positions = null;
        foreach (XElement inline in EnumerateRunOwnedDrawings(run, WordprocessingDrawingNamespace + "inline", cancellationToken))
        {
            cancellationToken.ThrowIfCancellationRequested();
            XElement? shapeOwner = inline.Element(DrawingNamespace + "graphic")?.Element(DrawingNamespace + "graphicData")
                ?.Element(WordprocessingShapeNamespace + "wsp");
            XElement? textBoxContent = shapeOwner?.Element(WordprocessingShapeNamespace + "txbx")?.Element(WordprocessingNamespace + "txbxContent");
            if (textBoxContent is null && ReadDrawingImage(inline, package, relationships, styles.RunThemeColors,
                revision, cancellationToken, useRotatedInlineExtents: documentSettings?.CompatibilityMode == 15) is { } image)
            {
                AddImage(inline, image);
                continue;
            }

            textBoxContent ??= EnumerateDrawingOwnedElements(inline, WordprocessingNamespace + "txbxContent", cancellationToken).FirstOrDefault();
            if (textBoxContent is null)
            {
                if (ReadInlineWpsRectangle(inline, run, styles.RunThemeColors, revision, cancellationToken,
                        out bool rejectedByEffects) is { } rectangle)
                    AddImage(inline, rectangle);
                else if (rejectedByEffects)
                    reportUnsupportedRectangleEffect?.Invoke();
                continue;
            }

            XElement? extent = inline.Element(WordprocessingDrawingNamespace + "extent");
            XElement? textBoxBodyProperties = EnumerateDrawingOwnedElements(inline, WordprocessingShapeNamespace + "bodyPr", cancellationToken)
                .FirstOrDefault();
            var (textBoxStrokeWidthEmuValue, textBoxStrokeColorHex) = ReadTextBoxOutline(inline, textBoxContent, cancellationToken);
            XElement? backingBlip = ReadTextBoxBackingBlip(textBoxContent);
            DocxInlineImage? backingPicture = backingBlip is null ? null :
                ReadDrawingImage(inline, package, relationships, styles.RunThemeColors, revision, cancellationToken, backingBlip);
            var position = (positions ??= ReadRunInlinePositions(run, cancellationToken))[inline];
            bool isDirectTextBox = shapeOwner is not null && textBoxContent.Parent?.Parent == shapeOwner;
            (textBoxes ??= []).Add(new DocxInlineTextBox(
                (string?)extent?.Attribute("cx"),
                (string?)extent?.Attribute("cy"),
                (string?)textBoxBodyProperties?.Attribute("lIns"),
                (string?)textBoxBodyProperties?.Attribute("tIns"),
                (string?)textBoxBodyProperties?.Attribute("rIns"),
                (string?)textBoxBodyProperties?.Attribute("bIns"),
                TextBoxStrokeWidthEmuValue: textBoxStrokeWidthEmuValue,
                TextBoxStrokeColorHex: textBoxStrokeColorHex)
            {
                SourceRunIndex = sourceRunIndex,
                SourceTextOffsetInRun = position.Offset,
                SourceOrderInRun = position.Order,
                Revisions = RevisionList(revision),
                UsesTextBoxShapeAutoFit = isDirectTextBox &&
                    UsesTextBoxShapeAutoFit(textBoxContent, textBoxBodyProperties, inline: true),
                HasFixedTextBoxFlowClip = isDirectTextBox &&
                    HasFixedTextBoxFlowClip(textBoxContent, textBoxBodyProperties),
                BackingFill = ReadTextBoxBacking(textBoxContent, styles.RunThemeColors),
                BackingPicture = backingPicture is { Opacity: > 0d } ? backingPicture : null,
                BodyElements = ReadTextBoxBodyElements(
                    textBoxContent, styles, numbering, documentSettings, package, relationships, markupMode, cancellationToken)
            });
        }

        foreach (XElement shape in EnumerateRunOwnedDrawings(run, run.Descendants().Where(IsVmlImageOwner), cancellationToken))
        {
            DocxInlineImage? image = TryReadInlineVmlArrow(shape, out var arrow, out double width, out double height, cancellationToken)
                ? new DocxInlineImage(width, height, string.Empty, null, null)
                    { InlineArrow = arrow, Revisions = RevisionList(revision) }
                : ReadVmlInlineImage(shape, package, relationships, revision);
            if (image is null)
            {
                continue;
            }

            AddImage(shape, image);
        }

        return new RunDrawings(images is null ? [] : images, textBoxes is null ? [] : textBoxes, positions);

        void AddImage(XElement source, DocxInlineImage image)
        {
            if (baselinePositionPoints != 0d)
            {
                if (source.Name == WordprocessingDrawingNamespace + "inline")
                    image = image with { InlineBaselineOffsetPoints = baselinePositionPoints };
                else if (image is { InlineArrow: null, Bytes.Length: > 0, Crop.IsEmpty: true } &&
                    OoxImageDecoder.IsPngContentType(image.ContentType) &&
                    source.Parent is { } pict && pict.Name == WordprocessingNamespace + "pict" && ReferenceEquals(pict.Parent, run) &&
                    source.Element(VmlNamespace + "imagedata") is not null &&
                    ReadVmlTextBoxStyle(source) is { } style &&
                    (!style.TryGetValue("position", out var placement) || placement.Equals("static", StringComparison.OrdinalIgnoreCase)) &&
                    !style.ContainsKey("rotation") && !style.ContainsKey("flip"))
                    image = image with { VmlExactBaselineOffsetPoints = baselinePositionPoints };
            }
            var position = (positions ??= ReadRunInlinePositions(run, cancellationToken))[source];
            (images ??= []).Add(image with { SourceRunIndex = sourceRunIndex,
                SourceTextOffsetInRun = position.Offset, SourceOrderInRun = position.Order });
            recordSource?.Invoke(source);
        }
    }

    private static DocxInlineImage? ReadInlineWpsRectangle(XElement inline, XElement run,
        IReadOnlyDictionary<string, string>? themeColors, DocxRevisionInfo? revision, CancellationToken token,
        out bool rejectedByEffects)
    {
        XNamespace w = WordprocessingNamespace, wp = WordprocessingDrawingNamespace, wps = WordprocessingShapeNamespace;
        rejectedByEffects = false;
        if (inline.Parent is not { } drawing || drawing.Name != w + "drawing" || !ReferenceEquals(drawing.Parent, run) ||
            DocxSourceXml.FindStoredSourceOwner(run, token, includeFieldResults: true) is not { } paragraph ||
            paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name != w + "body" ||
            BlocksPlainRectangleForBidi(paragraph) ||
            !IsAbsentOrFalseDrawingFlag(inline.Element(wp + "docPr")?.Attribute("hidden")) ||
            inline.Element(wp + "effectExtent") is { } effect && ReadEffectExtent(effect) != (0d, 0d, 0d, 0d))
            return null;

        var extent = inline.Element(wp + "extent");
        long width = OoxXml.ReadOptionalLong(extent, "cx", 0), height = OoxXml.ReadOptionalLong(extent, "cy", 0);
        if (width <= 0 || height <= 0 ||
            ReadPlainWpsRectangle(inline, themeColors, allowsImplicitNoLine: false, allowsPlainBodyProperties: true,
                out bool hasUnsupportedEffects) is not { } rectangle ||
            rectangle.Owner.Elements().Any(child => child.Name != wps + "spPr" && child.Name != wps + "bodyPr" &&
                child.Name != wps + "cNvSpPr"))
            return null;

        if (hasUnsupportedEffects)
        {
            rejectedByEffects = true;
            return null;
        }

        return new DocxInlineImage(OoxUnits.EmuToPoints(width), OoxUnits.EmuToPoints(height), string.Empty, null, null)
            { InlineRectangleFill = rectangle.Fill, Revisions = RevisionList(revision) };
    }

    private static Dictionary<XElement, (int Offset, int Order)> ReadRunInlinePositions(
        XElement run, CancellationToken token)
    {
        var positions = new Dictionary<XElement, (int Offset, int Order)>();
        int textOffset = 0, order = 0;
        foreach (XElement child in run.Elements())
        {
            token.ThrowIfCancellationRequested();
            if (IsComplexFieldMarkupElement(child) || ResolveInlineReferenceKind(child) is not null)
                positions[child] = (textOffset, order);
            foreach (XElement source in child.DescendantsAndSelf())
            {
                token.ThrowIfCancellationRequested();
                if ((source.Name == WordprocessingDrawingNamespace + "inline" || IsVmlImageOwner(source)) &&
                    IsVisibleDrawingPayload(source))
                    positions[source] = (textOffset, order++);
                else if (source.Name == WordprocessingDrawingNamespace + "anchor" &&
                    ReferenceEquals(source.Parent, child) && child.Name == WordprocessingNamespace + "drawing" &&
                    RecordsDrawingSourcePosition(source, token))
                    positions[source] = (textOffset, order);
            }
            textOffset += ReadRunTextChild(child, token).Length;
        }
        return positions;
    }

    private static DocxInlineImage? ReadDrawingImage(
        XElement drawing,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        IReadOnlyDictionary<string, string>? themeColors,
        DocxRevisionInfo? revision, CancellationToken cancellationToken, XElement? backingBlip = null,
        bool useRotatedInlineExtents = false)
    {
        XElement? extent = drawing.Element(WordprocessingDrawingNamespace + "extent");
        if (extent is null)
        {
            return null;
        }
        XElement? previewBlip = backingBlip ?? FindDrawingOwnedBlip(drawing, cancellationToken);
        double opacity = OoxXml.ReadDrawingPictureOpacity(previewBlip, out _);
        string? vectorId = OoxXml.ReadDrawingSvgRelationshipId(previewBlip, cancellationToken);
        string? previewId = (string?)previewBlip?.Attribute(RelationshipsNamespace + "embed") ?? vectorId;
        if (previewId is null) return null;
        OoxPart? previewPart = ResolvePart(previewId);
        OoxPart? vectorPart = ResolvePart(vectorId);
        bool useVector = vectorPart?.ContentType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase) == true;
        OoxPart? imagePart = useVector ? vectorPart : previewPart;
        long widthEmus = OoxXml.ParseRequiredLong(extent, "cx", "DOCX");
        long heightEmus = OoxXml.ParseRequiredLong(extent, "cy", "DOCX");
        double width = OoxUnits.EmuToPoints(widthEmus);
        double height = OoxUnits.EmuToPoints(heightEmus);
        XElement? blipFill = previewBlip?.Parent;
        XElement? picture = blipFill is { Parent: { } owner } &&
            blipFill.Name == PictureNamespace + "blipFill" && owner.Name == PictureNamespace + "pic" ? owner : null;
        DocxPictureRectangle crop = ReadPictureRectangle(blipFill?.Element(DrawingNamespace + "srcRect"));
        DocxPictureRectangle fillRect = blipFill is not null && (blipFill.Name == PictureNamespace + "blipFill" || backingBlip is not null) &&
            blipFill.Element(DrawingNamespace + "tile") is null
                ? ReadPictureRectangle(blipFill.Element(DrawingNamespace + "stretch")?.Element(DrawingNamespace + "fillRect"))
                : default;
        XElement? pictureTransform = EnumerateDrawingOwnedElements(drawing, PictureNamespace + "spPr", cancellationToken)
            .FirstOrDefault()?.Element(DrawingNamespace + "xfrm");
        XElement? pictureExtent = pictureTransform?.Element(DrawingNamespace + "ext");
        XElement? click = drawing.Element(WordprocessingDrawingNamespace + "docPr")?.Element(DrawingNamespace + "hlinkClick");
        // The existing frame click takes precedence. The selected blip binds
        // a picture-level click to the picture that will actually paint.
        if (click is null && picture is not null)
        {
            click = picture.Element(PictureNamespace + "nvPicPr")?.Element(PictureNamespace + "cNvPr")
                ?.Element(DrawingNamespace + "hlinkClick");
        }
        string? clickTarget = null;
        if (string.IsNullOrEmpty((string?)click?.Attribute("action")) &&
            (string?)click?.Attribute(RelationshipsNamespace + "id") is { } clickId &&
            relationships.TryGetValue(clickId, out var clickRelationship) && clickRelationship.IsExternal &&
            clickRelationship.Type.EndsWith("/hyperlink", StringComparison.Ordinal) &&
            Uri.TryCreate(clickRelationship.Target, UriKind.Absolute, out _))
            clickTarget = clickRelationship.Target;
        double rotation = pictureTransform?.Attribute("rot") is null ? 0d :
            OoxXml.ReadOptionalDouble(pictureTransform, "rot", double.NaN) / 60000d;
        bool flipHorizontal = OoxXml.ParseOptionalBool(pictureTransform, "flipH");
        bool flipVertical = OoxXml.ParseOptionalBool(pictureTransform, "flipV");
        DocxPictureFrame? sourceFrame = pictureExtent is null ? null : new DocxPictureFrame(
            OoxXml.ReadOptionalDouble(pictureExtent, "cx", double.NaN) / 12700d,
            OoxXml.ReadOptionalDouble(pictureExtent, "cy", double.NaN) / 12700d);
        // Word can store the inline size in the unturned picture's proportions.
        // Flow reserves the corresponding line slot before wrapping or fitting.
        bool turnInlineExtent = useRotatedInlineExtents && picture is not null &&
            imagePart is { } part && OoxImageDecoder.CanDecodePixels(part.ContentType, part.Bytes) &&
            UsesTransposedPictureExtent(rotation, drawing.Element(WordprocessingDrawingNamespace + "effectExtent")) &&
            sourceFrame is { IsUsable: true } &&
            IsUniformPictureScale(pictureExtent, widthEmus, heightEmus);
        if (turnInlineExtent) (width, height) = (height, width);
        // Word measures and paints a plain inline picture at its whole-twip
        // height. The source frame still owns this space if its media is missing.
        const long emusPerTwip = 635;
        if (heightEmus > emusPerTwip && heightEmus % emusPerTwip != 0 &&
            drawing.Name == WordprocessingDrawingNamespace + "inline" && picture is not null && backingBlip is null &&
            rotation % 360d == 0d && !flipHorizontal && !flipVertical && crop.IsEmpty && fillRect.IsEmpty && vectorId is null)
            height = OoxUnits.TwipsToPoints(heightEmus / emusPerTwip);
        return Create(imagePart) with
        {
            BackingFill = ReadRectangularDrawingBacking(picture?.Element(PictureNamespace + "spPr"), themeColors),
            RasterFallback = useVector && previewPart is not null && !ReferenceEquals(previewPart, vectorPart) &&
                !previewPart.ContentType.Equals("image/svg+xml", StringComparison.OrdinalIgnoreCase) ? Create(previewPart) : null
        };

        DocxInlineImage Create(OoxPart? part) => new(width, height, part?.ContentType ?? string.Empty, part?.Bytes,
            part?.Name ?? (relationships.TryGetValue(previewId, out var relationship) ? relationship.ResolvedTarget : null))
        {
            Revisions = RevisionList(revision), Crop = crop, Fill = fillRect, ClickTarget = clickTarget, Opacity = opacity,
            FlipHorizontal = flipHorizontal, FlipVertical = flipVertical,
            RotationDegrees = double.IsFinite(rotation) ? rotation % 360d : rotation,
            PictureFrame = sourceFrame, UsesTransposedInlineExtent = turnInlineExtent
        };
        static DocxPictureRectangle ReadPictureRectangle(XElement? rectangle) => new(
            ReadRelativeFraction(rectangle, "l"), ReadRelativeFraction(rectangle, "t"),
            ReadRelativeFraction(rectangle, "r"), ReadRelativeFraction(rectangle, "b"));

        static double ReadRelativeFraction(XElement? rectangle, string attribute)
        {
            string? raw = ((string?)rectangle?.Attribute(attribute))?.Trim();
            if (raw is null) return 0d;
            bool percent = raw.EndsWith('%');
            return double.TryParse(percent ? raw[..^1] : raw, NumberStyles.Float, CultureInfo.InvariantCulture, out double value)
                ? value / (percent ? 100d : 100000d) : double.NaN;
        }
        OoxPart? ResolvePart(string? id) => id is not null && relationships.TryGetValue(id, out OoxRelationship? relationship) &&
            !relationship.IsExternal && relationship.ResolvedTarget is { } target ? package.GetPart(target) : null;
    }

    private static bool UsesTransposedPictureExtent(double rotation, XElement? effectExtent)
    {
        double halfTurn = rotation % 180d;
        if (halfTurn < 0d) halfTurn += 180d;

        // Word's line slot changes orientation at 45 degrees and changes
        // back at 135. Keep the existing fallback for an oblique picture
        // whose source records extra room for drawing effects.
        return halfTurn == 90d || halfTurn is >= 45d and < 135d &&
            (effectExtent is null || ReadEffectExtent(effectExtent) is (0d, 0d, 0d, 0d));
    }

    private static bool IsUniformPictureScale(XElement? extent, long widthEmus, long heightEmus)
    {
        long sourceWidth = OoxUnits.ReadCoordinateEmus((string?)extent?.Attribute("cx")) ?? 0L;
        long sourceHeight = OoxUnits.ReadCoordinateEmus((string?)extent?.Attribute("cy")) ?? 0L;
        if (widthEmus <= 0 || heightEmus <= 0 || sourceWidth <= 0 || sourceHeight <= 0)
            return false;

        // Both whole-EMU extents must admit the same scale before rounding.
        return (widthEmus - .5m) / sourceWidth <= (heightEmus + .5m) / sourceHeight &&
            (heightEmus - .5m) / sourceHeight <= (widthEmus + .5m) / sourceWidth;
    }

    private static (RgbColor Color, double Alpha)? ReadTextBoxBacking(
        XElement? textBoxContent, IReadOnlyDictionary<string, string>? themeColors)
    {
        XElement? shape = ReadTextBoxShapeProperties(textBoxContent);
        if (OoxXml.ReadDrawingShapePreset(shape) != "rect" ||
            OoxXml.ReadOptionalDouble(shape?.Element(DrawingNamespace + "xfrm"), "rot", 0d) % 21600000d != 0d)
            return null;
        return ReadRectangularDrawingBacking(shape, themeColors);
    }

    private static (bool Vertical, RgbColor Start, RgbColor End)? ReadTextBoxGradientBacking(
        XElement? textBoxContent, IReadOnlyDictionary<string, string>? themeColors)
    {
        XElement? shape = ReadTextBoxShapeProperties(textBoxContent);
        XNamespace a = DrawingNamespace;
        var transform = shape?.Element(a + "xfrm");
        if (shape is null || OoxXml.ReadDrawingShapePreset(shape) != "rect" ||
            shape.Element(a + "custGeom") is not null ||
            transform?.Attribute("rot") is { } rotation && OoxXml.TrimXmlToken(rotation.Value) != "0" ||
            transform?.Attributes().Any(attribute => attribute.Name.LocalName is "flipH" or "flipV" &&
                !OoxBoolean.IsXmlFalse(attribute.Value, StringComparison.Ordinal)) == true ||
            shape.Elements().Any(element => element.Name.Namespace == a &&
                element.Name.LocalName is "noFill" or "solidFill" or "blipFill" or "pattFill" or "grpFill") ||
            shape.Element(a + "gradFill") is not { } gradient ||
            gradient.ElementsAfterSelf(a + "gradFill").Any() ||
            OoxXml.TrimXmlToken((string?)gradient.Attribute("flip")) is not (null or "none") ||
            gradient.Element(a + "path") is not null ||
            gradient.Element(a + "tileRect")?.Attributes().Any(attribute =>
                attribute.Name.Namespace != XNamespace.None ||
                attribute.Name.LocalName is not ("l" or "t" or "r" or "b") ||
                !OoxXml.TryParsePercentage(attribute.Value, out double offset) || offset != 0d ||
                // A tiny authored percentage can round to zero in the shared parser.
                attribute.Value.AsSpan().IndexOfAny("123456789") >= 0) == true ||
            gradient.Element(a + "lin") is not { } linear ||
            !int.TryParse(OoxXml.TrimXmlToken((string?)linear.Attribute("ang")), NumberStyles.None,
                CultureInfo.InvariantCulture, out int angle) ||
            angle is not (0 or 5400000 or 10800000 or 16200000) ||
            gradient.Element(a + "gsLst") is not { } stopList)
            return null;

        var stops = stopList.Elements().Take(3).ToArray();
        if (stops.Length != 2 || ReadEndpoint(stops[0], 0d) is not { } first ||
            ReadEndpoint(stops[1], 1d) is not { } last)
            return null;

        bool vertical = angle is 5400000 or 16200000;
        return angle >= 10800000 ? (vertical, last, first) : (vertical, first, last);

        RgbColor? ReadEndpoint(XElement stop, double position)
        {
            if (stop.Name != a + "gs" || !OoxXml.TryParsePercentage((string?)stop.Attribute("pos"), out double offset) ||
                offset != position || stop.Elements().FirstOrDefault() is not { } declaration ||
                declaration.ElementsAfterSelf().Any())
                return null;
            return ReadDrawingBackingColor(declaration, themeColors) is { Alpha: 1d } opaque ? opaque.Color : null;
        }
    }

    private static XElement? ReadTextBoxShapeProperties(XElement? textBoxContent)
    {
        XElement? textBox = textBoxContent?.Parent;
        XElement? owner = textBox?.Parent;
        if (textBox?.Name != WordprocessingShapeNamespace + "txbx" ||
            owner?.Name != WordprocessingShapeNamespace + "wsp" ||
            owner.Parent?.Name != DrawingNamespace + "graphicData")
            return null;

        return owner.Element(WordprocessingShapeNamespace + "spPr");
    }

    private static XElement? ReadTextBoxBackingBlip(XElement? textBoxContent) =>
        ReadTextBoxShapeProperties(textBoxContent)?.Element(DrawingNamespace + "blipFill")?.Element(DrawingNamespace + "blip");

    private static (RgbColor Color, double Alpha)? ReadRectangularDrawingBacking(
        XElement? shape, IReadOnlyDictionary<string, string>? themeColors)
    {
        if (shape is null || shape.Element(DrawingNamespace + "custGeom") is not null ||
            shape.Element(DrawingNamespace + "prstGeom") is not null && OoxXml.ReadDrawingShapePreset(shape) != "rect" ||
            shape.Element(DrawingNamespace + "noFill") is not null ||
            shape.Element(DrawingNamespace + "solidFill") is not { } fill)
            return null;

        XElement? declaration = fill.Element(DrawingNamespace + "srgbClr");
        if (declaration is null)
        {
            declaration = fill.Elements().FirstOrDefault();
            if (declaration is null || declaration.Name.Namespace != DrawingNamespace ||
                declaration.Name.LocalName is not ("scrgbClr" or "prstClr" or "hslClr" or "schemeClr") ||
                declaration.ElementsAfterSelf().Any())
                return null;
        }

        return ReadDrawingBackingColor(declaration, themeColors);
    }

    private static (RgbColor Color, double Alpha)? ReadDrawingBackingColor(
        XElement declaration, IReadOnlyDictionary<string, string>? themeColors)
    {
        if (declaration.Name == DrawingNamespace + "schemeClr")
        {
            var resolved = ReadDrawingThemeColor((string?)declaration.Attribute("val"), themeColors);
            double schemeAlpha = PptxColorResolver.ReadAlpha(declaration);
            return resolved is { } schemeColor && schemeAlpha > 0d
                ? (PptxColorResolver.ApplyColorTransforms(declaration, schemeColor), schemeAlpha) : null;
        }

        return PptxColorResolver.TryReadColorDeclarationWithAlpha(declaration, PptxTheme.Empty, PptxColorMap.Default,
            out RgbColor color, out double alpha) && alpha > 0d ? (color, alpha) : null;
    }

    private static XElement? FindDrawingOwnedBlip(XElement drawing, CancellationToken token) =>
        EnumerateDrawingOwnedElements(drawing, DrawingNamespace + "blip", token).FirstOrDefault();

    private static string? ReadDrawingImageRelationshipId(XElement drawing, CancellationToken token, XElement? backingBlip = null)
    {
        XElement? blip = backingBlip ?? FindDrawingOwnedBlip(drawing, token);
        return (string?)blip?.Attribute(RelationshipsNamespace + "embed") ?? OoxXml.ReadDrawingSvgRelationshipId(blip, token);
    }

    // A child textbox has its own runs and drawing frames. Descendant pictures
    // must not turn the enclosing textbox into an image or be read twice.
    private static IEnumerable<XElement> EnumerateRunOwnedDrawings(XElement run, XName name, CancellationToken token) =>
        EnumerateRunOwnedDrawings(run, run.Descendants(name), token);

    private static IEnumerable<XElement> EnumerateRunOwnedDrawings(
        XElement run, IEnumerable<XElement> candidates, CancellationToken token)
    {
        foreach (XElement element in candidates)
        {
            token.ThrowIfCancellationRequested();
            if (IsVisibleDrawingPayload(element) &&
                ReferenceEquals(element.Ancestors(WordprocessingNamespace + "r").FirstOrDefault(), run))
                yield return element;
        }
    }

    private static IEnumerable<XElement> EnumerateDrawingOwnedElements(XElement drawing, XName name, CancellationToken token)
    {
        foreach (XElement element in EnumerateDrawingPayload(drawing, name, token))
        {
            if (ReferenceEquals(element.Ancestors().FirstOrDefault(owner =>
                owner.Name == WordprocessingDrawingNamespace + "inline" || owner.Name == WordprocessingDrawingNamespace + "anchor"), drawing))
                yield return element;
        }
    }

    // Drawing extensions can carry copies of otherwise renderable XML. A
    // recognized extension, such as the selected blip's SVG, has its own reader.
    private static bool IsInDrawingExtension(XElement element) => element.Ancestors(DrawingNamespace + "extLst").Any();

    private static bool IsHiddenFloatingDrawingPayload(XElement element) =>
        element.AncestorsAndSelf(WordprocessingDrawingNamespace + "anchor").Any(anchor =>
            OoxXml.TrimXmlToken((string?)anchor.Element(WordprocessingDrawingNamespace + "docPr")?.Attribute("hidden"))
                is "1" or "true");

    private static bool IsVisibleDrawingPayload(XElement element) =>
        !IsInDrawingExtension(element) && !IsHiddenFloatingDrawingPayload(element);

    private static IEnumerable<XElement> EnumerateDrawingPayload(XContainer source, XName name, CancellationToken token,
        Func<XElement, bool>? includeAdditionalOwner = null)
    {
        var candidates = includeAdditionalOwner is null ? source.Descendants(name) : source.Descendants();
        foreach (XElement element in candidates)
        {
            token.ThrowIfCancellationRequested();
            if ((element.Name == name || includeAdditionalOwner?.Invoke(element) == true) && IsVisibleDrawingPayload(element))
                yield return element;
        }
    }

    private static IEnumerable<XElement> EnumerateFloatingAnchors(XContainer source, CancellationToken token) =>
        EnumerateDrawingPayload(source, WordprocessingDrawingNamespace + "anchor", token);

    private static DocxInlineImage? ReadVmlInlineImage(
        XElement shape,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxRevisionInfo? revision)
    {
        if (!TryReadVmlImageShape(
                shape,
                package,
                relationships,
                out OoxRelationship? relationship,
                out XElement? imageData,
                out double widthPoints,
                out double heightPoints) ||
            relationship is null ||
            relationship.ResolvedTarget is null)
        {
            return null;
        }

        OoxPart? imagePart = package.GetPart(relationship.ResolvedTarget);
        var crop = new DocxPictureRectangle(ReadVmlCropFraction(imageData, "cropleft"), ReadVmlCropFraction(imageData, "croptop"),
            ReadVmlCropFraction(imageData, "cropright"), ReadVmlCropFraction(imageData, "cropbottom"));
        double horizontalCrop = crop.Left + crop.Right, verticalCrop = crop.Top + crop.Bottom;
        string? href = (string?)shape.Attribute("href");
        bool hasPictureLink = href is not null && imageData?.Parent == shape && shape.Parent is { } pict &&
            pict.Name == WordprocessingNamespace + "pict" && pict.Parent?.Name == WordprocessingNamespace + "r" &&
            Uri.TryCreate(href, UriKind.Absolute, out var uri) && uri.Scheme is "http" or "https" &&
            uri.Host.Length != 0 && uri.IsWellFormedOriginalString();
        return new DocxInlineImage(
            widthPoints,
            heightPoints,
            imagePart?.ContentType ?? string.Empty,
            imagePart?.Bytes,
            relationship.ResolvedTarget)
        {
            Revisions = RevisionList(revision),
            Crop = crop,
            ClickTarget = hasPictureLink ? href : null,
            IsCroppedOut = horizontalCrop == 1d && verticalCrop <= 1d || verticalCrop == 1d && horizontalCrop <= 1d
        };
    }

    private static double ReadVmlCropFraction(XElement? imageData, string name)
    {
        if (imageData?.Attribute(name) is not { } attribute) return 0d;
        ReadOnlySpan<char> value = attribute.Value.AsSpan().Trim();
        double fraction;
        if (value.EndsWith("f", StringComparison.OrdinalIgnoreCase))
            fraction = int.TryParse(value[..^1], NumberStyles.Integer, CultureInfo.InvariantCulture, out int fixedPoint)
                ? fixedPoint / 65536d : double.NaN;
        else
            fraction = double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double decimalValue)
                ? decimalValue : double.NaN;
        return fraction is >= -1d and <= 1d ? fraction : double.NaN;
    }

    private static bool IsVmlImageOwner(XElement element)
    {
        if (element.Name == VmlNamespace + "shape") return true;
        bool imageFile = element.Name == VmlNamespace + "image";
        if ((!imageFile && element.Name != VmlNamespace + "rect") || element.Parent is not { } pict ||
            pict.Name != WordprocessingNamespace + "pict" || pict.Parent?.Name != WordprocessingNamespace + "r" ||
            element.Elements().FirstOrDefault() is not { } image ||
            image.Name != VmlNamespace + "imagedata" || image.HasElements || image.ElementsAfterSelf().Any())
            return false;

        // A direct image file can carry its own source and image effects.
        // Use the stored internal picture and its existing image-data crop.
        if (imageFile)
        {
            XNamespace office = OfficeVmlNamespace;
            if (element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != office + "spid" && attribute.Name != office + "title" &&
                    !(attribute.Name == office + "spt" && OoxXml.TrimXmlToken(attribute.Value) == "75") &&
                    !(attribute.Name.Namespace == XNamespace.None &&
                      attribute.Name.LocalName is "id" or "alt" or "title" or "style" or "stroked" or "filled")) ||
                image.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    attribute.Name != RelationshipsNamespace + "id" && attribute.Name != office + "title" &&
                    !(attribute.Name.Namespace == XNamespace.None &&
                      attribute.Name.LocalName is "cropleft" or "croptop" or "cropright" or "cropbottom")))
                return false;
        }

        // Authored outline, fill and custom geometry require separate paint.
        return !element.Attributes().Any(attribute => attribute.Name.Namespace == XNamespace.None &&
            (attribute.Name.LocalName is "strokecolor" or "strokeweight" or "fillcolor" or "path" or "type" ||
             attribute.Name.LocalName is "stroked" or "filled" && !OoxBoolean.IsOff(attribute.Value) &&
                !string.Equals(attribute.Value, "f", StringComparison.OrdinalIgnoreCase)));
    }

    private static bool TryReadVmlImageShape(
        XElement shape,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        out OoxRelationship? relationship,
        out XElement? imageData,
        out double widthPoints,
        out double heightPoints)
    {
        relationship = null;
        widthPoints = 0d;
        heightPoints = 0d;
        bool imageFile = shape.Name == VmlNamespace + "image";
        bool directImage = imageFile || shape.Name == VmlNamespace + "rect";
        imageData = IsVmlImageOwner(shape) ? shape.Descendants(VmlNamespace + "imagedata").FirstOrDefault() : null;
        string? relationshipId = (string?)imageData?.Attribute(RelationshipsNamespace + "id");
        if (relationshipId is null ||
            !relationships.TryGetValue(relationshipId, out OoxRelationship? resolvedRelationship) ||
            resolvedRelationship.IsExternal ||
            resolvedRelationship.ResolvedTarget is null ||
            directImage && !resolvedRelationship.Type.EndsWith("/image", StringComparison.Ordinal) ||
            imageFile && !HasStoredVmlRaster(package.GetPart(resolvedRelationship.ResolvedTarget)) ||
            !TryReadVmlShapeSizePoints(shape, out widthPoints, out heightPoints))
        {
            return false;
        }

        relationship = resolvedRelationship;
        return true;
    }

    private static bool HasStoredVmlRaster(OoxPart? image) => image is { ContentType: var type } &&
        (OoxImageDecoder.IsPngContentType(type) || OoxImageDecoder.IsJpegContentType(type) || OoxImageDecoder.IsBmpContentType(type));

    private static bool TryReadVmlShapeSizePoints(XElement shape, out double widthPoints, out double heightPoints)
    {
        widthPoints = 0d;
        heightPoints = 0d;
        double? width = null;
        double? height = null;
        bool imageFile = shape.Name == VmlNamespace + "image";
        bool rectangle = shape.Name == VmlNamespace + "rect";
        string? style = (string?)shape.Attribute("style");
        if (!string.IsNullOrWhiteSpace(style))
        {
            foreach (string declaration in style.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            {
                int separator = declaration.IndexOf(':');
                if (separator <= 0 || separator == declaration.Length - 1)
                {
                    if (imageFile) return false;
                    continue;
                }

                string name = declaration[..separator].Trim();
                string value = declaration[(separator + 1)..].Trim();
                if (imageFile && !name.Equals("width", StringComparison.OrdinalIgnoreCase) &&
                    !name.Equals("height", StringComparison.OrdinalIgnoreCase) &&
                    !(name.Equals("position", StringComparison.OrdinalIgnoreCase) &&
                      value.Equals("relative", StringComparison.OrdinalIgnoreCase)))
                    return false;
                if (rectangle &&
                    (name.Equals("position", StringComparison.OrdinalIgnoreCase) && value.Equals("absolute", StringComparison.OrdinalIgnoreCase) ||
                     name.Equals("rotation", StringComparison.OrdinalIgnoreCase) || name.Equals("flip", StringComparison.OrdinalIgnoreCase)))
                    return false;
                if (name.Equals("width", StringComparison.OrdinalIgnoreCase) &&
                    TryParseVmlLengthPoints(value, out double parsedWidth))
                {
                    width = parsedWidth;
                }
                else if (name.Equals("height", StringComparison.OrdinalIgnoreCase) &&
                    TryParseVmlLengthPoints(value, out double parsedHeight))
                {
                    height = parsedHeight;
                }
            }
        }

        if (width is null &&
            shape.Attribute("width") is { } widthAttribute &&
            TryParseVmlLengthPoints(widthAttribute.Value, out double attributeWidth))
        {
            width = attributeWidth;
        }

        if (height is null &&
            shape.Attribute("height") is { } heightAttribute &&
            TryParseVmlLengthPoints(heightAttribute.Value, out double attributeHeight))
        {
            height = attributeHeight;
        }

        if (width is not > 0d || height is not > 0d)
        {
            return false;
        }

        widthPoints = width.Value;
        heightPoints = height.Value;
        return true;
    }

    private static bool TryParseVmlLengthPoints(string value, out double points, bool allowNonPositive = false)
    {
        points = 0d;
        string trimmed = value.Trim().ToLowerInvariant();
        if (trimmed.Length == 0)
        {
            return false;
        }

        int unitStart = trimmed.Length;
        while (unitStart > 0 && char.IsLetter(trimmed[unitStart - 1]))
        {
            unitStart--;
        }

        string numberText = trimmed[..unitStart].Trim();
        string unit = trimmed[unitStart..];
        if (!double.TryParse(numberText, NumberStyles.Float, CultureInfo.InvariantCulture, out double numeric))
        {
            return false;
        }

        points = unit switch
        {
            "" or "pt" => numeric,
            "in" => numeric * 72d,
            "cm" => numeric * 72d / 2.54d,
            "mm" => numeric * 72d / 25.4d,
            "pc" => numeric * 12d,
            "px" => numeric * 0.75d,
            _ => double.NaN
        };
        return double.IsFinite(points) && (allowNonPositive || points > 0d);
    }
}
