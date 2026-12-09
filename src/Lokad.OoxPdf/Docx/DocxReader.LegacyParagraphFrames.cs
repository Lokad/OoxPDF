using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Imaging;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private sealed record PendingLegacyParagraphFrame(XElement Properties, XElement? Border,
        XElement LastParagraph, int FirstBlock, int Count, DocxFloatingDrawing Drawing,
        bool HasVanishedLeadingMark = false);

    private static void TrackLegacyParagraphFrame(XElement source, DocxParagraph paragraph, int block,
        XElement? precedingSourceBlock, XElement? precedingLegacyPictureFrame,
        ref PendingLegacyParagraphFrame? pending, ref PendingLegacyParagraphFrame? pendingTable,
        ref List<DocxLegacyParagraphFrame>? frames, bool ignoreHardBreaks, CancellationToken token)
    {
        var current = pending;
        var table = pendingTable;
        pending = pendingTable = null;
        if (paragraph.HasDeletedParagraphMark || paragraph.HasStyleSeparator || paragraph.Revisions.Count != 0 ||
            paragraph.PropertyRevision is not null ||
            DocxSourceXml.FindStoredSourceOwner(source, token, inlineContent: false)?.Name != WordprocessingNamespace + "body")
            return;

        XElement? preceding = AdjacentSourceElement(source, previous: true);
        if (preceding != precedingSourceBlock && AreAdjacentStoredBodyBlocks(precedingSourceBlock, source, token))
            preceding = precedingSourceBlock;
        if (table?.LastParagraph != preceding) table = null;
        XElement? properties = source.Element(WordprocessingNamespace + "pPr");
        XElement? frame = properties?.Element(WordprocessingNamespace + "framePr");
        bool crossesFramedTable = frame is null && table is not null && current is { Drawing.IsAutomaticPageLegacyFrame: true } &&
            AreAdjacentStoredBodyBlocks(current.LastParagraph, table.LastParagraph, token);
        if (!crossesFramedTable && current?.LastParagraph != preceding) current = null;

        if (frame is null)
        {
            // A measured page frame can end before another positioned frame.
            // Their shared following paragraph owns their page, not their geometry.
            bool ordinaryAnchor = !paragraph.PageBreakBefore && properties?.Element(WordprocessingNamespace + "sectPr") is null;
            bool pageAutomatic = current is { Drawing.IsAutomaticPageLegacyFrame: true };
            if (current is not null &&
                block == current.FirstBlock + current.Count + (crossesFramedTable || paragraph.PageBreakBefore ? 1 : 0) &&
                (ordinaryAnchor || !pageAutomatic && !current.Drawing.IsAutoHeightColumnLegacyFrame) &&
                (current.Drawing.DropCapBaselineOffsetPoints is not null
                    ? ordinaryAnchor && MatchesDropCapOwner(current, paragraph)
                    : pageAutomatic || paragraph.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text))))
                (frames ??= []).Add(new(current.FirstBlock, current.Count,
                    current.Drawing with { LayoutBlockIndex = block }, current.HasVanishedLeadingMark));
            if (table is not null && ordinaryAnchor && block == table.FirstBlock + table.Count)
                (frames ??= []).Add(new(table.FirstBlock, table.Count, table.Drawing with { LayoutBlockIndex = block }));
            return;
        }

        if (paragraph.KeepRules.KeepNext == true || paragraph.ListLabel is not null ||
            paragraph.BookmarkAnchors.Count != 0 || paragraph.CommentRanges.Count != 0 ||
            properties!.Element(WordprocessingNamespace + "sectPr") is not null)
            return;

        XElement? authoredBorder = properties.Element(WordprocessingNamespace + "pBdr");
        XElement? border = HasPaintedOrUnknownFrameBorder(authoredBorder) ? authoredBorder : null;
        if (current is not null && block == current.FirstBlock + current.Count &&
            (SameFrameAttributes(current.Properties, frame, matchOmittedVerticalAnchor: true) ||
             current.Drawing.IsAutomaticPageLegacyFrame &&
             SamePageFrameWithUnstatedHorizontalProperties(current.Properties, frame)) &&
            XNode.DeepEquals(current.Border, border))
        {
            if (!current.Drawing.HasIntrinsicLegacyFrameWidth && !current.Drawing.KeepsLegacyPictureWithCaption &&
                HasOnlyParagraphText(source.Elements(), token, allowSmartTags: current.Drawing.IsAutomaticPageLegacyFrame,
                allowLineBreaks: current.Drawing.IsAutomaticMarginLegacySideFrame || current.Drawing.IsColumnRelativeLegacyFrame,
                ignoreHardBreaks: ignoreHardBreaks))
                pending = current with { LastParagraph = source, Count = current.Count + 1 };
        }
        else if (!paragraph.PageBreakBefore &&
            preceding?.Element(WordprocessingNamespace + "pPr")?.Element(WordprocessingNamespace + "framePr") is null &&
            ReadLegacyPictureCaptionFrame(source, paragraph, frame, border, token) is { } pictureFrame)
        {
            pending = new(frame, border, source, block, 1, pictureFrame);
        }
        else if (ReadLegacyParagraphFrame(frame, border, ReadDropCap(source, paragraph, frame, border, token),
            pageBreakBefore: paragraph.PageBreakBefore) is { } drawing &&
            (!paragraph.PageBreakBefore || drawing.IsAutoHeightColumnLegacyFrame) &&
            (preceding?.Element(WordprocessingNamespace + "pPr")?.Element(WordprocessingNamespace + "framePr") is null ||
             ReferenceEquals(preceding, precedingLegacyPictureFrame) && drawing.IsAutomaticPageLegacyFrame) &&
            (!drawing.HasIntrinsicLegacyFrameWidth || DocxPlainBodyFrame.IsPlainParagraph(paragraph)) &&
            HasOnlyParagraphText(drawing.DropCapBaselineOffsetPoints is not null
                    ? DocxSourceXml.EnumerateStoredInlineContent(source, token) : source.Elements(),
                token, allowTabs: !drawing.HasIntrinsicLegacyFrameWidth,
                allowSmartTags: drawing.IsAutomaticPageLegacyFrame,
                allowLineBreaks: drawing.IsAutomaticMarginLegacySideFrame || drawing.IsColumnRelativeLegacyFrame,
                ignoreHardBreaks: ignoreHardBreaks,
                allowNonPrintingMarkers: drawing.DropCapBaselineOffsetPoints is not null))
        {
            XNamespace w = WordprocessingNamespace;
            bool vanishedMark = drawing.IsAutomaticMarginLegacySideFrame && paragraph.Shading is null &&
                source.Elements().All(child => child == properties) &&
                properties.Elements().All(child => child == frame || child.Name == w + "rPr" ||
                    child == authoredBorder && border is null) &&
                ReadOnOff(properties.Element(w + "rPr")?.Element(w + "vanish")) == true;
            pending = new(frame, border, source, block, 1, drawing, vanishedMark);
        }
    }

    private static bool IsPlainLegacyFramePicture(DocxInlineImage picture) =>
        picture is { Bytes.Length: > 0, RotationDegrees: 0d, FlipHorizontal: false, FlipVertical: false,
            IsCroppedOut: false, Crop.IsEmpty: true, Fill.IsEmpty: true, WidthPoints: > 0d, HeightPoints: > 0d,
            Opacity: 1d, BackingFill: null, RasterFallback: null, Revisions.Count: 0 } &&
        (OoxImageDecoder.IsPngContentType(picture.ContentType) || OoxImageDecoder.IsJpegContentType(picture.ContentType));

    private static DocxFloatingDrawing? ReadLegacyPictureCaptionFrame(XElement source, DocxParagraph paragraph,
        XElement frame, XElement? border, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        if (border is not null || paragraph is not { Images: [var picture], DrawingOwners.Count: 0,
                Shading: null, FieldReferences.Count: 0, Hyperlinks.Count: 0, InlineReferences.Count: 0,
                KeepRules.KeepLines: not true, SpacingBeforePoints: 0d, SpacingAfterPoints: 0d,
                InlineContent: [DocxInlinePicture, DocxInlineText, ..] } ||
            !IsPlainLegacyFramePicture(picture) ||
            ReadToken(frame, "hAnchor") != "margin" || ReadLegacyFrameVerticalReference(frame) != "text" ||
            ReadToken(frame, "wrap") != "around" || ReadToken(frame, "xAlign") is not null ||
            ReadToken(frame, "hRule") is not (null or "auto") ||
            ReadFrameTwips(frame, "w") is not > 0 ||
            ReadFrameTwips(frame, "x") is not (null or 0) || ReadFrameTwips(frame, "y") is not (null or 0) ||
            ReadFrameTwips(frame, "hSpace") is not (null or 0) || ReadFrameTwips(frame, "vSpace") is not (null or 0))
            return null;

        var storedContent = DocxSourceXml.EnumerateStoredInlineContent(source, token);
        XElement? drawing = storedContent.FirstOrDefault(child => child.Name == w + "r")?.Element(w + "drawing");
        if (drawing?.Elements().Take(2).ToArray() is not [var inline] ||
            inline.Name != WordprocessingDrawingNamespace + "inline" ||
            !HasOnlyParagraphText(storedContent, token, allowTabs: false, allowNonPrintingMarkers: true, inlineDrawing: drawing) ||
            ReadLegacyParagraphFrame(frame, border, dropCap: null, useImplicitMarginOffset: true) is not { } parsed)
            return null;

        return parsed with { KeepsLegacyPictureWithCaption = true };
    }

    private static bool MatchesDropCapOwner(PendingLegacyParagraphFrame cap, DocxParagraph owner) =>
        DocxPlainBodyFrame.IsPlainParagraph(owner) && DocxPlainBodyFrame.HasFixedLineFlow(owner) &&
        owner is { SpacingBeforePoints: 0d, InlineReferences.Count: 0, KeepRules.KeepLines: not true } &&
        ReadFrameTwips(cap.Properties, "lines") is > 0 and int lines &&
        OoxUnits.ReadCoordinateEmus(cap.Drawing.ExtentCyValue) is > 0 and long emus &&
        Math.Abs(OoxUnits.EmuToPoints(emus) - owner.LineSpacingPoints!.Value * lines) <= .000001d;

    private static (int HeightTwips, double BaselineOffset)? ReadDropCap(
        XElement source, DocxParagraph paragraph, XElement frame, XElement? border, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        if (ReadToken(frame, "dropCap") != "drop" || border is not null ||
            ReadToken(frame, "hAnchor") != "text" || ReadToken(frame, "vAnchor") != "text" ||
            ReadToken(frame, "wrap") != "around" || ReadFrameTwips(frame, "lines") is not > 0 ||
            frame.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != w || attribute.Name.LocalName is not ("dropCap" or "lines" or "hAnchor" or "vAnchor" or "wrap"))) ||
            !DocxPlainBodyFrame.HasFixedLineFlow(paragraph) || paragraph is not
                { SpacingBeforePoints: 0d, SpacingAfterPoints: 0d, Shading: null, InlineReferences.Count: 0,
                    Runs: [{ Text.Length: 1, EffectiveProperties.Hidden: false } cap] } || !char.IsLetter(cap.Text[0]) ||
            source.Element(w + "pPr")?.Element(w + "spacing") is not { } spacing ||
            ReadFrameTwips(spacing, "line") is not (> 0 and int height))
            return null;

        XElement? run = null;
        foreach (XElement child in DocxSourceXml.EnumerateStoredInlineContent(source, token))
        {
            token.ThrowIfCancellationRequested();
            if (child.Name == w + "pPr" || DocxSourceXml.IsNonPrintingMarker(child)) continue;
            if (run is not null || child.Name != w + "r") return null;
            run = child;
        }

        if (run?.Element(w + "rPr") is not { } style ||
            ReadRunSize(style.Element(w + "sz")) != cap.EffectiveProperties.FontSize ||
            ReadRunBaselinePosition(style.Element(w + "position")) is not double offset)
            return null;
        return (height, offset);
    }

    private static PendingLegacyParagraphFrame? ReadLegacyTableFrame(XElement source, DocxTable table, int block, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        if (DocxSourceXml.FindStoredSourceOwner(source, token, inlineContent: false)?.Name != w + "body" ||
            table is not { LayoutValue: "fixed", HasFloatingPosition: false, Revisions.Count: 0,
                Alignment: DocxTextAlignment.Left, HasExplicitGrid: true, ColumnWidthsPoints: [> 0d],
                Rows: [{ IsHeader: false, Revisions.Count: 0, Cells: [var cell] }] } ||
            cell is not { GridSpan: 1, HasVerticalMerge: false, TextDirectionValue: null or "lrTb", Revisions.Count: 0 } ||
            cell.Paragraphs.Count == 0 || cell.Paragraphs.Any(p => p.Revisions.Count != 0 || p.PageBreakBefore ||
                p.ListLabel is not null || p.InlineReferences.Count != 0 || p.BookmarkAnchors.Count != 0))
            return null;

        var row = source.Element(w + "tr");
        var sourceCell = row?.Element(w + "tc");
        if (source.Element(w + "tblGrid") is not { } columnGrid ||
            columnGrid.Element(w + "gridCol") is not { } grid || columnGrid.Elements().Skip(1).Any() || ReadFrameTwips(grid, "w") is not int width || width <= 0 ||
            row is null || sourceCell is null ||
            source.Elements().Any(child => child != row && child.Name != w + "tblPr" && child.Name != w + "tblGrid") ||
            row.Elements().Any(child => child != sourceCell && child.Name != w + "trPr") ||
            sourceCell.Elements().Any(child => child.Name != w + "p" && child.Name != w + "tcPr"))
            return null;

        XElement? firstFrame = null;
        int? left = null, top = null, gap = null;
        bool usesPageLeft = false;
        foreach (var paragraph in sourceCell.Elements(w + "p"))
        {
            token.ThrowIfCancellationRequested();
            var properties = paragraph.Element(w + "pPr");
            if (properties?.Element(w + "framePr") is not { } frame ||
                HasPaintedOrUnknownFrameBorder(properties.Element(w + "pBdr")) ||
                !HasOnlyParagraphText(paragraph.Elements(), token, allowTabs: false) ||
                frame.HasElements || frame.Value.Length != 0 ||
                frame.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                    (attribute.Name.Namespace != w || attribute.Name.LocalName is not ("vAnchor" or "hAnchor" or "x" or "y" or "wrap" or "hSpace"))) ||
                ReadToken(frame, "vAnchor") != "page" || ReadToken(frame, "wrap") != "notBeside" ||
                ReadToken(frame, "hAnchor") is not (null or "page") ||
                ReadFrameTwips(frame, "x") is not int x || x < 0 ||
                ReadFrameTwips(frame, "y") is not int y || y < 0 ||
                firstFrame is not null && (left != x || top != y))
                return null;
            if (frame.Attribute(w + "hSpace") is not null)
            {
                if (ReadFrameTwips(frame, "hSpace") is not int distance || distance < 0 ||
                    gap is not null && gap != distance) return null;
                gap = distance;
            }
            usesPageLeft |= ReadToken(frame, "hAnchor") == "page";
            firstFrame ??= frame;
            left = x;
            top = y;
        }
        if (firstFrame is null || !usesPageLeft) return null;

        // A complete, single-cell table with a common direct page frame
        // belongs to that frame as a unit. The table still owns all cell
        // measurements, while the shared floating story measures its height.
        var drawing = new DocxFloatingDrawing(
            DistanceTopValue: "0", DistanceBottomValue: "0",
            DistanceLeftValue: ToOffsetEmus(gap ?? 0), DistanceRightValue: ToOffsetEmus(gap ?? 0),
            SimplePositionValue: "0", RelativeHeightValue: "0", BehindDocumentValue: "0", LockedValue: null,
            LayoutInCellValue: null, AllowOverlapValue: null,
            ExtentCxValue: ToOffsetEmus(width), ExtentCyValue: null,
            HorizontalRelativeFromValue: "page", HorizontalAlignValue: null, HorizontalOffsetValue: ToOffsetEmus(left!.Value),
            VerticalRelativeFromValue: "page", VerticalAlignValue: null, VerticalOffsetValue: ToOffsetEmus(top!.Value),
            WrapKind: DocxFloatingWrapKind.TopAndBottom, WrapTextValue: null, ImageRelationshipId: null, Image: null,
            SourceParagraphIndex: null, SourceBlockIndex: null, TextBoxInsetLeftValue: "0", TextBoxInsetTopValue: "0",
            TextBoxInsetRightValue: "0", TextBoxInsetBottomValue: "0")
        { IsLegacyParagraphFrame = true };
        return new(firstFrame, null, source, block, 1, drawing);
    }

    private static bool HasOnlyParagraphText(IEnumerable<XElement> children, CancellationToken token, bool allowTabs = true,
        bool allowSmartTags = false, bool allowLineBreaks = false, bool ignoreHardBreaks = false,
        bool allowNonPrintingMarkers = false, XElement? inlineDrawing = null)
    {
        XNamespace w = WordprocessingNamespace;
        foreach (XElement child in children)
        {
            token.ThrowIfCancellationRequested();
            if (child.Name == w + "pPr" || allowNonPrintingMarkers && DocxSourceXml.IsNonPrintingMarker(child)) continue;
            if (allowSmartTags && child.Name == w + "smartTag")
            {
                var pending = new Stack<XElement>();
                pending.Push(child);
                while (pending.TryPop(out var stored))
                {
                    token.ThrowIfCancellationRequested();
                    if (stored.Name == w + "smartTag")
                    {
                        foreach (var nested in DocxSourceXml.StoredChildren(stored))
                        {
                            token.ThrowIfCancellationRequested();
                            pending.Push(nested);
                        }
                    }
                    else if (!IsPlainRun(stored)) return false;
                }
            }
            else if (!IsPlainRun(child)) return false;
        }
        return true;

        bool IsPlainRun(XElement run)
        {
            if (run.Name != w + "r") return false;
            foreach (XElement runChild in run.Elements())
            {
                token.ThrowIfCancellationRequested();
                if (ReferenceEquals(runChild, inlineDrawing)) continue;
                if (runChild.Name == w + "rPr" && runChild.Element(w + "rPrChange") is null) continue;
                if (ignoreHardBreaks && runChild.Name == w + "br" && IsPageOrColumnBreak(runChild)) continue;
                if (runChild.Name != w + "t" && (!allowTabs || runChild.Name != w + "tab") &&
                    (!allowLineBreaks || !DocxSourceXml.IsTextWrappingBreak(runChild)))
                    return false;
            }
            return true;
        }
    }

    private static bool SameFrameAttributes(XElement left, XElement right, bool matchOmittedVerticalAnchor = false)
    {
        XName anchor = WordprocessingNamespace + "vAnchor";
        bool compareDefault = matchOmittedVerticalAnchor &&
            (left.Attribute(anchor) is null || right.Attribute(anchor) is null);
        var attributes = left.Attributes().Where(IsCompared);
        bool frameProperties = left.Name == WordprocessingNamespace + "framePr";
        return !right.HasElements && right.Value.Length == 0 &&
            (!compareDefault || ReadLegacyFrameVerticalReference(left) == ReadLegacyFrameVerticalReference(right)) &&
            right.Attributes().Count(IsCompared) == attributes.Count() &&
            attributes.All(attribute => frameProperties ? SameFrameProperty(left, right, attribute)
                : (string?)right.Attribute(attribute.Name) == attribute.Value);

        bool IsCompared(XAttribute attribute) =>
            !attribute.IsNamespaceDeclaration && (!compareDefault || attribute.Name != anchor);
    }

    private static bool SameFrameProperty(XElement left, XElement right, XAttribute property)
    {
        string? value = (string?)right.Attribute(property.Name);
        if (value == property.Value)
            return true;
        if (value is null || property.Name.Namespace != WordprocessingNamespace)
            return false;

        string name = property.Name.LocalName;
        return name switch
        {
            "anchorLock" => (OoxBoolean.IsTrue(property.Value) && OoxBoolean.IsTrue(value)) ||
                (OoxBoolean.IsOff(property.Value) && OoxBoolean.IsOff(value)),
            "w" or "h" or "x" or "y" or "hSpace" or "vSpace" =>
                ReadFrameTwips(left, name) is int twips && ReadFrameTwips(right, name) == twips,
            _ => false
        };
    }

    // Word defaults an omitted vAnchor to text (MS-OI29500, Part 1, 17.3.1.11(g)).
    private static string? ReadLegacyFrameVerticalReference(XElement frame) =>
        frame.Attribute(WordprocessingNamespace + "vAnchor") is null ? "text" : ReadToken(frame, "vAnchor");

    private static bool SamePageFrameWithUnstatedHorizontalProperties(XElement first, XElement next)
    {
        XNamespace w = WordprocessingNamespace;
        var horizontalAnchor = next.Attribute(w + "hAnchor");
        var horizontalGap = next.Attribute(w + "hSpace");
        if (next.HasElements || next.Value.Length != 0 ||
            horizontalAnchor is not null && ReadToken(next, "hAnchor") != "page" ||
            horizontalGap is not null && (ReadFrameTwips(next, "hSpace") is not int gap ||
                gap != (ReadFrameTwips(first, "hSpace") ?? 0)))
            return false;

        var firstGeometry = first.Attributes().Where(IsGeometry);
        var nextGeometry = next.Attributes().Where(IsGeometry);
        return firstGeometry.Count() == nextGeometry.Count() &&
            firstGeometry.All(attribute => SameFrameProperty(first, next, attribute));

        bool IsGeometry(XAttribute attribute) => !attribute.IsNamespaceDeclaration &&
            attribute.Name != w + "hAnchor" && attribute.Name != w + "hSpace";
    }

    private static bool HasPaintedOrUnknownFrameBorder(XElement? borders)
    {
        XNamespace w = WordprocessingNamespace;
        return borders is not null &&
            (!borders.HasElements || borders.Elements().Any(edge => edge.Name.Namespace != w ||
                edge.Name.LocalName is not ("top" or "bottom" or "left" or "right" or "between" or "bar") ||
                ReadToken(edge, "val") is not ("nil" or "none")));
    }

    private static DocxStaticPageFrame? ReadStaticPageFrame(XElement paragraph, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        var properties = paragraph.Element(w + "pPr");
        if (properties?.Element(w + "framePr") is not { } frame) return null;
        XName? owner = DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name;
        bool header = owner == w + "hdr";
        if (!header && owner != w + "ftr") return null;
        if (HasPaintedOrUnknownFrameBorder(properties.Element(w + "pBdr")) ||
            properties.Element(w + "pPrChange") is not null ||
            frame.HasElements || frame.Value.Length != 0 ||
            frame.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != w || attribute.Name.LocalName is not
                    ("w" or "hAnchor" or "vAnchor" or "wrap" or "x" or "y"))) ||
            ReadToken(frame, "hAnchor") != "margin" ||
            ReadFrameTwips(frame, "w") is not int width || width <= 0 ||
            ReadFrameTwips(frame, "x") is not int x || x < 0 ||
            ReadFrameTwips(frame, "y") is not int y || y < 0 ||
            !HasOnlyParagraphText(paragraph.Elements(), token, allowTabs: false))
            return null;

        string? vertical = ReadToken(frame, "vAnchor");
        string? wrap = ReadToken(frame, "wrap");
        bool marginRelative = !header && vertical == "margin" && wrap == "notBeside";
        if (!marginRelative && vertical != "page") return null;

        return wrap switch
        {
            "none" when !header => new(x / 20d, y / 20d, width / 20d, DocxFloatingWrapKind.None),
            "around" => new(x / 20d, y / 20d, width / 20d, DocxFloatingWrapKind.Square),
            "notBeside" when !header => new(x / 20d, y / 20d, width / 20d, DocxFloatingWrapKind.TopAndBottom, marginRelative),
            _ => null
        };
    }

    private static DocxSectionCarrierFrame? ReadSectionCarrierFrame(XElement properties)
    {
        XNamespace w = WordprocessingNamespace;
        if (properties.Element(w + "framePr") is not { HasElements: false, Value.Length: 0 } frame ||
            ReadToken(frame, "hAnchor") != "page" || ReadLegacyFrameVerticalReference(frame) != "text" ||
            ReadToken(frame, "hRule") != "exact" || ReadToken(frame, "wrap") is not ("auto" or "around") ||
            HasPaintedOrUnknownFrameBorder(properties.Element(w + "pBdr")) ||
            frame.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != w || attribute.Name.LocalName is not
                    ("w" or "h" or "hRule" or "hAnchor" or "vAnchor" or "wrap" or "x" or "y"))) ||
            ReadFrameTwips(frame, "w") is not (> 0 and int width) ||
            ReadFrameTwips(frame, "h") is not (> 0 and int height) ||
            ReadFrameTwips(frame, "x") is not (>= 0 and int left) ||
            ReadFrameTwips(frame, "y") is not (>= 0 and int offset))
            return null;

        return new(OoxUnits.TwipsToPoints(left), OoxUnits.TwipsToPoints(width),
            OoxUnits.TwipsToPoints(offset), OoxUnits.TwipsToPoints(height));
    }

    private static DocxFloatingDrawing? ReadLegacyParagraphFrame(XElement frame, XElement? border,
        (int HeightTwips, double BaselineOffset)? dropCap, bool useImplicitMarginOffset = false, bool pageBreakBefore = false)
    {
        // Fixed heights use the authored viewport, with the same ink and
        // page-ownership checks as measured frames.
        string? horizontalReference = ReadToken(frame, "hAnchor");
        string? verticalReference = ReadLegacyFrameVerticalReference(frame);
        string? align = ReadToken(frame, "xAlign");
        string? wrap = ReadToken(frame, "wrap");
        string? heightRule = dropCap is not null ? "exact" : ReadToken(frame, "hRule");
        int? width = ReadFrameTwips(frame, "w");
        int? height = dropCap?.HeightTwips ?? ReadFrameTwips(frame, "h");
        int? x = ReadFrameTwips(frame, "x");
        int? y = ReadFrameTwips(frame, "y");
        int? hSpace = ReadFrameTwips(frame, "hSpace");
        int? vSpace = ReadFrameTwips(frame, "vSpace");
        // A saved page-relative frame already has its source anchor.
        XAttribute? anchorLock = frame.Attribute(WordprocessingNamespace + "anchorLock");
        // Explicit auto ignores the stored height. Word treats an omitted rule
        // with a positive height as a minimum, which this path does not lay out.
        bool automaticPageFrame = horizontalReference == "page" && verticalReference == "page" &&
            wrap == "notBeside" && heightRule is (null or "auto") && y is >= 0;
        bool automaticMarginFrame = horizontalReference == "margin" && verticalReference == "margin" &&
            heightRule is null or "auto";
        // The text-relative origin uses the live column and the following
        // paragraph. An explicit page break also admits a measured side frame.
        bool autoHeightColumnStart = pageBreakBefore && wrap == "around" && heightRule is null or "auto";
        bool columnFrame = horizontalReference == "text" && verticalReference == "text" &&
            wrap is ("around" or "notBeside") && (heightRule == "exact" || autoHeightColumnStart) &&
            align is null && (x is null or 0) && (y is null or >= 0);
        // An omitted width is intrinsic for a direct, unbordered side frame.
        // An explicit zero width retains its existing flow behavior.
        bool intrinsicWidth = dropCap is not null || frame.Attribute(WordprocessingNamespace + "w") is null && border is null &&
            horizontalReference == "margin" && verticalReference == "text" && wrap == "around";
        bool invalidHeight = heightRule == "exact" ? height is not > 0 :
            frame.Attribute(WordprocessingNamespace + "h") is not null &&
            (height is null or < 0 || heightRule is null && height != 0);
        if (frame.HasElements || frame.Value.Length != 0 ||
            frame.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != WordprocessingNamespace || attribute.Name.LocalName is not
                    ("w" or "h" or "hRule" or "hAnchor" or "vAnchor" or "wrap" or "x" or "xAlign" or "y" or "hSpace" or "vSpace" or "anchorLock") &&
                 (dropCap is null || attribute.Name.LocalName is not ("dropCap" or "lines")))) ||
            anchorLock is not null && (verticalReference != "page" ||
                !OoxBoolean.IsTrue(anchorLock.Value) && !OoxBoolean.IsOff(anchorLock.Value)) ||
            (!intrinsicWidth && width is not > 0) ||
            heightRule is not (null or "auto" or "exact") ||
            invalidHeight ||
            !columnFrame && horizontalReference is not ("margin" or "page") ||
            !automaticPageFrame && verticalReference != "text" && (verticalReference is not ("margin" or "page") ||
                (!automaticMarginFrame && heightRule != "exact") || wrap != "around" || y is not >= 0) ||
            wrap is not ("around" or "notBeside") ||
            align is not (null or "left" or "center" or "right" or "inside" or "outside") ||
            !columnFrame && !useImplicitMarginOffset && align is null && x is null ||
            frame.Attribute(WordprocessingNamespace + "x") is not null && x is null ||
            frame.Attribute(WordprocessingNamespace + "y") is not null && y is null ||
            frame.Attribute(WordprocessingNamespace + "hSpace") is not null && hSpace is not >= 0 ||
            frame.Attribute(WordprocessingNamespace + "vSpace") is not null && vSpace is not >= 0 ||
            !TryReadLegacyFrameOutline(border, out long strokeEmus, out long paddingEmus, out string? strokeColor))
            return null;

        long? extent = width is int twips ? FrameTwipsToEmus(twips) + strokeEmus + 2 * paddingEmus : null;
        string? fixedHeight = heightRule == "exact" ? ToOffsetEmus(height!.Value) : null;
        string inset = paddingEmus.ToString(CultureInfo.InvariantCulture);
        string horizontalGap = ToOffsetEmus(hSpace ?? 0);
        string verticalGap = ToOffsetEmus(vSpace ?? 0);
        return new DocxFloatingDrawing(
            DistanceTopValue: verticalGap, DistanceBottomValue: verticalGap,
            DistanceLeftValue: horizontalGap, DistanceRightValue: horizontalGap,
            SimplePositionValue: "0", RelativeHeightValue: "0", BehindDocumentValue: "0", LockedValue: null,
            LayoutInCellValue: null, AllowOverlapValue: null,
            ExtentCxValue: extent?.ToString(CultureInfo.InvariantCulture), ExtentCyValue: fixedHeight,
            HorizontalRelativeFromValue: columnFrame ? "column" : horizontalReference, HorizontalAlignValue: align,
            HorizontalOffsetValue: columnFrame || useImplicitMarginOffset ? "0" : x is int offset ? ToOffsetEmus(offset) : null,
            VerticalRelativeFromValue: verticalReference == "text" ? "paragraph" : verticalReference,
            VerticalAlignValue: null, VerticalOffsetValue: ToOffsetEmus(y ?? 0),
            WrapKind: wrap == "around" ? DocxFloatingWrapKind.Square : DocxFloatingWrapKind.TopAndBottom,
            WrapTextValue: wrap == "around" ? "bothSides" : null, ImageRelationshipId: null, Image: null,
            SourceParagraphIndex: null, SourceBlockIndex: null,
            TextBoxInsetLeftValue: inset, TextBoxInsetTopValue: inset, TextBoxInsetRightValue: inset, TextBoxInsetBottomValue: inset,
            TextBoxStrokeWidthEmuValue: strokeEmus.ToString(CultureInfo.InvariantCulture), TextBoxStrokeColorHex: strokeColor)
        { IsLegacyParagraphFrame = true, DropCapBaselineOffsetPoints = dropCap?.BaselineOffset };
    }

    private static bool TryReadLegacyFrameOutline(XElement? border, out long strokeEmus, out long paddingEmus, out string? strokeColor)
    {
        strokeEmus = paddingEmus = 0;
        strokeColor = null;
        if (border is null) return true;
        if (border.Elements().Count() != 4) return false;

        // Adjacent members with the same four straight borders have one outer
        // outline. The existing textbox painter keeps its stroke outside the text clip.
        XElement? top = border.Element(WordprocessingNamespace + "top");
        if (top is null || ReadToken(top, "val") != "single" || ReadFrameTwips(top, "sz") is not int size || size <= 0 ||
            (ReadFrameTwips(top, "space") ?? 0) < 0 || top.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != WordprocessingNamespace || attribute.Name.LocalName is not ("val" or "sz" or "space" or "color"))))
            return false;
        string color = ReadToken(top, "color") is null or "auto" ? "000000" : ReadToken(top, "color")!;
        if (color.Length != 6 || !color.All(Uri.IsHexDigit) ||
            !new[] { "left", "right", "bottom" }.All(name => border.Element(WordprocessingNamespace + name) is { } edge &&
                SameFrameAttributes(top, edge))) return false;
        long perPoint = (long)(OoxUnits.EmusPerInch / OoxUnits.PointsPerInch);
        strokeEmus = (size * perPoint) / 8;
        paddingEmus = (ReadFrameTwips(top, "space") ?? 0) * perPoint;
        strokeColor = color;
        return true;
    }

    private static bool AreAdjacentStoredBodyBlocks(XElement? previous, XElement next, CancellationToken token)
    {
        if (previous is null ||
            DocxSourceXml.FindStoredSourceOwner(previous, token, inlineContent: false) is not { } body ||
            body.Name != WordprocessingNamespace + "body" ||
            DocxSourceXml.FindStoredSourceOwner(next, token, inlineContent: false) != body)
            return false;

        // The layout sequence omits some markers and unknown blocks.
        // Confirm that only transparent wrappers separate these sources.
        return DocxSourceXml.EnumerateAdjacentStoredContent(previous, body, token, inlineContent: false).FirstOrDefault() == next;
    }

    private static XElement? AdjacentSourceElement(XElement element, bool previous)
    {
        for (XNode? node = previous ? element.PreviousNode : element.NextNode;
            node is not null; node = previous ? node.PreviousNode : node.NextNode)
            if (node is XElement sibling) return sibling;
        return null;
    }

    private static string? ReadToken(XElement element, string name) =>
        OoxXml.TrimXmlToken((string?)element.Attribute(WordprocessingNamespace + name));

    private static int? ReadFrameTwips(XElement element, string name) =>
        int.TryParse(ReadToken(element, name), NumberStyles.Integer, CultureInfo.InvariantCulture, out int twips) ? twips : null;

    private static long FrameTwipsToEmus(int twips) =>
        twips * (long)(OoxUnits.EmusPerInch / (OoxUnits.PointsPerInch * OoxUnits.TwipsPerPoint));

    private static string ToOffsetEmus(int twips) => FrameTwipsToEmus(twips).ToString(CultureInfo.InvariantCulture);
}
