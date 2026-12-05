using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private sealed record PendingLegacyParagraphFrame(XElement Properties, XElement? Border,
        XElement LastParagraph, int FirstBlock, int Count, DocxFloatingDrawing Drawing);

    private static void TrackLegacyParagraphFrame(XElement source, DocxParagraph paragraph, int block,
        ref PendingLegacyParagraphFrame? pending, ref List<DocxLegacyParagraphFrame>? frames, CancellationToken token)
    {
        var current = pending;
        pending = null;
        if (source.Parent?.Name != WordprocessingNamespace + "body" || paragraph.HasDeletedParagraphMark ||
            paragraph.HasStyleSeparator || paragraph.Revisions.Count != 0 || paragraph.PropertyRevision is not null)
            return;

        XElement? preceding = AdjacentSourceElement(source, previous: true);
        if (current?.LastParagraph != preceding) current = null;
        XElement? properties = source.Element(WordprocessingNamespace + "pPr");
        XElement? frame = properties?.Element(WordprocessingNamespace + "framePr");
        if (frame is null)
        {
            bool followsFramedTable = current?.LastParagraph.Name == WordprocessingNamespace + "tbl";
            if (current is not null && block == current.FirstBlock + current.Count + (paragraph.PageBreakBefore ? 1 : 0) &&
                (followsFramedTable
                    ? !paragraph.PageBreakBefore && properties?.Element(WordprocessingNamespace + "sectPr") is null
                    : paragraph.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text))))
            {
                (frames ??= []).Add(new(current.FirstBlock, current.Count, current.Drawing with { LayoutBlockIndex = block }));
            }
            return;
        }

        if (paragraph.PageBreakBefore || paragraph.KeepRules.KeepNext == true || paragraph.ListLabel is not null ||
            paragraph.BookmarkAnchors.Count != 0 || paragraph.CommentRanges.Count != 0 ||
            properties!.Element(WordprocessingNamespace + "sectPr") is not null || !HasOnlyParagraphText(source, token))
            return;

        XElement? border = properties.Element(WordprocessingNamespace + "pBdr");
        if (current is not null && block == current.FirstBlock + current.Count &&
            SameFrameAttributes(current.Properties, frame) && XNode.DeepEquals(current.Border, border))
        {
            pending = current with { LastParagraph = source, Count = current.Count + 1 };
        }
        else if (preceding?.Element(WordprocessingNamespace + "pPr")?.Element(WordprocessingNamespace + "framePr") is null &&
            ReadLegacyParagraphFrame(frame, border) is { } drawing)
        {
            pending = new(frame, border, source, block, 1, drawing);
        }
    }

    private static PendingLegacyParagraphFrame? ReadLegacyTableFrame(XElement source, DocxTable table, int block, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        if (source.Parent?.Name != w + "body" ||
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
                properties.Element(w + "pBdr") is not null || !HasOnlyParagraphText(paragraph, token, allowTabs: false) ||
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

    private static bool HasOnlyParagraphText(XElement source, CancellationToken token, bool allowTabs = true)
    {
        foreach (XElement child in source.Elements())
        {
            token.ThrowIfCancellationRequested();
            if (child.Name == WordprocessingNamespace + "pPr") continue;
            if (child.Name != WordprocessingNamespace + "r") return false;
            foreach (XElement runChild in child.Elements())
            {
                token.ThrowIfCancellationRequested();
                if (runChild.Name == WordprocessingNamespace + "rPr" &&
                    runChild.Element(WordprocessingNamespace + "rPrChange") is null) continue;
                if (runChild.Name != WordprocessingNamespace + "t" &&
                    (!allowTabs || runChild.Name != WordprocessingNamespace + "tab"))
                    return false;
            }
        }
        return true;
    }

    private static bool SameFrameAttributes(XElement left, XElement right)
    {
        var attributes = left.Attributes().Where(attribute => !attribute.IsNamespaceDeclaration);
        return !right.HasElements && right.Value.Length == 0 &&
            right.Attributes().Count(attribute => !attribute.IsNamespaceDeclaration) == attributes.Count() &&
            attributes.All(attribute => (string?)right.Attribute(attribute.Name) == attribute.Value);
    }

    private static DocxFloatingDrawing? ReadLegacyParagraphFrame(XElement frame, XElement? border)
    {
        // Fixed heights use the authored viewport, with the same ink and
        // page-ownership checks as measured frames.
        string? horizontalReference = ReadToken(frame, "hAnchor");
        string? verticalReference = ReadToken(frame, "vAnchor");
        string? align = ReadToken(frame, "xAlign");
        string? wrap = ReadToken(frame, "wrap");
        string? heightRule = ReadToken(frame, "hRule");
        int? height = ReadFrameTwips(frame, "h");
        int? x = ReadFrameTwips(frame, "x");
        int? y = ReadFrameTwips(frame, "y");
        int? hSpace = ReadFrameTwips(frame, "hSpace");
        int? vSpace = ReadFrameTwips(frame, "vSpace");
        // A saved page-relative frame already has its source anchor.
        XAttribute? anchorLock = frame.Attribute(WordprocessingNamespace + "anchorLock");
        // Explicit auto ignores the stored height. Word treats an omitted rule
        // with a positive height as a minimum, which this path does not lay out.
        bool invalidHeight = heightRule == "exact" ? height is not > 0 :
            frame.Attribute(WordprocessingNamespace + "h") is not null &&
            (height is null or < 0 || heightRule is null && height != 0);
        if (frame.HasElements || frame.Value.Length != 0 ||
            frame.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != WordprocessingNamespace || attribute.Name.LocalName is not
                    ("w" or "h" or "hRule" or "hAnchor" or "vAnchor" or "wrap" or "x" or "xAlign" or "y" or "hSpace" or "vSpace" or "anchorLock"))) ||
            anchorLock is not null && (verticalReference != "page" ||
                !OoxBoolean.IsTrue(anchorLock.Value) && !OoxBoolean.IsOff(anchorLock.Value)) ||
            ReadFrameTwips(frame, "w") is not int width || width <= 0 ||
            heightRule is not (null or "auto" or "exact") ||
            invalidHeight ||
            horizontalReference is not ("margin" or "page") ||
            verticalReference != "text" && (verticalReference is not ("margin" or "page") ||
                heightRule != "exact" || wrap != "around" || y is not >= 0) ||
            wrap is not ("around" or "notBeside") ||
            align is not (null or "left" or "center" or "right" or "inside" or "outside") ||
            align is null && x is null ||
            frame.Attribute(WordprocessingNamespace + "x") is not null && x is null ||
            frame.Attribute(WordprocessingNamespace + "y") is not null && y is null ||
            frame.Attribute(WordprocessingNamespace + "hSpace") is not null && hSpace is not >= 0 ||
            frame.Attribute(WordprocessingNamespace + "vSpace") is not null && vSpace is not >= 0 ||
            !TryReadLegacyFrameOutline(border, out long strokeEmus, out long paddingEmus, out string? strokeColor))
            return null;

        long extent = FrameTwipsToEmus(width) + strokeEmus + 2 * paddingEmus;
        string? fixedHeight = heightRule == "exact" ? ToOffsetEmus(height!.Value) : null;
        string inset = paddingEmus.ToString(CultureInfo.InvariantCulture);
        string horizontalGap = ToOffsetEmus(hSpace ?? 0);
        string verticalGap = ToOffsetEmus(vSpace ?? 0);
        return new DocxFloatingDrawing(
            DistanceTopValue: verticalGap, DistanceBottomValue: verticalGap,
            DistanceLeftValue: horizontalGap, DistanceRightValue: horizontalGap,
            SimplePositionValue: "0", RelativeHeightValue: "0", BehindDocumentValue: "0", LockedValue: null,
            LayoutInCellValue: null, AllowOverlapValue: null,
            ExtentCxValue: extent.ToString(CultureInfo.InvariantCulture), ExtentCyValue: fixedHeight,
            HorizontalRelativeFromValue: horizontalReference, HorizontalAlignValue: align,
            HorizontalOffsetValue: x is int offset ? ToOffsetEmus(offset) : null,
            VerticalRelativeFromValue: verticalReference == "text" ? "paragraph" : verticalReference,
            VerticalAlignValue: null, VerticalOffsetValue: ToOffsetEmus(y ?? 0),
            WrapKind: wrap == "around" ? DocxFloatingWrapKind.Square : DocxFloatingWrapKind.TopAndBottom,
            WrapTextValue: wrap == "around" ? "bothSides" : null, ImageRelationshipId: null, Image: null,
            SourceParagraphIndex: null, SourceBlockIndex: null,
            TextBoxInsetLeftValue: inset, TextBoxInsetTopValue: inset, TextBoxInsetRightValue: inset, TextBoxInsetBottomValue: inset,
            TextBoxStrokeWidthEmuValue: strokeEmus.ToString(CultureInfo.InvariantCulture), TextBoxStrokeColorHex: strokeColor)
        { IsLegacyParagraphFrame = true };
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
