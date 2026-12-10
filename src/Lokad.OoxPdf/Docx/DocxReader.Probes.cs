using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static int EmitUnsupportedFeatureDiagnostics(
        OoxPackage package,
        XDocument document,
        string partName,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxStyleSet resolvedStyles,
        DocxMarkupContext markupContext,
        OoxPdfDocxMarkupMode revisionFilteringMarkupMode,
        int bodyEquationSourceCount,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        HashSet<string> warnedParts,
        CancellationToken cancellationToken,
        bool supportsPageHeaderWrap,
        bool showBreaksInFrames,
        Dictionary<string, int>? deferredHeaderMarginTabs)
    {
        if (diagnosticSink is null)
        {
            return 0;
        }

        cancellationToken.ThrowIfCancellationRequested();
        var emitted = new HashSet<string>(StringComparer.Ordinal);

        // Common Strict DOCX vocabulary is adapted at package load; preserve the
        // origin warning because dialect-specific constructs remain unsupported.
        if (OoxNamespaces.HasStrictOoxmlOrigin(document))
        {
            diagnosticSink(new OoxPdfDiagnostic(
                "OOXML_STRICT_DIALECT",
                OoxPdfSeverity.Warning,
                "Strict DOCX content was detected; common markup is supported, but dialect-specific constructs may be missing.",
                partName,
                SlideIndex: null,
                PageIndex: null,
                Feature: "strict-dialect",
                Fallback: "Partial"));
        }

        if (OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document))
        {
            diagnosticSink(OoxMarkupCompatibility.CreateMustUnderstandWarning(partName));
        }

        void Emit(string id, string feature, string diagnosticPartName = "", string fallback = "Ignored")
        {
            cancellationToken.ThrowIfCancellationRequested();
            string key = id is "DOCX_UNSUPPORTED_EQUATION" or "DOCX_UNSUPPORTED_SYMBOL" or "DOCX_UNSUPPORTED_ALT_CHUNK" or
                "DOCX_INLINE_BIDI_APPROXIMATION" or "DOCX_POSITIONAL_TAB_APPROXIMATION" or "DOCX_PHONETIC_GUIDE_APPROXIMATION" or
                "DOCX_UNSUPPORTED_VML"
                ? id + "\0" + diagnosticPartName : id;
            if (!emitted.Add(key))
            {
                return;
            }

            diagnosticSink(new OoxPdfDiagnostic(
                id,
                OoxPdfSeverity.Warning,
                fallback is "Approximated" or "Source order" or "Space" or "Base text"
                    ? $"DOCX feature '{feature}' was detected and approximated."
                    : $"Unsupported DOCX feature '{feature}' was detected and ignored or approximated.",
                diagnosticPartName.Length == 0 ? partName : diagnosticPartName,
                SlideIndex: null,
                PageIndex: null,
                Feature: feature,
                Fallback: fallback));
        }
        // RV09: static payload checks shared by the body document and related stories.
        // Related-story payloads render, so they diagnose with their own part provenance.
        void EmitStaticPayloadDiagnostics(XDocument probeDocument, string probePartName, int? knownEquationSourceCount = null)
        {
            foreach (XElement import in EnumerateDrawingPayload(probeDocument, WordprocessingNamespace + "altChunk", cancellationToken))
            {
                if (IsInsideExcludedRevisionContainer(import, revisionFilteringMarkupMode) ||
                    import.Ancestors(WordprocessingNamespace + "tr").Any(row => !IsIncludedTableRow(row, revisionFilteringMarkupMode, cancellationToken)))
                    continue;

                Emit("DOCX_UNSUPPORTED_ALT_CHUNK", "alternate-format imported content", probePartName);
                break;
            }

            foreach (XElement symbol in probeDocument.Descendants(WordprocessingNamespace + "sym"))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (symbol.Parent?.Name == WordprocessingNamespace + "r" &&
                    !IsHiddenFloatingDrawingPayload(symbol) && !TryReadSymbol(symbol, out _, out _))
                {
                    Emit("DOCX_UNSUPPORTED_SYMBOL", "malformed or nonprinting symbol payload", probePartName, "Replacement character");
                    break;
                }
            }
            var directionalScopes = EnumerateDrawingPayload(probeDocument, WordprocessingNamespace + "dir", cancellationToken)
                .Concat(EnumerateDrawingPayload(probeDocument, WordprocessingNamespace + "bdo", cancellationToken));
            foreach (XElement source in directionalScopes)
            {
                if (source.HasElements && HasIncludedInlineOwner(source, source.Ancestors()))
                {
                    Emit("DOCX_INLINE_BIDI_APPROXIMATION", "inline bidirectional direction", probePartName, "Source order");
                    break;
                }
            }
            int headerTabCount = 0;
            foreach (XElement tab in EnumerateDrawingPayload(probeDocument, WordprocessingNamespace + "ptab", cancellationToken))
            {
                if (tab.Parent is not { } run || run.Name != WordprocessingNamespace + "r" ||
                    !HasIncludedInlineOwner(tab, run.Ancestors())) continue;
                if (deferredHeaderMarginTabs is not null && run.Parent is { } paragraph &&
                    ReadHeaderMarginTabSource(paragraph, cancellationToken) is not null)
                {
                    headerTabCount++;
                    continue;
                }

                Emit("DOCX_POSITIONAL_TAB_APPROXIMATION", "absolute alignment tab", probePartName, "Space");
                headerTabCount = 0;
                break;
            }
            if (headerTabCount != 0)
                deferredHeaderMarginTabs!.Add(probePartName, headerTabCount);
            foreach (XElement ruby in EnumerateDrawingPayload(probeDocument, WordprocessingNamespace + "ruby", cancellationToken))
            {
                if (ruby.Parent is { } run && run.Name == WordprocessingNamespace + "r" &&
                    HasIncludedInlineOwner(ruby, run.Ancestors()))
                {
                    Emit("DOCX_PHONETIC_GUIDE_APPROXIMATION", "phonetic guide", probePartName, "Base text");
                    break;
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (HasUnsupportedComplexFields(probeDocument, revisionFilteringMarkupMode, cancellationToken))
            {
                Emit("DOCX_UNSUPPORTED_COMPLEX_FIELD", "complex field", probePartName, "Ignored");
            }

            cancellationToken.ThrowIfCancellationRequested();
            // A fully excluded story may have no parsed body at all. Filter at
            // the source probe too, rather than retaining empty layout stories
            // merely to suppress their later warning.
            int equationSourceCount = knownEquationSourceCount ??
                InspectEquationSources(probeDocument, revisionFilteringMarkupMode, cancellationToken).Count;
            if (equationSourceCount != 0)
            {
                Emit("DOCX_UNSUPPORTED_EQUATION", "equation", probePartName, "Ignored");
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (EnumerateDrawingPayload(probeDocument, WordprocessingNamespace + "object", cancellationToken).Any())
            {
                Emit("DOCX_UNSUPPORTED_OLE_OBJECT", "OLE object", probePartName, "Ignored");
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (EnumerateDrawingPayload(probeDocument, ChartNamespace + "chart", cancellationToken).Any())
            {
                Emit("DOCX_UNSUPPORTED_CHART", "chart drawing payload", probePartName, "Ignored");
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (probeDocument.Descendants().Any(element => element.Name.Namespace == DiagramNamespace && IsVisibleDrawingPayload(element)))
            {
                Emit("DOCX_UNSUPPORTED_SMARTART", "SmartArt diagram payload", probePartName, "Ignored");
            }

        }

        bool HasIncludedInlineOwner(XElement source, IEnumerable<XElement> ancestors)
        {
            XName? owner = ancestors.FirstOrDefault(ancestor => !IsVisibleRunContainer(ancestor, revisionFilteringMarkupMode))?.Name;
            return (owner == WordprocessingNamespace + "p" || DocxMathParser.IsMathRow(owner)) &&
                !IsInsideExcludedRevisionContainer(source, revisionFilteringMarkupMode) &&
                !source.Ancestors(WordprocessingNamespace + "tr").Any(row => !IsIncludedTableRow(row, revisionFilteringMarkupMode, cancellationToken));
        }

        void EmitDrawingPayloadDiagnostics(XDocument probeDocument, string probePartName,
            IReadOnlyDictionary<string, OoxRelationship> probeRelationships)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (EnumerateFloatingAnchors(probeDocument, cancellationToken)
                .Any(anchor => IsUnsupportedFloatingDrawingAnchor(anchor, probeRelationships,
                    HasDrawingPageOwner(anchor), cancellationToken, supportsPageHeaderWrap, resolvedStyles)))
            {
                Emit("DOCX_UNSUPPORTED_FLOATING_DRAWING", "floating drawing", probePartName, "Ignored");
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (HasUnsupportedVml(probeDocument, package, probeRelationships, cancellationToken))
            {
                Emit("DOCX_UNSUPPORTED_VML", "VML drawing payload", probePartName, "Ignored");
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (HasExternalDrawingImage(probeDocument, probeRelationships, cancellationToken))
            {
                Emit("DOCX_UNSUPPORTED_EXTERNAL_IMAGE", "external drawing image", probePartName, "Ignored");
            }
        }

        // Final/Original intentionally omit printed comments. Only a requested
        // comment view needs the existing approximation warning.
        if (markupContext.ApproximatesComments &&
            (document.Descendants(WordprocessingNamespace + "commentRangeStart").Any() ||
             document.Descendants(WordprocessingNamespace + "commentReference").Any()))
        {
            string diagnosticPartName = ResolveRelatedPartNameOrDefault(package, partName, CommentsRelationshipType, cancellationToken);
            Emit(
                "DOCX_APPROXIMATED_COMMENTS",
                "comments",
                diagnosticPartName,
                fallback: "Approximated");
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (HasUnsupportedTrackedChanges(document, markupContext.ApproximatesTrackedChanges, cancellationToken))
        {
            if (markupContext.ApproximatesTrackedChanges)
            {
                Emit(
                    "DOCX_APPROXIMATED_TRACKED_CHANGES",
                    "tracked changes",
                    diagnosticPartName: "",
                    fallback: "Approximated");
            }
            else
            {
                Emit("DOCX_UNSUPPORTED_TRACKED_CHANGES", "tracked changes");
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (HasFormattingTrackedChanges(document))
        {
            Emit(
                markupContext.ApproximatesFormattingRevisions
                    ? "DOCX_APPROXIMATED_FORMATTING_REVISIONS"
                    : "DOCX_UNSUPPORTED_FORMATTING_REVISIONS",
                "formatting revisions",
                diagnosticPartName: "",
                fallback: markupContext.ApproximatesFormattingRevisions ? "Approximated" : "Ignored");
        }

        EmitStaticPayloadDiagnostics(document, partName, bodyEquationSourceCount);

        EmitDrawingPayloadDiagnostics(document, partName, relationships);

        cancellationToken.ThrowIfCancellationRequested();
        var (bodyColumnBreaks, hasUnsupportedColumnBreak) = InspectColumnBreaks(
            document, resolvedStyles, revisionFilteringMarkupMode, showBreaksInFrames, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        if (HasUnsupportedMultiColumnSection(document, bodyColumnBreaks, hasUnsupportedColumnBreak))
        {
            Emit("DOCX_UNSUPPORTED_MULTI_COLUMN", "multi-column balancing or in-flow section columns", diagnosticPartName: "", fallback: "Sequential flow uses the available column frames");
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (hasUnsupportedColumnBreak)
        {
            Emit("DOCX_UNSUPPORTED_MANUAL_BREAK", "unsupported manual column break container", diagnosticPartName: "", fallback: "Visible body column breaks are supported");
        }

        int continuousSectionWarnings = 0;
        XElement? body = document.Root?.Element(WordprocessingNamespace + "body");
        foreach (XElement section in document.Descendants(WordprocessingNamespace + "pPr")
            .Elements(WordprocessingNamespace + "sectPr"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            string? type = (string?)section.Element(WordprocessingNamespace + "type")?.Attribute(WordprocessingNamespace + "val");
            if (!IsUnsupportedParagraphSectionBreak(type)) continue;
            XElement? paragraph = section.Parent?.Parent;
            if (string.Equals(type, "continuous", StringComparison.OrdinalIgnoreCase) &&
                body is not null && paragraph?.Name == WordprocessingNamespace + "p" &&
                HasContinuousSectionGeometryOnly(section) &&
                DocxSourceXml.FindStoredSourceOwner(paragraph, cancellationToken, inlineContent: false) == body)
            {
                continuousSectionWarnings++;
                continue;
            }

            // Keep the original warning for unknown or non-body source
            // declarations, even if other sections obtain their exact frames.
            diagnosticSink(CreateParagraphSectionBreakWarning(partName));
            continuousSectionWarnings = 0;
            break;
        }

        XDocument? styles = LoadRelatedXmlPart(package, partName, StylesRelationshipType, out string? stylesPartName, cancellationToken, diagnosticSink, warnedParts);
        if (styles is not null)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (styles.Descendants(WordprocessingNamespace + "style")
                .Elements(WordprocessingNamespace + "pPr")
                .Elements(WordprocessingNamespace + "spacing")
                .Any(HasUnsupportedParagraphSpacingVariant))
            {
                Emit("DOCX_STYLE_PARAGRAPH_SPACING", "style paragraph spacing variant", stylesPartName ?? partName, "Approximated");
            }

            if (HasUnsupportedTableBorderStyle(styles))
            {
                Emit("DOCX_TABLE_BORDER_STYLE", "table border style", stylesPartName ?? partName, "Approximated");
            }

            if (HasUnsupportedTableCellTextDirection(styles))
            {
                Emit("DOCX_TABLE_TEXT_DIRECTION", "table cell text direction", stylesPartName ?? partName, "Approximated");
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (HasUnsupportedTableBorderStyle(document))
        {
            Emit("DOCX_TABLE_BORDER_STYLE", "table border style", partName, "Approximated");
        }

        if (HasUnsupportedTableCellTextDirection(document))
        {
            Emit("DOCX_TABLE_TEXT_DIRECTION", "table cell text direction", partName, "Approximated");
        }

        if (HasUnsupportedSectionTextDirection(body, revisionFilteringMarkupMode, cancellationToken))
        {
            Emit("DOCX_SECTION_TEXT_DIRECTION", "section text direction", partName, "Horizontal body flow");
        }

        XDocument? numbering = LoadRelatedXmlPart(package, partName, NumberingRelationshipType, out string? numberingPartName, cancellationToken, diagnosticSink, warnedParts);
        if (numbering is not null &&
            numbering.Descendants(WordprocessingNamespace + "lvl")
                .Any(HasUnsupportedNumberingIndent))
        {
            Emit("DOCX_NUMBERING_INDENT", "numbering level indent", numberingPartName ?? partName, "Approximated");
        }

        cancellationToken.ThrowIfCancellationRequested();
        if (document.Descendants(WordprocessingNamespace + "ind").Any(HasCharacterUnitIndent) ||
            styles?.Descendants(WordprocessingNamespace + "ind").Any(HasCharacterUnitIndent) == true ||
            numbering?.Descendants(WordprocessingNamespace + "ind").Any(HasCharacterUnitIndent) == true)
        {
            Emit("DOCX_UNSUPPORTED_CHARACTER_UNIT_INDENT", "character-unit paragraph indent");
        }

        if (package.Parts.Any(p => p.Name.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase) ||
            p.ContentType.Contains("vbaProject", StringComparison.OrdinalIgnoreCase)))
        {
            Emit("DOCX_UNSUPPORTED_MACRO", "macro");
        }
        // Related-story payloads render through their own stories, so probe them too.
        foreach ((string storyPartName, XDocument storyDocument) in LoadProbeStoryDocuments(package, document, relationships, cancellationToken))
        {
            if (storyDocument.Root is { } story &&
                (story.Name == WordprocessingNamespace + "hdr" || story.Name == WordprocessingNamespace + "ftr"))
            {
                foreach (var paragraph in story.Elements(WordprocessingNamespace + "p"))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (paragraph.Element(WordprocessingNamespace + "pPr")?.Element(WordprocessingNamespace + "sectPr") is null) continue;
                    diagnosticSink(new OoxPdfDiagnostic("DOCX_UNSUPPORTED_STATIC_SECTION_BREAK", OoxPdfSeverity.Warning,
                        "Paragraph section properties in a header or footer are ignored.", storyPartName,
                        SlideIndex: null, PageIndex: null, Feature: "header or footer paragraph section properties", Fallback: "Ignored"));
                    break;
                }
            }
            EmitStaticPayloadDiagnostics(storyDocument, storyPartName);
            var storyRelationships = package.GetRelationshipDictionary(storyPartName, cancellationToken);
            EmitDrawingPayloadDiagnostics(storyDocument, storyPartName, storyRelationships);
        }

        return continuousSectionWarnings;
    }


    // Static stories use the same source references as their live readers. Notes
    // and comments retain their existing part-level diagnostics.
    // Parts that fail to load are skipped here; their story readers diagnose load
    // failures independently when the stories render.
    private static IEnumerable<(string PartName, XDocument Document)> LoadProbeStoryDocuments(
        OoxPackage package,
        XDocument document,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        CancellationToken cancellationToken)
    {
        var stories = EnumerateReferencedStaticStories(document, relationships, HeaderRelationshipType, "headerReference", cancellationToken)
            .Concat(EnumerateReferencedStaticStories(document, relationships, FooterRelationshipType, "footerReference", cancellationToken))
            .Select(story => story.Relationship)
            .Concat(relationships.Values.Where(relationship => relationship.Type is
                FootnotesRelationshipType or EndnotesRelationshipType or CommentsRelationshipType));
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (OoxRelationship relationship in stories)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (relationship.IsExternal || relationship.ResolvedTarget is not { } target || !seen.Add(target))
            {
                continue;
            }

            OoxPart? part = package.GetPart(target);
            if (part is null) continue;
            XDocument storyDocument;
            try { storyDocument = package.LoadXml(part, cancellationToken); }
            catch (InvalidDataException) { continue; }
            yield return (target, storyDocument);
        }
    }

    private static bool IsUnsupportedFloatingDrawingAnchor(XElement anchor, IReadOnlyDictionary<string, OoxRelationship> relationships,
        bool hasPageOwner, CancellationToken token, bool supportsPageHeaderWrap, DocxStyleSet styles)
    {
        if (hasPageOwner && ReadHeaderRuleStroke(anchor, styles, token) is not null) return false;
        XElement? extent = anchor.Element(WordprocessingDrawingNamespace + "extent");
        if (!HasPositiveEmuAttribute(extent, "cx") || !HasPositiveEmuAttribute(extent, "cy"))
        {
            return true;
        }

        var themeColors = styles.RunThemeColors;
        if (supportsPageHeaderWrap && ReadPageHeaderWrapFill(anchor, themeColors, token) is not null ||
            hasPageOwner && (ReadBodyWrapFill(anchor, themeColors, token, out _) is not null ||
                ReadCellSquareWrapFill(anchor, themeColors, token) is not null ||
                ReadHiddenCellAnchorFill(anchor, themeColors, token) is not null ||
                ReadCellBackgroundFill(anchor, themeColors, token) is not null)) return false;
        bool hasImage = HasSupportedFloatingDrawingImage(anchor, relationships, token);
        if (!hasImage &&
            !EnumerateDrawingPayload(anchor, WordprocessingNamespace + "txbxContent", token).Any(content => content.HasElements))
        {
            return true;
        }

        // The renderer checks whether this syntax obtained its placed
        // source frame. Other positioning and payload diagnostics stay here.
        bool bodySquarePicture = hasImage &&
            DocxFloatingWrapKindExtensions.ReadSquareWrapSide((string?)anchor.Element(WordprocessingDrawingNamespace + "wrapSquare")?.Attribute("wrapText")) is not null &&
            DocxSourceXml.FindStoryRoot(anchor)?.Name == WordprocessingNamespace + "body" &&
            anchor.Ancestors(WordprocessingNamespace + "p").Any() && !anchor.Ancestors(WordprocessingNamespace + "tc").Any() &&
            !EnumerateDrawingPayload(anchor, WordprocessingNamespace + "txbxContent", token).Any(content => content.HasElements);
        bool allowSourcePosition = hasPageOwner &&
            (anchor.Element(WordprocessingDrawingNamespace + "wrapNone") is not null ||
             anchor.Element(WordprocessingDrawingNamespace + "wrapTopAndBottom") is not null || bodySquarePicture);
        XElement? horizontal = anchor.Element(WordprocessingDrawingNamespace + "positionH");
        XElement? vertical = anchor.Element(WordprocessingDrawingNamespace + "positionV");
        return !IsSupportedFloatingWrap(anchor) || ReadSimpleAnchorPosition(anchor) is null &&
            (!(IsSupportedHorizontalAnchorPosition(horizontal) ||
                allowSourcePosition && IsTextRelativePosition(horizontal, horizontal: true)) ||
             !(IsSupportedVerticalAnchorPosition(vertical) ||
                allowSourcePosition && IsTextRelativePosition(vertical, horizontal: false)));

        static bool IsTextRelativePosition(XElement? position, bool horizontal)
        {
            string? reference = ReadAnchorReferenceToken(position);
            return DocxFloatingDrawing.IsTextRelativeReference(reference, horizontal) &&
                position?.Element(WordprocessingDrawingNamespace + "align") is null &&
                (long.TryParse((string?)position?.Element(WordprocessingDrawingNamespace + "posOffset"),
                    NumberStyles.Integer, CultureInfo.InvariantCulture, out _) ||
                    DocxFloatingDrawing.IsSupportedTextRelativePercentageOffset(reference, ReadPercentageOffset(position), horizontal));
        }
    }

    private static bool HasSupportedFloatingDrawingImage(XElement anchor, IReadOnlyDictionary<string, OoxRelationship> relationships,
        CancellationToken token)
    {
        string? relationshipId = ReadDrawingImageRelationshipId(anchor, token);
        return relationshipId is not null &&
            relationships.TryGetValue(relationshipId, out OoxRelationship? relationship) &&
            !relationship.IsExternal &&
            relationship.ResolvedTarget is not null;
    }

    private static bool HasExternalDrawingImage(XDocument document, IReadOnlyDictionary<string, OoxRelationship> relationships,
        CancellationToken token)
    {
        foreach (XElement blip in EnumerateDrawingPayload(document, DrawingNamespace + "blip", token))
        {
            string? relationshipId =
                (string?)blip.Attribute(RelationshipsNamespace + "link") ??
                (string?)blip.Attribute(RelationshipsNamespace + "embed");
            if (relationshipId is not null &&
                relationships.TryGetValue(relationshipId, out OoxRelationship? relationship) &&
                relationship.IsExternal)
            {
                return true;
            }
        }

        return false;
    }

    private static bool HasUnsupportedVml(XDocument document, OoxPackage package, IReadOnlyDictionary<string, OoxRelationship> relationships,
        CancellationToken token)
    {
        foreach (XElement element in document.Descendants().Where(element => element.Name.Namespace == VmlNamespace))
        {
            token.ThrowIfCancellationRequested();
            if (IsVisibleDrawingPayload(element) && !IsSupportedVmlElement(element, package, relationships, token))
            {
                return true;
            }
        }

        return false;
    }

    private static bool IsSupportedVmlElement(XElement element, OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships, CancellationToken token)
    {
        return IsSupportedVmlImageElement(element, package, relationships) ||
            IsSupportedVmlTextBoxElement(element) || IsSupportedVmlArrowElement(element, token) ||
            ReadVmlHorizontalRuleShape(element, token) is not null ||
            IsInertVmlDefinitionElement(element);
    }

    private static bool IsSupportedVmlImageElement(XElement element, OoxPackage package, IReadOnlyDictionary<string, OoxRelationship> relationships)
    {
        if (IsVmlImageOwner(element))
        {
            return IsSupportedVmlImageShape(element, package, relationships);
        }

        if (element.Name == VmlNamespace + "imagedata")
        {
            return element.Ancestors().Any(shape => IsVmlImageOwner(shape) && IsSupportedVmlImageShape(shape, package, relationships));
        }

        return false;
    }

    private static bool IsSupportedVmlTextBoxElement(XElement element)
    {
        if (element.Name == VmlNamespace + "shape")
        {
            return IsSupportedVmlTextBoxShape(element);
        }

        if (element.Name == VmlNamespace + "textbox")
        {
            return element.Ancestors(VmlNamespace + "shape").Any(IsSupportedVmlTextBoxShape);
        }

        return false;
    }

    private static bool IsSupportedVmlTextBoxShape(XElement shape)
    {
        return shape.Descendants(WordprocessingNamespace + "txbxContent").Any() &&
            !shape.Descendants(WordprocessingNamespace + "tbl").Any() &&
            shape
                .Descendants()
                .Where(element => element.Name.Namespace == VmlNamespace)
                .All(element => element.Name == VmlNamespace + "textbox");
    }

    private static bool IsInertVmlDefinitionElement(XElement element)
    {
        return element.Name == VmlNamespace + "shapetype" ||
            element.Name == VmlNamespace + "stroke" ||
            element.Name == VmlNamespace + "path";
    }

    private static bool IsSupportedVmlImageShape(XElement shape, OoxPackage package, IReadOnlyDictionary<string, OoxRelationship> relationships)
    {
        return TryReadVmlImageShape(
                shape,
                package,
                relationships,
                out _,
                out _,
                out _,
                out _) &&
            shape
                .Descendants()
                .Where(element => element.Name.Namespace == VmlNamespace)
                .All(element => element.Name == VmlNamespace + "imagedata");
    }

    private static bool IsSupportedHorizontalAnchorPosition(XElement? position)
    {
        bool hasPageOwner = HasDrawingPageOwner(position);
        return IsSupportedAnchorPosition(
            position,
            relativeFrom => DocxFloatingDrawing.SupportsFacingPageHorizontalAlignment(relativeFrom) || relativeFrom is "leftmargin" or "rightmargin" ||
                hasPageOwner && relativeFrom is "insidemargin" or "outsidemargin",
            (relativeFrom, align) => align is "left" or "center" or "right" ||
                hasPageOwner && (align is "inside" or "outside") &&
                DocxFloatingDrawing.SupportsFacingPageHorizontalAlignment(relativeFrom));
    }

    private static bool IsSupportedVerticalAnchorPosition(XElement? position)
    {
        bool hasPageOwner = HasDrawingPageOwner(position);
        return IsSupportedAnchorPosition(
            position,
            relativeFrom => relativeFrom is "page" or "margin" or "paragraph" or "topmargin" or "bottommargin" ||
                hasPageOwner && relativeFrom is "insidemargin" or "outsidemargin",
            static (_, align) => align is "top" or "center" or "bottom");
    }

    private static bool HasDrawingPageOwner(XElement? position) =>
        position?.Document?.Root?.Name.LocalName is "document" or "hdr" or "ftr";

    private static bool IsSupportedAnchorPosition(
        XElement? position,
        Func<string, bool> supportsRelativeFrom,
        Func<string, string, bool> supportsAlign)
    {
        if (position is null)
        {
            return false;
        }

        string? relativeFrom = ReadAnchorReferenceToken(position)?.ToLowerInvariant();
        if (relativeFrom is null || !supportsRelativeFrom(relativeFrom))
        {
            return false;
        }

        string? align = OoxXml.TrimXmlToken((string?)position.Element(WordprocessingDrawingNamespace + "align"))?.ToLowerInvariant();
        if (align is not null)
        {
            return supportsAlign(relativeFrom, align);
        }

        return long.TryParse(
            (string?)position.Element(WordprocessingDrawingNamespace + "posOffset"),
            NumberStyles.Integer,
            CultureInfo.InvariantCulture,
            out _) || ReadPercentageOffset(position).HasValue;
    }

    private static bool IsSupportedFloatingWrap(XElement anchor)
    {
        XElement? wrap = anchor.Elements()
            .FirstOrDefault(element =>
                element.Name.Namespace == WordprocessingDrawingNamespace &&
                element.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal));
        return wrap?.Name.LocalName is null ||
            wrap.Name.LocalName.Equals("wrapNone", StringComparison.OrdinalIgnoreCase) ||
            wrap.Name.LocalName.Equals("wrapSquare", StringComparison.OrdinalIgnoreCase) ||
            wrap.Name.LocalName.Equals("wrapTight", StringComparison.OrdinalIgnoreCase) ||
            wrap.Name.LocalName.Equals("wrapThrough", StringComparison.OrdinalIgnoreCase) ||
            wrap.Name.LocalName.Equals("wrapTopAndBottom", StringComparison.OrdinalIgnoreCase);
    }

    private static bool HasPositiveEmuAttribute(XElement? element, string attributeName)
    {
        return long.TryParse(
            (string?)element?.Attribute(attributeName),
            NumberStyles.Integer,
            CultureInfo.InvariantCulture,
            out long value) &&
            value > 0;
    }

    // Keep source-only layout contributors outside the measured same-geometry
    // cohort even when the modeled page boxes would compare equal.
    private static bool HasContinuousSectionGeometryOnly(XElement? section) =>
        section is not null && section.Elements().All(element => element.Name.Namespace == WordprocessingNamespace &&
            (element.Name.LocalName is "type" or "pgSz" or "pgMar" or "cols" ||
             element.Name.LocalName == "docGrid" && !element.HasElements &&
             (string?)element.Attribute(WordprocessingNamespace + "type") == "default" &&
             element.Attributes().All(attribute => attribute.IsNamespaceDeclaration ||
                 attribute.Name.Namespace == WordprocessingNamespace && attribute.Name.LocalName is "type" or "linePitch" or "charSpace")));

    private static bool IsUnsupportedParagraphSectionBreak(string? typeValue) => typeValue is not null &&
        !typeValue.Equals("nextPage", StringComparison.OrdinalIgnoreCase) &&
        !typeValue.Equals("oddPage", StringComparison.OrdinalIgnoreCase) &&
        !typeValue.Equals("evenPage", StringComparison.OrdinalIgnoreCase);

    private static bool HasCompleteContinuousSectionSource(IReadOnlyList<DocxBodyElement> body,
        int expectedCount, CancellationToken token)
    {
        // The initial section's declaration has no earlier boundary. In this
        // complete chain every stored break closes one section and opens
        // another continuous section, including the authored terminal one.
        int count = 0;
        foreach (var element in body)
        {
            token.ThrowIfCancellationRequested();
            if (element is not DocxSectionBreakElement section) continue;
            if (section is not { TypeValue: DocxSectionBreakType.Continuous, Revisions.Count: 0 }) return false;
            count++;
        }
        return count == expectedCount;
    }

    internal static OoxPdfDiagnostic CreateParagraphSectionBreakWarning(string partName) =>
        new("DOCX_UNSUPPORTED_SECTION_BREAK", OoxPdfSeverity.Warning,
            "Unsupported DOCX feature 'continuous or unknown paragraph section break' was detected and ignored or approximated.",
            partName, SlideIndex: null, PageIndex: null, Feature: "continuous or unknown paragraph section break",
            Fallback: "Partially supported");

    private static bool HasUnsupportedMultiColumnSection(XDocument document, int bodyColumnBreaks, bool hasUnsupportedColumnBreak)
    {
        XName columnsName = WordprocessingNamespace + "cols";
        var multiColumnDeclarations = document.Descendants(columnsName)
            .Select(columns => (Source: columns, Count: DocxSectionBreakElement.ResolveColumnCount(
                DocxSectionBreakElement.ParseColumnCount((string?)columns.Attribute(WordprocessingNamespace + "num")),
                (string?)columns.Attribute(WordprocessingNamespace + "equalWidth"),
                columns.Elements(WordprocessingNamespace + "col").Count())))
            .Where(columns => columns.Count is > 1).ToArray();
        XElement? finalColumns = document.Root?.Element(WordprocessingNamespace + "body")
            ?.Element(WordprocessingNamespace + "sectPr")?.Element(columnsName);
        return multiColumnDeclarations.Length != 0 &&
            (hasUnsupportedColumnBreak || multiColumnDeclarations.Length != 1 ||
                !ReferenceEquals(finalColumns, multiColumnDeclarations[0].Source) ||
                bodyColumnBreaks != multiColumnDeclarations[0].Count - 1);
    }

    private static (int BodyColumnBreaks, bool HasUnsupportedColumnBreak) InspectColumnBreaks(
        XDocument document, DocxStyleSet styles, OoxPdfDocxMarkupMode markupMode, bool showBreaksInFrames,
        CancellationToken cancellationToken)
    {
        HashSet<XElement>? unassigned = null;
        foreach (XElement source in document.Descendants(WordprocessingNamespace + "br"))
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsColumnBreak(source) && !IsInsideExcludedRevisionContainer(source, markupMode))
                (unassigned ??= []).Add(source);
        }
        if (unassigned is null)
            return (0, false);

        int bodyColumnBreaks = 0;
        if (document.Root?.Element(WordprocessingNamespace + "body") is { } body)
        {
            // A paragraph in a transparent block wrapper keeps its body owner.
            // Use the same paragraph and run projection as body pagination.
            foreach (var paragraph in EnumerateRevisionScopedChildren(body.Elements(), markupMode,
                         cancellationToken, [WordprocessingNamespace + "p"]))
            {
                bool honorHardBreaks = BodyUsesHardRunBreaks(paragraph.Element.Element(WordprocessingNamespace + "pPr"),
                    showBreaksInFrames);
                foreach (XElement child in paragraph.Element.Elements())
                foreach (XElement source in EnumerateVisibleRunBreaks(child, IsColumnBreak, markupMode))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (unassigned.Remove(source) && honorHardBreaks && !IsHiddenHardRunBreak(source, styles, null))
                        bodyColumnBreaks++;
                }
            }
        }

        foreach (XElement source in unassigned)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (IsUnsupportedNonBodyColumnBreak(source, markupMode))
                return (bodyColumnBreaks, true);
        }
        return (bodyColumnBreaks, false);
    }

    private static bool IsUnsupportedNonBodyColumnBreak(XElement breakElement, OoxPdfDocxMarkupMode markupMode)
    {
        XElement? paragraph = breakElement.Ancestors(WordprocessingNamespace + "p").FirstOrDefault();
        if (paragraph is null || !paragraph.Ancestors(WordprocessingNamespace + "tc").Any())
            return true;

        // Inline column breaks in table cells retain the existing fallback.
        XElement? visibleOwner = breakElement
            .AncestorsAndSelf()
            .TakeWhile(element => element != paragraph)
            .FirstOrDefault(element => element.Name == WordprocessingNamespace + "r" || IsVisibleRunContainer(element, markupMode));
        return visibleOwner is null;
    }

    private static bool HasUnsupportedTableBorderStyle(XDocument document)
    {
        return document
            .Descendants()
            .Any(element => element.Name.Namespace == WordprocessingNamespace &&
                IsTableBorderContainer(element.Parent) &&
                IsUnsupportedVisibleBorderStyle((string?)element.Attribute(WordprocessingNamespace + "val")));
    }

    private static bool HasUnsupportedTableCellTextDirection(XDocument document) =>
        document.Descendants(WordprocessingNamespace + "tcPr")
            .Elements(WordprocessingNamespace + "textDirection")
            .Any(IsUnsupportedTextDirection);

    private static bool HasUnsupportedSectionTextDirection(XElement? body, OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken)
    {
        if (body is null) return false;

        XNamespace w = WordprocessingNamespace;
        if (IsUnsupportedTextDirection(body.Elements(w + "sectPr").LastOrDefault()?.Element(w + "textDirection")))
            return true;

        return EnumerateRevisionScopedChildren(body.Elements(), markupMode, cancellationToken, [w + "p"])
            .Any(paragraph => IsUnsupportedTextDirection(paragraph.Element.Element(w + "pPr")?
                .Element(w + "sectPr")?.Element(w + "textDirection")));
    }

    private static bool IsUnsupportedTextDirection(XElement? textDirection)
    {
        string? value = (string?)textDirection?.Attribute(WordprocessingNamespace + "val");
        return !DocxTableCell.IsHorizontalTextDirection(value) || DocxTableCell.RequestsEastAsianTextRotation(value);
    }

    private static bool HasUnsupportedTrackedChanges(XDocument document, bool reviewApproximation, CancellationToken token)
    {
            bool IsSupportedVisibleInlineContainerChild(XElement element)
            {
                return element.Name == WordprocessingNamespace + "r" ||
                    element.Name == WordprocessingNamespace + "bookmarkStart" ||
                    element.Name == WordprocessingNamespace + "sdt" ||
                    IsVisibleInlineContainer(element);
            }

            bool IsSupportedInlineContainerParent(XElement? element)
            {
                return element?.Name == WordprocessingNamespace + "p" ||
                    element?.Name == WordprocessingNamespace + "sdtContent" ||
                    IsVisibleInlineContainer(element);
            }

        XName[] unsupportedTrackChangeContainers =
        [
            WordprocessingNamespace + "moveFrom",
            WordprocessingNamespace + "moveFromRangeStart",
            WordprocessingNamespace + "moveFromRangeEnd",
            WordprocessingNamespace + "moveToRangeStart",
            WordprocessingNamespace + "moveToRangeEnd"
        ];
        if (unsupportedTrackChangeContainers.Any(name => document.Descendants(name).Any(NeedsDiagnostic)))
        {
            return true;
        }

        XName[] visibleTrackedChangeContainers =
        [
            WordprocessingNamespace + "ins",
            WordprocessingNamespace + "moveTo"
        ];
        return visibleTrackedChangeContainers.Any(containerName =>
            document.Descendants(containerName).Any(container =>
                (!IsSupportedInlineContainerParent(container.Parent) ||
                    container.Elements().Any(child => !IsSupportedVisibleInlineContainerChild(child))) &&
                NeedsDiagnostic(container)));

        bool NeedsDiagnostic(XElement source)
        {
            token.ThrowIfCancellationRequested();
            return reviewApproximation || !DocxSourceXml.IsPairedMathMoveSource(source, token);
        }
    }

    private static bool HasFormattingTrackedChanges(XDocument document)
    {
        XName[] formattingRevisionElements =
        [
            WordprocessingNamespace + "rPrChange",
            WordprocessingNamespace + "pPrChange",
            WordprocessingNamespace + "tblPrChange",
            WordprocessingNamespace + "trPrChange",
            WordprocessingNamespace + "tcPrChange",
            WordprocessingNamespace + "sectPrChange"
        ];
        return formattingRevisionElements.Any(name => document.Descendants(name).Any());
    }

    private static bool IsVisibleInlineContainer(XElement? element)
    {
        return element is not null &&
            (element.Name == WordprocessingNamespace + "hyperlink" ||
            element.Name == WordprocessingNamespace + "fldSimple" ||
            element.Name == WordprocessingNamespace + "ins" ||
            element.Name == WordprocessingNamespace + "moveTo");
    }

    private static bool IsTableBorderContainer(XElement? element)
    {
        return element is not null &&
            element.Name.Namespace == WordprocessingNamespace &&
            (element.Name.LocalName.Equals("tblBorders", StringComparison.OrdinalIgnoreCase) ||
                element.Name.LocalName.Equals("tcBorders", StringComparison.OrdinalIgnoreCase));
    }

    private static bool IsUnsupportedVisibleBorderStyle(string? value)
    {
        return !string.IsNullOrWhiteSpace(value) &&
            DocxTableBorderGeometry.Classify(value) == DocxTableBorderKind.Unsupported;
    }

}





