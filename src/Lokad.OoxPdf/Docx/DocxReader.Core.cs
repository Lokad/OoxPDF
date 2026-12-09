using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    public DocxDocument Read(
        OoxPackage package,
        Action<OoxPdfDiagnostic>? diagnosticSink,
        CancellationToken cancellationToken,
        OoxPdfDocxMarkupMode markupMode,
        bool includeStyleCatalog = false)
    {
        OoxPart documentPart = package.FindMainPart(MainDocumentContentType, cancellationToken)
            ?? throw new InvalidDataException("DOCX package does not contain a main document part.");
        XDocument document = package.LoadXml(documentPart, cancellationToken);
        IMemoryReservation? modelStorage = OoxMemory.ReserveModel(document, cancellationToken);
        DocxDocument? result = null;
        List<XElement>? taggedDrawingOwners = null;
        List<PositionedVmlTextBoxProjection>? positionedVmlTextBoxes = null;
        XElement? bookmarkPrecedenceOwner = null;
        try
        {
            IReadOnlyDictionary<string, OoxRelationship> relationships = package.GetRelationshipDictionary(documentPart.Name, cancellationToken);
            IReadOnlyDictionary<string, OoxRelationship> internalRelationships = relationships.Values
                .Where(r => !r.IsExternal && r.ResolvedTarget is not null)
                .ToDictionary(r => r.Id, StringComparer.Ordinal);
            var warnedMustUnderstandParts = new HashSet<string>(StringComparer.Ordinal);
            XDocument? settings = LoadRelatedXmlPart(package, documentPart.Name, SettingsRelationshipType, out _, cancellationToken, diagnosticSink, warnedMustUnderstandParts, modelStorage);
            DocxDocumentSettings documentSettings = ReadDocumentSettings(settings, cancellationToken);
            OoxPdfDocxMarkupMode revisionFilteringMarkupMode = ResolveRevisionFilteringMarkupMode(markupMode, documentSettings);
            DocxMarkupContext markupContext = DocxMarkupContext.FromMode(markupMode).ApplyDocumentSettings(documentSettings);
            DocxCommentAnchorInventory commentAnchorInventory = ReadCommentAnchorInventory(document, revisionFilteringMarkupMode);
            var equationDiagnostics = new List<OoxPdfDiagnostic>();
            var deferredHeaderMarginTabs = diagnosticSink is null ? null : new Dictionary<string, int>(StringComparer.Ordinal);
            bool reportedUnsupportedFloatingDrawing = false;
            var (equationSourceCount, _, hasDisplaySource) = InspectEquationSources(document, revisionFilteringMarkupMode, cancellationToken);
            Action<OoxPdfDiagnostic>? featureSink = diagnosticSink;
            if (diagnosticSink is not null || equationSourceCount != 0 || hasDisplaySource)
            {
                featureSink = diagnostic =>
                {
                    // Font availability and frame admission belong to rendering. Preserve
                    // probes until that stage can distinguish painted and ignored math.
                    if (diagnostic.Id == "DOCX_UNSUPPORTED_EQUATION") { equationDiagnostics.Add(diagnostic); }
                    else
                    {
                        reportedUnsupportedFloatingDrawing |= diagnostic.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING";
                        diagnosticSink?.Invoke(diagnostic);
                    }
                };
            }
            XDocument? theme = LoadRelatedXmlPart(package, documentPart.Name, ThemeRelationshipType,
                out string? themePartName, cancellationToken, modelStorage: modelStorage);
            var runThemeColors = ReadRunThemeColors(theme, settings, cancellationToken);
            DocxStyleSet styles = LoadStyles(package, documentPart.Name, runThemeColors, cancellationToken, modelStorage);
            ProjectPositionedVmlTextBoxes(document, styles, revisionFilteringMarkupMode, cancellationToken, ref positionedVmlTextBoxes);
            int deferredContinuousSectionBreaks = EmitUnsupportedFeatureDiagnostics(package, document, documentPart.Name, relationships, styles, markupContext,
                revisionFilteringMarkupMode, equationSourceCount, featureSink, warnedMustUnderstandParts, cancellationToken,
                supportsPageHeaderWrap: documentSettings.CompatibilityMode == 15,
                showBreaksInFrames: documentSettings.ShowBreaksInFrames, deferredHeaderMarginTabs: deferredHeaderMarginTabs);
            cancellationToken.ThrowIfCancellationRequested();

            XDocument? fontTable = LoadRelatedXmlPart(package, documentPart.Name, FontTableRelationshipType,
                out _, cancellationToken, diagnosticSink, warnedMustUnderstandParts, modelStorage);
            if (theme is not null)
                OoxMarkupCompatibility.WarnMustUnderstandOnce(theme, themePartName!, diagnosticSink, warnedMustUnderstandParts);
            DocxFontCatalog fontCatalog = new(ReadFontTableEntries(fontTable), ReadThemeFonts(theme));
            DocxNumberingSet numbering = LoadNumbering(package, documentPart.Name, fontCatalog, styles,
                cancellationToken, diagnosticSink, warnedMustUnderstandParts, modelStorage);
            cancellationToken.ThrowIfCancellationRequested();
            // one related-story cache per Read, shared by document headers/footers,
            // body section breaks, and every section's page settings.
            var storyCache = new RelatedStoryPartCache(modelStorage, documentSettings);
            // Paragraph section properties describe the section ending there.
            XElement? sectionProperties = document.Root?.Element(WordprocessingNamespace + "body")
                ?.Elements(WordprocessingNamespace + "sectPr").LastOrDefault();
            DocxSectionBreakElement? finalSectionBreak = sectionProperties is null ? null : ReadFinalSection(sectionProperties);
            Dictionary<XElement, int>? floatingBlocks = TagParagraphDrawingOwners(document, cellOnly: true,
                ref taggedDrawingOwners, cancellationToken) ? new(ReferenceEqualityComparer.Instance) : null;
            bookmarkPrecedenceOwner = DocxSourceXml.MarkMainStoryBookmarkPrecedence(document, cancellationToken);
            bool unsupportedInlineRectangleEffect = false;
            var (bodyElements, terminalSectionProperties, framedPictures, legacyParagraphFrames) = ReadBodyElements(document, styles, numbering, package, relationships, settings, documentSettings,
                revisionFilteringMarkupMode, cancellationToken, storyCache, floatingBlocks,
                projectCommentSelections: markupMode == OoxPdfDocxMarkupMode.AllMarkup && markupContext.DrawsCommentMarkers &&
                    commentAnchorInventory.PackageAnchorIds.Count > 0,
                reportUnsupportedInlineRectangleEffect: diagnosticSink is null ? null : () => unsupportedInlineRectangleEffect = true);
            if (unsupportedInlineRectangleEffect)
            {
                diagnosticSink?.Invoke(new OoxPdfDiagnostic("DOCX_UNSUPPORTED_INLINE_RECTANGLE_EFFECT", OoxPdfSeverity.Warning,
                    "An inline rectangle was ignored because its DrawingML shape effects are unsupported.",
                    documentPart.Name, SlideIndex: null, PageIndex: null, Feature: "inline rectangle effect", Fallback: "Ignored"));
            }
            if (deferredContinuousSectionBreaks != 0 && diagnosticSink is not null &&
                (finalSectionBreak is not { TypeValue: DocxSectionBreakType.Continuous, Revisions.Count: 0 } ||
                 !HasContinuousSectionGeometryOnly(sectionProperties) ||
                 !HasCompleteContinuousSectionSource(bodyElements, deferredContinuousSectionBreaks, cancellationToken)))
            {
                diagnosticSink(CreateParagraphSectionBreakWarning(documentPart.Name));
                deferredContinuousSectionBreaks = 0;
            }
            if (finalSectionBreak is null)
            {
                if (terminalSectionProperties is not null && bodyElements[^1] is DocxSectionBreakElement terminalSection)
                {
                    // The last paragraph owns the final authored geometry and revision history
                    // when the body ends at its section boundary.
                    sectionProperties = terminalSectionProperties;
                    finalSectionBreak = terminalSection;
                }
                else if (bodyElements.Any(element => element is DocxSectionBreakElement))
                {
                    // Trailing body content has its own section with ordinary defaults.
                    finalSectionBreak = ReadFinalSection(new XElement(WordprocessingNamespace + "sectPr"));
                }
            }
            XElement? pageSize = sectionProperties?.Element(WordprocessingNamespace + "pgSz");
            XElement? pageMargins = sectionProperties?.Element(WordprocessingNamespace + "pgMar");
            // An empty final section has a Word paragraph mark even when its
            // paragraph is absent from the XML. Resolve its defaults through
            // the same reader as an authored paragraph; placement decides use.
            DocxParagraph? emptyFinalSectionParagraph = bodyElements.LastOrDefault() is DocxSectionBreakElement &&
                finalSectionBreak is { TypeValue: null or DocxSectionBreakType.NextPage }
                ? ReadParagraph(new XElement(WordprocessingNamespace + "p"), styles, numbering,
                    new DocxNumberingCounters(), package, relationships, null, null, documentSettings,
                    null, revisionFilteringMarkupMode, cancellationToken) : null;
            var (headerBodyElementsByType, headerDrawingsByType) = ReadReferencedStaticStories(
                document, package, internalRelationships, styles, numbering, HeaderRelationshipType, "headerReference",
                revisionFilteringMarkupMode, cancellationToken, storyCache, diagnosticSink, warnedMustUnderstandParts);
            var (footerBodyElementsByType, footerDrawingsByType) = ReadReferencedStaticStories(
                document, package, internalRelationships, styles, numbering, FooterRelationshipType, "footerReference",
                revisionFilteringMarkupMode, cancellationToken, storyCache, diagnosticSink, warnedMustUnderstandParts);
            IReadOnlyList<DocxParagraph> headers = SelectDefaultHeaderFooterParagraphs(headerBodyElementsByType);
            IReadOnlyList<DocxParagraph> footers = SelectDefaultHeaderFooterParagraphs(footerBodyElementsByType);
            IReadOnlyList<DocxRelatedStory> relatedStories = ReadRelatedStories(package, documentPart.Name, styles, numbering, documentSettings, revisionFilteringMarkupMode, cancellationToken, diagnosticSink, warnedMustUnderstandParts, bodyElements, settings, modelStorage);
            IReadOnlyList<DocxFloatingDrawing> floatingDrawings = floatingBlocks is null && framedPictures is null ? [] :
                ReadFloatingDrawings(document, package, relationships, styles, numbering, documentSettings,
                    revisionFilteringMarkupMode, cancellationToken, floatingBlocks, framedPictures: framedPictures);
            cancellationToken.ThrowIfCancellationRequested();

            DocxSectionBreakElement ReadFinalSection(XElement properties) => ReadSectionBreak(properties, package,
                internalRelationships, styles, numbering, settings, revisionFilteringMarkupMode, cancellationToken, storyCache, null);

            IReadOnlyList<DocxEquationPartSource> ReadEquationParts()
            {
                var probedParts = equationDiagnostics.Select(d => d.PartName).ToHashSet(StringComparer.Ordinal);
                var parts = new[] { new DocxEquationPartSource(documentPart.Name, equationSourceCount, bodyElements) { FloatingDrawings = floatingDrawings } }
                    .Concat(storyCache.EnumerateEquationParts(revisionFilteringMarkupMode, cancellationToken))
                    .Concat(relatedStories.Where(story => story.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote)
                        .GroupBy(story => story.PartName, StringComparer.Ordinal)
                        .Where(group => group.Any(story => story.SourceEquationCount != 0) || probedParts.Contains(group.Key))
                        .Select(group => new DocxEquationPartSource(group.Key, group.Sum(story => story.SourceEquationCount),
                            group.Where(story => story.IsNormalStoryType).SelectMany(story => story.BodyElements).ToArray())
                        {
                            FloatingDrawings = group.Where(story => story.IsNormalStoryType).SelectMany(story => story.FloatingDrawings).ToArray()
                        }))
                    .ToArray();
                // Sink-less readers retain story-only equation warnings from the
                // already parsed story cache, without enabling unrelated probes.
                foreach (DocxEquationPartSource part in parts)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (part.SourceCount == 0 || !probedParts.Add(part.PartName)) { continue; }
                    equationDiagnostics.Add(new OoxPdfDiagnostic("DOCX_UNSUPPORTED_EQUATION", OoxPdfSeverity.Warning,
                        "Unsupported DOCX feature 'equation' was detected and ignored or approximated.", part.PartName,
                        SlideIndex: null, PageIndex: null, Feature: "equation", Fallback: "Ignored"));
                }
                return parts;
            }

            double width = 612d;
            double height = 792d;
            double left = 72d;
            double right = 72d;
            double top = 72d;
            double bottom = 72d;
            if (pageSize is not null)
            {
                width = ReadSectionDimension(pageSize, WordprocessingNamespace + "w");
                height = ReadSectionDimension(pageSize, WordprocessingNamespace + "h");
                (width, height) = DocxPageSettings.NormalizeDimensions(width, height, (string?)pageSize.Attribute(WordprocessingNamespace + "orient"));

                left = ReadSectionMargin(pageMargins, WordprocessingNamespace + "left", left);
                right = ReadSectionMargin(pageMargins, WordprocessingNamespace + "right", right);
                top = ReadSectionMargin(pageMargins, WordprocessingNamespace + "top", top, allowNegativeMeasure: true);
                bottom = ReadSectionMargin(pageMargins, WordprocessingNamespace + "bottom", bottom, allowNegativeMeasure: true);
            }

            cancellationToken.ThrowIfCancellationRequested();
            DocxPageSettings pageSettings = finalSectionBreak?.PageSettings ?? ReadPageSettings(
                null, settings, package, internalRelationships, styles, numbering, revisionFilteringMarkupMode,
                cancellationToken, storyCache);
            return result = new DocxDocument(
                width,
                height,
                left,
                right,
                top,
                bottom,
                pageSettings,
                floatingDrawings,
                headers,
                footers,
                bodyElements)
            {
                LegacyParagraphFrames = legacyParagraphFrames,
                FontCatalog = fontCatalog,
                MainPartName = documentPart.Name,
                PageBackgroundColor = ReadSolidPageBackground(document.Root, settings?.Root, runThemeColors),
                ReportedUnsupportedFloatingDrawing = reportedUnsupportedFloatingDrawing,
                EquationParts = ReadEquationParts(),
                EquationDiagnostics = equationDiagnostics,
                DeferredHeaderMarginTabs = deferredHeaderMarginTabs,
                DeferredContinuousSectionBreaks = diagnosticSink is null ? 0 : deferredContinuousSectionBreaks,
                StyleCatalog = includeStyleCatalog ? ToStyleCatalog(styles) : DocxStyleCatalog.Empty,
                HeaderBodyElementsByType = headerBodyElementsByType,
                FooterBodyElementsByType = footerBodyElementsByType,
                HeaderFloatingDrawingsByType = headerDrawingsByType,
                FooterFloatingDrawingsByType = footerDrawingsByType,
                RelatedStories = relatedStories,
                PackageCommentAnchorIds = commentAnchorInventory.PackageAnchorIds,
                HiddenCommentAnchorIds = commentAnchorInventory.HiddenAnchorIds,
                Settings = documentSettings,
                MarkupMode = markupMode,
                FinalSectionBreak = finalSectionBreak,
                EmptyFinalSectionParagraph = emptyFinalSectionParagraph
            };
        }
        finally
        {
            ClearParagraphDrawingOwners(taggedDrawingOwners);
            if (positionedVmlTextBoxes is not null)
                foreach (var projection in positionedVmlTextBoxes) projection.Restore();
            bookmarkPrecedenceOwner?.RemoveAnnotations<DocxSourceXml.BookmarkPrecedence>();
            if (result is null) modelStorage?.Dispose();
            else if (modelStorage is not null) OoxMemory.Resize(modelStorage, modelStorage.Bytes / 2);
        }
    }

    private static OoxPdfDocxMarkupMode ResolveRevisionFilteringMarkupMode(
        OoxPdfDocxMarkupMode markupMode,
        DocxDocumentSettings settings)
    {
        DocxRevisionViewSettings revisionView = settings.RevisionViewSettings;
        if (revisionView.ShowMarkup == false || revisionView.ShowInsertionsAndDeletions == false)
        {
            return OoxPdfDocxMarkupMode.Final;
        }

        return markupMode;
    }

    private static DocxDocumentSettings ReadDocumentSettings(XDocument? settings, CancellationToken cancellationToken)
    {
        XElement? root = settings?.Root;
        if (root is null)
        {
            return DocxDocumentSettings.Empty;
        }

        XElement? defaultTabStop = root.Element(WordprocessingNamespace + "defaultTabStop");
        XElement? revisionView = root.Element(WordprocessingNamespace + "revisionView");
        XElement? mirrorMargins = root.Element(WordprocessingNamespace + "mirrorMargins");
        bool? hasMirroredMargins = ReadOnOff(mirrorMargins);
        DocxNoteReferenceSettings footnoteReferenceSettings = ReadNoteReferenceSettings(root.Element(WordprocessingNamespace + "footnotePr"));
        DocxNoteReferenceSettings endnoteReferenceSettings = ReadNoteReferenceSettings(root.Element(WordprocessingNamespace + "endnotePr"));
        XElement? compatibility = root.Element(WordprocessingNamespace + "compat");
        var compatibilitySettings = compatibility?
            .Elements(WordprocessingNamespace + "compatSetting")
            .Where(setting => (string?)setting.Attribute(WordprocessingNamespace + "name") == "compatibilityMode");
        XElement? compatibilityMode = compatibilitySettings?.FirstOrDefault(setting =>
            (string?)setting.Attribute(WordprocessingNamespace + "uri") == "http://schemas.microsoft.com/office/word");

        return new DocxDocumentSettings(
            ReadTwipsAttribute(defaultTabStop, WordprocessingNamespace + "val"),
            new DocxRevisionViewSettings(
                OoxBoolean.ParseOptionalAttribute(revisionView, WordprocessingNamespace + "markup"),
                OoxBoolean.ParseOptionalAttribute(revisionView, WordprocessingNamespace + "comments"),
                OoxBoolean.ParseOptionalAttribute(revisionView, WordprocessingNamespace + "insDel"),
                OoxBoolean.ParseOptionalAttribute(revisionView, WordprocessingNamespace + "formatting")),
            footnoteReferenceSettings,
            endnoteReferenceSettings,
            (string?)mirrorMargins?.Attribute(WordprocessingNamespace + "val"),
            hasMirroredMargins,
            compatibilitySettings?.Any() == true)
        {
            CompatibilityMode = ReadNonNegativeIntAttribute(compatibilityMode, WordprocessingNamespace + "val"),
            AllowSameStyleTableSpacing = ReadOnOff(compatibility?.Element(WordprocessingNamespace + "allowSpaceOfSameStyleInTable")) == true,
            SuppressHangingIndentTab = ReadOnOff(compatibility?.Element(WordprocessingNamespace + "noTabHangInd")) == true,
            NoColumnBalance = ReadOnOff(compatibility?.Element(WordprocessingNamespace + "noColumnBalance")) == true,
            ShowBreaksInFrames = ReadOnOff(compatibility?.Element(WordprocessingNamespace + "showBreaksInFrames")) == true,
            SuppressSpacingBeforeAfterPageBreak = ReadOnOff(compatibility?.Element(WordprocessingNamespace + "suppressSpBfAfterPgBrk")) == true,
            UseAdditiveParagraphSpacing =
                ReadOnOff(compatibility?.Element(WordprocessingNamespace + "doNotUseHTMLParagraphAutoSpacing")) == true,
            GutterAtTop = ReadOnOff(root.Element(WordprocessingNamespace + "gutterAtTop")) == true &&
                hasMirroredMargins != true &&
                ReadOnOff(root.Element(WordprocessingNamespace + "bookFoldPrinting")) != true &&
                ReadOnOff(root.Element(WordprocessingNamespace + "bookFoldRevPrinting")) != true &&
                ReadOnOff(root.Element(WordprocessingNamespace + "printTwoOnOne")) != true,
            MathFontFamily = (string?)root.Element(MathNamespace + "mathPr")?.Element(MathNamespace + "mathFont")?.Attribute(MathNamespace + "val"),
            MathParagraphAlignmentValue = (string?)root.Element(MathNamespace + "mathPr")?.Element(MathNamespace + "defJc")?.Attribute(MathNamespace + "val"),
            MathLimitSettings = DocxMathLimitSettings.Read(root, cancellationToken)
        };
    }


    private static DocxNoteReferenceSettings ReadNoteReferenceSettings(XElement? properties)
    {
        XElement? numberFormat = properties?.Element(WordprocessingNamespace + "numFmt");
        XElement? numberStart = properties?.Element(WordprocessingNamespace + "numStart");
        XElement? numberRestart = properties?.Element(WordprocessingNamespace + "numRestart");
        XElement? position = properties?.Element(WordprocessingNamespace + "pos");
        string? startValue = (string?)numberStart?.Attribute(WordprocessingNamespace + "val");
        return new DocxNoteReferenceSettings(
            (string?)position?.Attribute(WordprocessingNamespace + "val"),
            (string?)numberFormat?.Attribute(WordprocessingNamespace + "val"),
            startValue,
            int.TryParse(startValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int start) ? start : null,
            (string?)numberRestart?.Attribute(WordprocessingNamespace + "val"));
    }

    private static DocxCommentAnchorInventory ReadCommentAnchorInventory(XDocument document, OoxPdfDocxMarkupMode markupMode)
    {
            bool IsCommentAnchorElement(XElement element)
            {
                return element.Name == WordprocessingNamespace + "commentReference" ||
                    element.Name == WordprocessingNamespace + "commentRangeStart" ||
                    element.Name == WordprocessingNamespace + "commentRangeEnd";
            }

            string? ReadCommentAnchorId(XElement element)
            {
                return OoxXml.NormalizeDecimalId((string?)element.Attribute(WordprocessingNamespace + "id"));
            }

        XElement[] anchors = document
            .Descendants()
            .Where(IsCommentAnchorElement)
            .ToArray();
        string[] packageAnchorIds = anchors
            .Select(ReadCommentAnchorId)
            .OfType<string>()
            .Distinct(StringComparer.Ordinal)
            .OrderBy(id => id, StringComparer.Ordinal)
            .ToArray();
        string[] hiddenAnchorIds = anchors
            .Where(anchor => IsInsideExcludedRevisionContainer(anchor, markupMode))
            .Select(ReadCommentAnchorId)
            .OfType<string>()
            .Distinct(StringComparer.Ordinal)
            .OrderBy(id => id, StringComparer.Ordinal)
            .ToArray();
        return new DocxCommentAnchorInventory(packageAnchorIds, hiddenAnchorIds);
    }



    private static IReadOnlyList<DocxFloatingDrawing> ReadFloatingDrawings(
        XDocument document,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxDocumentSettings? documentSettings,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<XElement, int>? floatingBlocks = null, string? sourcePartName = null,
        IReadOnlyDictionary<XElement, DocxFloatingDrawing>? framedPictures = null) =>
        ReadFloatingDrawings(document, document.Root?
            .Element(WordprocessingNamespace + "body")?
            .Elements()
            .Where(static block => IsBodyBlockElement(block) || DocxSourceXml.IsRevisionContainer(block)) ?? [],
            package, relationships, styles, numbering, documentSettings, markupMode, cancellationToken, floatingBlocks,
            sourcePartName, framedPictures);

    private static IReadOnlyList<DocxFloatingDrawing> ReadFloatingDrawings(
        XContainer source,
        IEnumerable<XElement> sourceBlocks,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxDocumentSettings? documentSettings,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        IReadOnlyDictionary<XElement, int>? floatingBlocks, string? sourcePartName = null,
        IReadOnlyDictionary<XElement, DocxFloatingDrawing>? framedPictures = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        Dictionary<XElement, int>? paragraphIndexes = null;
        Dictionary<XElement, int>? blockIndexes = null;
        HashSet<XElement>? fieldDrawingOwners = null;
        HashSet<XElement>? fieldDrawings = null;
        var drawings = new List<DocxFloatingDrawing>();
        var owners = EnumerateDrawingPayload(source, WordprocessingDrawingNamespace + "anchor", cancellationToken,
            framedPictures is null ? null : framedPictures.ContainsKey);
        foreach (XElement anchor in owners)
        {
            if (IsInsideExcludedRevisionContainer(anchor, markupMode) ||
                anchor.Ancestors(WordprocessingNamespace + "tr")
                    .Any(row => !IsIncludedTableRow(row, markupMode, cancellationToken)))
            {
                continue;
            }

            // Ordinals belong to the authored source, including hidden siblings.
            paragraphIndexes ??= IndexSources(source.Descendants(WordprocessingNamespace + "p"));
            blockIndexes ??= IndexSources(sourceBlocks);
            int? paragraphIndex = FindSourceAncestorIndex(anchor, paragraphIndexes);
            int? sourceBlockIndex = FindSourceAncestorIndex(anchor, blockIndexes);
            if (framedPictures?.TryGetValue(anchor, out var framedPicture) == true)
            {
                drawings.Add(framedPicture with { SourceParagraphIndex = paragraphIndex, SourceBlockIndex = sourceBlockIndex });
                continue;
            }
            var drawing = ReadFloatingDrawing(
                anchor,
                package,
                relationships,
                styles,
                numbering,
                documentSettings,
                paragraphIndex,
                sourceBlockIndex,
                floatingBlocks?.TryGetValue(anchor, out int blockIndex) == true ? blockIndex : null,
                FindInheritedRevision(anchor, markupMode),
                markupMode,
                cancellationToken, sourcePartName);
            if ((drawing.IsBodyOwnerWrapRectangle || drawing.IsBodyForegroundRectangle ||
                 drawing.IsCellSquareWrapRectangle || drawing.IsHiddenBodyAnchorRectangle ||
                 drawing.IsHiddenCellAnchorRectangle || drawing.IsCellBackgroundRectangle) &&
                anchor.Parent is { Parent: { } run } carrier)
            {
                if (IsHiddenDrawingRun(run, styles)) continue;
                if (DocxSourceXml.FindFieldFlowOwner(run) is { } fieldOwner &&
                    (fieldDrawingOwners ??= new(ReferenceEqualityComparer.Instance)).Add(fieldOwner))
                {
                    fieldDrawings ??= new(ReferenceEqualityComparer.Instance);
                    ReadComplexFieldFlow(fieldOwner, markupMode, cancellationToken, child => fieldDrawings.Add(child));
                }
                if (fieldDrawings?.Contains(carrier) == true) continue;
            }
            if (drawing is { IsHiddenCellAnchorRectangle: true, ParagraphOwner: { } hiddenOwner, Revisions.Count: 0 } &&
                OoxUnits.ReadCoordinateEmus(drawing.HorizontalOffsetValue) is >= 0 and long offset &&
                OoxUnits.ReadCoordinateEmus(drawing.ExtentCxValue) is > 0 and long width &&
                OoxUnits.ReadCoordinateEmus(drawing.ExtentCyValue) is > 0)
                hiddenOwner.HiddenCellRectangleRightEdgeOffset = OoxUnits.EmuToPoints(offset) + OoxUnits.EmuToPoints(width);
            drawings.Add(drawing);
        }

        return drawings;

        Dictionary<XElement, int> IndexSources(IEnumerable<XElement> elements)
        {
            var indexes = new Dictionary<XElement, int>(ReferenceEqualityComparer.Instance);
            foreach (XElement element in elements)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsInDrawingExtension(element)) indexes.Add(element, indexes.Count);
            }
            return indexes;
        }
    }

    private static Dictionary<XElement, int>? CreateFloatingBlockMap(XContainer source, CancellationToken token) =>
        EnumerateFloatingAnchors(source, token).Any()
            ? new(ReferenceEqualityComparer.Instance)
            : null;

    private static bool TagParagraphDrawingOwners(XContainer source, bool cellOnly, ref List<XElement>? tagged,
        CancellationToken cancellationToken)
    {
        bool hasDrawings = false;
        foreach (XElement anchor in EnumerateFloatingAnchors(source, cancellationToken))
        {
            hasDrawings = true;
            if (anchor.Ancestors(WordprocessingNamespace + "txbxContent").Any() ||
                anchor.Ancestors(WordprocessingNamespace + "p").FirstOrDefault() is not { } paragraph)
                continue;
            // A body-cell paragraph determines the physical page for every
            // coordinate frame. Static stories already have a selected page.
            bool needsPlacedOwner = cellOnly
                ? paragraph.Ancestors(WordprocessingNamespace + "tc").Any()
                : string.Equals(ReadAnchorReferenceToken(anchor.Element(WordprocessingDrawingNamespace + "positionV")),
                    "paragraph", StringComparison.OrdinalIgnoreCase);
            if (!needsPlacedOwner)
                continue;
            tagged ??= [];
            if (paragraph.Annotation<DocxParagraphDrawingOwner>() is not { } owner)
            {
                owner = new DocxParagraphDrawingOwner();
                paragraph.AddAnnotation(owner);
                tagged.Add(paragraph);
            }
            anchor.AddAnnotation(owner);
            tagged.Add(anchor);
        }
        return hasDrawings;
    }

    private static void ClearParagraphDrawingOwners(List<XElement>? tagged)
    {
        if (tagged is not null)
            foreach (var element in tagged)
                element.RemoveAnnotations<DocxParagraphDrawingOwner>();
    }

    private static bool RecordsDrawingSourcePosition(XElement anchor, CancellationToken token) =>
        IsVisibleDrawingPayload(anchor) &&
        (DocxFloatingDrawing.IsTextRelativeReference(ReadAnchorReferenceToken(anchor.Element(WordprocessingDrawingNamespace + "positionH")), horizontal: true) ||
         DocxFloatingDrawing.IsTextRelativeReference(ReadAnchorReferenceToken(anchor.Element(WordprocessingDrawingNamespace + "positionV")), horizontal: false) ||
         IsBoundaryBodyWrapDrawing(anchor, token));

    // Keep source ownership for paragraph-relative pictures at either boundary
    // and square textboxes that open the paragraph.
    private static bool IsBoundaryBodyWrapDrawing(XElement anchor, CancellationToken token)
    {
        XNamespace wp = WordprocessingDrawingNamespace;
        XNamespace w = WordprocessingNamespace;
        if (anchor.Parent is not { } drawing || drawing.Parent is not { } run ||
            drawing.Name != w + "drawing" || run.Name != w + "r" ||
            DocxSourceXml.FindStoredSourceOwner(run, token) is not { } paragraph || paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name != w + "body" ||
            !string.Equals(ReadAnchorReferenceToken(anchor.Element(wp + "positionV")), "paragraph", StringComparison.OrdinalIgnoreCase))
            return false;

        bool opensParagraph = run.Elements().FirstOrDefault(element => element.Name != w + "rPr") == drawing &&
            IsAtParagraphBoundary(opening: true);
        var payload = anchor.Element(DrawingNamespace + "graphic")?.Element(DrawingNamespace + "graphicData");
        string? squareSide = DocxFloatingWrapKindExtensions.ReadSquareWrapSide((string?)anchor.Element(wp + "wrapSquare")?.Attribute("wrapText"));
        if (payload?.Element(PictureNamespace + "pic") is not null)
            return (opensParagraph || !drawing.ElementsAfterSelf().Any() && IsAtParagraphBoundary(opening: false)) &&
                (squareSide is not null || HasFullImageContour(anchor, anchor.Element(wp + "wrapTight") ?? anchor.Element(wp + "wrapThrough")));

        return opensParagraph && squareSide == "bothsides" &&
            ReadAnchorReferenceToken(anchor.Element(wp + "positionH")) == "column" &&
            payload?.Element(WordprocessingShapeNamespace + "wsp")?.Element(WordprocessingShapeNamespace + "txbx") is not null;

        bool IsAtParagraphBoundary(bool opening)
        {
            for (XElement item = run; item != paragraph; item = item.Parent!)
            {
                token.ThrowIfCancellationRequested();
                XElement owner = item.Parent!;
                var siblings = opening ? item.ElementsBeforeSelf() : item.ElementsAfterSelf();
                foreach (XElement sibling in siblings)
                {
                    token.ThrowIfCancellationRequested();
                    if (opening && owner == paragraph && sibling.Name == w + "pPr") continue;
                    if (DocxSourceXml.IsStoredChild(owner, sibling, inlineSdtBoundaries: true) &&
                        !IsTransparentDrawingBoundaryMarker(sibling)) return false;
                }
            }
            return true;
        }
    }

    private static bool IsTransparentDrawingBoundaryMarker(XElement element) =>
        DocxSourceXml.IsBookmarkMarker(element) || DocxSourceXml.IsNonPrintingMarker(element);

    private static bool HasFullImageContour(XElement anchor, XElement? wrap) =>
        anchor.Element(DrawingNamespace + "graphic")?.Element(DrawingNamespace + "graphicData")?.Element(PictureNamespace + "pic") is not null &&
        HasFullRectangularContour(anchor, wrap);

    private static bool HasFullRectangularContour(XElement anchor, XElement? wrap)
    {
        XNamespace wp = WordprocessingDrawingNamespace;
        if (wrap is null || wrap.Name != wp + "wrapTight" && wrap.Name != wp + "wrapThrough" ||
            DocxFloatingWrapKindExtensions.ReadSquareWrapSide((string?)wrap.Attribute("wrapText")) != "bothsides" ||
            anchor.Elements().Where(element => element.Name.Namespace == wp &&
                element.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal)).Take(2).Count() != 1 ||
            wrap.Elements().Take(2).ToArray() is not [var polygon] || polygon.Name != wp + "wrapPolygon" ||
            anchor.Element(wp + "effectExtent") is { } effect && ReadEffectExtent(effect) != (0d, 0d, 0d, 0d))
            return false;

        foreach (string edge in new[] { "distT", "distB", "distL", "distR" })
            if (!IsZeroOrOmitted(anchor.Attribute(edge)) || !IsZeroOrOmitted(wrap.Attribute(edge))) return false;

        // Word measures these vertices in a normalized 21600-square. The
        // format closes an omitted final segment back to the starting corner.
        var points = polygon.Elements().Take(6).ToArray();
        if (points.Length is not (4 or 5)) return false;
        int first = -1, previous = -1, corners = 0;
        for (int index = 0; index < points.Length; index++)
        {
            XElement point = points[index];
            if (point.Name != wp + (index == 0 ? "start" : "lineTo") || point.HasElements ||
                !long.TryParse((string?)point.Attribute("x"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long x) ||
                !long.TryParse((string?)point.Attribute("y"), NumberStyles.Integer, CultureInfo.InvariantCulture, out long y) ||
                x is not (0 or 21600) || y is not (0 or 21600)) return false;
            int corner = (x == 0 ? 0 : 1) | (y == 0 ? 0 : 2);
            if (index == 0) first = corner;
            else if ((previous ^ corner) is not (1 or 2)) return false;
            if (index == 4) return corner == first && corners == 15;
            corners |= 1 << corner;
            previous = corner;
        }
        return corners == 15 && (previous ^ first) is 1 or 2;

        static bool IsZeroOrOmitted(XAttribute? attribute) => attribute is null ||
            long.TryParse(attribute.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long value) && value == 0;
    }

    private static bool IsHiddenDrawingRun(XElement run, DocxStyleSet styles, XElement? ownerParagraph = null)
    {
        XNamespace w = WordprocessingNamespace;
        string? paragraphStyle = ReadEffectiveParagraphStyleId((ownerParagraph ?? run.Parent)?.Element(w + "pPr"), styles);
        return ResolveRunProperties(run.Element(w + "rPr"), paragraphStyle, ReadCharacterStyleId(run),
            styles, null, out _).Hidden == true;
    }

    private static string? ReadAnchorReferenceToken(XElement? position) =>
        OoxXml.TrimXmlToken((string?)position?.Attribute("relativeFrom"));

    private static DocxFloatingDrawing ReadFloatingDrawing(
        XElement anchor,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxDocumentSettings? documentSettings,
        int? sourceParagraphIndex,
        int? sourceBlockIndex,
        int? layoutBlockIndex,
        DocxRevisionInfo? revision,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken, string? sourcePartName)
    {
        XElement? extent = anchor.Element(WordprocessingDrawingNamespace + "extent");
        XElement? positionH = anchor.Element(WordprocessingDrawingNamespace + "positionH");
        XElement? positionV = anchor.Element(WordprocessingDrawingNamespace + "positionV");
        XElement? wrap = anchor
            .Elements()
            .FirstOrDefault(element =>
            element.Name.Namespace == WordprocessingDrawingNamespace &&
            element.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal));
        var wrapKind = DocxFloatingWrapKindExtensions.FromLocalName(wrap?.Name.LocalName);
        bool overridesVerticalDistance = wrapKind is DocxFloatingWrapKind.Square or DocxFloatingWrapKind.TopAndBottom;
        bool overridesHorizontalDistance = wrapKind is DocxFloatingWrapKind.Square or DocxFloatingWrapKind.Tight or DocxFloatingWrapKind.Through;
        var effectExtent = overridesVerticalDistance
            ? ReadEffectExtent(wrap?.Element(WordprocessingDrawingNamespace + "effectExtent")) ??
                ReadEffectExtent(anchor.Element(WordprocessingDrawingNamespace + "effectExtent"))
            : null;
        XElement? textBoxBodyProperties = EnumerateDrawingOwnedElements(anchor, WordprocessingShapeNamespace + "bodyPr", cancellationToken)
            .FirstOrDefault();
        XElement? textBoxContent = EnumerateDrawingOwnedElements(anchor, WordprocessingNamespace + "txbxContent", cancellationToken)
            .FirstOrDefault();
        var themeColors = styles.RunThemeColors;
        RgbColor? headerFill = documentSettings?.CompatibilityMode == 15
            ? ReadPageHeaderWrapFill(anchor, themeColors, cancellationToken) : null;
        RgbColor? bodyFill = ReadBodyWrapFill(anchor, themeColors, cancellationToken, out var bodyRectangleFrame);
        RgbColor? cellFill = ReadCellSquareWrapFill(anchor, themeColors, cancellationToken);
        RgbColor? hiddenCellFill = cellFill is null ? ReadHiddenCellAnchorFill(anchor, themeColors, cancellationToken) : null;
        RgbColor? cellBackgroundFill = ReadCellBackgroundFill(anchor, themeColors, cancellationToken);
        XElement? backingBlip = ReadTextBoxBackingBlip(textBoxContent);
        string? relationshipId = ReadDrawingImageRelationshipId(anchor, cancellationToken, backingBlip);
        DocxInlineImage? image = ReadDrawingImage(anchor, package, relationships, styles.RunThemeColors, revision, cancellationToken, backingBlip);
        var (textBoxStrokeWidthEmuValue, textBoxStrokeColorHex) = ReadTextBoxOutline(anchor, textBoxContent, cancellationToken);
        string? textAnchor = OoxXml.TrimXmlToken((string?)textBoxBodyProperties?.Attribute("anchor"));
        XName? storyRoot = anchor.Document?.Root?.Name;
        string? verticalTextAnchor = textAnchor is "ctr" or "b" && wrapKind == DocxFloatingWrapKind.None &&
            (storyRoot == WordprocessingNamespace + "hdr" || storyRoot == WordprocessingNamespace + "ftr") &&
            (string?)positionH?.Attribute("relativeFrom") == "page" && (string?)positionV?.Attribute("relativeFrom") == "page" &&
            !OoxBoolean.IsTrue((string?)anchor.Attribute("simplePos")) && image is null && revision is null &&
            HasFixedTextBoxFlowClip(textBoxContent, textBoxBodyProperties, allowVerticalAlignment: true) ? textAnchor : null;
        IReadOnlyList<DocxBodyElement> textBoxBodyElements = ReadTextBoxBodyElements(
            textBoxContent,
            styles,
            numbering,
            documentSettings,
            package,
            relationships,
            markupMode,
            cancellationToken, appendTerminalTableParagraph: verticalTextAnchor is not null);

        bool hasFixedTextBox = wrapKind is DocxFloatingWrapKind.None or DocxFloatingWrapKind.TopAndBottom &&
            HasFixedTextBoxFlowClip(textBoxContent, textBoxBodyProperties, allowImplicitNoAutofit: true);
        bool hasExplicitFixedFrame = hasFixedTextBox && textBoxBodyProperties?.Element(DrawingNamespace + "noAutofit") is not null;
        bool hasEffectFreeFrame = hasFixedTextBox && HasEffectFreeTextBoxFrame(anchor, textBoxContent);
        return new DocxFloatingDrawing(
            ReadWrapDistance("distT", overridesVerticalDistance),
            ReadWrapDistance("distB", overridesVerticalDistance),
            ReadWrapDistance("distL", overridesHorizontalDistance),
            ReadWrapDistance("distR", overridesHorizontalDistance),
            (string?)anchor.Attribute("simplePos"),
            (string?)anchor.Attribute("relativeHeight"),
            (string?)anchor.Attribute("behindDoc"),
            (string?)anchor.Attribute("locked"),
            (string?)anchor.Attribute("layoutInCell"),
            (string?)anchor.Attribute("allowOverlap"),
            (string?)extent?.Attribute("cx"),
            (string?)extent?.Attribute("cy"),
            (string?)positionH?.Attribute("relativeFrom"),
            (string?)positionH?.Element(WordprocessingDrawingNamespace + "align"),
            (string?)positionH?.Element(WordprocessingDrawingNamespace + "posOffset"),
            (string?)positionV?.Attribute("relativeFrom"),
            (string?)positionV?.Element(WordprocessingDrawingNamespace + "align"),
            (string?)positionV?.Element(WordprocessingDrawingNamespace + "posOffset"),
            wrapKind,
            (string?)wrap?.Attribute("wrapText"),
            relationshipId,
            image,
            sourceParagraphIndex,
            sourceBlockIndex,
            (string?)textBoxBodyProperties?.Attribute("lIns"),
            (string?)textBoxBodyProperties?.Attribute("tIns"),
            (string?)textBoxBodyProperties?.Attribute("rIns"),
            (string?)textBoxBodyProperties?.Attribute("bIns"),
            TextBoxStrokeWidthEmuValue: textBoxStrokeWidthEmuValue,
            TextBoxStrokeColorHex: textBoxStrokeColorHex)
        {
            SimplePositionPoints = ReadSimpleAnchorPosition(anchor),
            HorizontalOffsetFraction = ReadPercentageOffset(positionH),
            VerticalOffsetFraction = ReadPercentageOffset(positionV),
            WrapEffectExtentPoints = effectExtent.GetValueOrDefault(),
            AnchorAlignmentEffectExtentPoints = bodyFill is not null && bodyRectangleFrame == WrapRectangleFrame.UnwrappedBody
                ? ReadEffectExtent(anchor.Element(WordprocessingDrawingNamespace + "effectExtent")).GetValueOrDefault()
                : null,
            HasFullImageContour = HasFullImageContour(anchor, wrap),
            LayoutBlockIndex = layoutBlockIndex,
            ParagraphOwner = anchor.Annotation<DocxParagraphDrawingOwner>(),
            TextSource = anchor.Annotation<DocxDrawingTextSource>(),
            SourcePartName = sourcePartName,
            Revisions = RevisionList(revision),
            TextBoxBodyElements = headerFill is null ? textBoxBodyElements : [],
            UsesTextBoxShapeAutoFit = UsesTextBoxShapeAutoFit(textBoxContent, textBoxBodyProperties, inline: false),
            HasFixedTextBoxFlowClip = wrapKind == DocxFloatingWrapKind.None && hasExplicitFixedFrame,
            TextBoxVerticalAnchor = verticalTextAnchor,
            HeaderRuleStroke = revision is null ? ReadHeaderRuleStroke(anchor, styles, cancellationToken) : null,
            HasEffectFreeTextBoxFrame = wrapKind == DocxFloatingWrapKind.None && hasEffectFreeFrame,
            HasFixedPlainWrapTextBox = wrapKind == DocxFloatingWrapKind.TopAndBottom &&
                hasExplicitFixedFrame && hasEffectFreeFrame,
            IsPageHeaderWrapRectangle = headerFill is not null,
            IsBodyWrapRectangle = bodyFill is not null && bodyRectangleFrame == WrapRectangleFrame.BodyParagraph,
            IsBodyOwnerWrapRectangle = bodyFill is not null &&
                bodyRectangleFrame is WrapRectangleFrame.BodyParagraphOwner or WrapRectangleFrame.BodyParagraphOwnerPair,
            FollowsOpeningBodySquareWrapRectangle = bodyFill is not null && bodyRectangleFrame == WrapRectangleFrame.BodyParagraphOwnerPair,
            IsBodyForegroundRectangle = bodyFill is not null && bodyRectangleFrame == WrapRectangleFrame.BodyForeground,
            IsHiddenBodyAnchorRectangle = bodyFill is not null && bodyRectangleFrame == WrapRectangleFrame.HiddenBodyParagraph,
            IsFixedBodyWrapRectangle = bodyFill is not null && bodyRectangleFrame == WrapRectangleFrame.FixedBody,
            IsCellSquareWrapRectangle = cellFill is not null,
            IsHiddenCellAnchorRectangle = hiddenCellFill is not null,
            IsCellBackgroundRectangle = cellBackgroundFill is not null,
            TextBoxBackingFill = (headerFill ?? bodyFill ?? cellFill ?? hiddenCellFill ?? cellBackgroundFill) is { } wrapColor
                ? (wrapColor, 1d) : ReadTextBoxBacking(textBoxContent, themeColors),
            TextBoxGradientBacking = ReadTextBoxGradientBacking(textBoxContent, themeColors)
        };

        // ECMA-376 Part 1 §20.4.2.3 gives the wrapping element precedence
        // for its own distances. Zero explicitly clears the anchor's distance.
        string? ReadWrapDistance(string name, bool canOverride) =>
            canOverride && (string?)wrap?.Attribute(name) is { } child &&
            uint.TryParse(child, NumberStyles.Integer, CultureInfo.InvariantCulture, out _)
                ? child : (string?)anchor.Attribute(name);

    }

    // A direct, untransformed rectangle can share one physical paint path.
    // Header rectangles may carry an empty textbox; body wrapping keeps that
    // payload on its existing textbox path.
    private enum WrapRectangleFrame
    {
        Header, BodyParagraph, BodyParagraphOwner, BodyParagraphOwnerPair, BodyForeground, FixedBody, UnwrappedBody, Cell,
        HiddenBodyParagraph, HiddenCellParagraph, CellBackground
    }

    private static RgbColor? ReadPageHeaderWrapFill(XElement anchor, IReadOnlyDictionary<string, string>? themeColors,
        CancellationToken token) => ReadPlainWrapFill(anchor, WrapRectangleFrame.Header, themeColors, token);

    private static RgbColor? ReadCellSquareWrapFill(XElement anchor, IReadOnlyDictionary<string, string>? themeColors,
        CancellationToken token) => ReadPlainWrapFill(anchor, WrapRectangleFrame.Cell, themeColors, token);

    private static RgbColor? ReadHiddenCellAnchorFill(XElement anchor, IReadOnlyDictionary<string, string>? themeColors,
        CancellationToken token) => ReadPlainWrapFill(anchor, WrapRectangleFrame.HiddenCellParagraph, themeColors, token);

    private static RgbColor? ReadCellBackgroundFill(XElement anchor, IReadOnlyDictionary<string, string>? themeColors,
        CancellationToken token) => OoxBoolean.IsTrue((string?)anchor.Attribute("behindDoc"))
            ? ReadPlainWrapFill(anchor, WrapRectangleFrame.CellBackground, themeColors, token) : null;

    private static RgbColor? ReadBodyWrapFill(XElement anchor, IReadOnlyDictionary<string, string>? themeColors,
        CancellationToken token, out WrapRectangleFrame frame)
    {
        XNamespace wp = WordprocessingDrawingNamespace;
        frame = ReadAnchorReferenceToken(anchor.Element(wp + "positionV")) switch
        {
            "page" or "margin" => WrapRectangleFrame.FixedBody,
            "paragraph" when anchor.Element(wp + "wrapNone") is not null =>
                OoxUnits.ReadCoordinateEmus((string?)anchor.Element(wp + "positionV")?.Element(wp + "posOffset")) is > 0
                    ? WrapRectangleFrame.BodyForeground : WrapRectangleFrame.HiddenBodyParagraph,
            "paragraph" when FollowsOpeningBodySquareWrapRectangle(anchor, token) => WrapRectangleFrame.BodyParagraphOwnerPair,
            "paragraph" when ReadAnchorReferenceToken(anchor.Element(wp + "positionH")) is "margin" or "column" =>
                WrapRectangleFrame.BodyParagraphOwner,
            _ => WrapRectangleFrame.BodyParagraph
        };
        RgbColor? fill = ReadPlainWrapFill(anchor, frame, themeColors, token);
        if (fill is not null || anchor.Element(wp + "wrapNone") is null) return fill;
        frame = WrapRectangleFrame.UnwrappedBody;
        return ReadPlainWrapFill(anchor, frame, themeColors, token);
    }

    private static bool FollowsOpeningBodySquareWrapRectangle(XElement anchor, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace, wp = WordprocessingDrawingNamespace;
        if (anchor.Element(wp + "wrapSquare") is null ||
            anchor.Parent?.Parent is not { } run || run.Name != w + "r" ||
            DocxSourceXml.FindStoredSourceOwner(run, token) is not { } paragraph || paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token)?.Name != w + "body") return false;

        // The first anchor keeps its single-shape path. The pair owns exactly
        // two consecutive opening drawings in stored paragraph order.
        var prefix = EnumerateOpeningBodyDrawingAnchors(paragraph, token).Take(3).ToArray();
        return prefix is [var first, var second] && anchor == second &&
            IsOpeningSquare(first) && IsOpeningSquare(second);

        bool IsOpeningSquare(XElement candidate) =>
            ReadAnchorReferenceToken(candidate.Element(wp + "positionH")) == "margin" &&
            ReadAnchorReferenceToken(candidate.Element(wp + "positionV")) == "paragraph" &&
            OoxUnits.ReadCoordinateEmus((string?)candidate.Element(wp + "positionV")?.Element(wp + "posOffset")) == 0 &&
            (string?)candidate.Element(wp + "wrapSquare")?.Attribute("wrapText") == "bothSides";
    }

    private static IEnumerable<XElement> EnumerateOpeningBodyDrawingAnchors(XElement paragraph, CancellationToken token,
        bool inlineSdtBoundaries = true)
    {
        XNamespace w = WordprocessingNamespace, wp = WordprocessingDrawingNamespace;
        foreach (XElement run in StoredOpeningItems(paragraph))
        {
            if (run.Name != w + "r") yield break;

            bool hasPayload = false;
            foreach (XElement payload in run.Elements())
            {
                token.ThrowIfCancellationRequested();
                if (payload.Name == w + "rPr") continue;
                if (payload.Name != w + "drawing" || payload.Elements().Take(2).ToArray() is not [var anchor] ||
                    anchor.Name != wp + "anchor") yield break;
                hasPayload = true;
                yield return anchor;
            }
            if (!hasPayload) yield break;
        }

        IEnumerable<XElement> StoredOpeningItems(XElement owner)
        {
            foreach (XElement child in DocxSourceXml.StoredChildren(owner, inlineSdtBoundaries))
            {
                token.ThrowIfCancellationRequested();
                if ((owner == paragraph && child.Name == w + "pPr") || IsTransparentDrawingBoundaryMarker(child)) continue;
                if (DocxSourceXml.IsTransparentInlineContainer(child))
                {
                    foreach (XElement item in StoredOpeningItems(child)) yield return item;
                }
                else yield return child;
            }
        }
    }

    private static bool IsAbsentOrFalseDrawingFlag(XAttribute? attribute) =>
        attribute is null || OoxBoolean.IsXmlFalse(attribute.Value, StringComparison.Ordinal);

    private static RgbColor? ReadPlainWrapFill(XElement anchor, WrapRectangleFrame frame,
        IReadOnlyDictionary<string, string>? themeColors, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace, wp = WordprocessingDrawingNamespace;
        XNamespace wps = WordprocessingShapeNamespace;
        bool body = frame != WrapRectangleFrame.Header;
        bool wrapsOwner = frame is WrapRectangleFrame.BodyParagraphOwner or WrapRectangleFrame.BodyParagraphOwnerPair;
        bool bodyForeground = frame == WrapRectangleFrame.BodyForeground;
        bool hiddenOwner = frame is WrapRectangleFrame.HiddenBodyParagraph or WrapRectangleFrame.HiddenCellParagraph;
        bool fixedBody = frame == WrapRectangleFrame.FixedBody;
        bool unwrappedBody = frame == WrapRectangleFrame.UnwrappedBody;
        bool cellBackground = frame == WrapRectangleFrame.CellBackground;
        bool cell = frame is WrapRectangleFrame.Cell or WrapRectangleFrame.HiddenCellParagraph or WrapRectangleFrame.CellBackground;
        if (anchor.Parent is not { } drawing || drawing.Name != w + "drawing" ||
            drawing.Parent is not { } run || run.Name != w + "r") return null;
        var owner = DocxSourceXml.FindStoredSourceOwner(run, token);
        if (owner?.Name != w + "p") return null;
        // These rectangles resolve their source through the measured paragraph.
        // The fixed body frame also checks the next block in stored order.
        bool usesStoredParagraphOwner = unwrappedBody || wrapsOwner || bodyForeground || fixedBody ||
            frame is WrapRectangleFrame.Cell or WrapRectangleFrame.Header;
        var container = usesStoredParagraphOwner
            ? DocxSourceXml.FindStoredSourceOwner(owner, token, inlineContent: !fixedBody)
            : owner.Parent;
        if (container?.Name != w + (cell ? "tc" : body ? "body" : "hdr") ||
            !cellBackground && !IsAbsentOrFalseDrawingFlag(anchor.Attribute("behindDoc")) ||
            !IsAbsentOrFalseDrawingFlag(anchor.Attribute("simplePos")) ||
            !IsAbsentOrFalseDrawingFlag(anchor.Element(wp + "docPr")?.Attribute("hidden"))) return null;
        var horizontal = anchor.Element(wp + "positionH");
        var vertical = anchor.Element(wp + "positionV");
        bool square = (string?)anchor.Element(wp + "wrapSquare")?.Attribute("wrapText") == "bothSides";
        bool topAndBottom = anchor.Element(wp + "wrapTopAndBottom") is not null;
        long? ownerOffset = wrapsOwner ? OoxUnits.ReadCoordinateEmus((string?)vertical?.Element(wp + "posOffset")) : null;
        bool wrapsInFrame = frame switch
        {
            WrapRectangleFrame.Header => IsOffset(horizontal, "page") && IsOffset(vertical, "page") &&
                (topAndBottom || square),
            WrapRectangleFrame.BodyParagraph => IsOffset(horizontal, "page") && IsOffset(vertical, "paragraph") && topAndBottom,
            WrapRectangleFrame.BodyParagraphOwner => IsOffset(vertical, "paragraph") &&
                (IsOffset(horizontal, "margin") &&
                    (topAndBottom || (ownerOffset == 0 || square) && IsOpeningSideRectangle()) ||
                 topAndBottom && IsOffset(horizontal, "column") &&
                    (ownerOffset == 0 && IsOpeningOwnerAnchor() && IsDrawingRun() && HasZeroEffectExtent() ||
                     ownerOffset > 0 && OoxUnits.ReadCoordinateEmus(horizontal!.Element(wp + "posOffset")!.Value) == 0)),
            WrapRectangleFrame.BodyParagraphOwnerPair => IsOffset(horizontal, "margin") && IsOffset(vertical, "paragraph") &&
                square && ownerOffset == 0,
            WrapRectangleFrame.BodyForeground => IsOffset(horizontal, "margin") && IsOffset(vertical, "paragraph") &&
                IsOpeningOwnerAnchor() && IsDrawingRun(allowTrailingText: true) && HasZeroEffectExtent(),
            WrapRectangleFrame.HiddenBodyParagraph => (IsOffset(horizontal, "margin") || IsOffset(horizontal, "column")) &&
                IsOffset(vertical, "paragraph") &&
                OoxUnits.ReadCoordinateEmus((string?)vertical?.Element(wp + "posOffset")) == 0 &&
                IsHiddenRectangleCarrier(),
            WrapRectangleFrame.HiddenCellParagraph => anchor.Element(wp + "wrapNone") is not null &&
                IsOffset(horizontal, "column") && IsOffset(vertical, "paragraph") &&
                OoxUnits.ReadCoordinateEmus(vertical!.Element(wp + "posOffset")!.Value) == 0 &&
                OoxBoolean.IsTrue((string?)anchor.Attribute("layoutInCell")) && IsDirectBodyCell() &&
                ReadOnOff(owner.Parent?.Parent?.Element(w + "trPr")?.Element(w + "tblHeader")) != true &&
                IsHiddenRectangleCarrier(),
            WrapRectangleFrame.Cell => square && OoxBoolean.IsTrue((string?)anchor.Attribute("layoutInCell")) &&
                IsDirectBodyCell() &&
                (IsOffset(horizontal, "column") && IsOffset(vertical, "paragraph") && IsOpeningOwnerRun() &&
                    OoxUnits.ReadCoordinateEmus(horizontal!.Element(wp + "posOffset")!.Value) == 0 &&
                    OoxUnits.ReadCoordinateEmus(vertical!.Element(wp + "posOffset")!.Value) == 0 &&
                    IsOnlyCellParagraph() &&
                    run.Elements().Where(child => child.Name != w + "rPr").Take(2).ToArray() is [var payload] &&
                    ReferenceEquals(payload, drawing) ||
                 IsMarginAlignment(horizontal, "right") && IsMarginAlignment(vertical, "bottom") &&
                    IsOpeningOwnerAnchor() && IsDrawingRun(allowTrailingText: true)),
            WrapRectangleFrame.CellBackground => anchor.Element(wp + "wrapNone") is not null &&
                IsOffset(horizontal, "page") && IsOffset(vertical, "paragraph") &&
                OoxBoolean.IsTrue((string?)anchor.Attribute("layoutInCell")) && IsDirectBodyCell() &&
                ReadOnOff(owner.Parent?.Parent?.Element(w + "trPr")?.Element(w + "tblHeader")) != true,
            WrapRectangleFrame.UnwrappedBody => (HasAlignedOrPercentageAxis(horizontal) || HasAlignedOrPercentageAxis(vertical)) &&
                CanPlaceUnwrappedAxis(horizontal, horizontalAxis: true) && CanPlaceUnwrappedAxis(vertical, horizontalAxis: false),
            _ => (IsOffset(horizontal, "page") || IsOffset(horizontal, "margin")) &&
                (IsOffset(vertical, "page") || IsOffset(vertical, "margin")) && square
        };
        if (!wrapsInFrame) return null;
        if (body && (!wrapsOwner && !bodyForeground && !cell && !hiddenOwner && !unwrappedBody && !HasFollowingPlainParagraph() ||
            BlocksPlainRectangleForBidi(owner) ||
            anchor.Element(wp + "effectExtent") is { } anchorEffect && ReadEffectExtent(anchorEffect) is null ||
            anchor.Element(wp + "wrapTopAndBottom")?.Element(wp + "effectExtent") is { } wrapEffect &&
            ReadEffectExtent(wrapEffect) is null ||
            cell && anchor.Element(wp + "wrapSquare")?.Element(wp + "effectExtent") is { } squareEffect &&
            ReadEffectExtent(squareEffect) is null)) return null;
        if (ReadPlainWpsRectangle(anchor, themeColors, fixedBody, wrapsOwner || bodyForeground || cell || hiddenOwner || unwrappedBody,
                out bool hasUnsupportedEffects) is not { } rectangle || hasUnsupportedEffects)
            return null;
        var (ownerShape, opaqueFill) = rectangle;
        if (ownerShape.Element(wps + "txbx") is { } textBox &&
            (body || textBox.Element(w + "txbxContent")?.Elements().ToArray() is not [var mark] || mark.Name != w + "p" || mark.HasElements)) return null;
        if (body && (ownerShape.Elements().Any(child => child.Name != wps + "spPr" && child.Name != wps + "bodyPr" &&
                    child.Name != wps + "cNvSpPr") || anchor.Elements().Count(child => child.Name.Namespace == wp &&
                    child.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal)) != 1)) return null;
        return opaqueFill;

        bool HasFollowingPlainParagraph()
        {
            var following = fixedBody
                ? DocxSourceXml.EnumerateFollowingStoredContent(owner!, container!, token, inlineContent: false).FirstOrDefault()
                : owner!.ElementsAfterSelf().FirstOrDefault();
            return following?.Name == w + "p" && !BlocksPlainRectangleForBidi(following);
        }

        bool HasAlignedOrPercentageAxis(XElement? position) =>
            OoxXml.TrimXmlToken((string?)position?.Element(wp + "align")) is not null || ReadPercentageOffset(position) is not null;

        bool CanPlaceUnwrappedAxis(XElement? position, bool horizontalAxis)
        {
            string? reference = ReadAnchorReferenceToken(position);
            if (horizontalAxis ? reference is not ("page" or "margin" or "column") :
                reference is not ("page" or "margin" or "paragraph"))
                return false;
            string? align = OoxXml.TrimXmlToken((string?)position?.Element(wp + "align"));
            if (align is not null)
                return horizontalAxis ? align is "left" or "center" or "right" or "inside" or "outside" :
                    DocxFloatingDrawing.ResolveUnwrappedVerticalAlignment(reference, align) is "top" or "center" or "bottom";
            return ReadPercentageOffset(position) is not null ||
                OoxUnits.ReadCoordinateEmus((string?)position?.Element(wp + "posOffset")) is not null;
        }

        bool IsHiddenRectangleCarrier() =>
            owner!.Element(w + "pPr") is { } properties &&
            properties.Elements().Where(child => child.Name != w + "spacing").Take(2).ToArray() is [var mark] &&
            mark.Name == w + "rPr" && mark.Elements().Take(2).ToArray() is [var vanish] && vanish.Name == w + "vanish" && ReadOnOff(vanish) == true &&
            owner.Elements().Where(child => child.Name != w + "pPr").Take(2).ToArray() is [var onlyRun] &&
            ReferenceEquals(onlyRun, run) &&
            IsDrawingRun() && HasZeroEffectExtent();

        bool IsDrawingRun(bool allowTrailingText = false)
        {
            if (drawing.Elements().Take(2).ToArray() is not [var onlyAnchor] || onlyAnchor != anchor)
                return false;

            bool foundDrawing = false;
            foreach (XElement payload in run.Elements())
            {
                token.ThrowIfCancellationRequested();
                if (payload.Name == w + "rPr") continue;
                if (!foundDrawing)
                {
                    if (payload != drawing) return false;
                    foundDrawing = true;
                }
                else if (!allowTrailingText || payload.Name != w + "t" || payload.HasElements) return false;
            }
            return foundDrawing;
        }

        bool HasZeroEffectExtent() =>
            anchor.Element(wp + "effectExtent") is not { } effect || ReadEffectExtent(effect) == (0d, 0d, 0d, 0d);

        // Markup compatibility has already selected and projected the active
        // run payload. Admit only the opening drawing in a direct body cell.
        bool IsDirectBodyCell()
        {
            var row = CellStructureParent(container!);
            if (row?.Name != w + "tr") return false;
            var table = CellStructureParent(row);
            return table?.Name == w + "tbl" && CellStructureParent(table)?.Name == w + "body";

            // A square uses the measured cell, row and table through stored content.
            XElement? CellStructureParent(XElement element) => frame == WrapRectangleFrame.Cell
                ? DocxSourceXml.FindStoredSourceOwner(element, token) : element.Parent;
        }

        bool IsOnlyCellParagraph() =>
            container!.Elements().Where(child => child.Name != w + "tcPr").Take(2).ToArray() is [var paragraph] &&
            ReferenceEquals(paragraph, owner) && owner.Descendants(wp + "anchor").Take(2).Count() == 1;

        bool IsOpeningSideRectangle() =>
            IsOpeningOwnerAnchor() &&
            (square || HasFullRectangularContour(anchor, anchor.Element(wp + "wrapTight")));

        bool IsOpeningOwnerAnchor() =>
            EnumerateOpeningBodyDrawingAnchors(owner, token, inlineSdtBoundaries: false).FirstOrDefault() == anchor;

        bool IsOpeningOwnerRun()
        {
            for (XElement child = run; child != owner; child = child.Parent!)
            {
                token.ThrowIfCancellationRequested();
                XElement parent = child.Parent!;
                if (DocxSourceXml.StoredChildren(parent).FirstOrDefault(element => parent != owner || element.Name != w + "pPr") != child)
                    return false;
            }

            return true;
        }

        bool IsOffset(XElement? position, string reference) => (string?)position?.Attribute("relativeFrom") == reference &&
            position!.Elements().ToArray() is [var offset] && offset.Name == wp + "posOffset" &&
            OoxUnits.ReadCoordinateEmus(offset.Value) is >= 0;

        bool IsMarginAlignment(XElement? position, string side) => (string?)position?.Attribute("relativeFrom") == "margin" &&
            position!.Elements().Take(2).ToArray() is [var alignment] && alignment.Name == wp + "align" &&
            alignment.Value == side;
    }

    private static bool BlocksPlainRectangleForBidi(XElement paragraph)
    {
        XNamespace w = WordprocessingNamespace;
        // An explicit off value preserves ordinary left-to-right placement.
        // Enabled and unrecognized values retain the rectangle fallback.
        return paragraph.Element(w + "pPr")?.Element(w + "bidi") is { } bidi &&
            !OoxBoolean.IsOff((string?)bidi.Attribute(w + "val"));
    }

    private static (RgbColor Color, double Width)? ReadHeaderRuleStroke(XElement anchor, DocxStyleSet styles,
        CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace, wp = WordprocessingDrawingNamespace;
        XNamespace a = DrawingNamespace, wps = WordprocessingShapeNamespace;
        XElement? drawing = anchor.Parent;
        XElement? run = drawing?.Parent;
        if (drawing?.Name != w + "drawing" || run?.Name != w + "r" ||
            DocxSourceXml.FindStoredSourceOwner(run, token) is not { } paragraph || paragraph.Name != w + "p" ||
            DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false)?.Name != w + "hdr" ||
            BlocksPlainRectangleForBidi(paragraph) ||
            IsHiddenDrawingRun(run, styles, paragraph) ||
            OoxBoolean.IsTrue((string?)anchor.Attribute("simplePos")) ||
            anchor.Elements().Where(element => element.Name.Namespace == wp &&
                element.Name.LocalName.StartsWith("wrap", StringComparison.Ordinal)).Take(2).ToArray() is not [var wrap] ||
            wrap.Name != wp + "wrapNone" || wrap.HasElements ||
            anchor.Element(wp + "effectExtent") is { } effect && ReadEffectExtent(effect) != (0d, 0d, 0d, 0d) ||
            !IsNonnegativeOffset(anchor.Element(wp + "positionH"), "column") ||
            !IsNonnegativeOffset(anchor.Element(wp + "positionV"), "paragraph")) return null;

        XElement? extent = anchor.Element(wp + "extent");
        if (OoxUnits.ReadCoordinateEmus((string?)extent?.Attribute("cx")) is not > 0 ||
            OoxUnits.ReadCoordinateEmus((string?)extent?.Attribute("cy")) != 0) return null;

        var data = anchor.Element(a + "graphic")?.Element(a + "graphicData");
        if ((string?)data?.Attribute("uri") != wps.NamespaceName || data!.Elements().Take(2).ToArray() is not [var owner] ||
            owner.Name != wps + "wsp" || owner.Elements().Take(4).ToArray() is not [var connection, var shape, var body] ||
            connection.Name != wps + "cNvCnPr" || connection.HasElements || connection.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration) ||
            shape.Name != wps + "spPr" || body.Name != wps + "bodyPr" || body.HasElements ||
            shape.Elements().Take(4).ToArray() is not [var transform, var geometry, var outline] ||
            transform.Name != a + "xfrm" || !HasIdentityWpsTransform(transform, extent) ||
            geometry.Name != a + "prstGeom" || OoxXml.ReadDrawingShapePreset(shape) != "straightConnector1" ||
            geometry.Elements().Take(2).ToArray() is not [var adjustments] || adjustments.Name != a + "avLst" || adjustments.HasElements ||
            outline.Name != a + "ln" || outline.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != "w") ||
            OoxUnits.ReadCoordinateEmus((string?)outline.Attribute("w")) is not (> 0 and long width) ||
            outline.Elements().Take(2).ToArray() is not [var fill] || fill.Name != a + "solidFill" ||
            fill.Elements().Take(2).ToArray() is not [var color] || color.Name != a + "srgbClr" || color.HasElements ||
            !RgbColor.TryParse((string?)color.Attribute("val"), out var stroke)) return null;

        return (stroke, OoxUnits.EmuToPoints(width));

        bool IsNonnegativeOffset(XElement? position, string reference) => ReadAnchorReferenceToken(position) == reference &&
            position!.Elements().Take(2).ToArray() is [var offset] && offset.Name == wp + "posOffset" &&
            OoxUnits.ReadCoordinateEmus(offset.Value) is >= 0;
    }

    private static (XElement Owner, RgbColor Fill)? ReadPlainWpsRectangle(XElement frame,
        IReadOnlyDictionary<string, string>? themeColors, bool allowsImplicitNoLine, bool allowsPlainBodyProperties,
        out bool hasUnsupportedEffects)
    {
        XNamespace wp = WordprocessingDrawingNamespace, a = DrawingNamespace, wps = WordprocessingShapeNamespace;
        hasUnsupportedEffects = false;
        var data = frame.Element(a + "graphic")?.Element(a + "graphicData");
        if ((string?)data?.Attribute("uri") != wps.NamespaceName || data!.Elements().ToArray() is not [var owner] ||
            owner.Name != wps + "wsp" || owner.Element(wps + "spPr") is not { } shape ||
            OoxXml.ReadDrawingShapePreset(shape) != "rect" ||
            shape.Element(a + "solidFill")?.Elements().ToArray() is not [var color] ||
            color.Name.Namespace != a || color.Name.LocalName is not ("srgbClr" or "schemeClr") ||
            color.Elements().Any(transform => !IsSupportedFillTransform(transform)) ||
            ReadDrawingBackingColor(color, themeColors) is not { Alpha: 1d, Color: var opaqueFill } ||
            !HasNoLine(shape.Element(a + "ln")) ||
            shape.Elements().Any(element => element.Name != a + "xfrm" && element.Name != a + "prstGeom" &&
                element.Name != a + "solidFill" && element.Name != a + "ln" && !IsShapeEffectList(element)) ||
            owner.Element(wps + "style") is not null ||
            owner.Element(wps + "bodyPr") is { HasElements: true } bodyProperties &&
                !(allowsPlainBodyProperties && bodyProperties.Elements().Take(2).ToArray() is [var fit] && fit.Name == a + "noAutofit" &&
                    HasPlainTextBoxFlow(shape, bodyProperties))) return null;
        var outerExtent = frame.Element(wp + "extent");
        if (shape.Element(a + "xfrm") is { } transform && !HasIdentityWpsTransform(transform, outerExtent)) return null;
        hasUnsupportedEffects = shape.Element(a + "effectLst") is { HasElements: true };
        return (owner, opaqueFill);

        bool HasNoLine(XElement? line) => allowsImplicitNoLine && line is null ||
            line?.Elements().ToArray() is [var fill] && fill.Name == a + "noFill";

        bool IsShapeEffectList(XElement element) => element.Name == a + "effectLst" &&
            element.Nodes().OfType<XText>().All(text => OoxXml.TrimXmlToken(text.Value) == "") &&
            element.Attributes().All(attribute => attribute.IsNamespaceDeclaration) &&
            !element.ElementsAfterSelf(a + "effectLst").Any();

        bool IsSupportedFillTransform(XElement transform) =>
            transform.Name.Namespace == a && !transform.HasElements && string.IsNullOrWhiteSpace(transform.Value) &&
            transform.Attributes().All(attribute => attribute.IsNamespaceDeclaration || attribute.Name == "val") &&
            OoxXml.TryParsePercentage((string?)transform.Attribute("val"), out double value) &&
            (transform.Name.LocalName switch
            {
                "alpha" => value is >= 0d and <= 1d,
                "alphaMod" => value >= 0d,
                "alphaOff" => value is >= -1d and <= 1d,
                "shade" or "tint" => value == 1d,
                _ => false
            });
    }

    private static bool HasIdentityWpsTransform(XElement transform, XElement? outerExtent)
    {
        XNamespace a = DrawingNamespace;
        return transform.Attributes().All(IsIdentityTransformAttribute) &&
            transform.Elements().Take(3).ToArray() is [var offset, var extent] &&
            offset.Name == a + "off" && OoxUnits.ReadCoordinateEmus((string?)offset.Attribute("x")) == 0 &&
            OoxUnits.ReadCoordinateEmus((string?)offset.Attribute("y")) == 0 && extent.Name == a + "ext" &&
            OoxUnits.ReadCoordinateEmus((string?)extent.Attribute("cx")) == OoxUnits.ReadCoordinateEmus((string?)outerExtent?.Attribute("cx")) &&
            OoxUnits.ReadCoordinateEmus((string?)extent.Attribute("cy")) == OoxUnits.ReadCoordinateEmus((string?)outerExtent?.Attribute("cy"));

        static bool IsIdentityTransformAttribute(XAttribute attribute) =>
            attribute.IsNamespaceDeclaration || attribute.Name.Namespace == XNamespace.None &&
            (attribute.Name.LocalName switch
            {
                "rot" => IsWholeDrawingTurn(attribute.Value),
                "flipH" or "flipV" => OoxBoolean.IsXmlFalse(attribute.Value, StringComparison.Ordinal),
                _ => false
            });
    }

    private static bool IsWholeDrawingTurn(string value) =>
        int.TryParse(OoxXml.TrimXmlToken(value), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int angle) &&
        OoxUnits.NormalizeDrawingAngleDegrees(angle) == 0d;

    private static (double Left, double Top, double Right, double Bottom)? ReadEffectExtent(XElement? element)
    {
        if (element is null ||
            OoxUnits.ReadCoordinateEmus((string?)element.Attribute("l")) is not { } left ||
            OoxUnits.ReadCoordinateEmus((string?)element.Attribute("t")) is not { } top ||
            OoxUnits.ReadCoordinateEmus((string?)element.Attribute("r")) is not { } right ||
            OoxUnits.ReadCoordinateEmus((string?)element.Attribute("b")) is not { } bottom) return null;
        return (OoxUnits.EmuToPoints(left), OoxUnits.EmuToPoints(top), OoxUnits.EmuToPoints(right), OoxUnits.EmuToPoints(bottom));
    }

    private static double? ReadPercentageOffset(XElement? position)
    {
        string name = position?.Name.LocalName == "positionH" ? "pctPosHOffset" : "pctPosVOffset";
        XElement? offset = position?.Element(Office2010WordDrawingNamespace + name);
        return offset is { HasElements: false } && OoxXml.TryParsePercentage(offset.Value, out double fraction)
            ? fraction : null;
    }

    private static (double X, double Y)? ReadSimpleAnchorPosition(XElement anchor)
    {
        if (!OoxBoolean.IsTrue((string?)anchor.Attribute("simplePos"))) return null;
        XElement? point = anchor.Element(WordprocessingDrawingNamespace + "simplePos");
        return OoxUnits.ReadCoordinateEmus((string?)point?.Attribute("x")) is { } x &&
            OoxUnits.ReadCoordinateEmus((string?)point?.Attribute("y")) is { } y
            ? (OoxUnits.EmuToPoints(x), OoxUnits.EmuToPoints(y)) : null;
    }

    private static bool UsesTextBoxShapeAutoFit(XElement? content, XElement? bodyProperties, bool inline)
    {
        XElement? shape = ReadTextBoxShapeProperties(content);
        if (shape is null || bodyProperties is null || bodyProperties.Parent != shape.Parent ||
            bodyProperties.Element(DrawingNamespace + "spAutoFit") is null ||
            bodyProperties.Element(DrawingNamespace + "noAutofit") is not null ||
            bodyProperties.Element(DrawingNamespace + "normAutofit") is not null ||
            !HasPlainTextBoxFlow(shape, bodyProperties))
            return false;

        string? preset = OoxXml.ReadDrawingShapePreset(shape);
        string? anchor = OoxXml.TrimXmlToken((string?)bodyProperties.Attribute("anchor"));
        return inline
            ? preset is ("rect" or "roundRect") && anchor is (null or "t" or "ctr") &&
                !OoxXml.ParseOptionalBool(bodyProperties, "anchorCtr")
            : preset == "rect" && anchor is (null or "t");
    }

    private static bool HasFixedTextBoxFlowClip(XElement? content, XElement? bodyProperties,
        bool allowImplicitNoAutofit = false, bool allowVerticalAlignment = false)
    {
        XElement? shape = ReadTextBoxShapeProperties(content);
        string? anchor = OoxXml.TrimXmlToken((string?)bodyProperties?.Attribute("anchor"));
        return shape is not null && bodyProperties is not null && bodyProperties.Parent == shape.Parent &&
            OoxXml.ReadDrawingShapePreset(shape) == "rect" &&
            (anchor is null or "t" || allowVerticalAlignment && anchor is "ctr" or "b") &&
            !OoxXml.ParseOptionalBool(bodyProperties, "anchorCtr") &&
            OoxXml.TrimXmlToken((string?)bodyProperties.Attribute("horzOverflow")) is (null or "overflow") &&
            OoxXml.TrimXmlToken((string?)bodyProperties.Attribute("vertOverflow")) is (null or "overflow") &&
            (allowImplicitNoAutofit || bodyProperties.Element(DrawingNamespace + "noAutofit") is not null) &&
            bodyProperties.Element(DrawingNamespace + "spAutoFit") is null &&
            bodyProperties.Element(DrawingNamespace + "normAutofit") is null &&
            HasPlainTextBoxFlow(shape, bodyProperties);
    }

    private static bool HasEffectFreeTextBoxFrame(XElement anchor, XElement? content)
    {
        XNamespace a = DrawingNamespace;
        XNamespace wps = WordprocessingShapeNamespace;
        XElement? shape = ReadTextBoxShapeProperties(content);
        if (shape?.Parent?.Name != wps + "wsp" || shape.Parent.Element(wps + "style") is not null ||
            shape.Element(a + "effectDag") is not null || shape.Element(a + "effectLst") is { HasElements: true } ||
            shape.Element(a + "extLst") is not null ||
            anchor.Element(WordprocessingDrawingNamespace + "effectExtent") is { } effect &&
            ReadEffectExtent(effect) != (0d, 0d, 0d, 0d))
            return false;
        return shape.Element(a + "ln") is not { } line ||
            line.Element(a + "noFill") is not null;
    }

    private static bool HasPlainTextBoxFlow(XElement shape, XElement bodyProperties)
    {
        XElement? transform = shape.Element(DrawingNamespace + "xfrm");
        return AttributeToken("vert") is (null or "horz") && AttributeToken("wrap") is (null or "square") &&
            AttributeToken("numCol") is (null or "1") && IsUnrotated(bodyProperties) && IsUnrotated(transform) &&
            !OoxXml.ParseOptionalBool(transform, "flipH") && !OoxXml.ParseOptionalBool(transform, "flipV");

        string? AttributeToken(string name) => OoxXml.TrimXmlToken((string?)bodyProperties.Attribute(name));
        static bool IsUnrotated(XElement? element) => element?.Attribute("rot") is not { } rotation ||
            IsWholeDrawingTurn(rotation.Value) || OoxXml.ReadOptionalDouble(element, "rot", double.NaN) == 0d;
    }

    private static (string? WidthEmuValue, string? ColorHex) ReadTextBoxOutline(
        XElement drawing, XElement? textBoxContent, CancellationToken token)
    {
        XElement? shape = ReadTextBoxShapeProperties(textBoxContent);
        XElement? directOutline = shape?.Element(DrawingNamespace + "ln");
        XElement? lineReference = shape?.Parent?.Element(WordprocessingShapeNamespace + "style")?.Element(DrawingNamespace + "lnRef");
        // Office uses the DrawingML default width when the shape and its style supply none.
        if (directOutline is not null && directOutline.Attribute("w") is null && lineReference is null &&
            directOutline.Element(DrawingNamespace + "noFill") is null &&
            directOutline.Element(DrawingNamespace + "solidFill") is { } fill &&
            !fill.Elements().Any(declaration => declaration.HasElements) && ResolveTextBoxOutlineColorHex(directOutline) is { } color)
        {
            return (OoxUnits.OfficeDrawingDefaultLineWidthEmus.ToString(CultureInfo.InvariantCulture), color);
        }

        // Word places box content inside the painted outline. An explicit
        // no-fill outline leaves the stored line width inactive for layout.
        // The drawing owner excludes outlines in nested drawings.
        XElement? outline = EnumerateDrawingOwnedElements(drawing, DrawingNamespace + "ln", token)
            .FirstOrDefault(element => element.Attribute("w") is not null);
        return outline?.Element(DrawingNamespace + "noFill") is not null ? default :
            ((string?)outline?.Attribute("w"), ResolveTextBoxOutlineColorHex(outline));
    }

    // Resolved opaque outline color hex (RRGGBB) for frame stroking.
    // Keep the existing sRGB and preset precedence; additional direct color
    // forms use the shared resolver only without transforms.
    private static string? ResolveTextBoxOutlineColorHex(XElement? outline)
    {
        XElement? solidFill = outline?.Element(DrawingNamespace + "solidFill");
        if (solidFill is null)
        {
            return null;
        }

        string? srgb = (string?)solidFill.Element(DrawingNamespace + "srgbClr")?.Attribute("val");
        if (!RgbColor.TryParse(srgb, out RgbColor color) &&
            !PptxPresetColors.TryResolve((string?)solidFill.Element(DrawingNamespace + "prstClr")?.Attribute("val"), out color))
        {
            XElement? declaration = solidFill.Elements().FirstOrDefault();
            if (declaration is null || declaration.Name.Namespace != DrawingNamespace ||
                declaration.Name.LocalName is not ("scrgbClr" or "hslClr") ||
                declaration.HasElements || declaration.ElementsAfterSelf().Any() ||
                !PptxColorResolver.TryReadColorDeclarationWithAlpha(declaration, PptxTheme.Empty, PptxColorMap.Default,
                    out color, out double alpha) || alpha != 1d)
                return null;
        }

        return string.Format(CultureInfo.InvariantCulture, "{0:X2}{1:X2}{2:X2}", color.Red, color.Green, color.Blue);
    }

    private static IReadOnlyList<DocxBodyElement> ReadTextBoxBodyElements(
        XElement? textBoxContent,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxDocumentSettings? documentSettings,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken, bool appendTerminalTableParagraph = false)
    {
        if (textBoxContent is null)
        {
            return [];
        }

        var body = ReadRelatedStoryBodyElements(
            textBoxContent.Elements(),
            styles,
            numbering,
            new DocxNumberingCounters(),
            package,
            relationships,
            documentSettings,
            markupMode,
            cancellationToken);
        if (ReadTextBoxShapeProperties(textBoxContent) is not null)
        {
            // An unassigned after side contributes no inter-paragraph gap
            // in WPS. Keep the existing terminal footprint used by box fitting.
            for (int i = 0; i + 1 < body.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (body[i] is DocxParagraphElement current && body[i + 1] is DocxParagraphElement &&
                    !DocxParagraphSpacing.HasAfterSpacingSide(current.Paragraph.Spacing))
                    body[i] = current with { Paragraph = current.Paragraph with { SpacingAfterPoints = 0d } };
            }
        }

        // A terminal table owns an empty Normal paragraph in an aligned box.
        // Measure its line through the usual paragraph and font resolution.
        if (appendTerminalTableParagraph && body.LastOrDefault() is DocxTableElement &&
            ReadParagraph(new XElement(WordprocessingNamespace + "p"), styles, numbering, new DocxNumberingCounters(),
                package, relationships, null, null, documentSettings, null, markupMode, cancellationToken) is { } mark)
            body.Add(new DocxParagraphElement(mark));

        return body;
    }

    private static bool IsBodyBlockElement(XElement element)
    {
        return element.Name == WordprocessingNamespace + "p" ||
            element.Name == WordprocessingNamespace + "tbl" ||
            element.Name == WordprocessingNamespace + "sectPr";
    }


    private static int? FindSourceAncestorIndex(XElement element, Dictionary<XElement, int> indexes)
    {
        foreach (XElement ancestor in element.Ancestors())
        {
            if (indexes.TryGetValue(ancestor, out int index))
            {
                return index;
            }
        }

        return null;
    }

    private static DocxPageSettings ReadPageSettings(
        XElement? sectionProperties,
        XDocument? settings,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        RelatedStoryPartCache storyCache)
    {
        cancellationToken.ThrowIfCancellationRequested();
        XElement? pageSize = sectionProperties?.Element(WordprocessingNamespace + "pgSz");
        XElement? pageMargins = sectionProperties?.Element(WordprocessingNamespace + "pgMar");
        XElement? titlePage = sectionProperties?.Element(WordprocessingNamespace + "titlePg");
        XElement? pageNumbering = sectionProperties?.Element(WordprocessingNamespace + "pgNumType");
        bool standaloneNumbering = pageNumbering?.Attribute(WordprocessingNamespace + "chapStyle") is null;
        // Word accepts an unsigned 32-bit restart, which also selects the static story.
        long? pageNumberStart = standaloneNumbering &&
            long.TryParse((string?)pageNumbering?.Attribute(WordprocessingNamespace + "start"),
                NumberStyles.Integer, CultureInfo.InvariantCulture, out long start) && start is >= 0 and <= uint.MaxValue ? start : null;
        DocxCounterFormat numberingFormat = standaloneNumbering
            ? ((string?)pageNumbering?.Attribute(WordprocessingNamespace + "fmt")) switch
            {
                "upperRoman" => DocxCounterFormat.RomanUpper,
                "lowerRoman" => DocxCounterFormat.RomanLower,
                "upperLetter" => DocxCounterFormat.AlphabeticUpper,
                "lowerLetter" => DocxCounterFormat.AlphabeticLower,
                "numberInDash" => DocxCounterFormat.NumberInDash,
                _ => DocxCounterFormat.Decimal
            }
            : DocxCounterFormat.Decimal;
        // Office A/B (w53 even-pages probe, Word-COM rendered): Word honors the
        // section-level flag; settings.xml stays as a fallback for packages that carry
        // it there (mirrors the titlePg section lookup above).
        XElement? evenAndOddHeaders = sectionProperties?.Element(WordprocessingNamespace + "evenAndOddHeaders")
            ?? settings?.Root?.Element(WordprocessingNamespace + "evenAndOddHeaders");
        DocxPageSettings pageSettings = new(
            (string?)pageSize?.Attribute(WordprocessingNamespace + "w"),
            (string?)pageSize?.Attribute(WordprocessingNamespace + "h"),
            (string?)pageSize?.Attribute(WordprocessingNamespace + "orient"),
            (string?)pageMargins?.Attribute(WordprocessingNamespace + "top"),
            (string?)pageMargins?.Attribute(WordprocessingNamespace + "right"),
            (string?)pageMargins?.Attribute(WordprocessingNamespace + "bottom"),
            (string?)pageMargins?.Attribute(WordprocessingNamespace + "left"),
            ReadTwipsAttribute(pageMargins, WordprocessingNamespace + "header"),
            ReadTwipsAttribute(pageMargins, WordprocessingNamespace + "footer"),
            ReadOnOff(titlePage),
            ReadOnOff(evenAndOddHeaders))
        {
            GutterDistancePoints = ReadTwipsAttribute(pageMargins, WordprocessingNamespace + "gutter"),
            GutterDistanceValue = (string?)pageMargins?.Attribute(WordprocessingNamespace + "gutter"),
            GutterOnRight = ReadOnOff(sectionProperties?.Element(WordprocessingNamespace + "rtlGutter")) == true,
            BodyLineGridPitch = ReadBodyLineGridPitch(sectionProperties),
            PageNumberStart = pageNumberStart,
            PageNumberFormat = numberingFormat,
            FootnoteColumnCount = sectionProperties?.Element(Office2012WordNamespace + "footnoteColumns") is { } noteColumns
                ? ReadNonNegativeIntAttribute(noteColumns, WordprocessingNamespace + "val") : 0,
            FootnoteReferenceSettings = ReadNoteReferenceSettings(sectionProperties?.Element(WordprocessingNamespace + "footnotePr")),
            EndnoteReferenceSettings = ReadNoteReferenceSettings(sectionProperties?.Element(WordprocessingNamespace + "endnotePr"))
        };
        if (sectionProperties is null)
        {
            return pageSettings;
        }

        var (headerBodyElementsByType, headerDrawingsByType) = ReadReferencedStaticStories(
            sectionProperties, package, relationships, styles, numbering, HeaderRelationshipType, "headerReference",
            markupMode, cancellationToken, storyCache);
        var (footerBodyElementsByType, footerDrawingsByType) = ReadReferencedStaticStories(
            sectionProperties, package, relationships, styles, numbering, FooterRelationshipType, "footerReference",
            markupMode, cancellationToken, storyCache);

        return pageSettings with
        {
            HeaderBodyElementsByType = headerBodyElementsByType,
            FooterBodyElementsByType = footerBodyElementsByType,
            HeaderFloatingDrawingsByType = headerDrawingsByType,
            FooterFloatingDrawingsByType = footerDrawingsByType
        };
    }

    private static double? ReadBodyLineGridPitch(XElement? section)
    {
        XNamespace w = WordprocessingNamespace;
        XElement? grid = section?.Element(w + "docGrid");
        return (string?)grid?.Attribute(w + "type") == "lines" &&
            (string?)section?.Element(w + "textDirection")?.Attribute(w + "val") is null or "lrTb"
            ? ReadLineGridPitch(grid) : null;
    }

    private static double? ReadLineGridPitch(XElement? grid) =>
        ReadNonNegativeIntAttribute(grid, WordprocessingNamespace + "linePitch") is int pitch && pitch > 0
            ? OoxUnits.TwipsToPoints(pitch) : null;

    private static XDocument? LoadRelatedXmlPart(OoxPackage package, string documentPartName, string relationshipType, out string? relatedPartName, CancellationToken cancellationToken, Action<OoxPdfDiagnostic>? diagnosticSink = null, HashSet<string>? warnedParts = null, IMemoryReservation? modelStorage = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OoxPart? part = FindRelatedPart(package, documentPartName, relationshipType, cancellationToken);
        relatedPartName = part?.Name;
        if (part is null)
        {
            return null;
        }

        XDocument related = package.LoadXml(part, cancellationToken);
        OoxMemory.GrowModel(modelStorage, related, cancellationToken);
        OoxMarkupCompatibility.WarnMustUnderstandOnce(related, part.Name, diagnosticSink, warnedParts);
        return related;
    }

    private static string ResolveRelatedPartNameOrDefault(OoxPackage package, string documentPartName, string relationshipType, CancellationToken cancellationToken)
    {
        return FindRelatedPart(package, documentPartName, relationshipType, cancellationToken)?.Name ?? documentPartName;
    }

    private static OoxPart? FindRelatedPart(OoxPackage package, string documentPartName, string relationshipType, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        OoxRelationship? relationship = package.GetRelationshipDictionary(documentPartName, cancellationToken).Values
            .FirstOrDefault(r => !r.IsExternal && r.Type == relationshipType && r.ResolvedTarget is not null);
        // Optional parts belong to this document through relationships. A
        // matching but unreferenced package payload does not configure the story.
        return relationship?.ResolvedTarget is null ? null : package.GetPart(relationship.ResolvedTarget);
    }

    private static IReadOnlyList<DocxFontTableEntry> ReadFontTableEntries(XDocument? fontTable)
    {
        if (fontTable is null)
        {
            return [];
        }

        return fontTable
            .Descendants(WordprocessingNamespace + "font")
            .Select(font => new DocxFontTableEntry(
                (string?)font.Attribute(WordprocessingNamespace + "name") ?? string.Empty,
                (string?)font.Element(WordprocessingNamespace + "altName")?.Attribute(WordprocessingNamespace + "val"),
                (string?)font.Element(WordprocessingNamespace + "charset")?.Attribute(WordprocessingNamespace + "val")))
            .Where(entry => entry.Name.Length != 0)
            .ToArray();
    }

    private static DocxThemeFonts ReadThemeFonts(XDocument? theme)
    {
        XElement? fontScheme = OoxXml.ReadDrawingThemeElements(theme)?.Element(DrawingNamespace + "fontScheme");
        if (fontScheme is null) return DocxThemeFonts.Empty;

        var major = OoxXml.ReadDrawingThemeTypefaces(fontScheme.Element(DrawingNamespace + "majorFont"));
        var minor = OoxXml.ReadDrawingThemeTypefaces(fontScheme.Element(DrawingNamespace + "minorFont"));
        return new DocxThemeFonts(
            MajorLatinTypeface: major.Latin,
            MinorLatinTypeface: minor.Latin,
            MajorComplexScriptTypeface: major.ComplexScript,
            MinorComplexScriptTypeface: minor.ComplexScript,
            MajorEastAsiaTypeface: major.EastAsian,
            MinorEastAsiaTypeface: minor.EastAsian);
    }
}
