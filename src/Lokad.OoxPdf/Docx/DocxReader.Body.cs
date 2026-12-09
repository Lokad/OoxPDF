using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private static (IReadOnlyList<DocxBodyElement> Elements, XElement? TerminalSectionProperties,
        Dictionary<XElement, DocxFloatingDrawing>? FramedPictures, IReadOnlyList<DocxLegacyParagraphFrame> LegacyParagraphFrames) ReadBodyElements(
        XDocument document,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        XDocument? settings,
        DocxDocumentSettings documentSettings,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        RelatedStoryPartCache storyCache,
        Dictionary<XElement, int>? floatingBlocks,
        bool projectCommentSelections,
        Action? reportUnsupportedInlineRectangleEffect)
    {
            void AddImplicitTerminalTableParagraph(List<DocxBodyElement> elements)
            {
                if (elements.Count == 0 ||
                    elements[^1] is not DocxTableElement)
                {
                    return;
                }

                // Office sizes the terminal mark like unsized runs (edge-mark14c: Normal
                // 14pt wins over hardcoded 11; style-less docs fall back to 12pt).
                double markFontSize = ResolveRunProperties(null, null, null, styles, null, out _).FontSize
                    ?? DocxDefaults.UnstyledRunFontSizePoints;
                elements.Add(new DocxImplicitParagraphElement(DocxBreakSourceKind.TerminalTable)
                {
                    MarkFontSizePoints = markFontSize
                });
            }

        var elements = new List<DocxBodyElement>();
        Dictionary<XElement, DocxFloatingDrawing>? framedPictures = null;
        List<DocxLegacyParagraphFrame>? legacyParagraphFrames = null;
        PendingLegacyParagraphFrame? pendingLegacyFrame = null;
        PendingLegacyParagraphFrame? pendingLegacyTableFrame = null;
        XElement? precedingLegacyPictureFrame = null;
        XElement? lastSectionProperties = null;
        var flowFields = new List<DocxComplexFieldState>();
        var comments = projectCommentSelections ? new DocxCommentProjection(elements) : null;
        bool mergeDeletedMarks = !DocxMarkupContext.FromMode(markupMode).IncludesDeletions;
        var numberingCounters = new DocxNumberingCounters();
        var inlineReferenceCounters = new DocxNoteReferenceCounters();
        DocxDocumentSettings authoredSettings = documentSettings;
        documentSettings = ResolveSingleSectionNoteReferenceSettings(document, documentSettings);
        IReadOnlyDictionary<XElement, DocxBodySectionSettings> sections = ResolveBodySectionSettings(
            document, authoredSettings, documentSettings, styles, markupMode, cancellationToken);
        if (sections.Count == 0 && document.Descendants(WordprocessingNamespace + "sectPr")
                .All(section => ReadBodyCharacterMetrics(section, styles) == DocxBodyCharacterMetrics.Ordinary))
        {
            documentSettings = documentSettings with { BodyCharacterMetrics = DocxBodyCharacterMetrics.Ordinary };
        }
        IEnumerable<XElement> bodyChildren = document.Descendants(WordprocessingNamespace + "body").Elements();
        bool followsOrdinarySeparator = false;
        XElement? previousSourceBlock = null;
        (int Start, XElement Next)? hiddenMarkSequence = null;
        foreach (var (scopedElement, tableFragments) in EnumerateLogicalTableBlocks(
            bodyChildren, styles, markupMode, cancellationToken, readCommentBoundaries: projectCommentSelections))
        {
            cancellationToken.ThrowIfCancellationRequested();
            XElement element = scopedElement.Element;
            XElement? precedingSourceBlock = previousSourceBlock;
            previousSourceBlock = tableFragments is { Count: > 0 } ? tableFragments[^1].Element : element;
            int? precedingHiddenMarks = hiddenMarkSequence is { } sequence && ReferenceEquals(element, sequence.Next)
                ? sequence.Start : null;
            hiddenMarkSequence = null;
            bool canConsumeStyleSeparator = followsOrdinarySeparator;
            followsOrdinarySeparator = false;
            if (sections.TryGetValue(element, out DocxBodySectionSettings? section))
            {
                documentSettings = section.Settings;
                inlineReferenceCounters.EnterSection(section);
            }
            DocxRevisionInfo? inheritedRevision = scopedElement.Revision;
            if (element.Name == WordprocessingNamespace + "p")
            {
                var leadingBookmarks = scopedElement.LeadingBookmarks;
                XElement? paragraphProperties = element.Element(WordprocessingNamespace + "pPr");
                bool honorHardBreaks = BodyUsesHardRunBreaks(paragraphProperties, documentSettings.ShowBreaksInFrames);
                bool HiddenBreak(XElement source) => IsHiddenHardRunBreak(source, styles, null);
                bool VisibleBreak(XElement source) => honorHardBreaks && IsPageOrColumnBreak(source) && !HiddenBreak(source);
                bool VisiblePageBreak(XElement source) => IsPageBreak(source) && VisibleBreak(source);
                bool VisibleColumnBreak(XElement source) => IsColumnBreak(source) && VisibleBreak(source);
                string? paragraphStyleId = ReadEffectiveParagraphStyleId(paragraphProperties, styles);
                DocxResolvedParagraphProperties resolvedParagraph = ResolveParagraphProperties(
                    ReadParagraphProperties(paragraphProperties, styles.RunThemeColors),
                    paragraphStyleId,
                    styles,
                    null);
                bool hasVisibleBreak = element.Elements().Any(child => HasVisibleRunBreak(child, VisibleBreak, markupMode));

                // Numbering belongs to the paragraph, outside its run children.
                // A visible marker keeps the source first line even when its only
                // run payload is a break; ordinary paragraph layout paints it.
                var sourceNumbering = hasVisibleBreak ? ResolveParagraphNumbering(paragraphProperties, resolvedParagraph,
                    paragraphStyleId, styles, numbering, cancellationToken) : null;
                bool hasListMarker = sourceNumbering is { } source && !string.IsNullOrWhiteSpace(source.Definition.Text);
                bool isPageBreakOnly = hasVisibleBreak && !hasListMarker &&
                    IsRunBreakOnlyParagraph(element, VisiblePageBreak, HiddenBreak, markupMode, keepsBreakParagraph: true);
                bool isColumnBreakOnly = hasVisibleBreak && !hasListMarker && !isPageBreakOnly &&
                    IsRunBreakOnlyParagraph(element, VisibleColumnBreak, HiddenBreak, markupMode, keepsBreakParagraph: true);
                var parts = hasVisibleBreak && !isPageBreakOnly && !isColumnBreakOnly
                    ? SplitParagraphAtRunBreaks(element, markupMode, VisibleBreak, HiddenBreak, styles, tableStyle: null, cancellationToken,
                        retainEmptyColumnTail: true, retainFirstLine: hasListMarker)
                    : null;
                // A first fragment can consume the preceding paragraph mark
                // before the authored break places the rest of the paragraph.
                bool canMergeLeadingFlow = !hasVisibleBreak || parts is [{ Paragraph: not null }, ..];
                var inlineCommentBoundaries = comments?.BeginParagraph(scopedElement.LeadingCommentBoundaries,
                    resolvedParagraph.PageBreakBefore != true && canMergeLeadingFlow &&
                    FindMergePredecessor(elements, mergeDeletedMarks) is not null,
                    cancellationToken);
                if (resolvedParagraph.PageBreakBefore == true)
                {
                    elements.Add(DocxBodyElementFactory.CreatePageBreak(
                        DocxBreakSourceKind.PageBreakBefore,
                        resolvedParagraph.PageBreakBeforeValue,
                        null,
                        revisions: inheritedRevision is null ? [] : [inheritedRevision]));
                }

                if (isPageBreakOnly || isColumnBreakOnly)
                {
                    DocxParagraph? breakParagraph = ReadParagraph(element, styles, numbering, numberingCounters, package, relationships, tableCellStyle: null, inlineReferenceCounters: inlineReferenceCounters, documentSettings: documentSettings, inheritedRevision: inheritedRevision, markupMode: markupMode, cancellationToken: cancellationToken,
                        leadingBookmarks: leadingBookmarks, flowFields: flowFields, retainUnmatchedCommentStarts: projectCommentSelections);
                    Func<XElement, bool> isVisibleBreak = isPageBreakOnly ? VisiblePageBreak : VisibleColumnBreak;
                    int breakCount = element.Elements().SelectMany(child => EnumerateVisibleRunBreaks(child, isVisibleBreak, markupMode)).Count();
                    elements.Add(isPageBreakOnly
                        ? DocxBodyElementFactory.CreatePageBreak(DocxBreakSourceKind.RunBreak, "page", breakParagraph, null, breakCount)
                        : DocxBodyElementFactory.CreateManualBreak(DocxBreakSourceKind.RunBreak, "column", breakParagraph, breakCount));
                    comments?.TrackParagraph(breakParagraph, cancellationToken);
                    AppendSectionBreak(paragraphProperties, inheritedRevision);

                    continue;
                }

                if (parts is not null)
                {
                    using IEnumerator<XElement>? sourceAnchors = floatingBlocks is null ? null :
                        EnumerateSplitFloatingAnchors(element).GetEnumerator();
                    bool matchesSourceAnchors = sourceAnchors is not null;
                    var bookmarksForFragment = leadingBookmarks;
                    var paragraphs = new DocxParagraph?[parts.Count];
                    ParagraphBreakPart? lastParagraph = parts.LastOrDefault(part => part.Paragraph is not null);
                    // A layout break does not end an authored field. Finish its
                    // instruction and result before publishing the fragments.
                    for (int i = 0; i < parts.Count; i++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        ParagraphBreakPart part = parts[i];
                        if (part.Paragraph is null) continue;
                        bool retainColumnMark = !part.EndsBeforeBreak && i > 0 &&
                            string.Equals(parts[i - 1].BreakValue, "column", StringComparison.OrdinalIgnoreCase);
                        paragraphs[i] = ReadParagraph(part.Paragraph, styles, numbering, numberingCounters, package, relationships, tableCellStyle: null, inlineReferenceCounters: inlineReferenceCounters, documentSettings: documentSettings, inheritedRevision: inheritedRevision, markupMode: markupMode, cancellationToken: cancellationToken,
                            isContinuationFragment: !part.IsFirstFragment, leadingBookmarks: bookmarksForFragment,
                            flowFields: flowFields, continuesAfterBreak: !ReferenceEquals(part, lastParagraph),
                            retainEmptyColumnMark: retainColumnMark, retainUnmatchedCommentStarts: projectCommentSelections,
                            leadingInlineCommentBoundaries: i == 0 ? inlineCommentBoundaries : null);
                        bookmarksForFragment = null;
                    }
                    MoveListMarkerAfterLeadingPageBreak(parts, paragraphs, cancellationToken);
                    for (int i = 0; i < parts.Count; i++)
                    {
                        ParagraphBreakPart part = parts[i];
                        cancellationToken.ThrowIfCancellationRequested();
                        if (part.BreakValue is not null)
                        {
                            if (string.Equals(part.BreakValue, "column", StringComparison.OrdinalIgnoreCase))
                            {
                                var columnBreak = DocxBodyElementFactory.CreateManualBreak(DocxBreakSourceKind.RunBreak, "column", null);
                                // The opening unformatted break leaves an empty line in the outgoing
                                // column. Saved page-break hints have no payload, as in the splitter.
                                if (i == 0 && inheritedRevision is null && sourceNumbering is null &&
                                    element.Elements().FirstOrDefault(child => child != paragraphProperties &&
                                        !DocxSourceXml.IsLastRenderedPageBreakHintRun(child)) is { } firstRun &&
                                    firstRun.Name == WordprocessingNamespace + "r" &&
                                    firstRun.Element(WordprocessingNamespace + "br") is { } marker &&
                                    firstRun.Elements().Where(child => !DocxSourceXml.IsLastRenderedPageBreakHint(child))
                                        .Take(2).Count() == 1 && VisibleColumnBreak(marker))
                                {
                                    var empty = new XElement(WordprocessingNamespace + "p", paragraphProperties is null ? null : new XElement(paragraphProperties));
                                    columnBreak = columnBreak with { OutgoingEmptyLine = ReadParagraph(empty, styles, numbering,
                                        numberingCounters, package, relationships, null, null, documentSettings, null, markupMode,
                                        cancellationToken, continuesAfterBreak: true) };
                                }
                                else if (i == 1 && parts.Count == 3 && inheritedRevision is null && sourceNumbering is null &&
                                    paragraphs[0] is { Runs.Count: > 0 } &&
                                    parts[2].Paragraph is { } tail && tail.Elements().All(child => child.Name == WordprocessingNamespace + "pPr") &&
                                    element.Elements().LastOrDefault(child => !DocxSourceXml.IsLastRenderedPageBreakHintRun(child)) is { } lastRun &&
                                    lastRun.Name == WordprocessingNamespace + "r" &&
                                    lastRun.Elements().Where(child => !DocxSourceXml.IsLastRenderedPageBreakHint(child)).Take(2).ToArray()
                                        is [var terminal] && VisibleColumnBreak(terminal))
                                {
                                    columnBreak = columnBreak with { HasTerminalColumnMark = true };
                                }
                                elements.Add(columnBreak);
                            }
                            else
                            {
                                var pageBreak = DocxBodyElementFactory.CreatePageBreak(DocxBreakSourceKind.RunBreak, part.BreakValue, null, null);
                                // The opening break has no preceding fragment. Its first
                                // following line still belongs to the source paragraph.
                                if (i == 0 && documentSettings is { CompatibilityMode: 14, SuppressSpacingBeforeAfterPageBreak: false } &&
                                    parts.Count > 1 && parts[1] is { StartsAfterBreak: true, IsFirstFragment: true } &&
                                    paragraphs[1] is { SpacingBeforePoints: > 0d, Spacing.ContextualSpacing: not true } follower &&
                                    DocxLayoutEngine.HasDistanceBasedParagraphSpacing(follower))
                                    pageBreak = pageBreak with { FollowingParagraphBeforeSpacingPoints = follower.SpacingBeforePoints };
                                elements.Add(pageBreak);
                            }

                            continue;
                        }

                        if (part.Paragraph is null)
                        {
                            continue;
                        }

                        int? blockIndex = null;
                        if (paragraphs[i] is { } splitParagraph)
                        {
                            blockIndex = AppendFlowParagraph(elements,
                                AdjustBreakParagraphFragment(splitParagraph, part, sourceNumbering?.Definition.Indent),
                                mergeDeletedMarks, flowFields, cancellationToken, comments);
                        }
                        if (matchesSourceAnchors)
                        {
                            // The splitter clones the run payloads in source order.
                            // Match each cloned anchor to its authored XML element.
                            foreach (XElement clone in EnumerateSplitFloatingAnchors(part.Paragraph))
                            {
                                cancellationToken.ThrowIfCancellationRequested();
                                if (!sourceAnchors!.MoveNext() || !XNode.DeepEquals(sourceAnchors.Current, clone))
                                {
                                    matchesSourceAnchors = false;
                                    break;
                                }
                                if (blockIndex is { } index)
                                {
                                    floatingBlocks![sourceAnchors.Current] = index;
                                    if (clone.Annotation<DocxDrawingTextSource>() is { } textSource)
                                        sourceAnchors.Current.AddAnnotation(textSource);
                                }
                            }
                        }
                    }

                    AppendSectionBreak(paragraphProperties, inheritedRevision);

                    continue;
                }

                bool canPlaceFramedPicture = paragraphProperties?.Element(WordprocessingNamespace + "framePr") is not null &&
                    flowFields.Count == 0 && inheritedRevision is null &&
                    FindMergePredecessor(elements, mergeDeletedMarks) is null;
                bool canTrackLegacyFrame = (canPlaceFramedPicture || pendingLegacyFrame is not null ||
                    pendingLegacyTableFrame is not null) &&
                    comments is null && inheritedRevision is null && flowFields.Count == 0;
                bool canTrackVmlTextBox = element.Element(WordprocessingNamespace + "r")?.Element(WordprocessingNamespace + "pict") is not null &&
                    comments is null && inheritedRevision is null && leadingBookmarks is not { Count: > 0 } &&
                    flowFields.Count == 0 && !canConsumeStyleSeparator && FindMergePredecessor(elements, mergeDeletedMarks) is null;
                DocxParagraph? paragraph = ReadParagraph(element, styles, numbering, numberingCounters, package, relationships, tableCellStyle: null, inlineReferenceCounters: inlineReferenceCounters, documentSettings: documentSettings, inheritedRevision: inheritedRevision, markupMode: markupMode, cancellationToken: cancellationToken,
                    leadingBookmarks: leadingBookmarks, flowFields: flowFields, retainUnmatchedCommentStarts: projectCommentSelections,
                    leadingInlineCommentBoundaries: inlineCommentBoundaries,
                    reportUnsupportedInlineRectangleEffect: reportUnsupportedInlineRectangleEffect);
                if (paragraph is not null)
                {
                    XElement? framedInline = null;
                    DocxFloatingDrawing? framedPicture = canPlaceFramedPicture && flowFields.Count == 0
                        ? ReadLegacyPictureFrame(element, paragraph, cancellationToken, out framedInline) : null;
                    if (framedPicture is not null)
                    {
                        // Only the picture leaves inline flow. An anchor-only paragraph
                        // still places its resolved mark and keeps its source block.
                        paragraph = paragraph with
                        {
                            Runs = [paragraph.ParagraphMarkRun!],
                            Images = [],
                            InlineContent = null,
                            ParagraphMarkRun = null
                        };
                    }
                    bool allowStyleSeparator = !hasVisibleBreak &&
                        CanUseStyleSeparatorBoundary(paragraphProperties, inheritedRevision, scopedElement.LeadingCommentBoundaries);
                    bool hasHiddenMark = paragraph.HasHiddenParagraphMark;
                    if ((hasHiddenMark || precedingHiddenMarks is not null) && comments is null &&
                        flowFields.Count == 0 && !hasVisibleBreak && !canConsumeStyleSeparator && inheritedRevision is null &&
                        FindMergePredecessor(elements, mergeDeletedMarks) is null &&
                        CanComposeBodyParagraphMark(element, paragraphProperties, paragraph, cancellationToken))
                    {
                        if (hasHiddenMark)
                        {
                            if (element.ElementsAfterSelf().FirstOrDefault() is { } next && next.Name == WordprocessingNamespace + "p")
                                hiddenMarkSequence = (precedingHiddenMarks ?? elements.Count, next);
                        }
                        else if (precedingHiddenMarks is { } start)
                            paragraph = ComposeBodyParagraphAcrossHiddenMarks(elements, start, paragraph, flowFields, cancellationToken);
                    }
                    int blockIndex = AppendFlowParagraph(elements, paragraph, mergeDeletedMarks, flowFields, cancellationToken,
                        comments, allowStyleSeparator && canConsumeStyleSeparator);
                    followsOrdinarySeparator = allowStyleSeparator && paragraph.HasStyleSeparator;
                    BindFloatingDrawingBlocks(element, null, floatingBlocks, blockIndex, cancellationToken);
                    if (framedPicture is not null)
                    {
                        (framedPictures ??= new(ReferenceEqualityComparer.Instance)).Add(framedInline!,
                            framedPicture with { LayoutBlockIndex = blockIndex });
                    }
                    if (canTrackLegacyFrame && framedPicture is null && flowFields.Count == 0)
                        TrackLegacyParagraphFrame(element, paragraph, blockIndex, precedingSourceBlock, precedingLegacyPictureFrame,
                            ref pendingLegacyFrame, ref pendingLegacyTableFrame, ref legacyParagraphFrames,
                            ignoreHardBreaks: !honorHardBreaks, cancellationToken);
                    if (canTrackVmlTextBox && blockIndex == elements.Count - 1 && flowFields.Count == 0 &&
                        !hasHiddenMark && precedingHiddenMarks is null &&
                        TryReadStockBodyVmlTextBox(element, blockIndex, cancellationToken, out var textBox, out var drawing))
                    {
                        var boxBody = ReadTextBoxBodyElements(textBox, styles, numbering, documentSettings, package, relationships,
                            markupMode, cancellationToken);
                        if (boxBody is [DocxParagraphElement { Paragraph: { } note }] && DocxPlainBodyFrame.IsPlainParagraph(note) &&
                            ReadParagraph(new XElement(element.Name, paragraphProperties is null ? null : new XElement(paragraphProperties)),
                                styles, numbering, new DocxNumberingCounters(), package, relationships, tableCellStyle: null,
                                inlineReferenceCounters: null, documentSettings: documentSettings, inheritedRevision: null, markupMode: markupMode,
                                cancellationToken: cancellationToken) is { PageBreakBefore: false } mark &&
                            DocxPlainBodyFrame.IsPlainParagraph(mark))
                            (legacyParagraphFrames ??= []).Add(new(blockIndex, 1, drawing with { TextBoxBodyElements = boxBody },
                                VmlOwnerMark: new(mark)));
                    }
                    precedingLegacyPictureFrame = framedPicture is null ? null : element;
                }

                AppendSectionBreak(paragraphProperties, inheritedRevision, element);
            }
            else
            {
                flowFields.Clear();
                // A table or external import interrupts the projected paragraph
                // sequence. Its content needs its own selection ownership.
                pendingLegacyTableFrame = null;
                if (element.Name == WordprocessingNamespace + "tbl")
                {
                    DocxTable? table = ReadTable(scopedElement, styles, numbering, numberingCounters, package, relationships,
                        inlineReferenceCounters, documentSettings, markupMode, cancellationToken, tableFragments, projectCommentSelections);
                    if (table is not null)
                    {
                        BindFloatingDrawingBlocks(element, tableFragments, floatingBlocks, elements.Count, cancellationToken);
                        if (comments is null && inheritedRevision is null && tableFragments is null &&
                            scopedElement.LeadingBookmarks is not { Count: > 0 })
                            pendingLegacyTableFrame = ReadLegacyTableFrame(element, table, elements.Count, cancellationToken);
                        XElement? properties = element.Element(WordprocessingNamespace + "tblPr");
                        if (table.HasFloatingPosition && HasEffectiveTablePositionForFlowWarning(properties))
                        {
                            var position = properties!.Element(WordprocessingNamespace + "tblpPr")!;
                            table = table with
                            {
                                ReportsFloatingFlowFallback = true,
                                HasTextRelativeVerticalPosition = ReadToken(position, "vertAnchor") == "text",
                                PagePosition = ReadPageTablePosition(position)
                            };
                        }
                        if (tableFragments is null && pendingLegacyTableFrame is null && !table.HasFloatingPosition &&
                            table.Revisions.Count == 0 && !table.VisualRightToLeft)
                            table = ResolveRowContextualSpacing(table, styles, documentSettings, cancellationToken);
                        elements.Add(DocxBodyElementFactory.CreateTable(table));
                    }
                }
                if (pendingLegacyTableFrame is null || pendingLegacyFrame is not { Drawing.IsAutomaticPageLegacyFrame: true } frame ||
                    !AreAdjacentStoredBodyBlocks(frame.LastParagraph, element, cancellationToken))
                    pendingLegacyFrame = null;
                comments?.FinishGroup(cancellationToken);
            }
        }

        comments?.FinishGroup(cancellationToken);
        AddImplicitTerminalTableParagraph(elements);
        return (elements, elements.LastOrDefault() is DocxSectionBreakElement ? lastSectionProperties : null,
            framedPictures, legacyParagraphFrames ?? []);

        void AppendSectionBreak(XElement? paragraphProperties, DocxRevisionInfo? revision, XElement? carrier = null)
        {
            if (paragraphProperties?.Element(WordprocessingNamespace + "sectPr") is not { } sectionProperties) return;
            lastSectionProperties = sectionProperties;
            var section = ReadSectionBreak(sectionProperties, package, relationships, styles, numbering,
                settings, markupMode, cancellationToken, storyCache, revision);
            if (section.Revisions.Count == 0 && carrier is not null &&
                ReadSectionCarrierFrame(paragraphProperties) is { } frame &&
                DocxSourceXml.FindStoredSourceOwner(carrier, cancellationToken, inlineContent: false)?.Name ==
                    WordprocessingNamespace + "body")
                section = section with { CarrierFrame = frame };
            if (revision is null && carrier is not null && !carrier.Elements().Skip(1).Any())
                section = section with
                {
                    HasBareParagraphMark = !paragraphProperties.Elements().Skip(1).Any(),
                    HasPropertyOnlyParagraphCarrier = paragraphProperties.Element(WordprocessingNamespace + "pBdr") is null
                };
            if (section.Revisions.Count == 0 && carrier is not null &&
                paragraphProperties.Elements().FirstOrDefault() == sectionProperties && !sectionProperties.ElementsAfterSelf().Any() &&
                ReadAdjacentTextRelativeTablePosition(carrier, cancellationToken) is not null &&
                ReadLeadingClearAllBreakLength(carrier, paragraphProperties, cancellationToken, allowTrailingText: false) == 1)
                section = section with { HasClearOnlyParagraphCarrier = true };
            elements.Add(section);
            numberingCounters.RestartSection(numbering.SectionRestartGroups, cancellationToken);
        }

        IEnumerable<XElement> EnumerateSplitFloatingAnchors(XElement paragraph)
        {
            foreach (XElement anchor in EnumerateFloatingAnchors(paragraph, cancellationToken))
            {
                if (markupMode != OoxPdfDocxMarkupMode.Original || !IsInsideExcludedRevisionContainer(anchor, markupMode))
                    yield return anchor;
            }
        }
    }

    private static DocxPageTablePosition? ReadPageTablePosition(XElement position, bool allowVerticalMargin = false)
    {
        XNamespace w = WordprocessingNamespace;
        string? vertical = ReadToken(position, "vertAnchor");
        bool fromMargin = allowVerticalMargin && vertical == "margin";
        if (ReadToken(position, "horzAnchor") != "page" || (vertical != "page" && !fromMargin) ||
            position.Attribute(w + "tblpXSpec") is not null || position.Attribute(w + "tblpYSpec") is not null ||
            ReadTwipsAttribute(position, w + "tblpX") is not double x ||
            ReadTwipsAttribute(position, w + "tblpY") is not double y ||
            !ReadClearance("leftFromText", out double left) || !ReadClearance("rightFromText", out double right) ||
            !ReadClearance("topFromText", out double top) || !ReadClearance("bottomFromText", out double bottom))
            return null;

        return new DocxPageTablePosition(x, y, left, top, right, bottom, fromMargin);

        bool ReadClearance(string name, out double value)
        {
            double? parsed = ReadTwipsAttribute(position, w + name);
            value = parsed ?? 0d;
            return parsed is >= 0d || position.Attribute(w + name) is null;
        }
    }

    private static XElement? ReadAdjacentTextRelativeTablePosition(XElement carrier, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        if (DocxSourceXml.FindStoredSourceOwner(carrier, token, inlineContent: false) is not { } body ||
            body.Name != w + "body") return null;
        XElement? preceding = DocxSourceXml.EnumerateAdjacentStoredContent(carrier, body, token, inlineContent: false, previous: true)
            .FirstOrDefault();
        if (preceding?.Name != w + "tbl") return null;
        XElement? properties = preceding.Element(w + "tblPr");
        XElement? position = properties?.Element(w + "tblpPr");
        // An adjacent text-relative table at its carrier, without a vertical
        // text gap. Distant and independently positioned tables retain the
        // ordinary section-carrier flow.
        return position is not null &&
            ReadToken(position, "vertAnchor") == "text" && position.Attribute(w + "tblpYSpec") is null &&
            ReadTablePositionOffset(position, "tblpY") is 0 or 1 &&
            ReadTablePositionOffset(position, "topFromText") == 0 &&
            ReadTablePositionOffset(position, "bottomFromText") == 0 &&
            HasEffectiveTablePositionForFlowWarning(properties) ? position : null;
    }

    private static DocxFloatingDrawing? ReadLegacyPictureFrame(XElement source, DocxParagraph paragraph, CancellationToken token,
        out XElement? inline)
    {
        inline = null;
        if (DocxSourceXml.FindStoredSourceOwner(source, token, inlineContent: false) is not { } body ||
            body.Name != WordprocessingNamespace + "body" ||
            source.Element(WordprocessingNamespace + "pPr")?.Element(WordprocessingNamespace + "framePr") is not { } frame ||
            source.Elements().Take(3).ToArray() is not [var properties, var run] || properties != frame.Parent ||
            run.Name != WordprocessingNamespace + "r" ||
            paragraph is not { Runs.Count: 0, ParagraphMarkRun.Text.Length: 0, Revisions.Count: 0,
                BookmarkAnchors.Count: 0, CommentRanges.Count: 0, FieldReferences.Count: 0, InlineReferences.Count: 0,
                Hyperlinks.Count: 0, ListLabel: null, Shading: null, HasDeletedParagraphMark: false } ||
            paragraph.Images is not [var image] || !IsPlainLegacyFramePicture(image))
            return null;

        var additionalProperties = properties.Elements().Where(property => property != frame).Take(2).ToArray();
        if (additionalProperties is not [] &&
            (additionalProperties is not [var keepNext] || keepNext.Name != WordprocessingNamespace + "keepNext" ||
             !OoxBoolean.IsOff(ReadToken(keepNext, "val")) || keepNext.HasElements || keepNext.Value.Length != 0 ||
             keepNext.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration && attribute.Name != WordprocessingNamespace + "val")))
            return null;

        XElement? drawing = run.Elements().Take(3).ToArray() switch
        {
            [var onlyChild] => onlyChild,
            [var runProperties, var child] when runProperties.Name == WordprocessingNamespace + "rPr" &&
                runProperties.Element(WordprocessingNamespace + "rPrChange") is null => child,
            _ => null
        };
        if (drawing?.Name != WordprocessingNamespace + "drawing" ||
            drawing.Elements().Take(2).ToArray() is not [var pictureInline] ||
            pictureInline.Name != WordprocessingDrawingNamespace + "inline")
            return null;

        if (ReadFrameTwips(frame, "x") is not int x || x < 0 ||
            ReadFrameTwips(frame, "y") is not int y || y < 0 || frame.HasElements || frame.Value.Length != 0 ||
            frame.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != WordprocessingNamespace ||
                 attribute.Name.LocalName is not ("hAnchor" or "vAnchor" or "wrap" or "x" or "y" or "hSpace" or "vSpace"))) ||
            ReadToken(frame, "hAnchor") != "page" || ReadToken(frame, "vAnchor") != "page" ||
            ReadToken(frame, "wrap") != "notBeside" ||
            (frame.Attribute(WordprocessingNamespace + "hSpace") is not null && ReadFrameTwips(frame, "hSpace") is not >= 0) ||
            (frame.Attribute(WordprocessingNamespace + "vSpace") is not null && ReadFrameTwips(frame, "vSpace") != 0) ||
            SharesFrame(DocxSourceXml.EnumerateAdjacentStoredContent(source, body, token, inlineContent: false, previous: true).FirstOrDefault()) ||
            SharesFrame(DocxSourceXml.EnumerateAdjacentStoredContent(source, body, token, inlineContent: false).FirstOrDefault()))
            return null;

        XElement? payload = pictureInline.Element(DrawingNamespace + "graphic")?.Element(DrawingNamespace + "graphicData");
        XElement? extent = pictureInline.Element(WordprocessingDrawingNamespace + "extent");
        XElement? effects = pictureInline.Element(WordprocessingDrawingNamespace + "effectExtent");
        var effectExtent = ReadEffectExtent(effects);
        if (pictureInline.Elements(DrawingNamespace + "graphic").Skip(1).Any() ||
            payload?.Parent?.Elements(DrawingNamespace + "graphicData").Skip(1).Any() == true ||
            (string?)payload?.Attribute("uri") != PictureNamespace.NamespaceName ||
            payload?.Elements().Take(2).ToArray() is not [var picture] || picture.Name != PictureNamespace + "pic" ||
            picture.Element(PictureNamespace + "blipFill")?.Element(DrawingNamespace + "blip")?.Attribute(RelationshipsNamespace + "embed") is not { Value.Length: > 0 } embed ||
            extent is null || effects is not null && effectExtent is null ||
            pictureInline.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                attribute.Name.Namespace == XNamespace.None && (attribute.Name.LocalName is "distT" or "distB" or "distL" or "distR") &&
                OoxUnits.ReadCoordinateEmus(attribute.Value) != 0))
            return null;

        inline = pictureInline;
        return new DocxFloatingDrawing(
            DistanceTopValue: "0", DistanceBottomValue: "0", DistanceLeftValue: "0", DistanceRightValue: "0",
            SimplePositionValue: "0", RelativeHeightValue: "0", BehindDocumentValue: "0", LockedValue: "0",
            LayoutInCellValue: "1", AllowOverlapValue: "1",
            ExtentCxValue: (string?)extent.Attribute("cx"), ExtentCyValue: (string?)extent.Attribute("cy"),
            HorizontalRelativeFromValue: "page", HorizontalAlignValue: null, HorizontalOffsetValue: ToOffsetEmus(x),
            VerticalRelativeFromValue: "page", VerticalAlignValue: null, VerticalOffsetValue: ToOffsetEmus(y),
            WrapKind: DocxFloatingWrapKind.TopAndBottom, WrapTextValue: null, ImageRelationshipId: embed.Value,
            Image: image with { SourceRunIndex = -1, SourceRunStyle = null }, SourceParagraphIndex: null, SourceBlockIndex: null)
        {
            WrapEffectExtentPoints = effectExtent.GetValueOrDefault(),
            LegacyPictureFrameHorizontalSpacePoints = (ReadFrameTwips(frame, "hSpace") ?? 0) / 20d
        };

        bool SharesFrame(XElement? neighbor)
        {
            if (neighbor is null) return false;
            if (neighbor.Name != WordprocessingNamespace + "p")
                return neighbor.Name != WordprocessingNamespace + "tbl" && neighbor.Name != WordprocessingNamespace + "sectPr";
            XElement? other = neighbor.Element(WordprocessingNamespace + "pPr")?.Element(WordprocessingNamespace + "framePr");
            if (other is null) return false;
            int? otherX = ReadFrameTwips(other, "x");
            int? otherY = ReadFrameTwips(other, "y");
            return (otherX is null || otherX == x) && (otherY is null || otherY == y);
        }

    }

    private static void BindFloatingDrawingBlocks(XElement source, IReadOnlyList<DocxRevisionScopedElement>? tableFragments,
        Dictionary<XElement, int>? floatingBlocks, int blockIndex, CancellationToken cancellationToken)
    {
        if (floatingBlocks is null) return;
        if (tableFragments is null)
        {
            Bind(source);
        }
        else
        {
            foreach (DocxRevisionScopedElement fragment in tableFragments)
            {
                Bind(fragment.Element);
            }
        }

        void Bind(XElement scope)
        {
            foreach (XElement anchor in EnumerateFloatingAnchors(scope, cancellationToken))
            {
                floatingBlocks[anchor] = blockIndex;
            }
        }
    }

    private static DocxParagraphElement? FindMergePredecessor(List<DocxBodyElement> elements, bool mergeDeletedMarks) =>
        mergeDeletedMarks && elements.Count > 0 && elements[^1] is DocxParagraphElement { Paragraph.HasDeletedParagraphMark: true } previous
            ? previous : null;

    private static bool CanUseStyleSeparatorBoundary(XElement? properties, DocxRevisionInfo? revision,
        IReadOnlyList<XElement>? leadingCommentBoundaries) =>
        revision is null && properties?.Element(WordprocessingNamespace + "sectPr") is null &&
        leadingCommentBoundaries is not { Count: > 0 };

    private static int AppendFlowParagraph(List<DocxBodyElement> elements, DocxParagraph paragraph,
        bool mergeDeletedMarks, List<DocxComplexFieldState> flowFields, CancellationToken cancellationToken,
        DocxCommentProjection? comments = null, bool allowStyleSeparator = false)
    {
        var previous = FindMergePredecessor(elements, mergeDeletedMarks);
        if (previous is null && allowStyleSeparator && elements.LastOrDefault() is DocxParagraphElement separator &&
            CanJoinAcrossStyleSeparator(separator.Paragraph, paragraph))
            previous = separator;
        if (previous is not null)
        {
            elements[^1] = DocxBodyElementFactory.CreateParagraph(
                MergeParagraphsAcrossMark(previous.Paragraph, paragraph, flowFields, cancellationToken));
        }
        else
        {
            elements.Add(DocxBodyElementFactory.CreateParagraph(paragraph));
        }
        comments?.TrackParagraph(paragraph, cancellationToken);
        return elements.Count - 1;
    }

    private static bool CanComposeBodyParagraphMark(XElement source, XElement? properties, DocxParagraph paragraph, CancellationToken token)
    {
        if (DocxSourceXml.FindStoredSourceOwner(source, token)?.Name != WordprocessingNamespace + "body" ||
            properties?.Element(WordprocessingNamespace + "sectPr") is not null ||
            properties?.Element(WordprocessingNamespace + "framePr") is not null ||
            properties?.Element(WordprocessingNamespace + "pBdr") is not null ||
            paragraph is not { PageBreakBefore: false, HasStyleSeparator: false, HasDeletedParagraphMark: false,
                ParagraphMarkRun: null, Revisions.Count: 0, NonRenderingRunOwners.Count: 0, BookmarkAnchors.Count: 0,
                CommentRanges.Count: 0, RevisionRanges.Count: 0, Shading: null,
                KeepRules: { KeepNext: not true, KeepLines: not true } } ||
            paragraph.Spacing.ContextualSpacing == true || !DocxLayoutEngine.HasDistanceBasedParagraphSpacing(paragraph))
            return false;
        return HasOnlyParagraphText(source, token, allowTabs: false);
    }

    private static DocxParagraph ComposeBodyParagraphAcrossHiddenMarks(List<DocxBodyElement> elements, int start,
        DocxParagraph terminal, List<DocxComplexFieldState> flowFields, CancellationToken token)
    {
        // Numbering was advanced when each source paragraph was read. Empty
        // hidden paragraphs own no paint. At most one hidden paragraph with
        // text can supply the composed line's leading properties.
        DocxParagraph? owner = null;
        for (int index = start; index < elements.Count; index++)
        {
            token.ThrowIfCancellationRequested();
            var paragraph = ((DocxParagraphElement)elements[index]).Paragraph;
            // The reader can supply a nominal empty run for the pilcrow.
            if (paragraph.Runs is [] or [{ SourceRunIndex: -1, Text.Length: 0 }]) continue;
            if (owner is not null) return terminal;
            owner = paragraph;
        }
        var result = owner is not null ? MergeParagraphsAcrossMark(owner, terminal, flowFields, token) : terminal;
        elements.RemoveRange(start, elements.Count - start);
        return result;
    }

    private static bool CanJoinAcrossStyleSeparator(DocxParagraph first, DocxParagraph second)
    {
        // Join one separator to a paragraph with a visible terminal mark.
        // A chain would repeatedly copy the already merged inline content.
        if (!first.HasStyleSeparator || second.HasStyleSeparator || first.PageBreakBefore || second.PageBreakBefore ||
            first.ListLabel is not null || second.ListLabel is not null ||
            first.Revisions.Count != 0 || second.Revisions.Count != 0 ||
            first.DirectIndent != second.DirectIndent ||
            first.ContextualSpacingDefaultStyleId != second.ContextualSpacingDefaultStyleId ||
            first.ParagraphMarkFontSize != second.ParagraphMarkFontSize)
            return false;

        // Differently styled headings also use separators. Their paragraph
        // layout ownership needs separate evidence before they can share a line.
        var firstProperties = first.EffectiveProperties;
        var secondProperties = second.EffectiveProperties;
        return firstProperties.TabStops.SequenceEqual(secondProperties.TabStops) &&
            (firstProperties with { TabStops = secondProperties.TabStops }) == secondProperties;
    }

    private static DocxParagraph MergeParagraphsAcrossMark(DocxParagraph first, DocxParagraph second,
        List<DocxComplexFieldState> flowFields, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        int sourceRunOffset = MaxSourceRunIndex(first) + 1;
        int textRunOffset = first.Runs.Count;
        int textOffset = first.Runs.Sum(run => run.Text.Length);
        var runs = new Dictionary<DocxTextRun, DocxTextRun>(ReferenceEqualityComparer.Instance);
        var images = new Dictionary<DocxInlineImage, DocxInlineImage>(ReferenceEqualityComparer.Instance);
        var equations = new Dictionary<DocxEquation, DocxEquation>(ReferenceEqualityComparer.Instance);
        var boxes = new Dictionary<DocxInlineTextBox, DocxInlineTextBox>(ReferenceEqualityComparer.Instance);

        // Rebind every reference to the same shifted source object. Lists,
        // measured items and generated note references must not diverge.
        DocxTextRun ShiftRun(DocxTextRun source)
        {
            token.ThrowIfCancellationRequested();
            if (!runs.TryGetValue(source, out var shifted))
                runs.Add(source, shifted = source with { SourceRunIndex = ShiftSourceRunIndex(source.SourceRunIndex, sourceRunOffset) });
            return shifted;
        }
        DocxInlineImage ShiftImage(DocxInlineImage source)
        {
            token.ThrowIfCancellationRequested();
            if (!images.TryGetValue(source, out var shifted))
                images.Add(source, shifted = source with {
                    SourceRunIndex = ShiftSourceRunIndex(source.SourceRunIndex, sourceRunOffset),
                    SourceRunStyle = source.SourceRunStyle is { } style ? ShiftRun(style) : null });
            return shifted;
        }
        DocxEquation ShiftEquation(DocxEquation source)
        {
            token.ThrowIfCancellationRequested();
            if (!equations.TryGetValue(source, out var shifted))
                equations.Add(source, shifted = source with {
                    SourceRunIndex = ShiftSourceRunIndex(source.SourceRunIndex, sourceRunOffset),
                    TextRunIndex = source.TextRunIndex + textRunOffset });
            return shifted;
        }
        DocxInlineTextBox ShiftBox(DocxInlineTextBox source)
        {
            token.ThrowIfCancellationRequested();
            if (!boxes.TryGetValue(source, out var shifted))
                boxes.Add(source, shifted = source with { SourceRunIndex = ShiftSourceRunIndex(source.SourceRunIndex, sourceRunOffset) });
            return shifted;
        }
        DocxInlineItem ShiftItem(DocxInlineItem source) => source switch {
            DocxInlineText text => text with { Run = ShiftRun(text.Run) },
            DocxInlineTab tab => tab with { Run = ShiftRun(tab.Run) },
            DocxInlineBreak lineBreak => lineBreak with { Run = ShiftRun(lineBreak.Run) },
            DocxInlinePicture picture => picture with { Image = ShiftImage(picture.Image) },
            DocxInlineEquation math => math with { Equation = ShiftEquation(math.Equation) },
            DocxInlineBox box => box with { Box = ShiftBox(box.Box) },
            _ => source
        };
        var firstItems = first.InlineContent;
        var secondItems = second.InlineContent;
        // Plain prefixes/suffixes need no permanent source view until an object
        // or measured annotation requires one. Never reconstruct missing math.
        if (firstItems is not null || secondItems is not null)
        {
            if (firstItems is null && first.Equations.Count == 0)
                firstItems = DocxInlineContent.FromPrefix(first.Runs, first.Images, token, first.InlineTextBoxes);
            if (secondItems is null && second.Equations.Count == 0)
                secondItems = DocxInlineContent.FromPrefix(second.Runs, second.Images, token, second.InlineTextBoxes);
        }
        bool hasItems = firstItems is not null && secondItems is not null;
        int itemOffset = firstItems?.Count ?? 0;
        DocxBookmarkAnchor BindTerminalBookmark(DocxParagraph paragraph, DocxBookmarkAnchor anchor, int? itemCount) =>
            anchor.InlineItemIndex is null && itemCount is not null && anchor.TextRunIndex == paragraph.Runs.Count &&
                paragraph.Equations.Count == 0 && paragraph.Images.Count == 0 && paragraph.InlineTextBoxes.Count == 0
                ? anchor with { InlineItemIndex = itemCount } : anchor;
        var fieldReferences = first.FieldReferences
            .Concat(second.FieldReferences.Select(field => ShiftFieldReference(field, sourceRunOffset, textRunOffset))).ToArray();
        // A matching end in a later paragraph must update the published
        // reference in the merged paragraph, including its shifted run span.
        foreach (var field in flowFields)
        {
            token.ThrowIfCancellationRequested();
            if (field.PublishedReference is not { } owner) continue;
            if (ReferenceEquals(owner.References, first.FieldReferences))
                field.PublishedReference = (fieldReferences, owner.Index);
            else if (ReferenceEquals(owner.References, second.FieldReferences))
                field.PublishedReference = (fieldReferences, first.FieldReferences.Count + owner.Index);
        }
        return first with
        {
            Runs = first.Runs.Concat(second.Runs.Select(ShiftRun)).ToArray(),
            Images = first.Images.Concat(second.Images.Select(ShiftImage)).ToArray(),
            Equations = first.Equations.Concat(second.Equations.Select(ShiftEquation)).ToArray(),
            InlineTextBoxes = first.InlineTextBoxes.Concat(second.InlineTextBoxes.Select(ShiftBox)).ToArray(),
            DrawingOwners = first.DrawingOwners.Count == 0 ? second.DrawingOwners :
                second.DrawingOwners.Count == 0 ? first.DrawingOwners : [.. first.DrawingOwners, .. second.DrawingOwners],
            DrawingTextPositions = second.DrawingTextPositions.Count == 0 ? first.DrawingTextPositions :
                [.. first.DrawingTextPositions, .. second.DrawingTextPositions.Select(position =>
                    position with
                    {
                        RunIndex = ShiftSourceRunIndex(position.RunIndex, sourceRunOffset), IsParagraphStart = false,
                        InlineItemIndex = hasItems ? ShiftSourceRunIndex(position.InlineItemIndex, itemOffset) : null
                    })],
            HiddenDrawingEquationSourceCount = first.HiddenDrawingEquationSourceCount + second.HiddenDrawingEquationSourceCount,
            HasClearTextWrappingBreak = first.HasClearTextWrappingBreak || second.HasClearTextWrappingBreak,
            HasParagraphBorders = first.HasParagraphBorders || second.HasParagraphBorders,
            BottomBorder = null,
            InlineContent = hasItems ? firstItems!.Concat(secondItems!.Select(ShiftItem)).ToArray() : null,
            SpacingAfterPoints = second.SpacingAfterPoints,
            InlineReferences = first.InlineReferences.Concat(second.InlineReferences.Select(reference => reference with {
                SourceRunIndex = ShiftSourceRunIndex(reference.SourceRunIndex, sourceRunOffset),
                DisplayRun = reference.DisplayRun is { } run ? ShiftRun(run) : null })).ToArray(),
            CommentRanges = first.CommentRanges.Concat(second.CommentRanges.Select(range => ShiftCommentRange(range, sourceRunOffset, itemOffset))).ToArray(),
            RevisionRanges = first.RevisionRanges.Concat(second.RevisionRanges.Select(range => ShiftRevisionRange(range, sourceRunOffset, textOffset))).ToArray(),
            FieldReferences = fieldReferences,
            Hyperlinks = first.Hyperlinks.Concat(second.Hyperlinks.Select(link => ShiftHyperlink(link, sourceRunOffset, textRunOffset, itemOffset))).ToArray(),
            BookmarkAnchors = first.BookmarkAnchors.Select(anchor => BindTerminalBookmark(first, anchor, hasItems ? itemOffset : null))
                .Concat(second.BookmarkAnchors.Select(anchor => ShiftBookmarkAnchor(
                    BindTerminalBookmark(second, anchor, hasItems ? secondItems!.Count : null), sourceRunOffset, textRunOffset, itemOffset))).ToArray(),
            Revisions = first.Revisions.Concat(second.Revisions).ToArray(),
            NonRenderingRunOwners = first.NonRenderingRunOwners.Concat(second.NonRenderingRunOwners.Select(owner =>
                owner with { SourceRunIndex = ShiftSourceRunIndex(owner.SourceRunIndex, sourceRunOffset) })).ToArray(),
            ConsumedParagraphMarks = first.ConsumedParagraphMarks
                .Concat(first.HasDeletedParagraphMark && first.ParagraphMarkRun is { } mark ? [mark] : [])
                .Concat(second.ConsumedParagraphMarks).ToArray(),
            ParagraphMarkRun = second.ParagraphMarkRun,
            HasDeletedParagraphMark = second.HasDeletedParagraphMark,
            HasHiddenParagraphMark = second.HasHiddenParagraphMark,
            HasStyleSeparator = second.HasStyleSeparator,
            DeletedText = first.DeletedText + second.DeletedText
        };

        int MaxSourceRunIndex(DocxParagraph paragraph)
        {
            token.ThrowIfCancellationRequested();
            return paragraph.Runs.Select(run => run.SourceRunIndex)
                .Concat(paragraph.Images.Select(image => image.SourceRunIndex))
                .Concat(paragraph.Equations.Select(equation => equation.SourceRunIndex))
                .Concat(paragraph.InlineTextBoxes.Select(box => box.SourceRunIndex))
                .Concat(paragraph.DrawingTextPositions.Select(position => position.RunIndex))
                .Concat(paragraph.NonRenderingRunOwners.Select(owner => owner.SourceRunIndex))
                .Concat(paragraph.InlineReferences.Select(reference => reference.SourceRunIndex))
                .Concat(paragraph.CommentRanges.SelectMany(range => new[] { range.StartSourceRunIndex, range.EndSourceRunIndex, range.ReferenceSourceRunIndex }).OfType<int>())
                .Concat(paragraph.RevisionRanges.SelectMany(range => new[] { range.StartSourceRunIndex, range.EndSourceRunIndex }).OfType<int>())
                .Concat(paragraph.FieldReferences.Select(field => field.SourceRunIndex))
                .Concat(paragraph.Hyperlinks.Select(link => link.SourceRunStartIndex))
                .Concat(paragraph.BookmarkAnchors.Select(anchor => anchor.SourceRunIndex))
                .Where(index => index >= 0).DefaultIfEmpty(-1).Max();
        }
    }


    private static int ShiftSourceRunIndex(int sourceRunIndex, int offset)
    {
        return sourceRunIndex < 0 ? sourceRunIndex : sourceRunIndex + offset;
    }

    private static int? ShiftSourceRunIndex(int? sourceRunIndex, int offset)
    {
        return sourceRunIndex is null || sourceRunIndex < 0 ? sourceRunIndex : sourceRunIndex + offset;
    }

    private static int? ShiftTextOffset(int? textOffset, int offset)
    {
        return textOffset is null ? null : textOffset + offset;
    }

    private static DocxCommentRange ShiftCommentRange(DocxCommentRange range, int sourceRunOffset, int itemOffset)
    {
        // Text offsets belong to their source run and survive renumbering.
        return range with
        {
            StartSourceRunIndex = ShiftSourceRunIndex(range.StartSourceRunIndex, sourceRunOffset),
            EndSourceRunIndex = ShiftSourceRunIndex(range.EndSourceRunIndex, sourceRunOffset),
            ReferenceSourceRunIndex = ShiftSourceRunIndex(range.ReferenceSourceRunIndex, sourceRunOffset),
            StartInlineItemIndex = ShiftSourceRunIndex(range.StartInlineItemIndex, itemOffset),
            EndInlineItemIndex = ShiftSourceRunIndex(range.EndInlineItemIndex, itemOffset)
        };
    }

    private static DocxRevisionRange ShiftRevisionRange(DocxRevisionRange range, int sourceRunOffset, int textOffset)
    {
        return range with
        {
            StartSourceRunIndex = ShiftSourceRunIndex(range.StartSourceRunIndex, sourceRunOffset),
            StartTextOffset = ShiftTextOffset(range.StartTextOffset, textOffset),
            EndSourceRunIndex = ShiftSourceRunIndex(range.EndSourceRunIndex, sourceRunOffset),
            EndTextOffset = ShiftTextOffset(range.EndTextOffset, textOffset)
        };
    }

    private static DocxFieldReference ShiftFieldReference(DocxFieldReference field, int sourceRunOffset, int textRunOffset)
    {
        return field with
        {
            SourceRunIndex = ShiftSourceRunIndex(field.SourceRunIndex, sourceRunOffset),
            TextRunIndex = field.TextRunIndex + textRunOffset
        };
    }

    private static DocxHyperlinkSpan ShiftHyperlink(DocxHyperlinkSpan hyperlink, int sourceRunOffset, int textRunOffset, int itemOffset)
    {
        return hyperlink with
        {
            SourceRunStartIndex = ShiftSourceRunIndex(hyperlink.SourceRunStartIndex, sourceRunOffset),
            TextRunStartIndex = hyperlink.TextRunStartIndex + textRunOffset,
            StartInlineItemIndex = ShiftSourceRunIndex(hyperlink.StartInlineItemIndex, itemOffset),
            EndInlineItemIndex = ShiftSourceRunIndex(hyperlink.EndInlineItemIndex, itemOffset)
        };
    }

    private static DocxBookmarkAnchor ShiftBookmarkAnchor(DocxBookmarkAnchor anchor, int sourceRunOffset, int textRunOffset, int itemOffset)
    {
        return anchor with
        {
            SourceRunIndex = ShiftSourceRunIndex(anchor.SourceRunIndex, sourceRunOffset),
            TextRunIndex = anchor.TextRunIndex + textRunOffset,
            InlineItemIndex = ShiftSourceRunIndex(anchor.InlineItemIndex, itemOffset)
        };
    }

    private static DocxParagraph AdjustBreakParagraphFragment(DocxParagraph paragraph, ParagraphBreakPart part,
        DocxNumberingIndent? sourceListIndent = null)
    {
        DocxParagraphIndent indent = paragraph.Indent;
        if (part.StartsAfterBreak && paragraph.ListLabel is null)
        {
            // A source paragraph keeps its continuation insets across a page or
            // column. Suppressing the repeated label must not discard its level's
            // indentation, or apply the paragraph's first-line offset again.
            sourceListIndent ??= paragraph.ListLabel?.Indent;
            var left = paragraph.ResolveLeftIndent(sourceListIndent);
            var right = paragraph.ResolveRightIndent(sourceListIndent);
            indent = indent with
            {
                LeftPoints = left.Points,
                LeftValue = left.Value,
                CharacterLeftPoints = null,
                RightPoints = right.Points,
                RightValue = right.Value,
                FirstLinePoints = null, FirstLineValue = null,
                HangingPoints = null, HangingValue = null
            };
        }
        return paragraph with
        {
            SpacingBeforePoints = part.StartsAfterBreak ? 0d : paragraph.SpacingBeforePoints,
            SpacingAfterPoints = part.EndsBeforeBreak ? 0d : paragraph.SpacingAfterPoints,
            Indent = indent
        };
    }

    private static void MoveListMarkerAfterLeadingPageBreak(IReadOnlyList<ParagraphBreakPart> parts,
        DocxParagraph?[] paragraphs, CancellationToken cancellationToken)
    {
        if (parts is not [{ Paragraph: { } marker }, { BreakValue: { } leadingBreak }, ..] ||
            !leadingBreak.Equals("page", StringComparison.OrdinalIgnoreCase) ||
            marker.Elements().Any(child => child.Name != WordprocessingNamespace + "pPr") ||
            paragraphs[0] is not { ListLabel: { } label, BookmarkAnchors.Count: 0, CommentRanges.Count: 0, SplitComments: null } owner)
        {
            return;
        }

        // A leading physical break takes the label to the first content line.
        // Keep the marker row for a paragraph that consists of breaks alone.
        for (int i = 2; i < parts.Count; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (parts[i].BreakValue is { } value && !value.Equals("page", StringComparison.OrdinalIgnoreCase))
                return;
            if (paragraphs[i] is not { } target ||
                target.Images.Count == 0 && target.InlineTextBoxes.Count == 0 && target.Equations.Count == 0 &&
                target.DrawingOwners.Count == 0 && target.InlineReferences.Count == 0 &&
                !target.Runs.Any(run => !run.EffectiveProperties.Hidden && !string.IsNullOrWhiteSpace(run.Text)))
                continue;

            paragraphs[i] = target with { ListLabel = label, SuppressHangingIndentTab = owner.SuppressHangingIndentTab };
            paragraphs[0] = null;
            return;
        }
    }

    private static IReadOnlyList<ParagraphBreakPart> SplitParagraphAtRunBreaks(XElement paragraph, OoxPdfDocxMarkupMode markupMode,
        Func<XElement, bool> isBreak, Func<XElement, bool> isHiddenBreak, DocxStyleSet styles,
        DocxTableCellStyle? tableStyle, CancellationToken cancellationToken, bool retainEmptyColumnTail = false, bool retainFirstLine = false,
        IReadOnlyList<XElement>? leadingCommentBoundaries = null)
    {
        var parts = new List<ParagraphBreakPart>();
        var currentChildren = new List<XElement>();
        var authoredStory = DocxSourceXml.FindStoryRoot(paragraph) is { } story ? new DocxSourceXml.StoryOrigin(story) : null;
        var fieldProjections = paragraph.Descendants(WordprocessingNamespace + "fldChar").Any() &&
            DocxSourceXml.FindFieldFlowOwner(paragraph) is { } owner
            ? ReadComplexFieldFlow(owner, markupMode, cancellationToken).Projections : null;
        XElement? paragraphProperties = paragraph.Element(WordprocessingNamespace + "pPr");
        bool startsAfterBreak = false;
        bool hasParagraphPart = false;

        bool HasRetainedNoteReference(IEnumerable<XElement> children)
        {
            foreach (var scope in EnumerateRevisionScopedChildren(children, markupMode, cancellationToken,
                [WordprocessingNamespace + "r"], inlineContent: true, includeNestedFieldResults: true))
            {
                if (scope.Element.Elements().Any(IsCachedFieldNoteReference) &&
                    !IsHiddenRun(scope.Element, paragraphProperties, styles, tableStyle))
                    return true;
            }

            return false;
        }

        void AddParagraphPart(bool endsBeforeBreak)
        {
            // Word retains the paragraph mark after a trailing body column break.
            // Its style, pitch and after-spacing belong to the continuation frame.
            bool emptyColumnTail = retainEmptyColumnTail && !endsBeforeBreak && startsAfterBreak &&
                string.Equals(parts.LastOrDefault()?.BreakValue, "column", StringComparison.OrdinalIgnoreCase);
            bool firstMarkerLine = retainFirstLine && endsBeforeBreak && parts.Count == 0;
            if (currentChildren.Count == 0 && !emptyColumnTail && !firstMarkerLine)
            {
                return;
            }

            var splitParagraph = new XElement(WordprocessingNamespace + "p");
            if (authoredStory is not null) splitParagraph.AddAnnotation(authoredStory);
            if (paragraphProperties is not null)
            {
                splitParagraph.Add(new XElement(paragraphProperties));
            }

            // These children are detached copies. Attaching them retains source annotations.
            splitParagraph.Add(currentChildren);
            parts.Add(new ParagraphBreakPart(splitParagraph, null, startsAfterBreak, endsBeforeBreak, !hasParagraphPart));
            hasParagraphPart = true;
            currentChildren.Clear();
            startsAfterBreak = false;
        }

        IEnumerable<XElement> children = EnumerateBreakSplitChildren(paragraph, isHiddenBreak, markupMode);
        if (leadingCommentBoundaries is not null)
            children = leadingCommentBoundaries.Concat(children);
        foreach (XElement child in children)
        {
            if (child.Name == WordprocessingNamespace + "pPr")
            {
                continue;
            }

            if (IsVisibleRunContainer(child, markupMode) && HasVisibleRunBreak(child, isBreak, markupMode))
            {
                SplitRunBreakContainer(child, currentChildren, AddParagraphPart, parts, ref startsAfterBreak,
                    markupMode, isBreak, isHiddenBreak, HasRetainedNoteReference, fieldProjections);
                continue;
            }

            if (child.Name != WordprocessingNamespace + "r")
            {
                currentChildren.Add(CopyFieldAwareFragment(child, fieldProjections));
                continue;
            }

            SplitRunAtBreaks(child, currentChildren, AddParagraphPart, parts, ref startsAfterBreak, isBreak, isHiddenBreak, fieldProjections);
        }

        AddParagraphPart(endsBeforeBreak: false);
        AttachNonprintingMetadataToContinuation(parts, retainFirstLine, isHiddenBreak, markupMode);
        return parts;
    }

    private static void AttachNonprintingMetadataToContinuation(List<ParagraphBreakPart> parts, bool retainFirstLine,
        Func<XElement, bool> isHiddenBreak, OoxPdfDocxMarkupMode markupMode)
    {
        int continuationIndex = -1;
        bool removedFragment = false;
        for (int i = parts.Count - 1; i >= 0; i--)
        {
            ParagraphBreakPart part = parts[i];
            if (part.Paragraph is not { } paragraph) continue;
            var children = DocxSourceXml.StoredChildren(paragraph)
                .Where(child => child.Name != WordprocessingNamespace + "pPr");
            if (!children.Any()) continue;
            if (!ContainsOnlyNonprintingBreakMetadata(children, isHiddenBreak, markupMode))
            {
                continuationIndex = i;
                continue;
            }

            // Closed ranges and empty inline containers can keep their metadata on this
            // paragraph's next fragment. Numbered first lines keep their frame.
            if (!part.EndsBeforeBreak || continuationIndex < 0 || retainFirstLine && part.IsFirstFragment)
                continue;

            ParagraphBreakPart continuation = parts[continuationIndex];
            XElement target = continuation.Paragraph!;
            if (target.Element(WordprocessingNamespace + "pPr") is { } properties)
                properties.AddAfterSelf(children);
            else
                target.AddFirst(children);
            if (part.IsFirstFragment)
                parts[continuationIndex] = continuation with { IsFirstFragment = true };
            parts[i] = part with { Paragraph = null };
            removedFragment = true;
        }

        if (removedFragment)
            parts.RemoveAll(part => part.Paragraph is null && part.BreakValue is null);
    }

    private static bool ContainsOnlyNonprintingBreakMetadata(IEnumerable<XElement> children,
        Func<XElement, bool> isHiddenBreak, OoxPdfDocxMarkupMode markupMode)
    {
        HashSet<(DocxRevisionKind Kind, string Id)>? open = null;
        bool hasEmptyContainer = false;
        return Visit(children) && (open is { Count: 0 } || open is null && hasEmptyContainer);

        bool Visit(IEnumerable<XElement> content)
        {
            foreach (XElement child in content)
            {
                if (DocxSourceXml.IsInlineContentContainer(child))
                {
                    if (!Visit(DocxSourceXml.StoredChildren(child, inlineSdtBoundaries: true))) return false;
                    continue;
                }

                if (DocxSourceXml.IsNonPrintingMarker(child)) continue;
                if ((child.Name == WordprocessingNamespace + "fldSimple" || child.Name == WordprocessingNamespace + "hyperlink") &&
                    !HasBreakSplitPayload(child, isHiddenBreak, markupMode, keepEmptyFields: false))
                {
                    hasEmptyContainer = true;
                    continue;
                }
                if (!TrackNonPrintingMoveRangeBoundary(child, ref open))
                    return false;
            }

            return true;
        }
    }

    private static bool TrackNonPrintingMoveRangeBoundary(XElement child, ref HashSet<(DocxRevisionKind Kind, string Id)>? open)
    {
        if (!DocxSourceXml.TryResolveRevisionRangeMarker(child, out DocxRevisionKind? kind, out bool isStart) ||
            !DocxSourceXml.IsNonPrintingRevisionRangeBoundary(child))
            return false;

        var marker = (kind.Value, OoxXml.NormalizeDecimalId(child.Attribute(WordprocessingNamespace + "id")!.Value)!);
        open ??= [];
        return isStart ? open.Add(marker) : open.Remove(marker);
    }

    private static void SplitRunBreakContainer(
        XElement sourceContainer,
        List<XElement> ownerChildren,
        Action<bool> flushOwnerAndParagraph,
        List<ParagraphBreakPart> parts,
        ref bool startsAfterBreak,
        OoxPdfDocxMarkupMode markupMode, Func<XElement, bool> isBreak, Func<XElement, bool> isHiddenBreak,
        Func<IEnumerable<XElement>, bool> hasRetainedNoteReference,
        IReadOnlyDictionary<XElement, ComplexFieldProjection>? fieldProjections)
    {
        var containerChildren = new List<XElement>();
        XElement? computedField = HasSimpleFieldPlaceholder(sourceContainer) ? sourceContainer : null;
        bool ownsCounter = computedField is not null;

        void AddContainerPart()
        {
            if (!ownsCounter && (containerChildren.Count == 0 ||
                computedField is not null && !containerChildren.Any(child => child.DescendantsAndSelf().Any(IsCachedFieldDrawing)) &&
                !hasRetainedNoteReference(containerChildren)))
            {
                containerChildren.Clear();
                return;
            }

            var fragment = new XElement(sourceContainer.Name, sourceContainer.Attributes());
            fragment.Add(containerChildren);
            if (computedField is not null)
            {
                // Continuations retain cached drawings and live note references. The first
                // frame owns the instruction, even when the cache starts with a break.
                fragment.AddAnnotation(new ComputedSimpleFieldFragment(computedField, ownsCounter));
                ownsCounter = false;
            }
            ownerChildren.Add(fragment);
            containerChildren.Clear();
        }

        void FlushThisContainerAndParagraph(bool endsBeforeBreak)
        {
            AddContainerPart();
            flushOwnerAndParagraph(endsBeforeBreak);
        }

        foreach (XElement containerChild in EnumerateBreakSplitChildren(sourceContainer, isHiddenBreak, markupMode))
        {
            if (containerChild.Name != WordprocessingNamespace + "r")
            {
                if (IsVisibleRunContainer(containerChild, markupMode) && HasVisibleRunBreak(containerChild, isBreak, markupMode))
                {
                    SplitRunBreakContainer(containerChild, containerChildren, FlushThisContainerAndParagraph, parts, ref startsAfterBreak,
                        markupMode, isBreak, isHiddenBreak, hasRetainedNoteReference, fieldProjections);
                }
                else
                {
                    containerChildren.Add(CopyFieldAwareFragment(containerChild, fieldProjections));
                }

                continue;
            }

            SplitRunAtBreaks(containerChild, containerChildren, FlushThisContainerAndParagraph, parts, ref startsAfterBreak,
                isBreak, isHiddenBreak, fieldProjections);
        }

        AddContainerPart();
    }

    private static IEnumerable<XElement> EnumerateBreakSplitChildren(XElement owner, Func<XElement, bool> isHiddenBreak,
        OoxPdfDocxMarkupMode markupMode) =>
        DocxSourceXml.StoredChildren(owner, inlineSdtBoundaries: true)
            .Where(child => HasBreakSplitPayload(child, isHiddenBreak, markupMode));

    // Revisions need stored payload too, but their authored runs can own revision
    // state without visible text. Preserve fields during splitting so their
    // metadata can be assigned to a fragment after break positions are known.
    private static bool HasBreakSplitPayload(XElement child, Func<XElement, bool> isHiddenBreak,
        OoxPdfDocxMarkupMode markupMode, bool preserveRevisionRuns = false, bool keepEmptyFields = true)
    {
        if (child.Name == WordprocessingNamespace + "r")
        {
            return preserveRevisionRuns || EnumerateBreakSplitRunChildren(child, isHiddenBreak).Any();
        }

        bool isRevision = DocxSourceXml.IsRevisionContainer(child);
        // Original excludes unselected insertions and moves even from measurement.
        // Other modes can need excluded deletions for math and table sizing.
        if (isRevision && markupMode == OoxPdfDocxMarkupMode.Original && !IsIncludedRevisionContainer(child, markupMode))
            return false;

        bool isStoredField = !keepEmptyFields && child.Name == WordprocessingNamespace + "fldSimple";
        bool isHyperlink = child.Name == WordprocessingNamespace + "hyperlink";
        if (!keepEmptyFields && (isStoredField || isHyperlink) &&
            (HasSimpleFieldPlaceholder(child) || child.Nodes().OfType<XText>().Any(text => !string.IsNullOrWhiteSpace(text.Value))))
            return true;

        if (isRevision || isStoredField || isHyperlink || DocxSourceXml.IsInlineContentContainer(child))
        {
            return DocxSourceXml.StoredChildren(child, inlineSdtBoundaries: true)
                .Any(nested => HasBreakSplitPayload(nested, isHiddenBreak, markupMode, preserveRevisionRuns || isRevision, keepEmptyFields));
        }

        return !DocxSourceXml.IsNonPrintingMarker(child);
    }

    private static void SplitRunAtBreaks(XElement run, List<XElement> ownerChildren,
        Action<bool> flushOwnerAndParagraph, List<ParagraphBreakPart> parts, ref bool startsAfterBreak,
        Func<XElement, bool> isBreak, Func<XElement, bool> isHiddenBreak, IReadOnlyDictionary<XElement, ComplexFieldProjection>? fieldProjections)
    {
        XElement? properties = run.Element(WordprocessingNamespace + "rPr");
        var content = new List<XElement>();

        void AddRunPart()
        {
            if (content.Count != 0)
            {
                // Adding attached children clones them, keeping the source run intact.
                ownerChildren.Add(new XElement(run.Name, properties, fieldProjections is { Count: > 0 }
                    ? content.Select(child => CopyFieldAwareFragment(child, fieldProjections)) : content));
                content.Clear();
            }
        }

        foreach (XElement child in EnumerateBreakSplitRunChildren(run, isHiddenBreak))
        {
            if (child.Name != WordprocessingNamespace + "br" || !isBreak(child))
            {
                content.Add(child);
                continue;
            }

            AddRunPart();
            flushOwnerAndParagraph(true);
            parts.Add(new ParagraphBreakPart(null, (string?)child.Attribute(WordprocessingNamespace + "type"), false, false));
            startsAfterBreak = true;
        }
        AddRunPart();
    }

    // Cached positions, hidden hard breaks and empty literal text contribute no fragment payload.
    private static IEnumerable<XElement> EnumerateBreakSplitRunChildren(XElement run, Func<XElement, bool> isHiddenBreak) =>
        run.Elements().Where(child => child.Name != WordprocessingNamespace + "rPr" &&
            !(child.Name == WordprocessingNamespace + "t" && !child.HasElements && child.Value.Length == 0) &&
            !DocxSourceXml.IsLastRenderedPageBreakHint(child) && !isHiddenBreak(child));

    private static bool IsHiddenHardRunBreak(XElement source, DocxStyleSet styles, DocxTableCellStyle? tableStyle)
    {
        if (source.Name != WordprocessingNamespace + "br" || !IsPageOrColumnBreak(source))
        {
            return false;
        }

        // Structural admission uses the same resolved visibility as literal run
        // layout, including inherited styles and explicit visible overrides.
        XElement run = source.Parent!;
        XElement? properties = run.Ancestors(WordprocessingNamespace + "p").FirstOrDefault()?
            .Element(WordprocessingNamespace + "pPr");
        return IsHiddenRun(run, properties, styles, tableStyle);
    }

    private static bool IsHiddenRun(XElement run, XElement? paragraphProperties, DocxStyleSet styles,
        DocxTableCellStyle? tableStyle) =>
        ResolveRunProperties(run.Element(WordprocessingNamespace + "rPr"),
            ReadEffectiveParagraphStyleId(paragraphProperties, styles), ReadCharacterStyleId(run), styles, tableStyle?.Run,
            out _).Hidden == true;

    private static bool IsRunBreakOnlyParagraph(XElement paragraph, Func<XElement, bool> isBreak, Func<XElement, bool> isHiddenBreak,
        OoxPdfDocxMarkupMode markupMode, bool keepsBreakParagraph = false)
    {
        bool hasBreak = paragraph
            .Elements()
            .Any(element => HasVisibleRunBreak(element, isBreak, markupMode));
        if (!hasBreak)
        {
            return false;
        }

        HashSet<(DocxRevisionKind Kind, string Id)>? openMoveRanges = null;
        foreach (XElement child in paragraph.Elements())
        {
            if (child.Name != WordprocessingNamespace + "pPr" &&
                !IsBreakOnlyInlineElement(child, isBreak, isHiddenBreak, markupMode, keepsBreakParagraph, ref openMoveRanges))
                return false;
        }
        return openMoveRanges is not { Count: > 0 };
    }

    private static bool HasVisibleRunBreak(XElement element, Func<XElement, bool> isBreak, OoxPdfDocxMarkupMode markupMode)
        => EnumerateVisibleRunBreaks(element, isBreak, markupMode).Any();

    private static IEnumerable<XElement> EnumerateVisibleRunBreaks(XElement element, Func<XElement, bool> isBreak, OoxPdfDocxMarkupMode markupMode)
    {
        if (element.Name == WordprocessingNamespace + "r")
        {
            return element.Elements(WordprocessingNamespace + "br").Where(isBreak);
        }

        return IsVisibleRunContainer(element, markupMode)
            ? DocxSourceXml.StoredChildren(element).SelectMany(child => EnumerateVisibleRunBreaks(child, isBreak, markupMode))
            : [];
    }

    private static bool IsBreakOnlyInlineElement(XElement element, Func<XElement, bool> isBreak, Func<XElement, bool> isHiddenBreak,
        OoxPdfDocxMarkupMode markupMode, bool keepsBreakParagraph, ref HashSet<(DocxRevisionKind Kind, string Id)>? openMoveRanges)
    {
        if (element.Name == WordprocessingNamespace + "r")
        {
            foreach (XElement child in EnumerateBreakSplitRunChildren(element, isHiddenBreak))
            {
                // A range crossing a visible break keeps its original fragments.
                if (child.Name != WordprocessingNamespace + "br" || !isBreak(child) || openMoveRanges is { Count: > 0 })
                    return false;
            }
            return true;
        }

        if (!HasBreakSplitPayload(element, isHiddenBreak, markupMode) ||
            element.Name == WordprocessingNamespace + "bookmarkStart" ||
            element.Name == WordprocessingNamespace + "bookmarkEnd" ||
            element.Name == WordprocessingNamespace + "commentRangeStart" ||
            element.Name == WordprocessingNamespace + "commentRangeEnd")
        {
            return true;
        }

        // Body breaks own a source paragraph. Cell spill breaks do not.
        if (keepsBreakParagraph && IsRevisionMarkerElement(element))
            return TrackNonPrintingMoveRangeBoundary(element, ref openMoveRanges);

        // An unlocked counter supplies its own text even with an empty stored result.
        if (HasSimpleFieldPlaceholder(element))
            return false;

        if (!IsVisibleRunContainer(element, markupMode))
            return false;

        foreach (XElement child in DocxSourceXml.StoredChildren(element, inlineSdtBoundaries: true))
        {
            if (!IsBreakOnlyInlineElement(child, isBreak, isHiddenBreak, markupMode, keepsBreakParagraph, ref openMoveRanges))
                return false;
        }
        return true;
    }

    // Paragraph-level page breaks are separate from breaks owned by a frame.
    private static bool BodyUsesHardRunBreaks(XElement? paragraphProperties, bool showBreaksInFrames) =>
        showBreaksInFrames || paragraphProperties?.Element(WordprocessingNamespace + "framePr") is null;

    private static bool IsPageOrColumnBreak(XElement breakElement)
    {
        return IsPageBreak(breakElement) || IsColumnBreak(breakElement);
    }

    private static bool IsVisibleRunContainer(XElement element, OoxPdfDocxMarkupMode markupMode)
    {
        return DocxSourceXml.IsInlineContentContainer(element) || element.Name == WordprocessingNamespace + "fldSimple" ||
            element.Name == WordprocessingNamespace + "hyperlink" ||
            IsIncludedRevisionContainer(element, markupMode);
    }

    private static bool IsPageBreak(XElement breakElement)
    {
        return string.Equals((string?)breakElement.Attribute(WordprocessingNamespace + "type"), "page", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsColumnBreak(XElement breakElement)
    {
        return string.Equals((string?)breakElement.Attribute(WordprocessingNamespace + "type"), "column", StringComparison.OrdinalIgnoreCase);
    }
}
