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
    private static DocxParagraph? ReadParagraph(
        XElement paragraph,
        DocxStyleSet styles,
        DocxNumberingSet numbering,
        DocxNumberingCounters numberingCounters,
        OoxPackage package,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        DocxTableCellStyle? tableCellStyle,
        DocxNoteReferenceCounters? inlineReferenceCounters,
        DocxDocumentSettings? documentSettings,
        DocxRevisionInfo? inheritedRevision,
        OoxPdfDocxMarkupMode markupMode,
        CancellationToken cancellationToken,
        bool retainBalloonParagraphMark = false,
        bool isContinuationFragment = false,
        IReadOnlyList<DocxBookmarkAnchor>? leadingBookmarks = null,
        DocxCellBookmarkScope? cellBookmarks = null,
        List<DocxComplexFieldState>? flowFields = null,
        bool continuesAfterBreak = false,
        bool retainEmptyColumnMark = false,
        bool retainUnmatchedCommentStarts = false,
        IReadOnlyList<XElement>? leadingInlineCommentBoundaries = null,
        Action? reportUnsupportedInlineRectangleEffect = null)
    {
        cancellationToken.ThrowIfCancellationRequested();
        XElement? paragraphProperties = paragraph.Element(WordprocessingNamespace + "pPr");
        string? authoredParagraphStyleId = ReadParagraphStyleId(paragraphProperties);
        string? paragraphStyleId = ReadEffectiveParagraphStyleId(paragraphProperties, styles);
        DocxResolvedParagraphProperties directParagraph = ReadParagraphProperties(paragraphProperties, styles.RunThemeColors);
        DocxParagraphIndent directIndent = ResolveLegacyCharacterHangingIndent(paragraphProperties, directParagraph.Indent, styles);
        bool hasLegacyCharacterHanging = !ReferenceEquals(directIndent, directParagraph.Indent);
        directParagraph = directParagraph with { Indent = directIndent };
        DocxResolvedParagraphProperties resolvedParagraph = ResolveParagraphProperties(
            directParagraph,
            paragraphStyleId,
            styles,
            tableCellStyle?.Paragraph);
        var characterMetrics = documentSettings?.BodyCharacterMetrics ?? default;
        var sourceNumbering = ResolveParagraphNumbering(paragraphProperties, resolvedParagraph, paragraphStyleId, styles, numbering, cancellationToken);
        DocxParagraphStyleResolution styleResolution = CreateParagraphStyleResolution(
            paragraphProperties,
            authoredParagraphStyleId,
            styles,
            tableCellStyle?.Paragraph);
        var runs = new List<DocxTextRun>();
        List<DocxNonRenderingRunOwner>? nonRenderingRunOwners = null;
        DocxTextRun? unmarkedListTextStyle = null;
        DocxHorizontalRule? horizontalRule = null;
        var images = new List<DocxInlineImage>();
        var equations = new List<DocxEquation>();
        List<DocxInlineItem>? inlineItems = leadingBookmarks is null ? null : [];
        var inlineTextBoxes = new List<DocxInlineTextBox>();
        DocxInlineDiagramFootprint? diagramFootprint = null;
        int diagramFootprintCount = 0;
        List<DocxDrawingTextPosition>? drawingTextPositions = null;
        int hiddenDrawingEquationSourceCount = 0;
        var inlineReferences = new List<DocxInlineReference>();
        var commentRanges = new List<DocxCommentRange>();
        var openCommentRanges = new List<DocxCommentRangeStart>();
        XName commentStartName = WordprocessingNamespace + "commentRangeStart";
        XName commentEndName = WordprocessingNamespace + "commentRangeEnd";
        var revisionRanges = new List<DocxRevisionRange>();
        var openRevisionRanges = new List<DocxRevisionRangeStart>();
        var fieldReferences = new List<DocxFieldReference>();
        var hyperlinkSpans = new List<DocxHyperlinkSpan>();
        List<DocxBookmarkAnchor> bookmarkAnchors = leadingBookmarks is null ? [] : [.. leadingBookmarks];
        var paragraphRevisions = new List<DocxRevisionInfo>();
        var deletedText = new StringBuilder();
        AddRevision(paragraphRevisions, inheritedRevision);
        IReadOnlyList<DocxRevisionInfo> propertyRevisions = ReadPropertyChangeRevisions(paragraphProperties);
        AddRevisions(paragraphRevisions, propertyRevisions);
        XElement? paragraphMarkRunProperties = paragraphProperties?.Element(WordprocessingNamespace + "rPr");
        bool hasHiddenParagraphMark = ReadOnOff(paragraphMarkRunProperties?.Element(WordprocessingNamespace + "vanish")) == true;
        // Resolve the mark once, then publish the same typed revision objects
        // through its actual source owner and aggregate inspection metadata.
        DocxResolvedRunProperties paragraphMarkRun = ResolveRunProperties(
            paragraphMarkRunProperties, paragraphStyleId, characterStyleId: null, styles, tableCellStyle?.Run,
            out DocxRunStyleResolution paragraphMarkStyleResolution);
        IReadOnlyList<DocxRevisionInfo> paragraphMarkRevisions = ReadRunPropertyChangeRevisions(
            paragraphMarkRunProperties, paragraphStyleId, null, styles, tableCellStyle?.Run, paragraphMarkRun);
        DocxRevisionInfo? numberingMarkInsertion = null;
        bool knownNumberingMark = inheritedRevision is null &&
            TryGetNumberingMarkInsertion(paragraphMarkRevisions, cancellationToken, out numberingMarkInsertion);
        bool? originalNumberingIncluded = knownNumberingMark ? numberingMarkInsertion is null : null;
        bool hasDeletedParagraphMark = paragraphMarkRevisions.Any(revision => revision.Kind == DocxRevisionKind.Deletion && revision.SourceElement == "del");
        AddRevisions(paragraphRevisions, paragraphMarkRevisions);
        var complexFieldStack = flowFields ?? new List<DocxComplexFieldState>();
        string? vmlTextBoxFill = null;
        bool hasClearTextWrappingBreak = false;
        bool startsInsideComputedField = isContinuationFragment && complexFieldStack.Any(field => field.PlaceholderEmitted);
        int sourceRunIndex = 0;
        long contentSourcePosition = 0;
        HashSet<DocxRevisionInfo>? nonOwningRangeMarkers = null;
        var authoredStory = paragraph.Annotation<DocxSourceXml.StoryOrigin>()?.Story;
        IReadOnlySet<(XName Name, string Id)>? inlineMoveOwners = null;
        HashSet<int>? pairedMoveEquations = null;
        if (leadingInlineCommentBoundaries is not null)
        {
            foreach (XElement marker in leadingInlineCommentBoundaries)
                AddInlineContainerChild(marker, inheritedRevision);
        }
        foreach (XElement child in paragraph.Elements())
        {
            if (ReferenceEquals(child, paragraphProperties)) continue;
            AddInlineContainerChild(child, inheritedRevision);
        }
        // Normalize only after traversal: an endpoint can close a range outside
        // its immediate revision wrapper. Keep that wrapper's source indices stable.
        if (nonOwningRangeMarkers is not null)
            paragraphRevisions.RemoveAll(nonOwningRangeMarkers.Contains);

        bool AddInlineContainerChild(XElement child, DocxRevisionInfo? revision)
            => AddSourceContainerChild(child, revision, removeDeletedText: false);

        // Source ranges do not own revised payload. Unknown children retain a
        // conservative owner so they cannot silently relax layout eligibility.
        bool AddSourceContainerChild(XElement child, DocxRevisionInfo? revision, bool removeDeletedText)
        {
            long before = contentSourcePosition;
            bool hasSource = ParseSourceContainerChild(child, revision, removeDeletedText);
            // A container does not count its already visited children twice.
            // Excluded or unknown owners can still claim source without text runs.
            if (hasSource && contentSourcePosition == before) contentSourcePosition++;
            return hasSource;
        }

        bool ParseSourceContainerChild(XElement child, DocxRevisionInfo? revision, bool removeDeletedText)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (child.Name == MathNamespace + "oMath" || child.Name == MathNamespace + "oMathPara")
            {
                AddEquation(child, revision, removeDeletedText);
                return true;
            }
            else if (removeDeletedText ? DocxSourceXml.IsTransparentInlineContainer(child) :
                DocxSourceXml.IsInlineContentContainer(child))
            {
                return AddVisibleRunContainer(child, revision, removeDeletedText);
            }
            // An excluded deletion retains only supported math structure.
            // Metadata does not change that owner or restore its other content.
            else if (removeDeletedText)
            {
                return false;
            }
            else if (DocxSourceXml.IsNonPrintingMarker(child))
            {
                return false;
            }
            else if (child.Name == WordprocessingNamespace + "r")
            {
                AddParagraphRun(child, revision);
                return true;
            }
            else if (child.Name == WordprocessingNamespace + "bookmarkStart")
            {
                RecordBookmarkStart(child, sourceRunIndex, runs.Count,
                    RelativeRunTextOffset(runs, sourceRunIndex), GetInlineItemCount());
                return false;
            }
            else if (child.Name == WordprocessingNamespace + "bookmarkEnd")
            {
                RecordCellBookmarkEnd(child);
                return false;
            }
            else if (child.Name == WordprocessingNamespace + "fldSimple")
            {
                return AddSimpleField(child, revision);
            }
            else if (DocxSourceXml.IsRevisionContainer(child))
            {
                return AddRevisionRunContainer(child, inheritedRevision: revision);
            }
            else if (child.Name == WordprocessingNamespace + "hyperlink")
            {
                ExcludeComplexRefBookmark();
                return AddHyperlinkContainer(child, revision, AddInlineContainerChild, GetInlineItemCount, ref sourceRunIndex, runs, hyperlinkSpans, relationships);
            }
            else if (child.Name == commentStartName || child.Name == commentEndName)
            {
                RecordCommentBoundary(child, sourceRunIndex, GetInlineItemCount());
                return false;
            }
            else if (IsRevisionMarkerElement(child))
            {
                int? firstInRange = AddRevisionMarker(child, paragraphRevisions, openRevisionRanges, revisionRanges,
                    sourceRunIndex, runs, equations.Count, contentSourcePosition, authoredStory, cancellationToken,
                    ref nonOwningRangeMarkers);
                if (firstInRange is int first && first < equations.Count)
                {
                    // Both collections publish the same equation objects. Use
                    // their insertion order because formulas can share run indices.
                    int equationIndex = equations.Count - 1;
                    for (int itemIndex = inlineItems!.Count - 1; equationIndex >= first; itemIndex--)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (inlineItems[itemIndex] is not DocxInlineEquation math) continue;
                        int index = equationIndex--;
                        if (pairedMoveEquations?.Contains(index) == true) continue;
                        var excluded = math.Equation with { HasUnresolvedMoveOwnership = true };
                        equations[index] = excluded;
                        inlineItems[itemIndex] = new DocxInlineEquation(excluded);
                    }
                }
                if (!child.HasElements && string.IsNullOrWhiteSpace(child.Value)) return false;
            }
            return true;
        }

        bool AddVisibleRunContainer(XElement container, DocxRevisionInfo? revision, bool removeDeletedText = false)
        {
            bool hasSource = false;
            foreach (XElement containerChild in DocxSourceXml.StoredChildren(container, inlineSdtBoundaries: true))
            {
                hasSource |= AddSourceContainerChild(containerChild, revision, removeDeletedText);
            }
            return hasSource;
        }

        void RecordBookmarkStart(XElement start, int sourceIndex, int textIndex, int textOffset, int? itemIndex)
        {
            var anchor = ReadBookmarkAnchor(start, sourceIndex, textIndex, textOffset, itemIndex);
            if (!TryDeferColumnBookmark(start, anchor)) bookmarkAnchors.Add(anchor);
        }

        bool TryDeferColumnBookmark(XElement start, DocxBookmarkAnchor anchor)
        {
            if (cellBookmarks is { } scope &&
                ReadTableColumnBookmark(start, anchor) is { } bookmark && scope.Defers(bookmark) &&
                OoxXml.NormalizeDecimalId(anchor.Id) is { Length: > 0 } && !string.IsNullOrEmpty(anchor.Name))
            {
                scope.Defer(bookmark with { Anchor = new DocxBookmarkAnchor(anchor.Id, anchor.Name, 0, 0, 0) { InlineItemIndex = 0 } });
                return true;
            }
            return false;
        }

        void RecordCellBookmarkEnd(XElement end)
        {
            if (cellBookmarks is { } scope &&
                OoxXml.NormalizeDecimalId((string?)end.Attribute(WordprocessingNamespace + "id")) is { } id)
                scope.RecordEnd(id);
        }

        void RecordCommentBoundary(XElement marker, int sourceIndex, int itemIndex, int? textOffset = null)
        {
            if (marker.Name == commentStartName)
                AddCommentRangeStart(marker, openCommentRanges, sourceIndex, runs, itemIndex, textOffset);
            else
                AddCommentRangeEnd(marker, openCommentRanges, commentRanges, sourceIndex, runs, itemIndex, textOffset);
        }

        bool AddRevisionRunContainer(XElement container, DocxRevisionInfo? inheritedRevision)
        {
            if (!IsIncludedRevisionContainer(container, markupMode))
            {
                // Final/Simple views retain hidden deletions for Office autofit. The
                // clean Original view rejects insertions/move-to content, so those
                // excluded runs must not influence its column widths.
                if (markupMode != OoxPdfDocxMarkupMode.Original)
                {
                    foreach (XElement run in container.Descendants(WordprocessingNamespace + "r"))
                    {
                        deletedText.Append(ReadRunText(run, cancellationToken));
                    }
                }

                // Final suppresses deleted mathematical text while supported
                // literal argument frames and structural paint remain.
                if (RetainsDeletedMathStructure(container, markupMode))
                    AddVisibleRunContainer(container, revision: null, removeDeletedText: true);
                return container.HasElements;
            }

            DocxRevisionInfo? revision = CreateRevisionInfo(container) ?? inheritedRevision;
            if (revision is { Kind: DocxRevisionKind.MoveFrom or DocxRevisionKind.MoveTo } &&
                DocxSourceXml.IsPairedMoveOwner(container, paragraph, authoredStory, ref inlineMoveOwners, cancellationToken))
                revision = revision with { IsPairedInlineMove = true };
            int revisionIndex = paragraphRevisions.Count;
            if (revision is not null)
            {
                paragraphRevisions.Add(revision);
            }

            bool hasSource = AddVisibleRunContainer(container, revision);
            // Preserve source-order aggregation for actual owners. Annotation-
            // only scopes keep their anchors without governing neighboring ink.
            if (!hasSource && revision is not null) paragraphRevisions.RemoveAt(revisionIndex);
            return hasSource;
        }

        bool instructionContinues = continuesAfterBreak && complexFieldStack.Any(field => !field.InResult);
        FinalizeOpenComplexFields(flowFields is not null);

        bool keepsListMarker = !isContinuationFragment && sourceNumbering is { } numberingSource &&
            !string.IsNullOrWhiteSpace(numberingSource.Definition.Text);
        if ((startsInsideComputedField || instructionContinues) && !retainEmptyColumnMark && !keepsListMarker &&
            runs.Count == 0 && images.Count == 0 && equations.Count == 0 && inlineTextBoxes.Count == 0 &&
            hiddenDrawingEquationSourceCount == 0 && deletedText.Length == 0 &&
            bookmarkAnchors.Count == 0 && hyperlinkSpans.Count == 0 && fieldReferences.Count == 0 &&
            commentRanges.Count == 0 && openCommentRanges.Count == 0 && inlineReferences.Count == 0 &&
            revisionRanges.Count == 0 && openRevisionRanges.Count == 0 && paragraphRevisions.Count == 0)
        {
            // Field code and replaced cache text do not supply a line of
            // content on either side of an explicit break.
            return null;
        }

        // Pilcrow (paragraph-mark) size through the style cascade, excluding direct run
        // formatting. Row-end and break-spill spaces resolve at pilcrow size in Word
        // (spill probes 2026-09-28), so every paragraph carries it even when runs exist.
        if (runs.Count == 0 && images.Count == 0 && inlineTextBoxes.Count == 0)
        {
            AddResolvedTextRun(
                runs,
                string.Empty,
                paragraphMarkRun,
                paragraphMarkStyleResolution,
                complexScript: false,
                sourceRunIndex: -1,
                sourceTextOffsetInRun: 0,
                revision: inheritedRevision,
                revisions: MergeRevisionLists(inheritedRevision, paragraphMarkRevisions));
        }

        // Carry unmatched starts through the same source-offset adjustments as
        // local endpoints. The body reader consumes them before layout.
        if (retainUnmatchedCommentStarts)
        {
            foreach (DocxCommentRangeStart start in openCommentRanges)
            {
                cancellationToken.ThrowIfCancellationRequested();
                commentRanges.Add(new DocxCommentRange(start.Id, start.SourceRunIndex, start.TextOffset, null, null, null, null)
                {
                    StartInlineItemIndex = start.InlineItemIndex
                });
            }
        }

        foreach (DocxRevisionRangeStart openRange in openRevisionRanges)
        {
            revisionRanges.Add(new DocxRevisionRange(
                openRange.Kind,
                openRange.Id,
                openRange.Name,
                openRange.Author,
                openRange.Date,
                openRange.SourceRunIndex,
                openRange.TextOffset,
                EndSourceRunIndex: null,
                EndTextOffset: null));
        }

        double paragraphFontSize = runs.Count == 0 ? DocxDefaults.FontSizePoints : runs.Max(run => run.FontSize);
        var lineSpacing = ResolveLineSpacing(resolvedParagraph);
        double lineSpacingFactor = lineSpacing.Factor ??
            (styles.HasParagraphDefaultOwner ? 1d : WordImplicitNormalAutoLineSpacingFactor);
        double paragraphLineHeight = lineSpacing.Points ?? paragraphFontSize * lineSpacingFactor;
        // A page/column split creates placement fragments, not additional list
        // items. Only the first parsed fragment advances either numbering timeline.
        DocxListLabel? listLabel = isContinuationFragment ? null : ResolveParagraphListLabel();

        DocxTextRun? firstCommentRun = retainBalloonParagraphMark
            ? runs.FirstOrDefault(run => !string.IsNullOrWhiteSpace(run.Text)) : null;
        bool retainMixedMark = retainBalloonParagraphMark &&
            runs.Count(run => !string.IsNullOrWhiteSpace(run.Text)) is 2 or 3 &&
            runs.Where(run => !string.IsNullOrWhiteSpace(run.Text)).All(run =>
            {
                cancellationToken.ThrowIfCancellationRequested();
                return DocxBalloonParagraphPolicy.IsPlainBalloonParagraphRun(run);
            });
        bool retainCommentMark = retainBalloonParagraphMark && firstCommentRun is not null &&
            images.Count == 0 && inlineTextBoxes.Count == 0 && fieldReferences.Count == 0 && paragraphRevisions.Count == 0 &&
            runs.Where(run => !string.IsNullOrWhiteSpace(run.Text)).All(run =>
            {
                cancellationToken.ThrowIfCancellationRequested();
                return !run.Bold && !run.Italic && !run.Underline && run.CharacterSpacingPoints == 0d && run.FieldKind is null &&
                    (retainMixedMark ||
                        (string.Equals(run.FontFamily, firstCommentRun.FontFamily, StringComparison.OrdinalIgnoreCase) &&
                            Equals(run.EffectiveProperties.Fonts, firstCommentRun.EffectiveProperties.Fonts)));
            });
        DocxTextRun? retainedMark = retainCommentMark || inlineReferences.Any(reference => reference.Kind == DocxRelatedStoryKind.Comment) ||
            paragraphMarkRevisions.Count != 0
            ? CreateParagraphMark(retainCommentMark ? " " : string.Empty)
            : null;
        if (retainCommentMark && retainedMark is { } commentMark &&
            (commentMark.Bold || commentMark.Italic || commentMark.Underline || commentMark.CharacterSpacingPoints != 0d))
        {
            retainedMark = null;
        }

        if (listLabel is not null && retainedMark is not null && inheritedRevision is null &&
            numberingMarkInsertion is { } markInsertion)
        {
            // The actual numbered mark owns prefix ink. Authored paragraph
            // underline is excluded; explicit level underline remains in Final.
            // Review decoration overrides level decoration, as it does in Word.
            bool review = DocxMarkupContext.FromMode(markupMode).AppliesInlineRevisionStyle;
            var markInk = ApplyMarkupRevisionStyle(paragraphMarkRun with
            {
                Underline = false,
                UnderlineValue = null,
                UnderlineColorHex = null
            }, markInsertion, markupMode);
            listLabel = listLabel with
            {
                DecorationSource = retainedMark with
                {
                    Revision = markInsertion,
                    Revisions = paragraphMarkRevisions,
                    ColorHex = markInk.ColorHex,
                    Underline = markInk.Underline ?? false,
                    UnderlineValue = markInk.UnderlineValue,
                    UnderlineColorHex = markInk.UnderlineColorHex
                },
                Style = review ? listLabel.Style with
                {
                    Underline = true,
                    UnderlineValue = "single",
                    UnderlineColorHex = null
                } : listLabel.Style
            };
        }

        // Unsupported SmartArt can own the line when the only other run
        // is the nominal paragraph mark. Mixed source keeps its existing flow.
        if (diagramFootprintCount == 1 && diagramFootprint is { } footprint &&
            (inlineItems is null or { Count: 0 }) &&
            runs is [{ SourceRunIndex: -1, Text.Length: 0 }] && listLabel is null &&
            fieldReferences.Count == 0 && inlineReferences.Count == 0 &&
            commentRanges.Count == 0 && bookmarkAnchors.Count == 0)
            inlineItems = [footprint];

        (int SourceLength, double RightFromTable) leadingTableClearance = default;
        if (paragraphProperties?.Element(WordprocessingNamespace + "sectPr") is null &&
            runs is [{ EffectiveProperties.Hidden: false } first, ..])
        {
            if (first.Text.StartsWith('\n'))
                leadingTableClearance.SourceLength = ReadLeadingClearAllBreakLength(paragraph, paragraphProperties, cancellationToken);
            else if (!isContinuationFragment && !continuesAfterBreak && first.Text.StartsWith('\t') &&
                resolvedParagraph.TabStops.Count == 0 &&
                ReadAdjacentTextRelativeTablePosition(paragraph, cancellationToken) is { } position &&
                ReadToken(position, "horzAnchor") is (null or "text" or "margin") &&
                ReadTablePositionOffset(position, "tblpX") is 0 or 1 &&
                ReadToken(position, "tblpXSpec") is (null or "left"))
            {
                var rightFromText = position.Attribute(WordprocessingNamespace + "rightFromText");
                double? rightFromTable = rightFromText is null ? 0d : ReadTwipsAttribute(position, rightFromText.Name);
                if (rightFromTable is >= 0d)
                    leadingTableClearance = (ReadLeadingClearAllBreakLength(paragraph, paragraphProperties, cancellationToken,
                        allowTabPrefix: true), rightFromTable.Value);
            }
        }

        // Modern Word uses additive explicit gaps with this setting and
        // does not generate HTML automatic spacing.
        DocxParagraphSpacingMode spacingMode = documentSettings switch
        {
            { CompatibilityMode: 15, UseAdditiveParagraphSpacing: true } => DocxParagraphSpacingMode.Additive,
            { CompatibilityMode: 15 } => DocxParagraphSpacingMode.HtmlAutomatic,
            _ => DocxParagraphSpacingMode.Collapse
        };
        bool useAdditiveSpacing = spacingMode == DocxParagraphSpacingMode.Additive;
        DocxParagraphIndent indent = hasLegacyCharacterHanging ? resolvedParagraph.Indent
            : ResolveInheritedCharacterStartIndent(directParagraph, resolvedParagraph, styles);
        if (listLabel is null && characterMetrics.IsKnown)
        {
            indent = ResolveFirstLineCharacterIndent(paragraphProperties, indent, runs, characterMetrics,
                resolvedParagraph.SnapToGrid);
        }

        XName? borderOwner = !isContinuationFragment && !continuesAfterBreak && resolvedParagraph.BorderDeclarations == 1
            ? DocxSourceXml.FindStoredSourceOwner(paragraph, cancellationToken, inlineContent: false)?.Name
            : null;
        bool bodyBorder = borderOwner == WordprocessingNamespace + "body";
        bool headerBorder = borderOwner == WordprocessingNamespace + "hdr" &&
            HasOnlyParagraphText(paragraph.Elements(), cancellationToken, allowTabs: false);

        var result = new DocxParagraph(
            runs,
            images,
            authoredParagraphStyleId,
            resolvedParagraph.Alignment ?? DocxTextAlignment.Left,
            resolvedParagraph.AlignmentValue,
            ResolveParagraphSpacingPoints(resolvedParagraph, paragraphLineHeight, before: true, useAdditiveSpacing),
            ResolveParagraphSpacingPoints(resolvedParagraph, paragraphLineHeight, before: false, useAdditiveSpacing,
                fallback: styles.HasParagraphDefaultOwner ? 0d : DocxDefaults.DefaultParagraphAfterSpacingPoints),
            lineSpacingFactor,
            lineSpacing.Points,
            resolvedParagraph.Spacing,
            resolvedParagraph.KeepRules,
            listLabel)
        {
            SpacingMode = spacingMode,
            Shading = resolvedParagraph.Shading,
            HorizontalRule = horizontalRule,
            HasParagraphBorders = resolvedParagraph.BorderDeclarations != 0,
            TextBoxTopBorder = borderOwner == WordprocessingNamespace + "txbxContent"
                ? ReadIsolatedParagraphEdge(paragraphProperties, "top", styles.RunThemeColors) : null,
            BottomBorder = bodyBorder || headerBorder
                ? ReadIsolatedParagraphEdge(paragraphProperties, "bottom", styles.RunThemeColors) : null,
            LeftBorder = bodyBorder && ReadIsolatedParagraphEdge(paragraphProperties, "left", styles.RunThemeColors,
                allowFractionalSpace: true) is { Edge.Value: "single" } leftBorder ? leftBorder : null,
            UniformHorizontalBorders = bodyBorder ? ReadUniformHorizontalParagraphBorders(paragraphProperties, styles.RunThemeColors) : null,
            IsolatedBoxBorder = bodyBorder ? ReadDoubleParagraphBox(paragraphProperties, styles.RunThemeColors) : null,
            Indent = indent,
            DirectIndent = directIndent,
            TabStops = resolvedParagraph.TabStops,
            SuppressHangingIndentTab = isContinuationFragment || documentSettings?.SuppressHangingIndentTab == true,
            SnapToGrid = resolvedParagraph.SnapToGrid,
            SnapToGridValue = resolvedParagraph.SnapToGridValue,
            PageBreakBefore = resolvedParagraph.PageBreakBefore == true,
            HasClearTextWrappingBreak = hasClearTextWrappingBreak,
            WordWrap = resolvedParagraph.WordWrap,
            WordWrapValue = resolvedParagraph.WordWrapValue,
            StyleResolution = styleResolution,
            ContextualSpacingDefaultStyleId = paragraphProperties?.Element(WordprocessingNamespace + "pStyle") is null
                ? styles.ContextualSpacingDefaultStyleId : null,
            InlineTextBoxes = inlineTextBoxes,
            DrawingOwners = paragraph.Annotation<DocxParagraphDrawingOwner>() is { } drawingOwner ? [drawingOwner] : [],
            DrawingTextPositions = drawingTextPositions is null ? [] : drawingTextPositions,
            HiddenDrawingEquationSourceCount = hiddenDrawingEquationSourceCount,
            Equations = equations,
            // Page fields retain their canonical source placeholders. Layout
            // eligibility separately requires the actual page inputs.
            // Keep source order independently of revision eligibility. A later
            // paragraph join can consume a mark; layout still checks its owners.
            InlineContent = inlineItems is not null && DocxInlineContent.HasSourceFieldResults(fieldReferences, runs) && DocxInlineContent.HasSupportedReferences(inlineReferences, runs, cancellationToken)
                ? inlineItems : null,
            InlineReferences = inlineReferences,
            CommentRanges = commentRanges,
            RevisionRanges = revisionRanges,
            FieldReferences = fieldReferences,
            Hyperlinks = hyperlinkSpans,
            BookmarkAnchors = bookmarkAnchors,
            Revisions = paragraphRevisions,
            PropertyRevision = propertyRevisions is [{ Kind: DocxRevisionKind.ParagraphPropertiesChange } propertyRevision]
                ? propertyRevision : null,
            NonRenderingRunOwners = nonRenderingRunOwners is null ? [] : nonRenderingRunOwners,
            HasDeletedParagraphMark = hasDeletedParagraphMark,
            HasHiddenParagraphMark = hasHiddenParagraphMark,
            HasStyleSeparator = !isContinuationFragment && !continuesAfterBreak &&
                hasHiddenParagraphMark &&
                ReadOnOff(paragraphMarkRunProperties?.Element(WordprocessingNamespace + "specVanish")) == true,
            LeadingTableClearance = leadingTableClearance,
            DeletedText = deletedText.ToString(),
            ParagraphMarkFontSize = paragraphMarkRun.SelectedFontSize ?? DocxDefaults.UnstyledRunFontSizePoints,
            ParagraphMarkRun = retainedMark
        };

        if (tableCellStyle is null && characterMetrics.LinePitchPoints is double gridPitch &&
            result.SnapToGrid != false && result.LineSpacingFactor == 1d &&
            DocxPlainBodyFrame.HasAutomaticLineFlow(result) && DocxPlainBodyFrame.HasPlainTextContent(result, requireSimpleScript: false))
        {
            result = result with { CharacterGridLinePitch = gridPitch };
        }

        // Retain measurement-only marks through the same source rule used by
        // font planning and static placement. Mixed equation/object owners keep
        // their established mark and font-resource contract.
        return result.ParagraphMarkRun is null && DocxPlainBodyFrame.IsPlainPictureOnlyParagraph(result)
            ? result with { ParagraphMarkRun = CreateParagraphMark(string.Empty) } : result;

        DocxTextRun CreateParagraphMark(string text) => CreateResolvedTextRun(text, paragraphMarkRun,
            paragraphMarkStyleResolution,
            false, -1, 0, inheritedRevision, MergeRevisionLists(inheritedRevision, paragraphMarkRevisions));

        void EnsureInlineContent()
        {
            if (inlineItems is null)
            {
                // Capture source boundaries as they are read. Metadata must not
                // depend on later math or links initializing the ordered view.
                inlineItems = DocxInlineContent.FromPrefix(runs, images, cancellationToken, inlineTextBoxes);
            }
        }

        void PublishInlineRunItems(int firstRun, int firstImage, int? firstBox = null, int? firstDrawingPosition = null)
        {
            // Drawings retain the same ordered ownership as math and text.
            // Capture the preceding source once, then append this run's text,
            // pictures and boxes together without duplicating current items.
            if (inlineItems is null && (firstDrawingPosition < drawingTextPositions?.Count || images.Count > firstImage ||
                firstBox is int boxStart && inlineTextBoxes.Count > boxStart))
                EnsureInlinePrefix(firstRun, firstImage, firstBox ?? inlineTextBoxes.Count);
            if (inlineItems is not null)
            {
                int firstItem = inlineItems.Count;
                DocxInlineContent.AppendRun(inlineItems, runs.Skip(firstRun), images.Skip(firstImage), cancellationToken,
                    inlineTextBoxes.Skip(firstBox ?? inlineTextBoxes.Count));
                if (firstDrawingPosition is int start && drawingTextPositions is { } positions)
                    BindDrawingPositions(positions, start, firstItem, inlineItems);
            }
        }

        void BindDrawingPositions(List<DocxDrawingTextPosition> positions, int start, int item,
            IReadOnlyList<DocxInlineItem> items)
        {
            for (; start < positions.Count; start++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                var position = positions[start];
                var boundary = (position.RunIndex, position.TextOffset, position.DrawingOrder);
                while (item < items.Count)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var key = items[item] switch
                    {
                        DocxInlineText text => TextStart(text.Run, text.Start),
                        DocxInlineTab tab => TextStart(tab.Run, tab.Offset),
                        DocxInlineBreak lineBreak => TextStart(lineBreak.Run, lineBreak.Offset),
                        DocxInlinePicture picture => (picture.Image.SourceRunIndex, picture.Image.SourceTextOffsetInRun, picture.Image.SourceOrderInRun),
                        DocxInlineBox box => (box.Box.SourceRunIndex, box.Box.SourceTextOffsetInRun, box.Box.SourceOrderInRun),
                        _ => throw new InvalidOperationException("Run publication produced an unexpected inline item.")
                    };
                    if (key.CompareTo(boundary) >= 0) break;
                    item++;
                }
                positions[start] = position with { InlineItemIndex = item };
            }
        }

        static (int, int, int) TextStart(DocxTextRun run, int offset) =>
            (run.SourceRunIndex, run.SourceTextOffsetInRun + offset, run.SourceDrawingIndexInRun ?? int.MaxValue);

        void EnsureInlinePrefix(int firstRun, int firstImage, int firstBox) =>
            inlineItems ??= DocxInlineContent.FromPrefix(runs.Take(firstRun).ToArray(), images.Take(firstImage).ToArray(),
                cancellationToken, inlineTextBoxes.Take(firstBox).ToArray());

        int GetInlineItemCount()
        {
            EnsureInlineContent();
            return inlineItems!.Count;
        }

        void AddEquation(XElement container, DocxRevisionInfo? revision, bool removeDeletedText = false)
        {
            ExcludeComplexRefBookmark();
            EnsureInlineContent();
            bool display = container.Name == MathNamespace + "oMathPara";
            string? alignment = display
                ? (string?)container.Element(MathNamespace + "oMathParaPr")?.Element(MathNamespace + "jc")?.Attribute(MathNamespace + "val")
                : null;
            Dictionary<XElement, DocxRevisionInfo>? mathRunRevisions = null;
            bool hasMathRunRevisions = false;
            DocxRevisionInfo? equationRevision = revision;
            XElement? projectedLink = null;
            (int SourceRun, int TextRun, int InlineItem) linkStart = default;
            foreach (var source in EnumerateMathParagraphSources(container, revision, removeDeletedText, markupMode, cancellationToken, authoredStory))
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (source.Hyperlink != projectedLink)
                {
                    PublishProjectedLink();
                    projectedLink = source.Hyperlink;
                    linkStart = (sourceRunIndex, runs.Count, inlineItems!.Count);
                }
                XElement equation = source.Element;
                if (!source.IsEquation)
                {
                    AddSourceContainerChild(equation, source.Revision, source.RemoveDeletedText);
                    continue;
                }
                equationRevision = source.Revision;
                hasMathRunRevisions = false;
                // Trailing text-wrapping breaks belong to the paragraph lines.
                // The preceding operands keep their original equation owner.
                var firstTrailingBreak = display && !source.RemoveDeletedText
                    ? FindFirstTrailingDisplayMathBreak(equation, equationRevision?.Kind == DocxRevisionKind.Deletion,
                        cancellationToken) : null;
                var content = DocxMathParser.Read(equation, ReadMathRun, cancellationToken,
                    wrapper => IsIncludedRevisionContainer(wrapper, markupMode), preserveDeletedStructure: markupMode == OoxPdfDocxMarkupMode.Final,
                    readBookmark: source.RemoveDeletedText ? null : bookmark =>
                        bookmarkAnchors.Add(new DocxBookmarkAnchor(bookmark.Id, bookmark.Name, sourceRunIndex, runs.Count,
                            RelativeRunTextOffset(runs, sourceRunIndex))
                            { InlineItemIndex = inlineItems!.Count, MathSource = bookmark }),
                    readCommentBoundary: source.RemoveDeletedText ? null : boundary =>
                    {
                        // Keep the equation item as the frame owner, even when
                        // the marker itself belongs to a fraction argument.
                        if (boundary.Name.LocalName == "commentRangeStart")
                            AddCommentRangeStart(boundary, openCommentRanges, sourceRunIndex, runs, inlineItems!.Count);
                        else
                            AddCommentRangeEnd(boundary, openCommentRanges, commentRanges, sourceRunIndex, runs, inlineItems!.Count + 1);
                    }, readHyperlink: source.RemoveDeletedText ? null : hyperlink =>
                        AddHyperlinkSpan(hyperlink, sourceRunIndex, 0, runs.Count, 0,
                            inlineItems!.Count, inlineItems.Count + 1, hyperlinkSpans, relationships, mathContent: true),
                    authoredStory: authoredStory,
                    equationHasDeletionOwner: source.RemoveDeletedText || equationRevision?.Kind == DocxRevisionKind.Deletion,
                    trailingBreaks: firstTrailingBreak,
                    readCellBookmarkBoundary: source.RemoveDeletedText || cellBookmarks is null ? null : ReadMathCellBookmarkBoundary);
                if (source.RemoveDeletedText)
                {
                    var deletedEquation = new DocxEquation(content, runs.Count, sourceRunIndex, display, null, null);
                    if (DocxMathLayout.RemoveDeletedLiteralMathText(deletedEquation, cancellationToken) is not { } empty) continue;
                    content = empty;
                }
                // Verified moves retain their individual math run owners through placement.
                bool hasPairedMoveOwner = equationRevision?.IsPairedInlineMove == true || source.ProjectsMathMove;
                if (hasPairedMoveOwner && openRevisionRanges.Count != 0)
                    (pairedMoveEquations ??= []).Add(equations.Count);
                equations.Add(new DocxEquation(
                    content,
                    runs.Count, sourceRunIndex, display, alignment,
                    hasPairedMoveOwner ? null : equationRevision)
                {
                    ParentFontSize = ResolveRunProperties(null, paragraphStyleId, null, styles, tableCellStyle?.Run, out _).FontSize
                        ?? DocxDefaults.UnstyledRunFontSizePoints,
                    LimitSettings = (documentSettings ?? DocxDocumentSettings.Empty).MathLimitSettings,
                    DefaultAlignmentValue = documentSettings?.MathParagraphAlignmentValue,
                    HasRunRevisions = hasMathRunRevisions
                });
                inlineItems!.Add(new DocxInlineEquation(equations[^1]));
                RecordComplexFieldResult();
                if (firstTrailingBreak is { } trailing)
                {
                    foreach (var item in trailing.Run.ElementsAfterSelf().Prepend(trailing.Run))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        // Route range markers at their actual position in the
                        // paragraph stream. Only authored breaks advance lines.
                        bool mathRun = item.Name == MathNamespace + "r";
                        if (mathRun && !item.Elements().Any(IsDisplayMathBreak))
                            continue;
                        var inlineSource = mathRun ? AsParagraphRun(item, item == trailing.Run ? trailing.FirstBreakInRun : null) : item;
                        AddSourceContainerChild(inlineSource, source.Revision, removeDeletedText: false);
                    }
                }
            }
            PublishProjectedLink();

            void PublishProjectedLink()
            {
                if (projectedLink is not null)
                    AddHyperlinkSpan(projectedLink, linkStart.SourceRun, sourceRunIndex - linkStart.SourceRun,
                        linkStart.TextRun, runs.Count - linkStart.TextRun, linkStart.InlineItem, inlineItems!.Count,
                        hyperlinkSpans, relationships);
            }

            bool ReadMathCellBookmarkBoundary(XElement boundary)
            {
                if (boundary.Name == WordprocessingNamespace + "bookmarkStart")
                    return TryDeferColumnBookmark(boundary, ReadBookmarkAnchor(boundary, 0, 0, 0, 0));
                RecordCellBookmarkEnd(boundary);
                return false;
            }

            DocxTextRun ReadMathRun(XElement run, string text)
            {
                DocxRevisionInfo? owner = equationRevision;
                XElement? wrapper = IsDisplayMathRun(run) ? null :
                    run.AncestorsAndSelf().TakeWhile(parent => parent.Name != MathNamespace + "oMath")
                    .FirstOrDefault(DocxSourceXml.IsRevisionContainer);
                if (wrapper is not null && !IsIncludedRevisionContainer(wrapper, markupMode)) owner = null;
                else if (wrapper is not null)
                {
                    mathRunRevisions ??= new();
                    if (!mathRunRevisions.TryGetValue(wrapper, out owner))
                    {
                        owner = CreateRevisionInfo(wrapper);
                        if (owner is not null) mathRunRevisions.Add(wrapper, owner);
                    }
                }
                if (owner is not null)
                {
                    hasMathRunRevisions = true;
                    AddRevision(paragraphRevisions, owner);
                }
                XElement? runProperties = DocxMathParser.ReadWordRunProperties(run);
                string? characterStyleId = ReadCharacterStyleIdFromProperties(runProperties);
                DocxResolvedRunProperties resolved = ResolveRunProperties(runProperties, paragraphStyleId,
                    characterStyleId, styles, tableCellStyle?.Run, out DocxRunStyleResolution resolution);
                return CreateResolvedTextRun(text, resolved, resolution,
                    complexScript: false, sourceRunIndex, sourceTextOffsetInRun: 0, owner, RevisionList(owner));
            }
        }

        bool AddSimpleField(XElement field, DocxRevisionInfo? revision)
        {
            ExcludeComplexRefBookmark();
            string? instruction = (string?)field.Attribute(WordprocessingNamespace + "instr");
            DocxFieldKind kind = ResolveFieldKind(instruction);
            string? placeholder = ResolveSimpleFieldPlaceholder(field, kind);
            int fieldSourceRunIndex = sourceRunIndex;
            int fieldTextRunIndex = runs.Count;
            int fieldReferenceIndex = inlineReferences.Count;
            int fieldImageIndex = images.Count;
            int fieldBoxIndex = inlineTextBoxes.Count;
            int fieldTextLengthStart = runs.Sum(run => run.Text.Length);
            var fragment = field.Annotation<ComputedSimpleFieldFragment>();
            bool ownsCounter = fragment?.OwnsCounter != false;
            bool hasCachedResult = ownsCounter && FieldHasCachedResultContent(fragment?.Source ?? field, cancellationToken);
            if (placeholder is not null)
            {
                int? fieldItemIndex = inlineItems?.Count;
                // Bare computed values inherit their instruction's paragraph-style
                // formatting, rather than stale cached-result formatting. Explicit
                // MERGEFORMAT and unqualified switches keep the cached-style fallback.
                bool publishesCounter = ownsCounter && !HasReplacingFieldResult(complexFieldStack.Count);
                if (publishesCounter)
                {
                    XElement? formattingRun = null;
                    if (!UsesDefaultDynamicFieldFormatting(instruction, kind))
                    {
                        formattingRun = EnumerateRevisionScopedChildren((fragment?.Source ?? field).Elements(), markupMode,
                            cancellationToken, [WordprocessingNamespace + "r"], revision, inlineContent: true)
                            .FirstOrDefault()?.Element;
                    }
                    AddFieldPlaceholderRun(formattingRun ?? new XElement(WordprocessingNamespace + "r"), placeholder,
                        fieldSourceRunIndex, revision, kind, ResolveCounterFormat(instruction, kind));
                }
                // The computed result replaces its cached runs and owns one
                // source position, including when there is no stored result.
                sourceRunIndex++;
                DocxTextRun? counterRun = publishesCounter ? runs[fieldTextRunIndex] : null;
                int? drawingSourceIndex = fieldSourceRunIndex;
                int resultTextOffset = 0, resultDrawingOrder = 0;
                int pendingRun = fieldTextRunIndex, pendingImage = fieldImageIndex, pendingBox = fieldBoxIndex;
                bool hasVmlStory = false;
                XName bookmarkStartName = WordprocessingNamespace + "bookmarkStart";
                XName bookmarkEndName = WordprocessingNamespace + "bookmarkEnd";
                bool sawStoredContent = false;
                List<XElement>? trailingCommentBoundaries = null;
                foreach (var storedScope in EnumerateRevisionScopedChildren(field.Elements(), markupMode, cancellationToken,
                    [WordprocessingNamespace + "r", bookmarkStartName, bookmarkEndName, commentStartName, commentEndName],
                    revision, inlineContent: true, includeNestedFieldResults: true))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (storedScope.Element.Name == bookmarkStartName)
                    {
                        if (publishesCounter)
                            RecordBookmarkStart(storedScope.Element, fieldSourceRunIndex, fieldTextRunIndex, 0, fieldItemIndex);
                        continue;
                    }
                    if (storedScope.Element.Name == bookmarkEndName)
                    {
                        RecordCellBookmarkEnd(storedScope.Element);
                        continue;
                    }
                    if (storedScope.Element.Name == commentStartName || storedScope.Element.Name == commentEndName)
                    {
                        if (!publishesCounter) continue;
                        if (sawStoredContent)
                        {
                            (trailingCommentBoundaries ??= []).Add(storedScope.Element);
                        }
                        else
                        {
                            EnsureInlinePrefix(fieldTextRunIndex, fieldImageIndex, fieldBoxIndex);
                            RecordCommentBoundary(storedScope.Element, fieldSourceRunIndex, fieldItemIndex ?? inlineItems!.Count, textOffset: 0);
                        }
                        continue;
                    }
                    XElement resultRun = storedScope.Element;
                    var resultStyle = ResolveRunProperties(resultRun.Element(WordprocessingNamespace + "rPr"),
                        paragraphStyleId, ReadCharacterStyleId(resultRun), styles, tableCellStyle?.Run, out var resultResolution);
                    if (resultStyle.Hidden == true || SplitVmlTextBoxRun(resultRun) is not { } pieces)
                    {
                        AddCachedRunPayload(resultRun, storedScope.Revision, resultStyle, resultResolution);
                        continue;
                    }

                    foreach (XElement piece in pieces)
                    {
                        if (piece.Name == WordprocessingNamespace + "txbxContent")
                        {
                            // A flattened box is placed between the cached drawings
                            // on each side. Publish the prefix before visiting it.
                            PublishInlineRunItems(pendingRun, pendingImage, pendingBox);
                            RetainCachedPayloadRevision(storedScope.Revision);
                            AddVmlTextBoxContent(piece, storedScope.Revision);
                            pendingRun = runs.Count;
                            pendingImage = images.Count;
                            pendingBox = inlineTextBoxes.Count;
                            drawingSourceIndex = null;
                            resultTextOffset = 0;
                            resultDrawingOrder = 0;
                            hasVmlStory = true;
                            NoteStoredContent();
                        }
                        else
                        {
                            AddCachedRunPayload(piece, storedScope.Revision, resultStyle, resultResolution);
                        }
                    }
                }
                if (ownsCounter)
                {
                    AddFieldReference(
                        kind,
                        DocxFieldSourceKind.Simple,
                        instruction,
                        placeholder,
                        fieldSourceRunIndex,
                        fieldTextRunIndex,
                        fieldTextLengthStart,
                        hasCachedResult,
                        rendersCachedResult: false,
                        usesPlaceholder: publishesCounter, hasSeparate: false, nestingDepth: 0, instructionRunCount: 0, resultRunCount: 0,
                        fieldReferences: fieldReferences,
                        runs: runs,
                        counterReplacedByOuterField: !publishesCounter);
                }
                PublishInlineRunItems(pendingRun, pendingImage, pendingBox);
                if (trailingCommentBoundaries is not null)
                    foreach (XElement marker in trailingCommentBoundaries)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        RecordCommentBoundary(marker, sourceRunIndex, GetInlineItemCount());
                    }
                return ownsCounter || hasVmlStory || images.Count != fieldImageIndex ||
                    inlineTextBoxes.Count != fieldBoxIndex || inlineReferences.Count != fieldReferenceIndex;

                void NoteStoredContent()
                {
                    sawStoredContent = true;
                    // An interior boundary belongs to the discarded cached content.
                    trailingCommentBoundaries?.Clear();
                }

                void AddCachedRunPayload(XElement resultRun, DocxRevisionInfo? runRevision,
                    DocxResolvedRunProperties resultStyle, DocxRunStyleResolution resultResolution)
                {
                    int ownerIndex = drawingSourceIndex ?? sourceRunIndex;
                    RunDrawings stored = ReadRunDrawings(resultRun, ownerIndex, resultStyle, runRevision);
                    int firstDrawing = resultDrawingOrder;
                    List<DocxInlineItem>? drawings = null;
                    if (stored.Pictures.Count != 0 || stored.TextBoxes.Count != 0)
                    {
                        NoteStoredContent();
                        RetainCachedPayloadRevision(runRevision);
                        drawingSourceIndex ??= sourceRunIndex++;
                        DocxTextRun? pictureOwner = null;
                        if (stored.Pictures.Count != 0 && runRevision is { Kind: DocxRevisionKind.Insertion } owner)
                        {
                            pictureOwner = (owner == revision ? counterRun : null) ??
                                CreateResolvedTextRun(string.Empty, ApplyMarkupRevisionStyle(resultStyle, owner, markupMode),
                                    resultResolution, complexScript: false, ownerIndex, resultTextOffset, owner, RevisionList(owner));
                        }
                        drawings = [];
                        DocxInlineContent.AppendRun(drawings, [], stored.Pictures, cancellationToken, stored.TextBoxes);
                        foreach (var drawing in drawings)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (drawing is DocxInlinePicture picture)
                                images.Add(picture.Image with
                                {
                                    SourceTextOffsetInRun = resultTextOffset + picture.Image.SourceTextOffsetInRun,
                                    SourceOrderInRun = resultDrawingOrder++,
                                    SourceRunStyle = pictureOwner ?? picture.Image.SourceRunStyle
                                });
                            else if (drawing is DocxInlineBox box)
                                inlineTextBoxes.Add(box.Box with
                                {
                                    SourceTextOffsetInRun = resultTextOffset + box.Box.SourceTextOffsetInRun,
                                    SourceOrderInRun = resultDrawingOrder++
                                });
                        }
                    }
                    if (resultStyle.Hidden != true)
                    {
                        // The computed counter replaces text. Note references
                        // and their attached marks keep their own source order.
                        var positions = stored.Positions;
                        int nextDrawing = 0, childIndex = 0;
                        foreach (XElement child in resultRun.Elements())
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            if (IsCachedFieldNoteReference(child))
                            {
                                NoteStoredContent();
                                RetainCachedPayloadRevision(runRevision);
                                drawingSourceIndex ??= sourceRunIndex++;
                                var position = (positions ??= ReadRunInlinePositions(resultRun, cancellationToken))[child];
                                while (drawings is not null && nextDrawing < drawings.Count &&
                                    DrawingOrder(drawings[nextDrawing]) < position.Order)
                                    nextDrawing++;
                                var style = ApplyMarkupRevisionStyle(resultStyle, runRevision, markupMode);
                                AddOrderedInlineReference(child, ownerIndex, childIndex, resultTextOffset + position.Offset,
                                    style, resultResolution, runRevision, RevisionList(runRevision), firstDrawing + nextDrawing,
                                    retainCustomMark: true);
                            }
                            childIndex++;
                        }
                    }
                    int storedTextLength = ReadRunText(resultRun, cancellationToken).Length;
                    if (storedTextLength != 0) NoteStoredContent();
                    resultTextOffset += storedTextLength;
                }

                static int DrawingOrder(DocxInlineItem drawing) => drawing switch
                {
                    DocxInlinePicture picture => picture.Image.SourceOrderInRun,
                    DocxInlineBox box => box.Box.SourceOrderInRun,
                    _ => throw new InvalidOperationException("Unexpected cached drawing item.")
                };

                void RetainCachedPayloadRevision(DocxRevisionInfo? payloadRevision)
                {
                    if (payloadRevision is not null && !ReferenceEquals(payloadRevision, revision) &&
                        !paragraphRevisions.Contains(payloadRevision, ReferenceEqualityComparer.Instance))
                        paragraphRevisions.Add(payloadRevision);
                }
            }

            bool hasSource;
            if (hasCachedResult && ReadSimpleFieldLink(field, instruction,
                insideComplexField: CurrentComplexField() is not null, cancellationToken) is { } destination)
            {
                hasSource = AddHyperlinkContainer(field, revision, AddInlineContainerChild, GetInlineItemCount,
                    ref sourceRunIndex, runs, hyperlinkSpans, relationships, destination);
            }
            else
            {
                hasSource = false;
                foreach (XElement fieldChild in field.Elements())
                    hasSource |= AddInlineContainerChild(fieldChild, revision);
            }

            AddFieldReference(
                kind,
                DocxFieldSourceKind.Simple,
                instruction,
                placeholder,
                fieldSourceRunIndex,
                fieldTextRunIndex,
                fieldTextLengthStart,
                hasCachedResult,
                rendersCachedResult: hasCachedResult, usesPlaceholder: false, hasSeparate: false, nestingDepth: 0, instructionRunCount: 0, resultRunCount: 0,
                fieldReferences: fieldReferences,
                runs: runs,
                // A dynamic simple field reaches the stored-result branch only when locked.
                hasClosedLockedResult: true,
                canUpdateSectionPages: complexFieldStack.Count == 0 &&
                    !OoxBoolean.IsTrue((string?)field.Attribute(WordprocessingNamespace + "fldLock")));
            // Stored results own their parsed children. Empty/annotation-only
            // results keep field metadata without claiming neighboring ink.
            return hasSource;
        }

        DocxListLabel? ResolveParagraphListLabel()
        {
            var label = CreateListLabel(sourceNumbering, paragraphProperties, numbering, numberingCounters, styles, paragraphStyleId, tableCellStyle, paragraphMarkRun,
                DocxMarkupContext.FromMode(markupMode).AppliesInlineRevisionStyle,
                originalNumberingIncluded, numberingMarkInsertion, resolvedParagraph.RightToLeft == true);
            // A marker without its own paragraph/mark revision owns the resolved
            // paragraph color, not the first text run's authored or review ink.
            // Word inherits underline only from the numbering level. Keep the
            // separately qualified marker-revision path and other decorations.
            if (label is null || runs.Count == 0 || !knownNumberingMark || numberingMarkInsertion is not null ||
                (unmarkedListTextStyle is { } captured && captured.SourceRunIndex != runs[0].SourceRunIndex)) return label;
            return label with
            {
                DecorationSource = (unmarkedListTextStyle ?? runs[0]) with
                {
                    ColorHex = paragraphMarkRun.ColorHex,
                    Underline = false,
                    UnderlineValue = null,
                    UnderlineColorHex = null,
                    Revision = null,
                    Revisions = []
                }
            };
        }

        void CaptureUnmarkedListTextStyle(string text, DocxResolvedRunProperties properties,
            DocxRunStyleResolution resolution, int index, DocxRevisionInfo? revision)
        {
            // An enclosing paragraph revision also owns its marker. Only text-
            // scoped decoration is excluded from an otherwise unchanged label.
            if (runs.Count != 0 || text.Length == 0 || revision is null || paragraphMarkRevisions.Count != 0 ||
                ReferenceEquals(revision, inheritedRevision))
                return;
            bool complexScript = DocxScriptClassifier.IsComplexScriptRune(text.EnumerateRunes().First().Value);
            unmarkedListTextStyle = CreateResolvedTextRun(string.Empty, properties, resolution,
                complexScript, index, 0, null, null);
        }

        void AddFieldPlaceholderRun(XElement run, string text, int sourceRunIndex, DocxRevisionInfo? revision,
            DocxFieldKind placeholderKind, DocxCounterFormat? counterFormat)
        {
            XElement? runProperties = run.Element(WordprocessingNamespace + "rPr");
            string? characterStyleId = ReadCharacterStyleId(run);
            DocxResolvedRunProperties resolvedRun = ResolveRunProperties(
                runProperties,
                paragraphStyleId,
                characterStyleId,
                styles,
                tableCellStyle?.Run,
                out DocxRunStyleResolution runStyleResolution);
            IReadOnlyList<DocxRevisionInfo> runRevisions = ReadRunPropertyChangeRevisions(runProperties,
                paragraphStyleId, characterStyleId, styles, tableCellStyle?.Run, resolvedRun);
            AddRevisions(paragraphRevisions, runRevisions);
            CaptureUnmarkedListTextStyle(text, resolvedRun, runStyleResolution, sourceRunIndex, revision);
            runs.Add(CreateResolvedTextRun(DocxTextRun.ResolveDisplayText(text, resolvedRun.AllCaps == true),
                ApplyMarkupRevisionStyle(resolvedRun, revision, markupMode), runStyleResolution, complexScript: false,
                sourceRunIndex, sourceTextOffsetInRun: 0, revision, MergeRevisionLists(revision, runRevisions), placeholderKind)
                with { CounterFormat = counterFormat });
        }

        void AddParagraphRun(XElement run, DocxRevisionInfo? revision)
        {
            int firstRun = runs.Count;
            int firstDrawingPosition = drawingTextPositions?.Count ?? 0;
            int firstReference = inlineReferences.Count;
            int firstImage = images.Count;
            int currentSourceRunIndex = sourceRunIndex;
            int firstBox = inlineTextBoxes.Count;
            XElement? runProperties = run.Element(WordprocessingNamespace + "rPr");
            string? characterStyleId = ReadCharacterStyleId(run);
            DocxResolvedRunProperties resolvedRun = ResolveRunProperties(
                runProperties, paragraphStyleId, characterStyleId, styles, tableCellStyle?.Run,
                out DocxRunStyleResolution runStyleResolution);
            IReadOnlyList<DocxRevisionInfo> runRevisions = ReadRunPropertyChangeRevisions(runProperties,
                paragraphStyleId, characterStyleId, styles, tableCellStyle?.Run, resolvedRun);
            AddRevisions(paragraphRevisions, runRevisions);
            IReadOnlyList<DocxRevisionInfo> effectiveRevisions = MergeRevisionLists(revision, runRevisions);
            if (resolvedRun.Hidden != true && run.Element(WordprocessingNamespace + "ruby") is not null)
            {
                AddRubyBaseRuns(run, revision);
                if (sourceRunIndex == currentSourceRunIndex) sourceRunIndex++;
                RetainNonRenderingRunOwner(currentSourceRunIndex, runRevisions);
                return;
            }
            if (resolvedRun.Hidden != true && SplitVmlTextBoxRun(run) is { } pieces)
            {
                foreach (XElement piece in pieces)
                {
                    if (piece.Name == WordprocessingNamespace + "txbxContent")
                        AddVmlTextBoxContent(piece, revision);
                    else
                        AddParagraphRun(piece, revision);
                }
                if (sourceRunIndex == currentSourceRunIndex) sourceRunIndex++;
                RetainNonRenderingRunOwner(currentSourceRunIndex, runRevisions);
                return;
            }
            string text = ReadRunText(run, cancellationToken);
            // Record authored picture children before processing field boundaries.
            bool hasComplexFieldMarkup = run.Elements().Any(IsComplexFieldMarkupElement);
            HashSet<XElement>? fieldPictureChildren = null;
            RunDrawings runDrawings = ReadRunDrawings(run, currentSourceRunIndex, resolvedRun, revision,
                hasComplexFieldMarkup ? RecordPictureChild : null,
                reportUnsupportedInlineRectangleEffect is not null && !hasComplexFieldMarkup && CurrentComplexField() is null
                    ? reportUnsupportedInlineRectangleEffect : null);
            if (runDrawings.TextBoxes.Count != 0) EnsureInlineContent();
            if (resolvedRun.Hidden != true && revision is null && !hasComplexFieldMarkup && CurrentComplexField() is null &&
                ReferenceEquals(run.Parent, paragraph) && paragraph.Parent?.Name == WordprocessingNamespace + "body" &&
                ReadInlineDiagramFootprint(run) is { } candidateFootprint)
            {
                diagramFootprint = candidateFootprint;
                diagramFootprintCount++;
            }
            sourceRunIndex++;
            CaptureUnmarkedListTextStyle(text, resolvedRun, runStyleResolution, currentSourceRunIndex, revision);
            resolvedRun = ApplyMarkupRevisionStyle(resolvedRun, revision, markupMode);
            if (vmlTextBoxFill is not null && resolvedRun is
                { ShadingFillHex: null, ShadingValue: null, ShadingColor: null })
            {
                resolvedRun = resolvedRun with { ShadingFillHex = vmlTextBoxFill };
            }
            // Content revisions need a painted or known nonprinting source.
            // Unknown objects cannot discharge an insertion through an empty run.
            // Run-formatting metadata is retained independently at publication.
            if (revision is not null && text.Length == 0 && (resolvedRun.Hidden == true || run.Elements().All(child =>
                child.Name == WordprocessingNamespace + "rPr" || IsComplexFieldMarkupElement(child) ||
                (child.Name == WordprocessingNamespace + "t" || child.Name == WordprocessingNamespace + "delText") && child.Value.Length == 0 ||
                tableCellStyle is not null && child.Name == WordprocessingNamespace + "br" && IsPageOrColumnBreak(child))))
            {
                RetainNonRenderingRunOwner(currentSourceRunIndex, effectiveRevisions);
            }

            if (hasComplexFieldMarkup)
            {
                runDrawings = AddOrderedRunContent(
                    run,
                    currentSourceRunIndex,
                    resolvedRun,
                    runStyleResolution,
                    revision,
                    effectiveRevisions,
                    runDrawings,
                    fieldPictureChildren);
                PublishRun(runDrawings);
                return;
            }

            if (runDrawings.Pictures.Count != 0 || runDrawings.TextBoxes.Count != 0)
                ExcludeComplexRefBookmark();

            // Nontext children delimit the text before and after their
            // source position, even when they share one formatted run.
            if (run.Elements().Any(child => IsInlineReferenceElement(child) || child.Annotation<AutomaticNoteStoryMarker>() is not null ||
                    child.Name == WordprocessingNamespace + "drawing" || child.Name == WordprocessingNamespace + "pict" ||
                    child.Name == WordprocessingNamespace + "sym" || child.Name == WordprocessingNamespace + "pgNum"))
            {
                runDrawings = AddOrderedRunContent(run, currentSourceRunIndex, resolvedRun, runStyleResolution, revision, effectiveRevisions,
                    runDrawings);
            }
            else if (text.Length != 0)
            {
                AddParagraphDisplayText(text, currentSourceRunIndex, sourceTextOffset: 0, resolvedRun, runStyleResolution, revision, effectiveRevisions,
                    sourceHasClearBreak: text.Contains('\n') && run.Elements().Any(IsClearTextWrappingBreak));
                AddInlineReferences(run, currentSourceRunIndex, resolvedRun, runStyleResolution, emitDisplayRuns: false, revision, effectiveRevisions);
            }
            else
            {
                AddInlineReferences(run, currentSourceRunIndex, resolvedRun, runStyleResolution, emitDisplayRuns: false, revision, effectiveRevisions);
            }

            if (runDrawings.Pictures.Count != 0) RecordComplexFieldResult();
            PublishRun(runDrawings);

            void RecordPictureChild(XElement source)
            {
                XElement child = source.AncestorsAndSelf().First(element => element.Parent == run);
                (fieldPictureChildren ??= []).Add(child);
            }

            void PublishRun(RunDrawings drawings)
            {
                if (runs.Count == firstRun + 1 && complexFieldStack.Count == 0 &&
                    resolvedParagraph.RightToLeft != true && effectiveRevisions.Count == 0 &&
                    runProperties?.Element(WordprocessingNamespace + "fitText") is { } fit &&
                    DocxRunFitSpec.Read(fit, WordprocessingNamespace) is { } spec &&
                    ReferenceEquals(DocxSourceXml.FindStoredSourceOwner(run, cancellationToken), paragraph) &&
                    DocxSourceXml.FindStoredSourceOwner(paragraph, cancellationToken, inlineContent: false)?.Name ==
                        WordprocessingNamespace + "body" &&
                    run.Elements().All(child => child.Name == WordprocessingNamespace + "rPr" ||
                        child.Name == WordprocessingNamespace + "t"))
                {
                    runs[firstRun] = runs[firstRun] with { FitText = spec };
                }
                IReadOnlyList<DocxInlineImage> pictures = drawings.Pictures;
                inlineTextBoxes.AddRange(drawings.TextBoxes);
                if (inlineReferences.Count > firstReference &&
                    inlineReferences.Skip(firstReference).Any(reference => reference.CustomMarkText is not null))
                {
                    var owners = DocxCustomNoteMarkerOwners.IndexSourceRuns(runs.GetRange(firstRun, runs.Count - firstRun), cancellationToken);
                    foreach (var reference in inlineReferences.Skip(firstReference))
                        if (reference.SourceRunIndex == currentSourceRunIndex &&
                            DocxCustomNoteMarkerOwners.TryGetSourceRun(reference, owners, out var marker))
                        {
                            int index = runs.IndexOf(marker, firstRun);
                            if (index < 0) continue;
                            var marked = marker with { LiteralNoteMarkerOffset = reference.TextOffsetInRun };
                            runs[index] = marked;
                            owners[(marker.SourceRunIndex, marker.SourceTextOffsetInRun)] = marked;
                        }
                }
                if (pictures.Count != 0)
                {
                    if (revision?.Kind != DocxRevisionKind.Insertion) images.AddRange(pictures);
                    else
                    {
                        var style = runs.Count > firstRun ? runs[firstRun] : CreateResolvedTextRun(string.Empty,
                            resolvedRun, runStyleResolution, false, currentSourceRunIndex, 0, revision, effectiveRevisions);
                        foreach (var image in pictures)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            images.Add(image with { SourceRunStyle = style });
                        }
                    }
                }
                // Formatting belongs to the parsed run regardless of its payload.
                // Retain it after cached-result handling, which may already own
                // the complete revision set for this same source run.
                if (text.Length == 0) RetainNonRenderingRunOwner(currentSourceRunIndex, runRevisions);
                PublishInlineRunItems(firstRun, firstImage, firstBox, firstDrawingPosition);
            }
        }

        void AddRubyBaseRuns(XElement run, DocxRevisionInfo? revision)
        {
            // The base owns its runs and markup. Only the surrounding text uses
            // the outer run's formatting. The phonetic annotation is omitted.
            var fragment = new List<XElement>();
            foreach (XElement child in run.Elements())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (child.Name == WordprocessingNamespace + "rPr") continue;
                if (child.Name == WordprocessingNamespace + "ruby")
                {
                    FlushFragment();
                    if (child.Element(WordprocessingNamespace + "rubyBase") is { } rubyBase)
                        AddVisibleRunContainer(rubyBase, revision);
                }
                else
                {
                    fragment.Add(child);
                }
            }
            FlushFragment();

            void FlushFragment()
            {
                if (fragment.Count != 0) AddParagraphRun(CopyRunFragment(run, fragment), revision);
            }
        }

        RunDrawings ReadRunDrawings(XElement run, int index, DocxResolvedRunProperties properties, DocxRevisionInfo? revision,
            Action<XElement>? recordPictureSource = null, Action? reportRectangleEffect = null)
        {
            if (properties.Hidden != true)
            {
                if (horizontalRule is null && CurrentComplexField() is null &&
                    run.Element(WordprocessingNamespace + "pict")?.Element(VmlNamespace + "rect") is { } shape)
                    horizontalRule = ReadVmlHorizontalRuleShape(shape, cancellationToken);
                return ReadInlineDrawings(run, styles, numbering, documentSettings, package, relationships,
                    markupMode, revision, cancellationToken, index, properties.BaselinePositionPoints.GetValueOrDefault(),
                    recordPictureSource, reportRectangleEffect);
            }
            foreach (var inline in EnumerateRunOwnedDrawings(run, WordprocessingDrawingNamespace + "inline", cancellationToken))
                hiddenDrawingEquationSourceCount += InspectEquationSources(inline, markupMode, cancellationToken).Count;
            foreach (var textBox in EnumerateRunOwnedDrawings(run, VmlNamespace + "textbox", cancellationToken))
                hiddenDrawingEquationSourceCount += InspectEquationSources(textBox, markupMode, cancellationToken).Count;
            return new RunDrawings([], [], null);
        }

        IEnumerable<XElement>? SplitVmlTextBoxRun(XElement run)
        {
            if (run.Element(WordprocessingNamespace + "pict") is null) return null;
            var textBoxes = EnumerateRunOwnedDrawings(run, VmlNamespace + "textbox", cancellationToken)
                .Where(box => box.Ancestors(WordprocessingNamespace + "pict").Any(pict => ReferenceEquals(pict.Parent, run)))
                .ToLookup(box => box.Ancestors().First(owner => owner.Parent?.Name == WordprocessingNamespace + "pict" && ReferenceEquals(owner.Parent.Parent, run)));
            return textBoxes.Count == 0 ? null : Split();

            IEnumerable<XElement> Split()
            {
                // Split only at VML stories. Ordinary runs and the computed-field
                // drawing path keep their own decisions about the other children.
                var fragment = new List<XElement>();
                foreach (var child in run.Elements())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (child.Name == WordprocessingNamespace + "rPr") continue;
                    if (child.Name != WordprocessingNamespace + "pict") { fragment.Add(child); continue; }
                    foreach (var shape in child.Elements())
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (!textBoxes.Contains(shape))
                        {
                            fragment.Add(new XElement(child.Name, child.Attributes(), new XElement(shape)));
                            continue;
                        }
                        if (fragment.Count != 0) yield return CopyRunFragment(run, fragment);
                        foreach (var box in textBoxes[shape])
                        foreach (var content in box.Elements(WordprocessingNamespace + "txbxContent"))
                            yield return content;
                    }
                }
                if (fragment.Count != 0) yield return CopyRunFragment(run, fragment);
            }
        }

        XElement CopyRunFragment(XElement run, List<XElement> fragment)
        {
            var view = new XElement(run.Name, run.Attributes(),
                run.Element(WordprocessingNamespace + "rPr") is { } properties ? new XElement(properties) : null);
            foreach (var source in fragment)
            {
                var copy = new XElement(source);
                if (source.Annotation<AutomaticNoteStoryMarker>() is { } marker) copy.AddAnnotation(marker);
                // A detached fragment has no original story to supply its field projection.
                if (source.Name == WordprocessingNamespace + "fldChar" &&
                    FindComplexFieldProjection(source) is { } projection) copy.AddAnnotation(projection);
                view.Add(copy);
            }
            fragment.Clear();
            return view;
        }

        void AddVmlTextBoxContent(XElement content, DocxRevisionInfo? revision)
        {
            ExcludeComplexRefBookmark();
            // The fallback shares placement with its anchor, but fields belong to the box story.
            var outerFields = complexFieldStack;
            string? outerFill = vmlTextBoxFill;
            complexFieldStack = [];
            vmlTextBoxFill = ReadGroupedVmlTextBoxFill(content);
            try
            {
                bool first = true;
                foreach (var nested in EnumerateBookmarkedBlocks(content.Elements(), markupMode, cancellationToken, revision))
                {
                    if (nested.Element.Name != WordprocessingNamespace + "p") continue;
                    if (!first) AddParagraphRun(new XElement(WordprocessingNamespace + "r", new XElement(WordprocessingNamespace + "br")), revision);
                    first = false;
                    if (nested.LeadingBookmarks is { } leading)
                    {
                        // The paragraph now starts within the enclosing flow.
                        int textOffset = RelativeRunTextOffset(runs, sourceRunIndex);
                        int inlineIndex = GetInlineItemCount();
                        foreach (var anchor in leading)
                        {
                            cancellationToken.ThrowIfCancellationRequested();
                            bookmarkAnchors.Add(anchor with { SourceRunIndex = sourceRunIndex,
                                TextRunIndex = runs.Count, TextOffset = textOffset, InlineItemIndex = inlineIndex });
                        }
                    }
                    var nestedParagraph = nested.Element;
                    var properties = nestedParagraph.Element(WordprocessingNamespace + "pPr");
                    if (nested.Revision is { } nestedRevision && nestedRevision != revision && !paragraphRevisions.Contains(nestedRevision))
                        paragraphRevisions.Add(nestedRevision);
                    AddRevisions(paragraphRevisions, ReadPropertyChangeRevisions(properties));
                    string? outerStyle = paragraphStyleId;
                    var outerCellStyle = tableCellStyle;
                    var outerListStyle = unmarkedListTextStyle;
                    try
                    {
                        // Textboxes own their run-style cascade, not the
                        // enclosing paragraph or table's formatting.
                        paragraphStyleId = ReadEffectiveParagraphStyleId(properties, styles);
                        tableCellStyle = null;
                        foreach (var item in nestedParagraph.Elements())
                            if (item.Name != WordprocessingNamespace + "pPr") AddInlineContainerChild(item, nested.Revision);
                    }
                    finally
                    {
                        paragraphStyleId = outerStyle;
                        tableCellStyle = outerCellStyle;
                        unmarkedListTextStyle = outerListStyle;
                    }
                }

                if (complexFieldStack.Count != 0)
                    FinalizeOpenComplexFields(continueInNextFragment: false);
            }
            finally
            {
                complexFieldStack = outerFields;
                vmlTextBoxFill = outerFill;
            }
        }

        void AddParagraphDisplayText(string text, int currentSourceRunIndex, int sourceTextOffset, DocxResolvedRunProperties resolvedRun,
            DocxRunStyleResolution runStyleResolution, DocxRevisionInfo? revision, IReadOnlyList<DocxRevisionInfo> effectiveRevisions,
            bool sourceHasClearBreak = false, bool pageNumberBlock = false)
        {
            if (text.Length == 0)
            {
                return;
            }

            string displayText = DocxTextRun.ResolveDisplayText(text, resolvedRun.AllCaps == true);
            DocxComplexFieldState[] resultFields = ActiveComplexResultFields();
            if (resultFields.Length != 0)
            {
                int activeFieldTextRunIndex = runs.Count;
                int activeFieldTextLengthStart = runs.Sum(run => run.Text.Length);
                foreach (DocxComplexFieldState field in resultFields)
                {
                    field.HasCachedResult = true;
                    field.EnsureTextSpan(activeFieldTextRunIndex, activeFieldTextLengthStart);
                }
            }

            // A computed result replaces its cached text, regardless of its
            // spelling or run boundaries. Pictures keep their separate source
            // ownership.
            if (complexFieldStack is [{ SuppressInstructionOperandPaint: true }, ..] ||
                resultFields.Any(field => field.PlaceholderEmitted))
            {
                // Replacing cache text does not discard its actual revision
                // owner or make unrelated paragraph content unsupported.
                RetainNonRenderingRunOwner(currentSourceRunIndex, effectiveRevisions);
                return;
            }

            int runsBefore = runs.Count;
            if (characterMetrics.TrackingPoints != 0d && resolvedRun.SnapToGrid != false)
            {
                resolvedRun = resolvedRun with
                {
                    CharacterSpacingPoints = (resolvedRun.CharacterSpacingPoints ?? 0d) + characterMetrics.TrackingPoints
                };
            }
            if (pageNumberBlock)
            {
                runs.Add(CreateResolvedTextRun(displayText, resolvedRun, runStyleResolution, complexScript: false,
                    currentSourceRunIndex, sourceTextOffset, revision, effectiveRevisions, DocxFieldKind.Page)
                    with { CounterFormat = DocxCounterFormat.Decimal });
                fieldReferences.Add(new DocxFieldReference(DocxFieldKind.Page, DocxFieldSourceKind.PageNumberBlock,
                    null, text, currentSourceRunIndex, runsBefore, 1, displayText.Length)
                {
                    UsesPlaceholder = true,
                    NestingDepth = complexFieldStack.Count
                });
            }
            else
                AddResolvedTextRuns(runs, displayText, resolvedRun, runStyleResolution, currentSourceRunIndex, sourceTextOffset, revision, effectiveRevisions);
            int addedRuns = runs.Count - runsBefore;
            if (sourceHasClearBreak && addedRuns != 0 && resolvedRun.Hidden != true)
                hasClearTextWrappingBreak = true;
            foreach (DocxComplexFieldState field in resultFields)
            {
                field.RendersCachedResult = true;
                field.ResultRunCount += addedRuns;
            }
        }

        void RetainNonRenderingRunOwner(int index, IReadOnlyList<DocxRevisionInfo> revisions)
        {
            if (revisions.Count == 0 || nonRenderingRunOwners is { Count: > 0 } &&
                nonRenderingRunOwners[^1].SourceRunIndex == index) return;
            (nonRenderingRunOwners ??= []).Add(new(index, revisions));
        }

        RunDrawings AddOrderedRunContent(
            XElement run,
            int currentSourceRunIndex,
            DocxResolvedRunProperties resolvedRun,
            DocxRunStyleResolution runStyleResolution,
            DocxRevisionInfo? revision,
            IReadOnlyList<DocxRevisionInfo> revisions,
            RunDrawings drawings,
            IReadOnlySet<XElement>? fieldPictureChildren = null)
        {
            var positions = drawings.Positions;
            int[]? drawingTextOffsets = null;
            int childIndex = 0;
            int textOffset = 0;
            bool atLeadingSource = contentSourcePosition == 0;
            foreach (XElement child in run.Elements())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (child.Name == WordprocessingNamespace + "drawing" &&
                    child.Element(WordprocessingDrawingNamespace + "anchor") is { } hiddenAnchor &&
                    IsHiddenFloatingDrawingPayload(hiddenAnchor) &&
                    !child.Elements().Any(element => element != hiddenAnchor))
                {
                    childIndex++;
                    continue;
                }

                bool fieldPicture = fieldPictureChildren?.Contains(child) == true;
                if (fieldPicture) RecordComplexFieldResult();
                DocxComplexFieldState? field = CurrentComplexField();
                if (field?.RefBookmarkBegin is not null && (fieldPicture || IsNonTextFieldLinkResult(child)))
                    field.RefBookmarkBegin = null;
                if (resolvedRun.Hidden != true &&
                    child.Name == WordprocessingNamespace + "drawing" &&
                    child.Element(WordprocessingDrawingNamespace + "anchor") is { } anchor &&
                    RecordsDrawingSourcePosition(anchor, cancellationToken) &&
                    (field is null || complexFieldStack.All(item => item is { InResult: true, HasLockedResult: true })))
                {
                    if (anchor.Annotation<DocxDrawingTextSource>() is not { } source)
                    {
                        source = new DocxDrawingTextSource();
                        anchor.AddAnnotation(source);
                    }
                    var order = (positions ??= ReadRunInlinePositions(run, cancellationToken))[anchor].Order;
                    (drawingTextPositions ??= []).Add(new(source, currentSourceRunIndex, textOffset, order, atLeadingSource));
                }
                atLeadingSource &= child.Name == WordprocessingNamespace + "rPr";
                bool isInstructionText = IsFieldInstructionText(child);
                // Outside a complex field's code region, instruction text follows the ordinary text rules.
                bool pageNumberBlock = child.Name == WordprocessingNamespace + "pgNum";
                string childText = pageNumberBlock && field is { InResult: false } ? string.Empty :
                    ReadRunTextChild(child, cancellationToken, includeInstructionText: field is not { InResult: false });
                if (child.Name == WordprocessingNamespace + "fldChar")
                {
                    var position = field?.PendingPlaceholder is { SourceRunIndex: < 0 }
                        ? (Offset: textOffset, (positions ??= ReadRunInlinePositions(run, cancellationToken))[child].Order)
                        : (Offset: 0, Order: 0);
                    ApplyComplexFieldChar(child, currentSourceRunIndex, position, revision);
                }
                else if (isInstructionText && field is { InResult: false })
                {
                    if (IncludesFieldInstruction(child, field.UsesOriginalInstruction, revision?.Kind is
                        DocxRevisionKind.Insertion or DocxRevisionKind.MoveTo))
                    {
                        var position = (positions ??= ReadRunInlinePositions(run, cancellationToken))[child];
                        AddComplexFieldInstruction(field, child, currentSourceRunIndex, textOffset, position.Order,
                            resolvedRun, runStyleResolution, revision, revisions);
                    }
                }
                else if (IsInlineReferenceElement(child))
                {
                    var position = (positions ??= ReadRunInlinePositions(run, cancellationToken))[child];
                    AddOrderedInlineReference(child, currentSourceRunIndex, childIndex, textOffset, resolvedRun,
                        runStyleResolution, revision, revisions, position.Order,
                        retainCustomMark: HasReplacingFieldResult(complexFieldStack.Count));
                }
                else
                {
                    if (childText.Length != 0)
                    {
                        // The drawing scan knows source order before field parsing
                        // establishes which instruction elements carry literal text.
                        if (isInstructionText && drawings.Positions is { } drawingPositions)
                        {
                            drawingTextOffsets ??= new int[drawingPositions.Count];
                            drawingTextOffsets[drawingPositions[child].Order] += childText.Length;
                        }
                        var childProperties = child.Name == WordprocessingNamespace + "sym" &&
                            TryReadSymbol(child, out string? font, out _)
                            ? ApplySymbolFont(resolvedRun, font)
                            : resolvedRun;
                        int markerRunsBefore = runs.Count;
                        AddParagraphDisplayText(
                            childText,
                            currentSourceRunIndex,
                            textOffset,
                            childProperties,
                            runStyleResolution,
                            revision,
                            revisions,
                            sourceHasClearBreak: IsClearTextWrappingBreak(child),
                            pageNumberBlock: pageNumberBlock);
                        RetainAutomaticNoteStoryMarker(child, markerRunsBefore);
                    }
                }

                textOffset += childText.Length;
                childIndex++;
            }

            if (drawingTextOffsets is null) return drawings;

            for (int index = 1; index < drawingTextOffsets.Length; index++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                drawingTextOffsets[index] += drawingTextOffsets[index - 1];
            }
            return new RunDrawings(
                drawings.Pictures.Select(picture => picture with
                {
                    SourceTextOffsetInRun = picture.SourceTextOffsetInRun + drawingTextOffsets[picture.SourceOrderInRun]
                }).ToArray(),
                drawings.TextBoxes.Select(box => box with
                {
                    SourceTextOffsetInRun = box.SourceTextOffsetInRun + drawingTextOffsets[box.SourceOrderInRun]
                }).ToArray(), drawings.Positions);
        }

        ComplexFieldProjection? FindComplexFieldProjection(XElement fieldChar) =>
            fieldChar.Annotation<ComplexFieldProjection>() ??
            (DocxSourceXml.FindFieldFlowOwner(fieldChar) is { } owner
                ? ReadComplexFieldFlow(owner, markupMode, cancellationToken).Projections.GetValueOrDefault(fieldChar)
                : null);

        void ApplyComplexFieldChar(XElement fieldChar, int currentSourceRunIndex, (int Offset, int Order) position,
            DocxRevisionInfo? revision)
        {
            string? fieldCharType = (string?)fieldChar.Attribute(WordprocessingNamespace + "fldCharType");
            if (string.Equals(fieldCharType, "begin", StringComparison.OrdinalIgnoreCase))
            {
                // Nested fields keep their own results, including when they
                // complete before the enclosing REF's instruction boundary.
                ExcludeComplexRefBookmark();
                var projection = FindComplexFieldProjection(fieldChar);
                complexFieldStack.Add(new DocxComplexFieldState(
                    currentSourceRunIndex,
                    runs.Count,
                    runs.Sum(run => run.Text.Length),
                    complexFieldStack.Count,
                    OoxBoolean.IsTrue((string?)fieldChar.Attribute(WordprocessingNamespace + "fldLock")),
                    projection?.Unclosed == true,
                    UsesOriginalFieldInstruction(markupMode, revision?.Kind == DocxRevisionKind.Deletion),
                    projection?.Format)
                {
                    RefBookmarkBegin = complexFieldStack.Count == 0 ? fieldChar : null,
                    SuppressInstructionOperandPaint = projection?.SuppressInstructionOperandPaint == true
                });
                return;
            }

            if (string.Equals(fieldCharType, "separate", StringComparison.OrdinalIgnoreCase))
            {
                DocxComplexFieldState? field = CurrentComplexField();
                if (field is not null)
                {
                    EmitPendingFieldPlaceholder(field, currentSourceRunIndex, position.Offset, position.Order);
                    field.LinkResult = null;
                    if (!field.HasSeparate && field.NestingDepth == 0 && !field.PlaceholderEmitted)
                    {
                        string instruction = field.Instruction.ToString();
                        FieldLink? hyperlink = ReadHyperlinkField(instruction);
                        FieldLink? destination = hyperlink;
                        if (hyperlink is not null && HasEnclosingFieldLinkOwner(fieldChar, cancellationToken, includeSimpleField: false))
                            destination = null;
                        if (destination is null && field.RefBookmarkBegin is { } begin &&
                            ReadCrossReferenceFieldBookmark(instruction) is { } target &&
                            HasIndependentComplexBookmarkOwner(begin, fieldChar, cancellationToken))
                            destination = new FieldLink(target);
                        if (destination is { } link)
                        {
                            bool startsAtRunBoundary = fieldChar.ElementsBeforeSelf()
                                .All(child => child.Name == WordprocessingNamespace + "rPr");
                            field.LinkResult = (link, currentSourceRunIndex, startsAtRunBoundary,
                                runs.Count, hyperlinkSpans.Count, fieldReferences.Count, IsRef: hyperlink is null);
                        }
                    }
                    field.HasSeparate = true;
                    field.InResult = true;
                    field.EnsureTextSpan(runs.Count, runs.Sum(run => run.Text.Length));
                }

                return;
            }

            if (string.Equals(fieldCharType, "end", StringComparison.OrdinalIgnoreCase))
            {
                DocxComplexFieldState? field = CurrentComplexField();
                if (field is null)
                {
                    return;
                }

                EmitPendingFieldPlaceholder(field, currentSourceRunIndex, position.Offset, position.Order);
                complexFieldStack.RemoveAt(complexFieldStack.Count - 1);
                AddComplexLinkResult(field, fieldChar, currentSourceRunIndex);
                AddComplexFieldReference(field, null, null, hasClosedLockedResult:
                    field.HasLockedResult && field.HasSeparate && field.NestingDepth == 0 &&
                    !field.BeganInPreviousFragment && field.ResultRunCount == 0,
                    canUpdateSectionPages: !field.PreserveStoredResult && field.HasSeparate &&
                        field.NestingDepth == 0 && !field.BeganInPreviousFragment && field.ResultRunCount == 1);
            }
        }

        void AddComplexLinkResult(DocxComplexFieldState field, XElement endMarker, int endRun)
        {
            if (field.LinkResult is not { } result || field.ResultRunCount == 0 ||
                field.PublishedReference is not null || hyperlinkSpans.Count != result.LinkCount ||
                fieldReferences.Count != result.FieldCount || runs.Count - result.FirstTextRun != field.ResultRunCount)
                return;

            // Text links cover complete source runs. A packed boundary may
            // share the label run only when no other run content lies beyond it.
            int first = runs[result.FirstTextRun].SourceRunIndex;
            int last = runs[^1].SourceRunIndex;
            if (first < result.SeparatorRun || last > endRun ||
                first == result.SeparatorRun && !result.StartsAtRunBoundary ||
                last == endRun && endMarker.ElementsAfterSelf().Any())
                return;
            if (result.IsRef && (field.RefBookmarkBegin is not { } begin ||
                !HasIndependentComplexBookmarkOwner(begin, endMarker, cancellationToken)))
                return;
            if (!result.IsRef && HasEnclosingFieldLinkOwner(endMarker, cancellationToken, includeSimpleField: false))
                return;
            AddHyperlinkSpan(endMarker, first, last - first + 1, result.FirstTextRun, field.ResultRunCount,
                null, null, hyperlinkSpans, relationships, destination: result.Destination);
        }

        void ExcludeComplexRefBookmark()
        {
            if (complexFieldStack.Count != 0) complexFieldStack[0].RefBookmarkBegin = null;
        }

        void FinalizeOpenComplexFields(bool continueInNextFragment)
        {
            int firstRun = runs.Count;
            for (int fieldIndex = complexFieldStack.Count - 1; fieldIndex >= 0; fieldIndex--)
            {
                DocxComplexFieldState field = complexFieldStack[fieldIndex];
                cancellationToken.ThrowIfCancellationRequested();
                if (continueInNextFragment)
                {
                    // Preserve the unfinished instruction. An emitted value or
                    // stored result already has a placement owner in this frame.
                    if (field.PublishedReference is null &&
                        (field.PlaceholderEmitted || field.RendersCachedResult))
                    {
                        AddComplexFieldReference(field, null, null);
                        field.PublishedReference = (fieldReferences, fieldReferences.Count - 1);
                    }
                    field.ContinueInNextFragment();
                    continue;
                }

                EmitPendingFieldPlaceholder(field, Math.Max(0, sourceRunIndex - 1));
                string instruction = field.Instruction.ToString();
                string? placeholder = ResolveFieldPlaceholder(instruction, field.PreserveStoredResult);
                if (field.PublishedReference is not null || placeholder is not null ||
                    field.HasSeparate && field.HasCachedResult)
                {
                    AddComplexFieldReference(field, instruction, placeholder);
                }
            }

            if (!continueInNextFragment) complexFieldStack.Clear();
            PublishInlineRunItems(firstRun, images.Count);
        }

        void AddComplexFieldReference(DocxComplexFieldState field, string? instruction, string? placeholder,
            bool hasClosedLockedResult = false, bool canUpdateSectionPages = false)
        {
            instruction ??= field.Instruction.ToString();
            if (field.PublishedReference is { } owner)
            {
                // Update source-wide facts on the existing reference. Its run
                // span still indexes the fragment that actually painted it.
                owner.References[owner.Index] = owner.References[owner.Index] with
                {
                    Instruction = instruction,
                    HasSeparate = field.HasSeparate,
                    HasCachedResult = field.HasCachedResult,
                    RendersCachedResult = field.RendersCachedResult,
                    CounterReplacedByOuterField = field.CounterReplacedByOuterField,
                    InstructionRunCount = field.InstructionRunCount
                };
                return;
            }

            placeholder ??= ResolveFieldPlaceholder(instruction, field.PreserveStoredResult);
            int textRunIndex = field.ResultRunCount == 0 && !field.PlaceholderEmitted
                ? runs.Count
                : field.TextRunIndex;
            int textLengthStart = field.ResultRunCount == 0 && !field.PlaceholderEmitted
                ? runs.Sum(run => run.Text.Length)
                : field.TextLengthStart;
            AddFieldReference(
                ResolveFieldKind(instruction),
                DocxFieldSourceKind.ComplexInstruction,
                instruction,
                placeholder,
                field.InstructionSourceRunIndex >= 0 ? field.InstructionSourceRunIndex : field.SourceRunIndex,
                textRunIndex,
                textLengthStart,
                field.HasCachedResult,
                field.RendersCachedResult,
                field.PlaceholderEmitted,
                field.HasSeparate,
                field.NestingDepth,
                field.InstructionRunCount,
                field.ResultRunCount,
                fieldReferences: fieldReferences,
                runs: runs,
                counterReplacedByOuterField: field.CounterReplacedByOuterField,
                hasClosedLockedResult: hasClosedLockedResult, canUpdateSectionPages: canUpdateSectionPages);
        }

        void AddComplexFieldInstruction(
            DocxComplexFieldState field,
            XElement instruction,
            int currentSourceRunIndex,
            int sourceTextOffset,
            int sourceDrawingIndex,
            DocxResolvedRunProperties resolvedRun,
            DocxRunStyleResolution runStyleResolution,
            DocxRevisionInfo? revision,
            IReadOnlyList<DocxRevisionInfo> revisions)
        {
            string instructionText = (string?)instruction ?? string.Empty;
            if (field.InstructionSourceRunIndex < 0)
            {
                field.InstructionSourceRunIndex = currentSourceRunIndex;
            }

            field.Instruction.Append(instructionText);
            field.InstructionRunCount++;
            string? fieldPlaceholder = ResolveFieldPlaceholder(field.Instruction.ToString(), field.PreserveStoredResult);
            if (!field.PlaceholderEmitted)
            {
                // A run boundary does not finish the opcode: PAGE + REF is
                // PAGEREF. Keep the original formatting/source owner pending
                // until a delimiter or a field boundary confirms the name.
                if (fieldPlaceholder is null) field.PendingPlaceholder = null;
                else
                {
                    field.PendingPlaceholder ??= CreateResolvedTextRun(fieldPlaceholder, resolvedRun,
                        runStyleResolution, false, currentSourceRunIndex, sourceTextOffset, revision, revisions,
                        ResolveFieldKind(field.Instruction.ToString()))
                        with { SourceDrawingIndexInRun = sourceDrawingIndex, CounterFormat = field.CounterFormat };
                    if (ResolveFieldPlaceholder(field.Instruction.ToString(), field.PreserveStoredResult,
                        requireOpcodeTerminator: true) is not null)
                        EmitPendingFieldPlaceholder(field, currentSourceRunIndex, sourceTextOffset, sourceDrawingIndex);
                }
            }
        }

        void EmitPendingFieldPlaceholder(DocxComplexFieldState field, int currentSourceRunIndex, int offset = 0, int order = 0)
        {
            if (field.PendingPlaceholder is not { } pending) return;
            field.PendingPlaceholder = null;
            if (HasReplacingFieldResult(field.NestingDepth))
            {
                field.CounterReplacedByOuterField = true;
                return;
            }
            if (pending.SourceRunIndex < 0)
            {
                pending = pending with
                {
                    SourceRunIndex = currentSourceRunIndex,
                    SourceTextOffsetInRun = offset,
                    SourceDrawingIndexInRun = order
                };
                if (field.InstructionSourceRunIndex < 0) field.InstructionSourceRunIndex = currentSourceRunIndex;
            }
            field.EnsureTextSpan(runs.Count, runs.Sum(run => run.Text.Length));
            runs.Add(pending);
            field.ResultRunCount++;
            field.PlaceholderEmitted = true;
        }

        // Computed results own their replacement text, including nested counters.
        // Stored fields and the separate drawing path retain their existing owners.
        bool HasReplacingFieldResult(int ancestorCount)
        {
            for (int index = ancestorCount - 1; index >= 0; index--)
            {
                if (complexFieldStack[index] is { InResult: true, PlaceholderEmitted: true } or
                    { SuppressInstructionOperandPaint: true })
                    return true;
            }
            return false;
        }

        void RecordComplexFieldResult()
        {
            foreach (var field in complexFieldStack)
            {
                if (!field.InResult) continue;
                field.HasCachedResult = true;
                // Computed counters keep their existing replacement owner.
                if (!field.PlaceholderEmitted) field.RendersCachedResult = true;
            }
        }

        DocxComplexFieldState? CurrentComplexField()
        {
            return complexFieldStack.Count == 0 ? null : complexFieldStack[^1];
        }

        DocxComplexFieldState[] ActiveComplexResultFields()
        {
            return complexFieldStack
                .Where(field => field.InResult)
                .ToArray();
        }

        void RetainAutomaticNoteStoryMarker(XElement child, int runsBefore)
        {
            if (child.Annotation<AutomaticNoteStoryMarker>() is null) return;
            for (int i = runsBefore; i < runs.Count; i++)
                runs[i] = runs[i] with { IsAutomaticNoteStoryMarker = true };
        }

        void AddInlineReferences(
            XElement run,
            int currentSourceRunIndex,
            DocxResolvedRunProperties resolvedRun,
            DocxRunStyleResolution runStyleResolution,
            bool emitDisplayRuns,
            DocxRevisionInfo? revision,
            IReadOnlyList<DocxRevisionInfo> revisions)
        {
            int childIndex = 0;
            int textOffset = 0;
            foreach (XElement child in run.Elements())
            {
                AddInlineReference(child, currentSourceRunIndex, childIndex, textOffset, resolvedRun, runStyleResolution, emitDisplayRuns, revision, revisions,
                    inlineReferences: inlineReferences,
                    commentRanges: commentRanges,
                    openCommentRanges: openCommentRanges,
                    inlineReferenceCounters: inlineReferenceCounters,
                    documentSettings: documentSettings,
                    runs: runs, cancellationToken: cancellationToken);

                textOffset += ReadRunTextChild(child, cancellationToken).Length;
                childIndex++;
            }
        }

        void AddOrderedInlineReference(XElement child, int runIndex, int childIndex, int textOffset,
            DocxResolvedRunProperties style, DocxRunStyleResolution resolution, DocxRevisionInfo? revision,
            IReadOnlyList<DocxRevisionInfo> revisions, int drawingOrder, bool retainCustomMark) =>
            AddInlineReference(child, runIndex, childIndex, textOffset, style, resolution, emitDisplayRun: true,
                revision, revisions, inlineReferences, commentRanges, openCommentRanges,
                inlineReferenceCounters, documentSettings, runs, cancellationToken, drawingOrder, retainCustomMark,
                restoresDeletedText: markupMode == OoxPdfDocxMarkupMode.Original);

        static bool IsInlineReferenceElement(XElement element)
        {
            return ResolveInlineReferenceKind(element) is not null;
        }

    }

    private static string? ReadGroupedVmlTextBoxFill(XElement content)
    {
        // The grouped shape is flattened into text. Retain its own solid fill
        // under those runs so the authored foreground stays visible.
        XElement? shape = content.Parent?.Parent;
        if (shape is null || (shape.Name != VmlNamespace + "shape" && shape.Name != VmlNamespace + "rect") ||
            shape.Parent?.Name != VmlNamespace + "group" ||
            (string?)shape.Attribute("filled") is not (null or "t" or "true" or "1") ||
            shape.Element(VmlNamespace + "fill") is not null ||
            (string?)shape.Attribute("fillcolor") is not { Length: 4 or 7 } fill || fill[0] != '#' ||
            !RgbColor.TryParseCssColor(fill, out var color, out _))
        {
            return null;
        }

        // Office inherits the visibility of the enclosing VML groups.
        for (XElement? owner = shape; owner is not null && owner.Name.Namespace == VmlNamespace; owner = owner.Parent)
        {
            string? print = ((string?)owner.Attribute("print"))?.Trim();
            if (string.Equals(print, "f", StringComparison.OrdinalIgnoreCase) || OoxBoolean.IsOff(print)) return null;

            ReadOnlySpan<char> style = ((string?)owner.Attribute("style")).AsSpan();
            foreach (Range range in style.Split(';'))
            {
                ReadOnlySpan<char> property = style[range];
                int colon = property.IndexOf(':');
                if (colon >= 0 && property[..colon].Trim().Equals("visibility", StringComparison.OrdinalIgnoreCase) &&
                    property[(colon + 1)..].Trim().Equals("hidden", StringComparison.OrdinalIgnoreCase))
                {
                    return null;
                }
            }
        }

        return $"{color.Red:X2}{color.Green:X2}{color.Blue:X2}";
    }

    private static DocxBookmarkAnchor ReadBookmarkAnchor(
        XElement bookmarkStart,
        int sourceRunIndex,
        int textRunIndex,
        int textOffset,
        int? inlineItemIndex)
    {
        string? id = (string?)bookmarkStart.Attribute(WordprocessingNamespace + "id");
        return new DocxBookmarkAnchor(
            id,
            (string?)bookmarkStart.Attribute(WordprocessingNamespace + "name"),
            sourceRunIndex,
            textRunIndex,
            textOffset)
        {
            InlineItemIndex = inlineItemIndex,
            SourceOrder = DocxSourceXml.ReadBookmarkSourceOrder(bookmarkStart, id)
        };
    }

    // RV06: comment and bookmark markers sit between runs while consumers resolve offsets
    // run-relatively, so paragraph-absolute capture sums are relativized here.
    private static int RelativeRunTextOffset(List<DocxTextRun> runs, int sourceRunIndex)
    {
        int absoluteOffset = runs.Sum(run => run.Text.Length);
        int prefixLength = 0;
        foreach (DocxTextRun run in runs)
        {
            if (run.SourceRunIndex < 0 || run.SourceRunIndex >= sourceRunIndex)
            {
                continue;
            }

            prefixLength += run.Text.Length;
        }

        return System.Math.Max(0, absoluteOffset - prefixLength);
    }

    private static void AddCommentRangeStart(
        XElement rangeStart,
        List<DocxCommentRangeStart> openCommentRanges,
        int sourceRunIndex,
        List<DocxTextRun> runs,
        int inlineItemIndex,
        int? textOffset = null)
    {
        openCommentRanges.Add(new DocxCommentRangeStart(
            OoxXml.NormalizeDecimalId((string?)rangeStart.Attribute(WordprocessingNamespace + "id")),
            sourceRunIndex,
            textOffset ?? RelativeRunTextOffset(runs, sourceRunIndex))
        {
            InlineItemIndex = inlineItemIndex,
            FractionNumerator = rangeStart.Parent is { } parent && parent.Name == MathNamespace + "num" &&
                parent.Parent?.Name == MathNamespace + "f" ? parent : null
        });
    }

    private static void AddCommentRangeEnd(
        XElement rangeEnd,
        List<DocxCommentRangeStart> openCommentRanges,
        List<DocxCommentRange> commentRanges,
        int sourceRunIndex,
        List<DocxTextRun> runs,
        int inlineItemIndex,
        int? textOffset = null)
    {
        string? id = OoxXml.NormalizeDecimalId((string?)rangeEnd.Attribute(WordprocessingNamespace + "id"));
        int startIndex = openCommentRanges.FindLastIndex(start => string.Equals(start.Id, id, StringComparison.Ordinal));
        DocxCommentRangeStart? start = startIndex < 0 ? null : openCommentRanges[startIndex];
        if (startIndex >= 0)
        {
            openCommentRanges.RemoveAt(startIndex);
        }

        commentRanges.Add(new DocxCommentRange(
            id,
            start?.SourceRunIndex,
            start?.TextOffset,
            sourceRunIndex,
            textOffset ?? RelativeRunTextOffset(runs, sourceRunIndex),
            ReferenceSourceRunIndex: null,
            ReferenceTextOffset: null)
        {
            StartInlineItemIndex = start?.InlineItemIndex,
            EndInlineItemIndex = inlineItemIndex,
            InFractionNumerator = start?.FractionNumerator is { } numerator && ReferenceEquals(numerator, rangeEnd.Parent)
        });
    }

    private static int? AddRevisionMarker(
        XElement marker,
        List<DocxRevisionInfo> paragraphRevisions,
        List<DocxRevisionRangeStart> openRevisionRanges,
        List<DocxRevisionRange> revisionRanges,
        int sourceRunIndex,
        List<DocxTextRun> runs,
        int equationIndex,
        long contentSourcePosition,
        XElement? authoredStory,
        CancellationToken cancellationToken,
        ref HashSet<DocxRevisionInfo>? nonOwningRangeMarkers)
    {
        DocxRevisionInfo? markerRevision = CreateRevisionInfo(marker);
        AddRevision(paragraphRevisions, markerRevision);
        if (!DocxSourceXml.TryResolveRevisionRangeMarker(marker, out DocxRevisionKind? resolvedKind, out bool isStart) ||
            resolvedKind is not { } kind)
        {
            return null;
        }

        if (isStart)
        {
            openRevisionRanges.Add(new DocxRevisionRangeStart(
                marker,
                kind,
                (string?)marker.Attribute(WordprocessingNamespace + "id"),
                (string?)marker.Attribute(WordprocessingNamespace + "name"),
                (string?)marker.Attribute(WordprocessingNamespace + "author"),
                (string?)marker.Attribute(WordprocessingNamespace + "date"),
                sourceRunIndex,
                runs.Sum(run => run.Text.Length),
                equationIndex)
            {
                ContentSourcePosition = contentSourcePosition,
                IsNonPrintingBoundary = DocxSourceXml.IsNonPrintingRevisionRangeBoundary(marker),
                MarkerRevision = markerRevision
            });
            return null;
        }

        string? id = (string?)marker.Attribute(WordprocessingNamespace + "id");
        string? decimalId = OoxXml.NormalizeDecimalId(id);
        int startIndex = openRevisionRanges.FindLastIndex(start =>
            start.Kind == kind &&
            string.Equals(OoxXml.NormalizeDecimalId(start.Id), decimalId, StringComparison.Ordinal));
        DocxRevisionRangeStart? startRange = startIndex < 0 ? null : openRevisionRanges[startIndex];
        if (startIndex >= 0)
        {
            openRevisionRanges.RemoveAt(startIndex);
        }

        int textOffset = runs.Sum(run => run.Text.Length);
        bool hasBoundaries = startRange is { IsNonPrintingBoundary: true } && DocxSourceXml.IsNonPrintingRevisionRangeBoundary(marker);
        bool empty = hasBoundaries &&
            startRange!.SourceRunIndex == sourceRunIndex && startRange.TextOffset == textOffset &&
            startRange.ContentSourcePosition == contentSourcePosition;
        DocxInlineMoveOwnership ownership = hasBoundaries && !empty
            ? DocxSourceXml.GetInlineMoveOwnership(startRange!.Source, marker, kind, authoredStory, cancellationToken)
            : DocxInlineMoveOwnership.Unresolved;
        revisionRanges.Add(new DocxRevisionRange(
            kind,
            id,
            startRange?.Name,
            startRange?.Author,
            startRange?.Date,
            startRange?.SourceRunIndex,
            startRange?.TextOffset,
            sourceRunIndex,
            textOffset) { HasContentSource = !empty, InlineMoveOwnership = ownership });
        if (empty || ownership != DocxInlineMoveOwnership.Unresolved)
        {
            var markers = nonOwningRangeMarkers ??= new(ReferenceEqualityComparer.Instance);
            if (startRange!.MarkerRevision is { } startRevision) markers.Add(startRevision);
            if (markerRevision is not null) markers.Add(markerRevision);
        }
        return ownership == DocxInlineMoveOwnership.Partial ? startRange!.EquationIndex : null;
    }

    private static void AddFieldReference(
        DocxFieldKind kind,
        DocxFieldSourceKind sourceKind,
        string? instruction,
        string? placeholder,
        int fieldSourceRunIndex,
        int fieldTextRunIndex,
        int fieldTextLengthStart,
        bool hasCachedResult,
        bool rendersCachedResult,
        bool usesPlaceholder,
        bool hasSeparate,
        int nestingDepth,
        int instructionRunCount,
        int resultRunCount,
        List<DocxFieldReference> fieldReferences,
        List<DocxTextRun> runs,
        bool counterReplacedByOuterField = false,
        bool hasClosedLockedResult = false,
        bool canUpdateSectionPages = false)
    {
        fieldReferences.Add(new DocxFieldReference(
            kind,
            sourceKind,
            instruction,
            placeholder,
            fieldSourceRunIndex,
            fieldTextRunIndex,
            runs.Count - fieldTextRunIndex,
            runs.Sum(run => run.Text.Length) - fieldTextLengthStart)
        {
            HasSeparate = hasSeparate,
            HasCachedResult = hasCachedResult,
            CanUpdateSectionPages = canUpdateSectionPages && rendersCachedResult &&
                runs.Count - fieldTextRunIndex == 1 && CanBindSectionPageTotal(instruction),
            HasEmptyLockedCounterResult = hasClosedLockedResult && kind.IsDynamic() &&
                placeholder is null && !hasCachedResult && runs.Count == fieldTextRunIndex,
            RendersCachedResult = rendersCachedResult,
            UsesPlaceholder = usesPlaceholder,
            CounterReplacedByOuterField = counterReplacedByOuterField,
            NestingDepth = nestingDepth,
            InstructionRunCount = instructionRunCount,
            ResultRunCount = resultRunCount
        });
    }

    private static FieldLink? ReadSimpleFieldLink(XElement field, string? instruction, bool insideComplexField, CancellationToken token)
    {
        FieldLink? destination = ReadHyperlinkField(instruction);
        bool isCrossReference = destination is null;
        if (isCrossReference)
        {
            if (insideComplexField || ReadCrossReferenceFieldBookmark(instruction) is not { } target) return null;
            destination = new FieldLink(target);
        }
        // An explicit hyperlink can publish its span after the inner field.
        // Its saved text already has a navigation owner in the source.
        if (HasEnclosingFieldLinkOwner(field, token, includeSimpleField: isCrossReference)) return null;

        // Existing links and nested field results keep their own source owners.
        foreach (XElement child in field.Descendants())
        {
            token.ThrowIfCancellationRequested();
            if (child.Name == WordprocessingNamespace + "hyperlink" || child.Name == WordprocessingNamespace + "fldSimple" ||
                child.Name == WordprocessingNamespace + "fldChar" ||
                isCrossReference && IsNonTextFieldLinkResult(child))
                return null;
        }
        return destination;
    }

    private static bool HasEnclosingFieldLinkOwner(XElement element, CancellationToken token, bool includeSimpleField = true)
    {
        foreach (XElement parent in element.Ancestors().TakeWhile(parent => parent.Name != WordprocessingNamespace + "p"))
        {
            token.ThrowIfCancellationRequested();
            if (parent.Name == WordprocessingNamespace + "hyperlink" ||
                includeSimpleField && parent.Name == WordprocessingNamespace + "fldSimple")
                return true;
        }
        return false;
    }

    // The enclosing explicit link may publish after these field boundaries.
    private static bool HasIndependentComplexBookmarkOwner(XElement begin, XElement boundary, CancellationToken token) =>
        begin.Ancestors(WordprocessingNamespace + "p").FirstOrDefault() is { } paragraph &&
        ReferenceEquals(paragraph, boundary.Ancestors(WordprocessingNamespace + "p").FirstOrDefault()) &&
        !HasEnclosingFieldLinkOwner(begin, token) && !HasEnclosingFieldLinkOwner(boundary, token);

    private static bool IsNonTextFieldLinkResult(XElement child) =>
        child.Name.Namespace == MathNamespace || IsCachedFieldDrawing(child) || ResolveInlineReferenceKind(child) is not null;

    private readonly record struct FieldLink(string? Anchor, string? Address = null);

    private static FieldLink? ReadHyperlinkField(string? instruction)
    {
        ReadOnlySpan<char> argument = ReadSpacedFieldArgument(instruction, "HYPERLINK");
        string? address = null;
        if (!argument.IsEmpty && argument[0] != '\\')
        {
            int length = ReadLinkOperandLength(argument);
            if (length == 0) return null;
            ReadOnlySpan<char> operand = argument[..length];
            if (operand[0] == '"') operand = operand[1..^1];
            if (!operand.IsEmpty)
            {
                address = operand.ToString();
                if (!Uri.TryCreate(address, UriKind.Absolute, out Uri? uri) ||
                    uri.Scheme is not ("http" or "https") || uri.Host.Length == 0 ||
                    !uri.IsWellFormedOriginalString()) return null;
            }
            argument = argument[length..].TrimStart();
        }

        // ScreenTips, window options and saved-result formatting preserve the destination.
        string? bookmark = null;
        bool hasScreenTip = false;
        bool hasTargetFrame = false;
        bool hasResultFormatting = false;
        while (!argument.IsEmpty)
        {
            if (argument.Length < 2 || argument[0] != '\\' ||
                (argument.Length > 2 && !char.IsWhiteSpace(argument[2])))
                return null;
            char option = argument[1];
            argument = argument[2..].TrimStart();
            if (option is 'n' or 'N')
            {
                if (hasTargetFrame) return null;
                hasTargetFrame = true;
                continue;
            }

            int end = ReadLinkOperandLength(argument);
            if (end == 0) return null;

            ReadOnlySpan<char> operand = argument[..end];
            bool quoted = operand[0] == '"';
            if ((option is 'l' or 'L') && bookmark is null)
            {
                bookmark = ReadFieldBookmarkOperand(operand);
                if (bookmark is null) return null;
            }
            else if ((option is 'o' or 'O') && !hasScreenTip && quoted && operand.IndexOf('\\') < 0)
            {
                hasScreenTip = true;
            }
            else if ((option is 't' or 'T') && !hasTargetFrame && quoted &&
                !operand[1..^1].Trim().IsEmpty && operand.IndexOf('\\') < 0)
            {
                hasTargetFrame = true;
            }
            else if (option == '*' && !hasResultFormatting && IsFieldCharacterFormat(operand))
            {
                hasResultFormatting = true;
            }
            else return null;
            argument = argument[end..].TrimStart();
        }
        return bookmark is not null || address is not null ? new FieldLink(bookmark, address) : null;

        static int ReadLinkOperandLength(ReadOnlySpan<char> source)
        {
            if (source.IsEmpty) return 0;
            if (source[0] == '"')
            {
                int closing = source[1..].IndexOf('"');
                if (closing < 0) return 0;
                int end = closing + 2;
                return end == source.Length || char.IsWhiteSpace(source[end]) ? end : 0;
            }
            int index = 0;
            while (index < source.Length && !char.IsWhiteSpace(source[index])) index++;
            return index;
        }
    }

    private static string? ReadCrossReferenceFieldBookmark(string? instruction)
    {
        ReadOnlySpan<char> operandAndSwitch = ReadSpacedFieldArgument(instruction, "REF");
        if (operandAndSwitch.IsEmpty)
            operandAndSwitch = ReadSpacedFieldArgument(instruction, "PAGEREF");
        // Position and character formatting affect the saved display text.
        // Only the hyperlink switch requests a link to the bookmark.
        bool hasLink = false;
        bool hasPosition = false;
        bool hasCharacterFormat = false;
        while (!operandAndSwitch.IsEmpty)
        {
            if (!hasLink && RemoveTrailingToken(ref operandAndSwitch, @"\h"))
                hasLink = true;
            else if (!hasPosition && RemoveTrailingToken(ref operandAndSwitch, @"\p"))
                hasPosition = true;
            else if (!hasCharacterFormat && RemoveResultFormatting(ref operandAndSwitch))
                hasCharacterFormat = true;
            else
                break;
        }
        return hasLink ? ReadFieldBookmarkOperand(operandAndSwitch) : null;

        static bool RemoveResultFormatting(ref ReadOnlySpan<char> argument)
        {
            int start = argument.Length;
            while (start > 0 && !char.IsWhiteSpace(argument[start - 1])) start--;
            if (start == 0 || !IsFieldCharacterFormat(argument[start..])) return false;
            var remaining = argument[..start].TrimEnd();
            if (!RemoveTrailingToken(ref remaining, @"\*")) return false;
            argument = remaining;
            return true;
        }

        static bool RemoveTrailingToken(ref ReadOnlySpan<char> argument, ReadOnlySpan<char> token)
        {
            int start = argument.Length - token.Length;
            if (start <= 0 || !char.IsWhiteSpace(argument[start - 1]) ||
                !argument[start..].Equals(token, StringComparison.OrdinalIgnoreCase)) return false;
            argument = argument[..start].TrimEnd();
            return true;
        }
    }

    private static bool IsFieldCharacterFormat(ReadOnlySpan<char> operand) =>
        operand.Equals("MERGEFORMAT", StringComparison.OrdinalIgnoreCase) ||
        operand.Equals("CHARFORMAT", StringComparison.OrdinalIgnoreCase);

    private static ReadOnlySpan<char> ReadSpacedFieldArgument(string? instruction, ReadOnlySpan<char> opcode)
    {
        ReadOnlySpan<char> code = instruction.AsSpan().Trim();
        return code.Length > opcode.Length && code.StartsWith(opcode, StringComparison.OrdinalIgnoreCase) &&
            char.IsWhiteSpace(code[opcode.Length]) ? code[opcode.Length..].TrimStart() : default;
    }

    private static string? ReadFieldBookmarkOperand(ReadOnlySpan<char> bookmark)
    {
        if (bookmark.Length > 1 && bookmark[0] == '"' && bookmark[^1] == '"')
        {
            bookmark = bookmark[1..^1];
        }
        else
        {
            foreach (char character in bookmark)
                if (char.IsWhiteSpace(character)) return null;
        }
        if (bookmark.Trim().IsEmpty || bookmark.IndexOfAny('"', '\\') >= 0) return null;

        return bookmark.ToString();
    }

    private static DocxHyperlinkSpan AddHyperlinkSpan(
        XElement hyperlink,
        int sourceRunStartIndex,
        int sourceRunCount,
        int textRunStartIndex,
        int textRunCount,
        int? inlineStart,
        int? inlineEnd,
        List<DocxHyperlinkSpan> hyperlinkSpans,
        IReadOnlyDictionary<string, OoxRelationship> relationships, bool mathContent = false,
        FieldLink? destination = null)
    {
        OoxRelationship? relationship = null;
        if (destination is null)
        {
            string? relationshipId = (string?)hyperlink.Attribute(RelationshipsNamespace + "id");
            relationships.TryGetValue(relationshipId ?? string.Empty, out relationship);
        }
        var span = new DocxHyperlinkSpan(
            destination is { } fieldLink ? fieldLink.Anchor : (string?)hyperlink.Attribute(WordprocessingNamespace + "anchor"),
            destination?.Address ?? relationship?.Target,
            destination?.Address is not null ? "External" : relationship?.TargetMode,
            relationship?.ResolvedTarget,
            sourceRunStartIndex,
            sourceRunCount,
            textRunStartIndex,
            textRunCount)
        {
            StartInlineItemIndex = inlineStart, EndInlineItemIndex = inlineEnd, IsMathContent = mathContent,
            IsMathRootContent = mathContent && hyperlink.Ancestors()
                .TakeWhile(ancestor => ancestor.Name != MathNamespace + "oMath")
                .All(ancestor => ancestor.Name.Namespace != MathNamespace)
        };
        hyperlinkSpans.Add(span);
        return span;
    }

    private static bool AddHyperlinkContainer(
        XElement hyperlink,
        DocxRevisionInfo? revision,
        Func<XElement, DocxRevisionInfo?, bool> addInlineChild,
        Func<int> getInlineItemCount,
        ref int sourceRunIndex,
        List<DocxTextRun> runs,
        List<DocxHyperlinkSpan> hyperlinkSpans,
        IReadOnlyDictionary<string, OoxRelationship> relationships,
        FieldLink? destination = null)
    {
        int sourceRunStartIndex = sourceRunIndex;
        int textRunStartIndex = runs.Count;
        int inlineStart = getInlineItemCount();
        bool hasSource = false;
        foreach (XElement hyperlinkChild in hyperlink.Elements())
        {
            hasSource |= addInlineChild(hyperlinkChild, revision);
        }

        AddHyperlinkSpan(
            hyperlink,
            sourceRunStartIndex,
            sourceRunIndex - sourceRunStartIndex,
            textRunStartIndex,
            runs.Count - textRunStartIndex,
            inlineStart,
            getInlineItemCount(),
            hyperlinkSpans,
            relationships,
            destination: destination);
        return hasSource;
    }

    private static DocxRelatedStoryKind? ResolveInlineReferenceKind(XElement element)
    {
        if (element.Name == WordprocessingNamespace + "commentReference")
        {
            return DocxRelatedStoryKind.Comment;
        }

        if (element.Name == WordprocessingNamespace + "footnoteReference")
        {
            return DocxRelatedStoryKind.Footnote;
        }

        return element.Name == WordprocessingNamespace + "endnoteReference" ? DocxRelatedStoryKind.Endnote : null;
    }

    private static void AddInlineReference(
        XElement child,
        int currentSourceRunIndex,
        int childIndex,
        int textOffset,
        DocxResolvedRunProperties resolvedRun,
        DocxRunStyleResolution runStyleResolution,
        bool emitDisplayRun,
        DocxRevisionInfo? revision,
        IReadOnlyList<DocxRevisionInfo> revisions,
        List<DocxInlineReference> inlineReferences,
        List<DocxCommentRange> commentRanges,
        List<DocxCommentRangeStart> openCommentRanges,
        DocxNoteReferenceCounters? inlineReferenceCounters,
        DocxDocumentSettings? documentSettings,
        List<DocxTextRun> runs,
        CancellationToken cancellationToken,
        int sourceDrawingIndex = 0,
        bool retainCustomMark = false,
        bool restoresDeletedText = false)
    {
        if (ResolveInlineReferenceKind(child) is not { } kind)
        {
            return;
        }

        string? customMarkFollows = kind == DocxRelatedStoryKind.Footnote || kind == DocxRelatedStoryKind.Endnote
            ? (string?)child.Attribute(WordprocessingNamespace + "customMarkFollows")
            : null;
        string? displayText = ResolveInlineReferenceDisplayText(kind, customMarkFollows);
        string? customMark = ResolveCustomMarkText(out string? symbolFont, out bool restored);
        string? referenceId = OoxXml.NormalizeDecimalId((string?)child.Attribute(WordprocessingNamespace + "id"));
        inlineReferences.Add(new DocxInlineReference(
            kind,
            referenceId,
            customMarkFollows,
            displayText,
            currentSourceRunIndex,
            childIndex,
            textOffset)
        {
            CustomMarkText = customMark,
            RestoresDeletedCustomMark = restored,
            NoteNumberRestartValue = kind == DocxRelatedStoryKind.Footnote
                ? documentSettings?.FootnoteReferenceSettings.NumberRestartValue
                : kind == DocxRelatedStoryKind.Endnote ? documentSettings?.EndnoteReferenceSettings.NumberRestartValue : null,
            Revision = revision,
            Revisions = revisions
        });
        if (kind == DocxRelatedStoryKind.Comment)
        {
            AddCommentReferenceRange(referenceId, currentSourceRunIndex, textOffset);
        }

        string? projectedMark = displayText ?? (retainCustomMark ? customMark : null);
        if (emitDisplayRun && projectedMark is not null)
        {
            int firstRun = runs.Count;
            bool automatic = displayText is not null;
            var markStyle = symbolFont is null ? resolvedRun : ApplySymbolFont(resolvedRun, symbolFont);
            AddResolvedTextRuns(runs, DocxTextRun.ResolveDisplayText(projectedMark, markStyle.AllCaps == true),
                markStyle, runStyleResolution, currentSourceRunIndex, textOffset, revision, automatic ? null : revisions);
            if (runs.Count == firstRun + 1)
            {
                runs[firstRun] = runs[firstRun] with
                {
                    IsAutomaticNoteReferenceMarker = automatic,
                    LiteralNoteMarkerOffset = automatic ? null : textOffset,
                    SourceDrawingIndexInRun = sourceDrawingIndex
                };
                if (automatic) inlineReferences[^1] = inlineReferences[^1] with { DisplayRun = runs[firstRun] };
            }
        }

        void AddCommentReferenceRange(string? id, int currentSourceRunIndex, int textOffset)
        {
            int rangeIndex = commentRanges.FindIndex(range =>
                string.Equals(range.Id, id, StringComparison.Ordinal) &&
                range.ReferenceSourceRunIndex is null);
            if (rangeIndex >= 0)
            {
                commentRanges[rangeIndex] = commentRanges[rangeIndex] with
                {
                    ReferenceSourceRunIndex = currentSourceRunIndex,
                    ReferenceTextOffset = textOffset
                };
                return;
            }

            int openRangeIndex = openCommentRanges.FindLastIndex(start => string.Equals(start.Id, id, StringComparison.Ordinal));
            if (openRangeIndex >= 0)
            {
                DocxCommentRangeStart start = openCommentRanges[openRangeIndex];
                openCommentRanges.RemoveAt(openRangeIndex);
                commentRanges.Add(new DocxCommentRange(
                    id,
                    start.SourceRunIndex,
                    start.TextOffset,
                    EndSourceRunIndex: null,
                    EndTextOffset: null,
                    currentSourceRunIndex,
                    textOffset) { StartInlineItemIndex = start.InlineItemIndex });
                return;
            }

            commentRanges.Add(new DocxCommentRange(
                id,
                StartSourceRunIndex: null,
                StartTextOffset: null,
                EndSourceRunIndex: null,
                EndTextOffset: null,
                currentSourceRunIndex,
                textOffset));
        }

        string? ResolveInlineReferenceDisplayText(DocxRelatedStoryKind kind, string? customMarkFollows)
        {
            if ((!string.IsNullOrEmpty(customMarkFollows) && !OoxBoolean.IsOff(customMarkFollows)) ||
                (kind != DocxRelatedStoryKind.Footnote && kind != DocxRelatedStoryKind.Endnote))
            {
                return null;
            }

            if (inlineReferenceCounters is null)
            {
                return null;
            }

            DocxNoteReferenceSettings settings = kind == DocxRelatedStoryKind.Endnote
                ? (documentSettings ?? DocxDocumentSettings.Empty).EndnoteReferenceSettings
                : (documentSettings ?? DocxDocumentSettings.Empty).FootnoteReferenceSettings;
            int next = inlineReferenceCounters.Next(kind, settings);
            string numberFormat = settings.EffectiveNumberFormat ?? DocxNoteReferenceSettings.DefaultNumberFormat(kind);
            return FormatNumberingCounter(next, numberFormat);
        }

        string? ResolveCustomMarkText(out string? font, out bool restored)
        {
            // The mark owns the first resolved character in this source run.
            // Empty text and saved pagination hints contribute no character;
            // controls and other owners stop the lookup. Use emitted XML-space rules.
            font = null;
            restored = false;
            if (!OoxBoolean.IsTrue(customMarkFollows)) return null;
            bool acceptsDeletedText = restoresDeletedText && !retainCustomMark && resolvedRun.Hidden != true &&
                revision is { Kind: DocxRevisionKind.Deletion, SourceElement: "del" } &&
                revisions.Count == 1 && ReferenceEquals(revisions[0], revision);
            foreach (var following in child.ElementsAfterSelf())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (following.Name == WordprocessingNamespace + "sym")
                {
                    if (!TryReadSymbol(following, out string? symbolFont, out char symbol) || char.IsWhiteSpace(symbol)) return null;
                    font = symbolFont;
                    return symbol.ToString();
                }
                bool isDeletedText = acceptsDeletedText && following.Name == WordprocessingNamespace + "delText" &&
                    !following.HasElements;
                bool isText = following.Name == WordprocessingNamespace + "t" || isDeletedText;
                if (!isText && (following.HasElements || following.Value.Length != 0 ||
                    following.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration))) return null;
                string text = DocxTextRun.ResolveDisplayText(ReadRunTextChild(following, cancellationToken), resolvedRun.AllCaps == true);
                if (text.Length != 0)
                {
                    int length = DocxCustomNoteMarkerOwners.GetLeadingLiteralMarkLength(text);
                    restored = isDeletedText && length != 0;
                    return length == 0 ? null : text[..length];
                }
                if (following.HasElements || !isText && following.Name != WordprocessingNamespace + "lastRenderedPageBreak") return null;
            }
            return null;
        }

    }

    private static void AddResolvedTextRuns(List<DocxTextRun> runs, string text, DocxResolvedRunProperties resolvedRun,
        DocxRunStyleResolution styleResolution, int sourceRunIndex, int sourceTextOffsetInRun,
        DocxRevisionInfo? revision, IReadOnlyList<DocxRevisionInfo>? revisions, DocxFieldKind? fieldKind = null)
    {
        if (resolvedRun.ForceComplexScript)
        {
            if (text.Length != 0)
                AddResolvedTextRun(runs, text, resolvedRun, styleResolution, complexScript: true,
                    sourceRunIndex, sourceTextOffsetInRun, revision, revisions, fieldKind);
            return;
        }

        var segment = new StringBuilder();
        DocxFontSlot? currentSlot = null;
        int segmentSourceOffset = sourceTextOffsetInRun;
        foreach (Rune rune in text.EnumerateRunes())
        {
            DocxFontSlot slot = DocxScriptClassifier.FontSlot(rune.Value);
            if (currentSlot is not null && currentSlot.Value != slot &&
                !DocxFontResolver.SameTypefaceSelection(resolvedRun.Fonts, resolvedRun.FontFamily, currentSlot.Value, slot))
            {
                string segmentText = segment.ToString();
                AddResolvedTextRun(runs, segmentText, resolvedRun, styleResolution,
                    currentSlot.Value == DocxFontSlot.ComplexScript, sourceRunIndex, segmentSourceOffset,
                    revision, revisions, fieldKind);
                segmentSourceOffset += segmentText.Length;
                segment.Clear();
            }

            segment.Append(rune);
            currentSlot = slot;
        }

        if (segment.Length != 0 && currentSlot is not null)
        {
            AddResolvedTextRun(runs, segment.ToString(), resolvedRun, styleResolution,
                currentSlot.Value == DocxFontSlot.ComplexScript, sourceRunIndex, segmentSourceOffset,
                revision, revisions, fieldKind);
        }
    }

    private static void AddResolvedTextRun(List<DocxTextRun> runs, string text, DocxResolvedRunProperties resolvedRun,
        DocxRunStyleResolution styleResolution, bool complexScript, int sourceRunIndex, int sourceTextOffsetInRun,
        DocxRevisionInfo? revision, IReadOnlyList<DocxRevisionInfo>? revisions, DocxFieldKind? fieldKind = null)
    {
        runs.Add(CreateResolvedTextRun(text, resolvedRun, styleResolution, complexScript, sourceRunIndex,
            sourceTextOffsetInRun, revision, revisions, fieldKind));
    }

    private static DocxTextRun CreateResolvedTextRun(string text, DocxResolvedRunProperties resolvedRun,
        DocxRunStyleResolution styleResolution, bool complexScript, int sourceRunIndex, int sourceTextOffsetInRun,
        DocxRevisionInfo? revision, IReadOnlyList<DocxRevisionInfo>? revisions, DocxFieldKind? fieldKind = null)
    {
        bool forcedScript = resolvedRun.ForceComplexScript;
        complexScript |= forcedScript;
        bool bold = complexScript
            ? resolvedRun.ComplexScriptBold ?? (!forcedScript && resolvedRun.Bold == true)
            : resolvedRun.Bold ?? false;
        bool italic = complexScript
            ? resolvedRun.ComplexScriptItalic ?? (!forcedScript && resolvedRun.Italic == true)
            : resolvedRun.Italic ?? false;
        double? fontSize = resolvedRun.SelectedFontSize;
        string? fontFamily = complexScript
            ? FirstNonEmpty(resolvedRun.Fonts.ComplexScript, resolvedRun.FontFamily)
            : resolvedRun.FontFamily;
        bool isScriptShiftedRun =
            DocxTextRun.ParseVerticalAlignment(resolvedRun.VerticalAlignmentValue) is not DocxRunVerticalAlignment.Baseline;
        return new DocxTextRun(
            text,
            fontSize ?? DocxDefaults.UnstyledRunFontSizePoints,
            resolvedRun.ColorHex,
            bold,
            italic,
            resolvedRun.Underline ?? false,
            resolvedRun.UnderlineValue,
            fontFamily,
            resolvedRun.CharacterSpacingPoints ?? 0d,
            resolvedRun.AllCaps ?? false,
            resolvedRun.VerticalAlignmentValue,
            resolvedRun.Strike ?? false,
            resolvedRun.StrikeValue,
            resolvedRun.DoubleStrike ?? false,
            resolvedRun.DoubleStrikeValue,
            resolvedRun.HighlightValue,
            resolvedRun.ShadingFillHex,
            resolvedRun.ShadingValue,
            resolvedRun.ShadingColor,
            resolvedRun.SmallCaps ?? false,
            resolvedRun.SmallCapsValue,
            resolvedRun.Hidden ?? false,
            resolvedRun.HiddenValue,
            resolvedRun.UnderlineColorHex)
        {
            Fonts = resolvedRun.Fonts,
            ForceComplexScript = forcedScript,
            KerningMinimumHalfPointsValue = resolvedRun.KerningMinimumHalfPointsValue,
            CharacterWidthScale = resolvedRun.CharacterWidthScale ?? 1d,
            FieldKind = fieldKind,
            ScriptBaseFontSize = isScriptShiftedRun && fontSize is null ? DocxDefaults.FontSizePoints : null,
            StyleResolution = styleResolution,
            SourceRunIndex = sourceRunIndex,
            SourceTextOffsetInRun = sourceTextOffsetInRun,
            Revision = revision,
            Revisions = revisions ?? RevisionList(revision)
        };
    }

    private static string? FirstNonEmpty(params string?[] values)
    {
        return values.FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
    }

    private static DocxParagraphBorder? ReadIsolatedParagraphEdge(XElement? properties, string side,
        IReadOnlyDictionary<string, string>? themeColors, bool allowFractionalSpace = false)
    {
        XNamespace w = WordprocessingNamespace;
        if (properties?.Element(w + "framePr") is not null ||
            properties?.Element(w + "pBdr") is not { } borders ||
            borders.Element(w + side) is not { } edge || borders.Elements().Any(child => child != edge))
            return null;
        return ReadParagraphBorder(edge, themeColors, allowFractionalSpace: allowFractionalSpace);
    }

    private static DocxParagraphBorder? ReadUniformHorizontalParagraphBorders(XElement? properties,
        IReadOnlyDictionary<string, string>? themeColors)
    {
        XNamespace w = WordprocessingNamespace;
        if (properties?.Element(w + "framePr") is not null ||
            properties?.Element(w + "pBdr") is not { } borders)
            return null;
        if (borders.Element(w + "left") is not null && borders.Element(w + "right") is not null)
            return ReadDoubleParagraphBox(properties, themeColors, enclosesGroup: true);
        if (borders.Elements().Take(4).ToArray() is not [var top, var bottom, var between] ||
            top.Name != w + "top" || bottom.Name != w + "bottom" || between.Name != w + "between" ||
            ReadParagraphBorder(bottom, themeColors, grouped: true) is not { } border ||
            !HasMatchingAttributes(top, bottom) || !HasMatchingAttributes(between, bottom))
            return null;
        return border;
    }

    private static DocxParagraphBorder? ReadDoubleParagraphBox(XElement? properties,
        IReadOnlyDictionary<string, string>? themeColors, bool enclosesGroup = false)
    {
        XNamespace w = WordprocessingNamespace;
        if (properties?.Element(w + "framePr") is not null ||
            properties?.Element(w + "pBdr") is not { } borders ||
            borders.Elements().Take(6).Count() != (enclosesGroup ? 5 : 4) ||
            enclosesGroup && borders.Element(w + "between") is null ||
            borders.Element(w + "top") is not { } top || borders.Element(w + "left") is not { } left ||
            borders.Element(w + "bottom") is not { } bottom || borders.Element(w + "right") is not { } right ||
            ReadParagraphBorder(bottom, themeColors) is not { Edge.Value: "double" } border ||
            !HasMatchingAttributes(top, bottom) || !HasMatchingAttributes(left, right) ||
            enclosesGroup && !HasMatchingAttributes(borders.Element(w + "between")!, bottom))
            return null;
        if (HasMatchingAttributes(left, bottom))
            return enclosesGroup ? border with { EnclosesGroup = true } : border;
        XName style = w + "val";
        return !enclosesGroup && (string?)left.Attribute(style) == "single" &&
            HasMatchingAttributes(left, bottom, except: style) ? border with { HasSingleSides = true } : null;
    }

    private static bool HasMatchingAttributes(XElement left, XElement right, XName? except = null) =>
        left.Attributes().Count() == right.Attributes().Count() &&
        left.Attributes().All(attribute => attribute.Name == except || (string?)right.Attribute(attribute.Name) == attribute.Value);

    private static DocxParagraphBorder? ReadParagraphBorder(XElement element,
        IReadOnlyDictionary<string, string>? themeColors, bool grouped = false, bool allowFractionalSpace = false)
    {
        XNamespace w = WordprocessingNamespace;
        if (element.Attributes().Any(attribute => !attribute.IsNamespaceDeclaration &&
                (attribute.Name.Namespace != w || attribute.Name.LocalName is not ("val" or "color" or "sz" or "space" or "themeColor"))))
            return null;

        var edge = ReadBorderElement(element, themeColors);
        bool supported = grouped
            ? edge.Value is "double" or "triple" || DocxTableBorderGeometry.ResolveParagraphCompoundBands(edge) is not null
            : edge.Value is "single" or "thick" or "double";
        if (!supported || edge.Color is not (null or "auto") && !RgbColor.TryParse(edge.Color, out _) ||
            !int.TryParse(edge.SizeValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int eighths) || eighths is < 2 or > 96)
            return null;
        string? rawSpace = (string?)element.Attribute(w + "space");
        decimal space = 0m;
        // An isolated side rule can retain a fractional authored gap as a
        // distance without changing the amount of space reserved for text.
        NumberStyles spaceSyntax = NumberStyles.Integer |
            (allowFractionalSpace ? NumberStyles.AllowDecimalPoint : NumberStyles.None);
        if (rawSpace is not null &&
            (!decimal.TryParse(rawSpace, spaceSyntax, CultureInfo.InvariantCulture, out space) || space is < 0m or > 31m))
            return null;
        if (edge.Value == "double") edge = edge with { UseDoubleBandWidth = true };
        return new(edge, (double)space);
    }

    private static string ReadRunText(XElement run, CancellationToken token)
    {
        var text = new System.Text.StringBuilder();
        foreach (XElement child in run.Elements())
        {
            text.Append(ReadRunTextChild(child, token));
        }

        return text.ToString();
    }

    private static DocxResolvedRunProperties ApplySymbolFont(DocxResolvedRunProperties style, string font) => style with
    {
        FontFamily = font,
        Fonts = new(font, font, font, font, null, null, null, null),
        AllCaps = false,
        SmallCaps = false
    };

    internal static bool TryReadSymbol(XElement symbol, [NotNullWhen(true)] out string? font, out char character)
    {
        font = (string?)symbol.Attribute(WordprocessingNamespace + "font");
        ReadOnlySpan<char> code = ((string?)symbol.Attribute(WordprocessingNamespace + "char"))
            .AsSpan().Trim(" \t\r\n".AsSpan());
        if (!string.IsNullOrWhiteSpace(font) && code.Length == 4 &&
            ushort.TryParse(code, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out ushort value) &&
            Rune.TryCreate(value, out Rune rune) &&
            Rune.GetUnicodeCategory(rune) is not (UnicodeCategory.Control or UnicodeCategory.Format or
                UnicodeCategory.LineSeparator or UnicodeCategory.ParagraphSeparator))
        {
            character = (char)value;
            return true;
        }
        // An unsupported payload still owns one visible replacement/source slot.
        // The shared part-level probe diagnoses it; ordinary font recovery owns
        // unavailable fonts and glyphs for otherwise well-formed symbols.
        font = null;
        character = '\uFFFD';
        return false;
    }

    private static int ReadLeadingClearAllBreakLength(XElement paragraph, XElement? properties, CancellationToken cancellationToken,
        bool allowTrailingText = true, bool allowTabPrefix = false)
    {
        XNamespace w = WordprocessingNamespace;
        bool foundBreak = false;
        int prefixLength = 0;
        foreach (XElement run in paragraph.Elements())
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (run == properties) continue;
            if (run.Name != w + "r") return 0;
            foreach (XElement child in run.Elements())
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (child.Name == w + "rPr") continue;
                if (prefixLength == 0 && allowTabPrefix && child.Name == w + "tab" &&
                    child.Attributes().All(attribute => attribute.IsNamespaceDeclaration) && !child.Nodes().Any())
                {
                    prefixLength = 1;
                    continue;
                }
                if (foundBreak && allowTrailingText && child.Name == w + "t") continue;
                if (child.Name != w + "br" || !DocxSourceXml.IsTextWrappingBreak(child) ||
                    OoxXml.TrimXmlToken((string?)child.Attribute(w + "clear")) != "all" ||
                    foundBreak && prefixLength == 1) return 0;
                if (!foundBreak) prefixLength++;
                foundBreak = true;
            }
        }
        return foundBreak ? prefixLength : 0;
    }

    private static string ReadRunTextChild(XElement child, CancellationToken token, bool includeInstructionText = false)
    {
        if (child.Name == WordprocessingNamespace + "pgNum")
            return DocxFieldText.Placeholder(DocxFieldKind.Page)!;

        if (child.Name == WordprocessingNamespace + "sym")
        {
            TryReadSymbol(child, out _, out char character);
            return character.ToString();
        }
        if (child.Name == WordprocessingNamespace + "t" ||
            child.Name == WordprocessingNamespace + "delText" ||
            includeInstructionText && IsFieldInstructionText(child))
        {
            string value = child.Value;
            // Word 16 honors preservation on the text element itself, not on
            // ancestor runs/paragraphs. Unmarked boundary XML whitespace is
            // insignificant; interior spaces and nonbreaking spaces remain.
            if ((string?)child.Attribute(XNamespace.Xml + "space") != "preserve")
            {
                int start = 0;
                int end = value.Length;
                while (start < end && IsXmlWhitespace(value[start]))
                {
                    start++;
                }
                while (end > start && IsXmlWhitespace(value[end - 1]))
                {
                    end--;
                }
                if (start != 0 || end != value.Length)
                {
                    value = value.Substring(start, end - start);
                }
            }
            // Literal controls in w:t are text whitespace. w:tab and w:br
            // below carry the actual tab-stop and line-break semantics.
            return value.Replace('\t', ' ').Replace('\r', ' ').Replace('\n', ' ');
        }

        if (child.Name == WordprocessingNamespace + "tab")
        {
            return "\t";
        }

        // Absolute tabs use a container-relative anchor rather than the
        // ordinary tab grid. Preserve the word boundary in the fallback.
        if (child.Name == WordprocessingNamespace + "ptab")
        {
            return " ";
        }

        if (child.Name == WordprocessingNamespace + "noBreakHyphen")
        {
            return "\u2011";
        }

        if (child.Name == WordprocessingNamespace + "softHyphen")
        {
            return "\u00AD";
        }

        if (DocxSourceXml.IsTextWrappingBreak(child) || IsOwnedStoryLineBreak(child, token))
        {
            return "\n";
        }

        return string.Empty;
    }

    private static bool IsClearTextWrappingBreak(XElement child) =>
        child.Name == WordprocessingNamespace + "br" && DocxSourceXml.IsTextWrappingBreak(child) &&
        (string?)child.Attribute(WordprocessingNamespace + "clear") is not (null or "none");

    private static bool IsOwnedStoryLineBreak(XElement child, CancellationToken token)
    {
        XNamespace w = WordprocessingNamespace;
        if (child.Name != w + "br" || child.Parent?.Name != w + "r" || !IsPageOrColumnBreak(child))
            return false;

        // A header or ordinary footnote paragraph keeps these run breaks
        // inside its story. Sharing the text path also preserves source offsets.
        XElement? paragraph = child.Ancestors(w + "p").FirstOrDefault();
        XElement? owner = paragraph is null ? null : DocxSourceXml.FindStoredSourceOwner(paragraph, token, inlineContent: false);
        return owner?.Name == w + "hdr" ||
            owner?.Name == w + "footnote" && (string?)owner.Attribute(w + "type") is null or "normal";
    }

    private static bool IsXmlWhitespace(char value) => value is ' ' or '\t' or '\r' or '\n';

    private static string? ReadParagraphStyleId(XElement? paragraphProperties)
    {
        return (string?)paragraphProperties?
            .Element(WordprocessingNamespace + "pStyle")
            ?.Attribute(WordprocessingNamespace + "val");
    }

    private static string? ReadEffectiveParagraphStyleId(XElement? properties, DocxStyleSet styles) =>
        properties?.Element(WordprocessingNamespace + "pStyle") is null
            ? styles.DeclaredDefaultParagraphStyleId : ReadParagraphStyleId(properties);
}

