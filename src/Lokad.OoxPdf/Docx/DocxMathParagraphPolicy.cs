namespace Lokad.OoxPdf.Docx;

internal sealed record DocxPreparedMathParagraph(DocxEquation Equation, DocxMathBox Box, double BaselineInset, double LineHeight)
{
    public bool UsesDisplayStyle { get; init; } = Equation.Display;
}

internal static class DocxMathParagraphPolicy
{
    public static IEnumerable<DocxParagraph> EnumeratePreparationCandidates(DocxDocument document, CancellationToken token)
        => EnumeratePreparationCandidates(document, token, includePageCountDependencies: false);

    public static IEnumerable<DocxParagraph> EnumeratePreparationCandidates(DocxDocument document, CancellationToken token,
        bool includePageCountDependencies)
    {
        foreach (DocxBodyElement element in document.BodyElements)
        {
            token.ThrowIfCancellationRequested();
            if (element is DocxParagraphElement paragraph) { yield return paragraph.Paragraph; }
            else if (element is DocxTableElement table)
            {
                foreach (DocxParagraph source in EnumerateSupportedTableParagraphs(table.Table, token))
                    if (GetPreparationEquations(source, includePageCountDependencies || UsesOnlyPageNumberCounters(source), token).Count != 0) { yield return source; }
            }
        }
    }

    // Follow source block order through ordinary cells. Every ancestor keeps
    // the same property guards; a nested table never substitutes a paragraph
    // from the cell's derived collection for its actual block owner.
    private static IEnumerable<DocxParagraph> EnumerateSupportedTableParagraphs(DocxTable table, CancellationToken token)
    {
        foreach (DocxTableRow row in table.Rows)
        {
            token.ThrowIfCancellationRequested();
            if (!IsSupportedSimpleRow(row)) { continue; }
            foreach (DocxTableCell cell in row.Cells)
            {
                token.ThrowIfCancellationRequested();
                var children = DocxTableCellContent.GetBodyElements(cell);
                // A restart cell owns visible content across its merge span.
                // Preparation preserves that source; placement still applies
                // the existing merge geometry and continuation ownership.
                if (!HasSupportedCellStructureProperties(cell) || cell.IsVerticalMergeContinuation ||
                    !children.All(child => child is DocxParagraphElement or DocxTableElement or DocxPageBreakElement)) { continue; }
                foreach (var child in children)
                {
                    token.ThrowIfCancellationRequested();
                    if (child is DocxParagraphElement paragraph && !DocxTableCellContent.FitTextAppliesTo(cell, paragraph.Paragraph))
                        yield return paragraph.Paragraph;
                    else if (!cell.FitText && child is DocxTableElement nested)
                        foreach (var descendant in EnumerateSupportedTableParagraphs(nested.Table, token)) yield return descendant;
                }
            }
        }
    }

    public static bool IsSupportedSimpleRow(DocxTableRow row) => row.HasSupportedHeight &&
        HasSupportedTableContentRevisions(row.Revisions, DocxRevisionKind.TableRowPropertiesChange);

    // Inline boxes own independent child stories. Prepare their direct children
    // independently of whether the enclosing paragraph contains mathematics.
    // Note tables use the same inline box placement as other table cells.
    // Nested boxes retain their existing staged placement paths.
    public static IEnumerable<DocxParagraph> EnumerateInlineBoxPreparationCandidates(DocxDocument document,
        IReadOnlyList<DocxStaticStorySource> staticSources, CancellationToken token)
    {
        var parents = DocxBlockTraversal.EnumerateBodyParagraphs(document)
            .Concat(staticSources
                .Where(story => DocxLayoutEngine.IsStaticStoryVariantEnabled(story.Settings, story.Variant))
                .SelectMany(story => DocxBlockTraversal.EnumerateBodyParagraphs(story.BodyElements)))
            .Concat(document.RelatedStories
                .Where(story => story.IsNormalStoryType && story.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote)
                .SelectMany(story => story.BodyElements.OfType<DocxTableElement>())
                .SelectMany(table => EnumerateSupportedTableParagraphs(table.Table, token)));
        var seen = new HashSet<DocxParagraph>(ReferenceEqualityComparer.Instance);
        foreach (var parent in parents)
        {
            token.ThrowIfCancellationRequested();
            bool? supportsRevisedOwner = null;
            foreach (var box in parent.InlineTextBoxes)
            {
                token.ThrowIfCancellationRequested();
                if (box.Revisions.Count != 0)
                {
                    supportsRevisedOwner ??= DocxInlineContent.HasSupportedSourceOwner(parent, hasPageInputs: true, token: token);
                    if (supportsRevisedOwner != true) continue;
                }
                foreach (var child in EnumerateBoxParagraphs(box.BodyElements, token))
                {
                    token.ThrowIfCancellationRequested();
                    if (seen.Add(child)) yield return child;
                }
            }
        }
    }

    public static IEnumerable<DocxParagraph> EnumerateFloatingBoxPreparationCandidates(DocxDocument document,
        IReadOnlyList<DocxStaticStorySource> staticSources, CancellationToken token)
    {
        var drawings = document.FloatingDrawings
            .Concat(staticSources
                .Where(story => DocxLayoutEngine.IsStaticStoryVariantEnabled(story.Settings, story.Variant))
                .SelectMany(story => story.Drawings))
            .Concat(document.RelatedStories
                .Where(story => story.IsNormalStoryType && story.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote)
                .SelectMany(story => story.FloatingDrawings));
        var seen = new HashSet<DocxParagraph>(ReferenceEqualityComparer.Instance);
        foreach (var drawing in drawings)
        {
            token.ThrowIfCancellationRequested();
            foreach (var child in EnumerateBoxParagraphs(drawing.TextBoxBodyElements, token))
            {
                token.ThrowIfCancellationRequested();
                if (child.Equations.Count != 0 && seen.Add(child)) yield return child;
            }
        }
    }

    private static IEnumerable<DocxParagraph> EnumerateBoxParagraphs(IReadOnlyList<DocxBodyElement> elements, CancellationToken token)
    {
        foreach (var element in elements)
        {
            token.ThrowIfCancellationRequested();
            if (element is DocxParagraphElement paragraph) yield return paragraph.Paragraph;
            else if (element is DocxTableElement table)
                foreach (var child in EnumerateSupportedTableParagraphs(table.Table, token)) yield return child;
        }
    }

    public static bool IsSupportedCellProperties(DocxTableCell cell) =>
        !cell.ParticipatesInVerticalMerge && HasSupportedCellContentProperties(cell);

    internal static bool HasSupportedCellContentProperties(DocxTableCell cell) =>
        !cell.FitText && HasSupportedCellStructureProperties(cell);

    private static bool HasSupportedCellStructureProperties(DocxTableCell cell) =>
        HasSupportedTableContentRevisions(cell.Revisions, DocxRevisionKind.TableCellPropertiesChange) &&
        cell.HasHorizontalTextDirection;

    // The reader selects visible rows before layout. Row insertion/deletion
    // markers and resolved property changes do not replace child source owners.
    // Paragraph eligibility still checks its actual revisions; moving/unknown
    // owners and deleting cell wrappers retain their staged fallback.
    private static bool HasSupportedTableContentRevisions(IReadOnlyList<DocxRevisionInfo> revisions,
        DocxRevisionKind propertiesKind) => revisions.All(revision =>
            revision.Kind == DocxRevisionKind.Insertion || revision.Kind == propertiesKind ||
            propertiesKind == DocxRevisionKind.TableRowPropertiesChange && revision.Kind == DocxRevisionKind.Deletion ||
            propertiesKind == DocxRevisionKind.TableCellPropertiesChange && revision.Kind.IsCellStructureRevision());

    public static IEnumerable<(DocxParagraph Paragraph, bool HasPageInputs)> EnumerateStaticPreparationCandidates(DocxDocument document,
        IReadOnlyList<DocxStaticStorySource> staticSources, CancellationToken token)
    {
        var fieldInputOwners = new HashSet<DocxParagraph>(ReferenceEqualityComparer.Instance);
        var disabledBodies = new HashSet<IReadOnlyList<DocxBodyElement>>(staticSources
            .Where(story => story.BodyElements.Count != 0).Select(story => story.BodyElements), ReferenceEqualityComparer.Instance);
        disabledBodies.ExceptWith(staticSources
            .Where(story => DocxLayoutEngine.IsStaticStoryVariantEnabled(story.Settings, story.Variant))
            .Select(story => story.BodyElements));
        foreach (var paragraph in staticSources
            .Where(story => DocxLayoutEngine.IsStaticStoryVariantEnabled(story.Settings, story.Variant))
            .SelectMany(story => DocxBlockTraversal.EnumerateBodyParagraphs(story.BodyElements)))
        {
            token.ThrowIfCancellationRequested();
            fieldInputOwners.Add(paragraph);
        }
        var seen = new HashSet<DocxParagraph>(ReferenceEqualityComparer.Instance);
        foreach (var story in document.RelatedStories)
        {
            token.ThrowIfCancellationRequested();
            if (story.Kind is not (DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote) || !story.IsNormalStoryType) continue;
            // Normal notes bind PAGE at placement and NUMPAGES through the
            // existing finalized-count pass. Prepare their equation boxes from
            // source metadata now; layout still requires actual field inputs.
            foreach (var paragraph in DocxBlockTraversal.EnumerateBodyParagraphs(story))
            { token.ThrowIfCancellationRequested(); fieldInputOwners.Add(paragraph); }
        }
        foreach (DocxEquationPartSource part in document.EquationParts)
        {
            token.ThrowIfCancellationRequested();
            if (part.PartName == document.MainPartName || disabledBodies.Contains(part.BodyElements)) { continue; }
            foreach (DocxBodyElement element in part.BodyElements)
            {
                token.ThrowIfCancellationRequested();
                IEnumerable<DocxParagraph> paragraphs = element switch
                {
                    DocxParagraphElement direct => [direct.Paragraph],
                    DocxTableElement table => EnumerateSupportedTableParagraphs(table.Table, token).Where(fieldInputOwners.Contains),
                    _ => []
                };
                foreach (DocxParagraph paragraph in paragraphs)
                {
                    token.ThrowIfCancellationRequested();
                    bool hasPageInputs = fieldInputOwners.Contains(paragraph);
                    if (GetPreparationEquations(paragraph, hasPageInputs, token).Count != 0 && seen.Add(paragraph))
                        yield return (paragraph, hasPageInputs);
                }
            }
        }
    }

    // Office promotes a math-only source row even when its equation is inline.
    // Ordinary source characters, including unpainted ones, retain inline mode.
    // Preserve the original source record when selecting the measured style.
    public static DocxEquation? GetStandaloneRow(DocxParagraph paragraph)
    {
        if (!HasSupportedOwner(paragraph) || DocxPlainBodyFrame.HasFixedLineFlow(paragraph) ||
            paragraph.ListLabel is not null || DocxInlineContent.HasNonMathHyperlinks(paragraph) ||
            paragraph.CommentRanges.Count != 0 ||
            HasOrdinarySourceText(paragraph) || (paragraph.InlineContent is { } items &&
            items.Any(item => item is DocxInlineTab tab && !tab.Run.EffectiveProperties.Hidden)) ||
            !TryGetDisplayLineSpacingFactor(paragraph, out _))
        { return null; }
        DocxEquation equation = paragraph.Equations[0];
        return equation.EffectiveAlignmentValue is null or "center" or "centerGroup" or "left" or "right" ? equation : null;
    }

    public static bool TryGetDisplayLineSpacingFactor(DocxParagraph paragraph, out double factor)
    {
        factor = 1d;
        if (DocxPlainBodyFrame.HasFixedLineFlow(paragraph)) { return true; }
        if (!DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph))
            return false;
        if (!DocxPlainBodyFrame.HasAutomaticLineFlow(paragraph)) { return true; }
        if (paragraph.Spacing.LineValue is { } raw &&
            (!int.TryParse(raw, System.Globalization.NumberStyles.Integer,
                System.Globalization.CultureInfo.InvariantCulture, out int line) || line <= 0)) { return false; }
        // The reader has already resolved style/default spacing. An absent raw
        // value does not mean single spacing, including for a math-only row.
        factor = paragraph.LineSpacingFactor;
        // Automatic compression changes the row baseline and advance, while
        // the prepared mathematical glyph box keeps its original geometry.
        return double.IsFinite(factor) && factor > 0d;
    }

    public static DocxEquation? GetInlineRow(DocxParagraph paragraph) =>
        HasSupportedOwner(paragraph) && paragraph.ListLabel is null && !paragraph.Equations[0].Display &&
        paragraph.Spacing.LineRuleValue is null or "auto" &&
        paragraph.Runs.All(run => !run.Text.Contains('\t') && !run.Text.Contains('\n')) &&
        HasVisibleProse(paragraph)
            ? paragraph.Equations[0] : null;

    private static bool HasVisibleProse(DocxParagraph paragraph) => paragraph.InlineContent is { } items
        ? DocxInlineContent.HasVisibleText(items) : paragraph.Runs.Any(run => !string.IsNullOrWhiteSpace(run.Text));

    // Ordinary source characters determine math mode before visibility filtering.
    // Hidden text still makes the equation inline, while remaining unpainted.
    private static bool HasOrdinarySourceText(DocxParagraph paragraph) => paragraph.InlineContent is { } items
        ? items.Any(item => item is DocxInlineText { Length: > 0 })
        : paragraph.Runs.Any(run => run.Text.Any(c => c is not ('\t' or '\n')));

    // Authored breaks delimit source formatting rows. Soft wrapping and painting
    // hidden content do not replace those source owners.
    public static IReadOnlySet<DocxEquation> GetDisplaySourceEquations(DocxParagraph paragraph,
        CancellationToken token) => GetSourceRowEquations(paragraph, token, withInlineOwner: false);

    public static IReadOnlySet<DocxEquation> GetMixedSourceEquations(DocxParagraph paragraph,
        CancellationToken token) => GetSourceRowEquations(paragraph, token, withInlineOwner: true);

    private static HashSet<DocxEquation> GetSourceRowEquations(DocxParagraph paragraph,
        CancellationToken token, bool withInlineOwner)
    {
        var display = new HashSet<DocxEquation>(ReferenceEqualityComparer.Instance);
        if (!HasSupportedSourceOwner(paragraph, hasPageInputs: true, token) ||
            paragraph.InlineContent is not { } items || !TryGetDisplayLineSpacingFactor(paragraph, out _))
            return display;
        var row = new List<DocxEquation>();
        var linked = DocxInlineContent.GetHyperlinkedEquations(paragraph, token);
        // A list label is visible content on the first authored row. A hard
        // break ends that ownership just like prose; later math-only rows may
        // own their display frame independently.
        bool hasInlineOwner = paragraph.ListLabel is not null;
        bool hasOtherContent = hasInlineOwner;
        foreach (var item in items)
        {
            token.ThrowIfCancellationRequested();
            switch (item)
            {
                case DocxInlineText { Length: 0 }:
                case DocxInlineTab tab when tab.Run.EffectiveProperties.Hidden:
                case DocxInlineEquation { Equation.HasUnresolvedMoveOwnership: true }:
                    break;
                case DocxInlineEquation math:
                    row.Add(math.Equation);
                    if (linked?.Contains(math.Equation) == true) hasInlineOwner = hasOtherContent = true;
                    break;
                case DocxInlineText:
                case DocxInlineTab:
                case DocxInlinePicture:
                case DocxInlineBox:
                    hasInlineOwner = true;
                    hasOtherContent = true;
                    break;
                case DocxInlineBreak:
                    CompleteRow();
                    break;
                default:
                    hasOtherContent = true;
                    break;
            }
        }
        CompleteRow();
        return display;

        void CompleteRow()
        {
            if (withInlineOwner ? hasInlineOwner : !hasOtherContent)
                foreach (var equation in row)
                {
                    token.ThrowIfCancellationRequested();
                    display.Add(equation);
                }
            row.Clear();
            hasOtherContent = false;
            hasInlineOwner = false;
        }
    }

    // Qualified complete inline boxes share ordered placement; sole display
    // rows and unsupported alignment retain their existing container paths.
    public static bool NeedsOrderedInlineLayout(DocxParagraph paragraph,
        IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>? prepared = null) =>
        paragraph.Equations.Count > 1 || paragraph.Images.Count != 0 ||
        paragraph.InlineTextBoxes.Count != 0 || DocxInlineContent.HasStandaloneDiagramFootprint(paragraph) ||
        paragraph.Equations.Count != 0 && paragraph.LineSpacingPoints is not null &&
            (DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph) || DocxPlainBodyFrame.HasFixedLineFlow(paragraph)) ||
        paragraph.Equations.Count != 0 && paragraph.CommentRanges.Count != 0 ||
        paragraph.Equations.Count != 0 && paragraph.InlineReferences.Any(reference =>
            reference.Kind is DocxRelatedStoryKind.Footnote or DocxRelatedStoryKind.Endnote) ||
        paragraph.Equations.Count != 0 && paragraph.Runs.Any(run => run.FieldKind is { } kind && kind.IsDynamic()) ||
        paragraph.Equations.Count == 1 && (GetInlineRow(paragraph) is null && GetStandaloneRow(paragraph) is null ||
            GetInlineRow(paragraph) is { } inline && prepared is not null &&
            prepared.TryGetValue(inline, out var math) && (math.Box.InlineBreakAfterGlyphs.Count != 0 ||
                math.Box.AllowsInlineRelocation && HasSimpleRelocationAlignment(paragraph)));

    // Preserve the qualified legacy single-equation placement. Mixed ordered
    // content additionally owns whitespace justification after line breaking.
    private static bool HasSimpleRelocationAlignment(DocxParagraph paragraph) =>
        paragraph.Alignment is DocxTextAlignment.Left or DocxTextAlignment.Center or DocxTextAlignment.Right;

    internal static bool HasSupportedOrderedAlignment(DocxParagraph paragraph) =>
        HasSimpleRelocationAlignment(paragraph) || paragraph.Alignment == DocxTextAlignment.Justified;

    // Preparation needs the dependency kind, not a guessed counter value.
    // Body/cell placement supplies PAGE; total counts remain unavailable there.
    public static bool UsesOnlyPageNumberCounters(DocxParagraph paragraph) =>
        paragraph.Runs.Any(run => run.FieldKind == DocxFieldKind.Page) &&
        paragraph.Runs.All(run => run.FieldKind != DocxFieldKind.NumPages);

    public static DocxMathDisplayAlignment? ResolveDisplayAlignment(IEnumerable<DocxEquation> equations, CancellationToken token)
    {
        DocxMathDisplayAlignment? alignment = null;
        bool hasDisplayContainer = false;
        foreach (var equation in equations)
        {
            token.ThrowIfCancellationRequested();
            DocxMathDisplayAlignment? current = equation.EffectiveAlignmentValue switch
            {
                null or "centerGroup" => DocxMathDisplayAlignment.CenterGroup,
                "center" => DocxMathDisplayAlignment.Center,
                "left" => DocxMathDisplayAlignment.Left,
                "right" => DocxMathDisplayAlignment.Right,
                _ => null
            };
            if (current is null) return null;
            // Adjacent display containers merge in source order. A later
            // container supplies its default too; bare formulas add content
            // without replacing that containing paragraph's properties.
            if (equation.Display || !hasDisplayContainer) alignment = current;
            hasDisplayContainer |= equation.Display;
        }
        return alignment;
    }

    public static DocxMathDisplayAlignment? ResolveParagraphDisplayAlignment(DocxParagraph paragraph, CancellationToken token)
    {
        // Known source values remain required even when a row is measured inline.
        var fallback = ResolveDisplayAlignment(GetEquationsWithResolvedMoveOwnership(paragraph), token);
        if (fallback is null || paragraph.InlineContent is not { } items) return fallback;
        // The first effective display row owns paragraph justification. Inline
        // rows retain their source properties without governing later display.
        DocxMathDisplayAlignment? owner = null;
        var promoted = GetDisplaySourceEquations(paragraph, token);
        var row = new List<DocxEquation>();
        foreach (var item in items)
        {
            token.ThrowIfCancellationRequested();
            if (item is DocxInlineBreak)
            { if (!CompleteRow()) return null; }
            else if (item is DocxInlineEquation math && promoted.Contains(math.Equation)) row.Add(math.Equation);
        }
        return CompleteRow() ? owner ?? fallback : null;

        bool CompleteRow()
        {
            if (row.Count == 0) return true;
            var alignment = ResolveDisplayAlignment(row, token);
            row.Clear();
            if (alignment is null) return false;
            owner ??= alignment;
            return true;
        }
    }

    private static bool DisplayRowsOwnParagraphAlignment(DocxParagraph paragraph,
        IReadOnlySet<DocxEquation> displayRows, CancellationToken token)
    {
        if (DocxInlineContent.HasNonMathHyperlinks(paragraph) || paragraph.InlineContent is not { } items) return false;
        foreach (var item in items)
        {
            token.ThrowIfCancellationRequested();
            if (item is DocxInlineEquation math && displayRows.Contains(math.Equation) || item is DocxInlineBreak ||
                item is DocxInlineEquation { Equation.HasUnresolvedMoveOwnership: true } ||
                item is DocxInlineText text && (text.Run.EffectiveProperties.Hidden || text.Run.Text.AsSpan(text.Start, text.Length).IsWhiteSpace())) continue;
            return false;
        }
        return true;
    }

    public static IReadOnlyList<DocxEquation> GetPreparationEquations(DocxParagraph paragraph, bool hasPageInputs = false) =>
        GetPreparationEquations(paragraph, hasPageInputs, default);

    public static IReadOnlyList<DocxEquation> GetPreparationEquations(DocxParagraph paragraph, bool hasPageInputs, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        if (GetStandaloneRow(paragraph) is { } standalone) return [standalone];
        if (GetInlineRow(paragraph) is { } inline) return [inline];
        if (!NeedsOrderedInlineLayout(paragraph) || !HasSupportedSourceOwner(paragraph, hasPageInputs, token) ||
            paragraph.InlineContent is null ||
            !(DocxPlainBodyFrame.HasContentDrivenLineFlow(paragraph) || DocxPlainBodyFrame.HasFixedLineFlow(paragraph))) return [];
        // Source rows own resolved style: Word measures explicit formulas inline
        // beside visible text/pictures; math-only rows retain display measurement/alignment.
        var equations = GetEquationsWithResolvedMoveOwnership(paragraph);
        var displayRows = equations.Any(equation => equation.Display)
            ? GetDisplaySourceEquations(paragraph, token) : null;
        var mixedRows = displayRows is not null ? GetMixedSourceEquations(paragraph, token) : null;
        if (displayRows is not null && ResolveParagraphDisplayAlignment(paragraph, token) is null) return [];
        if (!HasSupportedOrderedAlignment(paragraph) &&
            (displayRows is null || !DisplayRowsOwnParagraphAlignment(paragraph, displayRows, token))) return [];
        foreach (var equation in equations)
        {
            token.ThrowIfCancellationRequested();
            if (equation.Display && (displayRows is null || !displayRows.Contains(equation)) &&
                (mixedRows is null || !mixedRows.Contains(equation))) return [];
        }
        return equations;
    }

    private static bool HasSupportedOwner(DocxParagraph paragraph) =>
        paragraph.Equations.Count == 1 && DocxInlineContent.HasSupportedSourceOwner(paragraph) &&
        paragraph.Images.Count == 0 && paragraph.InlineTextBoxes.Count == 0;

    private static bool HasSupportedSourceOwner(DocxParagraph paragraph, bool hasPageInputs, CancellationToken token) =>
        paragraph.Equations.Count != 0 &&
        DocxInlineContent.HasSupportedSourceOwner(paragraph, hasPageInputs, token, allowPartialMoveRanges: true);

    private static IReadOnlyList<DocxEquation> GetEquationsWithResolvedMoveOwnership(DocxParagraph paragraph) =>
        paragraph.RevisionRanges.Any(range => range.InlineMoveOwnership == DocxInlineMoveOwnership.Partial)
            ? paragraph.Equations.Where(equation => !equation.HasUnresolvedMoveOwnership).ToArray()
            : paragraph.Equations;
}
