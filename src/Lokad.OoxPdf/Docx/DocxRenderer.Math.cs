using System.Globalization;
using Lokad.OoxPdf.Pptx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxRenderer
{
    private static void ReportEquationDiagnostics(DocxDocument document, IEnumerable<DocxEquation> placed,
        Action<OoxPdfDiagnostic>? sink, CancellationToken token, DocxLayout? layout = null)
    {
        if (sink is null) { return; }
        var painted = new HashSet<DocxEquation>(ReferenceEqualityComparer.Instance);
        foreach (DocxEquation equation in placed)
        { token.ThrowIfCancellationRequested(); painted.Add(equation); }
        // The reader shares each cached static part's nonempty body list with
        // its equation metadata. A selection on any page keeps the part active.
        // Empty or multiply bound lists cannot establish an unprinted owner.
        var staticSelections = new Dictionary<IReadOnlyList<DocxBodyElement>, (bool Selected, int PartBindings)>(ReferenceEqualityComparer.Instance);
        if (layout is not null)
        {
            for (int index = 0; index < layout.Pages.Count; index++)
            {
                token.ThrowIfCancellationRequested();
                var page = layout.Pages[index];
                string? variant = page.IsBlankParityPage ? null :
                    DocxLayoutEngine.GetStaticStoryVariant(page.PageSettings, page.GetPageNumber(index + 1), page.SectionFirstPageNumber);
                RecordVariants(page.PageSettings.HeaderBodyElementsByType, variant);
                RecordVariants(page.PageSettings.FooterBodyElementsByType, variant);
            }
        }
        var countsByPart = new Dictionary<string, (int Painted, int Hidden)>(StringComparer.Ordinal);
        foreach (DocxEquationPartSource part in document.EquationParts)
        {
            token.ThrowIfCancellationRequested();
            if (staticSelections.TryGetValue(part.BodyElements, out var binding))
                staticSelections[part.BodyElements] = (binding.Selected, binding.PartBindings + 1);
            var seen = new HashSet<DocxEquation>(ReferenceEqualityComparer.Instance);
            int hidden = 0;
            foreach (DocxParagraph paragraph in DocxBlockTraversal.EnumerateBodyParagraphs(part.BodyElements)
                .Concat(part.FloatingDrawings.SelectMany(drawing => DocxBlockTraversal.EnumerateBodyParagraphs(drawing.TextBoxBodyElements)))
                .SelectMany(paragraph => new[] { paragraph }.Concat(DocxBlockTraversal.EnumerateInlineTextBoxParagraphs(paragraph))))
            {
                token.ThrowIfCancellationRequested();
                hidden += paragraph.HiddenDrawingEquationSourceCount;
                foreach (DocxEquation equation in paragraph.Equations)
                {
                    token.ThrowIfCancellationRequested();
                    if (painted.Contains(equation)) { seen.Add(equation); }
                }
            }
            if (seen.Count > 0 || hidden > 0) { countsByPart[part.PartName] = (seen.Count, hidden); }
        }
        var sourcesByPart = document.EquationParts.ToDictionary(part => part.PartName, StringComparer.Ordinal);
        foreach (OoxPdfDiagnostic source in document.EquationDiagnostics)
        {
            token.ThrowIfCancellationRequested();
            if (source.PartName is { } sourcePart && sourcesByPart.TryGetValue(sourcePart, out var part) &&
                (part.SourceCount == 0 ||
                    sourcePart != document.MainPartName && staticSelections.TryGetValue(part.BodyElements, out var selection) &&
                    !selection.Selected && selection.PartBindings == 1 ||
                    countsByPart.TryGetValue(sourcePart, out var count) &&
                    count.Painted + count.Hidden == part.SourceCount)) { continue; }
            sink(source);
        }
        var paintedParts = new HashSet<string>(countsByPart.Where(part => part.Value.Painted > 0).Select(part => part.Key), StringComparer.Ordinal);
        if (countsByPart.Values.Sum(part => part.Painted) < painted.Count) { paintedParts.Add(document.MainPartName); }
        foreach (string part in paintedParts)
        {
            token.ThrowIfCancellationRequested();
            sink(new OoxPdfDiagnostic("DOCX_APPROXIMATED_EQUATION", OoxPdfSeverity.Warning,
                "Native DOCX equations were rendered with approximate mathematical layout.", part,
                SlideIndex: null, PageIndex: null, Feature: "equation", Fallback: "Approximated"));
        }

        void RecordVariants(IReadOnlyDictionary<string, IReadOnlyList<DocxBodyElement>> bodies, string? variant)
        {
            var selected = variant is null ? null : bodies.GetValueOrDefault(variant);
            foreach (var body in bodies.Values)
            {
                token.ThrowIfCancellationRequested();
                if (body.Count == 0) continue;
                staticSelections.TryGetValue(body, out var previous);
                staticSelections[body] = (previous.Selected || ReferenceEquals(body, selected), previous.PartBindings);
            }
        }
    }

    private static IEnumerable<DocxEquation> EnumeratePaintedEquations(DocxLayout layout, CancellationToken token)
    {
        var floatingBoxes = layout.FloatingDrawings.Concat(layout.StaticFloatingDrawings)
            .Concat(layout.Pages.SelectMany(page => page.PlacedRelatedStories.SelectMany(story => story.FloatingDrawings)));
        var items = layout.Pages.SelectMany(page => page.Items.Concat(page.StaticTextLines).Concat(page.StaticTableRows)
            .Concat(page.StaticInlineTextBoxes).Concat(page.PlacedRelatedStories.SelectMany(story =>
                story.TextLines.Cast<DocxLayoutItem>().Concat(story.TableRows))))
            .Concat(FloatingBoxItems());
        var pending = new Stack<DocxLayoutItem>();
        foreach (var source in items)
        {
            token.ThrowIfCancellationRequested();
            pending.Push(source);
            while (pending.TryPop(out var item))
            {
                token.ThrowIfCancellationRequested();
                if (item is DocxEquationLayout equation) { yield return equation.Math.Equation; }
                else if (item is DocxTextLineLayout line)
                {
                    if (line.Math is { } math) yield return math.Equation;
                    foreach (var placement in line.InlineMath) { token.ThrowIfCancellationRequested(); yield return placement.Math.Equation; }
                }
                else if (item is DocxInlineTextBoxLayout box)
                {
                    foreach (var boxLine in box.TextLines) { token.ThrowIfCancellationRequested(); pending.Push(boxLine); }
                    foreach (var boxRow in box.TableRows) { token.ThrowIfCancellationRequested(); pending.Push(boxRow); }
                }
                else if (item is DocxTableRowLayout row)
                {
                    foreach (DocxTableCellLayout cell in row.Cells)
                    {
                        token.ThrowIfCancellationRequested();
                        foreach (var cellLine in cell.TextLines) { token.ThrowIfCancellationRequested(); pending.Push(cellLine); }
                        foreach (var nestedRow in cell.NestedRows) { token.ThrowIfCancellationRequested(); pending.Push(nestedRow); }
                        foreach (var cellBox in cell.InlineTextBoxes) { token.ThrowIfCancellationRequested(); pending.Push(cellBox); }
                    }
                }
            }
        }

        IEnumerable<DocxLayoutItem> FloatingBoxItems()
        {
            foreach (var drawing in floatingBoxes)
            {
                token.ThrowIfCancellationRequested();
                if (drawing.AnchorPageIndex is not int page || page < 0 || page >= layout.Pages.Count ||
                    drawing.PlacedX is null || drawing.PlacedTop is null ||
                    drawing.ExtentWidthPoints is not > 0d || drawing.ExtentHeightPoints is not > 0d ||
                    drawing.TextBoxLayout is not { } box) continue;
                foreach (var line in box.TextLines) yield return line;
                foreach (var row in box.TableRows) yield return row;
            }
        }
    }

    private static void PaintMath(DocxPreparedMathParagraph math, double x, double baseline, double scale,
        PdfGraphicsBuilder graphics, DocxMarkupContext context, CancellationToken token, RgbColor? background = null,
        MathTableClip? mathClip = null)
    {
        token.ThrowIfCancellationRequested();
        double paintX = x + ResolveTextEmissionXOffset(context);
        double paintY = baseline - ResolveTextEmissionBaselineOffset(context);
        graphics.SaveState();
        graphics.Transform(scale, 0d, 0d, scale, paintX, paintY);
        RgbColor automaticColor = DocxTextColor.Automatic(background);
        Func<DocxMathGlyphPlacement, (RgbColor Color, bool Strike)>? revisionInk = null;
        if (UsesWordCompatibleAllMarkupTextProfile(context) &&
            (math.Equation.Revision is not null || math.Box.Glyphs.Any(glyph => glyph.Revision is not null)))
            revisionInk = CreateMathRevisionInk(math.Equation.Revision, context, automaticColor);
        DocxMathBoxPainter.Paint(math.Box, graphics, 0d, 0d, token, revisionInk, automaticColor);
        graphics.RestoreState();
        mathClip?.Observe(math.Box, paintX, paintY, scale, token);
    }

    private sealed class MathTableClip(PdfRectangle page, PdfRectangle cell, bool checkOffPageRules, bool checkCellGlyphs)
    {
        public bool HasOffPageRule { get; private set; }
        public bool HasClippedCellGlyph { get; private set; }

        public void Observe(DocxMathBox box, double x, double y, double scale, CancellationToken token)
        {
            bool observeRules = checkOffPageRules && !HasOffPageRule && box.Rules.Count != 0;
            bool observeGlyphs = checkCellGlyphs && !HasClippedCellGlyph && box.Glyphs.Count != 0;
            if (!observeRules && !observeGlyphs) return;

            // Use the rounded transform and rectangle written to the PDF.
            scale = double.Parse(PdfDocumentWriter.FormatNumber(scale, PdfGraphicsBuilder.TransformCoefficientFormat),
                CultureInfo.InvariantCulture);
            if (scale <= 0d) return;
            y = WrittenPoint(y);
            PdfRectangle writtenCell = ResolveWrittenRectangle(cell);
            if (observeGlyphs)
                HasClippedCellGlyph = HasGlyphOutsideCell(box.Glyphs, writtenCell, y, scale, token);
            if (!observeRules) return;

            x = WrittenPoint(x);
            PdfRectangle writtenPage = ResolveWrittenRectangle(page);
            foreach (var rule in box.Rules)
            {
                token.ThrowIfCancellationRequested();
                double width = WrittenPoint(rule.Width) * scale;
                double height = WrittenPoint(rule.Thickness) * scale;
                if (width <= 0d || height <= 0d) continue;
                double left = x + WrittenPoint(rule.X) * scale;
                double bottom = y + WrittenPoint(rule.Y) * scale;
                if (IsPaintWhollyOutsidePaperHorizontally(new PdfRectangle(left, bottom, width, height), writtenCell, writtenPage))
                {
                    HasOffPageRule = true;
                    return;
                }
            }
        }

        private static bool HasGlyphOutsideCell(IReadOnlyList<DocxMathGlyphPlacement> glyphs, PdfRectangle cell,
            double y, double scale, CancellationToken token)
        {
            double top = cell.Y + cell.Height;
            foreach (var glyph in glyphs)
            {
                token.ThrowIfCancellationRequested();
                var font = glyph.Font.Font.Font;
                double fontScale = WrittenPoint(glyph.FontSize) * scale / font.UnitsPerEm;
                if (fontScale <= 0d) continue;

                // Shear changes X only and moves the written baseline into its own transform.
                double transformY = glyph.TextShear == 0d ? 0d : WrittenPoint(glyph.BaselineY);
                double textY = glyph.TextShear == 0d ? glyph.BaselineY : 0d;
                if (glyph.AssemblyParts.Count == 0)
                {
                    if (ClipsGlyph(glyph.OriginalGlyph, textY)) return true;
                }
                else foreach (var part in glyph.AssemblyParts)
                {
                    token.ThrowIfCancellationRequested();
                    if (ClipsGlyph(part.OriginalGlyph, textY + part.BaselineY)) return true;
                }

                bool ClipsGlyph(ushort original, double offset)
                {
                    if (!font.TryGetGlyphBounds(original, out var ink) || ink.YMin >= ink.YMax || ink.XMin >= ink.XMax)
                        return false;
                    double baseline = y + (transformY + WrittenPoint(offset)) * scale;
                    const double pointPrecision = .001d;
                    return baseline + ink.YMin * fontScale < cell.Y - pointPrecision ||
                        baseline + ink.YMax * fontScale > top + pointPrecision;
                }
            }
            return false;
        }
    }

    private static double WrittenPoint(double value) =>
        double.Parse(PdfDocumentWriter.FormatNumber(value), CultureInfo.InvariantCulture);

    // Allocate the review resolver only for actual revised boxes. Ordinary math
    // keeps its existing paint path without a captured per-box delegate.
    private static Func<DocxMathGlyphPlacement, (RgbColor Color, bool Strike)> CreateMathRevisionInk(
        DocxRevisionInfo? equationOwner, DocxMarkupContext context, RgbColor automaticColor) => glyph =>
    {
        if (glyph.ControlOwner is not null) return (glyph.Color ?? automaticColor, false);
        var revision = glyph.Revision ?? equationOwner;
        return revision is not null && TryResolveReviewAuthorColor(revision, context, out var color)
            ? (color, revision.Kind == DocxRevisionKind.Deletion) : (glyph.Color ?? automaticColor, false);
    };

    private static async ValueTask<IReadOnlyDictionary<DocxEquation, DocxPreparedMathParagraph>> PrepareMathEquationsAsync(
        DocxDocument document, IFontResolver resolver, Dictionary<(string StableId, int FaceIndex), OpenTypeFont?> fontCache,
        List<PdfFontResource> resources, CancellationToken token, int? pageCount, List<DocxEquation> deferredPageCountEquations)
    {
        FontFaceResolution ResolveMathFont(FontRequest request) =>
            resolver is WindowsFontResolver local ? local.ResolveForMath(request) : resolver.Resolve(request);

        string? documentMathFamily = null;
        async ValueTask<string> ResolveDocumentMathFamilyAsync()
        {
            const string fallback = "Cambria Math";
            if (documentMathFamily is not null) return documentMathFamily;
            string? requested = document.Settings.MathFontFamily;
            if (string.IsNullOrWhiteSpace(requested) || requested == fallback)
                return documentMathFamily = fallback;

            // Word falls back from an unsuitable document math font.
            var face = ResolveMathFont(new FontRequest(requested));
            var font = await LoadFontAsync(face, fontCache, token).ConfigureAwait(false);
            return documentMathFamily = font?.TryGetMathConstants(out _) == true ? requested : fallback;
        }

        var candidates = new List<(DocxParagraph Paragraph, DocxEquation Equation, DocxEquation SourceEquation, OpenTypeFont? ParentMetrics, IReadOnlyList<OpenTypeFont> ControlFaces)>();
        Dictionary<DocxEquation, DocxPreparedMathParagraph>? metricOnlyLayouts = null;
        var groups = new Dictionary<(string StableId, int FaceIndex), (OpenTypeFont Font, Dictionary<ushort, int> Glyphs,
            HashSet<(ushort Glyph, int Unicode)>? Aliases)>();
        var runKeys = new Dictionary<DocxMathRun, (string StableId, int FaceIndex)>();
        var controlFaces = new Dictionary<OpenTypeFont, (Dictionary<ushort, int> Glyphs, Dictionary<ushort, int> Operators,
            Dictionary<ushort, int> AssemblyParts, HashSet<(int Point, bool Horizontal)> Characters)>(ReferenceEqualityComparer.Instance);
        var controlKeys = new Dictionary<IDocxMathControl, (string StableId, int FaceIndex)>(ReferenceEqualityComparer.Instance);
        var unavailableControlFaces = new HashSet<OpenTypeFont>(ReferenceEqualityComparer.Instance);
        var staticSources = DocxBlockTraversal.EnumerateStaticStorySources(document, token).ToArray();
        foreach (var owner in DocxMathParagraphPolicy.EnumeratePreparationCandidates(document, token, includePageCountDependencies: true)
            .Select(paragraph => (Paragraph: paragraph, HasPageInputs: true, NeedsFinalCount: true))
            .Concat(DocxMathParagraphPolicy.EnumerateStaticPreparationCandidates(document, staticSources, token)
                .Select(owner => (owner.Paragraph, owner.HasPageInputs, NeedsFinalCount: false)))
            .Concat(DocxMathParagraphPolicy.EnumerateInlineBoxPreparationCandidates(document, staticSources, token)
                .Concat(DocxMathParagraphPolicy.EnumerateFloatingBoxPreparationCandidates(document, staticSources, token))
                .Select(paragraph => (Paragraph: paragraph, HasPageInputs: true, NeedsFinalCount: true))))
        {
            token.ThrowIfCancellationRequested();
            DocxParagraph paragraph = owner.Paragraph;
            var sourceEquations = DocxMathParagraphPolicy.GetPreparationEquations(paragraph, owner.HasPageInputs, token);
            if (sourceEquations.Count == 0) { continue; }
            // NUMPAGES in flow content needs finalized pagination. Discover it while
            // traversing the existing candidates, without loading unused math fonts.
            if (pageCount is null && owner.NeedsFinalCount &&
                paragraph.Runs.Any(run => run.FieldKind == DocxFieldKind.NumPages))
            {
                deferredPageCountEquations.AddRange(sourceEquations);
                continue;
            }
            bool standalone = DocxMathParagraphPolicy.GetStandaloneRow(paragraph) is not null;
            var displayRows = DocxMathParagraphPolicy.GetDisplaySourceEquations(paragraph, token);
            var mixedRows = sourceEquations.Any(equation => equation.Display)
                ? DocxMathParagraphPolicy.GetMixedSourceEquations(paragraph, token) : null;
            foreach (DocxEquation sourceEquation in sourceEquations)
            {
                bool displayStyle = sourceEquation.Display && mixedRows?.Contains(sourceEquation) != true ||
                    standalone || displayRows.Contains(sourceEquation);
                // Document defaults belong to the preparation context, including
                // stories parsed without paragraph-level document settings.
                // Keep the original source identity as the prepared-map key.
                DocxEquation equation = sourceEquation.Display == displayStyle &&
                    ReferenceEquals(sourceEquation.LimitSettings, document.Settings.MathLimitSettings)
                    ? sourceEquation : sourceEquation with { Display = displayStyle,
                        LimitSettings = document.Settings.MathLimitSettings };
                if (!DocxMathLayout.TryGetRuns(equation, token, out IReadOnlyList<DocxMathRunSource> mathRuns)) { continue; }
                var controls = DocxMathLayout.GetControlSources(equation, token);
                var metricControls = DocxMathLayout.GetMetricOnlyControls(equation, mathRuns, token, controls);
                if (!mathRuns.Any(source => source.Run.Text.Text.Length != 0) &&
                    metricControls.Count != 0 && metricControls.Count == controls.Count)
                {
                    // No painted source glyphs: load only the existing conversion
                    // metric owner, without creating a PDF subset or glyph map.
                    var metricFonts = new Dictionary<IDocxMathControl, OpenTypeFont?>(ReferenceEqualityComparer.Instance);
                    foreach (var control in metricControls)
                    {
                        token.ThrowIfCancellationRequested();
                        string family = control.ControlFontFamily ?? await ResolveDocumentMathFamilyAsync().ConfigureAwait(false);
                        var face = ResolveMathFont(new FontRequest(family));
                        metricFonts.Add(control, await LoadFontAsync(face, fontCache, token).ConfigureAwait(false));
                    }
                    var metricFont = metricControls.Count == 1 ? metricFonts[metricControls[0]] :
                        await LoadFontAsync(ResolveMathFont(new FontRequest(
                            await ResolveDocumentMathFamilyAsync().ConfigureAwait(false))), fontCache, token).ConfigureAwait(false);
                    if (DocxMathLayout.TryMeasure(equation, _ => null, token, out var emptyBox, out _, metricFont,
                        resolveControlMetrics: control => metricFonts.GetValueOrDefault(control)) &&
                        emptyBox is not null && TryPrepareMathParagraph(paragraph, equation, sourceEquation, emptyBox, token, out var emptyLayout))
                        (metricOnlyLayouts ??= new(ReferenceEqualityComparer.Instance)).Add(sourceEquation, emptyLayout!);
                    continue;
                }
                OpenTypeFont? parentMetrics = null;
                List<OpenTypeFont>? controlOwners = null;
                if (DocxMathLayout.NeedsParentFractionMetrics(equation, mathRuns, token))
                {
                    FontFaceResolution parent = ResolveMathFont(new FontRequest(
                        await ResolveDocumentMathFamilyAsync().ConfigureAwait(false)));
                    parentMetrics = await LoadFontAsync(parent, fontCache, token).ConfigureAwait(false);
                    if (parentMetrics is null || !parentMetrics.TryGetMathConstants(out _)) { continue; }
                }
                bool valid = true;
                // Empty neighbors have no literal source to discover their font.
                // Use the same conversion-owned cache; no unused PDF subset.
                foreach (var control in metricControls)
                    if (!await TryPrepareControlAsync(control).ConfigureAwait(false)) { valid = false; break; }
                if (!valid) continue;
                if (mathRuns.Count == 0 &&
                    (DocxMathLayout.GetStandaloneControl(equation, token) is not { } controlOwner || !await TryPrepareControlAsync(controlOwner).ConfigureAwait(false)))
                    continue;
                foreach (DocxMathRunSource source in mathRuns)
                {
                    token.ThrowIfCancellationRequested();
                    foreach (IDocxMathControl control in source.ControlOwners)
                        if (!await TryPrepareControlAsync(control).ConfigureAwait(false)) { valid = false; break; }
                    if (!valid) { break; }
                    DocxMathRun run = source.Run;
                    if (run.Text.Text.Length == 0) continue;
                    string? authoredFamily = run.NormalText ? run.ExplicitFontFamily ?? run.Text.FontFamily :
                        run.NormalTextValue is false ? null : run.ExplicitFontFamily;
                    string family = authoredFamily ?? await ResolveDocumentMathFamilyAsync().ConfigureAwait(false);
                    FontRequest request = run.NormalText ? new(family, run.Text.Bold, run.Text.Italic) : new(family);
                    FontFaceResolution resolution = run.NormalText ? resolver.Resolve(request) : ResolveMathFont(request);
                    // A normal-text face owns its authored weight/slant. Missing
                    // styles need separate synthetic-emission qualification.
                    if (run.NormalText && !resolution.HasMathTable &&
                        (request.Bold != resolution.Bold || request.Italic != resolution.Italic))
                        { valid = false; break; }
                    OpenTypeFont? font = await LoadFontAsync(resolution, fontCache, token).ConfigureAwait(false);
                    if (font is null || !font.HasTrueTypeOutlines) { valid = false; break; }
                    var key = (resolution.Source.StableId, resolution.FontFaceIndex);
                    if (!groups.TryGetValue(key, out var group)) { group = (font, new Dictionary<ushort, int>(), null); groups.Add(key, group); }
                    DocxMathRowLayout.TryGetRenderCodePoints(new DocxMathRow([run]), token, out IReadOnlyList<int> points, out _);
                    foreach (int point in points)
                    {
                        ushort glyph = DocxMathRowLayout.MapRenderGlyph(font, point);
                        if (glyph == 0 || source.ScriptLevel != 0 && !source.UseCanonicalGlyphs && !run.NormalText &&
                            !font.TryGetMathScriptGlyph(glyph, source.ScriptLevel, token, out glyph))
                        { valid = false; break; }
                        bool mapped = group.Glyphs.TryGetValue(glyph, out int existing);
                        if (mapped && existing != point)
                        {
                            // Keep every authored identity for PDF encoding. The
                            // existing preferred view still owns control eligibility.
                            group.Aliases ??= [];
                            group.Aliases.Add((glyph, existing));
                            group.Aliases.Add((glyph, point));
                        }
                        if (!mapped || existing != 0x20 && point == 0x20) { group.Glyphs[glyph] = point; }
                    }
                    groups[key] = group;
                    if (!valid) { break; }
                    runKeys[run] = key;
                }
                if (valid) { candidates.Add((paragraph, equation, sourceEquation, parentMetrics, controlOwners ?? [])); }

                async ValueTask<bool> TryPrepareControlAsync(IDocxMathControl control)
                {
                    token.ThrowIfCancellationRequested();
                    IReadOnlyList<int> controlPoints = DocxMathLayout.GetControlCodePoints(control);
                    if (!controlKeys.TryGetValue(control, out var controlKey))
                    {
                        string family = control.ControlFontFamily ?? await ResolveDocumentMathFamilyAsync().ConfigureAwait(false);
                        FontFaceResolution controlFace = ResolveMathFont(new FontRequest(family));
                        OpenTypeFont? controlFont = await LoadFontAsync(controlFace, fontCache, token).ConfigureAwait(false);
                        if (controlFont is null || (controlPoints.Count != 0 && !controlFont.HasTrueTypeOutlines) || !controlFont.TryGetMathConstants(out _))
                            return false;
                        controlKey = (controlFace.Source.StableId, controlFace.FontFaceIndex);
                        // Metric-only controls retain the conversion-owned font
                        // without preparing an unused PDF subset or glyph map.
                        if (controlPoints.Count != 0)
                        {
                            if (!groups.TryGetValue(controlKey, out var controlGroup))
                            { controlGroup = (controlFont, new Dictionary<ushort, int>(), null); groups.Add(controlKey, controlGroup); }
                            if (!controlFaces.TryGetValue(controlFont, out var face))
                            {
                                face = (controlGroup.Glyphs, new Dictionary<ushort, int>(), new Dictionary<ushort, int>(), []);
                                controlFaces.Add(controlFont, face);
                            }
                            bool horizontal = control is DocxMathGroupCharacter ||
                                control is DocxMathDecoration decoration && DocxMathLayout.UsesWideMathAccent(decoration, token);
                            foreach (int point in controlPoints)
                            {
                                if (!horizontal && control is (DocxMathDecoration or DocxMathDelimiter { GrowValue: false }))
                                {
                                    ushort canonical = controlFont.MapCodePoint(point);
                                    if (canonical == 0) return false;
                                    if (!TryRegisterOperatorGlyph(face.Operators, canonical, point))
                                        unavailableControlFaces.Add(controlFont);
                                    // A fixed mark registers its authored glyph.
                                    // A later growing control adds its own variants.
                                    continue;
                                }
                                if (face.Characters.Contains((point, horizontal))) continue;
                                ushort glyph = controlFont.MapCodePoint(point);
                                double extent = 0d;
                                bool found = false;
                                while (horizontal ? controlFont.TryGetMathHorizontalVariant(glyph, extent, token, out var variant) :
                                    controlFont.TryGetMathVerticalVariant(glyph, extent, token, out variant))
                                {
                                    found = true;
                                    if (!TryRegisterOperatorGlyph(face.Operators, variant.Glyph, point))
                                        unavailableControlFaces.Add(controlFont);
                                    extent = variant.Advance + 1d;
                                }
                                OpenTypeMathGlyphAssembly? assembly = null;
                                bool assembled = horizontal ? controlFont.TryGetMathHorizontalAssembly(glyph, token, out assembly) :
                                    (control is DocxMathRadical or DocxMathDelimiter) && controlFont.TryGetMathVerticalAssembly(glyph, token, out assembly);
                                if (assembled && assembly is not null)
                                {
                                    foreach (var part in assembly.Parts)
                                    {
                                        token.ThrowIfCancellationRequested();
                                        found = true;
                                        // Physical parts may be shared by different symbols.
                                        // Their enclosing ActualText owns the logical scalar;
                                        // an existing authored/ready glyph keeps its Unicode map.
                                        face.AssemblyParts.TryAdd(part.Glyph, point);
                                    }
                                }
                                if (!found) return false;
                                face.Characters.Add((point, horizontal));
                            }
                        }
                        controlKeys.Add(control, controlKey);
                    }
                    if (controlPoints.Count != 0) (controlOwners ??= []).Add(groups[controlKey].Font);
                    return true;
                }
            }
        }
        foreach (var face in controlFaces)
        {
            token.ThrowIfCancellationRequested();
            // Publish implicit operators after all authored glyphs are known.
            // A source alias needs a separate encoding owner; keep control fallback
            // rather than changing that source character's Unicode identity.
            if (face.Value.Operators.Any(v => face.Value.Glyphs.TryGetValue(v.Key, out int point) && point != v.Value))
            { unavailableControlFaces.Add(face.Key); continue; }
            if (unavailableControlFaces.Contains(face.Key)) { continue; }
            foreach (var glyph in face.Value.Operators) { face.Value.Glyphs[glyph.Key] = glyph.Value; }
            foreach (var glyph in face.Value.AssemblyParts) { face.Value.Glyphs.TryAdd(glyph.Key, glyph.Value); }
        }
        var fonts = new Dictionary<(string StableId, int FaceIndex), PdfFontResource>();
        foreach (var group in groups)
        {
            token.ThrowIfCancellationRequested();
            IEnumerable<(ushort Glyph, int Unicode)> mappings = group.Value.Glyphs.Select(pair => (pair.Key, pair.Value));
            if (group.Value.Aliases is { } aliases) mappings = mappings.Concat(aliases);
            var resource = new PdfFontResource("Eq" + (fonts.Count + 1), PdfEmbeddedFont.CreateForGlyphMappings(group.Value.Font, mappings, token));
            fonts.Add(group.Key, resource);
            resources.Add(resource);
        }
        var layouts = metricOnlyLayouts ?? new Dictionary<DocxEquation, DocxPreparedMathParagraph>(ReferenceEqualityComparer.Instance);
        foreach (var candidate in candidates)
        {
            token.ThrowIfCancellationRequested();
            if (candidate.ControlFaces.Any(unavailableControlFaces.Contains)) { continue; }
            IMemoryReservation? assemblyStorage = OoxMemory.Reserve(OoxConversionBudget.Current?.Models, 0);
            try
            {
                if (!DocxMathLayout.TryMeasure(candidate.Equation,
                    run => runKeys.TryGetValue(run, out var key) ? fonts[key] : null, token, out DocxMathBox? box, out _, candidate.ParentMetrics,
                    control => controlKeys.TryGetValue(control, out var controlKey) && fonts.TryGetValue(controlKey, out var resource) ? resource : null,
                    control => controlKeys.TryGetValue(control, out var controlKey) && fontCache.TryGetValue(controlKey, out var metricFont) ? metricFont : null,
                    assemblyStorage: assemblyStorage) ||
                    box is null || box.Glyphs.Count == 0) { continue; }
                if (TryPrepareMathParagraph(candidate.Paragraph, candidate.Equation, candidate.SourceEquation, box, token, out var prepared))
                {
                    if (assemblyStorage is not null)
                    {
                        long retainedParts = 0;
                        foreach (var glyph in box.Glyphs)
                        {
                            token.ThrowIfCancellationRequested();
                            retainedParts = checked(retainedParts + glyph.AssemblyParts.Count);
                        }
                        OoxMemory.Resize(assemblyStorage, checked(DocxMathGlyphAssembly.PartCapacity * retainedParts));
                    }
                    layouts.Add(candidate.SourceEquation, prepared!);
                    // The existing model group retains successful capacity until its
                    // final layout/painting user. Failed preparation refunds here.
                    assemblyStorage = null;
                }
            }
            finally { assemblyStorage?.Dispose(); }
        }
        return layouts;
    }

    private static bool TryRegisterOperatorGlyph(Dictionary<ushort, int> glyphs, ushort glyph, int point)
    {
        if (glyphs.TryGetValue(glyph, out int previous) && previous != point) { return false; }
        glyphs[glyph] = point;
        return true;
    }

    private static bool TryPrepareMathParagraph(DocxParagraph paragraph, DocxEquation measured, DocxEquation source,
        DocxMathBox box, CancellationToken token, out DocxPreparedMathParagraph? prepared)
    {
        prepared = null;
        double factor = 1d;
        if (measured.Display && !DocxMathParagraphPolicy.TryGetDisplayLineSpacingFactor(paragraph, out factor) ||
            !DocxMathLayout.TryGetLineMetrics(box, token, out double above, out double height, factor)) return false;
        if (measured.Display && paragraph.LineSpacingPoints is { } minimum && minimum > height)
        {
            // A content-driven minimum grows the line slot before its baseline;
            // intrinsic math ink and the descent floor remain unchanged.
            above += minimum - height;
            height = minimum;
        }
        if (source.Content.Bookmarks.Count != 0 && box.BookmarkPoints.Count != 0)
        {
            // The equation row owns the prepared line frame. Nested argument
            // points retain their own measured tops within that frame.
            var roots = new HashSet<DocxMathBookmark>(
                source.Content.Bookmarks.Select(boundary => boundary.Source), ReferenceEqualityComparer.Instance);
            var points = new DocxMathBookmarkPoint[box.BookmarkPoints.Count];
            for (int index = 0; index < points.Length; index++)
            {
                token.ThrowIfCancellationRequested();
                var point = box.BookmarkPoints[index];
                points[index] = roots.Contains(point.Source) ? point with { Top = above } : point;
            }
            box = box with { BookmarkPoints = points };
        }
        prepared = new(source, box, above, height) { UsesDisplayStyle = measured.Display };
        return true;
    }
}
