using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private sealed record StructuredPart(DocxMathRow Before, DocxMathNode Structure);
    private sealed record StructuredRow(IReadOnlyList<StructuredPart> Parts, DocxMathRow After);
    private enum StructuredArgumentKind { Any, BarFraction, Radical }

    private static DocxMathNode? GetSupportedStructure(DocxMathNode node, DocxEquation equation, CancellationToken token) =>
        (DocxMathNode?)GetSupportedFraction(node) ?? (DocxMathNode?)GetSupportedScripts(node) ??
        (DocxMathNode?)GetSupportedRadical(node) ?? (DocxMathNode?)GetSupportedDelimiter(node) ??
        (DocxMathNode?)GetSupportedNary(node, equation, token) ?? (DocxMathNode?)GetSupportedFunction(node) ??
        (DocxMathNode?)GetSupportedMatrix(node, token) ?? (DocxMathNode?)GetSupportedEquationArray(node) ??
        (DocxMathNode?)GetSupportedBorderBox(node) ?? (DocxMathNode?)GetSupportedLimit(node, equation.Display) ??
        (DocxMathNode?)GetSupportedDecoration(node, equation.Display, token) ??
        (DocxMathNode?)GetSupportedGroupCharacter(node, equation.Display) ?? node as DocxMathHiddenPhantom;

    private static StructuredRow? GetStructuredRow(DocxEquation equation, CancellationToken token,
        StructuredArgumentKind kind = StructuredArgumentKind.Any)
    {
        var literals = new List<DocxMathNode>();
        List<DocxMathBookmarkBoundary>? bookmarks = null;
        var parts = new List<StructuredPart>();
        foreach (var (node, bookmark) in DocxMathRowLayout.EnumerateItems(equation.Content, token))
        {
            token.ThrowIfCancellationRequested();
            if (bookmark is not null)
            {
                (bookmarks ??= []).Add(new(bookmark, literals.Count));
            }
            else if (node is DocxMathRun) { literals.Add(node); }
            else if (node is not null && GetStructure(node) is { } supported)
            {
                parts.Add(new(new(literals) { Bookmarks = bookmarks is null ? [] : bookmarks }, supported));
                literals = []; bookmarks = null;
            }
            else { return null; }
        }
        // A lone structure is measured by its existing owner, so child
        // delegation below cannot recurse into this same sequence grammar.
        return parts.Count > 1 || parts.Count == 1 && parts[0].Before.Children.Count + literals.Count > 0
            ? new(parts, new(literals) { Bookmarks = bookmarks is null ? [] : bookmarks }) : null;

        DocxMathNode? GetStructure(DocxMathNode node) => kind switch
        {
            StructuredArgumentKind.BarFraction => GetSupportedFraction(node) is { TypeValue: null or "bar" } f ? f : null,
            StructuredArgumentKind.Radical => GetSupportedRadical(node),
            _ => GetSupportedStructure(node, equation, token)
        };
    }

    private static bool TryMeasureStructuredRow(DocxEquation equation, StructuredRow row,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback, OpenTypeFont? parentMetricsFont,
        Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, double? rowControlSize,
        IMemoryReservation? assemblyStorage, int? nestedDepth = null, int startingLevel = 0)
    {
        box = null;
        var glyphs = new List<DocxMathGlyphPlacement>();
        var rules = new List<DocxMathRulePlacement>();
        List<DocxMathBookmarkPoint>? bookmarks = null;
        List<DocxMathBookmarkPoint>? rowBookmarks = null;
        double advance = 0d, width = 0d, above = 0d, below = 0d;
        DocxMathMetricOwner? leadingOwner = null;
        DocxMathRowLayout.RowEdges? leadingEdges = null;
        List<DocxMathDisplayGroup>? displayGroups =
            nestedDepth is null && startingLevel == 0 && SupportsSpacedDisplayGroups(equation, row, token) ? [] : null;
        var trailingKind = DocxMathRowLayout.AtomKind.Ordinary;
        bool afterStructure = false;
        var previousEnd = DocxMathRowLayout.AtomKind.Ordinary;
        foreach (StructuredPart part in row.Parts)
        {
            token.ThrowIfCancellationRequested();
            DocxEquation childEquation = equation with { Content = new([part.Structure]) };
            bool nestedRadical = nestedDepth.HasValue && part.Structure is DocxMathRadical;
            if (!TryGetRuns(childEquation, token, out var childRuns,
                nestedBarDepth: nestedRadical ? MaxNestedBarDepth : nestedDepth ?? MaxNestedBarDepth,
                nestedRadicalDepth: nestedRadical ? nestedDepth.GetValueOrDefault() : MaxNestedRadicalDepth,
                startingLevel: startingLevel))
            { fallback = "UnsupportedMathStructuredRow"; return false; }
            var metricControl = childRuns.Count == 0 ? GetStandaloneControl(childEquation, token) : null;
            if (childRuns.Count == 0 && (metricControl is null || resolveControlMetrics?.Invoke(metricControl) is null))
            { fallback = "MissingMathStructuredControlMetrics"; return false; }
            // Nested box roles pass their actual control owner. The paragraph's
            // nominal size remains the fallback for an unowned top-level row.
            double parentSize = rowControlSize ?? equation.ParentFontSize ?? (childRuns.Count == 0
                ? metricControl!.ControlText?.FontSize ?? double.NaN : childRuns[0].Run.Text.FontSize);
            DocxMathBox? structure;
            bool measured = (nestedDepth, part.Structure) switch
            {
                (int depth, DocxMathFraction fraction) => TryMeasureFraction(childEquation, fraction, resolveFont, token, out structure, out fallback,
                    parentMetricsFont, resolveControlFont, resolveControlMetrics, assemblyStorage, depth),
                (int depth, DocxMathRadical radical) => TryMeasureRadical(childEquation, radical, resolveFont, token, out structure, out fallback,
                    resolveControlFont, resolveControlMetrics, assemblyStorage, depth),
                _ => TryMeasureAtLevel(childEquation, resolveFont, token, out structure, out fallback,
                    parentMetricsFont, resolveControlFont, resolveControlMetrics, parentSize, assemblyStorage, startingLevel)
            };
            if (!measured || structure is null)
            { fallback ??= "UnsupportedMathStructuredRow"; return false; }
            var first = structure.Edges?.First ?? DocxMathRowLayout.AtomKind.Ordinary;
            if (!DocxMathRowLayout.TryMeasure(part.Before, resolveFont, token, out var before, out fallback,
                    scriptLevel: startingLevel, scriptMetricsFont: parentMetricsFont,
                    neighbors: new(Before: afterStructure ? previousEnd : null, After: first)) || before is null)
            { fallback ??= "UnsupportedMathStructuredRow"; return false; }
            AppendLiteral(before);
            // Equation metrics own the gap before each structured atom;
            // child glyph size continues to own its internal geometry.
            if (startingLevel == 0 && before.Edges is { } left)
                advance += DocxMathRowLayout.Glue(left.Last, first) * parentSize / 18d;
            else if (startingLevel == 0 && afterStructure)
                advance += DocxMathRowLayout.Glue(previousEnd, first) * parentSize / 18d;
            int firstGlyph = glyphs.Count;
            Append(structure, advance);
            displayGroups?.Add(new(firstGlyph, glyphs.Count, advance, structure.Width,
                structure.AboveBaseline, structure.BelowBaseline));
            advance += structure.AdvanceWidth;
            afterStructure = true;
            previousEnd = structure.Edges?.Last ?? DocxMathRowLayout.AtomKind.Ordinary;
        }
        if (!DocxMathRowLayout.TryMeasure(row.After, resolveFont, token, out var after, out fallback,
            scriptLevel: startingLevel, scriptMetricsFont: parentMetricsFont, neighbors: new(Before: previousEnd)) ||
            after is null) { return false; }
        AppendLiteral(after);
        width = Math.Max(width, advance);
        if (rowBookmarks is not null)
        foreach (var point in rowBookmarks)
        {
            token.ThrowIfCancellationRequested();
            (bookmarks ??= []).Add(point with { Top = above });
        }
        if (!double.IsFinite(width) || width < 0d || !double.IsFinite(above) || !double.IsFinite(below))
        { fallback = "InvalidMathStructuredRowExtent"; return false; }
        box = new(width, above, below, glyphs)
        { BookmarkPoints = bookmarks is null ? [] : bookmarks, LogicalAdvance = advance == width ? null : advance, Rules = rules, ParentMetrics = leadingOwner,
            BreakableDisplayGroups = displayGroups,
            Edges = leadingEdges is null ? null : leadingEdges with { Last = trailingKind } };
        fallback = null;
        return true;

        void Append(DocxMathBox child, double x)
        {
            if (child.AdvanceWidth > 0d || child.AboveBaseline + child.BelowBaseline > 0d)
            {
                var edges = child.Edges ?? new(DocxMathRowLayout.AtomKind.Ordinary, DocxMathRowLayout.AtomKind.Ordinary, false);
                leadingEdges ??= edges;
                trailingKind = edges.Last;
            }
            width = Math.Max(width, x + child.Width);
            AppendBookmarkPoints(ref bookmarks, child, x, 0d, token);
            above = Math.Max(above, child.AboveBaseline); below = Math.Max(below, child.BelowBaseline);
            if (child.ParentMetrics is { } owner && (leadingOwner is null || Leading(owner) > Leading(leadingOwner)))
                leadingOwner = owner;
            foreach (var glyph in child.Glyphs) { token.ThrowIfCancellationRequested(); glyphs.Add(glyph with { X = glyph.X + x }); }
            foreach (var rule in child.Rules) { token.ThrowIfCancellationRequested(); rules.Add(rule with { X = rule.X + x }); }
        }

        void AppendLiteral(DocxMathBox literal)
        {
            if (startingLevel == 0 && afterStructure && literal.Edges is { FirstNormalText: false } right)
                advance += DocxMathRowLayout.Glue(previousEnd, right.First) * literal.Glyphs[0].FontSize / 18d;
            // Flattened source rows share the final row top, not the height of
            // the synthetic literal prefix used for operator spacing.
            if (literal.BookmarkPoints.Count != 0)
            {
                AppendBookmarkPoints(ref rowBookmarks, literal, advance, 0d, token);
                literal = literal with { BookmarkPoints = [] };
            }
            Append(literal, advance); advance += literal.AdvanceWidth;
        }

        static double Leading(DocxMathMetricOwner owner) => owner.Font.TryGetMathConstants(out var constants)
            ? constants.GetValue(OpenTypeMathConstant.MathLeading) * owner.Size / owner.Font.UnitsPerEm : 0d;
    }
}
