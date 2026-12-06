using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static DocxMathScripts? GetScripts(DocxEquation equation) =>
        GetScriptArgument(equation.Content);

    private static DocxMathScripts? GetScriptArgument(DocxMathRow argument) =>
        GetSupportedScripts(GetSingleSupportedChild(argument));

    private static DocxMathScripts? GetSupportedScripts(DocxMathNode? node) =>
        node is DocxMathScripts { HasUnsupportedProperties: false } scripts &&
        (scripts.Subscript is not null || scripts.Superscript is not null) ? scripts : null;

    private static DocxMathScripts? GetNestedSuperscript(DocxEquation equation, DocxMathScripts parent, int startingLevel) =>
        equation.Display && startingLevel == 0 && !parent.Prescript && parent.Subscript is null &&
        parent.Superscript is { HasSupportedProperties: true } argument &&
        GetScriptArgument(argument) is { Prescript: false, Subscript: null, Superscript: not null } nested ? nested : null;

    private static DocxMathDelimiter? GetDelimitedSuperscriptBase(DocxEquation equation, DocxMathScripts scripts,
        int startingLevel, CancellationToken token)
    {
        if (!equation.Display || startingLevel != 0 ||
            scripts is not { Prescript: false, Subscript: null, Superscript: { } exponent } ||
            GetDelimiter(equation with { Content = scripts.Base }) is not { Arguments: [var operand] } delimiter ||
            !HasDelimiterMarks(delimiter) || !IsLiteral(exponent, allowArgumentSize: true)) return null;

        // The delimiter may wrap literals and one bar fraction. Require
        // literal operands before using the general delimiter composer.
        var argument = equation with { Content = operand };
        DocxMathFraction? fraction = GetFraction(argument) is { TypeValue: null or "bar" } single ? single :
            GetStructuredRow(argument, token, StructuredArgumentKind.BarFraction) is
                { Parts: [{ Structure: DocxMathFraction mixed }] } ? mixed : null;
        return fraction is not null && IsLiteral(fraction.Numerator) && IsLiteral(fraction.Denominator) ? delimiter : null;

        bool IsLiteral(DocxMathRow row, bool allowArgumentSize = false) =>
            DocxMathRowLayout.TryGetRenderCodePoints(row, token, out var glyphs, out _, allowArgumentSize) && glyphs.Count != 0;
    }

    internal static bool IsEmptyScripts(DocxEquation equation, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        return GetScripts(equation) is { Prescript: false } scripts && IsEmptyArgument(scripts.Base, token) &&
            (scripts.Subscript is null || IsEmptyArgument(scripts.Subscript, token, allowArgumentSize: true)) &&
            (scripts.Superscript is null || IsEmptyArgument(scripts.Superscript, token, allowArgumentSize: true));
    }

    private static bool TryMeasureScripts(DocxEquation equation, DocxMathScripts scripts,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token, out DocxMathBox? box, out string? fallback,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, int startingLevel = 0,
        IMemoryReservation? assemblyStorage = null, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont = null)
    {
        box = null; fallback = null;
        if (!TryGetRuns(equation, token, out IReadOnlyList<DocxMathRunSource> sources) ||
            sources.Count == 0 && !IsEmptyScripts(equation, token))
        { fallback = "UnsupportedMathScriptSource"; return false; }
        bool metricOnly = IsEmptyScripts(equation, token);
        var firstSource = sources.FirstOrDefault(source => source.Run.Text.Text.Length != 0);
        OpenTypeFont? font = metricOnly ? resolveControlMetrics?.Invoke(scripts) :
            firstSource is null ? null : resolveFont(firstSource.Run)?.Font.Font;
        if (font is null || !font.TryGetMathConstants(out OpenTypeMathConstants constants))
        { fallback = "MissingMathScriptConstants"; return false; }
        if (!HasValidScriptConstants(constants, equation.Cramped))
        { fallback = "InvalidMathScriptConstants"; return false; }
        double size = metricOnly ? ResolveControlSize(scripts, equation, sources) : firstSource!.Run.Text.FontSize;
        if (!double.IsFinite(size) || size <= 0d)
        { fallback = "InvalidMathScriptSize"; return false; }
        foreach (DocxMathRunSource source in sources)
        {
            token.ThrowIfCancellationRequested();
            if (source.Run.Text.Text.Length == 0) continue;
            if (source.Run.Text.FontSize != size || !source.Run.NormalText && !ReferenceEquals(resolveFont(source.Run)?.Font.Font, font))
            { fallback = "MixedMathScriptMetrics"; return false; }
        }
        double styleSize = size;
        if (startingLevel != 0 && !DocxMathArgumentMetrics.TryGetNominalScriptFontSize(font, size, startingLevel, out styleSize))
        { fallback = "MissingMathScriptScale"; return false; }
        DocxEquation baseEquation = equation with { Content = scripts.Base };
        var delimiter = GetDelimitedSuperscriptBase(equation, scripts, startingLevel, token);
        bool structuredBase = delimiter is not null || GetFraction(baseEquation) is not null;
        // Discovery has already bounded the fraction and delimiter operands.
        bool measuredBase = structuredBase
            ? TryMeasure(baseEquation, resolveFont, token, out DocxMathBox? basis, out fallback,
                resolveControlFont: delimiter is null ? null : resolveControlFont,
                resolveControlMetrics: resolveControlMetrics, assemblyStorage: assemblyStorage)
            : TryMeasureLiteralArgument(scripts.Base, resolveFont, font, size, startingLevel, token, out basis, out fallback, out _, exportFontSize: true);
        if (!measuredBase || basis is null) { fallback ??= "EmptyMathScriptBase"; return false; }
        if (basis.Glyphs.Any(glyph => !ReferenceEquals(glyph.Font.Font.Font, font) &&
            (delimiter is null || !ReferenceEquals(glyph.ControlOwner, delimiter))))
            { fallback = "MixedMathScriptBaseMetrics"; return false; }
        DocxMathBox? subscript = null, superscript = null;
        int argumentLevel = Math.Min(2, startingLevel + 1);
        if (scripts.Subscript is { } sub && (!TryMeasureScriptArgument(sub, resolveFont, font, size, token, out subscript, out fallback,
            argumentLevel, useCanonicalGlyphs: scripts.Prescript) ||
            subscript is null)) { fallback ??= "EmptyMathSubscript"; return false; }
        if (scripts.Superscript is { } sup)
        {
            var childEquation = equation with { Content = sup };
            var nested = GetNestedSuperscript(equation, scripts, startingLevel);
            bool measured = nested is not null
                ? TryMeasureScripts(childEquation, nested, resolveFont, token, out superscript, out fallback,
                    resolveControlMetrics, argumentLevel, assemblyStorage)
                : TryMeasureScriptArgument(sup, resolveFont, font, size, token, out superscript, out fallback, argumentLevel,
                    useCanonicalGlyphs: scripts.Prescript);
            if (!measured || superscript is null) { fallback ??= "EmptyMathSuperscript"; return false; }
            if (nested is not null)
                superscript = WithStandaloneBookmarks(childEquation, superscript, token);
        }
        double scale = styleSize / font.UnitsPerEm;
        double Value(OpenTypeMathConstant field) => constants.GetValue(field) * scale;
        bool boxBase = structuredBase || basis.Glyphs.Count > 1;
        if (!boxBase)
        {
            // An empty literal base is one metric-only placeholder atom,
            // with the same extended-shape classification as its font glyph.
            ushort glyph = basis.Glyphs.Count == 0 ? font.MapCodePoint(HiddenPlaceholderCodePoint) : basis.Glyphs[0].OriginalGlyph;
            if (!font.TryIsMathExtendedShape(glyph, out boxBase))
            { fallback = "InvalidMathExtendedShapeCoverage"; return false; }
        }
        GetScriptShifts(constants, scale, basis, subscript, superscript,
            boxBase, equation.Cramped, out double up, out double down);
        double baseX = 0d, subX, supX, trailing = Value(OpenTypeMathConstant.SpaceAfterScript);
        if (scripts.Prescript)
        {
            // Word scales the canonical glyphs in the shared leading slot.
            // Preserve their advance and keep the unsupported overlap fallback.
            if (basis.Glyphs.Count != 1 || subscript?.Glyphs.Count != 1 || superscript?.Glyphs.Count != 1 ||
                !TryScriptKern(basis.Glyphs[0], subscript.Glyphs[0], -down, superscript: false, token, out _, preceding: true) ||
                !TryScriptKern(basis.Glyphs[0], superscript.Glyphs[0], up, superscript: true, token, out _, preceding: true))
            { fallback = "UnsupportedMathPrescriptFrame"; return false; }
            baseX = Math.Max(subscript.AdvanceWidth, superscript.AdvanceWidth);
            subX = baseX - subscript.AdvanceWidth;
            supX = baseX - superscript.AdvanceWidth;
            trailing = 0d;
        }
        else
        {
            DocxMathGlyphPlacement? last = basis.Glyphs.Count == 0 ? null : basis.Glyphs[^1];
            short correction = 0;
            if (!structuredBase && last is not null && !font.TryGetMathItalicCorrection(last.OriginalGlyph, out correction))
            { fallback = "InvalidMathScriptItalicCorrection"; return false; }
            subX = basis.AdvanceWidth - (last is null ? 0d : correction * last.FontSize / font.UnitsPerEm);
            supX = basis.AdvanceWidth;
            if (basis.Glyphs.Count == 1 && last is not null)
            {
                if (subscript?.Glyphs.Count == 1)
                {
                    if (!TryScriptKern(last, subscript.Glyphs[0], -down, superscript: false, token, out double kern))
                    { fallback = "InvalidMathScriptKern"; return false; }
                    subX += kern;
                }
                if (superscript?.Glyphs.Count == 1)
                {
                    if (!TryScriptKern(last, superscript.Glyphs[0], up, superscript: true, token, out double kern))
                    { fallback = "InvalidMathScriptKern"; return false; }
                    supX += kern;
                }
            }
        }
        double advanceWidth = Math.Max(baseX + basis.AdvanceWidth, Math.Max(subscript is null ? 0d : subX + subscript.AdvanceWidth,
            superscript is null ? 0d : supX + superscript.AdvanceWidth)) + trailing;
        double width = Math.Max(advanceWidth, Math.Max(baseX + basis.Width, Math.Max(subscript is null ? 0d : subX + subscript.Width,
            superscript is null ? 0d : supX + superscript.Width)) + trailing);
        double above = Math.Max(basis.AboveBaseline, Math.Max(subscript is null ? 0d : subscript.AboveBaseline - down,
            superscript is null ? 0d : superscript.AboveBaseline + up));
        double below = Math.Max(basis.BelowBaseline, Math.Max(subscript is null ? 0d : subscript.BelowBaseline + down,
            superscript is null ? 0d : superscript.BelowBaseline - up));
        if (!double.IsFinite(width) || !double.IsFinite(above) || !double.IsFinite(below) ||
            !double.IsFinite(up) || !double.IsFinite(down) || width < 0d || above < 0d || below < 0d || up < 0d || down < 0d || subX < 0d)
        { fallback = "InvalidMathScriptExtent"; return false; }
        var glyphs = new List<DocxMathGlyphPlacement>(basis.Glyphs.Count + (subscript?.Glyphs.Count ?? 0) + (superscript?.Glyphs.Count ?? 0));
        var rules = new List<DocxMathRulePlacement>(basis.Rules.Count);
        List<DocxMathBookmarkPoint>? bookmarks = null;
        Append(basis, baseX, 0d);
        if (subscript is not null) { Append(subscript, subX, -down); }
        if (superscript is not null) { Append(superscript, supX, up); }
        double? enclosureBelow = null;
        if (subscript is not null)
        {
            double descent = below;
            foreach (var glyph in subscript.Glyphs)
            {
                token.ThrowIfCancellationRequested();
                OpenTypeFont argumentFont = glyph.Font.Font.Font;
                descent = Math.Max(descent, down - glyph.BaselineY +
                    Math.Max(0d, -argumentFont.Os2.TypographicDescender * glyph.FontSize / argumentFont.UnitsPerEm));
            }
            enclosureBelow = descent;
        }
        box = new DocxMathBox(width, above, below, glyphs)
        { BookmarkPoints = bookmarks is null ? [] : bookmarks, LogicalAdvance = advanceWidth == width ? null : advanceWidth, Rules = rules, ParentMetrics = basis.ParentMetrics ?? (basis.Glyphs.Count == 0 ? new(font, styleSize) : null),
            EnclosureBelowBaseline = enclosureBelow };
        fallback = null;
        return true;

        void Append(DocxMathBox child, double x, double baseline)
        {
            AppendBookmarkPoints(ref bookmarks, child, x, baseline, token);
            foreach (DocxMathGlyphPlacement glyph in child.Glyphs)
            {
                token.ThrowIfCancellationRequested();
                glyphs.Add(glyph with { X = glyph.X + x, BaselineY = glyph.BaselineY + baseline });
            }
            foreach (DocxMathRulePlacement rule in child.Rules)
            {
                token.ThrowIfCancellationRequested();
                rules.Add(rule with { X = rule.X + x, Y = rule.Y + baseline });
            }
        }
    }

    private static bool TryMeasureScriptArgument(DocxMathRow argument, Func<DocxMathRun, PdfFontResource?> resolveFont,
        OpenTypeFont metricFont, double size, CancellationToken token, out DocxMathBox? child, out string? fallback,
        int startingLevel = 1, bool useCanonicalGlyphs = false)
    {
        child = null; fallback = "UnsupportedMathScriptArgument";
        return DocxMathArgumentMetrics.TryGetScriptLevel(argument, out int level, startingLevel) &&
            TryMeasureLiteralArgument(argument, resolveFont, metricFont, size, level, token, out child, out fallback, out _,
                exportFontSize: true, allowArgumentSize: true, useCanonicalGlyphs: useCanonicalGlyphs);
    }

    private static bool HasValidScriptConstants(OpenTypeMathConstants constants, bool cramped)
    {
        ReadOnlySpan<OpenTypeMathConstant> required = [OpenTypeMathConstant.SubscriptShiftDown, OpenTypeMathConstant.SubscriptTopMax,
            OpenTypeMathConstant.SubscriptBaselineDropMin,
            cramped ? OpenTypeMathConstant.SuperscriptShiftUpCramped : OpenTypeMathConstant.SuperscriptShiftUp,
            OpenTypeMathConstant.SuperscriptBottomMin,
            OpenTypeMathConstant.SuperscriptBaselineDropMax, OpenTypeMathConstant.SubSuperscriptGapMin,
            OpenTypeMathConstant.SuperscriptBottomMaxWithSubscript, OpenTypeMathConstant.SpaceAfterScript];
        foreach (OpenTypeMathConstant field in required)
            if (constants.GetValue(field) < 0) { return false; }
        return true;
    }

    private static void GetScriptShifts(OpenTypeMathConstants constants, double scale, DocxMathBox basis,
        DocxMathBox? subscript, DocxMathBox? superscript, bool boxBase, bool cramped, out double up, out double down)
    {
        double Value(OpenTypeMathConstant field) => constants.GetValue(field) * scale;
        up = down = 0d;
        if (superscript is not null)
            up = Math.Max(Value(cramped ? OpenTypeMathConstant.SuperscriptShiftUpCramped : OpenTypeMathConstant.SuperscriptShiftUp), Math.Max(
                boxBase ? basis.AboveBaseline - Value(OpenTypeMathConstant.SuperscriptBaselineDropMax) : 0d,
                superscript.BelowBaseline + Value(OpenTypeMathConstant.SuperscriptBottomMin)));
        if (subscript is not null)
            down = Math.Max(Value(OpenTypeMathConstant.SubscriptShiftDown), Math.Max(
                subscript.AboveBaseline - Value(OpenTypeMathConstant.SubscriptTopMax),
                boxBase ? basis.BelowBaseline + Value(OpenTypeMathConstant.SubscriptBaselineDropMin) : 0d));
        if (subscript is not null && superscript is not null)
        {
            double missing = Math.Max(0d, Value(OpenTypeMathConstant.SubSuperscriptGapMin) -
                (up + down - superscript.BelowBaseline - subscript.AboveBaseline));
            double raise = Math.Min(missing, Math.Max(0d,
                Value(OpenTypeMathConstant.SuperscriptBottomMaxWithSubscript) - (up - superscript.BelowBaseline)));
            up += raise;
            down += missing - raise;
        }
    }

    private static bool TryScriptKern(DocxMathGlyphPlacement basis, DocxMathGlyphPlacement script,
        double scriptBaseline, bool superscript, CancellationToken token, out double result, bool preceding = false)
    {
        result = 0d;
        token.ThrowIfCancellationRequested();
        OpenTypeFont baseFont = basis.Font.Font.Font, scriptFont = script.Font.Font.Font;
        ushort baseGlyph = basis.OriginalGlyph;
        ushort scriptGlyph = script.OriginalGlyph;
        if (scriptGlyph == 0 || !baseFont.TryGetGlyphBounds(baseGlyph, out var baseBounds) ||
            !scriptFont.TryGetGlyphBounds(scriptGlyph, out var scriptBounds)) { return false; }
        double baseScale = basis.FontSize / baseFont.UnitsPerEm, scriptScale = script.FontSize / scriptFont.UnitsPerEm;
        MathKernCorner baseCorner = (superscript, preceding) switch
        {
            (true, false) => MathKernCorner.TopRight,
            (true, true) => MathKernCorner.TopLeft,
            (false, true) => MathKernCorner.BottomLeft,
            _ => MathKernCorner.BottomRight
        };
        MathKernCorner scriptCorner = (superscript, preceding) switch
        {
            (true, false) => MathKernCorner.BottomLeft,
            (true, true) => MathKernCorner.BottomRight,
            (false, true) => MathKernCorner.TopRight,
            _ => MathKernCorner.TopLeft
        };
        double scriptEdge = (superscript ? scriptBounds.YMin : scriptBounds.YMax) * scriptScale;
        double baseEdge = (superscript ? baseBounds.YMax : baseBounds.YMin) * baseScale;
        if (!baseFont.TryGetMathKern(baseGlyph, baseCorner, (scriptBaseline + scriptEdge) / baseScale, out short baseAtScript) ||
            !scriptFont.TryGetMathKern(scriptGlyph, scriptCorner, scriptEdge / scriptScale, out short scriptAtScript) ||
            !baseFont.TryGetMathKern(baseGlyph, baseCorner, baseEdge / baseScale, out short baseAtBase) ||
            !scriptFont.TryGetMathKern(scriptGlyph, scriptCorner, (baseEdge - scriptBaseline) / scriptScale, out short scriptAtBase)) { return false; }
        // The supported leading slot has no corner adjustment or ink crossing
        // the base origin. Leave other leading interactions to a matched control.
        if (preceding)
            return baseAtScript == 0 && scriptAtScript == 0 && baseAtBase == 0 && scriptAtBase == 0 &&
                basis.TextShear == 0d && script.TextShear == 0d &&
                baseBounds.XMin >= 0 && scriptBounds.XMax * scriptScale <= script.Advance;
        // Word lower/upper-pair comparisons favor the greater corner sum.
        // The OpenType overview describes the minimum; retain this deliberate
        // Office behavior with independent glyph/height contrasts and gates.
        result = Math.Max(baseAtScript * baseScale + scriptAtScript * scriptScale,
            baseAtBase * baseScale + scriptAtBase * scriptScale);
        return double.IsFinite(result);
    }
}
