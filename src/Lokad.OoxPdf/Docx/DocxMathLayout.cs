using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

// Shared discovery retains painted source runs and ordered control owners.
// Nested metric-only controls do not duplicate source runs or PDF resources.
internal sealed record DocxMathRunSource(DocxMathRun Run, int ScriptLevel)
{
    public bool UseCanonicalGlyphs { get; init; }
    public IReadOnlyList<IDocxMathControl> ControlOwners { get; init; } = [];
    public IDocxMathControl? ControlOwner => ControlOwners.Count == 0 ? null : ControlOwners[0];
}

internal static partial class DocxMathLayout
{
    private const int MaxNestedBarDepth = 2;

    public static bool TryGetLineMetrics(DocxMathBox box, CancellationToken token, out double above, out double height,
        double lineSpacingFactor = 1d)
    {
        above = box.AboveBaseline;
        double below = box.BelowBaseline, leading = 0d, naturalLine = 0d;
        height = 0d;
        if (!double.IsFinite(lineSpacingFactor) || lineSpacingFactor <= 0d) { return false; }
        foreach (DocxMathGlyphPlacement glyph in box.Glyphs)
        {
            token.ThrowIfCancellationRequested();
            var font = glyph.Font.Font.Font;
            if (box.ParentMetrics is null)
                above = Math.Max(above, DocxLineMetrics.MeasureTypographicBaselineInset(font, glyph.FontSize));
            if (box.ParentMetrics is null)
                below = Math.Max(below, -font.Os2.TypographicDescender * glyph.FontSize / font.UnitsPerEm);
            if (box.ParentMetrics is null)
                naturalLine = Math.Max(naturalLine, DocxLineMetrics.MeasureTypographicLineHeight(font, glyph.FontSize));
            if (box.ParentMetrics is null && font.TryGetMathConstants(out OpenTypeMathConstants constants))
                leading = Math.Max(leading, constants.GetValue(OpenTypeMathConstant.MathLeading) * glyph.FontSize / font.UnitsPerEm);
        }
        if (box.ParentMetrics is { } parent)
        {
            // An explicit control owns the ordinary baseline floor. Child ink
            // remains in the box extent; a larger child font must not add its
            // unrelated typographic line gap above that occupied frame.
            above = Math.Max(above, DocxLineMetrics.MeasureTypographicBaselineInset(parent.Font,
                OfficePdfTextEmissionProfile.FontSize(parent.Size)));
            // Ordinary automatic spacing belongs to the nominal control too;
            // larger painted children contribute ink, not another line strut.
            naturalLine = DocxLineMetrics.MeasureTypographicLineHeight(parent.Font,
                OfficePdfTextEmissionProfile.FontSize(parent.Size));
            // The same control owns the ordinary descent floor. Larger child
            // ink remains in the box; an unused child-font descender does not.
            below = Math.Max(below, -parent.Font.Os2.TypographicDescender *
                OfficePdfTextEmissionProfile.FontSize(parent.Size) / parent.Font.UnitsPerEm);
            if (parent.Font.TryGetMathConstants(out OpenTypeMathConstants parentConstants))
                leading = Math.Max(0d, parentConstants.GetValue(OpenTypeMathConstant.MathLeading) * parent.Size / parent.Font.UnitsPerEm);
        }
        // MathLeading protects tall ink above the ordinary typographic box.
        // Apply it once to the composed box, rather than once per child/glyph.
        above = Math.Max(above, box.AboveBaseline + leading);
        // Automatic paragraph expansion adds ordinary font-line spacing after
        // the occupied math frame; it does not scale tall ink or its baseline.
        height = above + below + naturalLine * (lineSpacingFactor - 1d);
        // Compressed automatic rows retain the intrinsic glyph box. Their
        // descent shares the spacing factor; reconstruct the baseline from
        // that descent and the reduced font-line advance. Expanded rows keep
        // their independently qualified baseline and add leading afterward.
        if (lineSpacingFactor < 1d) above = height - below * lineSpacingFactor;
        return double.IsFinite(above) && double.IsFinite(height) && height > 0d;
    }

    public static bool TryGetRuns(DocxEquation equation, CancellationToken token, out IReadOnlyList<DocxMathRunSource> runs) =>
        TryGetRuns(equation, token, out runs, MaxNestedBarDepth);

    private static bool TryGetRuns(DocxEquation equation, CancellationToken token, out IReadOnlyList<DocxMathRunSource> runs,
        int nestedBarDepth, int nestedRadicalDepth = MaxNestedRadicalDepth, int startingLevel = 0)
    {
        if (GetFunction(equation) is { } function) { return TryGetFunctionRuns(equation, function, token, out runs); }
        if (GetDelimiter(equation) is { } delimiter) { return TryGetDelimiterRuns(equation, delimiter, token, out runs); }
        var result = new List<DocxMathRunSource>();
        IDocxMathControl? controlOwner = null;
        if (GetMatrix(equation, token) is { } matrix)
        {
            foreach (var row in matrix.Rows)
            foreach (var cell in row.Cells)
            {
                token.ThrowIfCancellationRequested();
                if (IsEmptyMatrixCell(cell, token)) { continue; }
                if (!AddBoxArgumentRows(cell))
                { runs = []; return false; }
            }
            controlOwner = matrix;
        }
        else if (GetEquationArray(equation) is { } array)
        {
            foreach (var row in array.Rows)
            {
                token.ThrowIfCancellationRequested();
                if (!AddRow(row.Content, 0, false)) { runs = []; return false; }
            }
            controlOwner = array;
        }
        else if (GetScripts(equation) is { } scripts)
        {
            if (!AddScriptRows(scripts, startingLevel)) { runs = []; return false; }
        }
        else if (GetFraction(equation) is { } fraction)
        {
            if (!AddFractionRows(fraction, allowScripts: nestedBarDepth == MaxNestedBarDepth, nestedBarDepth))
            { runs = []; return false; }
        }
        else if (GetNary(equation, token) is { } nary)
        {
            var (body, lower, upper) = NaryLayoutRows(nary, token);
            if (!AddBoxArgumentRows(body, allowMatrix: true, allowLiteralDelimiters: true)) { runs = []; return false; }
            foreach (var argument in new[] { lower, upper })
            {
                if (argument is null) { continue; }
                if (!DocxMathArgumentMetrics.TryGetScriptLevel(argument, out int level)) { runs = []; return false; }
                if (!AddRow(argument, level, true)) { runs = []; return false; }
            }
            controlOwner = nary;
        }
        else if (GetRadical(equation) is { } radical)
        {
            if (!AddRadicalRows(radical, nestedRadicalDepth, startingLevel)) { runs = []; return false; }
        }
        else if (GetLimit(equation) is { } limit)
        {
            if (startingLevel != 0 || !DocxMathArgumentMetrics.TryGetScriptLevel(limit.Label, out int level) ||
                !AddRow(limit.Base, 0, false) || !AddRow(limit.Label, level, true))
            { runs = []; return false; }
            controlOwner = limit;
        }
        else if (GetDecoration(equation, token) is { } decoration)
        {
            if (startingLevel != 0 || !AddRow(decoration.Base, 0, false)) { runs = []; return false; }
            controlOwner = decoration;
        }
        else if (GetGroupCharacter(equation) is { } groupCharacter)
        {
            if (startingLevel != 0 || !AddRow(groupCharacter.Base, 0, false)) { runs = []; return false; }
            controlOwner = groupCharacter;
        }
        else if (GetSupportedBorderBox(GetSingleSupportedChild(equation)) is { } border)
        {
            if (startingLevel != 0 || !IsLiteralOrSimpleRightScriptRow(border.Base, token) ||
                !AddBoxArgumentRows(border.Base)) { runs = []; return false; }
            controlOwner = border;
        }
        else if (GetSingleSupportedChild(equation) is DocxMathHiddenPhantom phantom)
        {
            if (startingLevel != 0 || !HasHiddenPhantomLiteral(phantom.Base, token) ||
                !AddRow(phantom.Base, 0, false)) { runs = []; return false; }
        }
        else if (GetStructuredRow(equation, token) is { } compound)
        {
            var sources = new List<DocxMathRunSource>();
            foreach (StructuredPart part in compound.Parts)
            {
                token.ThrowIfCancellationRequested();
                if (!TryGetRowRuns(part.Before, startingLevel, out var before) ||
                    !TryGetRowRuns(new([part.Structure]), startingLevel, out var child))
                { runs = []; return false; }
                sources.AddRange(before); sources.AddRange(child);
            }
            if (!TryGetRowRuns(compound.After, startingLevel, out var after)) { runs = []; return false; }
            sources.AddRange(after); runs = sources;
            return true;
        }
        else if (!AddRow(equation.Content, startingLevel, false)) { runs = []; return false; }
        if (controlOwner is not null && result.Count > 0) { result[0] = result[0] with { ControlOwners = [controlOwner, .. result[0].ControlOwners] }; }
        runs = result;
        return true;

        bool TryGetRowRuns(DocxMathRow row, int level, out IReadOnlyList<DocxMathRunSource> rowRuns) =>
            TryGetRuns(equation with { Content = row }, token, out rowRuns, MaxNestedBarDepth, startingLevel: level);

        bool AddRadicalRows(DocxMathRadical radical, int remainingDepth, int level = 0)
        {
            if (radical.DegreeHidden == true && radical.Degree.Children.Count != 0 &&
                !DocxMathRowLayout.TryGetRenderCodePoints(radical.Degree, token, out _, out _)) return false;
            int first = result.Count;
            var radicand = RadicandForLayout(radical);
            if (level != 0)
            {
                if (!TryGetRowRuns(radicand, level, out var radicandRuns)) return false;
                result.AddRange(radicandRuns);
            }
            else if (GetNestedRadicalArgument(equation, radicand, remainingDepth, token) is { } row)
            {
                var part = row.Parts[0];
                if (!AddRow(part.Before, 0, false) || !AddRadicalRows((DocxMathRadical)part.Structure, remainingDepth - 1) ||
                    !AddRow(row.After, 0, false)) return false;
            }
            else if (!(remainingDepth == MaxNestedRadicalDepth ? AddBoxArgumentRows(radicand, allowMatrix: true) :
                AddRow(radicand, 0, false))) return false;
            if (radical.DegreeHidden != true &&
                (!DocxMathArgumentMetrics.TryGetScriptLevel(radical.Degree, out int degreeLevel, startingLevel: 2) ||
                !AddRow(radical.Degree, degreeLevel, true))) return false;
            if (result.Count > first)
                result[first] = result[first] with { ControlOwners = [radical, .. result[first].ControlOwners] };
            return true;
        }

        bool AddBoxArgumentRows(DocxMathRow argument, bool allowMatrix = false, bool allowLiteralDelimiters = false)
        {
            var child = equation with { Content = argument };
            // Matrix cells share mixed fraction/script rows with outer boxes,
            // but cannot admit another grid. Append each child's sources now so
            // mixed and ordinary cells retain their complete authored order.
            if (allowMatrix && GetMatrix(child, token) is not null || HasMixedBoxArgument(child, token, allowMatrix, allowLiteralDelimiters))
            {
                if (!TryGetRuns(child, token, out var sources)) return false;
                result.AddRange(sources);
                return true;
            }
            return GetScripts(child) is { } childScripts ? AddScriptRows(childScripts) : AddArgumentRows(argument);
        }

        bool AddFractionRows(DocxMathFraction fraction, bool allowScripts = false, int remainingDepth = 0)
        {
            int first = result.Count;
            bool skewed = fraction.TypeValue == "skw";
            int level = skewed || equation.Display ? 0 : 1;
            var numeratorRow = GetStructuredFractionArgument(equation, fraction, fraction.Numerator, remainingDepth, token, numerator: true);
            var denominatorRow = GetStructuredFractionArgument(equation, fraction, fraction.Denominator, remainingDepth, token, numerator: false);
            if (numeratorRow is not null && denominatorRow is not null) return false;
            allowScripts &= numeratorRow is null && denominatorRow is null;
            if (!AddArgument(fraction.Numerator, numeratorRow) || !AddArgument(fraction.Denominator, denominatorRow)) return false;
            if (skewed && result.Count > first)
                result[first] = result[first] with { ControlOwners = [fraction, .. result[first].ControlOwners] };
            return true;

            bool AddArgument(DocxMathRow argument, StructuredRow? row)
            {
                if (allowScripts && !skewed && GetScriptArgument(argument) is { } child)
                    return AddScriptRows(child, level, literalBase: true);
                if (row is null) return AddRow(argument, level, false);
                StructuredPart part = row.Parts[0];
                return AddRow(part.Before, level, false) && (part.Structure switch
                {
                    DocxMathFraction childFraction => AddFractionRows(childFraction, remainingDepth: remainingDepth - 1),
                    DocxMathRadical radical => AddRadicalRows(radical, MaxNestedRadicalDepth, level),
                    _ => false
                }) && AddRow(row.After, level, false);
            }
        }

        bool AddScriptRows(DocxMathScripts script, int startingLevel = 0, bool literalBase = false)
        {
            if (script.Prescript && (!equation.Display || startingLevel != 0 || literalBase)) return false;
            literalBase |= script.Prescript || startingLevel != 0;
            if (!literalBase && GetDelimitedSuperscriptBase(equation, script, startingLevel, token) is { } delimiter)
            {
                if (!TryGetDelimiterRuns(equation with { Content = script.Base }, delimiter, token, out var sources)) return false;
                result.AddRange(sources);
            }
            else if (!(literalBase ? AddRow(script.Base, startingLevel, false) : AddArgumentRows(script.Base))) return false;
            if (!literalBase && GetNestedSuperscript(equation, script, startingLevel) is { } nested)
                return AddScriptRows(nested, startingLevel + 1);
            foreach (DocxMathRow? argument in new[] { script.Subscript, script.Superscript })
            {
                if (argument is null) { continue; }
                if (!DocxMathArgumentMetrics.TryGetScriptLevel(argument, out int level, Math.Min(2, startingLevel + 1))) { return false; }
                if (!AddRow(argument, level, true, useCanonicalGlyphs: script.Prescript)) return false;
            }
            return true;
        }

        bool AddArgumentRows(DocxMathRow argument)
        {
            // These argument roles admit a literal row or one fraction/stack with
            // literal children. Discovery never recursively expands structures.
            if (GetFraction(equation with { Content = argument }) is { } fraction)
            {
                return AddFractionRows(fraction);
            }
            return AddRow(argument, 0, false);
        }

        bool AddRow(DocxMathRow row, int level, bool allowArgumentSize, bool useCanonicalGlyphs = false)
        {
            if (!DocxMathRowLayout.TryGetRenderCodePoints(row, token, out _, out _, allowArgumentSize)) return false;
            var pending = new Stack<DocxMathNode>();
            pending.Push(row);
            while (pending.TryPop(out DocxMathNode? node))
            {
                token.ThrowIfCancellationRequested();
                if (node is DocxMathRun run) result.Add(new(run, level) { UseCanonicalGlyphs = useCanonicalGlyphs });
                else if (node is DocxMathRow sequence)
                    for (int index = sequence.Children.Count - 1; index >= 0; index--) pending.Push(sequence.Children[index]);
            }
            return true;
        }
    }

    public static bool TryMeasure(DocxEquation equation, Func<DocxMathRun, PdfFontResource?> resolveFont,
        CancellationToken token, out DocxMathBox? box, out string? fallback, OpenTypeFont? parentMetricsFont = null,
        Func<IDocxMathControl, PdfFontResource?>? resolveControlFont = null,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics = null, double? rowControlSize = null,
        IMemoryReservation? assemblyStorage = null) =>
        TryMeasureAtLevel(equation, resolveFont, token, out box, out fallback, parentMetricsFont, resolveControlFont,
            resolveControlMetrics, rowControlSize, assemblyStorage, startingLevel: 0);

    private static bool TryMeasureAtLevel(DocxEquation equation, Func<DocxMathRun, PdfFontResource?> resolveFont,
        CancellationToken token, out DocxMathBox? box, out string? fallback, OpenTypeFont? parentMetricsFont,
        Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, double? rowControlSize,
        IMemoryReservation? assemblyStorage, int startingLevel)
    {
        bool measured = TryMeasureCore(equation, resolveFont, token, out box, out fallback, parentMetricsFont,
            resolveControlFont, resolveControlMetrics, rowControlSize, assemblyStorage, startingLevel);
        if (measured && box is not null) box = WithStandaloneBookmarks(equation, box, token);
        return measured;
    }

    private static bool TryMeasureCore(DocxEquation equation, Func<DocxMathRun, PdfFontResource?> resolveFont,
        CancellationToken token, out DocxMathBox? box, out string? fallback, OpenTypeFont? parentMetricsFont,
        Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, double? rowControlSize,
        IMemoryReservation? assemblyStorage, int startingLevel)
    {
        if (GetMatrix(equation, token) is { } matrix)
            return TryMeasureMatrix(equation, matrix, resolveFont, token, out box, out fallback, resolveControlFont, resolveControlMetrics, rowControlSize, assemblyStorage);
        if (GetEquationArray(equation) is { } array)
            return TryMeasureEquationArray(equation, array, resolveFont, token, out box, out fallback, resolveControlFont, resolveControlMetrics, rowControlSize);
        if (GetFunction(equation) is { } function)
            return TryMeasureFunction(equation, function, resolveFont, token, out box, out fallback, resolveControlFont, resolveControlMetrics, rowControlSize, assemblyStorage);
        if (GetScripts(equation) is { } scripts)
            return TryMeasureScripts(equation, scripts, resolveFont, token, out box, out fallback, resolveControlMetrics,
                startingLevel, assemblyStorage, resolveControlFont);
        if (GetNary(equation, token) is { } nary)
            return TryMeasureNary(equation, nary, resolveFont, token, out box, out fallback, resolveControlFont, resolveControlMetrics, assemblyStorage: assemblyStorage);
        if (GetDelimiter(equation) is { } delimiter)
            return TryMeasureDelimiter(equation, delimiter, resolveFont, token, out box, out fallback,
                resolveControlFont, resolveControlMetrics, parentMetricsFont, rowControlSize, assemblyStorage);
        if (GetRadical(equation) is { } radical)
            return TryMeasureRadical(equation, radical, resolveFont, token, out box, out fallback, resolveControlFont, resolveControlMetrics,
                assemblyStorage, startingLevel: startingLevel);
        if (GetLimit(equation) is { } limit)
            return TryMeasureLimit(equation, limit, resolveFont, token, out box, out fallback, resolveControlFont,
                resolveControlMetrics, startingLevel);
        if (GetDecoration(equation, token) is { } decoration)
            return TryMeasureDecoration(equation, decoration, resolveFont, token, out box, out fallback,
                resolveControlFont, resolveControlMetrics, startingLevel, assemblyStorage);
        if (GetGroupCharacter(equation) is { } groupCharacter)
            return TryMeasureGroupCharacter(equation, groupCharacter, resolveFont, token, out box, out fallback,
                resolveControlFont, assemblyStorage, startingLevel);
        if (GetSupportedBorderBox(GetSingleSupportedChild(equation)) is { } border)
            return TryMeasureBorderBox(equation, border, resolveFont, token, out box, out fallback, resolveControlFont,
                resolveControlMetrics, assemblyStorage);
        if (GetSingleSupportedChild(equation) is DocxMathHiddenPhantom phantom)
            return TryMeasureHiddenPhantom(phantom, resolveFont, token, out box, out fallback);
        if (GetStructuredRow(equation, token) is { } compound)
            return TryMeasureStructuredRow(equation, compound, resolveFont, token, out box, out fallback, parentMetricsFont,
                resolveControlFont, resolveControlMetrics, rowControlSize, assemblyStorage, startingLevel: startingLevel);
        if (GetFraction(equation) is not { } fraction)
            return DocxMathRowLayout.TryMeasure(equation.Content, resolveFont, token, out box, out fallback,
                scriptLevel: startingLevel, scriptMetricsFont: parentMetricsFont);
        return TryMeasureFraction(equation, fraction, resolveFont, token, out box, out fallback, parentMetricsFont,
            resolveControlFont, resolveControlMetrics, assemblyStorage, MaxNestedBarDepth);
    }

    private static bool TryMeasureFraction(DocxEquation equation, DocxMathFraction fraction,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token, out DocxMathBox? box, out string? fallback,
        OpenTypeFont? parentMetricsFont, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, IMemoryReservation? assemblyStorage, int remainingDepth)
    {
        if (fraction.TypeValue == "skw")
            return TryMeasureSkewedFraction(equation, fraction, resolveFont, token, out box, out fallback, resolveControlFont);
        if (IsEmptyFraction(equation))
            return TryMeasureEmptyFraction(equation, fraction, parentMetricsFont ?? resolveControlMetrics?.Invoke(fraction),
                token, out box, out fallback);
        box = null;
        int scriptLevel = equation.Display ? 0 : 1;
        if (!TryGetRuns(equation, token, out IReadOnlyList<DocxMathRunSource> sources, remainingDepth))
        { fallback = "UnsupportedMathFractionSource"; return false; }
        var firstSource = sources.FirstOrDefault(source => source.Run.Text.Text.Length != 0);
        bool metricOnly = firstSource is null;
        if (metricOnly && (fraction.TypeValue == "noBar" || fraction.ControlText is null ||
            !DocxMathRowLayout.HasSupportedTextFormatting(fraction.ControlText, allowBold: false)))
        { fallback = "UnsupportedEmptyFractionControl"; return false; }
        double childNominal = firstSource?.Run.Text.FontSize ?? ResolveControlSize(fraction, equation, sources);
        double parentSize = metricOnly ? childNominal : equation.ParentFontSize ?? childNominal;
        if (!double.IsFinite(parentSize) || parentSize <= 0d || sources.Any(source =>
            source.Run.Text.Text.Length != 0 && source.Run.Text.FontSize != childNominal))
        { fallback = "MixedMathFractionMetrics"; return false; }
        OpenTypeFont? metricOwner = parentMetricsFont ?? (metricOnly ? resolveControlMetrics?.Invoke(fraction) :
            resolveFont(firstSource!.Run)?.Font.Font);
        if (metricOwner is null || !metricOwner.TryGetMathConstants(out OpenTypeMathConstants constants))
        { fallback = "MissingMathFractionConstants"; return false; }
        if (!TryMeasureFractionArgument(fraction.Numerator, denominator: false, out DocxMathBox? numerator, out fallback, out bool emptyNumerator) ||
            !TryMeasureFractionArgument(fraction.Denominator, denominator: true, out DocxMathBox? denominator, out fallback, out bool emptyDenominator) ||
            numerator is null || denominator is null)
        { fallback ??= "EmptyMathFraction"; return false; }
        bool hasEmptyArgument = emptyNumerator || emptyDenominator;
        if (hasEmptyArgument && (fraction.TypeValue == "noBar" || fraction.ControlText is null ||
            !DocxMathRowLayout.HasSupportedTextFormatting(fraction.ControlText, allowBold: false)))
        { fallback = "UnsupportedEmptyFractionControl"; return false; }
        DocxMathGlyphPlacement? first = numerator.Glyphs.FirstOrDefault() ?? denominator.Glyphs.FirstOrDefault();
        // Uniform source nominal size was checked above. Distinct emitted
        // sizes now belong to the supported argument/script roles.
        if (sources.Any(source => source.Run.Text.Text.Length != 0 && !source.Run.NormalText &&
                !ReferenceEquals(resolveFont(source.Run)?.Font.Font, metricOwner)))
        { fallback = "MixedMathFractionMetrics"; return false; }
        RgbColor? ruleColor = first?.Color;
        if (hasEmptyArgument || metricOnly) ruleColor = DocxTextColor.Read(fraction.ControlText!.ColorHex);
        // An authored control owns fraction geometry; argument runs retain
        // their own script sizes and spacing. An unowned control keeps the
        // existing parent/child metric inheritance.
        double controlSize = fraction.ControlFontSize ?? parentSize;
        if (!double.IsFinite(controlSize) || controlSize <= 0d)
        { fallback = "InvalidMathFractionControlSize"; return false; }
        bool ownsControlMetrics = fraction.ControlFontSize is not null && controlSize != parentSize;
        return TryComposeFraction(equation, fraction, metricOwner, constants, controlSize, numerator, denominator,
            ruleColor, ownsControlMetrics || hasEmptyArgument || metricOnly ||
                sources.Any(source => source.Run.Text.Text.Length != 0 && source.Run.NormalText),
            token, out box, out fallback);

        bool TryMeasureFractionArgument(DocxMathRow argument, bool denominator, out DocxMathBox? child,
            out string? reason, out bool empty)
        {
            var childEquation = equation with { Content = argument, Cramped = equation.Cramped || denominator };
            if (GetScripts(childEquation) is { } childScripts)
            {
                empty = false;
                return TryMeasureScripts(childEquation, childScripts, resolveFont, token, out child, out reason,
                    resolveControlMetrics, startingLevel: scriptLevel, assemblyStorage: assemblyStorage);
            }
            if (GetStructuredFractionArgument(equation, fraction, argument, remainingDepth, token, numerator: !denominator) is { } row)
            {
                empty = false;
                int? depth = row.Parts[0].Structure is DocxMathFraction ? remainingDepth - 1 : null;
                return TryMeasureStructuredRow(childEquation, row, resolveFont, token, out child, out reason,
                    metricOwner, resolveControlFont, resolveControlMetrics, parentSize, assemblyStorage, depth, scriptLevel);
            }
            return TryMeasureLiteralArgument(argument, resolveFont, metricOwner, parentSize, scriptLevel, token,
                out child, out reason, out empty, operatorSpacingFontSize: parentSize);
        }
    }

    private static bool TryComposeFraction(DocxEquation equation, DocxMathFraction fraction, OpenTypeFont metricOwner,
        OpenTypeMathConstants constants, double parentSize, DocxMathBox numerator, DocxMathBox denominator,
        RgbColor? ruleColor, bool useParentMetrics, CancellationToken token, out DocxMathBox? box, out string? fallback)
    {
        box = null;
        double scale = parentSize / metricOwner.UnitsPerEm;
        bool stack = fraction.TypeValue == "noBar";
        double axis = 0d, thickness = 0d, numeratorShift, denominatorShift;
        if (stack)
        {
            numeratorShift = constants.GetValue(equation.Display ? OpenTypeMathConstant.StackTopDisplayStyleShiftUp : OpenTypeMathConstant.StackTopShiftUp) * scale;
            denominatorShift = constants.GetValue(equation.Display ? OpenTypeMathConstant.StackBottomDisplayStyleShiftDown : OpenTypeMathConstant.StackBottomShiftDown) * scale;
            double gap = constants.GetValue(equation.Display ? OpenTypeMathConstant.StackDisplayStyleGapMin : OpenTypeMathConstant.StackGapMin) * scale;
            if (numeratorShift < 0d || denominatorShift < 0d || gap < 0d)
            { fallback = "InvalidMathStackConstants"; return false; }
            double missing = Math.Max(0d, gap - (numeratorShift + denominatorShift - numerator.BelowBaseline - denominator.AboveBaseline));
            numeratorShift += missing / 2d;
            denominatorShift += missing / 2d;
        }
        else
        {
            axis = constants.GetValue(OpenTypeMathConstant.AxisHeight) * scale;
            thickness = constants.GetValue(OpenTypeMathConstant.FractionRuleThickness) * scale;
            numeratorShift = constants.GetValue(equation.Display ? OpenTypeMathConstant.FractionNumeratorDisplayStyleShiftUp : OpenTypeMathConstant.FractionNumeratorShiftUp) * scale;
            denominatorShift = constants.GetValue(equation.Display ? OpenTypeMathConstant.FractionDenominatorDisplayStyleShiftDown : OpenTypeMathConstant.FractionDenominatorShiftDown) * scale;
            double numeratorGap = constants.GetValue(equation.Display ? OpenTypeMathConstant.FractionNumDisplayStyleGapMin : OpenTypeMathConstant.FractionNumeratorGapMin) * scale;
            double denominatorGap = constants.GetValue(equation.Display ? OpenTypeMathConstant.FractionDenomDisplayStyleGapMin : OpenTypeMathConstant.FractionDenominatorGapMin) * scale;
            if (thickness <= 0d || numeratorShift < 0d || denominatorShift < 0d || numeratorGap < 0d || denominatorGap < 0d)
            { fallback = "InvalidMathFractionConstants"; return false; }
            numeratorShift = Math.Max(numeratorShift, axis + thickness / 2d + numeratorGap + numerator.BelowBaseline);
            denominatorShift = Math.Max(denominatorShift, denominator.AboveBaseline - axis + thickness / 2d + denominatorGap);
        }
        double width = Math.Max(numerator.Width, denominator.Width);
        double above = Math.Max(numeratorShift + numerator.AboveBaseline, axis + thickness / 2d);
        double below = Math.Max(denominatorShift + denominator.BelowBaseline, -axis + thickness / 2d);
        if (!double.IsFinite(width) || !double.IsFinite(above) || !double.IsFinite(below) ||
            !double.IsFinite(thickness) || width <= 0d || above < 0d || below < 0d)
        { fallback = "InvalidMathFractionExtent"; return false; }
        var glyphs = new List<DocxMathGlyphPlacement>(numerator.Glyphs.Count + denominator.Glyphs.Count);
        List<DocxMathRulePlacement>? rules = stack ? null :
            [new(0d, axis - thickness / 2d, width, thickness, ruleColor) { Hyperlink = fraction.Hyperlink }];
        List<DocxMathBookmarkPoint>? bookmarks = null;
        Append(numerator, numeratorShift);
        Append(denominator, -denominatorShift);
        box = new DocxMathBox(width, above, below, glyphs)
        { BookmarkPoints = bookmarks is null ? [] : bookmarks, Rules = rules is null ? [] : rules,
            EnclosureHeight = above + below,
            Edges = new(DocxMathRowLayout.AtomKind.Inner, DocxMathRowLayout.AtomKind.Inner, false),
            ParentMetrics = useParentMetrics ? new(metricOwner, parentSize) : null };
        fallback = null;
        return true;

        void Append(DocxMathBox child, double baseline)
        {
            double x = (width - child.Width) / 2d;
            AppendBookmarkPoints(ref bookmarks, child, x, baseline, token);
            foreach (DocxMathGlyphPlacement glyph in child.Glyphs)
            {
                token.ThrowIfCancellationRequested();
                glyphs.Add(glyph with { X = glyph.X + x, BaselineY = glyph.BaselineY + baseline });
            }
            foreach (DocxMathRulePlacement rule in child.Rules)
            {
                token.ThrowIfCancellationRequested();
                (rules ??= []).Add(rule with { X = rule.X + x, Y = rule.Y + baseline });
            }
        }
    }

    private static DocxMathFraction? GetFraction(DocxEquation equation) => GetSupportedFraction(GetSingleSupportedChild(equation));

    private static DocxMathFraction? GetSupportedFraction(DocxMathNode? node) =>
        node is DocxMathFraction { HasUnsupportedProperties: false } fraction && DocxMathFraction.IsIndivisibleType(fraction.TypeValue)
            ? fraction : null;

    private static StructuredRow? GetStructuredFractionArgument(DocxEquation equation, DocxMathFraction fraction,
        DocxMathRow argument, int remainingDepth, CancellationToken token, bool numerator)
    {
        if (remainingDepth == 0 || fraction.TypeValue is not (null or "bar") ||
            !argument.Children.Any(node => node is not DocxMathRun)) return null;
        var child = equation with { Content = argument };
        if (equation.Display &&
            GetStructuredRow(child, token, StructuredArgumentKind.BarFraction) is { Parts.Count: 1 } continued) return continued;
        if (!numerator || remainingDepth != MaxNestedBarDepth ||
            GetStructuredRow(child, token, StructuredArgumentKind.Radical) is not { Parts.Count: 1 } radicalRow ||
            radicalRow.Parts[0].Structure is not DocxMathRadical radical ||
            !equation.Display && radical.DegreeHidden != true) return null;

        // A radical in the outer numerator can carry literal math and simple
        // right scripts. An additional box could restart a nested fraction or
        // radical through an argument role whose depth belongs to that box.
        return IsLiteralOrSimpleRightScriptRow(RadicandForLayout(radical), token) ? radicalRow : null;
    }

    private static bool IsLiteralOrSimpleRightScriptRow(DocxMathRow row, CancellationToken token)
    {
        foreach (var (node, bookmark) in DocxMathRowLayout.EnumerateItems(row, token))
        {
            token.ThrowIfCancellationRequested();
            if (bookmark is not null || node is DocxMathRun) continue;
            if (GetSupportedScripts(node) is not { Prescript: false } script ||
                !DocxMathRowLayout.TryGetRenderCodePoints(script.Base, token, out _, out _) ||
                !IsLiteralScriptArgument(script.Subscript) || !IsLiteralScriptArgument(script.Superscript)) return false;
        }
        return true;

        bool IsLiteralScriptArgument(DocxMathRow? argument) =>
            argument is null || DocxMathRowLayout.TryGetRenderCodePoints(argument, token, out _, out _, allowArgumentSize: true);
    }

    public static bool NeedsParentFractionMetrics(DocxEquation equation, IReadOnlyList<DocxMathRunSource> runs,
        CancellationToken token = default)
    {
        if (!runs.Any(source => source.Run.Text.Text.Length != 0 && source.Run.NormalText)) return false;
        return NeedsMetrics(GetSingleSupportedChild(equation)) ||
            GetStructuredRow(equation, token)?.Parts.Any(part => NeedsMetrics(part.Structure)) == true;

        bool NeedsMetrics(DocxMathNode? structure) =>
            GetSupportedFraction(structure) is not null ||
            GetSupportedDelimiter(structure) is { } delimiter && !HasDelimiterMarks(delimiter) &&
                delimiter.Arguments.Any(HasFractionOperand);

        bool HasFractionOperand(DocxMathRow operand)
        {
            var child = equation with { Content = operand };
            return GetFraction(child) is not null ||
                GetStructuredRow(child, token)?.Parts.Any(part => part.Structure is DocxMathFraction) == true;
        }
    }

    private static DocxMathNode? GetSingleSupportedChild(DocxEquation equation) =>
        GetSingleSupportedChild(equation.Content);

    private static DocxMathNode? GetSingleSupportedChild(DocxMathRow source)
    {
        // Transparent source rows retain annotation boundaries. A standalone
        // control keeps its measured owner through those rows just like literals.
        DocxMathNode node = source;
        while (node is DocxMathRow row && row.HasSupportedProperties && row.Children.Count == 1)
            node = row.Children[0];
        return node is DocxMathRow ? null : node;
    }
}
