using System.Globalization;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    // Node placement overrides the document owner. Inline equations place
    // limits beside the operator, as Office does for undOvr.
    // Display variants retain the same font-owned n-ary fitting rules.
    private static DocxMathNary? GetNary(DocxEquation equation, CancellationToken token) =>
        GetSupportedNary(GetSingleSupportedChild(equation), equation, token);

    private static DocxMathNary? GetSupportedNary(DocxMathNode? node, DocxEquation equation, CancellationToken token) =>
        node is DocxMathNary
        { HasUnsupportedProperties: false, LimitLocationValue: null or "undOvr" or "subSup" } nary &&
        (IsSupportedLargeOperator(nary.Character) || IsSupportedIntegral(nary.Character)) &&
        NaryLimitLocation(equation, nary) is "undOvr" or "subSup" &&
        (nary.SubscriptHiddenValue != true || SupportsHiddenNaryArgument(nary.Subscript,
            nary.SuperscriptHiddenValue == true ? nary.Body : nary.Superscript, token)) &&
        (nary.SuperscriptHiddenValue != true || SupportsHiddenNaryArgument(nary.Superscript, nary.Body, token)) &&
        (nary.ControlText is null || DocxMathRowLayout.HasSupportedTextFormatting(nary.ControlText, allowBold: false)) ? nary : null;

    private static string? NaryLimitLocation(DocxEquation equation, DocxMathNary nary) =>
        nary.LimitLocationValue ?? (IsSupportedIntegral(nary.Character)
            ? equation.LimitSettings.UnsupportedIntegral ? null : equation.LimitSettings.IntegralValue ?? "subSup"
            : equation.LimitSettings.UnsupportedNary ? null : equation.LimitSettings.NaryValue ?? "undOvr");

    private static bool IsSupportedLargeOperator(string? character) =>
        character is "\u220F" or "\u2210" or "\u2211" or "\u22C0" or "\u22C1" or "\u22C2" or "\u22C3" or
            "\u2A00" or "\u2A01" or "\u2A02";

    // Admission and document-default ownership use the same bounded family.
    private static bool IsSupportedIntegral(string? character) =>
        character is "\u222B" or "\u222C" or "\u222D" or "\u222E" or "\u222F" or "\u2230";

    private static bool SupportsHiddenNaryArgument(DocxMathRow argument, DocxMathRow destination, CancellationToken token)
    {
        if (!DocxMathRowLayout.TryGetRenderCodePoints(argument, token, out var points, out _, allowArgumentSize: true))
            return false;
        return points.Count == 0 || HasStoredNaryText(argument, token) &&
            IsReassignableNaryRow(argument) && IsReassignableNaryRow(destination);

        bool IsReassignableNaryRow(DocxMathRow row)
        {
            if (!row.HasSupportedProperties || row.Bookmarks.Count != 0 || row.Hyperlink is not null) return false;
            foreach (var child in row.Children)
            {
                token.ThrowIfCancellationRequested();
                if (child is not DocxMathRun { Hyperlink: null } run || run.Text.Revision is not null ||
                    run.Text.Revisions.Count != 0 || !DocxMathRowLayout.HasSupportedStyle(run)) return false;
            }
            return true;
        }
    }

    private static bool HasStoredNaryText(DocxMathRow argument, CancellationToken token)
    {
        foreach (var child in argument.Children)
        {
            token.ThrowIfCancellationRequested();
            if (child is DocxMathRun run && !string.IsNullOrWhiteSpace(run.Text.Text)) return true;
        }
        return false;
    }

    // Keep the parsed operator as the control owner. Word moves an occupied
    // hidden lower slot before the upper script when it survives. Otherwise
    // both hidden slots prefix the base in their original order.
    private static (DocxMathRow Body, DocxMathRow? Lower, DocxMathRow? Upper) NaryLayoutRows(
        DocxMathNary nary, CancellationToken token)
    {
        DocxMathRow body = nary.Body;
        DocxMathRow? lower = nary.SubscriptHiddenValue == true ? null : nary.Subscript;
        DocxMathRow? upper = nary.SuperscriptHiddenValue == true ? null : nary.Superscript;
        DocxMathRow? storedLower = lower is null && HasStoredNaryText(nary.Subscript, token) ? nary.Subscript : null;
        DocxMathRow? storedUpper = upper is null && HasStoredNaryText(nary.Superscript, token) ? nary.Superscript : null;
        if (storedLower is not null && upper is not null)
        {
            upper = upper with { Children = [.. storedLower.Children, .. upper.Children] };
            storedLower = null;
        }
        if (storedLower is not null || storedUpper is not null)
            body = body with
            {
                Children = [.. (storedLower?.Children ?? []), .. (storedUpper?.Children ?? []), .. body.Children]
            };
        return (body, lower, upper);
    }

    private static bool TryMeasureNary(DocxEquation equation, DocxMathNary nary,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics,
        IMemoryReservation? assemblyStorage = null)
    {
        box = null;
        if (!TryGetRuns(equation, token, out var sources))
        { fallback = "UnsupportedMathNarySource"; return false; }
        PdfFontResource? resource = ResolveControlResource(nary, sources, resolveFont, resolveControlFont);
        if (resource is null || !resource.Font.Font.TryGetMathConstants(out var constants))
        { fallback = "MissingMathNaryConstants"; return false; }
        OpenTypeFont font = resource.Font.Font;
        double size = ResolveControlSize(nary, equation, sources);
        if (!double.IsFinite(size) || size <= 0d)
        { fallback = "InvalidMathNarySize"; return false; }
        ReadOnlySpan<OpenTypeMathConstant> required = [OpenTypeMathConstant.UpperLimitGapMin,
            OpenTypeMathConstant.UpperLimitBaselineRiseMin, OpenTypeMathConstant.LowerLimitGapMin,
            OpenTypeMathConstant.LowerLimitBaselineDropMin];
        foreach (var field in required)
            if (constants.GetValue(field) < 0) { fallback = "InvalidMathNaryConstants"; return false; }
        bool stacked = equation.Display && NaryLimitLocation(equation, nary) == "undOvr";
        if (!stacked && !HasValidScriptConstants(constants, equation.Cramped))
        { fallback = "InvalidMathNaryScriptConstants"; return false; }
        var (bodyRow, lowerRow, upperRow) = NaryLayoutRows(nary, token);
        if (!TryMeasureBoxArgument(equation with { Content = bodyRow }, resolveFont, font, size, token,
                out var body, out fallback, resolveControlFont: resolveControlFont, resolveControlMetrics: resolveControlMetrics,
                assemblyStorage: assemblyStorage, allowLiteralDelimiters: true) || body is null)
        { fallback ??= "UnsupportedMathNaryBody"; return false; }
        DocxMathBox? lower = null, upper = null;
        if (lowerRow is not null &&
            (!TryMeasureScriptArgument(lowerRow, resolveFont, font, size, token, out lower, out fallback) || lower is null) ||
            upperRow is not null &&
            (!TryMeasureScriptArgument(upperRow, resolveFont, font, size, token, out upper, out fallback) || upper is null))
        { fallback ??= "UnsupportedMathNaryLimit"; return false; }
        int point = char.ConvertToUtf32(nary.Character, 0);
        ushort canonical = font.MapCodePoint(point);
        double glyphSize = OfficePdfTextEmissionProfile.FontSize(size), scale = glyphSize / font.UnitsPerEm;
        // Office also applies the font's subformula minimum to display
        // operators. Keep the declared display minimum as a lower bound.
        double target = equation.Display ? Math.Max(constants.DisplayOperatorMinHeight,
            constants.DelimitedSubFormulaMinHeight) : 0d;
        // Unlike delimiters, an omitted n-ary grow property defaults to off.
        // Explicit growth fits the body's occupied height, without imposing
        // a delimiter's symmetric extension around the math axis.
        if (nary.GrowValue == true) { target = Math.Max(target, (body.AboveBaseline + body.BelowBaseline) / scale); }
        if (!double.IsFinite(target) || target < 0d)
        { fallback = "UnsupportedMathNaryVariant"; return false; }
        bool adequate = font.TryGetMathVerticalVariant(canonical, target, token, out var variant);
        // MathML Core's display-operator fallback preserves a fixed shape.
        // Explicit growth still requires a shape that meets the requested height.
        if (!adequate && (!stacked || nary.GrowValue == true || !IsSupportedLargeOperator(nary.Character) ||
            !font.TryGetLargestMathVerticalVariant(canonical, token, out variant) || variant.Glyph == canonical ||
            font.TryGetMathVerticalAssembly(canonical, token, out _)))
        { fallback = "UnsupportedMathNaryVariant"; return false; }
        if (!font.TryGetGlyphBounds(variant.Glyph, out var bounds) ||
            !adequate && (bounds.XMin >= bounds.XMax || bounds.YMin >= bounds.YMax) ||
            !resource.Font.TryGetEncodedCid(variant.Glyph, point, out ushort cid))
        { fallback = "UnsupportedMathNaryVariant"; return false; }
        double Value(OpenTypeMathConstant field) => constants.GetValue(field) * size / font.UnitsPerEm;
        double baseline = Value(OpenTypeMathConstant.AxisHeight) - (bounds.YMax + bounds.YMin) / 2d * scale;
        double operatorAdvance = font.GetAdvanceWidth(variant.Glyph) * scale;
        if (!font.TryGetMathItalicCorrection(variant.Glyph, out short correction))
        { fallback = "InvalidMathNaryScriptMetrics"; return false; }
        double groupAdvance, operatorX = 0d, upperX, lowerX, upperY, lowerY, bodyX;
        if (stacked)
        {
            groupAdvance = Math.Max(operatorAdvance, Math.Max((lower?.AdvanceWidth ?? 0d), (upper?.AdvanceWidth ?? 0d)));
            operatorX = (groupAdvance - operatorAdvance) / 2d;
            upperX = (groupAdvance - (upper?.AdvanceWidth ?? 0d)) / 2d + correction * scale / 2d;
            lowerX = (groupAdvance - (lower?.AdvanceWidth ?? 0d)) / 2d - correction * scale / 2d;
            // Slanted limits can extend left of the operator. Translate the
            // complete group and retain its logical right edge before the body.
            double left = Math.Min(operatorX, Math.Min(upper is null ? operatorX : upperX,
                lower is null ? operatorX : lowerX));
            double shift = -Math.Min(0d, left);
            operatorX += shift; upperX += shift; lowerX += shift;
            groupAdvance = Math.Max(operatorX + operatorAdvance, Math.Max(
                upper is null ? 0d : upperX + upper.AdvanceWidth,
                lower is null ? 0d : lowerX + lower.AdvanceWidth));
            upperY = baseline + bounds.YMax * scale + Math.Max(Value(OpenTypeMathConstant.UpperLimitBaselineRiseMin),
                Value(OpenTypeMathConstant.UpperLimitGapMin) + (upper?.BelowBaseline ?? 0d));
            lowerY = baseline + bounds.YMin * scale - Math.Max(Value(OpenTypeMathConstant.LowerLimitBaselineDropMin),
                Value(OpenTypeMathConstant.LowerLimitGapMin) + (lower?.AboveBaseline ?? 0d));
            bodyX = groupAdvance + size / 6d;
        }
        else
        {
            var basis = new DocxMathBox(operatorAdvance, Math.Max(0d, bounds.YMax * scale), Math.Max(0d, -bounds.YMin * scale), []);
            if (!font.TryIsMathExtendedShape(variant.Glyph, out bool extended))
            { fallback = "InvalidMathNaryScriptMetrics"; return false; }
            GetScriptShifts(constants, size / font.UnitsPerEm, basis, lower, upper, extended, equation.Cramped,
                out double up, out double down);
            upperY = baseline + up; lowerY = baseline - down;
            upperX = operatorAdvance;
            lowerX = operatorAdvance - correction * scale;
            groupAdvance = Math.Max(operatorAdvance, Math.Max(lower is null ? 0d : lowerX + lower.AdvanceWidth,
                upper is null ? 0d : upperX + upper.AdvanceWidth));
            // Word's inline large-operator group retains a trailing thin space;
            // explicit display side limits abut the body after the script box.
            bodyX = groupAdvance + (equation.Display ? 0d : size / 6d);
        }
        double advance = bodyX + body.AdvanceWidth;
        double width = Math.Max(advance, operatorX + bounds.XMax * scale);
        double above = Math.Max(0d, baseline + bounds.YMax * scale), below = Math.Max(0d, -baseline - bounds.YMin * scale);
        RgbColor? color = body.Glyphs.Count == 0 ? default : body.Glyphs[0].Color;
        if (nary.ControlText is { } control) { color = DocxTextColor.Read(control.ColorHex); }
        var glyphs = new List<DocxMathGlyphPlacement> { new(point, point, resource, cid.ToString("X4", CultureInfo.InvariantCulture),
            glyphSize, operatorX, baseline, operatorAdvance, color) { OriginalGlyph = variant.Glyph, ControlOwner = nary } };
        var rules = new List<DocxMathRulePlacement>();
        List<DocxMathBookmarkPoint>? bookmarks = null;
        Append(body, bodyX, 0d);
        if (upper is not null) { Append(upper, upperX, upperY); }
        if (lower is not null) { Append(lower, lowerX, lowerY); }
        if (!double.IsFinite(width) || !double.IsFinite(above) || !double.IsFinite(below) || width <= 0d ||
            lower is not null && lowerX < 0d || upper is not null && upperX < 0d)
        { fallback = "InvalidMathNaryExtent"; return false; }
        box = new(width, above, below, glyphs)
        { BookmarkPoints = bookmarks is null ? [] : bookmarks, LogicalAdvance = advance == width ? null : advance, Rules = rules, ParentMetrics = new(font, size),
            Edges = new(DocxMathRowLayout.AtomKind.LargeOperator, body.Edges?.Last ?? DocxMathRowLayout.AtomKind.Ordinary, false) };
        fallback = null;
        return true;

        void Append(DocxMathBox child, double x, double y)
        {
            AppendBookmarkPoints(ref bookmarks, child, x, y, token);
            foreach (var glyph in child.Glyphs)
            { token.ThrowIfCancellationRequested(); glyphs.Add(glyph with { X = glyph.X + x, BaselineY = glyph.BaselineY + y }); }
            foreach (var rule in child.Rules)
            { token.ThrowIfCancellationRequested(); rules.Add(rule with { X = rule.X + x, Y = rule.Y + y }); }
            width = Math.Max(width, x + child.Width);
            above = Math.Max(above, y + child.AboveBaseline);
            below = Math.Max(below, child.BelowBaseline - y);
        }
    }
}
