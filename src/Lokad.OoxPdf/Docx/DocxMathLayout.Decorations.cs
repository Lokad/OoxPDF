using System.Globalization;
using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static DocxMathDecoration? GetDecoration(DocxEquation equation, CancellationToken token) =>
        GetSupportedDecoration(GetSingleSupportedChild(equation), equation.Display, token);

    private static DocxMathDecoration? GetSupportedDecoration(DocxMathNode? node, bool display, CancellationToken token)
    {
        if (!display || node is not DocxMathDecoration { HasUnsupportedProperties: false } decoration ||
            decoration.ControlText is { } control && !DocxMathRowLayout.HasSupportedTextFormatting(control, allowBold: false)) return null;
        if (decoration.Kind != DocxMathDecorationKind.Accent) return decoration;
        if (UsesWideMathAccent(decoration, token)) return decoration;
        return decoration.Mark is (0x0307 or 0x0308 or 0x20DB or 0x0302 or 0x030C or 0x0303 or
            0x0306 or 0x0301 or 0x0300 or 0x0305 or 0x033F or 0x20D7) &&
            GetSingleSupportedChild(decoration.Base) is DocxMathRun run &&
            Rune.TryGetRuneAt(run.Text.Text, 0, out Rune basis) && basis.Utf16SequenceLength == run.Text.Text.Length &&
            Rune.IsLetterOrDigit(basis) ? decoration : null;
    }

    internal static bool UsesWideMathAccent(DocxMathDecoration decoration, CancellationToken token)
    {
        if (decoration.Mark is not (0x0302 or 0x20D7)) return false;
        int visible = 0;
        foreach (var (node, bookmark) in DocxMathRowLayout.EnumerateItems(decoration.Base, token))
        {
            if (bookmark is not null) continue;
            if (node is not DocxMathRun run) return false;
            foreach (Rune rune in run.Text.Text.EnumerateRunes())
            {
                token.ThrowIfCancellationRequested();
                if (!Rune.IsWhiteSpace(rune) && ++visible == 2) return true;
            }
        }
        return false;
    }

    private static bool TryMeasureDecoration(DocxEquation equation, DocxMathDecoration decoration,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, int startingLevel, IMemoryReservation? assemblyStorage)
    {
        box = null;
        fallback = "UnsupportedMathDecorationSource";
        if (startingLevel != 0 || !TryGetRuns(equation, token, out var runs) || runs.Count == 0) return false;
        var resource = decoration.Mark is not null ? ResolveControlResource(decoration, runs, resolveFont, resolveControlFont) : null;
        var font = resource?.Font.Font ?? (resolveControlMetrics is null ? resolveFont(runs[0].Run)?.Font.Font : resolveControlMetrics(decoration));
        double size = decoration.ControlText?.FontSize ?? runs[0].Run.Text.FontSize;
        if (font is null || !font.TryGetMathConstants(out var constants) || !double.IsFinite(size) || size <= 0d)
        { fallback = "MissingMathDecorationMetrics"; return false; }
        if (!TryMeasureLiteralArgument(decoration.Base, resolveFont, font, size, 0, token,
                out var basis, out fallback, out _, exportFontSize: true) || basis is null || basis.Glyphs.Count == 0 || basis.AdvanceWidth <= 0d)
        { fallback ??= "EmptyMathDecorationBase"; return false; }

        var color = decoration.ControlText is { } control ? DocxTextColor.Read(control.ColorHex) : basis.Glyphs[0].Color;
        double scale = size / font.UnitsPerEm;
        if (decoration.Mark is not { } mark)
        {
            bool above = decoration.Kind == DocxMathDecorationKind.Overbar;
            double gap = constants.GetValue(above ? OpenTypeMathConstant.OverbarVerticalGap : OpenTypeMathConstant.UnderbarVerticalGap) * scale;
            double thickness = constants.GetValue(above ? OpenTypeMathConstant.OverbarRuleThickness : OpenTypeMathConstant.UnderbarRuleThickness) * scale;
            double extra = constants.GetValue(above ? OpenTypeMathConstant.OverbarExtraAscender : OpenTypeMathConstant.UnderbarExtraDescender) * scale;
            double extent = gap + thickness + extra;
            if (gap < 0d || thickness <= 0d || extra < 0d || !double.IsFinite(extent))
            { fallback = "InvalidMathBarMetrics"; return false; }
            double y = above ? basis.AboveBaseline + gap : -basis.BelowBaseline - gap - thickness;
            box = basis with
            {
                AboveBaseline = basis.AboveBaseline + (above ? extent : 0d),
                BelowBaseline = basis.BelowBaseline + (above ? 0d : extent),
                Rules = [new(0d, y, basis.AdvanceWidth, thickness, color) { Hyperlink = decoration.Hyperlink }],
                ParentMetrics = new(font, size),
                InlineBreakAfterGlyphs = [],
            };
            fallback = null;
            return true;
        }

        if (UsesWideMathAccent(decoration, token))
            return resource is not null && TryMeasureHorizontalMark(decoration, basis, resource, mark, size, aboveOperand: true,
                token, out box, out fallback, assemblyStorage, allowLargestFixed: mark == 0x0302);

        ushort glyph = font.MapCodePoint(mark);
        if (resource is null || basis.Glyphs is not [var baseGlyph] ||
            !DocxMathArgumentMetrics.TryGetScriptFontSize(font, size, 1, out double markSize) ||
            glyph == 0 || !font.TryGetGlyphBounds(glyph, out var ink) || ink.XMax <= ink.XMin || ink.YMax <= ink.YMin ||
            !resource.Font.TryGetEncodedCid(glyph, mark, out ushort cid))
        { fallback = "MissingMathAccentGlyph"; return false; }
        var baseFont = baseGlyph.Font.Font.Font;
        if (!baseFont.TryGetGlyphBounds(baseGlyph.OriginalGlyph, out var baseInk) ||
            constants.GetValue(OpenTypeMathConstant.AccentBaseHeight) is not > 0)
        { fallback = "InvalidMathAccentMetrics"; return false; }

        // Keep the fixed mark over the actual operand ink. The two nominal
        // accent heights account for the difference between the two sizes.
        double baseScale = baseGlyph.FontSize / baseFont.UnitsPerEm;
        double center = baseGlyph.X + ((baseInk.XMin + baseInk.XMax) +
            baseGlyph.TextShear * (baseInk.YMin + baseInk.YMax)) * baseScale / 2d;
        double markScale = markSize / font.UnitsPerEm;
        double accentHeight = constants.GetValue(OpenTypeMathConstant.AccentBaseHeight);
        double baseline = Math.Max(basis.AboveBaseline - ink.YMin * markScale,
            Math.Max(basis.AboveBaseline, accentHeight * scale) - accentHeight * markScale);
        double left = center - (ink.XMax - ink.XMin) * markScale / 2d;
        double pad = Math.Max(0d, -left), right = center + (ink.XMax - ink.XMin) * markScale / 2d;
        double width = pad + Math.Max(basis.Width, right), advance = pad + Math.Max(basis.AdvanceWidth, right);
        double top = Math.Max(basis.AboveBaseline, baseline + ink.YMax * markScale);
        if (!double.IsFinite(width) || !double.IsFinite(top))
        { fallback = "InvalidMathAccentExtent"; return false; }
        List<DocxMathBookmarkPoint>? bookmarks = null;
        AppendBookmarkPoints(ref bookmarks, basis, pad, 0d, token);
        box = new(width, top, basis.BelowBaseline,
        [
            baseGlyph with { X = baseGlyph.X + pad },
            new(mark, mark, resource, cid.ToString("X4", CultureInfo.InvariantCulture), markSize,
                pad + left - ink.XMin * markScale, baseline, 0d, color) { OriginalGlyph = glyph, ControlOwner = decoration },
        ])
        { LogicalAdvance = advance, ParentMetrics = new(font, size), BookmarkPoints = bookmarks is null ? [] : bookmarks };
        fallback = null;
        return true;
    }
}
