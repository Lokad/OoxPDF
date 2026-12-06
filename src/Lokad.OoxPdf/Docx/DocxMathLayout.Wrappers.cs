using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static DocxMathBorderBox? GetSupportedBorderBox(DocxMathNode? node) =>
        node is DocxMathBorderBox { HasUnsupportedProperties: false } border &&
        (border.ControlText is null ||
            DocxMathRowLayout.HasSupportedTextFormatting(border.ControlText, allowBold: false)) ? border : null;

    private static bool HasHiddenPhantomLiteral(DocxMathRow row, CancellationToken token)
    {
        bool hasText = false;
        foreach (var (node, bookmark) in DocxMathRowLayout.EnumerateItems(row, token))
        {
            if (bookmark is not null || node is not DocxMathRun { Hyperlink: null } run) return false;
            hasText |= run.Text.Text.Length != 0;
        }
        return hasText;
    }

    private static bool TryMeasureHiddenPhantom(DocxMathHiddenPhantom phantom,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback)
    {
        box = null;
        fallback = "UnsupportedMathPhantomSource";
        if (!HasHiddenPhantomLiteral(phantom.Base, token) ||
            !DocxMathRowLayout.TryMeasure(phantom.Base, resolveFont, token, out var child, out fallback,
                neighbors: new(After: DocxMathRowLayout.AtomKind.Ordinary)) ||
            child is null || child.Glyphs.Count == 0) return false;
        box = new(child.AdvanceWidth, child.AboveBaseline, child.BelowBaseline, []);
        return true;
    }

    private static bool TryMeasureBorderBox(DocxEquation equation, DocxMathBorderBox border,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback,
        Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, IMemoryReservation? assemblyStorage)
    {
        box = null;
        fallback = "UnsupportedMathBorderBoxSource";
        if (!TryGetRuns(equation, token, out var sources) || sources.Count == 0) return false;
        var font = resolveControlMetrics is null
            ? ResolveControlResource(border, sources, resolveFont, resolveControlFont)?.Font.Font
            : resolveControlMetrics(border);
        double size = border.ControlText?.FontSize ?? sources[0].Run.Text.FontSize;
        if (font is null || !font.TryGetMathConstants(out var constants) || !double.IsFinite(size) || size <= 0d)
        { fallback = "MissingMathBorderBoxMetrics"; return false; }
        if (!TryMeasureBoxArgument(equation with { Content = border.Base, ParentFontSize = size },
                resolveFont, font, size, token, out var child, out fallback, resolveControlFont: resolveControlFont,
                resolveControlMetrics: resolveControlMetrics, assemblyStorage: assemblyStorage) ||
            child is null || child.Glyphs.Count == 0)
        { fallback ??= "EmptyMathBorderBox"; return false; }

        // Approximate default frame clearance with the control face's nominal math rules.
        double scale = size / font.UnitsPerEm;
        double thickness = constants.GetValue(OpenTypeMathConstant.FractionRuleThickness) * scale;
        double topGap = constants.GetValue(OpenTypeMathConstant.OverbarVerticalGap) * scale;
        double bottomGap = constants.GetValue(OpenTypeMathConstant.UnderbarVerticalGap) * scale;
        if (thickness <= 0d || topGap < 0d || bottomGap < 0d)
        { fallback = "InvalidMathBorderBoxMetrics"; return false; }
        double left = 0d, right = child.Width;
        foreach (var glyph in child.Glyphs)
        {
            token.ThrowIfCancellationRequested();
            var face = glyph.Font.Font.Font;
            if (!face.TryGetGlyphBounds(glyph.OriginalGlyph, out var bounds)) continue;
            double glyphScale = glyph.FontSize / face.UnitsPerEm;
            left = Math.Min(left, glyph.X + (bounds.XMin + glyph.TextShear * bounds.YMin) * glyphScale);
            right = Math.Max(right, glyph.X + (bounds.XMax + glyph.TextShear * bounds.YMax) * glyphScale);
        }
        double side = Math.Max(topGap, bottomGap) + thickness;
        double childX = side - left, width = childX + right + side;
        double above = child.AboveBaseline + topGap + thickness;
        double below = child.BelowBaseline + bottomGap + thickness;
        double height = above + below;
        if (!double.IsFinite(width) || !double.IsFinite(height))
        { fallback = "InvalidMathBorderBoxExtent"; return false; }

        var glyphs = new List<DocxMathGlyphPlacement>(child.Glyphs.Count);
        foreach (var glyph in child.Glyphs)
        { token.ThrowIfCancellationRequested(); glyphs.Add(glyph with { X = glyph.X + childX }); }
        var color = border.ControlText is { } control ? DocxTextColor.Read(control.ColorHex) : child.Glyphs[0].Color;
        var rules = new DocxMathRulePlacement[]
        {
            new(0d, above - thickness, width, thickness, color) { Hyperlink = border.Hyperlink },
            new(0d, -below, width, thickness, color) { Hyperlink = border.Hyperlink },
            new(0d, -below, thickness, height, color) { Hyperlink = border.Hyperlink },
            new(width - thickness, -below, thickness, height, color) { Hyperlink = border.Hyperlink },
        };
        List<DocxMathBookmarkPoint>? bookmarks = null;
        AppendBookmarkPoints(ref bookmarks, child, childX, 0d, token);
        box = new(width, above, below, glyphs)
        { Rules = rules, BookmarkPoints = bookmarks is null ? [] : bookmarks, ParentMetrics = new(font, size) };
        fallback = null;
        return true;
    }
}
