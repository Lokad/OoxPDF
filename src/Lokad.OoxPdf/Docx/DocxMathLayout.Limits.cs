using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static DocxMathLimit? GetLimit(DocxEquation equation) =>
        GetSupportedLimit(GetSingleSupportedChild(equation), equation.Display);

    private static DocxMathLimit? GetSupportedLimit(DocxMathNode? node, bool display) =>
        display && node is DocxMathLimit { HasUnsupportedProperties: false } limit &&
        (limit.ControlText is null || DocxMathRowLayout.HasSupportedTextFormatting(limit.ControlText, allowBold: false)) ? limit : null;

    private static bool TryMeasureLimit(DocxEquation equation, DocxMathLimit limit,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, int startingLevel = 0)
    {
        box = null;
        fallback = "UnsupportedMathLimitSource";
        if (startingLevel != 0 || !TryGetRuns(equation, token, out var runs) || runs.Count == 0 ||
            !DocxMathArgumentMetrics.TryGetScriptLevel(limit.Label, out int level)) return false;
        var font = resolveControlMetrics is null
            ? ResolveControlResource(limit, runs, resolveFont, resolveControlFont)?.Font.Font
            : resolveControlMetrics(limit);
        double size = limit.ControlText?.FontSize ?? runs[0].Run.Text.FontSize;
        if (font is null || !font.TryGetMathConstants(out var constants) || !double.IsFinite(size) || size <= 0d)
        { fallback = "MissingMathLimitMetrics"; return false; }
        if (!TryMeasureLiteralArgument(limit.Base, resolveFont, font, size, 0, token,
                out var basis, out fallback, out _, exportFontSize: true) || basis is null || basis.Glyphs.Count == 0 ||
            !TryMeasureLiteralArgument(limit.Label, resolveFont, font, size, level, token,
                out var label, out fallback, out _, exportFontSize: true, allowArgumentSize: true) || label is null || label.Glyphs.Count == 0)
        { fallback ??= "EmptyMathLimit"; return false; }

        double scale = size / font.UnitsPerEm;
        // Use the font's limit clearances against the measured base ink.
        double gap = constants.GetValue(limit.Upper ? OpenTypeMathConstant.UpperLimitGapMin : OpenTypeMathConstant.LowerLimitGapMin) * scale;
        double shift = constants.GetValue(limit.Upper ? OpenTypeMathConstant.UpperLimitBaselineRiseMin : OpenTypeMathConstant.LowerLimitBaselineDropMin) * scale;
        if (gap < 0d || shift < 0d) { fallback = "InvalidMathLimitMetrics"; return false; }
        double labelY = limit.Upper ? basis.AboveBaseline + Math.Max(shift, gap + label.BelowBaseline) :
            -basis.BelowBaseline - Math.Max(shift, gap + label.AboveBaseline);
        double width = Math.Max(basis.Width, label.Width);
        double above = Math.Max(basis.AboveBaseline, labelY + label.AboveBaseline);
        double below = Math.Max(basis.BelowBaseline, label.BelowBaseline - labelY);
        if (!double.IsFinite(width) || !double.IsFinite(above) || !double.IsFinite(below) || width <= 0d)
        { fallback = "InvalidMathLimitExtent"; return false; }

        var glyphs = new List<DocxMathGlyphPlacement>(basis.Glyphs.Count + label.Glyphs.Count);
        List<DocxMathBookmarkPoint>? bookmarks = null;
        Append(basis, 0d);
        Append(label, labelY);
        box = new(width, above, below, glyphs)
        { BookmarkPoints = bookmarks is null ? [] : bookmarks, ParentMetrics = new(font, size) };
        fallback = null;
        return true;

        void Append(DocxMathBox row, double baseline)
        {
            double x = (width - row.Width) / 2d;
            AppendBookmarkPoints(ref bookmarks, row, x, baseline, token);
            foreach (var glyph in row.Glyphs)
            {
                token.ThrowIfCancellationRequested();
                glyphs.Add(glyph with { X = glyph.X + x, BaselineY = glyph.BaselineY + baseline });
            }
        }
    }
}
