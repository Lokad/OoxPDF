using System.Text;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static bool SupportsSpacedDisplayGroups(DocxEquation equation, StructuredRow row, CancellationToken token)
    {
        // Automatic breaking is left to the renderer by OMML. Only the
        // explicitly breakable EM SPACE between independent, complete
        // display operators participates. Do not unwrap authored math boxes.
        if (!equation.Display || row.Parts.Count < 2 || equation.Content.Bookmarks.Count != 0 ||
            equation.Content.Hyperlink is not null || row.Parts[0].Before.Children.Count != 0 ||
            row.After.Children.Count != 0 && !IsBreakingSpace(row.After))
            return false;
        var source = equation.Content.Children;
        if (source.Count != 2 * row.Parts.Count - 1 + row.After.Children.Count)
            return false;
        for (int i = 0; i < row.Parts.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            var part = row.Parts[i];
            if (!ReferenceEquals(part.Structure, source[2 * i]) || part.Structure is not DocxMathNary nary ||
                !IsSupportedLargeOperator(nary.Character) || NaryLimitLocation(equation, nary) != "undOvr" ||
                i > 0 && !IsBreakingSpace(part.Before))
                return false;
        }
        return true;

        static bool IsBreakingSpace(DocxMathRow row) =>
            row.Children is [DocxMathRun { Text.Text: "\u2003", WordJoinerOffsets.Count: 0 }] &&
            row.Bookmarks.Count == 0;
    }

    public static bool TryWrapSpacedDisplayGroups(DocxPreparedMathParagraph math, double width, double factor,
        CancellationToken token, out DocxPreparedMathParagraph? wrapped)
    {
        wrapped = null;
        var source = math.Box;
        if (source.BreakableDisplayGroups is not { Count: >= 2 } groups ||
            source.Rules.Count != 0 || source.BookmarkPoints.Count != 0 || factor < 1d)
            return false;

        var lines = new List<(DocxMathBox Box, double Origin, double Inset, double Height)>();
        double height = 0d, widest = 0d;
        for (int start = 0; start < groups.Count;)
        {
            token.ThrowIfCancellationRequested();
            var first = groups[start];
            double right = first.X + first.Width;
            if (right - first.X > width) return false;
            int end = start + 1;
            double above = first.AboveBaseline, below = first.BelowBaseline;
            for (; end < groups.Count; end++)
            {
                token.ThrowIfCancellationRequested();
                var next = groups[end];
                double candidateRight = Math.Max(right, next.X + next.Width);
                if (candidateRight - first.X > width) break;
                right = candidateRight;
                above = Math.Max(above, next.AboveBaseline);
                below = Math.Max(below, next.BelowBaseline);
            }
            // End at the operator group. Interior spacing is inherited from
            // the measured row; the space at a soft line boundary is elided.
            int glyphCount = groups[end - 1].EndGlyph - first.FirstGlyph;
            var glyphs = new DocxMathGlyphPlacement[glyphCount];
            for (int i = 0; i < glyphs.Length; i++)
            {
                token.ThrowIfCancellationRequested();
                glyphs[i] = source.Glyphs[first.FirstGlyph + i];
            }
            var line = new DocxMathBox(right - first.X, above, below, glyphs) { ParentMetrics = source.ParentMetrics };
            if (!TryGetLineMetrics(line, token, out double inset, out double advance, factor)) return false;
            lines.Add((line, first.X, inset, advance));
            widest = Math.Max(widest, line.Width);
            height += advance;
            start = end;
        }
        // Eliding terminal space is not by itself a multi-line fallback.
        if (lines.Count < 2 || !double.IsFinite(height)) return false;
        var result = new List<DocxMathGlyphPlacement>(source.Glyphs.Count);
        double top = 0d, baseline = lines[0].Inset;
        double Align(double measure, double boxWidth) => math.Equation.EffectiveAlignmentValue switch
        {
            "left" => 0d, "right" => measure - boxWidth, _ => (measure - boxWidth) / 2d
        };
        double bodyOffset = Align(width, widest);
        foreach (var (line, origin, inset, advance) in lines)
        {
            double x = Align(widest, line.Width) - origin;
            double y = baseline - top - inset;
            foreach (var glyph in line.Glyphs)
            {
                token.ThrowIfCancellationRequested();
                if (glyph.Hyperlink is not null || glyph.Revision is not null || glyph.AssemblyParts.Count != 0) return false;
                double glyphX = x + glyph.X;
                if (!Rune.IsWhiteSpace(new Rune(glyph.RenderCodePoint)))
                {
                    var font = glyph.Font.Font.Font;
                    if (!font.TryGetGlyphBounds(glyph.OriginalGlyph, out var bounds)) return false;
                    double scale = glyph.FontSize / font.UnitsPerEm;
                    double shearA = glyph.TextShear * bounds.YMin, shearB = glyph.TextShear * bounds.YMax;
                    if (bodyOffset + glyphX + (bounds.XMin + Math.Min(shearA, shearB)) * scale < 0d ||
                        bodyOffset + glyphX + (bounds.XMax + Math.Max(shearA, shearB)) * scale > width)
                        return false;
                }
                result.Add(glyph with { X = glyphX, BaselineY = y + glyph.BaselineY });
            }
            top += advance;
        }
        wrapped = math with { Box = new(widest, baseline, height - baseline, result), BaselineInset = baseline, LineHeight = height };
        return true;
    }
}
