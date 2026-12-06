using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static DocxMathEquationArray? GetEquationArray(DocxEquation equation) =>
        GetSupportedEquationArray(GetSingleSupportedChild(equation));

    private static DocxMathEquationArray? GetSupportedEquationArray(DocxMathNode? node) =>
        node is DocxMathEquationArray { Rows.Count: > 0 } array &&
        (array.ControlText is null || DocxMathRowLayout.HasSupportedTextFormatting(array.ControlText, allowBold: false)) ? array : null;

    private static bool TryMeasureEquationArray(DocxEquation equation, DocxMathEquationArray array,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics, double? rowControlSize)
    {
        box = null;
        if (!TryGetRuns(equation, token, out var sources) || sources.Count == 0)
        { fallback = "UnsupportedMathEquationArraySource"; return false; }
        OpenTypeFont? font = resolveControlMetrics is not null ? resolveControlMetrics(array) :
            ResolveControlResource(array, sources, resolveFont, resolveControlFont)?.Font.Font;
        if (font is null || !font.TryGetMathConstants(out var constants))
        { fallback = "MissingMathEquationArrayMetrics"; return false; }
        double size = rowControlSize ?? ResolveControlSize(array, equation, sources);
        if (!double.IsFinite(size) || size <= 0d)
        { fallback = "InvalidMathEquationArraySize"; return false; }
        var (aboveFloor, belowFloor) = MathStackLineFloors(font, OfficePdfTextEmissionProfile.FontSize(size));
        int count = array.Rows.Count;
        var cells = new DocxMathBox[count][];
        var anchors = new double[count];
        var above = new double[count];
        var below = new double[count];
        double maxAnchor = 0d, height = 0d;
        for (int r = 0; r < count; r++)
        {
            token.ThrowIfCancellationRequested();
            var row = array.Rows[r];
            // Measure the whole equation before aligning its marked glyph.
            // Separating around the marker would discard its operator spacing.
            if (!DocxMathRowLayout.TryMeasure(row.Content, resolveFont, token, out var line, out fallback,
                exportFontSize: true, operatorSpacingFontSize: size) ||
                line is null || row.AnchorGlyphIndex < 0 || row.AnchorGlyphIndex >= line.Glyphs.Count)
            { fallback ??= "InvalidMathEquationArrayAnchor"; return false; }
            cells[r] = [line];
            anchors[r] = line.Glyphs[row.AnchorGlyphIndex].X;
            maxAnchor = Math.Max(maxAnchor, anchors[r]);
            above[r] = Math.Max(aboveFloor, line.AboveBaseline);
            below[r] = Math.Max(belowFloor, line.BelowBaseline);
            height += above[r] + below[r];
        }
        double axis = constants.GetValue(OpenTypeMathConstant.AxisHeight) * size / font.UnitsPerEm;
        bool composed = TryComposeMathStack(cells, above, below, height, axis, baseJustification: null,
            font, size, (row, _, _) => maxAnchor - anchors[row], token, out box);
        fallback = composed ? null : "InvalidMathEquationArrayExtent";
        return composed;
    }
}
