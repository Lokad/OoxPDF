using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static DocxMathGroupCharacter? GetGroupCharacter(DocxEquation equation) =>
        GetSupportedGroupCharacter(GetSingleSupportedChild(equation), equation.Display);

    private static DocxMathGroupCharacter? GetSupportedGroupCharacter(DocxMathNode? node, bool display) =>
        display && node is DocxMathGroupCharacter { HasUnsupportedProperties: false, Mark: not null } group &&
        (group.ControlText is null || DocxMathRowLayout.HasSupportedTextFormatting(group.ControlText, allowBold: false)) ? group : null;

    private static bool TryMeasureGroupCharacter(DocxEquation equation, DocxMathGroupCharacter group,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        IMemoryReservation? assemblyStorage, int startingLevel)
    {
        box = null;
        fallback = "UnsupportedMathGroupCharacterSource";
        if (startingLevel != 0 || !TryGetRuns(equation, token, out var runs) || runs.Count == 0 ||
            group.Mark is not { } mark) return false;
        var resource = ResolveControlResource(group, runs, resolveFont, resolveControlFont);
        var font = resource?.Font.Font;
        double size = group.ControlText?.FontSize ?? runs[0].Run.Text.FontSize;
        if (resource is null || font is null || !double.IsFinite(size) || size <= 0d)
        { fallback = "MissingMathGroupCharacterMetrics"; return false; }
        if (!TryMeasureLiteralArgument(group.Base, resolveFont, font, size, 0, token,
            out var basis, out fallback, out _, exportFontSize: true) || basis is null || basis.Glyphs.Count == 0 || basis.AdvanceWidth <= 0d)
        { fallback ??= "EmptyMathGroupCharacterBase"; return false; }

        return TryMeasureHorizontalMark(group, basis, resource, mark, size, group.Above, token, out box, out fallback, assemblyStorage);
    }

    private static bool TryMeasureHorizontalMark(IDocxMathControl owner, DocxMathBox basis, PdfFontResource resource, int mark,
        double size, bool aboveOperand, CancellationToken token, out DocxMathBox? box, out string? fallback,
        IMemoryReservation? assemblyStorage, bool allowLargestFixed = false)
    {
        box = null;
        fallback = "MissingMathHorizontalMarkMetrics";
        var font = resource.Font.Font;
        if (!font.TryGetMathConstants(out var constants) ||
            !DocxMathArgumentMetrics.TryGetScriptFontSize(font, size, 1, out double markSize)) return false;
        double gap = constants.GetValue(aboveOperand ? OpenTypeMathConstant.OverbarVerticalGap :
            OpenTypeMathConstant.UnderbarVerticalGap) * size / font.UnitsPerEm;
        double scale = markSize / font.UnitsPerEm;
        if (gap < 0d || !TryMeasureMathGlyphShape(resource, mark, basis.AdvanceWidth / scale, scale,
            horizontal: true, nearest: false, token, out var shape, assemblyStorage, allowLargestFixed))
        { fallback = "UnsupportedMathHorizontalMarkVariant"; return false; }

        // Center the horizontal ink on the operand and let measured ink own
        // clearance on its side of the operand's unchanged baseline.
        double markWidth = (shape.XMax - shape.XMin) * scale;
        double left = (basis.AdvanceWidth - markWidth) / 2d;
        double pad = Math.Max(0d, -left), right = left + markWidth;
        double x = pad + left - shape.XMin * scale;
        double y = aboveOperand ? basis.AboveBaseline + gap - shape.YMin * scale :
            -basis.BelowBaseline - gap - shape.YMax * scale;
        double width = pad + Math.Max(basis.Width, right), advance = pad + Math.Max(basis.AdvanceWidth, right);
        double above = Math.Max(basis.AboveBaseline, y + shape.YMax * scale);
        double below = Math.Max(basis.BelowBaseline, -y - shape.YMin * scale);
        if (!double.IsFinite(width) || !double.IsFinite(above) || !double.IsFinite(below) ||
            markWidth <= 0d || shape.YMax <= shape.YMin)
        { fallback = "InvalidMathHorizontalMarkExtent"; return false; }

        var color = owner.ControlText is { } control ? DocxTextColor.Read(control.ColorHex) : basis.Glyphs[0].Color;
        var glyphs = new List<DocxMathGlyphPlacement>(basis.Glyphs.Count + 1);
        foreach (var glyph in basis.Glyphs)
        {
            token.ThrowIfCancellationRequested();
            glyphs.Add(glyph with { X = glyph.X + pad });
        }
        glyphs.Add(new(mark, mark, resource, shape.EncodedGlyph, markSize, x, y, 0d, color)
        { OriginalGlyph = shape.Glyph, ControlOwner = owner, AssemblyParts = shape.Parts });
        List<DocxMathBookmarkPoint>? bookmarks = null;
        AppendBookmarkPoints(ref bookmarks, basis, pad, 0d, token);
        box = new(width, above, below, glyphs)
        { ParentMetrics = new(font, size), BookmarkPoints = bookmarks is null ? [] : bookmarks, LogicalAdvance = advance };
        fallback = null;
        return true;
    }
}
