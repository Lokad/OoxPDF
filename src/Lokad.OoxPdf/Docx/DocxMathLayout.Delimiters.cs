using System.Text;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private static DocxMathDelimiter? GetDelimiter(DocxEquation equation) =>
        GetSupportedDelimiter(GetSingleSupportedChild(equation));

    // The match setting only changes painted delimiter marks.
    private static DocxMathDelimiter? GetSupportedDelimiter(DocxMathNode? node) =>
        node is DocxMathDelimiter { HasUnsupportedProperties: false, Arguments.Count: > 0 } delimiter &&
        (delimiter.ShapeValue is null or "centered" || delimiter.ShapeValue == "match" && !HasDelimiterMarks(delimiter)) &&
        (delimiter.ControlText is null || DocxMathRowLayout.HasSupportedTextFormatting(delimiter.ControlText, allowBold: false)) &&
        IsCharacter(delimiter.BeginCharacter) && IsCharacter(delimiter.EndCharacter) &&
        (delimiter.Arguments.Count == 1 || IsCharacter(delimiter.SeparatorCharacter)) ? delimiter : null;

    private static bool HasDelimiterMarks(DocxMathDelimiter delimiter) =>
        delimiter.BeginCharacter.Length != 0 || delimiter.EndCharacter.Length != 0 ||
        delimiter.Arguments.Count > 1 && delimiter.SeparatorCharacter.Length != 0;

    private static bool IsCharacter(string value) => value.Length == 0 ||
        Rune.TryGetRuneAt(value, 0, out Rune rune) && rune.Utf16SequenceLength == value.Length;

    private static bool TryGetDelimiterRuns(DocxEquation equation, DocxMathDelimiter delimiter, CancellationToken token,
        out IReadOnlyList<DocxMathRunSource> runs)
    {
        var result = new List<DocxMathRunSource>();
        foreach (var argument in delimiter.Arguments)
        {
            token.ThrowIfCancellationRequested(); var child = equation with { Content = argument };
            // Admission shares the measured literal/structured argument roles.
            // A delimiter or unknown deeper owner cannot
            // recursively rediscover itself through the general composer.
            if (!HasStructuredBoxArgument(child, token, allowEquationArray: true) &&
                !DocxMathRowLayout.TryGetRenderCodePoints(argument, token, out _, out _) ||
                !TryGetRuns(child, token, out var sources))
            { runs = []; return false; }
            result.AddRange(sources);
        }
        if (result.Count != 0 && HasDelimiterMarks(delimiter))
            result[0] = result[0] with { ControlOwners = [delimiter, .. result[0].ControlOwners] };
        runs = result; return true;
    }

    public static IReadOnlyList<int> GetControlCodePoints(IDocxMathControl control) => control switch
    {
        DocxMathRadical => [0x221A],
        DocxMathFraction { TypeValue: "skw" } => [0x2044],
        DocxMathNary { Character: { Length: > 0 } character } => [Rune.GetRuneAt(character, 0).Value],
        DocxMathDecoration { Mark: { } mark } => [mark],
        DocxMathGroupCharacter { Mark: { } mark } => [mark],
        DocxMathDelimiter delimiter => (delimiter.BeginCharacter + delimiter.EndCharacter +
            (delimiter.Arguments.Count > 1 ? delimiter.SeparatorCharacter : string.Empty)).EnumerateRunes()
            .Select(rune => rune.Value).Distinct().ToArray(),
        _ => []
    };

    private static bool TryMeasureDelimiter(DocxEquation equation, DocxMathDelimiter delimiter,
        Func<DocxMathRun, PdfFontResource?> resolveFont, CancellationToken token,
        out DocxMathBox? box, out string? fallback, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics,
        OpenTypeFont? parentMetricsFont, double? rowControlSize, IMemoryReservation? assemblyStorage)
    {
        box = null;
        if (!TryGetDelimiterRuns(equation, delimiter, token, out var sources))
        { fallback = "UnsupportedMathDelimiterSource"; return false; }

        bool hasMarks = HasDelimiterMarks(delimiter);
        if (!hasMarks && delimiter.Arguments.Count == 1)
        {
            // With no painted marks, the original operand owns its math frame.
            return TryMeasure(equation with { Content = delimiter.Arguments[0] }, resolveFont, token,
                out box, out fallback, parentMetricsFont, resolveControlFont, resolveControlMetrics, rowControlSize, assemblyStorage);
        }

        PdfFontResource? resource = null;
        OpenTypeFont? font = null;
        OpenTypeMathConstants constants = default;
        double size = 0d;
        if (hasMarks)
        {
            resource = ResolveControlResource(delimiter, sources, resolveFont, resolveControlFont);
            font = resource?.Font.Font;
            if (font is null || !font.TryGetMathConstants(out constants))
            { fallback = "MissingMathDelimiterConstants"; return false; }
            size = ResolveControlSize(delimiter, equation, sources);
            if (!double.IsFinite(size) || size <= 0d)
            { fallback = "InvalidMathDelimiterSize"; return false; }
        }

        var children = new List<DocxMathBox>();
        double above = 0d, below = 0d;
        foreach (var argument in delimiter.Arguments)
        {
            token.ThrowIfCancellationRequested();
            var childEquation = equation with { Content = argument };
            bool measured = font is null
                ? TryMeasure(childEquation, resolveFont, token, out var child, out fallback, parentMetricsFont,
                    resolveControlFont, resolveControlMetrics, rowControlSize, assemblyStorage)
                : TryMeasureBoxArgument(childEquation, resolveFont, font, size, token, out child, out fallback,
                    resolveControlFont: resolveControlFont, resolveControlMetrics: resolveControlMetrics, assemblyStorage: assemblyStorage, allowEquationArray: true);
            if (!measured || child is null)
            { fallback ??= "UnsupportedMathDelimiterArgument"; return false; }
            children.Add(child);
            above = Math.Max(above, child.AboveBaseline);
            below = Math.Max(below, child.BelowBaseline);
        }
        double glyphSize = 0d, scale = 0d, axis = 0d, height = 0d, subformulaMinimum = 0d;
        if (font is not null)
        {
            glyphSize = OfficePdfTextEmissionProfile.FontSize(size);
            scale = glyphSize / font.UnitsPerEm;
            axis = constants.GetValue(OpenTypeMathConstant.AxisHeight) * size / font.UnitsPerEm;
            subformulaMinimum = constants.DelimitedSubFormulaMinHeight * scale;
            height = children.Max(child => child.EnclosureHeight ??
                2d * Math.Max(child.AboveBaseline - axis, child.BelowBaseline + axis));
            if (!double.IsFinite(height) || height <= 0d)
            { fallback = "InvalidMathDelimiterExtent"; return false; }
        }
        RgbColor? color = children.SelectMany(child => child.Glyphs).FirstOrDefault()?.Color;
        if (delimiter.ControlText is { } control) { color = DocxTextColor.Read(control.ColorHex); }
        var glyphs = new List<DocxMathGlyphPlacement>();
        var rules = new List<DocxMathRulePlacement>();
        List<DocxMathBookmarkPoint>? bookmarks = null;
        double advance = 0d, width = 0d, delimiterHeight = 0d;
        if (!AppendDelimiter(delimiter.BeginCharacter)) { fallback = "UnsupportedMathDelimiterVariant"; return false; }
        for (int i = 0; i < children.Count; i++)
        {
            if (i > 0 && !AppendDelimiter(delimiter.SeparatorCharacter)) { fallback = "UnsupportedMathDelimiterSeparator"; return false; }
            var child = children[i];double childX = advance;
            AppendBookmarkPoints(ref bookmarks, child, childX, 0d, token);
            foreach (var glyph in child.Glyphs) { token.ThrowIfCancellationRequested(); glyphs.Add(glyph with { X = glyph.X + childX }); }
            foreach (var rule in child.Rules) { token.ThrowIfCancellationRequested(); rules.Add(rule with { X = rule.X + childX }); }
            width = Math.Max(width, childX + child.Width); advance += child.AdvanceWidth;
        }
        if (!AppendDelimiter(delimiter.EndCharacter)) { fallback = "UnsupportedMathDelimiterVariant"; return false; }
        width = Math.Max(width, advance);
        if (!double.IsFinite(width) || !double.IsFinite(above) || !double.IsFinite(below) || width <= 0d)
        { fallback = "InvalidMathDelimiterExtent"; return false; }
        // Classification follows the painted enclosing mark, so a small fixed
        // delimiter stays an opening/closing atom even around taller content.
        bool subformula = subformulaMinimum > 0d && delimiterHeight >= subformulaMinimum;
        box = new(width, above, below, glyphs)
        { BookmarkPoints = bookmarks is null ? [] : bookmarks, LogicalAdvance = advance == width ? null : advance, Rules = rules, ParentMetrics = font is null ? null : new(font, size),
            Edges = new(delimiter.BeginCharacter.Length > 0 ? (subformula ? DocxMathRowLayout.AtomKind.Inner : DocxMathRowLayout.AtomKind.Open) : children[0].Edges?.First ?? DocxMathRowLayout.AtomKind.Ordinary,
                delimiter.EndCharacter.Length > 0 ? (subformula ? DocxMathRowLayout.AtomKind.Inner : DocxMathRowLayout.AtomKind.Close) : children[^1].Edges?.Last ?? DocxMathRowLayout.AtomKind.Ordinary,
                delimiter.BeginCharacter.Length == 0 && children[0].Edges?.FirstNormalText == true) };
        fallback = null;
        return true;

        bool AppendDelimiter(string character)
        {
            if (character.Length == 0) { return true; }
            if (resource is null || font is null) return false;
            token.ThrowIfCancellationRequested();
            int point = Rune.GetRuneAt(character, 0).Value;
            MathGlyphShape? shape;
            bool measured = delimiter.GrowValue == false
                ? TryMeasureFixedGlyphShape(resource, font.MapCodePoint(point), 0d, point, out shape)
                : TryMeasureVerticalGlyphShape(resource, point, height / scale, scale, nearest: true, token, out shape, assemblyStorage);
            if (!measured || shape is null) return false;
            double baseline = axis - (shape.YMax + shape.YMin) / 2d * scale;
            double glyphAdvance = shape.AdvanceWidth * scale;
            delimiterHeight = Math.Max(delimiterHeight, (shape.YMax - shape.YMin) * scale);
            glyphs.Add(new(point, point, resource, shape.EncodedGlyph, glyphSize,
                advance, baseline, glyphAdvance, color)
                { OriginalGlyph = shape.Glyph, ControlOwner = delimiter, AssemblyParts = shape.Parts });
            width = Math.Max(width, advance + shape.XMax * scale);
            above = Math.Max(above, baseline + shape.YMax * scale);
            below = Math.Max(below, -baseline - shape.YMin * scale);
            advance += glyphAdvance;
            return true;
        }
    }
}
