using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    private sealed record MathGlyphShape(ushort Glyph, string EncodedGlyph, double ConstructionAdvance, double AdvanceWidth,
        double XMin, double YMin, double XMax, double YMax, IReadOnlyList<DocxMathGlyphPartPlacement> Parts);

    private static bool TryMeasureVerticalGlyphShape(PdfFontResource resource, int point, double height, double glyphScale,
        bool nearest, CancellationToken token, [NotNullWhen(true)] out MathGlyphShape? shape,
        IMemoryReservation? assemblyStorage) =>
        TryMeasureMathGlyphShape(resource, point, height, glyphScale, horizontal: false, nearest, token, out shape, assemblyStorage);

    private static bool TryMeasureMathGlyphShape(PdfFontResource resource, int point, double target, double glyphScale,
        bool horizontal, bool nearest, CancellationToken token, [NotNullWhen(true)] out MathGlyphShape? shape,
        IMemoryReservation? assemblyStorage, bool allowLargestFixed = false)
    {
        shape = null;
        var font = resource.Font.Font;
        ushort canonical = font.MapCodePoint(point);
        bool ready = horizontal ? font.TryGetMathHorizontalVariant(canonical, target, token, out var selected) :
            nearest ? font.TryGetNearestMathVerticalVariant(canonical, target, token, out selected) :
            font.TryGetMathVerticalVariant(canonical, target, token, out selected);
        if (ready)
        {
            // An encoding/bounds failure in a selected variant remains a failure;
            // an assembly only supplies an extent that ready-made shapes cannot.
            return TryMeasureFixedGlyphShape(resource, selected.Glyph, selected.Advance, point, out shape);
        }
        long previousCapacity = assemblyStorage?.Bytes ?? 0;
        bool retained = false;
        try
        {
            bool assembled = horizontal ? font.TryGetMathHorizontalAssembly(canonical, token, out var assembly) :
                font.TryGetMathVerticalAssembly(canonical, token, out assembly);
            if (!assembled || assembly is null)
                return allowLargestFixed && font.TryGetLargestMathHorizontalVariant(canonical, token, out var largest) &&
                    TryMeasureFixedGlyphShape(resource, largest.Glyph, largest.Advance, point, out shape);
            if (!DocxMathGlyphAssembly.TryArrange(assembly, target, token, out var arranged, out double constructionAdvance,
                    assemblyStorage) || arranged is null) return false;
            var parts = new DocxMathGlyphPartPlacement[arranged.Count];
            double xMin = double.PositiveInfinity, yMin = double.PositiveInfinity,
                xMax = double.NegativeInfinity, yMax = double.NegativeInfinity, advance = 0d;
            for (int index = 0; index < arranged.Count; index++)
            {
                token.ThrowIfCancellationRequested();
                var part = arranged[index];
                if (!font.TryGetGlyphBounds(part.Part.Glyph, out var bounds) ||
                    !resource.Font.TryGetEncodedCid(part.Part.Glyph, out ushort cid)) return false;
                string encoded = cid.ToString("X4", CultureInfo.InvariantCulture);
                double x = horizontal ? part.Offset : 0d, y = horizontal ? 0d : part.Offset;
                parts[index] = new(part.Part.Glyph, encoded, x * glyphScale, y * glyphScale);
                advance = Math.Max(advance, font.GetAdvanceWidth(part.Part.Glyph));
                xMin = Math.Min(xMin, x + bounds.XMin); xMax = Math.Max(xMax, x + bounds.XMax);
                yMin = Math.Min(yMin, y + bounds.YMin); yMax = Math.Max(yMax, y + bounds.YMax);
            }
            shape = new(parts[0].OriginalGlyph, parts[0].EncodedGlyph, constructionAdvance, horizontal ? constructionAdvance : advance,
                xMin, yMin, xMax, yMax, Array.AsReadOnly(parts));
            retained = true;
            return true;
        }
        finally
        {
            if (!retained) OoxMemory.Resize(assemblyStorage, previousCapacity);
        }
    }

    private static bool TryMeasureFixedGlyphShape(PdfFontResource resource, ushort glyph, double constructionAdvance, int point,
        [NotNullWhen(true)] out MathGlyphShape? shape)
    {
        shape = null;
        var font = resource.Font.Font;
        if (glyph == 0 || !font.TryGetGlyphBounds(glyph, out var bounds) ||
            !resource.Font.TryGetEncodedCid(glyph, point, out ushort cid)) return false;
        shape = new(glyph, cid.ToString("X4", CultureInfo.InvariantCulture), constructionAdvance,
            font.GetAdvanceWidth(glyph), bounds.XMin, bounds.YMin, bounds.XMax, bounds.YMax, []);
        return true;
    }
}
