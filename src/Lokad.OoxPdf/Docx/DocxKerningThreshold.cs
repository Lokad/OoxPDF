using System.Globalization;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Docx;

internal static class DocxKerningThreshold
{
    private const int MaximumHalfPoints = 32767;

    internal static bool IsMet(double minimum, double nominalFontSize) =>
        minimum > 0 && nominalFontSize * 2d >= minimum;

    internal static bool TryGetMinimum(DocxTextRun run, out double minimum) =>
        TryGetMinimum(run.KerningMinimumHalfPointsValue, out minimum);

    internal static bool TryGetMinimum(string? token, out double minimum)
    {
        minimum = 0;
        if (token is null) return true;
        if (ushort.TryParse(token, NumberStyles.None, CultureInfo.InvariantCulture, out ushort halfPoints))
        {
            minimum = halfPoints;
            return halfPoints <= MaximumHalfPoints;
        }

        if (OoxUnits.ReadUniversalMeasurePoints(token) is not decimal points || points > MaximumHalfPoints / 2m)
            return false;
        minimum = (double)(points * 2m);
        return true;
    }

    internal static bool TryResolve(DocxTextRun run, out bool enabled)
    {
        enabled = false;
        if (!TryGetMinimum(run, out double minimum) || !double.IsFinite(run.FontSize) || run.FontSize <= 0d) return false;
        enabled = IsMet(minimum, run.FontSize);
        return true;
    }
}
