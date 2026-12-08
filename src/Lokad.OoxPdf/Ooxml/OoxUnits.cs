using System.Globalization;

namespace Lokad.OoxPdf.Ooxml;

internal static class OoxUnits
{
    public const double EmusPerInch = 914400d;
    public const double TwipsPerPoint = 20d;
    public const double PointsPerInch = 72d;
    public const long OfficeDrawingDefaultLineWidthEmus = 9525;

    public static double EmuToPoints(long emu)
    {
        return emu / EmusPerInch * PointsPerInch;
    }

    public static double TwipsToPoints(long twips)
    {
        return twips / TwipsPerPoint;
    }

    public static double NormalizeDrawingAngleDegrees(long angle)
    {
        const long unitsPerDegree = 60_000L;
        const long unitsPerTurn = 360L * unitsPerDegree;
        return (angle % unitsPerTurn) / (double)unitsPerDegree;
    }

    public static long? ReadSectionTwipsMeasure(string? value, bool allowNegativeMeasure = false)
    {
        if (long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long twips))
            return twips;

        return ReadUniversalTwipsMeasure(value.AsSpan(), allowNegativeMeasure);
    }

    public static long? ReadUniversalTwipsMeasure(ReadOnlySpan<char> measure, bool allowNegativeMeasure = false) =>
        ReadUniversalMeasure(measure, (decimal)TwipsPerPoint, allowNegativeMeasure);

    public static long? ReadCoordinateEmus(string? value) =>
        long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out long emus)
            ? emus
            : ReadUniversalMeasure(value.AsSpan().Trim(), (decimal)EmusPerInch / (decimal)PointsPerInch, allowNegativeMeasure: true);

    private static long? ReadUniversalMeasure(ReadOnlySpan<char> measure, decimal unitsPerPoint, bool allowNegativeMeasure)
    {
        if (!HasUniversalMeasureSyntax(measure, allowNegativeMeasure)) return null;

        try
        {
            return ReadPhysicalMeasure(measure, unitsPerPoint);
        }
        catch (InvalidDataException)
        {
            // The caller owns the missing/malformed policy for this field.
            return null;
        }
    }

    public static decimal? ReadUniversalMeasurePoints(ReadOnlySpan<char> measure, bool allowNegativeMeasure = false)
    {
        if (!HasUniversalMeasureSyntax(measure, allowNegativeMeasure) ||
            ReadPointsPerUnit(measure[^2..]) is not { } factor ||
            !TryReadMeasureNumber(measure[..^2], out decimal number))
            return null;

        try { return number * factor; }
        catch (OverflowException) { return null; }
    }

    private static bool HasUniversalMeasureSyntax(ReadOnlySpan<char> measure, bool allowNegativeMeasure)
    {
        if (measure.Length < 3) return false;
        // The universal-measure alternative is a decimal with a unit suffix.
        // Only signed fields allow a minus.
        ReadOnlySpan<char> number = measure[..^2];
        if (allowNegativeMeasure && number[0] == '-') number = number[1..];
        return !number.IsEmpty && char.IsAsciiDigit(number[0]) && char.IsAsciiDigit(number[^1]);
    }

    // A bare number is already in the field's units. A recognized suffix must
    // carry a valid physical measure before it can be converted to those units.
    public static long? ReadPhysicalMeasure(ReadOnlySpan<char> measure, decimal unitsPerPoint)
    {
        if (measure.Length < 3)
            return null;

        return ReadPointsPerUnit(measure[^2..]) is { } factor
            ? ReadScaledMeasure(measure[..^2], factor * unitsPerPoint) : null;
    }

    private static decimal? ReadPointsPerUnit(ReadOnlySpan<char> unit) => unit switch
    {
        "pt" => 1m,
        "in" => 72m,
        "cm" => 72m / 2.54m,
        "mm" => 72m / 25.4m,
        "pc" or "pi" => 12m,
        _ => null
    };

    public static long ReadScaledMeasure(ReadOnlySpan<char> number, decimal factor)
    {
        if (!TryReadMeasureNumber(number, out decimal value))
            throw new InvalidDataException("Malformed OOXML measure.");

        try
        {
            return checked((long)decimal.Round(value * factor, 0, MidpointRounding.AwayFromZero));
        }
        catch (OverflowException ex)
        {
            throw new InvalidDataException("OOXML measure is outside the supported range.", ex);
        }
    }

    private static bool TryReadMeasureNumber(ReadOnlySpan<char> number, out decimal value) =>
        decimal.TryParse(number, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
            CultureInfo.InvariantCulture, out value);
}
