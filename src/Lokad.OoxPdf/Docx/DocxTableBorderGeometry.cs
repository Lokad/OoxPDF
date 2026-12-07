using System.Globalization;

namespace Lokad.OoxPdf.Docx;

internal enum DocxTableBorderKind
{
    Single,
    Thick,
    Double,
    Triple,
    Dotted,
    Dashed,
    DashDotStroked,
    Compound,
    ThreeDimensional,
    Wave,
    InsetOrOutset,
    Suppressed,
    Unsupported,
    Count
}

internal static class DocxTableBorderGeometry
{
    private const double WordPdfBorderWidthScale = 0.96d;

    private static readonly Dictionary<string, DocxTableBorderKind> BorderKinds = new(StringComparer.OrdinalIgnoreCase)
    {
        ["single"] = DocxTableBorderKind.Single,
        ["thick"] = DocxTableBorderKind.Thick,
        ["double"] = DocxTableBorderKind.Double,
        ["triple"] = DocxTableBorderKind.Triple,
        ["dotted"] = DocxTableBorderKind.Dotted,
        ["dashed"] = DocxTableBorderKind.Dashed,
        ["dashSmallGap"] = DocxTableBorderKind.Dashed,
        ["dotDash"] = DocxTableBorderKind.Dashed,
        ["dotDotDash"] = DocxTableBorderKind.Dashed,
        ["dashDotStroked"] = DocxTableBorderKind.DashDotStroked,
        ["thinThickSmallGap"] = DocxTableBorderKind.Compound,
        ["thickThinSmallGap"] = DocxTableBorderKind.Compound,
        ["thinThickThinSmallGap"] = DocxTableBorderKind.Compound,
        ["thinThickMediumGap"] = DocxTableBorderKind.Compound,
        ["thickThinMediumGap"] = DocxTableBorderKind.Compound,
        ["thinThickThinMediumGap"] = DocxTableBorderKind.Compound,
        ["thinThickLargeGap"] = DocxTableBorderKind.Compound,
        ["thickThinLargeGap"] = DocxTableBorderKind.Compound,
        ["thinThickThinLargeGap"] = DocxTableBorderKind.Compound,
        ["threeDEmboss"] = DocxTableBorderKind.ThreeDimensional,
        ["threeDEngrave"] = DocxTableBorderKind.ThreeDimensional,
        ["wave"] = DocxTableBorderKind.Wave,
        ["doubleWave"] = DocxTableBorderKind.Wave,
        ["outset"] = DocxTableBorderKind.InsetOrOutset,
        ["inset"] = DocxTableBorderKind.InsetOrOutset,
        ["nil"] = DocxTableBorderKind.Suppressed,
        ["none"] = DocxTableBorderKind.Suppressed
    };

    public static DocxTableBorderKind Classify(string? value) => value is null
        ? DocxTableBorderKind.Single
        : BorderKinds.GetValueOrDefault(value, DocxTableBorderKind.Unsupported);

    public static bool TryResolveReviewPaintScale(double printScale, out double matrixScale)
    {
        matrixScale = Math.Round(printScale, 3);
        return double.IsFinite(printScale) && printScale > 0d && printScale < 1d && matrixScale > 0d &&
            Math.Abs(matrixScale - printScale) / printScale <= 0.001d;
    }

    public static DocxTableCellBorder? Find(IReadOnlyList<DocxTableCellBorder> borders, string edge)
    {
        return borders.FirstOrDefault(border => string.Equals(border.Edge, edge, StringComparison.OrdinalIgnoreCase));
    }

    public static DocxTableCellBorder? SelectStronger(DocxTableCellBorder? first, DocxTableCellBorder? second)
    {
        if (first is null)
        {
            return second;
        }

        if (second is null)
        {
            return first;
        }

        return ResolveVisibleWidth(second) > ResolveVisibleWidth(first) ? second : first;
    }

    public static bool IsSuppressed(DocxTableCellBorder? border)
    {
        return Classify(border?.Value) == DocxTableBorderKind.Suppressed;
    }

    public static double ResolveVisibleWidth(DocxTableCellBorder? border) =>
        ResolveNominalWidth(border) * WordPdfBorderWidthScale;

    public static double ResolveParagraphVisibleWidth(DocxTableCellBorder border) =>
        ResolveParagraphNominalWidth(border) * WordPdfBorderWidthScale;

    public static double ResolveParagraphNominalWidth(DocxTableCellBorder border)
    {
        double width = ResolveNominalWidth(border);
        if (ResolveParagraphCompoundBands(border.Value, width) is { } bands)
            return bands.Top + bands.Bottom + (bands.Center ?? 0d) + (bands.Center is null ? 1d : 2d) * bands.Gap;
        return border.Value == "triple" ? 5d * width : width;
    }

    public static (double Top, double? Center, double Bottom, double Gap)? ResolveParagraphCompoundBands(DocxTableCellBorder border) =>
        ResolveParagraphCompoundBands(border.Value, ResolveNominalWidth(border));

    private static (double Top, double? Center, double Bottom, double Gap)? ResolveParagraphCompoundBands(string? style, double width) =>
        style switch
        {
            // Exact horizontal Word paragraph controls at .5, 1.5 and 3 pt.
            // These are ordered from the top of the printed strip.
            "thinThickSmallGap" => (width, null, 0.75d, 0.75d),
            "thinThickThinSmallGap" => (0.75d, width, 0.75d, 0.75d),
            "thinThickMediumGap" => (width, null, width / 2d, width / 2d),
            "thickThinMediumGap" => (width / 2d, null, width, width / 2d),
            "thickThinLargeGap" => (0.75d, null, 1.5d, width),
            "thinThickThinLargeGap" => (0.75d, 1.5d, 0.75d, width),
            _ => null
        };

    public static double ResolveLeftVerticalBorderWidth(DocxTableCellLayout cell)
    {
        var borders = cell.VisualCell.Borders;
        return ResolveVisibleWidth(Find(borders, "left") ?? Find(borders, "start"));
    }

    public static double ResolveTopStripTop(DocxTableCellLayout cell, double width, bool centered) =>
        cell.Y + cell.Height + (centered ? width / 2d : 0d);

    public static double ResolveNominalWidth(DocxTableCellBorder? border)
    {
        if (border is null)
        {
            return 0d;
        }

        DocxTableBorderKind kind = Classify(border.Value);
        if (kind == DocxTableBorderKind.Suppressed)
        {
            return 0d;
        }

        double lineWidth = int.TryParse(border.SizeValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int eighths)
            ? Math.Max(0.25d, eighths / 8d)
            : 0.75d;
        // Word's double border has two authored-width strokes and an equal gap.
        return border.UseDoubleBandWidth && kind == DocxTableBorderKind.Double
            ? 3d * lineWidth : lineWidth;
    }

    public static DocxTable ResolveUniformDoubleBodyTable(DocxTable table, double scale, double availableWidth)
    {
        if (scale != 1d || table.UseLegacyTableGrid ||
            table.Revisions.Count != 0 || table.ColumnWidthsPoints.Sum() > availableWidth ||
            table.Rows.Any(row => table.ResolveCellSpacing(row) is > 0d || row.Revisions.Count != 0 || row.Cells.Any(cell =>
                cell.Revisions.Count != 0 || cell.GridSpan != 1 || cell.ParticipatesInVerticalMerge ||
                cell.BodyElements.Any(element => element is DocxTableElement)))) return table;
        var borders = table.Rows.SelectMany(row => row.Cells).SelectMany(cell => cell.Borders)
            .Where(border => ResolveVisibleWidth(border) > 0d).ToArray();
        if (borders.Length == 0 || borders.Any(border =>
            !string.Equals(border.Value, "double", StringComparison.OrdinalIgnoreCase) ||
            !int.TryParse(border.SizeValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out int eighths) || eighths <= 0) ||
            borders.Select(ResolveNominalWidth).Distinct().Count() != 1) return table;
        return table with { Rows = table.Rows.Select(row => row with {
            Cells = row.Cells.Select(cell => cell with {
                Borders = cell.Borders.Select(border => border with {
                    UseDoubleBandWidth = string.Equals(border.Value, "double", StringComparison.OrdinalIgnoreCase)
                }).ToArray()
            }).ToArray()
        }).ToArray() };
    }
}
