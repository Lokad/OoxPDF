using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Docx;

internal sealed partial class DocxReader
{
    private sealed record DocxTableStyle(
        string? BasedOnStyleId,
        DocxTableStyleProperties Table,
        DocxTableCellStyle Cell,
        IReadOnlyList<DocxTableCellBorder> TableBorders,
        IReadOnlyDictionary<string, DocxTableConditionalStyle> ConditionalRegions)
    {
        public static DocxTableStyle Empty { get; } = new(null, DocxTableStyleProperties.Empty, DocxTableCellStyle.Empty, [], new Dictionary<string, DocxTableConditionalStyle>());
        public DocxTableRowStyle Row { get; init; }
        public bool UsesTableNormal { get; init; }
        public bool HasCompleteInheritance { get; init; }
        public bool HasDeclaredTableProperties { get; init; }

        public DocxTableStyle Merge(DocxTableStyle other)
        {
            var conditional = new Dictionary<string, DocxTableConditionalStyle>(ConditionalRegions, StringComparer.Ordinal);
            foreach ((string region, DocxTableConditionalStyle regionStyle) in other.ConditionalRegions)
            {
                conditional[region] = conditional.TryGetValue(region, out DocxTableConditionalStyle inherited)
                    ? new(inherited.Cell.Merge(regionStyle.Cell), inherited.Row.Merge(regionStyle.Row))
                    : regionStyle;
            }

            return new DocxTableStyle(
                other.BasedOnStyleId ?? BasedOnStyleId,
                Table.Merge(other.Table),
                Cell.Merge(other.Cell),
                other.TableBorders.Count == 0 ? TableBorders : other.TableBorders,
                conditional)
            {
                Row = Row.Merge(other.Row),
                UsesTableNormal = UsesTableNormal || other.UsesTableNormal
            };
        }
    }

    private readonly record struct DocxTableRowFlag(bool Enabled, string? Value);

    private readonly record struct DocxTableRowStyle(DocxTableRowFlag? CantSplit, DocxTableRowFlag? RepeatHeader)
    {
        public DocxTableRowStyle Merge(DocxTableRowStyle other) =>
            new(other.CantSplit ?? CantSplit, other.RepeatHeader ?? RepeatHeader);
    }

    private readonly record struct DocxTableConditionalStyle(DocxTableCellStyle Cell, DocxTableRowStyle Row);

    private sealed record DocxTableStyleProperties(
        string? LayoutValue,
        (double? Points, string? Value, string? Type)? PreferredWidth,
        double? IndentPoints,
        string? IndentValue,
        string? IndentType,
        double? CellSpacingPoints,
        string? CellSpacingValue,
        string? CellSpacingType,
        int? RowBandSize,
        int? ColumnBandSize,
        DocxTextAlignment? Alignment = null,
        bool? VisualRightToLeft = null)
    {
        public static DocxTableStyleProperties Empty { get; } = new(null, null, null, null, null, null, null, null, null, null);

        public DocxTableStyleProperties Merge(DocxTableStyleProperties other)
        {
            return new DocxTableStyleProperties(
                other.LayoutValue ?? LayoutValue,
                other.PreferredWidth ?? PreferredWidth,
                other.IndentPoints ?? IndentPoints,
                other.IndentValue ?? IndentValue,
                other.IndentType ?? IndentType,
                other.CellSpacingPoints ?? CellSpacingPoints,
                other.CellSpacingValue ?? CellSpacingValue,
                other.CellSpacingType ?? CellSpacingType,
                other.RowBandSize ?? RowBandSize,
                other.ColumnBandSize ?? ColumnBandSize,
                other.Alignment ?? Alignment,
                other.VisualRightToLeft ?? VisualRightToLeft);
        }
    }

    private sealed record DocxTableCellStyle(
        DocxResolvedParagraphProperties Paragraph,
        DocxResolvedRunProperties Run,
        (string? FillHex, string? Value, string? Color)? Shading,
        string? VerticalAlignmentValue,
        IReadOnlyList<DocxTableCellBorder> Borders,
        DocxTableCellMargins Margins,
        bool? NoWrap,
        string? NoWrapValue,
        bool? FitText,
        string? FitTextValue,
        string? TextDirectionValue)
    {
        public static DocxTableCellStyle Empty { get; } = new(DocxResolvedParagraphProperties.Empty, DocxResolvedRunProperties.Empty, null, null, [], DocxTableCellMargins.Empty, null, null, null, null, null);

        public DocxTableCellStyle Merge(DocxTableCellStyle other)
        {
            return new DocxTableCellStyle(
                Paragraph.Merge(other.Paragraph),
                Run.Merge(other.Run),
                other.Shading ?? Shading,
                other.VerticalAlignmentValue ?? VerticalAlignmentValue,
                other.Borders.Count == 0 ? Borders : other.Borders,
                other.Margins.Merge(Margins),
                other.NoWrap ?? NoWrap,
                other.NoWrapValue ?? NoWrapValue,
                other.FitText ?? FitText,
                other.FitTextValue ?? FitTextValue,
                other.TextDirectionValue ?? TextDirectionValue);
        }
    }

    private static DocxTableStyle ReadTableStyle(XElement style, IReadOnlyDictionary<string, string>? runThemeColors)
    {
        // Word identifies the intrinsic style by its reserved primary name,
        // unless explicitly custom. Its authored children (including basedOn)
        // do not replace the built-in empty formatting and 108dxa cell padding.
        if (!OoxBoolean.ParseAttribute(style, WordprocessingNamespace + "customStyle", false) &&
            string.Equals(((string?)style.Element(WordprocessingNamespace + "name")?
                .Attribute(WordprocessingNamespace + "val"))?.Trim(), "Normal Table", StringComparison.OrdinalIgnoreCase))
        {
            return DocxTableStyle.Empty with
            {
                UsesTableNormal = true,
                Cell = DocxTableCellStyle.Empty with
                {
                    Margins = new DocxTableCellMargins(0d, 108d / 20d, 0d, 108d / 20d, "0", "108", "0", "108")
                }
            };
        }

        var conditional = new Dictionary<string, DocxTableConditionalStyle>(StringComparer.Ordinal);
        foreach (XElement region in style.Elements(WordprocessingNamespace + "tblStylePr"))
        {
            string? type = (string?)region.Attribute(WordprocessingNamespace + "type");
            // Word discards wholeTable declarations. They also must not trigger
            // the source-order restriction on inheriting table properties.
            if (type is not (null or "wholeTable"))
            {
                XElement? cellProperties = region.Element(WordprocessingNamespace + "tcPr");
                conditional[type] = new(
                    ReadTableCellStyle(cellProperties,
                        region.Element(WordprocessingNamespace + "pPr"),
                        region.Element(WordprocessingNamespace + "rPr"), runThemeColors) with
                    {
                        Margins = ReadTableCellMargins(cellProperties)
                    },
                    ReadTableRowStyle(region.Element(WordprocessingNamespace + "trPr")));
            }
        }

        XElement? tableProperties = style.Element(WordprocessingNamespace + "tblPr");
        return new DocxTableStyle(
            (string?)style.Element(WordprocessingNamespace + "basedOn")?.Attribute(WordprocessingNamespace + "val"),
            ReadTableStyleProperties(tableProperties),
            ReadTableCellStyle(
                style.Element(WordprocessingNamespace + "tcPr"),
                style.Element(WordprocessingNamespace + "pPr"),
                style.Element(WordprocessingNamespace + "rPr"), runThemeColors) with
            {
                Margins = ReadDefaultCellMargins(tableProperties)
            },
            ReadTableBorders(tableProperties, runThemeColors),
            conditional)
        {
            Row = ReadTableRowStyle(style.Element(WordprocessingNamespace + "trPr")),
            HasDeclaredTableProperties = tableProperties?.HasElements == true ||
                style.Element(WordprocessingNamespace + "tcPr")?.HasElements == true || conditional.Count != 0
        };
    }

    private static DocxTableStyleProperties ReadTableStyleProperties(XElement? tableProperties)
    {
        XElement? tableWidth = tableProperties?.Element(WordprocessingNamespace + "tblW");
        XElement? tableIndent = ReadTableIndent(tableProperties);
        XElement? tableCellSpacing = tableProperties?.Element(WordprocessingNamespace + "tblCellSpacing");
        return new DocxTableStyleProperties(
            ReadTableLayoutValue(tableProperties),
            ReadPreferredWidth(tableWidth),
            ReadDxaWidth(tableIndent, allowNegativeMeasure: true),
            (string?)tableIndent?.Attribute(WordprocessingNamespace + "w"),
            (string?)tableIndent?.Attribute(WordprocessingNamespace + "type"),
            ReadTableCellSpacingPoints(tableCellSpacing),
            (string?)tableCellSpacing?.Attribute(WordprocessingNamespace + "w"),
            (string?)tableCellSpacing?.Attribute(WordprocessingNamespace + "type"),
            ReadNonNegativeIntAttribute(tableProperties?.Element(WordprocessingNamespace + "tblStyleRowBandSize"), WordprocessingNamespace + "val"),
            ReadNonNegativeIntAttribute(tableProperties?.Element(WordprocessingNamespace + "tblStyleColBandSize"), WordprocessingNamespace + "val"),
            ReadAlignment(ReadAlignmentValue(tableProperties)),
            ReadTableVisualDirection(tableProperties));
    }

    private static bool? ReadTableVisualDirection(XElement? properties) =>
        properties?.Element(WordprocessingNamespace + "bidiVisual") is { } direction
            ? OoxBoolean.ParseElement(direction, true, WordprocessingNamespace + "val") : null;

    private static IReadOnlyDictionary<string, DocxTableStyle> ResolveTableStyles(IReadOnlyDictionary<string, DocxTableStyle> tableStyles)
    {
        var sourceOrder = tableStyles.Keys.Select((id, index) => (id, index))
            .ToDictionary(item => item.id, item => item.index, StringComparer.Ordinal);
        var resolved = new Dictionary<string, DocxTableStyle>(StringComparer.Ordinal);
        foreach (string styleId in tableStyles.Keys)
        {
            resolved[styleId] = ResolveTableStyle(styleId, tableStyles, sourceOrder);
        }

        return resolved;
    }

    private static DocxTableStyle ResolveTableStyle(string styleId, IReadOnlyDictionary<string, DocxTableStyle> tableStyles,
        IReadOnlyDictionary<string, int> sourceOrder)
    {
        var chain = new Stack<(string Id, DocxTableStyle Style)>();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        string? currentStyleId = styleId;
        while (currentStyleId is not null && seen.Add(currentStyleId) && tableStyles.TryGetValue(currentStyleId, out DocxTableStyle? style))
        {
            chain.Push((currentStyleId, style));
            currentStyleId = style.BasedOnStyleId;
        }

        bool complete = currentStyleId is null;
        DocxTableStyle resolved = DocxTableStyle.Empty;
        while (chain.Count != 0)
        {
            var (id, style) = chain.Pop();
            // Independent Word controls: table/cell formatting declarations
            // inherit only earlier parents. Apply this at every source link, so
            // ordinary descendants retain that parent's effective properties.
            // Empty and text-only styles retain forward references. Invalid chains
            // retain their existing missing/cyclic inheritance fallback.
            if (complete && style.HasDeclaredTableProperties && style.BasedOnStyleId is { } parent &&
                sourceOrder[parent] > sourceOrder[id])
            {
                resolved = DocxTableStyle.Empty;
            }
            resolved = resolved.Merge(style);
        }

        if (complete && !resolved.UsesTableNormal)
        {
            // A resolved custom style has zero implicit horizontal padding.
            // Bare/missing styles and incomplete chains retain their fallback.
            resolved = resolved with { Cell = resolved.Cell with { Margins = resolved.Cell.Margins with {
                LeftPoints = resolved.Cell.Margins.LeftPoints ?? 0d,
                RightPoints = resolved.Cell.Margins.RightPoints ?? 0d
            } } };
        }

        return resolved with
        {
            BasedOnStyleId = tableStyles.TryGetValue(styleId, out DocxTableStyle? source)
                ? source.BasedOnStyleId
                : null,
            HasCompleteInheritance = complete
        };
    }

    private static DocxTableCellStyle ReadTableCellStyle(
        XElement? cellProperties,
        XElement? paragraphProperties,
        XElement? runProperties,
        IReadOnlyDictionary<string, string>? runThemeColors)
    {
        XElement? noWrap = cellProperties?.Element(WordprocessingNamespace + "noWrap");
        XElement? fitText = cellProperties?.Element(WordprocessingNamespace + "tcFitText");
        return new DocxTableCellStyle(
            ReadParagraphProperties(paragraphProperties, runThemeColors),
            ReadRunProperties(runProperties, runThemeColors),
            ReadTableCellShading(cellProperties, runThemeColors),
            (string?)cellProperties
                ?.Element(WordprocessingNamespace + "vAlign")
                ?.Attribute(WordprocessingNamespace + "val"),
            ReadTableCellBorders(cellProperties, runThemeColors),
            DocxTableCellMargins.Empty,
            ReadOnOff(noWrap),
            (string?)noWrap?.Attribute(WordprocessingNamespace + "val"),
            ReadOnOff(fitText),
            (string?)fitText?.Attribute(WordprocessingNamespace + "val"),
            (string?)cellProperties
                ?.Element(WordprocessingNamespace + "textDirection")
                ?.Attribute(WordprocessingNamespace + "val"));
    }

    private static (string? FillHex, string? Value, string? Color)? ReadTableCellShading(
        XElement? cellProperties, IReadOnlyDictionary<string, string>? themeColors)
    {
        // A declared shading owns its colors, including the automatic defaults.
        // Only the absence of the entire declaration inherits lower-layer shading.
        XElement? shading = cellProperties?.Element(WordprocessingNamespace + "shd");
        return shading is null ? null : (ReadShadingFill(shading, themeColors),
            (string?)shading.Attribute(WordprocessingNamespace + "val"),
            (string?)shading.Attribute(WordprocessingNamespace + "color"));
    }

    private static DocxTableRowStyle ReadTableRowStyle(XElement? rowProperties)
    {
        return new(ReadFlag("cantSplit"), ReadFlag("tblHeader"));

        DocxTableRowFlag? ReadFlag(string name)
        {
            XElement? flag = rowProperties?.Element(WordprocessingNamespace + name);
            return flag is null ? null : new(ReadOnOff(flag) == true, (string?)flag.Attribute(WordprocessingNamespace + "val"));
        }
    }

    private static DocxTableRowStyle ResolveTableRowStyle(DocxTableStyle tableStyle, DocxTableLook tableLook,
        XElement? rowProperties, int rowIndex, int rowCount, bool leadingRowEmphasis)
    {
        DocxTableRowStyle direct = ReadTableRowStyle(rowProperties);
        DocxTableRowStyle resolved = tableStyle.Row;
        if (tableStyle.ConditionalRegions.Count == 0)
        {
            return resolved.Merge(direct);
        }

        // Whole-row settings use horizontal bands and row edges. A column
        // or corner style has no independent row to admit at a page break.
        var (firstRow, lastRow, band) = GetTableRowStylePosition(tableLook, tableStyle.Table.RowBandSize,
            rowIndex, rowCount, tableStyle.ConditionalRegions.ContainsKey("firstRow"),
            tableStyle.ConditionalRegions.ContainsKey("lastRow"), leadingRowEmphasis);
        var format = ReadTableConditionalFormat(rowProperties);
        if (format is { IsDefined: true })
        {
            firstRow = format.FirstRow == true;
            lastRow = format.LastRow == true;
            band = format.EvenHorizontalBand == true ? "band2Horz" :
                format.OddHorizontalBand == true ? "band1Horz" : null;
        }

        // A leading edge wins ties, matching the cell style cascade.
        if (band is not null && tableStyle.Table.RowBandSize is > 0)
            resolved = resolved.Merge(tableStyle.ConditionalRegions.GetValueOrDefault(band).Row);
        if (lastRow) resolved = resolved.Merge(tableStyle.ConditionalRegions.GetValueOrDefault("lastRow").Row);
        if (firstRow) resolved = resolved.Merge(tableStyle.ConditionalRegions.GetValueOrDefault("firstRow").Row);
        return resolved.Merge(direct);
    }

    private static DocxTableCellStyle ResolveTableCellStyle(
        DocxTableStyle tableStyle,
        DocxTableLook tableLook,
        DocxTableCellConditionalFormat? conditionalFormat,
        int rowIndex,
        int cellIndex,
        int rowCount,
        int cellCount,
        bool leadingRowEmphasis,
        out string? conditionalVerticalAlignment,
        out DocxTableCellMargins conditionalMargins,
        out DocxTableRowFlag? conditionalNoWrap)
    {
        DocxTableCellStyle resolved = tableStyle.Cell;
        conditionalVerticalAlignment = null;
        conditionalMargins = DocxTableCellMargins.Empty;
        conditionalNoWrap = null;
        IEnumerable<string> regions = conditionalFormat?.IsDefined == true
            ? EnumerateTableStyleRegions(conditionalFormat)
            : EnumerateTableStyleRegions(tableLook, tableStyle.Table.RowBandSize, tableStyle.Table.ColumnBandSize, rowIndex, cellIndex, rowCount, cellCount, tableStyle.ConditionalRegions.ContainsKey("firstRow"), tableStyle.ConditionalRegions.ContainsKey("firstCol"), tableStyle.ConditionalRegions.ContainsKey("lastRow"), tableStyle.ConditionalRegions.ContainsKey("lastCol"), leadingRowEmphasis);
        foreach (string region in regions)
        {
            // Word activates bands only with a resolved positive size. Cell
            // membership alone does not supply one; edge regions remain active.
            if ((region is "band1Horz" or "band2Horz") && tableStyle.Table.RowBandSize is not > 0 ||
                (region is "band1Vert" or "band2Vert") && tableStyle.Table.ColumnBandSize is not > 0)
            {
                continue;
            }
            if (tableStyle.ConditionalRegions.TryGetValue(region, out DocxTableConditionalStyle style))
            {
                resolved = resolved.Merge(style.Cell);
                conditionalVerticalAlignment = style.Cell.VerticalAlignmentValue ?? conditionalVerticalAlignment;
                if (style.Cell.Margins != DocxTableCellMargins.Empty)
                    conditionalMargins = style.Cell.Margins.Merge(conditionalMargins);
                if (style.Cell.NoWrap is { } noWrap)
                    conditionalNoWrap = new(noWrap, style.Cell.NoWrapValue);
            }
        }

        return resolved;
    }

    private static IEnumerable<string> EnumerateTableStyleRegions(DocxTableCellConditionalFormat format) =>
        EnumerateTableStyleRegions(
            oddHorizontalBand: format.OddHorizontalBand == true,
            evenHorizontalBand: format.EvenHorizontalBand == true,
            oddVerticalBand: format.OddVerticalBand == true,
            evenVerticalBand: format.EvenVerticalBand == true,
            firstColumn: format.FirstColumn == true,
            lastColumn: format.LastColumn == true,
            firstRow: format.FirstRow == true,
            lastRow: format.LastRow == true,
            firstRowFirstColumn: format.FirstRowFirstColumn == true,
            firstRowLastColumn: format.FirstRowLastColumn == true,
            lastRowFirstColumn: format.LastRowFirstColumn == true,
            lastRowLastColumn: format.LastRowLastColumn == true);

    private static IEnumerable<string> EnumerateTableStyleRegions(
        DocxTableLook tableLook,
        int? rowBandSize,
        int? columnBandSize,
        int rowIndex,
        int cellIndex,
        int rowCount,
        int cellCount,
        bool hasFirstRowRegion,
        bool hasFirstColRegion,
        bool hasLastRowRegion,
        bool hasLastColRegion,
        bool leadingRowEmphasis)
    {
        var (firstRow, lastRow, horizontalBandRegion) = GetTableRowStylePosition(tableLook, rowBandSize,
            rowIndex, rowCount, hasFirstRowRegion, hasLastRowRegion, leadingRowEmphasis);
        // Absent tblLook enables first-column emphasis in Word (band probe 2026-09-06: no-look col0 takes firstCol, matching firstRow).
        bool firstColumn = tableLook.FirstColumn != false;
        bool lastColumn = tableLook.LastColumn == true;
        // Absent tblLook disables vertical banding in Word (band probe 2026-09-06: no-look vert-only style paints no fills), matching unchecked Banded Columns; horizontal banding stays on by default.
        bool verticalBand = tableLook.NoVerticalBand == false;

        // Banding skips an emphasized header row/column only along its own axis when the style defines the matching edge region (band probes 2026-09-06: probe4B header row unshaded, probe5B/probe6/probe10 headers take the edge region, probe11 header row still takes cross-axis bands); otherwise bands start at row0/col0 (probes 7/8T1). Edge regions yield after bands so they win same-property ties.
        bool excludeLeadingColumn = firstColumn && hasFirstColRegion;
        bool edgeCol = excludeLeadingColumn && cellIndex == 0;
        bool edgeLastCol = lastColumn && cellIndex == cellCount - 1 && hasLastColRegion;

        string? verticalBandRegion = ResolveBandRegion(cellIndex, columnBandSize ?? 1, "band1Vert", "band2Vert", excludeLeading: excludeLeadingColumn);
        return EnumerateTableStyleRegions(
            oddHorizontalBand: horizontalBandRegion == "band1Horz",
            evenHorizontalBand: horizontalBandRegion == "band2Horz",
            oddVerticalBand: verticalBand && !edgeCol && !edgeLastCol && verticalBandRegion == "band1Vert",
            evenVerticalBand: verticalBand && !edgeCol && !edgeLastCol && verticalBandRegion == "band2Vert",
            firstColumn: firstColumn && cellIndex == 0,
            lastColumn: lastColumn && cellIndex == cellCount - 1,
            firstRow: firstRow,
            lastRow: lastRow,
            firstRowFirstColumn: firstRow && firstColumn && cellIndex == 0,
            firstRowLastColumn: firstRow && lastColumn && cellIndex == cellCount - 1,
            lastRowFirstColumn: lastRow && firstColumn && cellIndex == 0,
            lastRowLastColumn: lastRow && lastColumn && cellIndex == cellCount - 1);
    }

    private static (bool First, bool Last, string? Band) GetTableRowStylePosition(DocxTableLook tableLook,
        int? rowBandSize, int rowIndex, int rowCount, bool hasFirstRowRegion, bool hasLastRowRegion, bool leadingRowEmphasis)
    {
        bool firstRow = tableLook.FirstRow != false && rowIndex == 0;
        bool lastRow = tableLook.LastRow == true && rowIndex == rowCount - 1;
        bool excludeLeading = leadingRowEmphasis && hasFirstRowRegion;
        string? band = tableLook.NoHorizontalBand == true || (lastRow && hasLastRowRegion)
            ? null
            : ResolveBandRegion(rowIndex, rowBandSize ?? 1, "band1Horz", "band2Horz", excludeLeading);
        return (firstRow, lastRow, band);
    }

    private static IEnumerable<string> EnumerateTableStyleRegions(
        bool oddHorizontalBand, bool evenHorizontalBand,
        bool oddVerticalBand, bool evenVerticalBand,
        bool firstColumn, bool lastColumn, bool firstRow, bool lastRow,
        bool firstRowFirstColumn, bool firstRowLastColumn,
        bool lastRowFirstColumn, bool lastRowLastColumn)
    {
        // One cascade for explicit cnfStyle and positional membership. Word's
        // independent controls (with/without compat15) agree with MS-OI29500
        // 2.1.251: row bands, column bands, columns, rows, then corners.
        // When a cell belongs to both ends of an axis, the leading edge wins.
        // Trailing declarations still supply properties absent from that edge.
        if (oddHorizontalBand) yield return "band1Horz";
        if (evenHorizontalBand) yield return "band2Horz";
        if (oddVerticalBand) yield return "band1Vert";
        if (evenVerticalBand) yield return "band2Vert";
        if (lastColumn) yield return "lastCol";
        if (firstColumn) yield return "firstCol";
        if (lastRow) yield return "lastRow";
        if (firstRow) yield return "firstRow";
        if (lastRowLastColumn) yield return "seCell";
        if (lastRowFirstColumn) yield return "swCell";
        if (firstRowLastColumn) yield return "neCell";
        if (firstRowFirstColumn) yield return "nwCell";
    }

    private static string? ResolveBandRegion(int index, int bandSize, string firstBand, string secondBand, bool excludeLeading)
    {
        // Word bands the leading row/column unless header emphasis meets a matching edge region (band probes 2026-09-06: edgeless probes 7/8T1 band row0/col0, otherwise band1 restarts after the header).
        int startIndex = excludeLeading ? 1 : 0;
        if (index < startIndex)
        {
            return null;
        }

        int effectiveBandSize = Math.Max(1, bandSize);
        int bandIndex = (index - startIndex) / effectiveBandSize;
        return bandIndex % 2 == 0 ? firstBand : secondBand;
    }
}
