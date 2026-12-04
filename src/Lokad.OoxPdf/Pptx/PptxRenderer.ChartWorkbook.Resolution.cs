using System.Globalization;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Pptx;

internal sealed partial class PptxRenderer
{
    internal sealed partial class ChartWorkbookData
    {
        internal const long MaxChartRangeCells = 100_000;

        internal const int MaxChartRangeAreas = 256;

        internal string? ReadLocalSingleCellText(string reference)
        {
            cancellationToken.ThrowIfCancellationRequested();
            // Explicit chart text uses a single cell in this workbook. The general
            // range resolver also accepts workbook qualifiers and unions.
            int separator = reference.LastIndexOf('!');
            if (separator <= 0 ||
                reference.AsSpan().IndexOfAny('[', ']') >= 0 ||
                !TryParseCellReference(reference[(separator + 1)..], out int column, out int row,
                    MaxSpreadsheetColumn, MaxSpreadsheetRow, 3))
            {
                return null;
            }

            string qualifier = reference[..separator].Trim();
            if (qualifier.Length == 0)
            {
                return null;
            }

            string sheet = NormalizeSheetName(qualifier);
            bool localSheet = qualifier[0] == '\''
                ? qualifier.Equals("'" + sheet.Replace("'", "''", StringComparison.Ordinal) + "'", StringComparison.Ordinal)
                : qualifier.AsSpan().IndexOfAny("'!,:") < 0;
            return localSheet && sheets.TryGetValue(sheet, out ChartWorksheetData? worksheet) &&
                worksheet.Cells.TryGetValue(ToCellReference(column, row), out ChartWorkbookCell cell) &&
                cell.HasValue && !string.IsNullOrWhiteSpace(cell.Text)
                ? cell.Text
                : null;
        }

        internal long EstimateRangeConstruction(PptxSceneChart chart, CancellationToken token)
        {
            long cells = 0;
            foreach (var plot in chart.Plots)
            {
                token.ThrowIfCancellationRequested();
                if (!IsSupportedNativeChartPlot(plot.PlotKind) || !plot.Series.Any(HasRenderableCachedValues)) continue;
                foreach (var series in plot.Series)
                {
                    var formulas = series.Formulas;
                    if (string.IsNullOrWhiteSpace(series.Name))
                    {
                        Count(formulas.Name);
                    }
                    Count(formulas.Values); Count(formulas.Categories);
                    Count(formulas.XValues); Count(formulas.YValues); Count(formulas.BubbleSizes);
                }
            }
            // Coarse capacity for range records, list/array replacement overlap,
            // strings and number/text provenance projections. Repeated source
            // roles may retain separate projections even when rangeMemo shares
            // a result. This is a frame shape estimate, not cumulative work.
            return checked(2048L * cells);

            void Count(string? formula)
            {
                token.ThrowIfCancellationRequested();
                if (string.IsNullOrWhiteSpace(formula)) return;
                string[] areas = SplitRangeAreas(ResolveRangeFormula(formula));
                long count = 0;
                foreach (string area in areas.Take(MaxChartRangeAreas))
                {
                    token.ThrowIfCancellationRequested();
                    if (!TryParseRange(area, out string sheet, out int x1, out int y1, out int x2, out int y2) || !sheets.ContainsKey(sheet)) continue;
                    count = Math.Min(MaxChartRangeCells, count + (Math.Abs((long)x2 - x1) + 1L) * (Math.Abs((long)y2 - y1) + 1L));
                }
                // Existing readers still reject excessive cells/unions/areas.
                // Admission bounds its estimate without duplicating validation.
                cells = checked(cells + count);
            }
        }


        private void AddRangeAreaCells(
            List<ChartWorkbookRangeCell> values,
            string formula,
            ref int index,
            CancellationToken cancellationToken)
        {
            if (!TryParseRange(formula, out string? sheetName, out int firstColumn, out int firstRow, out int lastColumn, out int lastRow) ||
                !sheets.TryGetValue(sheetName, out ChartWorksheetData? worksheet))
            {
                return;
            }

            int minColumn = Math.Min(firstColumn, lastColumn);
            int maxColumn = Math.Max(firstColumn, lastColumn);
            int minRow = Math.Min(firstRow, lastRow);
            int maxRow = Math.Max(firstRow, lastRow);
            int rangeRowCount = maxRow - minRow + 1;
            int rangeColumnCount = maxColumn - minColumn + 1;
            long areaCells = (long)rangeRowCount * rangeColumnCount;

            if (areaCells > MaxChartRangeCells)
            {
                throw new OoxPdfLimitExceededException("Chart data range exceeds the maximum supported cell count.");
            }

            // the per-area limit is not sufficient; repeated or overlapping
            // areas share one union list. Charge the cumulative total before appending.
            long cumulative = values.Count + areaCells;

            if (cumulative > MaxChartRangeCells)
            {
                throw new OoxPdfLimitExceededException("Chart data range union exceeds the maximum supported cell count.");
            }

            values.EnsureCapacity(values.Count + (int)areaCells);
            for (int row = minRow; row <= maxRow; row++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                for (int column = minColumn; column <= maxColumn; column++)
                {
                    string reference = ToCellReference(column, row);
                    bool hasCell = worksheet.Cells.TryGetValue(reference, out ChartWorkbookCell cell);
                    ChartWorkbookCellFormat format = hasCell ? styles.ResolveCellFormat(cell.StyleIndex) : default;
                    values.Add(new ChartWorkbookRangeCell(
                        index,
                        hasCell ? cell.Text : string.Empty,
                        hasCell && cell.HasValue,
                        format.NumberFormatCode,
                        format.ApplyNumberFormat,
                        worksheet.HiddenRows.Contains(row),
                        worksheet.IsColumnHidden(column)));
                    index++;
                }
            }
        }

        private string ResolveRangeFormula(string? formula)
        {
            string resolvedFormula = formula?.Trim() ?? string.Empty;
            if (!resolvedFormula.Contains('!', StringComparison.Ordinal) &&
                definedNames.TryGetValue(resolvedFormula, out string? definedFormula))
            {
                resolvedFormula = definedFormula;
            }
            else if (TryResolveQualifiedLocalDefinedName(resolvedFormula, out ChartWorkbookLocalName localDefinedName))
            {
                resolvedFormula = localDefinedName.Formula;
            }
            return ResolveStructuredReferenceFormula(resolvedFormula);
        }

        private bool TryResolveQualifiedLocalDefinedName(string sourceFormula, out ChartWorkbookLocalName definedName)
        {
            definedName = default;
            int separator = sourceFormula.LastIndexOf('!');
            if (separator <= 0 || separator == sourceFormula.Length - 1)
            {
                return false;
            }

            string sheetName = NormalizeSheetName(sourceFormula[..separator]);
            string name = sourceFormula[(separator + 1)..].Trim();
            if (sheetName.Length == 0 ||
                name.Length == 0 ||
                name.Contains('$', StringComparison.Ordinal) ||
                name.Contains(':', StringComparison.Ordinal))
            {
                return false;
            }

            foreach (ChartWorkbookLocalName candidate in localNames)
            {
                if (string.Equals(candidate.SheetName, sheetName, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(candidate.Name, name, StringComparison.OrdinalIgnoreCase))
                {
                    definedName = candidate;
                    return true;
                }
            }

            return false;
        }

        private string ResolveStructuredReferenceFormula(string formula)
        {
            if (string.IsNullOrWhiteSpace(formula))
            {
                return formula;
            }

            string trimmed = formula.Trim();
            int open = trimmed.IndexOf('[', StringComparison.Ordinal);
            if (open <= 0 || trimmed[^1] != ']')
            {
                return trimmed;
            }

            string candidateTableName = trimmed[..open];
            if (!tables.TryGetValue(candidateTableName, out ChartWorkbookTable table))
            {
                return trimmed;
            }

            string body = trimmed[(open + 1)..^1];
            if (ParseStructuredReferenceBody(body) is not { } reference)
            {
                return trimmed;
            }

            string firstColumnName = reference.FirstColumnName;
            string lastColumnName = reference.LastColumnName;
            bool wholeTable = reference.WholeTable;
            bool onlyHeader = reference.OnlyHeader;
            bool onlyTotals = reference.OnlyTotals;
            bool includeHeader = reference.IncludeHeader;

            int firstColumn = table.FirstColumn;
            int lastColumn = table.LastColumn;
            if (!wholeTable)
            {
                if (string.IsNullOrWhiteSpace(firstColumnName))
                {
                    return trimmed;
                }

                lastColumnName = string.IsNullOrWhiteSpace(lastColumnName) ? firstColumnName : lastColumnName;
                int firstColumnOffset = -1;
                int lastColumnOffset = -1;
                for (int i = 0; i < table.ColumnNames.Count; i++)
                {
                    if (string.Equals(table.ColumnNames[i], firstColumnName, StringComparison.OrdinalIgnoreCase))
                    {
                        firstColumnOffset = i;
                    }

                    if (string.Equals(table.ColumnNames[i], lastColumnName, StringComparison.OrdinalIgnoreCase))
                    {
                        lastColumnOffset = i;
                    }
                }

                if (firstColumnOffset < 0 || lastColumnOffset < 0)
                {
                    return trimmed;
                }

                int minColumnOffset = Math.Min(firstColumnOffset, lastColumnOffset);
                int maxColumnOffset = Math.Max(firstColumnOffset, lastColumnOffset);
                firstColumn = table.FirstColumn + minColumnOffset;
                lastColumn = table.FirstColumn + maxColumnOffset;
            }

            int headerRowCount = Math.Max(0, table.HeaderRowCount);
            int totalsRowCount = Math.Max(0, table.TotalsRowCount);
            int firstRow = onlyHeader
                ? table.FirstRow
                : onlyTotals
                    ? table.LastRow - totalsRowCount + 1
                    : includeHeader
                        ? table.FirstRow
                        : table.FirstRow + headerRowCount;
            int lastRow = onlyHeader
                ? table.FirstRow + headerRowCount - 1
                : onlyTotals
                    ? table.LastRow
                    : includeHeader
                        ? table.LastRow
                        : table.LastRow - totalsRowCount;
            if (firstRow > lastRow)
            {
                return trimmed;
            }

            return FormattableString.Invariant($"{QuoteSheetName(table.SheetName)}!{ToCellReference(firstColumn, firstRow)}:{ToCellReference(lastColumn, lastRow)}");
        }

        private static ChartWorkbookStructuredReferenceBody? ParseStructuredReferenceBody(string body)
        {
            string firstColumnName = string.Empty;
            string lastColumnName = string.Empty;
            bool includeHeader = false;
            bool onlyHeader = false;
            bool onlyTotals = false;
            bool wholeTable = false;

            bool ApplyStructuredReferenceItem(string segment)
            {
                if (string.Equals(segment, "#All", StringComparison.OrdinalIgnoreCase))
                {
                    includeHeader = true;
                    wholeTable = true;
                    return true;
                }

                if (string.Equals(segment, "#Headers", StringComparison.OrdinalIgnoreCase))
                {
                    includeHeader = true;
                    onlyHeader = true;
                    wholeTable = true;
                    return true;
                }

                if (string.Equals(segment, "#Data", StringComparison.OrdinalIgnoreCase))
                {
                    wholeTable = true;
                    return true;
                }

                if (string.Equals(segment, "#Totals", StringComparison.OrdinalIgnoreCase))
                {
                    onlyTotals = true;
                    wholeTable = true;
                    return true;
                }

                return false;
            }

            string trimmed = body.Trim();
            if (trimmed.Length == 0)
            {
                return null;
            }

            if (trimmed[0] != '[')
            {
                string segment = UnescapeStructuredReferenceText(trimmed);
                if (!ApplyStructuredReferenceItem(segment))
                {
                    firstColumnName = segment;
                    lastColumnName = segment;
                }

                return new ChartWorkbookStructuredReferenceBody(
                    firstColumnName,
                    lastColumnName,
                    includeHeader,
                    onlyHeader,
                    onlyTotals,
                    wholeTable);
            }

            foreach (string segment in ParseStructuredReferenceSegments(trimmed))
            {
                if (ApplyStructuredReferenceItem(segment))
                {
                    continue;
                }

                if (string.IsNullOrWhiteSpace(firstColumnName))
                {
                    firstColumnName = segment;
                }

                lastColumnName = segment;
                wholeTable = false;
            }

            if (!wholeTable && string.IsNullOrWhiteSpace(firstColumnName))
            {
                return null;
            }

            return new ChartWorkbookStructuredReferenceBody(
                firstColumnName,
                lastColumnName,
                includeHeader,
                onlyHeader,
                onlyTotals,
                wholeTable);
        }

        private static string[] ParseStructuredReferenceSegments(string body)
        {
            var segments = new List<string>();
            int index = 0;
            while (index < body.Length)
            {
                while (index < body.Length && (char.IsWhiteSpace(body[index]) || body[index] == ',' || body[index] == ':'))
                {
                    index++;
                }

                if (index >= body.Length)
                {
                    break;
                }

                if (body[index] != '[')
                {
                    int nextComma = body.IndexOf(',', index);
                    string segment = nextComma < 0 ? body[index..] : body[index..nextComma];
                    segments.Add(UnescapeStructuredReferenceText(segment.Trim()));
                    index = nextComma < 0 ? body.Length : nextComma + 1;
                    continue;
                }

                index++;
                var segmentBuilder = new StringBuilder();
                while (index < body.Length)
                {
                    char current = body[index];
                    if (current == '\'' && index + 1 < body.Length)
                    {
                        segmentBuilder.Append(body[index + 1]);
                        index += 2;
                        continue;
                    }

                    if (current == ']')
                    {
                        index++;
                        break;
                    }

                    segmentBuilder.Append(current);
                    index++;
                }

                segments.Add(segmentBuilder.ToString().Trim());
            }

            return segments.ToArray();
        }

        private static string UnescapeStructuredReferenceText(string text)
        {
            var builder = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] == '\'' && i + 1 < text.Length)
                {
                    builder.Append(text[i + 1]);
                    i++;
                }
                else
                {
                    builder.Append(text[i]);
                }
            }

            return builder.ToString().Trim();
        }

        private static string QuoteSheetName(string sheetName)
        {
            return sheetName.Any(character => !char.IsAsciiLetterOrDigit(character) && character != '_')
                ? "'" + sheetName.Replace("'", "''", StringComparison.Ordinal) + "'"
                : sheetName;
        }

        private static bool TryParseRange(string? formula, out string sheetName, out int firstColumn, out int firstRow, out int lastColumn, out int lastRow)
        {
            sheetName = string.Empty;
            firstColumn = 0;
            firstRow = 0;
            lastColumn = 0;
            lastRow = 0;
            if (string.IsNullOrWhiteSpace(formula))
            {
                return false;
            }

            string trimmed = formula.Trim();
            int separator = trimmed.LastIndexOf('!');
            if (separator <= 0 || separator == trimmed.Length - 1)
            {
                return false;
            }

            sheetName = NormalizeSheetName(trimmed[..separator]);
            return TryParseRangeEndpoints(trimmed[(separator + 1)..], out firstColumn, out firstRow, out lastColumn, out lastRow);
        }

        private static string[] SplitRangeAreas(string formula)
        {
            if (string.IsNullOrWhiteSpace(formula))
            {
                return [];
            }

            var areas = new List<string>();
            int areaStart = 0;
            bool inQuotedSheetName = false;
            for (int index = 0; index < formula.Length; index++)
            {
                char current = formula[index];
                if (current == '\'')
                {
                    if (inQuotedSheetName && index + 1 < formula.Length && formula[index + 1] == '\'')
                    {
                        index++;
                        continue;
                    }

                    inQuotedSheetName = !inQuotedSheetName;
                    continue;
                }

                if (current == ',' && !inQuotedSheetName)
                {
                    string area = formula[areaStart..index].Trim();
                    if (area.Length > 0)
                    {
                        areas.Add(area);
                    }

                    areaStart = index + 1;
                }
            }

            string lastArea = formula[areaStart..].Trim();
            if (lastArea.Length > 0)
            {
                areas.Add(lastArea);
            }

            string currentSheetPrefix = string.Empty;
            for (int index = 0; index < areas.Count; index++)
            {
                int separator = areas[index].LastIndexOf('!');
                if (separator > 0)
                {
                    currentSheetPrefix = areas[index][..(separator + 1)];
                }
                else if (currentSheetPrefix.Length > 0)
                {
                    areas[index] = currentSheetPrefix + areas[index];
                }
            }

            return areas.ToArray();
        }

        private static string NormalizeSheetName(string sheetName)
        {
            sheetName = sheetName.Trim();
            if (sheetName.Length >= 2 && sheetName[0] == '\'' && sheetName[^1] == '\'')
            {
                sheetName = sheetName[1..^1].Replace("''", "'", StringComparison.Ordinal);
            }

            int workbookEnd = sheetName.LastIndexOf(']');
            if (workbookEnd >= 0 && workbookEnd < sheetName.Length - 1)
            {
                sheetName = sheetName[(workbookEnd + 1)..];
            }

            return sheetName;
        }

        private static string ToCellReference(int column, int row)
        {
            Span<char> buffer = stackalloc char[16];
            int position = buffer.Length;
            int value = column;
            while (value > 0)
            {
                value--;
                buffer[--position] = (char)('A' + (value % 26));
                value /= 26;
            }

            return string.Concat(new string(buffer[position..]), row.ToString(CultureInfo.InvariantCulture));
        }
    }
}
