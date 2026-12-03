using System.Globalization;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Docx;

[Flags]
internal enum DocxCounterDependencies { None = 0, PageNumber = 1, PageCount = 2 }

internal enum DocxCounterFormat { Decimal, RomanUpper, RomanLower, AlphabeticUpper, AlphabeticLower, NumberInDash }

// PAGE uses the section's numbering. Layout geometry and navigation use the
// one-based physical ordinal, even when the two values differ.
internal readonly record struct DocxPageNumber(int Physical, long Offset = 0, DocxCounterFormat Format = DocxCounterFormat.Decimal)
{
    public long Displayed => (long)Physical + Offset;
    public static implicit operator DocxPageNumber(int physical) => new(physical);
}

internal static class DocxFieldText
{
    // Keep repeated-letter folios compact even when a section starts at a large number.
    private const int MaxAlphabeticFolio = 26 * 32;

    public static DocxCounterDependencies Dependencies(DocxFieldKind? kind) => kind switch
    {
        DocxFieldKind.Page => DocxCounterDependencies.PageNumber,
        DocxFieldKind.NumPages => DocxCounterDependencies.PageCount,
        _ => DocxCounterDependencies.None
    };

    public static bool HasInputs(DocxCounterDependencies dependencies, DocxPageNumber? pageNumber, int? pageCount) =>
        ((dependencies & DocxCounterDependencies.PageNumber) == 0 || pageNumber is not null) &&
        ((dependencies & DocxCounterDependencies.PageCount) == 0 || pageCount is not null);

    // Source ownership follows content through cells and inline boxes. Layout
    // caches and finalized-count retries consume the same dependency contract.
    public static DocxCounterDependencies GetDependencies(IReadOnlyList<DocxBodyElement> elements, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        var dependencies = DocxCounterDependencies.None;
        foreach (var element in elements)
        {
            token.ThrowIfCancellationRequested();
            if (element is DocxParagraphElement paragraph)
            {
                foreach (var run in paragraph.Paragraph.Runs)
                {
                    token.ThrowIfCancellationRequested();
                    dependencies |= Dependencies(run.FieldKind);
                }
                foreach (var box in paragraph.Paragraph.InlineTextBoxes)
                    dependencies |= GetDependencies(box.BodyElements, token);
            }
            else if (element is DocxTableElement table)
                foreach (var row in table.Table.Rows)
                {
                    token.ThrowIfCancellationRequested();
                    foreach (var cell in row.Cells)
                        dependencies |= GetDependencies(DocxTableCellContent.GetBodyElements(cell), token);
                }
        }
        return dependencies;
    }

    public static string? Placeholder(DocxFieldKind kind) => kind switch
    {
        DocxFieldKind.Page => "{PAGE}",
        DocxFieldKind.NumPages => "{NUMPAGES}",
        _ => null
    };

    private static long? Value(DocxFieldKind? kind, DocxPageNumber? pageNumber, int? pageCount) => kind switch
    {
        DocxFieldKind.Page => pageNumber?.Displayed,
        DocxFieldKind.NumPages => pageCount,
        _ => null
    };

    public static bool CanResolve(DocxFieldKind kind, DocxPageNumber? pageNumber, int? pageCount) =>
        Value(kind, pageNumber, pageCount) is not null;

    public static bool TryResolve(DocxTextRun run, string text, DocxPageNumber? pageNumber, int? pageCount, out string resolved)
    {
        resolved = text;
        if (run.FieldKind is not { } kind || Value(kind, pageNumber, pageCount) is not { } value ||
            Placeholder(kind) is not { } placeholder) return false;
        var format = run.CounterFormat ?? (kind == DocxFieldKind.Page ? pageNumber?.Format : null) ?? DocxCounterFormat.Decimal;
        resolved = text.Replace(placeholder, FormatValue(value, format), StringComparison.Ordinal);
        return true;
    }

    public static string Resolve(DocxTextRun run, string text, DocxPageNumber? pageNumber, int? pageCount) =>
        TryResolve(run, text, pageNumber, pageCount, out string resolved) ? resolved : text;

    private static string FormatValue(long value, DocxCounterFormat format) => (value, format) switch
    {
        (>= 1 and <= 3999, DocxCounterFormat.RomanUpper) => OoxNumbering.ToRomanUpper((int)value),
        (>= 1 and <= 3999, DocxCounterFormat.RomanLower) => OoxNumbering.ToRomanUpper((int)value).ToLowerInvariant(),
        (>= 1 and <= MaxAlphabeticFolio, DocxCounterFormat.AlphabeticUpper) => OoxNumbering.ToRepeatedAlphabetic((int)value, upper: true),
        (>= 1 and <= MaxAlphabeticFolio, DocxCounterFormat.AlphabeticLower) => OoxNumbering.ToRepeatedAlphabetic((int)value, upper: false),
        (_, DocxCounterFormat.NumberInDash) => string.Create(CultureInfo.InvariantCulture, $"- {value} -"),
        _ => value.ToString(CultureInfo.InvariantCulture)
    };

    public static string FontCoverageText(DocxTextRun run, string sectionNumberGlyphs)
    {
        string additionalGlyphs = run.CounterFormat is { } format ? FormatGlyphs(format) :
            run.FieldKind == DocxFieldKind.Page ? sectionNumberGlyphs : string.Empty;
        return run.Text + additionalGlyphs;
    }

    internal static string FormatGlyphs(DocxCounterFormat format) => format switch
    {
        DocxCounterFormat.RomanUpper => "CDILMVX",
        DocxCounterFormat.RomanLower => "cdilmvx",
        DocxCounterFormat.AlphabeticUpper => "ABCDEFGHIJKLMNOPQRSTUVWXYZ",
        DocxCounterFormat.AlphabeticLower => "abcdefghijklmnopqrstuvwxyz",
        DocxCounterFormat.NumberInDash => "-",
        _ => string.Empty
    };
}
