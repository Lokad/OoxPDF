using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Docx;

internal static partial class DocxMathLayout
{
    // Discovery and measurement share the existing structured argument kinds.
    // Each child's source-role checks retain the bounded deeper fallback.
    private static bool HasStructuredBoxArgument(DocxEquation equation, CancellationToken token,
        bool allowLiteralDelimiters = false, bool allowEquationArray = false)
    {
        token.ThrowIfCancellationRequested();
        return GetFraction(equation) is not null || GetScripts(equation) is not null || GetMatrix(equation, token) is not null ||
            allowEquationArray && GetEquationArray(equation) is not null ||
            HasMixedBoxArgument(equation, token, allowLiteralDelimiters: allowLiteralDelimiters);
    }

    private static bool HasMixedBoxArgument(DocxEquation equation, CancellationToken token, bool allowMatrix = true,
        bool allowLiteralDelimiters = false)
    {
        // Reuse the ordered row composer for literal neighbors and the existing
        // bounded boxes. A qualified argument can include a delimiter with
        // literal operands while deeper nested containers keep their fallback.
        if (!equation.Content.Children.Any(node => node is not DocxMathRun)) return false;
        return GetStructuredRow(equation, token) is { } row && row.Parts.All(part =>
            part.Structure is DocxMathFraction or DocxMathScripts || allowMatrix && part.Structure is DocxMathMatrix ||
            allowLiteralDelimiters && part.Structure is DocxMathDelimiter delimiter &&
            delimiter.Arguments.All(argument => DocxMathRowLayout.TryGetRenderCodePoints(argument, token, out _, out _)));
    }

    private static bool TryMeasureBoxArgument(DocxEquation equation, Func<DocxMathRun, PdfFontResource?> resolveFont,
        OpenTypeFont metricFont, double spacingSize, CancellationToken token, out DocxMathBox? child, out string? fallback,
        DocxMathRowLayout.Neighbors neighbors = default, Func<IDocxMathControl, PdfFontResource?>? resolveControlFont = null,
        Func<IDocxMathControl, OpenTypeFont?>? resolveControlMetrics = null,
        IMemoryReservation? assemblyStorage = null, bool allowLiteralDelimiters = false, bool allowEquationArray = false) =>
        HasStructuredBoxArgument(equation, token, allowLiteralDelimiters, allowEquationArray)
            ? TryMeasure(equation, resolveFont, token, out child, out fallback, metricFont, resolveControlFont, resolveControlMetrics, rowControlSize: spacingSize, assemblyStorage: assemblyStorage)
            : TryMeasureLiteralArgument(equation.Content, resolveFont, metricFont, spacingSize, 0, token,
                out child, out fallback, out _, exportFontSize: true, operatorSpacingFontSize: spacingSize, neighbors: neighbors);
}
