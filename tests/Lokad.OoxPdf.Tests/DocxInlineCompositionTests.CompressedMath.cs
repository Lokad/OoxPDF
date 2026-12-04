using System.Globalization;
using System.Numerics;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxCompressedDisplayMathRetainsSourceGlyphsAcrossPresets()
    {
        foreach (string kind in new[] { "literal", "fraction" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = PictureRunBoundaryRenderer(mode, mathFont: true);
            var normal = renderer.RenderPagesAsync(ReadCompressedDisplayMath(kind, mode, 240), null, default)
                .ToBlockingEnumerable().ToArray();
            string expected = ZeroAreaMathText(normal);
            TestAssert.Equal(kind == "literal" ? 5 : 4, expected.Normalize(NormalizationForm.FormKC).Length);
            foreach (int line in new[] { 120, 180 })
            {
                var source = ReadCompressedDisplayMath(kind, mode, line);
                var diagnostics = new List<OoxPdfDiagnostic>();
                var pages = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                TestAssert.Equal(expected, ZeroAreaMathText(pages));
                TestAssert.Equal(1, pages.Length);
                TestAssert.True(diagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION") &&
                    diagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION"),
                    "Positive compressed spacing retains mathematical meaning with its approximation warning.");
                TestAssert.Contains("Following prose.", string.Concat(pages.SelectMany(page =>
                    DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true, honorActualText: false)).Select(show => show.Text)));
                using var canceled = new CancellationTokenSource(); canceled.Cancel();
                TestAssert.Throws<OperationCanceledException>(() => renderer.RenderPagesAsync(source, null,
                    canceled.Token).ToBlockingEnumerable().ToArray());
            }
        }
    }

    public static void DocxCompressedAutomaticCellMathReportsOccupiedInkClipping()
    {
        const string literal = "α+β=γ";
        const string warningId = "DOCX_CLIPPED_BODY_TABLE_ROW";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = PictureRunBoundaryRenderer(mode, mathFont: true);
            foreach (int spacing in new[] { 120, 240 })
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = ReadMutation("CompositionProbes/inline-math-navigation-cell", mode, false, false, (xml, w, m) =>
                {
                    var paragraph = xml.Descendants(w + "tc").Single(cell => cell.Descendants(m + "oMath").Count() == 2)
                        .Elements(w + "p").Single(p => p.Descendants(m + "oMath").Count() == 2);
                    var spacingProperties = new XElement(w + "pPr", new XElement(w + "spacing",
                        new XAttribute(w + "line", spacing), new XAttribute(w + "lineRule", "auto")));
                    var mathRuns = literal.Select(character => new XElement(m + "r",
                        new XElement(w + "rPr", new XElement(w + "rFonts",
                            new XAttribute(w + "ascii", "Cambria Math"), new XAttribute(w + "hAnsi", "Cambria Math"))),
                        new XElement(m + "t", character.ToString())));
                    paragraph.ReplaceWith(new XElement(w + "p", spacingProperties,
                        new XElement(m + "oMathPara", new XElement(m + "oMath", mathRuns))));
                });
                var page = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().Single();
                TestAssert.Contains(literal, ZeroAreaMathText([page]).Normalize(NormalizationForm.FormKC));
                TestAssert.Contains("Observed series", string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true)
                    .Select(show => show.Text)));

                var ink = ReadCompressedCellPlusInk(page);
                bool compressed = spacing == 120;
                TestAssert.True(compressed ? ink.Top > ink.ClipTop + .01d : ink.Top <= ink.ClipTop + .01d,
                    $"The plus sign must distinguish the compressed and normal row clips in {mode} ({spacing}, ink {ink.Top}, clip {ink.ClipTop}).");
                var warnings = diagnostics.Where(diagnostic => diagnostic.Id == warningId).ToArray();
                TestAssert.Equal(compressed ? 1 : 0, warnings.Length);
                if (compressed)
                {
                    TestAssert.Equal(OoxPdfSeverity.Warning, warnings[0].Severity);
                    TestAssert.Equal<int?>(1, warnings[0].PageIndex);
                    TestAssert.Equal("Clipped", warnings[0].Fallback);
                    var withoutDiagnostics = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().Single();
                    TestAssert.Equal(page.Content, withoutDiagnostics.Content);
                }
            }

            var bodyDiagnostics = new List<OoxPdfDiagnostic>();
            renderer.RenderPagesAsync(ReadCompressedDisplayMath("literal", mode, 120), bodyDiagnostics.Add, default)
                .ToBlockingEnumerable().Single();
            TestAssert.True(bodyDiagnostics.All(diagnostic => diagnostic.Id != warningId),
                $"Standalone compressed body math in {mode} has no table cell clip.");
        }
    }

    private static (double Top, double ClipTop) ReadCompressedCellPlusInk(PdfPage page)
    {
        var plus = new List<(double X, double Y, double Top)>();
        bool followsAlpha = false;
        _ = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true, includeTextTransforms: true, honorActualText: false,
            fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal), glyphPaint: glyph =>
            {
                bool target = followsAlpha && glyph.Unicode == '+';
                followsAlpha = char.ConvertFromUtf32(glyph.Unicode).Normalize(NormalizationForm.FormKC) == "α";
                if (!target) return 0d;
                ushort original = glyph.Font.Font.MapCodePoint('+');
                TestAssert.True(glyph.Font.TryGetEncodedCid(original, '+', out ushort encoded) && encoded == glyph.Cid,
                    "The plus sign must use the actual pinned font glyph.");
                TestAssert.True(glyph.Font.Font.TryGetGlyphBounds(original, out var bounds),
                    "The pinned plus sign has measurable ink.");
                var top = Vector2.Transform(new Vector2(0, (float)(bounds.YMax * glyph.Size / glyph.Font.Font.UnitsPerEm)),
                    glyph.Matrix);
                plus.Add((glyph.Matrix.M31, glyph.Matrix.M32, top.Y));
                return 0d;
            }).ToArray();
        var sign = plus.Single();
        // The narrowest rectangle clip containing this baseline belongs to the table cell.
        var clip = Regex.Matches(page.Content, @"(?m)^([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) re W n\r?$")
            .Select(match => (X: Point(match, 1), Y: Point(match, 2), Width: Point(match, 3), Height: Point(match, 4)))
            .Where(rectangle => rectangle.X <= sign.X && sign.X <= rectangle.X + rectangle.Width &&
                rectangle.Y <= sign.Y && sign.Y <= rectangle.Y + rectangle.Height)
            .MinBy(rectangle => rectangle.Width);
        TestAssert.True(clip.Width > 0d && clip.Width < page.Width, "The equation must remain in a clipped cell.");
        return (sign.Top, clip.Y + clip.Height);

        static double Point(Match rectangle, int index) => double.Parse(rectangle.Groups[index].Value, CultureInfo.InvariantCulture);
    }

    internal static DocxDocument ReadCompressedDisplayMath(string kind, OoxPdfDocxMarkupMode mode, int line) =>
        ReadMutation("docx-omml-display-spacing-" + kind + "-first-auto360", mode, false, false, (xml, w, m) =>
        {
            var paragraph = xml.Descendants(w + "p").Single(p => p.Element(m + "oMathPara") is not null);
            paragraph.Element(w + "pPr")!.Element(w + "spacing")!.SetAttributeValue(w + "line", line);
        });
}
