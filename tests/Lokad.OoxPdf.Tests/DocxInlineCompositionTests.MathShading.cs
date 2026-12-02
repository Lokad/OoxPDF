using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxMathNilShadingPreservesFooterFraction()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var (authored, authoredDiagnostics) = Render();
            var (noShading, noShadingDiagnostics) = Render("nil");
            AssertMathContentControlPages([authored], [noShading]);
            TestAssert.True(authoredDiagnostics.SequenceEqual(noShadingDiagnostics) &&
                noShadingDiagnostics.Any(d => d.Id == "DOCX_APPROXIMATED_EQUATION" && d.PartName == "/word/footer1.xml") &&
                noShadingDiagnostics.All(d => d.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "Explicit no-shading preserves the supported footer equation and its diagnostic disposition.");
            TestAssert.Equal(4, PortableRenderingTests.ReadPaintedSourceLabel(noShading, "x+2y", mathOnly: true).Count);

            foreach (string value in new[] { "clear", "unrecognized" })
            {
                var (fallback, diagnostics) = Render(value);
                TestAssert.True(diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION" && d.PartName == "/word/footer1.xml") &&
                    fallback.Fonts.All(font => !font.ResourceName.StartsWith("Eq", StringComparison.Ordinal)),
                    "Active and unknown shading retain the existing footer equation fallback.");
                PortableRenderingTests.ReadPaintedSourceLabels(fallback,
                    ["Following public footer prose.", "Before public math table.", "After public math table."]);
            }

            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(string? value = null)
            {
                var document = ReadMutation("docx-omml-static-footer-fraction", mode, false, false,
                    value is null ? null : (xml, w, math) => xml.Descendants(math + "num").Single().Element(math + "r")!
                        .Element(w + "rPr")!.Add(new XElement(w + "shd", new XAttribute(w + "val", value),
                            new XAttribute(w + "fill", "FFFF00"), new XAttribute(w + "color", "000000"))));
                if (value is not null)
                {
                    var equation = DocxBlockTraversal.EnumerateDirectParagraphs(document.FooterBodyElementsByType["default"])
                        .SelectMany(paragraph => paragraph.Equations).Single();
                    var fraction = (DocxMathFraction)equation.Content.Children.Single();
                    var operand = ((DocxMathRun)fraction.Numerator.Children[0]).Text;
                    TestAssert.Equal(value, operand.ShadingValue);
                    TestAssert.Equal("FFFF00", operand.ShadingFillHex);
                    TestAssert.Equal("000000", operand.ShadingColor);
                }
                var diagnostics = new List<OoxPdfDiagnostic>();
                return (renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single(), diagnostics);
            }
        }
    }
}
