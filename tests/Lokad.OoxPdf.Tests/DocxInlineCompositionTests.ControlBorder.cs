using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxMathInactiveControlBorderPreservesComposedFooterFractions()
    {
        const string part = "word/footer1.xml";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);
        var ordinary = Render(Read(), out var ordinaryDiagnostics);
        var inactive = Render(Read("nil", "24", "5", "7E2544"), out var inactiveDiagnostics);

        TestAssert.True(ordinary.Length >= 2, "The report exercises repeated composed footer content.");
        AssertMathContentControlPages(ordinary, inactive);
        TestAssert.True(ordinaryDiagnostics.SequenceEqual(inactiveDiagnostics),
            "The inactive border preserves the ordinary diagnostic disposition.");
        foreach (var page in inactive)
        {
            string footerMath = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                usePageCoordinates: true, honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                .Where(show => show.Y < page.Height / 5d).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains("ratetimeratetime", footerMath);
        }

        foreach (var (value, size, spacing, color, extra, supported) in new[]
        {
            ("nil", "24", "5", "7E2544", false, true),
            ("none", "24", "0", "auto", false, true),
            ("single", "24", "5", "7E2544", false, false),
            ("nil", "bad", "5", "7E2544", false, false),
            ("nil", "24", "-5", "7E2544", false, false),
            ("nil", "24", "5", "7X2544", false, false),
            ("nil", "24", "5", "7E2544", true, false)
        })
        {
            var sourcePart = Read(value, size, spacing, color, extra).EquationParts.Single(source => source.PartName == "/" + part);
            var fraction = DocxBlockTraversal.EnumerateBodyParagraphs(sourcePart.BodyElements)
                .SelectMany(paragraph => paragraph.Equations)
                .SelectMany(equation => equation.Content.Children.OfType<DocxMathFraction>()).First();
            TestAssert.Equal(supported, !fraction.HasUnsupportedProperties);
        }

        PdfPage[] Render(DocxDocument source, out List<OoxPdfDiagnostic> diagnostics)
        {
            diagnostics = [];
            return renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
        }

        static DocxDocument Read(string? value = null, string? size = null, string? spacing = null,
            string? color = null, bool extra = false) => ReadMutation("Composition/composed-static-cell-report",
            mode, false, false, value is null ? null : (xml, w, math) =>
            {
                var fraction = xml.Descendants(math + "f").First();
                var border = new XElement(w + "bdr", new XAttribute(w + "val", value),
                    new XAttribute(w + "sz", size!), new XAttribute(w + "space", spacing!), new XAttribute(w + "color", color!));
                if (extra) border.Add(new XAttribute(w + "unrecognized", "1"));
                fraction.AddFirst(new XElement(math + "fPr", new XElement(math + "ctrlPr", new XElement(w + "rPr", border))));
            }, partOverride: part);
    }
}
