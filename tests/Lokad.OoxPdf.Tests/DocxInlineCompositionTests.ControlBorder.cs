using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxMathNeutralControlPropertiesPreserveComposedFooterFractions()
    {
        const string part = "word/footer1.xml";
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        var neutralProperties = new[]
        {
            Border("nil", "24", "5", "7E2544"),
            Border("nil", "24", "5", "7E2544", themeColor: "accent1", tint: "6A", shade: "b0"),
            Position("0"), Position("0pt"), Position("-0mm"), Scale("100%"), SnapToGrid("0")
        };
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var ordinary = Render(Read(mode), renderer, out var ordinaryDiagnostics);
            TestAssert.True(ordinary.Length >= 2, "The report exercises repeated composed footer content.");
            foreach (var property in neutralProperties)
            {
                var inactive = Render(Read(mode, property), renderer, out var inactiveDiagnostics);
                AssertMathContentControlPages(ordinary, inactive);
                TestAssert.True(ordinaryDiagnostics.SequenceEqual(inactiveDiagnostics),
                    $"A neutral {property.Name.LocalName} preserves the ordinary diagnostic disposition.");
                foreach (var page in inactive)
                {
                    string footerMath = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
                        usePageCoordinates: true, honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
                        .Where(show => show.Y < page.Height / 5d).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);
                    TestAssert.Contains("ratetimeratetime", footerMath);
                }
            }
        }

        foreach (var (property, supported) in new[]
        {
            (Border("nil", "24", "5", "7E2544"), true),
            (Border("none", "24", "0", "auto"), true),
            (Border("none", "24", "0", "auto", themeColor: "none"), true),
            (Border("single", "24", "5", "7E2544"), false),
            (Border("single", "24", "5", "7E2544", themeColor: "accent1", tint: "6A", shade: "b0"), false),
            (Border("nil", "bad", "5", "7E2544"), false),
            (Border("nil", "24", "-5", "7E2544"), false),
            (Border("nil", "24", "5", "7X2544"), false),
            (Border("nil", "24", "5", "7E2544", themeColor: "unknown"), false),
            (Border("nil", "24", "5", "7E2544", themeColor: "accent1", tint: "6X"), false),
            (Border("nil", "24", "5", "7E2544", themeColor: "accent1", shade: "100"), false),
            (Border("nil", "24", "5", "7E2544", extra: true), false),
            (Position("+0"), true),
            (Position("3"), false),
            (Position("-3"), false),
            (Position("0.5pt"), false),
            (Position("-0.5mm"), false),
            (Position("0.000000000000000000000000000000001pt"), false),
            (Position("bad"), false),
            (Position("0.0.0pt"), false),
            (Position("0", extra: true), false),
            (Position("-0mm", extra: true), false),
            (Scale(null), true),
            (Scale("100"), true),
            (Scale("100%"), true),
            (Scale("00100%"), true),
            (Scale("+100"), true),
            (Scale("90"), false),
            (Scale("101%"), false),
            (Scale("+100%"), false),
            (Scale("100.0%"), false),
            (Scale("bad"), false),
            (Scale("100", extra: true), false),
            (SnapToGrid("0"), true),
            (SnapToGrid("false"), true),
            (SnapToGrid("off"), true),
            (SnapToGrid("1"), false),
            (SnapToGrid(null), false),
            (SnapToGrid("bad"), false),
            (SnapToGrid("0", extra: true), false)
        })
        {
            var sourcePart = Read(OoxPdfDocxMarkupMode.Final, property).EquationParts.Single(source => source.PartName == "/" + part);
            var fraction = DocxBlockTraversal.EnumerateBodyParagraphs(sourcePart.BodyElements)
                .SelectMany(paragraph => paragraph.Equations)
                .SelectMany(equation => equation.Content.Children.OfType<DocxMathFraction>()).First();
            TestAssert.Equal(supported, !fraction.HasUnsupportedProperties);
        }

        static PdfPage[] Render(DocxDocument source, DocxRenderer renderer, out List<OoxPdfDiagnostic> diagnostics)
        {
            diagnostics = [];
            return renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
        }

        XElement Border(string value, string size, string spacing, string color, bool extra = false,
            string? themeColor = null, string? tint = null, string? shade = null) =>
            new(w + "bdr", new XAttribute(w + "val", value), new XAttribute(w + "sz", size),
                new XAttribute(w + "space", spacing), new XAttribute(w + "color", color),
                themeColor is null ? null : new XAttribute(w + "themeColor", themeColor),
                tint is null ? null : new XAttribute(w + "themeTint", tint),
                shade is null ? null : new XAttribute(w + "themeShade", shade),
                extra ? new XAttribute(w + "unrecognized", "1") : null);

        XElement Position(string value, bool extra = false) =>
            new(w + "position", new XAttribute(w + "val", value), extra ? new XAttribute(w + "unrecognized", "1") : null);

        XElement Scale(string? value, bool extra = false) =>
            new(w + "w", value is null ? null : new XAttribute(w + "val", value),
                extra ? new XAttribute(w + "unrecognized", "1") : null);

        XElement SnapToGrid(string? value, bool extra = false) =>
            new(w + "snapToGrid", value is null ? null : new XAttribute(w + "val", value),
                extra ? new XAttribute(w + "unrecognized", "1") : null);

        static DocxDocument Read(OoxPdfDocxMarkupMode mode, XElement? property = null) =>
            ReadMutation("Composition/composed-static-cell-report", mode, false, false, property is null ? null : (xml, w, math) =>
            {
                var fraction = xml.Descendants(math + "f").First();
                fraction.AddFirst(new XElement(math + "fPr", new XElement(math + "ctrlPr", new XElement(w + "rPr", new XElement(property)))));
            }, partOverride: part);
    }
}
