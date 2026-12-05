using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxMathContentControlsPreserveBodyAndCellPaintAcrossViews()
        => AssertMathSourceContainerPaint("sdt");

    public static void DocxMathCustomXmlPreservesBodyAndCellPaintAcrossViews()
        => AssertMathSourceContainerPaint("customXml");

    public static void DocxMathDisabledParagraphMarkPreservesLinkedCellFraction()
    {
        const string fixture = "CompositionProbes/math-authored-row-linked-prose-cell";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var ordinary = RenderFractionControl(fixture, mode, renderer);
            TestAssert.Equal("x+2y", ReadFractionControlMath(ordinary.Page));
            TestAssert.True(ordinary.Page.Annotations.Single().Destination is not null,
                "The adjacent text must link to the calculation bookmark.");

            foreach (string value in new[] { "0", "false", "off" })
            {
                var disabled = RenderFractionControl(fixture, mode, renderer, "specVanish", value);
                AssertMathContentControlPages([ordinary.Page], [disabled.Page]);
                TestAssert.True(ordinary.Diagnostics.SequenceEqual(disabled.Diagnostics),
                    "Disabling the paragraph-mark flag preserves the fraction's diagnostic disposition.");
            }

            foreach (string value in new[] { "1", "unknown" })
            {
                var fallback = RenderFractionControl(fixture, mode, renderer, "specVanish", value);
                TestAssert.Equal(string.Empty, ReadFractionControlMath(fallback.Page));
                TestAssert.True(fallback.Diagnostics.Any(item => item.Id == "DOCX_UNSUPPORTED_EQUATION"),
                    "Active and malformed controls retain their existing fallback.");
            }
        }
    }

    public static void DocxMathRunParagraphFlagPreservesMixedFractionAndPicture()
    {
        const string fixture = "CompositionProbes/math-control-revision-script";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var ordinary = RenderFractionControl(fixture, mode, renderer);
            string math = ReadFractionControlMath(ordinary.Page);
            TestAssert.Contains("x+2y", math);
            TestAssert.Contains("a+b=c", math);
            TestAssert.Equal(1, ordinary.Page.Images.Count);

            foreach (string? value in new[] { "0", "1", null })
            {
                var present = RenderFractionControl(fixture, mode, renderer, "oMath", value);
                AssertMathContentControlPages([ordinary.Page], [present.Page]);
                TestAssert.True(ordinary.Diagnostics.SequenceEqual(present.Diagnostics),
                    "A Word paragraph-mark flag inside an equation control preserves diagnostic disposition.");
            }

            var fallback = RenderFractionControl(fixture, mode, renderer, "oMath", "unknown");
            TestAssert.DoesNotContain("x+2y", ReadFractionControlMath(fallback.Page));
            TestAssert.Contains("a+b=c", ReadFractionControlMath(fallback.Page));
            TestAssert.Equal(ordinary.Page.Images.Count, fallback.Page.Images.Count);
            TestAssert.True(fallback.Diagnostics.Any(item => item.Id == "DOCX_UNSUPPORTED_EQUATION"),
                "A malformed flag retains the existing fallback.");
        }
    }

    private static (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) RenderFractionControl(string fixture,
        OoxPdfDocxMarkupMode mode, DocxRenderer renderer, string? property = null, string? value = null)
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var document = ReadMutation(fixture, mode, false, false, (xml, w, m) =>
        {
            var flag = property is null ? null : new XElement(w + property,
                value is null ? null : new XAttribute(w + "val", value));
            xml.Descendants(m + "f").Single().AddFirst(new XElement(m + "fPr",
                new XElement(m + "ctrlPr", new XElement(w + "rPr", flag))));
        }, diagnosticSink: diagnostics.Add);
        var page = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
        return (page, diagnostics);
    }

    private static string ReadFractionControlMath(PdfPage page) => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
        usePageCoordinates: true, honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
        .Select(show => show.Text)).Normalize(NormalizationForm.FormKC);

    public static void DocxMathExplicitNoHighlightPreservesComposedFooterFractions()
    {
        const string fixture = "Composition/composed-static-cell-report";
        const string part = "word/footer1.xml";
        const OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final;
        var renderer = MathContentControlRenderer(mode);

        var ordinary = Render(Read(null), out var ordinaryDiagnostics);
        var noHighlight = Render(Read("none"), out var noHighlightDiagnostics);
        TestAssert.True(ordinary.Length > 0, "The composed report must produce a visible footer.");
        foreach (var page in ordinary)
            TestAssert.Contains("ratetimeratetime", ReadComposedFooterMath(page));
        AssertMathContentControlPages(ordinary, noHighlight);
        TestAssert.True(ordinaryDiagnostics.SequenceEqual(noHighlightDiagnostics),
            "An explicit no-highlight setting preserves the existing diagnostic disposition.");

        var highlighted = Render(Read("yellow"), out var highlightedDiagnostics);
        TestAssert.True(highlightedDiagnostics.Any(diagnostic =>
            diagnostic.Id == "DOCX_UNSUPPORTED_EQUATION" && diagnostic.PartName == "/" + part),
            "A visible background highlight retains the existing fallback.");
        TestAssert.Equal(ordinary.Length, highlighted.Length);
        foreach (var page in highlighted)
            TestAssert.Equal(1, ReadComposedFooterMath(page).Split("ratetime", StringSplitOptions.None).Length - 1);
        Read("unrecognized");

        DocxDocument Read(string? highlight)
        {
            var document = ReadMutation(fixture, mode, false, false, highlight is null ? null : (xml, word, math) =>
            {
                var properties = xml.Descendants(math + "num").First().Element(math + "r")!.Element(word + "rPr")!;
                properties.Add(new XElement(word + "highlight", new XAttribute(word + "val", highlight!)));
            }, partOverride: part);
            var sourcePart = document.EquationParts.Single(source => source.PartName == "/" + part);
            var runs = DocxBlockTraversal.EnumerateBodyParagraphs(sourcePart.BodyElements).SelectMany(p => p.Equations)
                .SelectMany(equation => equation.Content.Children.OfType<DocxMathFraction>())
                .Select(fraction => fraction.Numerator.Children.OfType<DocxMathRun>().Single()).ToArray();
            TestAssert.Equal(2, runs.Length);
            var selected = highlight is null ? runs[0] : runs.Single(run => run.Text.HighlightValue == highlight);
            TestAssert.Equal(highlight, selected.Text.HighlightValue);
            TestAssert.Equal(highlight is null or "none", DocxMathRowLayout.HasSupportedStyle(selected));
            return document;
        }

        PdfPage[] Render(DocxDocument source, out List<OoxPdfDiagnostic> diagnostics)
        {
            diagnostics = [];
            return renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
        }
    }

    public static void DocxMathNeutralNumeratorControlsPreserveRepeatedFooterFractions()
    {
        const string fixture = "Composition/composed-static-cell-report";
        const string part = "word/footer1.xml";
        XNamespace word = OoxNamespaces.WordprocessingNamespace;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var ordinary = Render(null, out var ordinaryDiagnostics);
            TestAssert.True(ordinary.Length >= 2, "The control repeats both fractions across physical pages.");
            foreach (var page in ordinary)
                CheckEditingMarkerFractionPaint(page, "rate", "time", "", count: 2);

            foreach (var property in new[] { Spacing("0"), Spacing("-0pt"), FitText("720"), FitText("36pt", "50"),
                Kerning("0"), Shading("nil"), VerticalAlignment("baseline"),
                Underline("none"), Underline("none", new XAttribute(word + "color", "7E2544")),
                Underline("none", new XAttribute(word + "color", "auto"), new XAttribute(word + "themeColor", "accent1"),
                    new XAttribute(word + "themeTint", "6A"), new XAttribute(word + "themeShade", "b0")) })
            {
                var neutral = Render(property, out var diagnostics);
                AssertMathContentControlPages(ordinary, neutral);
                TestAssert.True(ordinaryDiagnostics.SequenceEqual(diagnostics),
                    $"A neutral {property.Name.LocalName} keeps the complete footer and its diagnostics.");
            }

            foreach (var property in new[] { Spacing("0"), Spacing("-0pt"), Shading("nil") })
            {
                var neutral = Render(property, out var diagnostics, argument: "den");
                AssertMathContentControlPages(ordinary, neutral);
                TestAssert.True(ordinaryDiagnostics.SequenceEqual(diagnostics),
                    $"A neutral {property.Name.LocalName} on a denominator control keeps both fractions and their diagnostics.");
            }

            foreach (var property in new[] { Spacing("20"), Spacing("0unknown"), FitText(null), FitText("-1"),
                FitText("31681"), FitText("bad"), FitText("720", "bad"), FitText("720", unknownAttribute: true),
                Kerning("24"), Kerning("bad"), VerticalAlignment("superscript"), VerticalAlignment("subscript"),
                Shading("clear", new XAttribute(word + "fill", "7E2544")),
                Shading("solid", new XAttribute(word + "fill", "7E2544")),
                Shading("nil", new XAttribute(word + "unknown", "1")),
                Underline("single", new XAttribute(word + "color", "7E2544")),
                Underline(null, new XAttribute(word + "color", "7E2544")),
                Underline("none", new XAttribute(word + "color", "7X2544")),
                Underline("none", new XAttribute(word + "space", "5")) })
            {
                var unsupported = Render(property, out var diagnostics);
                TestAssert.True(diagnostics.Any(diagnostic =>
                    diagnostic.Id == "DOCX_UNSUPPORTED_EQUATION" && diagnostic.PartName == "/" + part),
                    "An active or malformed control retains the existing fallback.");
                TestAssert.Equal(ordinary.Length, unsupported.Length);
                foreach (var page in unsupported)
                    TestAssert.Equal(1, ReadComposedFooterMath(page).Split("ratetime", StringSplitOptions.None).Length - 1);
            }

            PdfPage[] Render(XElement? property, out List<OoxPdfDiagnostic> diagnostics, string argument = "num")
            {
                diagnostics = [];
                var document = ReadMutation(fixture, mode, false, false, property is null ? null : (xml, w, m) =>
                    xml.Descendants(m + argument).First().Add(new XElement(m + "ctrlPr",
                        new XElement(w + "rPr", new XElement(property)))),
                    partOverride: part, diagnosticSink: diagnostics.Add);
                return renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
            }
        }

        XElement Spacing(string value) => new(word + "spacing", new XAttribute(word + "val", value));

        XElement Kerning(string value) => new(word + "kern", new XAttribute(word + "val", value));

        XElement VerticalAlignment(string value) => new(word + "vertAlign", new XAttribute(word + "val", value));

        XElement Shading(string value, params XAttribute[] details) =>
            new(word + "shd", new XAttribute(word + "val", value), details);

        XElement FitText(string? value, string? id = null, bool unknownAttribute = false) => new(word + "fitText",
            value is null ? null : new XAttribute(word + "val", value),
            id is null ? null : new XAttribute(word + "id", id),
            unknownAttribute ? new XAttribute(word + "unknown", "1") : null);

        XElement Underline(string? value, params XAttribute[] details) =>
            new(word + "u", value is null ? null : new XAttribute(word + "val", value), details);
    }

    public static void DocxMathMarklessDelimitersPreserveOperandsAndSeparators()
    {
        const string footerFixture = "Composition/composed-static-cell-report";
        const string literalFixture = "docx-omml-delimiter-inline-one-sided";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new MathSymbolResolver(), mode,
                mode == OoxPdfDocxMarkupMode.AllMarkup ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                    : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            var footer = Render(footerFixture, "word/footer1.xml", BindNormalFractionFont);
            var centeredFooter = RenderWrappedFooter("centered");
            var matchingFooter = RenderWrappedFooter("match");
            TestAssert.True(footer.Pages.Length >= 2, "The same footer must paint on multiple pages.");
            foreach (var page in matchingFooter.Pages)
                CheckEditingMarkerFractionPaint(page, "rate", "time", "", count: 2);
            AssertMathContentControlPages(footer.Pages, centeredFooter.Pages);
            AssertMathContentControlPages(centeredFooter.Pages, matchingFooter.Pages);
            TestAssert.True(footer.Diagnostics.SequenceEqual(centeredFooter.Diagnostics) &&
                centeredFooter.Diagnostics.SequenceEqual(matchingFooter.Diagnostics),
                "Both shape values keep the footer fractions, their placement and their diagnostics when no marks paint.");

            foreach (var rejected in new[] { RenderWrappedFooter("match", withClosingMark: true), RenderWrappedFooter("unknown") })
                TestAssert.True(rejected.Diagnostics.Any(item => item.Id == "DOCX_UNSUPPORTED_EQUATION" && item.PartName == "/word/footer1.xml"),
                    "A visible matching delimiter and an unknown shape keep their unsupported footer fallback.");

            var literal = Render(literalFixture, "word/document.xml", (xml, _, m) =>
            {
                var delimiter = xml.Descendants(m + "d").Single();
                delimiter.ReplaceWith(delimiter.Element(m + "e")!.Elements().Select(child => new XElement(child)).ToArray());
            });
            var wrappedLiteral = Render(literalFixture, "word/document.xml", (xml, _, m) =>
                xml.Descendants(m + "dPr").Single().ReplaceWith(MarklessProperties(m)));
            TestAssert.Equal(3, PortableRenderingTests.ReadPaintedSourceLabel(wrappedLiteral.Pages.Single(), "n+1", mathOnly: true).Count);
            AssertMathContentControlPages(literal.Pages, wrappedLiteral.Pages);

            var separated = RenderMultipleOperands(withSeparator: true);
            TestAssert.Equal(7, PortableRenderingTests.ReadPaintedSourceLabel(separated.Pages.Single(), "n+1|k+2", mathOnly: true).Count);
            TestAssert.True(separated.Diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "The missing enclosing marks leave the default separator between both operands.");

            var adjacent = RenderMultipleOperands(withSeparator: false);
            TestAssert.Equal(6, PortableRenderingTests.ReadPaintedSourceLabel(adjacent.Pages.Single(), "n+1k+2", mathOnly: true).Count);
            TestAssert.True(adjacent.Diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "An explicitly absent separator leaves both operands visible.");
            var matchingAdjacent = RenderMultipleOperands(withSeparator: false, shape: "match");
            AssertMathContentControlPages(adjacent.Pages, matchingAdjacent.Pages);
            TestAssert.True(adjacent.Diagnostics.SequenceEqual(matchingAdjacent.Diagnostics),
                "Without a separator or enclosing marks, matching shape leaves adjacent operands unchanged.");
            var matchingSeparated = RenderMultipleOperands(withSeparator: true, shape: "match");
            TestAssert.True(matchingSeparated.Diagnostics.Any(item => item.Id == "DOCX_UNSUPPORTED_EQUATION"),
                "The default visible separator keeps matching shape on its existing fallback.");

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) RenderMultipleOperands(bool withSeparator, string? shape = null) =>
                Render("docx-omml-delimiter-row-inline-multiple", "word/document.xml", (xml, _, m) =>
                {
                    var properties = MarklessProperties(m);
                    if (!withSeparator) properties.Element(m + "endChr")!.AddBeforeSelf(new XElement(m + "sepChr"));
                    if (shape is not null) properties.Add(new XElement(m + "shp", new XAttribute(m + "val", shape)));
                    xml.Descendants(m + "d").Single().AddFirst(properties);
                });

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) RenderWrappedFooter(string shape, bool withClosingMark = false) =>
                Render(footerFixture, "word/footer1.xml", (xml, w, m) =>
                {
                    BindNormalFractionFont(xml, w, m);
                    var fraction = xml.Descendants(m + "f").First();
                    var properties = MarklessProperties(m);
                    properties.Add(new XElement(m + "shp", new XAttribute(m + "val", shape)));
                    if (withClosingMark) properties.Element(m + "endChr")!.SetAttributeValue(m + "val", ")");
                    fraction.ReplaceWith(new XElement(m + "d", properties, new XElement(m + "e", new XElement(fraction))));
                });

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(string fixture, string part,
                Action<XDocument, XNamespace, XNamespace>? change = null)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var document = ReadMutation(fixture, mode, false, false, change,
                    partOverride: part, diagnosticSink: diagnostics.Add);
                var pages = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                return (pages, diagnostics);
            }
        }

        static XElement MarklessProperties(XNamespace math) =>
            new(math + "dPr", new XElement(math + "begChr"), new XElement(math + "endChr"));
    }

    public static void DocxMathNoBreakBoxesPreserveIndivisibleFractions()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new MathSymbolResolver(), mode,
                mode == OoxPdfDocxMarkupMode.AllMarkup ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                    : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
            var direct = Render(noBreak: null);
            var disabled = Render(noBreak: "0");
            var enabled = Render(noBreak: "1");

            TestAssert.True(direct.Pages.Length >= 2, "The composed footer must repeat across pages.");
            foreach (var page in enabled.Pages)
                CheckEditingMarkerFractionPaint(page, "rate", "time", "", count: 2);
            AssertMathContentControlPages(direct.Pages, disabled.Pages);
            AssertMathContentControlPages(disabled.Pages, enabled.Pages);
            TestAssert.True(direct.Diagnostics.SequenceEqual(disabled.Diagnostics) &&
                disabled.Diagnostics.SequenceEqual(enabled.Diagnostics),
                "A box surrounding one stacked fraction preserves the ordinary footer diagnostics in both states.");

            foreach (var (fixture, math, following) in new[]
            {
                ("CompositionProbes/fraction-control-stack-24", "x+2y", "After public math table."),
                ("CompositionProbes/skewed-fraction-control20", "pq⁄", "Following prose.")
            })
            {
                var off = Render("0", fixture, part: null);
                var on = Render("1", fixture, part: null);
                var controlPage = off.Pages.Single();
                TestAssert.Equal(math, ReadFractionControlMath(controlPage));
                TestAssert.Contains(following, DocxPageFootnoteNumberingTests.DecodeText(controlPage));
                TestAssert.True(off.Diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION"),
                    "The disabled control must paint the entire supported fraction, including the skewed slash when present.");
                AssertMathContentControlPages(off.Pages, on.Pages);
                TestAssert.True(off.Diagnostics.SequenceEqual(on.Diagnostics),
                    "Enabling noBreak preserves the complete fraction paint, surrounding prose and diagnostics.");
            }

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(string? noBreak,
                string fixture = "Composition/composed-static-cell-report", string? part = "word/footer1.xml")
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var document = ReadMutation(fixture, mode, false, false, (xml, w, m) =>
                {
                    if (part is not null) BindNormalFractionFont(xml, w, m);
                    if (noBreak is null) return;
                    var fraction = xml.Descendants(m + "f").First();
                    fraction.ReplaceWith(new XElement(m + "box",
                        new XElement(m + "boxPr", new XElement(m + "noBreak", new XAttribute(m + "val", noBreak))),
                        new XElement(m + "e", new XElement(fraction))));
                }, partOverride: part, diagnosticSink: diagnostics.Add);
                var pages = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                return (pages, diagnostics);
            }
        }
    }

    public static void DocxMathNoBreakBoxPreservesSingleInlineRadical()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = MathContentControlRenderer(mode);
            var direct = Render(wrap: false);
            TestAssert.Equal("√abcd", ReadFractionControlMath(direct.Page));
            TestAssert.Equal(1, ReadVisibleFilledRectangles(direct.Page).Count(rule => rule.Width > 5d && rule.Height < 2d));
            TestAssert.Contains("Following prose.", DocxPageFootnoteNumberingTests.DecodeText(direct.Page));
            TestAssert.True(direct.Diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION"),
                "The tracked donor must paint the radical and matrix with the pinned font.");

            foreach (string? noBreak in new[] { null, "off", "on" })
            {
                var wrapped = Render(noBreak: noBreak);
                AssertMathContentControlPages([direct.Page], [wrapped.Page]);
                TestAssert.True(direct.Diagnostics.SequenceEqual(wrapped.Diagnostics),
                    "A box enclosing one supported radical preserves its glyphs, overbar, following prose and diagnostics.");
            }

            var operatorBox = Render(noBreak: "on", operatorEmulation: true);
            TestAssert.Equal(string.Empty, ReadFractionControlMath(operatorBox.Page));
            TestAssert.Contains("Following prose.", DocxPageFootnoteNumberingTests.DecodeText(operatorBox.Page));
            TestAssert.True(operatorBox.Diagnostics.Any(item => item.Id == "DOCX_UNSUPPORTED_EQUATION"),
                "An active operator emulator around the same radical retains its fallback.");

            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(bool wrap = true, string? noBreak = null,
                bool operatorEmulation = false)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var document = ReadMutation("CompositionProbes/radical-matrix-inline", mode, false, false, (xml, _, m) =>
                {
                    if (!wrap) return;
                    var radical = xml.Descendants(m + "oMath").Single().Elements().Single();
                    radical.ReplaceWith(new XElement(m + "box",
                        new XElement(m + "boxPr",
                            operatorEmulation ? new XElement(m + "opEmu", new XAttribute(m + "val", "on")) : null,
                            noBreak is null ? null : new XElement(m + "noBreak", new XAttribute(m + "val", noBreak))),
                        new XElement(m + "e", new XElement(radical))));
                }, diagnosticSink: diagnostics.Add);
                var page = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
                return (page, diagnostics);
            }
        }
    }

    private static void BindNormalFractionFont(XDocument xml, XNamespace word, XNamespace math)
    {
        // The authored normal text uses a separate face from its fraction metrics.
        foreach (var fonts in xml.Descendants(math + "f").Descendants(word + "rFonts"))
        {
            fonts.SetAttributeValue(word + "ascii", "DejaVu Sans");
            fonts.SetAttributeValue(word + "hAnsi", "DejaVu Sans");
        }
    }

    private static string ReadComposedFooterMath(PdfPage page) => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
        usePageCoordinates: true, honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal))
        .Where(show => show.Y < page.Height / 5d).Select(show => show.Text)).Normalize(NormalizationForm.FormKC);

    private static void AssertMathSourceContainerPaint(string carrier)
    {
        foreach (var mode in Enum.GetValues<OoxPdfDocxMarkupMode>())
        foreach (string fixture in new[] { "CompositionProbes/math-inner-bookmark-outer",
            "CompositionProbes/math-picture-first-table-single-cell" })
        {
            var renderer = MathContentControlRenderer(mode);
            var direct = renderer.RenderPagesAsync(Read(false), null, default).ToBlockingEnumerable().ToArray();
            foreach (string scope in new[] { "row", "numerator" })
            {
                var diagnostics = new List<Lokad.OoxPdf.Diagnostics.OoxPdfDiagnostic>();
                var controlled = renderer.RenderPagesAsync(Read(true, scope), diagnostics.Add, default)
                    .ToBlockingEnumerable().ToArray();
                TestAssert.True(diagnostics.All(item => item.Id != "DOCX_UNSUPPORTED_EQUATION"),
                    "Stored supported math remains eligible inside the content control.");
                AssertMathContentControlPages(direct, controlled);
            }

            DocxDocument Read(bool control, string scope = "row") => ReadMutation(fixture, mode, false, false,
                (xml, w, m) =>
                {
                    if (!control) return;
                    var numerator = xml.Descendants(m + "num").First();
                    var owner = scope == "row" ? numerator.Ancestors(m + "oMath").First() : numerator;
                    var children = owner.Elements().Where(child =>
                        !(child.Name.Namespace == m && child.Name.LocalName.EndsWith("Pr", StringComparison.Ordinal))).ToArray();
                    foreach (var child in children) child.Remove();
                    owner.Add(MathSourceContainer(children, w, carrier));
                });
        }
    }

    public static void DocxMathContentControlsPreserveActualRevisionAndBookmarkOwners()
        => AssertMathSourceContainerOwners("sdt");

    public static void DocxMathCustomXmlPreservesActualRevisionAndBookmarkOwners()
        => AssertMathSourceContainerOwners("customXml");

    private static void AssertMathSourceContainerOwners(string carrier)
    {
        foreach (var mode in Enum.GetValues<OoxPdfDocxMarkupMode>())
        foreach (string kind in new[] { "ins", "del" })
        foreach (bool control in new[] { false, true })
        {
            var renderer = MathContentControlRenderer(mode);
            var source = ReadMathRevisionBoundary(mode, kind, control, "bookmark");
            var direct = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            foreach (string placement in new[] { "inside", "outside" })
            {
                var document = ReadMathRevisionBoundary(mode, kind, control, "bookmark", placement, carrier);
                var paragraph = document.Paragraphs.First();
                TestAssert.True(DocxInlineContent.HasSupportedParagraphRevisionOwners(paragraph, default),
                    "A content control cannot replace or invent the actual mathematical revision owner.");
                TestAssert.Equal(source.Paragraphs.First().BookmarkAnchors.Count, paragraph.BookmarkAnchors.Count);
                AssertMathContentControlPages(direct,
                    renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray());
            }
        }
    }

    private static DocxRenderer MathContentControlRenderer(OoxPdfDocxMarkupMode mode) =>
        new(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
            mode == OoxPdfDocxMarkupMode.AllMarkup ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);

    private static void AssertMathContentControlPages(IReadOnlyList<Lokad.OoxPdf.Pdf.PdfPage> before,
        IReadOnlyList<Lokad.OoxPdf.Pdf.PdfPage> after)
    {
        TestAssert.Equal(before.Count, after.Count);
        for (int index = 0; index < before.Count; index++)
        {
            TestAssert.Equal(before[index].Content, after[index].Content);
            TestAssert.Equal(before[index].Fonts.Count, after[index].Fonts.Count);
            TestAssert.Equal(before[index].Images.Count, after[index].Images.Count);
            TestAssert.Equal(before[index].Annotations.Count, after[index].Annotations.Count);
            for (int link = 0; link < before[index].Annotations.Count; link++)
            {
                TestAssert.Equal(before[index].Annotations[link], after[index].Annotations[link]);
            }
        }
    }

    private static XElement MathSourceContainer(IEnumerable<XElement> children, XNamespace w, string carrier = "sdt") =>
        carrier == "hyperlink"
        ? new(w + "hyperlink", new XAttribute(w + "anchor", "RevisionTarget"), children)
        : carrier == "customXml"
        ? new(w + "customXml", new XAttribute(w + "uri", "urn:public:math-control"),
            new XAttribute(w + "element", "payload"), new XElement(w + "customXmlPr"), children)
        : new(w + "sdt", new XElement(w + "sdtPr", new XElement(w + "id", new XAttribute(w + "val", "19131")),
            new XElement(w + "tag", new XAttribute(w + "val", "PublicMathControl"))),
            new XElement(w + "sdtContent", children));
}
