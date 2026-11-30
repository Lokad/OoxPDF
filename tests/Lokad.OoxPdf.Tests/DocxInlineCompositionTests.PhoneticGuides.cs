using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxPhoneticGuidesPreserveBaseRunsAcrossStoriesAndViews()
    {
        const string approximation = "DOCX_PHONETIC_GUIDE_APPROXIMATION";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (string story in new[] { "body", "cell", "footer" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string suffix = story == "body" ? "" : "-" + story;
            string fixture = "PortableFonts/math-composition-unnumbered" + suffix + "-normal";
            string part = story == "footer" ? "word/footer1.xml" : "word/document.xml";
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var expected = Render(false, out var expectedWarnings);
            var actual = Render(true, out var warnings);
            TestAssert.Equal(expected.Content, actual.Content);
            string text = DocxPageFootnoteNumberingTests.DecodeText(actual);
            int owner = text.IndexOf("Owner", StringComparison.Ordinal);
            int record = text.IndexOf("Record", StringComparison.Ordinal);
            TestAssert.True(owner >= 0 && record > owner, $"Base runs must survive in order in {story}/{mode}: '{text}'.");
            TestAssert.Equal(1, actual.Images.Count);
            TestAssert.Contains("a+b=c", ReadEquationText([actual]));
            var warning = warnings.Single(item => item.Id == approximation);
            TestAssert.Equal("/" + part, warning.PartName);
            TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
            TestAssert.Equal("Base text", warning.Fallback);
            TestAssert.True(expectedWarnings.SequenceEqual(warnings.Where(item => item.Id != approximation)),
                "The phonetic guide adds only its part's approximation warning.");

            Pdf.PdfPage Render(bool authored, out List<OoxPdfDiagnostic> diagnostics)
            {
                diagnostics = [];
                var document = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                {
                    var paragraph = xml.Descendants(w + "drawing").Single().Parent!.Parent!;
                    XElement[] baseChildren =
                    [
                        new(w + "bookmarkStart", new XAttribute(w + "id", 801), new XAttribute(w + "name", "ReadingBase")),
                        Run("Owner ", new XElement(w + "rPr", new XElement(w + "b"))),
                        Run("Record"),
                        new(w + "bookmarkEnd", new XAttribute(w + "id", 801))
                    ];
                    var before = Run("Before ", new XElement(w + "rPr", new XElement(w + "i")));
                    var after = Run(" After ", new XElement(w + "rPr", new XElement(w + "i")));
                    XElement[] content = [before, .. baseChildren, after];
                    if (authored)
                    {
                        var properties = new XElement(w + "rubyPr",
                            new XElement(w + "rubyAlign", new XAttribute(w + "val", "center")),
                            new XElement(w + "hps", new XAttribute(w + "val", 10)),
                            new XElement(w + "hpsRaise", new XAttribute(w + "val", 20)),
                            new XElement(w + "hpsBaseText", new XAttribute(w + "val", 22)),
                            new XElement(w + "lid", new XAttribute(w + "val", "en-US")));
                        before.Add(new XElement(w + "ruby", properties,
                            new XElement(w + "rt", Run("Annotation")),
                            new XElement(w + "rubyBase", baseChildren)), after.Element(w + "t"));
                        content = [before];
                    }
                    if (paragraph.Element(w + "pPr") is { } paragraphProperties)
                        paragraphProperties.AddAfterSelf(content);
                    else
                        paragraph.AddFirst(content);

                    XElement Run(string text, XElement? properties = null) =>
                        new(w + "r", properties, new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text));
                }, partOverride: part, diagnosticSink: diagnostics.Add);
                return renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            }
        }
    }
}
