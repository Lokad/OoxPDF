using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxPositionalTabsPreserveWordsAcrossStoriesAndViews()
    {
        const string approximation = "DOCX_POSITIONAL_TAB_APPROXIMATION";
        var resolver = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (string story in new[] { "body", "cell", "footer" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string suffix = story == "body" ? "" : "-" + story;
            string fixture = "PortableFonts/math-composition-unnumbered" + suffix + "-normal";
            string part = story == "footer" ? "word/footer1.xml" : "word/document.xml";
            var renderer = new DocxRenderer(resolver, mode, CachedMathGeometry(mode));
            var expected = Render(false, out var controlWarnings);
            var actual = Render(true, out var warnings);
            TestAssert.Equal(expected.Content, actual.Content);
            TestAssert.Contains("Owner Page Record", DocxPageFootnoteNumberingTests.DecodeText(actual));
            TestAssert.Equal(1, actual.Images.Count);
            string equationText = ReadEquationText([actual]);
            TestAssert.Contains("a+b=c", equationText);
            TestAssert.Equal(ReadEquationText([expected]), equationText);
            var warning = warnings.Single(item => item.Id == approximation);
            TestAssert.Equal("/" + part, warning.PartName);
            TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
            TestAssert.Equal("Space", warning.Fallback);
            TestAssert.True(controlWarnings.SequenceEqual(warnings.Where(item => item != warning)),
                "The positional tabs add only their part's approximation warning.");

            Pdf.PdfPage Render(bool authored, out List<OoxPdfDiagnostic> diagnostics)
            {
                diagnostics = [];
                var document = ReadMutation(fixture, mode, false, false, (xml, w, _) =>
                {
                    XElement paragraph = xml.Descendants(w + "drawing").Single().Parent!.Parent!;
                    var run = new XElement(w + "r", new XElement(w + "t", "Owner"),
                        Separator("center", "margin"), new XElement(w + "t", "Page"),
                        Separator("right", "indent"), new XElement(w + "t", "Record"));
                    if (paragraph.Element(w + "pPr") is { } properties) properties.AddAfterSelf(run);
                    else paragraph.AddFirst(run);

                    XElement Separator(string alignment, string relativeTo) => authored
                        ? new XElement(w + "ptab", new XAttribute(w + "alignment", alignment),
                            new XAttribute(w + "relativeTo", relativeTo), new XAttribute(w + "leader", "none"))
                        : new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), " ");
                }, partOverride: part, diagnosticSink: diagnostics.Add);
                return renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            }
        }

        var excludedWarnings = new List<OoxPdfDiagnostic>();
        _ = ReadMutation("docx-ladder-01-plain-paragraph", OoxPdfDocxMarkupMode.Final, false, false, (xml, w, _) =>
        {
            XElement paragraph = xml.Descendants(w + "p").Single();
            paragraph.Add(new XElement(w + "del", new XAttribute(w + "id", 816), new XAttribute(w + "author", "Author"),
                new XElement(w + "r", new XElement(w + "ptab", new XAttribute(w + "alignment", "right"),
                    new XAttribute(w + "relativeTo", "margin"), new XAttribute(w + "leader", "none")))));
        }, diagnosticSink: excludedWarnings.Add);
        TestAssert.True(excludedWarnings.All(item => item.Id != approximation),
            "An excluded deletion does not require an approximation in Final.");
    }
}
