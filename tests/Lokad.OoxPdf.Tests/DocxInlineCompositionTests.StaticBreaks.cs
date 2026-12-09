using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxInlineCompositionTests
{
    public static void DocxStaticHardBreaksRetainAuthoredEmptyRows()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            for (int breaks = 1; breaks <= 3; breaks++)
            {
                var body = Render("body", breaks);
                double expected = BreakOrigin(body, "BreakOmega.") - BreakOrigin(body, "BreakAlpha.");
                TestAssert.True(Math.Abs(expected) > 0d, "Actual authored breaks separate the source words.");
                foreach (string container in new[] { "header", "footer" })
                {
                    var pages = Render(container, breaks);
                    double gap = BreakOrigin(pages, "BreakOmega.") - BreakOrigin(pages, "BreakAlpha.");
                    // PDF origins use three decimals; include the boundary
                    // quantum and floating-point subtraction roundoff.
                    TestAssert.True(Math.Abs(gap - expected) <= .001d + 1e-9,
                        "Every authored empty row has the same advance across containers: " + container + "/" + breaks + "/" + mode +
                        $"; body={expected:G17}, static={gap:G17}");
                    TestAssert.True(pages.All(page => page.Fonts.All(font => !font.ResourceName.StartsWith("Eq", StringComparison.Ordinal))),
                        "Plain hard breaks need no synthetic equation owner.");
                }
            }
            PdfPage[] Render(string container, int breaks) => renderer.RenderPagesAsync(
                ReadStaticBreakFrame(container, mode, breaks), null, default).ToBlockingEnumerable().ToArray();
        }
    }

    public static void DocxStaticHardBreaksKeepHiddenOwnersAndBoundaryRows()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            var body = Render("body", 1, leading: 2, trailing: 2);
            foreach (string container in new[] { "header", "footer" })
            {
                var control = Render(container, 0);
                AssertMetricPaint(control, Render(container, 3, hidden: true));
                var pages = Render(container, 1, leading: 2, trailing: 2);
                foreach (string word in new[] { "BreakOmega.", "BreakFollowing." })
                    TestAssert.True(Math.Abs((BreakOrigin(pages, word) - BreakOrigin(pages, "BreakAlpha.")) -
                        (BreakOrigin(body, word) - BreakOrigin(body, "BreakAlpha."))) < .001d,
                        "Leading/trailing rows retain following content and paragraph placement: " + container + "/" + mode);
                using var canceled = new CancellationTokenSource(); canceled.Cancel();
                TestAssert.Throws<OperationCanceledException>(() => renderer.RenderPagesAsync(
                    ReadStaticBreakFrame(container, mode, 2), null, canceled.Token).ToBlockingEnumerable().ToArray());
            }
            PdfPage[] Render(string container, int breaks, bool hidden = false, int leading = 0, int trailing = 0) =>
                renderer.RenderPagesAsync(ReadStaticBreakFrame(container, mode, breaks, hidden, leading, trailing),
                    null, default).ToBlockingEnumerable().ToArray();
        }
    }

    public static void DocxOwnedHeaderAndFootnotePageColumnBreaksUseLocalLines()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            var header = Render(ReadStaticBreakFrame("header", mode, 2));
            AssertMetricPaint(header, Render(ReadStaticBreakFrame("header", mode, 2, pageAndColumn: true)));
            AssertMetricPaint(header, Render(ReadStaticBreakFrame("header", mode, 2, pageAndColumn: true, storedOwner: true)));
            var footer = Render(ReadStaticBreakFrame("footer", mode, 0));
            AssertMetricPaint(footer, Render(ReadStaticBreakFrame("footer", mode, 2, pageAndColumn: true)));
            AssertMetricPaint(footer, Render(ReadStaticBreakFrame("footer", mode, 2, pageAndColumn: true, storedOwner: true)));
            TestAssert.True(Math.Abs(BreakOrigin(header, "BreakOmega.") - BreakOrigin(header, "BreakAlpha.")) > 0d,
                "The header has two distinct painted baselines.");

            var footnote = Render(ReadFootnote(false));
            AssertMetricPaint(footnote, Render(ReadFootnote(true)));
            AssertMetricPaint(footnote, Render(ReadFootnote(true, storedOwner: true)));
            TestAssert.True(Math.Abs(BreakOrigin(footnote, "BreakOmega.") - BreakOrigin(footnote, "BreakAlpha.")) > 0d,
                "The note has two distinct painted baselines.");
            TestAssert.True(footnote.Any(page => page.Annotations.Any(annotation => annotation.Destination is not null)),
                "The composed footnote keeps its navigation destination.");

            PdfPage[] Render(DocxDocument source) =>
                renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();

            DocxDocument ReadFootnote(bool pageAndColumn, bool storedOwner = false) =>
                ReadMutation("CompositionProbes/linked-footnote-picture-report", mode, false, false,
                    (xml, w, _) =>
                    {
                        var note = xml.Root!.Elements(w + "footnote").Single(story => (string?)story.Attribute(w + "id") == "1");
                        var paragraph = note.Element(w + "p")!;
                        paragraph.Elements().Where(child => child.Name != w + "pPr" &&
                            child.Element(w + "footnoteRef") is null).Remove();
                        paragraph.Add(new XElement(w + "r", new XElement(w + "t", "BreakAlpha.")),
                            new XElement(w + "r", SourceBreak(w, pageAndColumn ? "page" : null)),
                            new XElement(w + "r", SourceBreak(w, pageAndColumn ? "column" : null)),
                            new XElement(w + "r", new XElement(w + "t", "BreakOmega.")));
                        if (storedOwner)
                            paragraph.ReplaceWith(MetadataWrapper(w, "customXml", paragraph));
                    }, partOverride: "word/footnotes.xml");
        }
    }

    private static XElement SourceBreak(XNamespace w, string? type) =>
        new(w + "br", type is null ? null : new XAttribute(w + "type", type));

    private static double BreakOrigin(PdfPage[] pages, string word) => pages.SelectMany(page =>
        DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true, includeTextTransforms: true, honorActualText: false))
        .Single(show => show.Text.Contains(word, StringComparison.Ordinal)).Y;

    private static DocxDocument ReadStaticBreakFrame(string container, OoxPdfDocxMarkupMode mode,
        int breaks, bool hidden = false, int leading = 0, int trailing = 0, bool pageAndColumn = false,
        bool storedOwner = false) =>
        ReadPlainTabFields(container, mode, "none", paragraphChange: (paragraph, w) =>
        {
            var properties = paragraph.Element(w + "pPr")!;
            var style = paragraph.Elements(w + "r").First().Element(w + "rPr");
            paragraph.Elements().Where(element => element != properties).Remove();
            AddBreaks(leading, false);
            paragraph.Add(Run(new XElement(w + "t", "BreakAlpha.")));
            if (pageAndColumn)
                paragraph.Add(Run(SourceBreak(w, "page")), Run(SourceBreak(w, "column")));
            else
                AddBreaks(breaks, hidden);
            paragraph.Add(Run(new XElement(w + "t", "BreakOmega.")));
            AddBreaks(trailing, false);
            paragraph.AddAfterSelf(new XElement(w + "p", new XElement(properties), Run(new XElement(w + "t", "BreakFollowing."))));
            if (storedOwner)
                paragraph.ReplaceWith(new XElement(w + "sdt", new XElement(w + "sdtContent", paragraph)));

            XElement Run(params object[] content) => new(w + "r", style is null ? null : new XElement(style), content);
            void AddBreaks(int count, bool hide)
            {
                if (count == 0) return;
                var run = Run(Enumerable.Range(0, count).Select(_ => new XElement(w + "br")));
                if (hide)
                {
                    var runProperties = run.Element(w + "rPr");
                    if (runProperties is null) { runProperties = new XElement(w + "rPr"); run.AddFirst(runProperties); }
                    runProperties.Add(new XElement(w + "vanish"));
                }
                paragraph.Add(run);
            }
        });
}
