using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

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

    public static void DocxMarginPositionalTabsUseEachPrintedHeaderFrame()
    {
        const string approximation = "DOCX_POSITIONAL_TAB_APPROXIMATION";
        const string prefix = "<w:t>HeaderLeft</w:t>";
        const string suffix = "<w:t>HeaderRight</w:t>";
        string[] labels = ["HeaderLeft", "HeaderRight", "BodyLabel"];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string alignment in new[] { "right", "center" })
        {
            string tab = $"""<w:ptab w:alignment="{alignment}" w:relativeTo="margin" w:leader="none"/>""";
            bool center = alignment == "center";
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, CachedMathGeometry(mode));
            string separateRuns = $"<w:r>{prefix}</w:r><w:r>{tab}</w:r><w:r>{suffix}</w:r>";
            var wide = Render(1920, separateRuns, out var wideWarnings);
            TestAssert.Equal(0, wideWarnings.Count(item => item.Id == approximation));
            var storedWide = Render(1920, separateRuns, out var storedWideWarnings, stored: true);
            TestAssert.True(wide.Select(page => page.Content).SequenceEqual(storedWide.Select(page => page.Content)),
                "The stored header uses both printed margin frames.");
            TestAssert.True(wideWarnings.SequenceEqual(storedWideWarnings),
                "The stored header keeps the direct header's diagnostics on fitting sheets.");
            var first = PortableRenderingTests.ReadPaintedSourceLabels(wide[0], labels);
            var second = PortableRenderingTests.ReadPaintedSourceLabels(wide[1], labels);
            TestAssert.Equal(first[0][0].Origin.Y, first[1][0].Origin.Y);
            TestAssert.Equal(second[0][0].Origin.Y, second[1][0].Origin.Y);
            TestAssert.True(first[1][0].Origin.X > (center ? 240d : 460d) && second[1][0].Origin.X > (center ? 230d : 430d),
                "The explicit ordinary stop near the left edge does not move the positional tab target.");
            TestAssert.True(Math.Abs(first[1][0].Origin.X - second[1][0].Origin.X - (center ? 12d : 24d)) < .01,
                "A reused header aligns to the live printed margin frame on each page.");

            if (center)
            {
                const string overrun = "<w:t>Long left field to pass the narrower midpoint without wrapping before the tab.</w:t>";
                _ = Render(1920, $"<w:r>{overrun}</w:r><w:r>{tab}</w:r><w:r>{suffix}</w:r>", out var overrunWarnings);
                TestAssert.Equal("Space", overrunWarnings.Single(item => item.Id == approximation).Fallback);
            }

            var narrow = Render(5340, separateRuns, out var narrowWarnings, left: 5340);
            TestAssert.Equal("/word/header.xml", narrowWarnings.Single(item => item.Id == approximation).PartName);
            TestAssert.Equal(wide[0].Content, narrow[0].Content);
            _ = PortableRenderingTests.ReadPaintedSourceLabels(narrow[1], labels);
            var storedNarrow = Render(5340, separateRuns, out var storedNarrowWarnings, left: 5340, stored: true);
            TestAssert.True(narrow.Select(page => page.Content).SequenceEqual(storedNarrow.Select(page => page.Content)),
                "The stored header keeps the same narrow-sheet fallback.");
            TestAssert.True(narrowWarnings.SequenceEqual(storedNarrowWarnings),
                "The stored header reports the same part-level approximation for its narrow sheet.");

            var packed = Render(1920, $"<w:r>{prefix}{tab}{suffix}</w:r>", out var packedWarnings);
            TestAssert.Equal("Space", packedWarnings.Single(item => item.Id == approximation).Fallback);
            var packedLabels = PortableRenderingTests.ReadPaintedSourceLabels(packed[0], labels);
            TestAssert.True(packedLabels[1][0].Origin.X < 200, "The packed run retains its source text and space fallback.");

            Pdf.PdfPage[] Render(int right, string runs, out List<OoxPdfDiagnostic> diagnostics, int left = 1440,
                bool stored = false)
            {
                const string headerType = """<Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>""";
                const string body = "<w:r><w:t>BodyLabel</w:t></w:r>";
                string header = $"""<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="1800"/></w:tabs></w:pPr>{runs}</w:p>""";
                if (stored) header = $"<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>{header}</w:sdtContent></w:sdt>";
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", headerType + "</Types>", StringComparison.Ordinal),
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = $$"""
                        <Relationships xmlns="{{PackageRelationshipsNamespace}}">
                          <Relationship Id="header" Type="{{RelationshipsNamespace}}/header" Target="header.xml"/>
                        </Relationships>
                        """,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="{{WordprocessingNamespace}}" xmlns:r="{{RelationshipsNamespace}}"><w:body>
                          <w:p><w:pPr>{{Section(1440, 1440)}}</w:pPr>{{body}}</w:p>
                          <w:p>{{body}}</w:p>{{Section(left, right)}}
                        </w:body></w:document>
                        """,
                    ["word/header.xml"] = $$"""
                        <w:hdr xmlns:w="{{WordprocessingNamespace}}">{{header}}</w:hdr>
                        """
                });
                using var package = OoxPackage.Open(input, default);
                diagnostics = [];
                var document = new DocxReader().Read(package, diagnostics.Add, default, mode);
                var pages = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                TestAssert.Equal(2, pages.Length);
                return pages;
            }
        }

        static string Section(int left, int right) => $"""
            <w:sectPr><w:headerReference w:type="default" r:id="header"/>
              <w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/>
              <w:pgMar w:left="{left}" w:right="{right}" w:top="1440" w:bottom="1440" w:header="720"/>
            </w:sectPr>
            """;
    }

}
