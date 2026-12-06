using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxTableKeepContentTests
{
    public static void DocxContinuingTableUsesTheActivePageNoteBoundary()
    {
        const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string relations = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string relationType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (int noteLines in new[] { 0, 5, 8 })
        {
            string reference = noteLines == 0 ? "" : """<w:r><w:footnoteReference w:id="1"/></w:r>""";
            string note = string.Concat(Enumerable.Range(1, noteLines).Select(index => ParagraphXml($"NOTE LINE {index}")));
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = """
                    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                      <Default Extension="xml" ContentType="application/xml"/>
                      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                      <Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>
                    </Types>
                    """,
                ["_rels/.rels"] = $"""<Relationships xmlns="{relations}"><Relationship Id="doc" Type="{relationType}/officeDocument" Target="word/document.xml"/></Relationships>""",
                ["word/_rels/document.xml.rels"] = $"""<Relationships xmlns="{relations}"><Relationship Id="notes" Type="{relationType}/footnotes" Target="footnotes.xml"/></Relationships>""",
                ["word/footnotes.xml"] = $"""<w:footnotes xmlns:w="{word}"><w:footnote w:id="1">{note}</w:footnote></w:footnotes>""",
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{word}}"><w:body>
                      {{ParagraphXml("PRECEDING OWNER", extraRun: reference)}}
                      {{ParagraphXml("PRECEDING SPACE", lineHeight: 2400)}}
                      <w:tbl>
                        <w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="7200"/></w:tblGrid>
                        {{RowXml("ROW ALPHA")}}{{RowXml("ROW BRAVO")}}
                      </w:tbl>
                      {{ParagraphXml("FOLLOWING OWNER")}}
                      <w:sectPr><w:pgSz w:w="12240" w:h="6000"/>
                        <w:pgMar w:top="480" w:bottom="480" w:left="720" w:right="720" w:header="240" w:footer="240" w:gutter="0"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var document = new DocxReader().Read(package, null, default, markupMode: mode);
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(resolver, mode, geometry)
                .RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();

            TestAssert.Equal(2, pages.Length);
            string[] pageText = pages.Select(DocxPageFootnoteNumberingTests.DecodeText).ToArray();
            int alphaPage = noteLines == 0 ? 0 : 1;
            foreach (var (label, page) in new[] { ("ROW ALPHA", alphaPage), ("ROW BRAVO", 1), ("FOLLOWING OWNER", 1) })
            {
                PortableRenderingTests.ReadPaintedSourceLabel(pages[page], label);
                TestAssert.DoesNotContain(label, pageText[1 - page]);
            }
            if (noteLines != 0)
            {
                string noteText = string.Join(" ", Enumerable.Range(1, noteLines).Select(index => $"NOTE LINE {index}"));
                PortableRenderingTests.ReadPaintedSourceLabel(pages[0], noteText);
                TestAssert.DoesNotContain("NOTE LINE", pageText[1]);
            }
        }

        static string ParagraphXml(string text, int lineHeight = 240, string extraRun = "") => $"""
            <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="{lineHeight}" w:lineRule="exact"/></w:pPr>
              <w:r><w:t>{text}</w:t></w:r>{extraRun}
            </w:p>
            """;
        static string RowXml(string text) => $"""
            <w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="2100" w:hRule="exact"/></w:trPr>
              <w:tc><w:tcPr><w:tcW w:w="7200" w:type="dxa"/></w:tcPr>{ParagraphXml(text)}</w:tc>
            </w:tr>
            """;
    }

    public static void DocxDeclaredBodyRowsHonorFirstCellKeepNext()
    {
        const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string relations = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string relationType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string owner in new[] { "inherited", "direct", "chain", "right", "later", "disabled", "oversized", "oversized-chain", "oversized-off" })
        {
            string first = owner switch
            {
                "inherited" => """<w:pStyle w:val="KeptRow"/>""",
                "direct" or "chain" or "oversized" or "oversized-chain" => "<w:keepNext/>",
                _ => """<w:pStyle w:val="KeptRow"/><w:keepNext w:val="0"/>"""
            };
            bool chain = owner is "chain" or "oversized-chain";
            bool oversized = owner.StartsWith("oversized", StringComparison.Ordinal);
            string middleRow = chain
                ? Row(oversized ? 1600 : 400, "atLeast", Paragraph("MIDDLE ROW", "<w:keepNext/>"), Paragraph("MIDDLE PEER")) : "";
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = """
                    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                      <Default Extension="xml" ContentType="application/xml"/>
                      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                      <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
                    </Types>
                    """,
                ["_rels/.rels"] = $"""<Relationships xmlns="{relations}"><Relationship Id="doc" Type="{relationType}/officeDocument" Target="word/document.xml"/></Relationships>""",
                ["word/_rels/document.xml.rels"] = $"""<Relationships xmlns="{relations}"><Relationship Id="styles" Type="{relationType}/styles" Target="styles.xml"/></Relationships>""",
                ["word/styles.xml"] = $"""
                    <w:styles xmlns:w="{word}"><w:style w:type="paragraph" w:styleId="KeptRow">
                      <w:name w:val="Kept row"/><w:pPr><w:keepNext/></w:pPr>
                    </w:style></w:styles>
                    """,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{word}}"><w:body>
                      {{Paragraph("BODY PREFIX", line: 3320)}}
                      <w:tbl><w:tblPr><w:tblW w:w="6560" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="3280"/><w:gridCol w:w="3280"/></w:tblGrid>
                        {{Row(480, "exact", Paragraph("PRIOR ROW"), Paragraph("PRIOR PEER"))}}
                        {{Row(480, "exact", Paragraph("HEADING", first) +
                            Paragraph("SECOND LABEL", owner == "later" ? "<w:keepNext/>" : ""),
                            Paragraph("RIGHT LABEL", owner == "right" ? "<w:keepNext/>" : ""))}}
                        {{middleRow}}{{Row(oversized ? 8000 : 3600, "atLeast", Paragraph("FOLLOWING ROW"), Paragraph("COMPANION"))}}
                      </w:tbl>
                      <w:sectPr><w:pgSz w:w="8000" w:h="7200"/>
                        <w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720" w:header="0" w:footer="0" w:gutter="0"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var document = new DocxReader().Read(package, null, default, markupMode: mode);
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(resolver, mode, geometry)
                .RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();

            var pageText = pages.Select(DocxPageFootnoteNumberingTests.DecodeText).ToArray();
            int headingPage = owner is "inherited" or "direct" or "chain" or "oversized" or "oversized-chain" ? 1 : 0;
            int followerPage = oversized && headingPage == 1 ? 2 : 1;
            if (!oversized) TestAssert.Equal(2, pages.Length);
            if (chain)
            {
                AssertPaintedOnly("MIDDLE ROW", headingPage);
                AssertPaintedOnly("MIDDLE PEER", headingPage);
            }
            foreach (var (label, page) in new[] { ("PRIOR ROW", 0), ("PRIOR PEER", 0), ("HEADING", headingPage),
                         ("SECOND LABEL", headingPage), ("RIGHT LABEL", headingPage),
                         ("FOLLOWING ROW", followerPage), ("COMPANION", followerPage) })
                AssertPaintedOnly(label, page);

            void AssertPaintedOnly(string label, int ownerPage)
            {
                PortableRenderingTests.ReadPaintedSourceLabel(pages[ownerPage], label);
                for (int i = 0; i < pages.Length; i++)
                    if (i != ownerPage) TestAssert.DoesNotContain(label, pageText[i]);
            }
        }

        static string Paragraph(string text, string properties = "", int line = 240) => $"""
            <w:p><w:pPr>{properties}<w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="exact"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>{text}</w:t></w:r>
            </w:p>
            """;
        static string Row(int height, string rule, string left, string right) => $"""
            <w:tr><w:trPr><w:trHeight w:val="{height}" w:hRule="{rule}"/></w:trPr>
              <w:tc>{left}</w:tc><w:tc>{right}</w:tc>
            </w:tr>
            """;
    }

    public static void DocxLegacyOversizedBodyKeepChainContinuesThroughLinkedTable()
    {
        const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string relations = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string relationType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (compatibility, prefixLinkStart, linksToTable, linkedTailCount, splitsTable, keepsTail) in new[]
        {
            (11, 1, true, 6, true, false), (11, 1, true, 3, true, false),
            (15, 1, true, 6, false, true), (11, 1, false, 6, false, true),
            (11, 4, true, 6, false, true)
        })
        {
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = """
                    <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                      <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                      <Default Extension="xml" ContentType="application/xml"/>
                      <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                      <Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>
                    </Types>
                    """,
                ["_rels/.rels"] = $"""<Relationships xmlns="{relations}"><Relationship Id="doc" Type="{relationType}/officeDocument" Target="word/document.xml"/></Relationships>""",
                ["word/_rels/document.xml.rels"] = $"""<Relationships xmlns="{relations}"><Relationship Id="settings" Type="{relationType}/settings" Target="settings.xml"/></Relationships>""",
                ["word/settings.xml"] = $"""
                    <w:settings xmlns:w="{word}"><w:compat><w:compatSetting w:name="compatibilityMode"
                      w:uri="http://schemas.microsoft.com/office/word" w:val="{compatibility}"/></w:compat></w:settings>
                    """,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="{{word}}"><w:body>
                      {{string.Concat(Enumerable.Range(1, 5).Select(i => Paragraph("PREFIX", i, i >= prefixLinkStart && (i < 5 || linksToTable))))}}
                      <w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
                        {{string.Concat(Enumerable.Range(1, 3).Select(i => $"""
                          <w:tr><w:trPr><w:trHeight w:val="240" w:hRule="exact"/></w:trPr>
                            <w:tc>{Paragraph("ROW", i, true, 240)}</w:tc>
                          </w:tr>
                          """))}}
                      </w:tbl>
                      {{string.Concat(Enumerable.Range(1, 8).Select(i => Paragraph("FOLLOWING", i, i <= linkedTailCount)))}}
                      <w:sectPr><w:pgSz w:w="4800" w:h="2720"/>
                        <w:pgMar w:top="360" w:bottom="360" w:left="360" w:right="360" w:header="0" w:footer="0" w:gutter="0"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var document = new DocxReader().Read(package, null, default, markupMode: mode);
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var pages = new DocxRenderer(resolver, mode, geometry)
                .RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            var pageText = pages.Select(DocxPageFootnoteNumberingTests.DecodeText).ToArray();
            TestAssert.Equal(keepsTail ? 4 : 3, pages.Length);
            for (int i = 1; i <= 5; i++) AssertOnlyPage("PREFIX", i, 0);
            for (int i = 1; i <= 3; i++) AssertOnlyPage("ROW", i, splitsTable && i <= 2 ? 0 : 1);
            for (int i = 1; i <= 8; i++) AssertOnlyPage("FOLLOWING", i,
                keepsTail ? i <= 7 ? 2 : 3 : i <= 6 ? 1 : 2);

            void AssertOnlyPage(string label, int index, int owner)
            {
                string text = $"{label} {index:00}";
                PortableRenderingTests.ReadPaintedSourceLabel(pages[owner], text);
                for (int page = 0; page < pageText.Length; page++)
                    if (page != owner) TestAssert.DoesNotContain(text, pageText[page]);
            }
        }

        static string Paragraph(string label, int index, bool keepNext, int line = 280) => $"""
            <w:p><w:pPr>{(keepNext ? "<w:keepNext/>" : "")}
              <w:spacing w:before="0" w:after="0" w:line="{line}" w:lineRule="exact"/>
            </w:pPr><w:r><w:rPr><w:sz w:val="18"/></w:rPr><w:t>{label} {index:00}</w:t></w:r></w:p>
            """;
    }

    public static void DocxOversizedCellKeepLinesPreservesSourceFrames()
    {
        foreach (var mode in Modes)
        foreach (int count in new[] { 12, 52 })
        foreach (bool prefix in new[] { false, true })
        {
            var ordinary = Paragraph(count, keep: false);
            var kept = Paragraph(count, keep: true);
            var baseline = Layout(Document([ordinary], prefix), mode);
            var actual = Layout(Document([kept], prefix), mode);
            AssertLines(baseline, ordinary, count);
            AssertLines(actual, kept, count);
            TestAssert.Equal(baseline.Pages.Count, actual.Pages.Count);
            TestAssert.True(SourceLines(baseline, ordinary).SequenceEqual(SourceLines(actual, kept)),
                "A cell paragraph's keepLines value must preserve every line's page and geometry.");
            if (count == 52)
                TestAssert.True(actual.Pages.Count >= 3, "Oversized prose flows across enough pages to retain every source line.");
        }
    }

    public static void DocxCellKeepLinesRetainsIndependentWordBoundary()
    {
        if (!OperatingSystem.IsWindows() ||
            !File.Exists(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "calibri.ttf")))
            TestAssert.Skip("Installed Calibri is required for the independent Word table boundary.");

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(null, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var ordinary = Render(null);
            TestAssert.Equal(2, ordinary.Length);
            const string tail = "cell and test bottom page allocation.";
            PortableRenderingTests.ReadPaintedSourceLabel(ordinary[1], tail + " 12");
            string continued = DocxPageFootnoteNumberingTests.DecodeText(ordinary[1]);
            TestAssert.True(continued.TrimStart().StartsWith(tail, StringComparison.Ordinal),
                "The physical continuation opens with the middle-cell paragraph's final line, as in the retained Word PDF.");

            foreach (string property in new[] { "keepLines", "widowControl" })
            foreach (bool enabled in new[] { false, true })
            {
                var authored = Render(property, enabled);
                TestAssert.Equal(ordinary.Length, authored.Length);
                for (int page = 0; page < ordinary.Length; page++)
                    TestAssert.Equal(ordinary[page].Content, authored[page].Content);
            }

            PdfPage[] Render(string? property, bool enabled = false)
            {
                var document = DocxInlineCompositionTests.ReadMutation("docx-ladder-03-table-bottom-slack", mode, false, false,
                    (source, w, _) =>
                    {
                        if (property is null) return;
                        var row = source.Root!.Element(w + "body")!.Element(w + "tbl")!.Elements(w + "tr").ElementAt(10);
                        var properties = row.Elements(w + "tc").ElementAt(1).Element(w + "p")!.Element(w + "pPr")!;
                        properties.AddFirst(new XElement(w + property, new XAttribute(w + "val", enabled ? "1" : "0")));
                    });
                var rules = document.Tables.Single().Rows[10].Cells[1].Paragraphs.Single().KeepRules;
                TestAssert.Equal<bool?>(property == "keepLines" ? enabled : null, rules.KeepLines);
                TestAssert.Equal<bool?>(property == "widowControl" ? enabled : null, rules.WidowControl);
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().ToArray();
            }
        }
    }

    public static void DocxOversizedCellKeepLinesRetainsNeighborsAndCancellation()
    {
        foreach (var mode in Modes)
        {
            var heading = Paragraph(4, keep: true, label: "H");
            var content = Paragraph(52, keep: true);
            var source = Document([heading, content], prefix: true);
            var layout = Layout(source, mode);
            AssertLines(layout, content, 52);
            var headingPages = layout.Pages.Select((page, index) => (page, index)).Where(pair => pair.page.Items
                .OfType<DocxTableRowLayout>().SelectMany(row => row.Cells).SelectMany(cell => cell.TextLines)
                .Any(line => ReferenceEquals(line.SourceParagraph, heading))).ToArray();
            TestAssert.Equal(1, headingPages.Length);
            using var canceled = new CancellationTokenSource(); canceled.Cancel();
            TestAssert.Throws<OperationCanceledException>(() => new DocxLayoutEngine(mode, wordCompatiblePrintScale: 1d)
                .Create(source, new Measurer(), canceled.Token));
        }
    }

    public static void DocxDeclaredKeptRowsRetainTheirAtomicFallback()
    {
        foreach (var mode in Modes)
        foreach (string rule in new[] { "exact", "atLeast", "header" })
        foreach (bool nextOnly in new[] { false, true })
        {
            var paragraph = Paragraph(52, keep: !nextOnly);
            if (nextOnly) paragraph = paragraph with { KeepRules = paragraph.KeepRules with { KeepNext = true } };
            var source = Document([paragraph], prefix: false, declaredRule: rule, cannotSplit: rule != "header" && !nextOnly);
            var layout = Layout(source, mode);
            var row = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).Single();
            if (rule == "header") TestAssert.True(row.IsHeader && row.Height > 180d, "An oversized repeating header retains its existing atomic fallback.");
            else TestAssert.Equal(600d, row.Height);
            TestAssert.Equal(1, row.FragmentCount);
        }
    }

    public static void DocxOversizedDeclaredRowsIgnoreCellKeepLinesAcrossPages()
    {
        foreach (var mode in Modes)
        foreach (string rule in new[] { "exact", "atLeast" })
        {
            var ordinary = Paragraph(52, keep: false);
            var kept = Paragraph(52, keep: true);
            var baseline = Layout(Document([ordinary], prefix: false, declaredRule: rule), mode);
            var actual = Layout(Document([kept], prefix: false, declaredRule: rule), mode);
            TestAssert.True(actual.Pages.Count > 1, "The declared row can continue past a fresh page.");
            TestAssert.Equal(baseline.Pages.Count, actual.Pages.Count);
            AssertLines(actual, kept, 52);
            TestAssert.True(SourceLines(baseline, ordinary).SequenceEqual(SourceLines(actual, kept)),
                "The cell paragraph keep does not change the measured page owners.");
            var declaredHeight = actual.Pages.SelectMany(p => p.Items.OfType<DocxTableRowLayout>()).Sum(row => row.Height);
            var baselineHeight = baseline.Pages.SelectMany(p => p.Items.OfType<DocxTableRowLayout>()).Sum(row => row.Height);
            TestAssert.Equal(baselineHeight, declaredHeight);
            TestAssert.True(rule == "exact" ? Math.Abs(declaredHeight - 600d) < .001d : declaredHeight >= 599.999d,
                "The row fragments honor the authored height rule.");
        }
    }

    public static void DocxUnsplitBodyRowsReportEmittedTextBelowThePage()
    {
        const string diagnosticId = "DOCX_CLIPPED_BODY_TABLE_ROW";
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var geometry in Modes)
        {
            var mode = geometry == OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var renderer = new DocxRenderer(resolver, mode, geometry);
            var diagnostics = new List<OoxPdfDiagnostic>();
            foreach (string rule in new[] { "exact", "atLeast" })
            {
                PdfPage page = Render(52, rule).Single();
                var warning = diagnostics.Single(item => item.Id == diagnosticId);
                TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
                TestAssert.Equal("/word/document.xml", warning.PartName);
                TestAssert.Equal<int?>(1, warning.PageIndex);
                TestAssert.Equal("Clipped", warning.Fallback);
                TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page)
                    .Any(show => show.Y < -show.Size && !string.IsNullOrWhiteSpace(show.Text)),
                    "The affected row actually emits embedded text below the physical page.");

                var shortPage = Render(4, rule).Single();
                TestAssert.True(diagnostics.All(item => item.Id != diagnosticId),
                    "A tall frame with fitting text does not produce the clipping diagnostic.");
                PortableRenderingTests.ReadPaintedSourceLabel(shortPage, "L003");
            }
            var naturalPages = Render(52, null);
            TestAssert.True(diagnostics.All(item => item.Id != diagnosticId),
                "A naturally continued row does not produce the clipping diagnostic.");
            TestAssert.True(naturalPages.Length > 1, "The natural row continues on another page.");
            PortableRenderingTests.ReadPaintedSourceLabel(naturalPages[^1], "L051");

            PdfPage[] Render(int count, string? rule)
            {
                diagnostics.Clear();
                return renderer.RenderPagesAsync(Document([Paragraph(count, keep: true)], prefix: false, declaredRule: rule,
                        cannotSplit: rule is not null),
                    diagnostics.Add, default).ToBlockingEnumerable().ToArray();
            }
        }
    }

    public static void DocxOverheightDeclaredKeptRowStartsOnNextPhysicalPage()
    {
        const string preceding = "BEFORE KEPT TABLE";
        const string rowStart = "ROW PROSE BEGIN";
        const string diagnosticId = "DOCX_CLIPPED_BODY_TABLE_ROW";
        var resolver = new PortableRenderingTests.PinnedResolver();
        string rowText = rowStart + " " + string.Join(" ", Enumerable.Range(0, 360).Select(index => $"TOKEN{index:000}"));

        foreach (var geometry in Modes)
        foreach (string rule in new[] { "exact", "atLeast" })
        {
            var mode = geometry == OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var renderer = new DocxRenderer(resolver, mode, geometry);
            var (actual, diagnostics) = Render(explicitPageBreak: false);
            var (control, controlDiagnostics) = Render(explicitPageBreak: true);

            TestAssert.Equal(2, actual.Length);
            TestAssert.Equal(actual.Length, control.Length);
            var predecessorInk = PortableRenderingTests.ReadPaintedSourceLabel(actual[0], preceding);
            var rowInk = PortableRenderingTests.ReadPaintedSourceLabel(actual[1], rowStart);
            TestAssert.True(Math.Abs(predecessorInk[0].Origin.X - 54d) < .01d &&
                Math.Abs(rowInk[0].Origin.X - 54d) < .01d,
                "The predecessor and the kept row start in column one on their respective physical pages.");
            TestAssert.DoesNotContain(rowStart, DocxPageFootnoteNumberingTests.DecodeText(actual[0]));
            TestAssert.DoesNotContain(preceding, DocxPageFootnoteNumberingTests.DecodeText(actual[1]));
            var warning = diagnostics.Single(item => item.Id == diagnosticId);
            TestAssert.Equal(OoxPdfSeverity.Warning, warning.Severity);
            TestAssert.Equal("/word/document.xml", warning.PartName);
            TestAssert.Equal<int?>(2, warning.PageIndex);
            TestAssert.Equal("Clipped", warning.Fallback);
            for (int page = 0; page < actual.Length; page++) TestAssert.Equal(control[page].Content, actual[page].Content);
            TestAssert.True(controlDiagnostics.SequenceEqual(diagnostics),
                "Automatic page admission preserves the explicit break control's diagnostics.");

            (PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(bool explicitPageBreak)
            {
                var sink = new List<OoxPdfDiagnostic>();
                var document = DocxInlineCompositionTests.ReadMutation("docx-ladder-03-table-bottom-slack", mode, false, false,
                    (xml, w, _) => xml.Root!.Element(w + "body")!.ReplaceNodes(XElement.Parse($$"""
                        <w:body xmlns:w="{{w}}">
                          <w:p><w:r><w:t>{{preceding}}</w:t></w:r></w:p>
                          <w:tbl>
                            <w:tblPr><w:tblW w:w="4800" w:type="dxa"/><w:tblLayout w:type="fixed"/>
                              <w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>
                                <w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>
                            </w:tblPr>
                            <w:tblGrid><w:gridCol w:w="4800"/></w:tblGrid>
                            <w:tr><w:trPr><w:cantSplit/><w:trHeight w:val="18000" w:hRule="{{rule}}"/></w:trPr>
                              <w:tc><w:tcPr><w:tcW w:w="4800" w:type="dxa"/></w:tcPr>
                                <w:p><w:pPr>{{(explicitPageBreak ? "<w:pageBreakBefore/>" : "")}}
                                  <w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>
                                </w:pPr><w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>{{rowText}}</w:t></w:r></w:p>
                              </w:tc>
                            </w:tr>
                          </w:tbl>
                          <w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
                            <w:pgMar w:top="1440" w:bottom="1440" w:left="1080" w:right="1080" w:header="720" w:footer="720"/>
                            <w:cols w:num="2" w:space="480"/>
                          </w:sectPr>
                        </w:body>
                        """).Elements()), diagnosticSink: sink.Add);
                var pages = renderer.RenderPagesAsync(document, sink.Add, default).ToBlockingEnumerable().ToArray();
                return (pages, sink);
            }
        }
    }

    public static void DocxOversizedCellKeepNextPreservesSourceFrames()
    {
        foreach (var mode in Modes)
        foreach (bool prefix in new[] { false, true })
        foreach (bool following in new[] { false, true })
        foreach (bool keepLines in new[] { false, true })
        {
            var paragraph = Paragraph(52, keepLines);
            paragraph = paragraph with { KeepRules = paragraph.KeepRules with { KeepNext = true } };
            var target = Paragraph(4, keep: false, label: "F");
            var source = Document(following ? [paragraph, target] : [paragraph], prefix);
            var layout = Layout(source, mode);
            AssertLines(layout, paragraph, 52);
            if (following) AssertLines(layout, target, 4, "F");
        }
    }

    public static void DocxFittingCellKeepNextPreservesTargetAndPageAdmission()
    {
        foreach (var mode in Modes)
        {
            var paragraph = Paragraph(12, keep: false);
            paragraph = paragraph with { KeepRules = paragraph.KeepRules with { KeepNext = true } };
            var target = Paragraph(4, keep: true, label: "F");
            var layout = Layout(Document([paragraph, target], prefix: true), mode);
            var rows = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).Where(row => row.RowIndex == 1).ToArray();
            TestAssert.Equal(1, rows.Length);
            TestAssert.True(layout.Pages[1].Items.Contains(rows[0]), "A fitting keep group is admitted together after the page boundary.");
            AssertLines(layout, paragraph, 12);
            AssertLines(layout, target, 4, "F");
        }
    }

    public static void DocxFittingCellKeepLinesPreservesSourceBoundaries()
    {
        foreach (var mode in Modes)
        foreach (bool prefix in new[] { false, true })
        {
            var ordinary = "ABC".Select(label => Paragraph(16, false, label.ToString())).ToArray();
            var kept = "ABC".Select(label => Paragraph(16, true, label.ToString())).ToArray();
            var baseline = Layout(Document(ordinary, prefix), mode);
            var actual = Layout(Document(kept, prefix), mode);
            TestAssert.Equal(baseline.Pages.Count, actual.Pages.Count);
            for (int index = 0; index < kept.Length; index++)
            {
                AssertLines(actual, kept[index], 16, "ABC"[index].ToString());
                TestAssert.True(SourceLines(baseline, ordinary[index]).SequenceEqual(SourceLines(actual, kept[index])),
                    "Each cell paragraph keeps its original source lines and physical pages.");
            }
        }
    }

    public static void DocxFittingKeptCellParagraphsPreserveFollowingGroups()
    {
        foreach (var mode in Modes)
        foreach (bool prefix in new[] { false, true })
        {
            var heading = Paragraph(8, false, "H");
            heading = heading with { KeepRules = heading.KeepRules with { KeepNext = true } };
            var target = Paragraph(8, false, "T");
            var following = Paragraph(16, false, "F");
            var layout = Layout(Document([heading, target, following], prefix), mode);
            TestAssert.Equal(prefix ? 3 : 2, layout.Pages.Count);
            AssertLines(layout, heading, 8, "H");
            AssertLines(layout, target, 8, "T");
            AssertLines(layout, following, 16, "F");
            TestAssert.Equal(SourceLines(layout, heading).Last().Page, SourceLines(layout, target).First().Page);
        }
    }

    public static void DocxFittingKeptCellParagraphsRetainUnqualifiedAtomicFallbacks()
    {
        foreach (var mode in Modes)
        foreach (string rule in new[] { "exact", "atLeast", "header" })
        foreach (bool next in new[] { false, true })
        {
            var paragraphs = Enumerable.Range(0, 3).Select(index => Paragraph(16, true, index.ToString())).ToArray();
            if (next)
                for (int index = 0; index < 2; index++)
                    paragraphs[index] = paragraphs[index] with { KeepRules = paragraphs[index].KeepRules with { KeepNext = true } };
            var layout = Layout(Document(paragraphs, false, rule, cannotSplit: rule != "header" && !next), mode);
            var row = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).Single();
            TestAssert.Equal(1, row.FragmentCount);
            TestAssert.True(row.Height > 180d, "Unqualified header and declared-height fallbacks remain explicit; this does not claim visible completeness.");
        }
    }

    public static void DocxUnfitCellKeepNextGroupsPreserveCompleteParagraphs()
    {
        foreach (var mode in Modes)
        foreach (bool prefix in new[] { false, true })
        foreach (int[] counts in new int[][] { [16, 16, 16], [4, 14, 4], [5, 5, 9], [2, 8, 10], [4, 52, 4] })
        {
            var paragraphs = counts.Select((count, index) => Paragraph(count, false, "ABC"[index].ToString())).ToArray();
            for (int index = 0; index < 2; index++)
                paragraphs[index] = paragraphs[index] with { KeepRules = paragraphs[index].KeepRules with { KeepNext = true } };
            var layout = Layout(Document(paragraphs, prefix), mode);
            for (int index = 0; index < paragraphs.Length; index++)
            {
                var paragraph = paragraphs[index];
                AssertLines(layout, paragraph, counts[index], "ABC"[index].ToString());
                if (paragraph.KeepRules.KeepNext == true && counts[index] <= 18)
                    TestAssert.Equal(1, layout.Pages.Count(page => page.Items.OfType<DocxTableRowLayout>()
                        .SelectMany(row => row.Cells).SelectMany(cell => cell.TextLines)
                        .Any(line => ReferenceEquals(line.SourceParagraph, paragraph))));
            }
        }
    }

    public static void DocxCellKeepGroupsRespectEmptyContentAfterHeadersAndPadding()
    {
        foreach (var mode in Modes)
        foreach (int headerLines in new[] { 0, 3 })
        foreach (double padding in new[] { 0d, 15d })
        {
            var paragraphs = Enumerable.Range(0, 3).Select(index => Paragraph(6, true, "ABC"[index].ToString())).ToArray();
            for (int index = 0; index < 2; index++)
                paragraphs[index] = paragraphs[index] with { KeepRules = paragraphs[index].KeepRules with { KeepNext = true } };
            var layout = Layout(Document(paragraphs, false, headerLines: headerLines, verticalPadding: padding), mode);
            TestAssert.Equal(headerLines == 0 && padding == 0d ? 1 : 2, layout.Pages.Count);
            for (int index = 0; index < paragraphs.Length; index++)
                AssertLines(layout, paragraphs[index], 6, "ABC"[index].ToString());
            if (headerLines != 0)
                TestAssert.True(layout.Pages.All(page => page.Items.OfType<DocxTableRowLayout>().Any(row => row.IsHeader)),
                    "Each admitted continuation keeps its persistent header without hiding body source frames.");
        }
    }

    private static void AssertLines(DocxLayout layout, DocxParagraph paragraph, int count, string label = "L")
    {
        var lines = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .SelectMany(row => row.Cells).SelectMany(cell => cell.TextLines)
            .Where(line => ReferenceEquals(line.SourceParagraph, paragraph)).ToArray();
        TestAssert.True(lines.Select(line => line.Text.Trim()).SequenceEqual(Enumerable.Range(0, count).Select(index => label + index.ToString("000"))),
            "Each original line retains its owner and paints exactly once in source order.");
        foreach (var line in lines)
        {
            TestAssert.True(DocxInlineLineGeometry.TryGetOccupiedBounds(line, out double lower, out double upper), "The source line has a complete measured frame.");
            TestAssert.True(lower >= 10d - .001d && upper <= 190d + .001d, "Every admitted source frame stays inside the physical page body.");
        }
    }

    private static IEnumerable<(int Page, string Text, double X, double Baseline, double Width)> SourceLines(
        DocxLayout layout, DocxParagraph paragraph) =>
        layout.Pages.SelectMany((page, index) => page.Items.OfType<DocxTableRowLayout>()
            .SelectMany(row => row.Cells).SelectMany(cell => cell.TextLines)
            .Where(line => ReferenceEquals(line.SourceParagraph, paragraph))
            .Select(line => (index, line.Text, line.X, line.BaselineY, line.Width)));

    private static readonly OoxPdfDocxMarkupGeometryMode[] Modes =
        [OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup];

    private sealed class Measurer : IDocxTextMeasurer, IDocxStaticTextMetricsProvider
    {
        public double MeasureText(DocxTextRun? run, string text, double size) => text.Length * 5d;
        public double MeasureWindowsAscender(DocxTextRun? run, double size) => 8d;
        public double MeasureWindowsDescender(DocxTextRun? run, double size) => 2d;
    }

    private static DocxLayout Layout(DocxDocument source, OoxPdfDocxMarkupGeometryMode mode) =>
        new DocxLayoutEngine(mode, wordCompatiblePrintScale: 1d).Create(source, new Measurer(), default);

    private static DocxParagraph Paragraph(int count, bool keep, string label = "L") =>
        DocxTests.CreateDocxLayoutParagraph(string.Join('\n', Enumerable.Range(0, count).Select(index => label + index.ToString("000"))),
            10d, 10d, keepRules: DocxParagraphKeepRules.Empty with { KeepLines = keep, WidowControl = false });

    private static DocxDocument Document(IReadOnlyList<DocxParagraph> paragraphs, bool prefix, string? declaredRule = null,
        int headerLines = 0, double verticalPadding = 0d, bool cannotSplit = false)
    {
        var cells = new DocxTableCell(paragraphs, null, null, null, null, [],
            DocxTableCellMargins.Empty with { LeftPoints = 0d, RightPoints = 0d, TopPoints = verticalPadding, BottomPoints = verticalPadding });
        var rows = new List<DocxTableRow>();
        if (headerLines != 0)
            rows.Add(new([new DocxTableCell([Paragraph(headerLines, false, "R")], null, null, null, null, [],
                DocxTableCellMargins.Empty with { LeftPoints = 0d, RightPoints = 0d, TopPoints = 0d, BottomPoints = 0d })], null) { IsHeader = true });
        if (prefix) rows.Add(new([new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Prefix")], null, null, null, null, [], DocxTableCellMargins.Empty)], 90d)
            { HeightRuleValue = "exact", CantSplit = true });
        rows.Add(new([cells], declaredRule is null or "header" ? null : 600d)
            { HeightRuleValue = declaredRule == "header" ? null : declaredRule, IsHeader = declaredRule == "header", CantSplit = cannotSplit });
        var table = new DocxTable("fixed", [160d], rows);
        return DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
    }
}
