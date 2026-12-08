using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxTabCascadeTests
{
    public static void DocxTabCascadeAddsAcrossDefaultsStylesAndDirectProperties()
    {
        foreach (string kind in new[] { "defaults-add", "style-add", "direct-add" })
        {
            var paragraph = Owner(Read(kind, false));
            TestAssert.Equal("90,180,270", string.Join(",", paragraph.TabStops.OrderBy(tab => tab.PositionPoints).Select(tab => tab.PositionPoints)));
            TestAssert.Equal(12d, paragraph.SpacingBeforePoints);
            TestAssert.Equal(DocxTextAlignment.Left, paragraph.Alignment);
        }
    }

    public static void DocxTabCascadeClearsAndReplacesOnlyAddressedPositions()
    {
        var cleared = Owner(Read("clear-one", false));
        TestAssert.True(cleared.TabStops.Any(tab => tab.PositionPoints == 90d && tab.Value == "clear"),
            "The clear declaration remains inspectable after removing its inherited positioning stop.");
        TestAssert.True(cleared.TabStops.Count(tab => tab.PositionPoints is 180d or 270d && tab.Value == "left") == 2,
            "Clearing one stop preserves the other inherited stops.");
        var replaced = Owner(Read("override-one", false));
        TestAssert.Equal(3, replaced.TabStops.Count);
        TestAssert.Equal("center", replaced.TabStops.Single(tab => tab.PositionPoints == 180d).Value);
        var retained = replaced.TabStops.Single(tab => tab.PositionPoints == 90d);
        TestAssert.Equal("01800", retained.PositionValue);
        TestAssert.Equal("dot", retained.LeaderValue);

        var physical = Owner(Read("physical-clear", false));
        TestAssert.Equal(4, physical.TabStops.Count);
        foreach (var (position, token) in new[] { (-6d, "-6pt"), (90d, "90pt") })
        {
            var clear = physical.TabStops.Single(tab => tab.PositionPoints == position);
            TestAssert.Equal("clear", clear.Value);
            TestAssert.Equal(token, clear.PositionValue);
        }
        TestAssert.True(physical.TabStops.Count(tab => tab.PositionPoints is 180d or 270d && tab.Value == "left") == 2,
            "Physical clear positions leave both other inherited tab stops in place.");
    }

    public static void DocxTabCascadeLayeredSourcesMatchFlattenedPaint()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string container in new[] { "body", "cell", "header" })
        foreach (string kind in new[] { "defaults-add", "style-add", "direct-add", "clear-one", "override-one", "physical-clear", "logical" })
        {
            var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final ?
                OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var layered = renderer.RenderPagesAsync(Read(kind, false, container, mode), null, default).ToBlockingEnumerable().Single();
            var flattened = renderer.RenderPagesAsync(Read(kind, true, container, mode), null, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(flattened.Content, layered.Content);
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(layered, true, includeTextTransforms: true).ToArray();
            TestAssert.Equal("ABCD", string.Concat(shows.Select(show => show.Text)).Replace(" ", "", StringComparison.Ordinal));
            var letters = shows.Where(show => show.Text.Contains('B') || show.Text.Contains('C') || show.Text.Contains('D')).ToArray();
            TestAssert.True(letters.Length != 0 && letters.All(show => show.X >= 72d && show.X < 540d),
                "Every tab field remains present inside its container: " + container + "/" + kind);
        }
    }

    public static void DocxDottedTabLeaderPaintPreservesTextAndTabs()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string container in new[] { "body", "cell", "header" })
        {
            var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var plain = renderer.RenderPagesAsync(Read("style-add", true, container, mode, paintLeader: false), null, default)
                .ToBlockingEnumerable().Single();
            var dotted = renderer.RenderPagesAsync(Read("style-add", true, container, mode), null, default)
                .ToBlockingEnumerable().Single();

            var plainText = DocxCommentsTests.ReadEmbeddedGlyphTextShows(plain, true, includeTextTransforms: true)
                .Select(show => (show.Text, show.Size, show.X, show.Y));
            var dottedText = DocxCommentsTests.ReadEmbeddedGlyphTextShows(dotted, true, includeTextTransforms: true)
                .Select(show => (show.Text, show.Size, show.X, show.Y));
            TestAssert.True(plainText.SequenceEqual(dottedText), $"A tab leader must preserve the text and advances in {container}/{mode}.");
            TestAssert.True(CountDashedStrokes(dotted.Content) == CountDashedStrokes(plain.Content) + 1,
                $"The dotted tab should add one dashed stroke in {container}/{mode}.");
        }
    }

    private static int CountDashedStrokes(string paint) =>
        paint.Split('\n').Count(operation => operation.AsSpan().TrimEnd().EndsWith("] 0 d", StringComparison.Ordinal));

    public static void DocxPlainTabLeadersPaintWithoutChangingTextOrTabStops()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (string alignment in new[] { "left", "center", "right", "decimal" })
        {
            var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var plain = Render(null);
            var plainText = PaintText(plain).ToArray();
            foreach (string kind in new[] { "hyphen", "middleDot", "underscore" })
            {
                var painted = Render(kind);
                TestAssert.True(plainText.SequenceEqual(PaintText(painted)),
                    $"The {kind} leader must preserve source text and field origins for a {alignment} stop.");
                TestAssert.Equal(plain.Annotations.Count, painted.Annotations.Count);
                string color = kind == "underscore" ? "0.753 0 0 rg" : "0.753 0 0 RG";
                TestAssert.Contains(color, painted.Content);
                TestAssert.True(!plain.Content.Contains(color, StringComparison.Ordinal), "Only the leader should use the tab run color.");
                if (kind == "underscore")
                    TestAssert.Equal(painted.Content, Render("heavy").Content);
            }
            TestAssert.Equal(plain.Content, Render("unknown").Content);

            Lokad.OoxPdf.Pdf.PdfPage Render(string? leader) =>
                renderer.RenderPagesAsync(Read("style-add", true, mode: mode, firstLeader: leader,
                    firstTabAlignment: alignment, colorFirstTab: true), null, default).ToBlockingEnumerable().Single();
        }

        static IEnumerable<(string Text, double Size, double X, double Y)> PaintText(Lokad.OoxPdf.Pdf.PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true, includeTextTransforms: true)
                .Select(show => (show.Text, show.Size, show.X, show.Y));
    }

    public static void DocxBlankBodyTabsPaintUnderscoreBandsWithoutAddingText()
    {
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var plain = Render(paintLeader: false);
            var painted = Render(paintLeader: true);
            TestAssert.True(PaintText(plain).SequenceEqual(PaintText(painted)),
                "Blank signature tabs must preserve following text and never add extracted marks.");
            TestAssert.Equal(plain.Annotations.Count, painted.Annotations.Count);
            TestAssert.True(string.Concat(PaintText(painted).Select(show => show.Text)).Contains("End", StringComparison.Ordinal),
                "The following ordinary tab field must keep its visible text.");
            AssertLeaderColor(painted.Content, "0.753 0 0", true);
            AssertLeaderColor(painted.Content, "0 0.502 0", true);
            AssertLeaderColor(painted.Content, "0 0 0.753", false);
            AssertLeaderColor(plain.Content, "0.753 0 0", false);
            AssertLeaderColor(plain.Content, "0 0.502 0", false);
            TestAssert.Equal(Render(paintLeader: false, lastStop: "10000").Content,
                Render(paintLeader: true, lastStop: "10000").Content);

            Lokad.OoxPdf.Pdf.PdfPage Render(bool paintLeader, string lastStop = "9072") =>
                renderer.RenderPagesAsync(Read("blank-underscore", true, mode: mode, paintLeader: paintLeader,
                    lastBlankStop: lastStop), null, default).ToBlockingEnumerable().Single();
        }

        static IEnumerable<(string Text, double X, double Y)> PaintText(Lokad.OoxPdf.Pdf.PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true, includeTextTransforms: true)
                .Select(show => (show.Text, show.X, show.Y));

        static void AssertLeaderColor(string content, string color, bool expected) =>
            TestAssert.Equal(expected, content.Contains(color + " rg", StringComparison.Ordinal) ||
                content.Contains(color + " RG", StringComparison.Ordinal));
    }

    public static void DocxOverwideBodyRightTabWrapsAllProseAndKeepsEarlierLeader()
    {
        string prefix = """
            <w:pPr>
              <w:tabs><w:tab w:val="left" w:leader="dot" w:pos="3000"/><w:tab w:val="right" w:leader="underscore" w:pos="8000"/></w:tabs>
              <w:spacing w:before="0" w:after="0"/><w:jc w:val="both"/>
            </w:pPr>
            <w:r><w:t>Start</w:t></w:r><w:r><w:tab/></w:r><w:r><w:t>middle</w:t></w:r>
            """;
        const string rightTab = """<w:r><w:rPr><w:color w:val="C00000"/></w:rPr><w:tab/></w:r>""";
        string suffix = "then " + string.Concat(Enumerable.Repeat("some words ", 14)) + "to the end";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage fitting = Render("short end", true);
            PdfPage longField = Render(suffix, true);
            PdfPage withoutTab = Render(suffix, false);
            TestAssert.Contains("0.753 0 0 rg", fitting.Content);
            TestAssert.True(!longField.Content.Contains("0.753 0 0 rg", StringComparison.Ordinal),
                "The overwide right field must drop its underscore leader.");
            TestAssert.Equal(1, CountDashedStrokes(longField.Content));
            TestAssert.Equal(withoutTab.Content, longField.Content);
            var shows = DocxCommentsTests.ReadEmbeddedGlyphTextShows(longField, usePageCoordinates: true, honorActualText: true);
            string visible = string.Concat(shows.Select(show => show.Text)).Replace(" ", string.Empty, StringComparison.Ordinal);
            TestAssert.Equal(("Startmiddle" + suffix).Replace(" ", string.Empty, StringComparison.Ordinal), visible);
            TestAssert.True(shows.Select(show => show.Y).Distinct().Count() >= 3, "The overwide field must wrap into body lines.");
            TestAssert.True(diagnostics.All(item => item.Id != "DOCX_CLIPPED_BODY_TEXT"), "The reflowed prose must stay on the sheet.");

            PdfPage Render(string field, bool includeRightTab)
            {
                var parts = new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = $"""
                        <w:document xmlns:w="{OoxNamespaces.WordprocessingNamespace}"><w:body>
                          <w:p>{prefix}{(includeRightTab ? rightTab : string.Empty)}<w:r><w:t>{field}</w:t></w:r></w:p>
                          <w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
                            <w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/>
                          </w:sectPr>
                        </w:body></w:document>
                        """
                };
                using var input = TestFixtures.CreateZipPackage(parts);
                using var package = OoxPackage.Open(input, default);
                var document = new DocxReader().Read(package, diagnostics.Add, default, mode);
                var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, mode == OoxPdfDocxMarkupMode.Final
                    ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
                return renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            }
        }
    }

    public static void DocxTerminalBodyTabLeadersPreserveAlignedTextAndFollowingSoftBreakLine()
    {
        const double left = 72d;
        const double available = 180d;
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(resolver, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            foreach (var (alignment, tabAlignment, stop, softBreak) in new[]
            {
                ("left", "left", 72, false),
                ("distribute", "left", 72, false),
                ("distribute", "right", 144, false),
                ("center", "left", 72, false),
                ("right", "left", 72, false),
                ("center", "left", 72, true),
                ("right", "left", 72, true)
            })
            {
                var dotted = Render("dot");
                var plain = Render("none");
                TestAssert.Equal(1, CountDashedStrokes(dotted.Content));
                TestAssert.Equal(0, CountDashedStrokes(plain.Content));
                var dottedText = PaintText(dotted).ToArray();
                TestAssert.True(dottedText.SequenceEqual(PaintText(plain)),
                    "Adding dots preserves the complete text and its origins.");
                TestAssert.Equal(softBreak ? "NameXY" : "Name",
                    string.Concat(dottedText.Select(show => show.Text)).Replace(" ", "", StringComparison.Ordinal));
                TestAssert.Equal(plain.Annotations.Count, dotted.Annotations.Count);
                double expectedX = left + (alignment switch
                {
                    "center" or "distribute" => (available - stop) / 2d,
                    "right" => available - stop,
                    _ => 0d
                });
                var name = PortableRenderingTests.ReadPaintedSourceLabel(dotted, "Name");
                TestAssert.True(Math.Abs(name[0].Origin.X - expectedX) < .003d,
                    $"The {alignment} paragraph aligns Name using its {stop}pt terminal stop.");

                if (softBreak)
                {
                    var following = PortableRenderingTests.ReadPaintedSourceLabel(dotted, "XY");
                    var untabbed = Render("none", includeTab: false);
                    TestAssert.True(following[0].Origin.Y < name[0].Origin.Y && following.SequenceEqual(
                        PortableRenderingTests.ReadPaintedSourceLabel(untabbed, "XY")),
                        "The terminal tab does not move the next soft-break line in either axis.");
                }

                PdfPage Render(string leader, bool includeTab = true) => renderer.RenderPagesAsync(
                    ReadTerminal(alignment, tabAlignment, stop, leader, softBreak, includeTab, mode), null, default)
                    .ToBlockingEnumerable().Single();
            }

            var overwide = renderer.RenderPagesAsync(
                ReadTerminal("right", "right", 181, "dot", false, true, mode), null, default)
                .ToBlockingEnumerable().Single();
            TestAssert.Equal(0, CountDashedStrokes(overwide.Content));
            TestAssert.Equal("Name", string.Concat(PaintText(overwide).Select(show => show.Text)).Trim());
        }

        static IEnumerable<(string Text, double X, double Y)> PaintText(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, true, includeTextTransforms: true)
                .Select(show => (show.Text, show.X, show.Y));

        static DocxDocument ReadTerminal(string alignment, string tabAlignment, int stop, string leader,
            bool softBreak, bool includeTab, OoxPdfDocxMarkupMode mode)
        {
            string tabs = includeTab ? $"""<w:tabs><w:tab w:val="{tabAlignment}" w:leader="{leader}" w:pos="{stop * 20}"/></w:tabs>""" : "";
            string tab = includeTab ? "<w:tab/>" : "";
            string following = softBreak ? "<w:br/><w:t>XY</w:t>" : "";
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = $"""
                    <w:document xmlns:w="{OoxNamespaces.WordprocessingNamespace}"><w:body>
                      <w:p><w:pPr>{tabs}<w:spacing w:before="0" w:after="0"/>
                        <w:ind w:right="5760"/><w:jc w:val="{alignment}"/></w:pPr>
                        <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>Name</w:t>{tab}{following}</w:r>
                      </w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
                        <w:pgMar w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """
            };
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            return new DocxReader().Read(package, null, default, mode);
        }
    }

    private static DocxParagraph Owner(DocxDocument document) =>
        DocxBlockTraversal.EnumerateSourceParagraphs(document).Distinct<DocxParagraph>(ReferenceEqualityComparer.Instance)
            .Single(paragraph => paragraph.Runs.Any(run => run.Text.Contains('A')));

    private static DocxDocument Read(string kind, bool flattened, string container = "body",
        OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final, bool paintLeader = true, string? firstLeader = "dot",
        string firstTabAlignment = "left", bool colorFirstTab = false, string lastBlankStop = "9072")
    {
        const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        const string rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        string Stop(string position, string alignment = "left", string? leader = null) =>
            $"<w:tab w:pos=\"{position}\" w:val=\"{alignment}\"" + (leader is null || !paintLeader ? "" : $" w:leader=\"{leader}\"") + "/>";
        string baseline = Stop("01800", firstTabAlignment, firstLeader) + Stop("3600");
        string higher = Stop("5400");
        string expected = baseline + higher;
        if (kind == "logical")
        {
            baseline = Stop("1800", "start") + Stop("3600", "END");
            expected = Stop("1800") + Stop("3600", "right") + higher;
        }
        if (kind is "clear-one" or "override-one")
        {
            baseline += Stop("5400");
            higher = kind == "clear-one" ? Stop("1800", "clear") : Stop("+3600", "center");
            expected = kind == "clear-one" ? Stop("3600") + Stop("5400") : Stop("01800", leader: "dot") + higher + Stop("5400");
        }
        if (kind == "physical-clear")
        {
            baseline = Stop("-120") + baseline + Stop("5400");
            higher = Stop("-6pt", "clear") + Stop("90pt", "clear");
            expected = Stop("3600") + Stop("5400");
        }
        const string spacing = "<w:spacing w:before=\"240\"/>";
        string defaults = kind == "defaults-add" ? "<w:docDefaults><w:pPrDefault><w:pPr>" + spacing +
            (flattened ? "" : "<w:tabs>" + baseline + "</w:tabs>") + "</w:pPr></w:pPrDefault></w:docDefaults>" : "";
        string baseTabs = kind == "defaults-add" ? higher : baseline;
        string styles = $"<w:styles xmlns:w=\"{w}\">" + defaults +
            "<w:style w:type=\"paragraph\" w:styleId=\"Base\"><w:name w:val=\"Base\"/><w:pPr>" + spacing +
            "<w:tabs>" + baseTabs + "</w:tabs></w:pPr></w:style>" +
            "<w:style w:type=\"paragraph\" w:styleId=\"Derived\"><w:name w:val=\"Derived\"/><w:basedOn w:val=\"Base\"/><w:pPr><w:tabs>" + higher +
            "</w:tabs></w:pPr></w:style></w:styles>";
        string properties = flattened ? spacing + "<w:tabs>" + expected + "</w:tabs>" : kind switch
        {
            "defaults-add" => "<w:pStyle w:val=\"Base\"/>",
            "style-add" or "logical" => "<w:pStyle w:val=\"Derived\"/>",
            _ => "<w:pStyle w:val=\"Base\"/><w:tabs>" + higher + "</w:tabs>"
        };
        string firstTab = colorFirstTab ? "</w:r><w:r><w:rPr><w:color w:val=\"C00000\"/></w:rPr><w:tab/></w:r><w:r>" : "<w:tab/>";
        string paragraph = "<w:p><w:pPr>" + properties + "</w:pPr><w:r><w:t>A</w:t>" + firstTab +
            "<w:t>B</w:t><w:tab/><w:t>C</w:t><w:tab/><w:t>D</w:t></w:r></w:p>";
        if (kind == "blank-underscore")
        {
            paragraph = "<w:p><w:pPr><w:tabs>" + Stop("2880", "right", "underscore") +
                "<w:tab w:pos=\"3960\" w:val=\"left\" w:leader=\"none\"/>" +
                Stop(lastBlankStop, "right", "underscore") + "</w:tabs></w:pPr>" +
                BlankTab("C00000") + BlankTab("0000C0") + BlankTab("008000") + "</w:p>" +
                "<w:p><w:pPr><w:tabs><w:tab w:pos=\"4000\" w:val=\"left\" w:leader=\"dot\"/>" +
                "<w:tab w:pos=\"8000\" w:val=\"right\" w:leader=\"hyphen\"/>" +
                "</w:tabs></w:pPr><w:r><w:tab/><w:tab/><w:t>End</w:t></w:r></w:p>";
        }

        static string BlankTab(string color) => $"<w:r><w:rPr><w:color w:val=\"{color}\"/><w:sz w:val=\"20\"/></w:rPr><w:tab/></w:r>";
        string body = container switch
        {
            "cell" => "<w:tbl><w:tblPr><w:tblW w:w=\"9360\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"9360\"/></w:tblGrid><w:tr><w:tc>" + paragraph + "</w:tc></w:tr></w:tbl>",
            "header" => "<w:p/>",
            _ => paragraph
        };
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/></Types>",
            ["_rels/.rels"] = $"<Relationships xmlns=\"{rel}\"><Relationship Id=\"main\" Type=\"{r}/officeDocument\" Target=\"word/document.xml\"/></Relationships>",
            ["word/_rels/document.xml.rels"] = $"<Relationships xmlns=\"{rel}\"><Relationship Id=\"styles\" Type=\"{r}/styles\" Target=\"styles.xml\"/>" +
                (container == "header" ? $"<Relationship Id=\"header\" Type=\"{r}/header\" Target=\"header.xml\"/>" : "") + "</Relationships>",
            ["word/styles.xml"] = styles,
            ["word/document.xml"] = $"<w:document xmlns:w=\"{w}\" xmlns:r=\"{r}\"><w:body>" + body + "<w:sectPr>" +
                (container == "header" ? "<w:headerReference w:type=\"default\" r:id=\"header\"/>" : "") +
                "<w:pgSz w:w=\"12240\" w:h=\"15840\"/><w:pgMar w:top=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:right=\"1440\"/></w:sectPr></w:body></w:document>"
        };
        if (container == "header") parts["word/header.xml"] = $"<w:hdr xmlns:w=\"{w}\">{paragraph}</w:hdr>";
        using var stream = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(stream, default);
        return new DocxReader().Read(package, null, default, mode);
    }
}
