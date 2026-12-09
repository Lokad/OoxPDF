using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxLineSpacingInheritanceTests
{
    public static void DocxParagraphSpacingSelectsOneEffectiveUnitAcrossOwners()
    {
        (string? Absolute, string? Lines, string? Auto, double? Expected)[] cases =
        [
            (null, null, null, null), ("0", null, "1", 14), ("4800", null, "true", 14),
            ("4800", "100", "on", 14), (null, "100", "1", 14),
            ("4800", "100", null, 15), ("4800", "100", "0", 15),
            ("4800", "0", "false", 0), ("240", null, "off", 12),
            ("0", null, "0", 0), ("240", "invalid", "0", 12),
            ("0pt", null, "0", 0), ("12pt", null, "off", 12), ("240pt", "100", "on", 14)
        ];
        foreach (var sample in cases)
        foreach (string origin in new[] { "default", "style", "direct" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string attributes = Side("before") + Side("after");
            var source = ReadParagraphSideProbe(attributes, origin, mode, compose: true);
            DocxParagraph[] paragraphs =
            [
                source.BodyElements.OfType<DocxParagraphElement>().ElementAt(1).Paragraph,
                source.Tables.Single().Rows.Single().Cells.Single().Paragraphs.Single(),
                source.HeaderParagraphs.Single()
            ];
            foreach (var paragraph in paragraphs)
            {
                TestAssert.Equal(sample.Expected ?? 0d, paragraph.SpacingBeforePoints);
                // This probe has document paragraph defaults in every origin.
                TestAssert.Equal(sample.Expected ?? 0d, paragraph.SpacingAfterPoints);
                TestAssert.Equal(sample.Absolute, paragraph.Spacing.BeforeValue);
                TestAssert.Equal(sample.Absolute, paragraph.Spacing.AfterValue);
                TestAssert.Equal(sample.Lines, paragraph.Spacing.BeforeLinesValue);
                TestAssert.Equal(sample.Auto, paragraph.Spacing.AfterAutoSpacingValue);
            }
            string Side(string name) =>
                (sample.Absolute is null ? "" : $" w:{name}=\"{sample.Absolute}\"") +
                (sample.Lines is null ? "" : $" w:{name}Lines=\"{sample.Lines}\"") +
                (sample.Auto is null ? "" : $" w:{name}Autospacing=\"{sample.Auto}\"");
        }
    }

    public static void DocxParagraphAutomaticSpacingKeepsOnePageAndVisibleWords()
    {
        foreach (string side in new[] { "before", "after" })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var source = ReadParagraphSideProbe($"w:{side}=\"4800\" w:{side}Autospacing=\"1\"",
                "direct", mode, compose: false);
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var pages = renderer.RenderPagesAsync(source, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Equal(1, pages.Length);
            foreach (string word in new[] { "FIRST", "MIDDLE", "LAST" })
                TestAssert.Equal(word.Length, PortableRenderingTests.ReadPaintedSourceLabel(pages[0], word).Count);
            PdfContentValidator.ValidatePage(pages[0], 0, default);
        }
    }

    public static void DocxParagraphSpacingUsesCompatibilityAndAbstractListOwnership()
    {
        const string word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string automatic = """w:beforeAutospacing="1" w:afterAutospacing="1" """;
        foreach (bool additive in new[] { false, true })
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string body = Paragraph("Opening", 0, 0, opening: true) +
                Paragraph("After", 0, 480) + Paragraph("Before", 240, 0) +
                Paragraph("Same definition first", 0, 0, 1) + Paragraph("Same definition second", 0, 0, 2) +
                Paragraph("Other definition", 0, 0, 3);
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/_rels/document.xml.rels"] = """
                    <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                      <Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                      <Relationship Id="lists" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
                    </Relationships>
                    """,
                ["word/settings.xml"] = $"""
                    <w:settings xmlns:w="{word}"><w:compat>
                      <w:doNotUseHTMLParagraphAutoSpacing w:val="{(additive ? "1" : "0")}"/>
                      <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
                    </w:compat></w:settings>
                    """,
                ["word/numbering.xml"] = $"""
                    <w:numbering xmlns:w="{word}">
                      {Definition(1)}{Definition(2)}
                      <w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num>
                      <w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>
                      <w:num w:numId="3"><w:abstractNumId w:val="2"/></w:num>
                    </w:numbering>
                    """,
                ["word/document.xml"] = $"<w:document xmlns:w=\"{word}\"><w:body>{body}</w:body></w:document>"
            };
            using var input = TestFixtures.CreateZipPackage(parts);
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.ReadDocx(input, mode), new DocxTests.FamilyWidthTextMeasurer(), default);
            var lines = layout.Pages.Single().Items.OfType<DocxTextLineLayout>().ToArray();
            TestAssert.Equal(6, lines.Length);
            TestAssert.Equal(0d, lines[0].AppliedBeforeSpacing!.Value);
            TestAssert.Equal(additive ? 0d : 14d, lines[0].SourceParagraph!.SpacingBeforePoints);
            TestAssert.Equal(additive ? 48d : 36d, lines[1].BaselineY - lines[2].BaselineY);
            TestAssert.Equal(additive ? 12d : 26d, lines[2].BaselineY - lines[3].BaselineY);
            TestAssert.Equal(12d, lines[3].BaselineY - lines[4].BaselineY);
            TestAssert.Equal(additive ? 12d : 26d, lines[4].BaselineY - lines[5].BaselineY);
        }

        static string Paragraph(string text, int before, int after, int? number = null, bool opening = false)
        {
            string list = number is null ? string.Empty : $"<w:numPr><w:numId w:val=\"{number}\"/></w:numPr>";
            string auto = opening ? """w:beforeAutospacing="1" """ : number is null ? string.Empty : automatic;
            return $"""
                <w:p><w:pPr>{list}
                  <w:spacing w:before="{before}" w:after="{after}" w:line="240" w:lineRule="exact" {auto}/>
                </w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>
                """;
        }

        static string Definition(int id) => $"""
            <w:abstractNum w:abstractNumId="{id}"><w:lvl w:ilvl="0">
              <w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>
            </w:lvl></w:abstractNum>
            """;
    }

    public static void DocxInheritedLineUnitSpacingSurvivesLaterAbsoluteSpacing()
    {
        const string lineUnits = """w:beforeLines="100" w:afterLines="100" """;
        const string absolute = """w:before="4800" w:after="240" """;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (var (inherited, direct, before, after) in new[]
        {
            (lineUnits, absolute, 15d, 15d),
            (lineUnits, absolute + """w:beforeLines="0" """, 0d, 15d),
            (lineUnits, absolute + """w:beforeAutospacing="1" """, 14d, 15d),
            ("""w:beforeLines="0" w:afterLines="invalid" """, absolute, 240d, 12d)
        })
        {
            var source = ReadParagraphSideProbe(direct, "direct", mode, compose: true, inheritedStyleAttributes: inherited);
            DocxParagraph[] paragraphs =
            [
                source.BodyElements.OfType<DocxParagraphElement>().ElementAt(1).Paragraph,
                source.Tables.Single().Rows.Single().Cells.Single().Paragraphs.Single(),
                source.HeaderParagraphs.Single()
            ];
            foreach (var paragraph in paragraphs)
            {
                TestAssert.Equal(before, paragraph.SpacingBeforePoints);
                TestAssert.Equal(after, paragraph.SpacingAfterPoints);
            }
        }
    }

    private static DocxDocument ReadParagraphSideProbe(string attributes, string origin,
        OoxPdfDocxMarkupMode mode, bool compose, string? inheritedStyleAttributes = null)
    {
        const string relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
        const string office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        string spacing = "<w:spacing " + attributes + "/>";
        bool hasStyle = origin == "style" || inheritedStyleAttributes is not null;
        string properties = (hasStyle ? "<w:pStyle w:val=\"SideStyle\"/>" : "") + (origin == "direct" ? spacing : "");
        string styleSpacing = inheritedStyleAttributes is not null ? "<w:spacing " + inheritedStyleAttributes + "/>" : spacing;
        string Paragraph(string word, bool styled) => "<w:p><w:pPr>" + (styled ? properties : "") +
            "</w:pPr><w:r><w:t>" + word + "</w:t></w:r></w:p>";
        string body = Paragraph("FIRST", false) + Paragraph("MIDDLE", true) + Paragraph("LAST", false);
        if (compose) body += "<w:tbl><w:tblGrid><w:gridCol w:w=\"6000\"/></w:tblGrid><w:tr><w:tc>" +
            Paragraph("CELL", true) + "</w:tc></w:tr></w:tbl>";
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" +
                (compose ? "<Override PartName=\"/word/header.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>" : "") + "</Types>",
            ["_rels/.rels"] = $"<Relationships xmlns=\"{relationships}\"><Relationship Id=\"main\" Type=\"{office}/officeDocument\" Target=\"word/document.xml\"/></Relationships>",
            ["word/_rels/document.xml.rels"] = $"<Relationships xmlns=\"{relationships}\"><Relationship Id=\"styles\" Type=\"{office}/styles\" Target=\"styles.xml\"/>" +
                (compose ? $"<Relationship Id=\"header\" Type=\"{office}/header\" Target=\"header.xml\"/>" : "") + "</Relationships>",
            ["word/styles.xml"] = $"<w:styles xmlns:w=\"{Word}\"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=\"DejaVu Sans\" w:hAnsi=\"DejaVu Sans\"/><w:sz w:val=\"24\"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:line=\"300\" w:lineRule=\"auto\" {(origin == "default" ? attributes : "")}/></w:pPr></w:pPrDefault></w:docDefaults>" +
                (hasStyle ? "<w:style w:type=\"paragraph\" w:styleId=\"SideStyle\"><w:pPr>" + styleSpacing + "</w:pPr></w:style>" : "") + "</w:styles>",
            ["word/document.xml"] = $"<w:document xmlns:w=\"{Word}\" xmlns:r=\"{office}\"><w:body>{body}<w:sectPr>" +
                (compose ? "<w:headerReference w:type=\"default\" r:id=\"header\"/>" : "") +
                "<w:pgSz w:w=\"12240\" w:h=\"7200\"/><w:pgMar w:top=\"1440\" w:bottom=\"1440\" w:left=\"1440\" w:right=\"1440\"/></w:sectPr></w:body></w:document>"
        };
        if (compose) parts["word/header.xml"] = $"<w:hdr xmlns:w=\"{Word}\">{Paragraph("HEADER", true)}</w:hdr>";
        using var input = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(input, default);
        return new DocxReader().Read(package, null, default, mode);
    }
}
