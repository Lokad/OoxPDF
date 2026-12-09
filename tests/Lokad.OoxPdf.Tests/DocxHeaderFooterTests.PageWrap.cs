using System.Text;
using System.Text.RegularExpressions;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxHeaderFooterTests
{
    public static void DocxHorizontalHeaderRuleUsesItsPictureLayerWithoutConsumingSpace()
    {
        const string unsupported = "DOCX_UNSUPPORTED_FLOATING_DRAWING";
        const string picture = """
            <w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="2" name="Header bitmap"/>
              <a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
                <pic:pic><pic:blipFill><a:blip r:embed="image"/></pic:blipFill></pic:pic>
              </a:graphicData></a:graphic></wp:inline></w:drawing></w:r>
            """;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage plain = Render(rule: null, picture);
            PdfPage ruleOnly = Render(Rule(behind: false), "");
            PdfPage behind = Render(Rule(behind: true), picture);
            PdfPage ahead = Render(Rule(behind: false), picture);
            TestAssert.Equal(behind.Content, Render(Rule(behind: true), picture, ownerWrapper: "customXml").Content);
            TestAssert.Equal(ahead.Content, Render(Rule(behind: false), picture, ownerWrapper: "sdt").Content);
            foreach (string wrapper in new[] { "smartTag", "customXml" })
            {
                TestAssert.Equal(behind.Content, Render(WrapRule(Rule(behind: true), wrapper), picture).Content);
                TestAssert.Equal(ahead.Content, Render(WrapRule(Rule(behind: false), wrapper), picture).Content);
            }
            TestAssert.Equal(ahead.Content, Render(Rule(behind: false, transform: """rot="+21600000" """), picture).Content);
            TestAssert.Equal(behind.Content, Render(WrapRule(Rule(behind: true, transform: """rot="-21600000" """),
                "smartTag"), picture).Content);
            TestAssert.True(diagnostics.All(item => item.Id != unsupported), "The supported header rules need no warning.");
            TestAssert.Equal(0, ruleOnly.Images.Count);
            _ = ReadStroke(ruleOnly);
            Match back = ReadStroke(behind), front = ReadStroke(ahead);
            TestAssert.Equal(back.Value, front.Value);
            TestAssert.True(back.Index < ImageOffset(behind) && front.Index > ImageOffset(ahead),
                "The anchor's layer determines its paint order against the inline picture.");
            var plainImage = DocxInlineCompositionTests.ReadPictureBounds(plain).Single().Bounds;
            TestAssert.Equal(plainImage, DocxInlineCompositionTests.ReadPictureBounds(behind).Single().Bounds);
            TestAssert.Equal(plainImage, DocxInlineCompositionTests.ReadPictureBounds(ahead).Single().Bounds);
            var body = PortableRenderingTests.ReadPaintedSourceLabel(plain, "Body control");
            TestAssert.True(body.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(behind, "Body control")) &&
                body.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(ahead, "Body control")),
                "The rule occupies no text layout space.");

            foreach (string rejected in new[] { Rule(behind: false, height: 12700), Rule(behind: false, offset: 1270000),
                Rule(behind: false, transform: "rot=\"60000\""), Rule(behind: false, runProperties: "<w:rPr><w:vanish/></w:rPr>") })
            {
                diagnostics.Clear();
                TestAssert.Equal(plain.Content, Render(rejected, picture).Content);
                TestAssert.Equal("/word/header.xml", diagnostics.Single(item => item.Id == unsupported).PartName);
            }

            diagnostics.Clear();
            var hiddenRule = Render(WrapRule(Rule(behind: false), "smartTag"), "", hideParagraphRuns: true);
            TestAssert.True(!hiddenRule.Content.Contains(" m 432 ", StringComparison.Ordinal) &&
                body.SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(hiddenRule, "Body control")),
                "Inherited hidden formatting suppresses the wrapped rule without moving the body label.");
            TestAssert.Equal("/word/header.xml", diagnostics.Single(item => item.Id == unsupported).PartName);

            diagnostics.Clear();
            var bidiRule = Render(Rule(behind: false), "", ownerWrapper: "sdt", bidi: true);
            TestAssert.True(!bidiRule.Content.Contains(" m 432 ", StringComparison.Ordinal),
                "The stored paragraph retains the bidi fallback.");
            TestAssert.Equal("/word/header.xml", diagnostics.Single(item => item.Id == unsupported).PartName);

            PdfPage Render(string? rule, string bitmap, bool hideParagraphRuns = false, string? ownerWrapper = null, bool bidi = false)
            {
                string properties = hideParagraphRuns ? "<w:pPr><w:pStyle w:val=\"HiddenRule\"/></w:pPr>" :
                    bidi ? "<w:pPr><w:bidi/></w:pPr>" : "";
                string paragraph = $"<w:p>{properties}{rule}{bitmap}</w:p>";
                string headerContent = ownerWrapper switch
                {
                    "sdt" => $"<w:sdt><w:sdtContent>{paragraph}</w:sdtContent></w:sdt>",
                    "customXml" => $"<w:customXml w:element=\"ruleOwner\">{paragraph}</w:customXml>",
                    _ => paragraph
                };
                string contents = TestFixtures.DocxContentTypes.Replace("</Types>", """
                    <Override PartName="/word/header.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
                    <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
                    <Default Extension="png" ContentType="image/png"/></Types>
                    """, StringComparison.Ordinal);
                var parts = new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = contents,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = $"""
                        <Relationships xmlns="{PackageRelationshipsNamespace}">
                          <Relationship Id="header" Type="{RelationshipsNamespace}/header" Target="header.xml"/>
                          <Relationship Id="styles" Type="{RelationshipsNamespace}/styles" Target="styles.xml"/>
                        </Relationships>
                        """,
                    ["word/_rels/header.xml.rels"] = $"""
                        <Relationships xmlns="{PackageRelationshipsNamespace}"><Relationship Id="image" Type="{RelationshipsNamespace}/image" Target="media/image.png"/></Relationships>
                        """,
                    ["word/document.xml"] = $"""
                        <w:document xmlns:w="{WordprocessingNamespace}" xmlns:r="{RelationshipsNamespace}"><w:body>
                          <w:p><w:r><w:t>Body control</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="header"/>
                            <w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="2000" w:bottom="1440" w:left="1440" w:right="1440" w:header="480"/>
                          </w:sectPr></w:body></w:document>
                        """,
                    ["word/header.xml"] = $"""
                        <w:hdr xmlns:w="{WordprocessingNamespace}" xmlns:wp="{WordprocessingDrawingNamespace}" xmlns:a="{DrawingNamespace}"
                            xmlns:wps="{WordprocessingShapeNamespace}" xmlns:r="{RelationshipsNamespace}" xmlns:pic="{PictureNamespace}">
                          {headerContent}</w:hdr>
                        """,
                    ["word/styles.xml"] = $"""
                        <w:styles xmlns:w="{WordprocessingNamespace}">
                          <w:style w:type="paragraph" w:styleId="HiddenRule"><w:rPr><w:vanish/></w:rPr></w:style>
                        </w:styles>
                        """
                };
                var bytes = parts.ToDictionary(part => part.Key, part => Encoding.UTF8.GetBytes(part.Value));
                bytes["word/media/image.png"] = TestFixtures.CreateTinyStoredRgbPng();
                using var input = TestFixtures.CreateZipPackage(bytes);
                using var package = OoxPackage.Open(input, default);
                var document = new DocxReader().Read(package, diagnostics.Add, default, mode);
                return renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
            }
        }

        static string WrapRule(string rule, string wrapper) =>
            $"""<w:{wrapper} w:uri="urn:public-probe" w:element="rule">{rule}</w:{wrapper}>""";

        static Match ReadStroke(PdfPage page) => Regex.Matches(page.Content,
            @"(?m)^72 (?<y>[\d.]+) m 432 \k<y> l S\r?$").Cast<Match>().Single();

        static int ImageOffset(PdfPage page) => page.Content.IndexOf('/' + page.Images.Single().ResourceName + " Do", StringComparison.Ordinal);

        static string Rule(bool behind, int height = 0, int offset = 254000, string transform = "", string runProperties = "") => $$"""
            <w:r>{{runProperties}}<w:drawing><wp:anchor behindDoc="{{(behind ? 1 : 0)}}" simplePos="0">
              <wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
              <wp:positionV relativeFrom="paragraph"><wp:posOffset>{{offset}}</wp:posOffset></wp:positionV>
              <wp:extent cx="4572000" cy="{{height}}"/><wp:wrapNone/><wp:docPr id="1" name="Header rule"/>
              <a:graphic><a:graphicData uri="{{WordprocessingShapeNamespace}}"><wps:wsp><wps:cNvCnPr/><wps:spPr>
                <a:xfrm {{transform}}><a:off x="0" y="0"/><a:ext cx="4572000" cy="{{height}}"/></a:xfrm>
                <a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>
                <a:ln w="25400"><a:solidFill><a:srgbClr val="D04020"/></a:solidFill></a:ln>
              </wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic>
            </wp:anchor></w:drawing></w:r>
            """;
    }

    public static void DocxPositionedHeaderTablesClearColumnsAndKeepBodyInkOnTheSheet()
    {
        const string header = "PageHeader", leftTable = "LeftTable", rightTable = "RightTable";
        string[] labels = ["BodyOne", "BodyTwo", "BodyThree"];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var exhausted = Render(195, positioned: true);
            TestAssert.Equal(labels.Length, exhausted.Length);
            var stored = Render(195, positioned: true, storeLeftTable: true);
            TestAssert.True(exhausted.Select(p => p.Content).SequenceEqual(stored.Select(p => p.Content)),
                "The header's stored table keeps both column exclusions and the folios on all three sheets.");
            for (int i = 0; i < exhausted.Length; i++)
            {
                string folio = (i + 1).ToString(System.Globalization.CultureInfo.InvariantCulture);
                var painted = PortableRenderingTests.ReadPaintedSourceLabels(exhausted[i],
                    [header, leftTable, rightTable, labels[i], folio]);
                TestAssert.True(painted[0][0].Origin.Y > painted[1][0].Origin.Y &&
                    painted[1][0].Origin.Y == painted[2][0].Origin.Y &&
                    painted[2][0].Origin.X - painted[1][0].Origin.X == 132 &&
                    painted[4][0].Origin.Y == painted[1][0].Origin.Y,
                    "The header label and both full-width column tables paint in their own frames.");
                TestAssert.True(painted[3].All(glyph => glyph.Ink.Y > 0 && glyph.Ink.Y + glyph.Ink.Height <= 36) &&
                    painted[3][0].Origin.X == 24,
                    "The exhausted frame still admits a visible body line in the first column.");
            }

            var openColumn = Render(195, positioned: true, includeRight: false).Single();
            var beside = PortableRenderingTests.ReadPaintedSourceLabels(openColumn, labels);
            TestAssert.True(beside.All(line => line[0].Origin.X == 156 && line[0].Origin.Y > 150),
                "A blocked first column yields to the unobstructed column on the same sheet.");

            var shortTables = PortableRenderingTests.ReadPaintedSourceLabels(Render(36, positioned: true).Single(),
                [header, leftTable, rightTable, .. labels]);
            TestAssert.True(shortTables[3][0].Origin.Y < 180 && shortTables[4][0].Origin.Y < shortTables[3][0].Origin.Y,
                "A shorter wrap exclusion leaves room for multiple lines in the same column.");
            var ordinary = PortableRenderingTests.ReadPaintedSourceLabels(Render(36, positioned: false).Single(),
                [header, leftTable, rightTable, .. labels]);
            TestAssert.Equal(ordinary[1][0].Origin.X, ordinary[2][0].Origin.X);
            TestAssert.True(ordinary[1][0].Origin.Y > ordinary[2][0].Origin.Y,
                "Ordinary tables continue to occupy the header's flow in source order.");

            PdfPage[] Render(int height, bool positioned, bool includeRight = true, bool storeLeftTable = false)
            {
                string left = Table(480, leftTable, folio: true);
                string story = StaticTableWrapParagraph(header) + (storeLeftTable ? StoreStaticTable(left) : left);
                if (includeRight) story += Table(3120, rightTable, folio: false);
                return RenderStaticTableWrapDocument(renderer, mode, labels, story, header: true);

                string Table(int x, string text, bool folio)
                {
                    string anchor = positioned
                        ? $"""<w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="{x}" w:tblpY="480"/>""" : "";
                    const string pageField = """<w:fldSimple w:instr=" PAGE "><w:r><w:t>0</w:t></w:r></w:fldSimple>""";
                    return StaticTableWrapTable(anchor, 2400, height, StaticTableWrapParagraph(text, folio ? pageField : ""));
                }
            }
        }
    }

    public static void DocxPositionedFooterTablesReserveCoveredColumnsAndLetTextResume()
    {
        const string footer = "OrdinaryFooter", table = "PositionedTable";
        string[] labels = Enumerable.Range(1, 20).Select(i => FormattableString.Invariant($"BodyLine{i:00}")).ToArray();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            string nearBottom = """<w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="480" w:tblpY="2640"/>""";
            PdfPage leftOnly = Render(nearBottom, width: 2400, height: 80, labels).Single();
            var left = PortableRenderingTests.ReadPaintedSourceLabels(leftOnly, [.. labels, table, footer]);
            TestAssert.True(left.Take(9).All(line => line[0].Origin.X == 24) &&
                left.Skip(9).Take(11).All(line => line[0].Origin.X == 156) &&
                left[9][0].Origin.Y == left[0][0].Origin.Y,
                "The left footer table limits its own column and leaves the next column's full frame available.");

            var fullWidth = Render(nearBottom, width: 5040, height: 80, labels);
            TestAssert.Equal(2, fullWidth.Length);
            var stored = Render(nearBottom, width: 5040, height: 80, labels, storeTable: true);
            TestAssert.True(fullWidth.Select(p => p.Content).SequenceEqual(stored.Select(p => p.Content)),
                "The footer's stored table keeps its page-relative exclusion on both sheets.");
            var firstSheet = PortableRenderingTests.ReadPaintedSourceLabels(fullWidth[0], [.. labels[..18], table, footer]);
            PortableRenderingTests.ReadPaintedSourceLabels(fullWidth[1], [.. labels[18..], table, footer]);
            TestAssert.True(firstSheet.Take(9).All(line => line[0].Origin.X == 24) &&
                firstSheet.Skip(9).Take(9).All(line => line[0].Origin.X == 156),
                "A full-width footer connected to the lower edge limits both columns.");
            TestAssert.Equal(left[20][0].Origin, firstSheet[18][0].Origin);
            TestAssert.Equal(left[21][0].Origin, firstSheet[19][0].Origin);

            string midPage = """
                <w:tblpPr w:horzAnchor="page" w:vertAnchor="margin" w:tblpX="480" w:tblpY="720"
                    w:topFromText="200" w:bottomFromText="300"/>
                """;
            string[] shortBody = labels[..4];
            PdfPage middlePage = Render(midPage, 5040, 36, shortBody).Single();
            TestAssert.Equal(middlePage.Content, Render(midPage, 5040, 36, shortBody, storeTable: true).Single().Content);
            var middle = PortableRenderingTests.ReadPaintedSourceLabels(middlePage, [.. shortBody, table, footer]);
            var shiftedFooter = PortableRenderingTests.ReadPaintedSourceLabels(
                Render(midPage, 5040, 36, shortBody, footerDistance: 480).Single(), [.. shortBody, table, footer]);
            TestAssert.True(middle[1][0].Origin.Y > middle[4][0].Origin.Y &&
                middle[2][0].Origin.Y < middle[4][0].Origin.Y - 36,
                "Body text resumes below the middle-of-page footer and its clearance on the same sheet.");
            for (int i = 0; i <= shortBody.Length; i++)
                TestAssert.Equal(middle[i][0].Origin, shiftedFooter[i][0].Origin);
            TestAssert.True(shiftedFooter[5][0].Origin.Y > middle[5][0].Origin.Y,
                "Footer distance moves ordinary footer text while the positioned table retains its margin anchor.");

            PdfPage[] Render(string anchor, int width, int height, string[] body, int footerDistance = 120, bool storeTable = false)
            {
                string tableMarkup = StaticTableWrapTable(anchor, width, height, StaticTableWrapParagraph(table));
                string story = (storeTable ? StoreStaticTable(tableMarkup) : tableMarkup) + StaticTableWrapParagraph(footer);
                return RenderStaticTableWrapDocument(renderer, mode, body, story, header: false, footerDistance);
            }
        }
    }

    private static string StoreStaticTable(string table) =>
        $"<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>{table}</w:sdtContent></w:sdt>";

    private static PdfPage[] RenderStaticTableWrapDocument(DocxRenderer renderer, OoxPdfDocxMarkupMode mode,
        IReadOnlyList<string> labels, string story, bool header, int footerDistance = 120)
    {
        string part = header ? "header" : "footer";
        string root = header ? "hdr" : "ftr";
        string types = $"""<Override PartName="/word/{part}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.{part}+xml"/>""";
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", types + "</Types>", StringComparison.Ordinal),
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/_rels/document.xml.rels"] = $$"""
                <Relationships xmlns="{{PackageRelationshipsNamespace}}">
                  <Relationship Id="staticStory" Type="{{RelationshipsNamespace}}/{{part}}" Target="{{part}}.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = $$"""
                <w:document xmlns:w="{{WordprocessingNamespace}}" xmlns:r="{{RelationshipsNamespace}}"><w:body>
                  {{string.Concat(labels.Select(label => StaticTableWrapParagraph(label)))}}
                  <w:sectPr><w:{{part}}Reference w:type="default" r:id="staticStory"/>
                    <w:pgSz w:w="6000" w:h="4800"/>
                    <w:pgMar w:top="480" w:bottom="720" w:left="480" w:right="480" w:header="120" w:footer="{{footerDistance}}"/>
                    <w:cols w:num="2" w:space="240"/>
                  </w:sectPr></w:body></w:document>
                """,
            [$"word/{part}.xml"] = $"""<w:{root} xmlns:w="{WordprocessingNamespace}">{story}</w:{root}>"""
        });
        return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();
    }

    private static string StaticTableWrapParagraph(string text, string field = "") => $"""
        <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
          <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>{text}</w:t></w:r>{field}
        </w:p>
        """;

    private static string StaticTableWrapTable(string anchor, int width, int height, string content) => $"""
        <w:tbl><w:tblPr>{anchor}<w:tblW w:w="{width}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
          <w:tblGrid><w:gridCol w:w="{width}"/></w:tblGrid>
          <w:tr><w:trPr><w:trHeight w:val="{height * 20}" w:hRule="exact"/></w:trPr><w:tc>{content}</w:tc></w:tr>
        </w:tbl>
        """;

    public static void DocxPageRelativeHeaderRectangleWrapsEarlierTextAndProtectsBodyFrame()
    {
        const string square = "<wp:wrapSquare wrapText=\"bothSides\"/>", topBottom = "<wp:wrapTopAndBottom/>";
        string[] labels = ["HeaderOne", "HeaderTwo", "HeaderThree", "BodyControl"];
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var noShape = Render(null);
            var baseline = PortableRenderingTests.ReadPaintedSourceLabels(noShape, labels);
            var beside = Render(square);
            var below = Render(topBottom);
            TestAssert.Equal(beside.Content, Render(square, emptyTextBox: true).Content);
            TestAssert.Equal(beside.Content, Render(square, storedOwner: true).Content);
            TestAssert.Equal(below.Content, Render(topBottom, storedOwner: true).Content);
            foreach (var (page, side) in new[] { (beside, true), (below, false) })
            {
                var glyphs = PortableRenderingTests.ReadPaintedSourceLabels(page, labels);
                TestAssert.True(page.Content.Contains("60 732 150 34 re f", StringComparison.Ordinal),
                    "The single rectangle paints in its authored physical frame.");
                var headerGlyphs = glyphs.Take(3).SelectMany(line => line);
                TestAssert.True(headerGlyphs.All(glyph => side ? glyph.Ink.X >= 210d - .001d :
                    glyph.Ink.Y + glyph.Ink.Height <= 732d + .001d),
                    "All visible glyph outlines clear the filled rectangle, including paragraphs before the anchor.");
                TestAssert.True(side ? glyphs[3][0].Origin == baseline[3][0].Origin : glyphs[3][0].Origin.Y < glyphs[2][0].Origin.Y &&
                    glyphs[3][0].Origin.Y < baseline[3][0].Origin.Y,
                    "Only the taller header reserves more body space, keeping the body below its final line.");
            }
            TestAssert.Equal(noShape.Content, Render(square, width: 490, expectIgnored: true).Content);
            TestAssert.Equal(noShape.Content, Render(square, width: 490, expectIgnored: true, storedOwner: true).Content);
            TestAssert.Equal(noShape.Content, Render(square, top: 100, expectIgnored: true).Content);
            TestAssert.Equal(noShape.Content, Render(square, effectRight: -100, expectIgnored: true).Content);
            TestAssert.Equal(Render(null, bodyInRightMargin: true).Content,
                Render(square, width: 58, top: 65, left: 550, bodyInRightMargin: true, expectIgnored: true).Content);

            PdfPage Render(string? wrap, bool emptyTextBox = false, int width = 150, int top = 26,
                int left = 60, int effectRight = 0, bool bodyInRightMargin = false, bool expectIgnored = false,
                bool storedOwner = false)
            {
                const string types = "<Override PartName=\"/word/header.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>"
                    + "<Override PartName=\"/word/settings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml\"/>";
                string anchor = wrap is null ? "" : $$"""
                    <w:r><w:drawing><wp:anchor behindDoc="0" simplePos="0">
                      <wp:simplePos x="0" y="0"/>
                      <wp:positionH relativeFrom="page"><wp:posOffset>{{left * 12700}}</wp:posOffset></wp:positionH>
                      <wp:positionV relativeFrom="page"><wp:posOffset>{{top * 12700}}</wp:posOffset></wp:positionV>
                      <wp:extent cx="{{width * 12700}}" cy="431800"/>
                      <wp:effectExtent l="0" t="0" r="{{effectRight * 12700}}" b="0"/>{{wrap}}<wp:docPr id="1" name="Rectangle"/>
                      <a:graphic><a:graphicData uri="{{WordprocessingShapeNamespace}}"><wps:wsp><wps:cNvSpPr/>
                        <wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="C0E0C0"/></a:solidFill><a:ln><a:noFill/></a:ln></wps:spPr>
                        {{(emptyTextBox ? "<wps:txbx><w:txbxContent><w:p/></w:txbxContent></wps:txbx>" : "")}}<wps:bodyPr/>
                      </wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>
                    """;
                string bodyFormatting = bodyInRightMargin
                    ? "<w:ind w:right=\"-1200\"/><w:jc w:val=\"right\"/>" : "";
                string owner = Paragraph(labels[2], anchor);
                if (storedOwner)
                    owner = $"<w:sdt><w:sdtPr><w:richText/></w:sdtPr><w:sdtContent>{owner}</w:sdtContent></w:sdt>";
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", types + "</Types>", StringComparison.Ordinal),
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = $$"""
                        <Relationships xmlns="{{PackageRelationshipsNamespace}}">
                          <Relationship Id="header" Type="{{RelationshipsNamespace}}/header" Target="header.xml"/>
                          <Relationship Id="settings" Type="{{RelationshipsNamespace}}/settings" Target="settings.xml"/>
                        </Relationships>
                        """,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="{{WordprocessingNamespace}}" xmlns:r="{{RelationshipsNamespace}}"><w:body>
                          {{Paragraph(labels[3], formatting: bodyFormatting)}}<w:sectPr><w:headerReference w:type="default" r:id="header"/>
                            <w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:bottom="1440" w:left="1134" w:right="1440" w:header="425"/>
                          </w:sectPr></w:body></w:document>
                        """,
                    ["word/header.xml"] = $$"""
                        <w:hdr xmlns:w="{{WordprocessingNamespace}}" xmlns:wp="{{WordprocessingDrawingNamespace}}" xmlns:a="{{DrawingNamespace}}" xmlns:wps="{{WordprocessingShapeNamespace}}">
                          {{Paragraph(labels[0])}}{{Paragraph(labels[1])}}{{owner}}
                        </w:hdr>
                        """,
                    ["word/settings.xml"] = $$"""
                        <w:settings xmlns:w="{{WordprocessingNamespace}}"><w:compat>
                          <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>
                        </w:compat></w:settings>
                        """
                });
                var diagnostics = new List<OoxPdfDiagnostic>();
                DocxDocument doc = DocxTests.ReadDocx(input, mode);
                PdfPage page = renderer.RenderPagesAsync(doc, diagnostics.Add, default).ToBlockingEnumerable().Single();
                int ignored = diagnostics.Count(diagnostic => diagnostic.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING");
                TestAssert.Equal(expectIgnored ? 1 : 0, ignored);
                return page;
            }
        }

        static string Paragraph(string text, string anchor = "", string formatting = "") => $"""
            <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>{formatting}</w:pPr>
              {anchor}<w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>{text}</w:t></w:r></w:p>
            """;
    }
}
