using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Pdf;
using static Lokad.OoxPdf.Ooxml.OoxNamespaces;

namespace Lokad.OoxPdf.Tests;

internal static partial class DocxHeaderFooterTests
{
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

            PdfPage[] Render(int height, bool positioned, bool includeRight = true)
            {
                const string types = "<Override PartName=\"/word/header.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>";
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>", types + "</Types>", StringComparison.Ordinal),
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = $$"""
                        <Relationships xmlns="{{PackageRelationshipsNamespace}}">
                          <Relationship Id="header" Type="{{RelationshipsNamespace}}/header" Target="header.xml"/>
                        </Relationships>
                        """,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="{{WordprocessingNamespace}}" xmlns:r="{{RelationshipsNamespace}}"><w:body>
                          {{string.Concat(labels.Select(Paragraph))}}
                          <w:sectPr><w:headerReference w:type="default" r:id="header"/>
                            <w:pgSz w:w="6000" w:h="4800"/><w:pgMar w:top="480" w:bottom="720" w:left="480" w:right="480" w:header="120"/>
                            <w:cols w:num="2" w:space="240"/>
                          </w:sectPr></w:body></w:document>
                        """,
                    ["word/header.xml"] = $$"""
                        <w:hdr xmlns:w="{{WordprocessingNamespace}}">
                          {{Paragraph(header)}}{{Table(480, leftTable)}}{{(includeRight ? Table(3120, rightTable) : "")}}
                        </w:hdr>
                        """
                });
                return renderer.RenderPagesAsync(DocxTests.ReadDocx(input, mode), null, default).ToBlockingEnumerable().ToArray();

                string Table(int x, string text)
                {
                    string anchor = positioned
                        ? $"""<w:tblpPr w:horzAnchor="page" w:vertAnchor="page" w:tblpX="{x}" w:tblpY="480"/>""" : "";
                    const string pageField = """<w:fldSimple w:instr=" PAGE "><w:r><w:t>0</w:t></w:r></w:fldSimple>""";
                    string cell = Paragraph(text);
                    if (text == leftTable)
                        cell = cell.Replace("</w:p>", pageField + "</w:p>", StringComparison.Ordinal);
                    return $"""
                        <w:tbl><w:tblPr>{anchor}<w:tblW w:w="2400" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
                          <w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid>
                          <w:tr><w:trPr><w:trHeight w:val="{height * 20}" w:hRule="exact"/></w:trPr><w:tc>{cell}</w:tc></w:tr>
                        </w:tbl>
                        """;
                }
            }
        }

        static string Paragraph(string text) => $"""
            <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>{text}</w:t></w:r>
            </w:p>
            """;
    }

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
            TestAssert.Equal(noShape.Content, Render(square, top: 100, expectIgnored: true).Content);
            TestAssert.Equal(noShape.Content, Render(square, effectRight: -100, expectIgnored: true).Content);
            TestAssert.Equal(Render(null, bodyInRightMargin: true).Content,
                Render(square, width: 58, top: 65, left: 550, bodyInRightMargin: true, expectIgnored: true).Content);

            PdfPage Render(string? wrap, bool emptyTextBox = false, int width = 150, int top = 26,
                int left = 60, int effectRight = 0, bool bodyInRightMargin = false, bool expectIgnored = false)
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
                          {{Paragraph(labels[0])}}{{Paragraph(labels[1])}}{{Paragraph(labels[2], anchor)}}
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
