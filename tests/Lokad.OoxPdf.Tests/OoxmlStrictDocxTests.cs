using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static class OoxmlStrictDocxTests
{
    public static void StrictDocxCommonVocabularyPreservesNamesPrefixesAndMeasures()
    {
        const string xml = """
            <w:document xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main"
              xmlns:r="http://purl.oclc.org/ooxml/officeDocument/relationships"
              xmlns:a="http://purl.oclc.org/ooxml/drawingml/main" xmlns:x="urn:unhandled"
              xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:MustUnderstand="w">
              <w:body><w:p><w:pPr><w:spacing w:after="6pt"/><w:ind w:start="0.5in"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="11pt"/></w:rPr><w:t>Literal 50% and 6pt</w:t></w:r>
              <w:hyperlink r:id="link"/><x:measure x:val="6pt"/></w:p>
              <w:tbl><w:tblPr><w:tblW w:w="50%" w:type="pct"/></w:tblPr>
              <w:tblGrid><w:gridCol w:w="63.5mm"/><w:gridCol w:w="72.05pt"/><w:gridCol w:w="1440"/></w:tblGrid></w:tbl>
              <a:alpha val="63%" x:val="Literal 50%"/><a:latin typeface="Literal 50%"/>
              <mc:AlternateContent><mc:Choice Requires="w"><w:p>Chosen</w:p></mc:Choice><mc:Fallback><w:p>Rejected</w:p></mc:Fallback></mc:AlternateContent>
              </w:body></w:document>
            """;
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        XDocument document = SafeXml.Load(stream, default);
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        TestAssert.Equal(w + "document", document.Root!.Name);
        TestAssert.Equal(w, document.Root.GetNamespaceOfPrefix("w"));
        TestAssert.Equal(OoxNamespaces.RelationshipsNamespace, document.Root.GetNamespaceOfPrefix("r"));
        TestAssert.Equal("120", (string?)document.Descendants(w + "spacing").Single().Attribute(w + "after"));
        TestAssert.Equal("720", (string?)document.Descendants(w + "ind").Single().Attribute(w + "start"));
        TestAssert.Equal("22", (string?)document.Descendants(w + "sz").Single().Attribute(w + "val"));
        TestAssert.Equal("50%", (string?)document.Descendants(w + "tblW").Single().Attribute(w + "w"));
        var gridWidths = document.Descendants(w + "gridCol").Select(column => (string?)column.Attribute(w + "w"));
        TestAssert.True(gridWidths.SequenceEqual(new[] { "3600", "1441", "1440" }),
            "Strict grid dimensions use the existing physical length conversion.");
        TestAssert.Equal("link", (string?)document.Descendants(w + "hyperlink").Single().Attribute(OoxNamespaces.RelationshipsNamespace + "id"));
        TestAssert.Equal("63000", (string?)document.Descendants(OoxNamespaces.DrawingNamespace + "alpha").Single().Attribute("val"));
        TestAssert.Equal("Literal 50%", (string?)document.Descendants(OoxNamespaces.DrawingNamespace + "alpha").Single().Attribute(XName.Get("val", "urn:unhandled")));
        TestAssert.Equal("Literal 50%", (string?)document.Descendants(OoxNamespaces.DrawingNamespace + "latin").Single().Attribute("typeface"));
        TestAssert.Equal("Literal 50% and 6pt", document.Descendants(w + "t").Single().Value);
        TestAssert.Equal("6pt", (string?)document.Descendants(XName.Get("measure", "urn:unhandled")).Single().Attribute(XName.Get("val", "urn:unhandled")));
        TestAssert.True(OoxNamespaces.HasStrictOoxmlOrigin(document), "Dialect provenance must survive normalization.");
        TestAssert.True(!OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document), "Known Strict prefix aliases must remain understood.");
        TestAssert.True(document.Descendants(w + "p").Any(p => p.Value == "Chosen") &&
            document.Descendants(w + "p").All(p => p.Value != "Rejected"), "Strict aliases must resolve before alternate-content selection.");
    }

    public static void StrictDocxMeasuresRetainBoundsCancellationAndTransitionalBytes()
    {
        foreach (string value in new[] { "72pt", "1in", "2.54cm", "25.4mm", "6pc", "6pi" })
        {
            XDocument document = XDocument.Parse($"""<w:pgSz xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" w:w="{value}"/>""");
            OoxStrictDocx.Normalize(document, default);
            TestAssert.Equal("1440", (string?)document.Root!.Attribute(OoxNamespaces.WordprocessingNamespace + "w"));
        }
        XDocument unchanged = XDocument.Parse("""<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body/></w:document>""");
        string before = unchanged.ToString();
        OoxStrictDocx.Normalize(unchanged, default);
        TestAssert.Equal(before, unchanged.ToString());
        TestAssert.True(!OoxNamespaces.HasStrictOoxmlOrigin(unchanged), "Transitional input must retain its origin.");
        using var canceled = new CancellationTokenSource(); canceled.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => OoxStrictDocx.Normalize(unchanged, canceled.Token));
        foreach (string value in new[] { "NaNpt", "99999999999999999999999999999pt" })
        {
            XDocument document = XDocument.Parse($"""<w:pgSz xmlns:w="http://purl.oclc.org/ooxml/wordprocessingml/main" w:w="{value}"/>""");
            TestAssert.Throws<InvalidDataException>(() => OoxStrictDocx.Normalize(document, default));
        }
        XDocument unsupported = XDocument.Parse("""<p:presentation xmlns:p="http://purl.oclc.org/ooxml/presentationml/main"/>""");
        OoxStrictDocx.Normalize(unsupported, default);
        TestAssert.Equal("http://purl.oclc.org/ooxml/presentationml/main", unsupported.Root!.Name.NamespaceName);
    }

    public static void StrictDocxDirectDrawingTextBoxPreservesNativePaint()
    {
        const string strictWord = "http://purl.oclc.org/ooxml/wordprocessingml/main";
        const string strictDrawing = "http://purl.oclc.org/ooxml/drawingml/main";
        const string strictWordDrawing = "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing";
        const string canvas = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas";
        string shapeUri = OoxNamespaces.WordprocessingShapeNamespace.NamespaceName;

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            string transitional = Render(strict: false, mode);
            TestAssert.Equal(transitional, Render(strict: true, mode));
        }

        // A nested shape with the same spelling does not turn its canvas into a supported direct box.
        using var canvasXml = new MemoryStream(Encoding.UTF8.GetBytes(Document(strict: true, canvas)));
        XDocument parsedCanvas = SafeXml.Load(canvasXml, default);
        TestAssert.Equal(0, parsedCanvas.Descendants(OoxNamespaces.WordprocessingShapeNamespace + "wsp").Count());
        TestAssert.Equal(1, parsedCanvas.Descendants(OoxNamespaces.WordprocessingDrawingNamespace + "wsp").Count());

        string Render(bool strict, OoxPdfDocxMarkupMode mode)
        {
            using var stream = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = Document(strict, shapeUri),
            });
            using var package = OoxPackage.Open(stream, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var document = new DocxReader().Read(package, diagnostics.Add, default, mode);
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var page = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry)
                .RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            PortableRenderingTests.ReadPaintedSourceLabel(page, "Box text");
            PortableRenderingTests.ReadPaintedSourceLabel(page, "Following body");
            TestAssert.True(page.Content.Contains("0.2 0.4 0.6 rg", StringComparison.Ordinal),
                "The direct rectangular text box paints its authored backing.");
            TestAssert.Equal(strict, diagnostics.Any(d => d.Id == "OOXML_STRICT_DIALECT"));
            TestAssert.True(!diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_FLOATING_DRAWING"),
                "The direct shape enters the existing supported floating text-box path.");
            return page.Content;
        }

        string Document(bool strict, string uri)
        {
            string shape = """
                <wps:wsp><wps:cNvSpPr txBox="1"/>
                  <wps:spPr>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="336699"/></a:solidFill>
                    <a:ln><a:noFill/></a:ln>
                  </wps:spPr>
                  <wps:txbx><story:txbxContent><w:p><w:r><w:t>Box text</w:t></w:r></w:p></story:txbxContent></wps:txbx>
                  <wps:bodyPr anchor="t" vert="horz" wrap="square"/>
                </wps:wsp>
                """;
            if (uri == canvas)
                shape = "<wp:wpc>" + shape + "</wp:wpc>";
            return $$"""
                <w:document xmlns:w="{{(strict ? strictWord : OoxNamespaces.WordprocessingNamespace.NamespaceName)}}"
                  xmlns:a="{{(strict ? strictDrawing : OoxNamespaces.DrawingNamespace.NamespaceName)}}"
                  xmlns:wp="{{(strict ? strictWordDrawing : OoxNamespaces.WordprocessingDrawingNamespace.NamespaceName)}}"
                  xmlns:wps="{{(strict ? strictWordDrawing : shapeUri)}}"
                  xmlns:story="{{(strict ? "http://schemas.microsoft.com/office/word/2006/wordml" : OoxNamespaces.WordprocessingNamespace.NamespaceName)}}">
                  <w:body><w:p><w:r><w:drawing>
                    <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1"
                      behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
                      <wp:simplePos x="0" y="0"/>
                      <wp:positionH relativeFrom="page"><wp:posOffset>2540000</wp:posOffset></wp:positionH>
                      <wp:positionV relativeFrom="page"><wp:posOffset>1270000</wp:posOffset></wp:positionV>
                      <wp:extent cx="1524000" cy="381000"/>
                      <wp:wrapNone/><wp:docPr id="1" name="Text box"/>
                      <a:graphic><a:graphicData uri="{{uri}}">{{shape}}</a:graphicData></a:graphic>
                    </wp:anchor>
                  </w:drawing></w:r></w:p>
                  <w:p><w:r><w:t>Following body</w:t></w:r></w:p>
                  <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>
                  </w:body>
                </w:document>
                """;
        }
    }

    public static void StrictDocxOfficeCompositionMatchesTransitional()
    {
        string directory = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "Strict"));
        using var metadata = JsonDocument.Parse(File.ReadAllText(Path.Combine(directory, "report-office.json")));
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var outputs = new List<byte[]>();
            foreach (string name in new[] { "report-transitional.docx", "report-strict.docx" })
            {
                string input = Path.Combine(directory, name);
                TestAssert.Equal(metadata.RootElement.GetProperty("FixtureHashes").GetProperty(name).GetString(),
                    Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
                using var output = new MemoryStream();
                using var stream = File.OpenRead(input);
                var diagnostics = new List<OoxPdfDiagnostic>();
                OoxPdfConverter.Convert(stream, output, new OoxPdfOptions
                {
                    InputKind = OoxPdfInputKind.Docx,
                    FontResolver = new PortableRenderingTests.PinnedResolver(mathFont: true),
                    DocxMarkupMode = mode,
                    DocxMarkupGeometryMode = mode == OoxPdfDocxMarkupMode.Final
                        ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                        : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup,
                    DiagnosticSink = diagnostics.Add
                });
                TestAssert.Equal(name.Contains("strict.docx"), diagnostics.Any(d => d.Id == "OOXML_STRICT_DIALECT"));
                TestAssert.True(!diagnostics.Any(d => d.Id == "DOCX_UNSUPPORTED_EQUATION"), "Supported composition math must survive the dialect change.");
                outputs.Add(output.ToArray());
            }
            TestAssert.True(outputs[0].SequenceEqual(outputs[1]), "The Office-authored dialect pair must retain identical supported rendering.");
        }
    }
}
