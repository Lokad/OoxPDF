using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static partial class OoxMarkupCompatibilityTests
{
    private const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private const string Mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";

    public static void IgnorableChartRangeLabelsKeepOnlyOwnedExtensions()
    {
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace c15 = "http://schemas.microsoft.com/office/drawing/2012/chart";
        XDocument document = Load($$"""
            <c:chartSpace xmlns:c="{{c}}" xmlns:c15="{{c15}}" xmlns:mc="{{Mc}}"
                          mc:Ignorable="c15" mc:MustUnderstand="c15">
              <c:ser><c:extLst>
                <c:ext uri="{02D57815-91ED-43CB-92C2-25804820EDAC}">
                  <c15:datalabelsRange><c15:f>Sheet1!$D$1</c15:f><c15:dlblRangeCache>
                    <c:pt idx="0"><c:v>East</c:v></c:pt>
                  </c15:dlblRangeCache><c15:unknown/></c15:datalabelsRange>
                </c:ext>
                <c:ext uri="unrecognized"><c15:datalabelsRange><c15:dlblRangeCache/></c15:datalabelsRange></c:ext>
                <c:ext uri="{CE6537A1-D6FC-4F65-9D91-7224C49458BB}"><c15:showDataLabelsRange val="1"/></c:ext>
              </c:extLst></c:ser>
              <c:dLbls><c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}">
                <c15:showDataLabelsRange val="0"/><c15:wrapper><c15:showDataLabelsRange val="1"/></c15:wrapper>
              </c:ext></c:extLst></c:dLbls>
              <mc:AlternateContent>
                <mc:Choice Requires="c15"><c:v>unknown choice</c:v></mc:Choice>
                <mc:Fallback><c:v>fallback</c:v></mc:Fallback>
              </mc:AlternateContent>
            </c:chartSpace>
            """);

        XElement series = document.Descendants(c + "ser").Single();
        XElement labels = document.Descendants(c + "dLbls").Single();
        XElement? cache = series.Descendants(c15 + "dlblRangeCache").SingleOrDefault();
        XElement? flag = labels.Descendants(c15 + "showDataLabelsRange").SingleOrDefault();
        TestAssert.Equal("East", cache?.Element(c + "pt")?.Element(c + "v")?.Value);
        TestAssert.Equal("0", (string?)flag?.Attribute("val"));
        TestAssert.True(document.Descendants().Where(element => element.Name.Namespace == c15)
            .Select(element => element.Name.LocalName).SequenceEqual(["datalabelsRange", "dlblRangeCache", "showDataLabelsRange"]),
            "The chart reader's supported range, cache and visibility flag survive at their owned paths.");
        TestAssert.Equal("fallback", document.Root!.Element(c + "v")?.Value);
        TestAssert.True(OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document),
            "Owned range-label extensions do not opt into the complete chart extension namespace.");
    }

    public static void IgnorableSvgBlipsKeepOnlyOwnedDrawingLeaves()
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace svg = OoxNamespaces.DrawingSvgNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:a="{{a}}" xmlns:svg="{{svg}}"
                        xmlns:r="{{r}}" mc:Ignorable="svg" mc:MustUnderstand="svg">
              <a:blip>
                <a:extLst>
                  <a:ext uri="first"><svg:svgBlip r:embed="vector"/><svg:unknown/></a:ext>
                  <a:ext uri="second"><svg:svgBlip r:embed="later"/></a:ext>
                  <svg:svgBlip r:embed="misplaced"/>
                </a:extLst>
              </a:blip>
              <a:extLst><a:ext uri="unowned"><svg:svgBlip r:embed="unowned"/></a:ext></a:extLst>
              <mc:AlternateContent>
                <mc:Choice Requires="svg"><w:p>unrecognized choice</w:p></mc:Choice>
                <mc:Fallback><w:p>established fallback</w:p></mc:Fallback>
              </mc:AlternateContent>
            </w:document>
            """);

        TestAssert.Equal("vector", OoxXml.ReadDrawingSvgRelationshipId(document.Descendants(a + "blip").Single(), default));
        TestAssert.True(document.Descendants().Where(element => element.Name.Namespace == svg)
            .Select(element => (string?)element.Attribute(r + "embed")).SequenceEqual(new[] { "vector", "later" }),
            "The SVG exception retains only direct owned image leaves.");
        TestAssert.Equal("established fallback", document.Descendants(XName.Get("p", Word)).Single().Value);
        TestAssert.True(OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document),
            "Reading the owned picture leaf does not opt into an entire extension namespace.");
    }

    public static void SelectedCompatibilityWrappersPreserveOnlyOwnedSvgAndChartRangeLeaves()
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace svg = OoxNamespaces.DrawingSvgNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace c15 = OoxNamespaces.Chart2013Namespace;
        foreach (string wrapper in new[] { "choice", "fallback", "process" })
        {
            string svgLeaf = Wrap("""<svg:svgBlip r:embed="vector"/><svg:unknown/>""");
            string wrongSvgLeaf = Wrap("""<svg:svgBlip r:embed="unowned"/>""");
            string cache = Wrap("""<c15:dlblRangeCache><c:pt idx="0"><c:v>East</c:v></c:pt></c15:dlblRangeCache>""");
            string range = Wrap($"<c15:datalabelsRange>{cache}<c15:unknown/></c15:datalabelsRange>");
            string extension = Wrap($"<c:ext uri=\"{{02D57815-91ED-43CB-92C2-25804820EDAC}}\">{range}</c:ext>");
            string flag = Wrap("""<c15:showDataLabelsRange val="1"/>""");
            XDocument document = Load($$"""
                <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:a="{{a}}" xmlns:svg="{{svg}}"
                            xmlns:r="{{r}}" xmlns:c="{{c}}" xmlns:c15="{{c15}}" xmlns:e="urn:extension"
                            mc:Ignorable="svg c15 e" mc:ProcessContent="e:box">
                  <a:blip><a:extLst><a:ext uri="owned">{{svgLeaf}}</a:ext>{{wrongSvgLeaf}}</a:extLst></a:blip>
                  <c:ser><c:extLst>{{extension}}<c:ext uri="unrecognized">{{range}}</c:ext></c:extLst></c:ser>
                  <c:dLbls><c:extLst><c:ext uri="{CE6537A1-D6FC-4F65-9D91-7224C49458BB}">{{flag}}</c:ext></c:extLst></c:dLbls>
                </w:document>
                """);

            TestAssert.Equal("vector", OoxXml.ReadDrawingSvgRelationshipId(document.Descendants(a + "blip").Single(), default));
            TestAssert.Equal(svg + "svgBlip", document.Descendants().Single(element => element.Name.Namespace == svg).Name);
            TestAssert.Equal("East", OoxXml.ReadChartRangeLabelCache(document.Descendants(c + "ser").Single())?.Value);
            TestAssert.Equal("1", (string?)OoxXml.ReadChartRangeLabelFlag(document.Descendants(c + "dLbls").Single())?.Attribute("val"));
            TestAssert.True(document.Descendants().Where(element => element.Name.Namespace == c15)
                .Select(element => element.Name.LocalName).SequenceEqual(["datalabelsRange", "dlblRangeCache", "showDataLabelsRange"]),
                "Only the chart leaves with the exact projected owners and extension identifiers survive.");
            TestAssert.True(!OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document),
                "Only requirements in the selected branch are evaluated.");

            string Wrap(string content) => wrapper switch
            {
                "choice" => $"<mc:AlternateContent><mc:Choice Requires=\"a c\">{content}</mc:Choice>" +
                    "<mc:Fallback mc:MustUnderstand=\"e\"/></mc:AlternateContent>",
                "fallback" => "<mc:AlternateContent><mc:Choice Requires=\"svg\" mc:MustUnderstand=\"e\"/>" +
                    $"<mc:Fallback>{content}</mc:Fallback></mc:AlternateContent>",
                _ => $"<e:box>{content}</e:box>"
            };
        }
    }

    public static void ChartRangeLabelChoicesRequireExactlyOneOwnedExtension()
    {
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace c15 = OoxNamespaces.Chart2013Namespace;
        const string ownedUri = "{02D57815-91ED-43CB-92C2-25804820EDAC}";
        foreach (var (uri, extra, expected) in new (string, string, string?)[]
                 { (ownedUri, "", "preferred"), (ownedUri, "<c15:futureFeature/>", "fallback"), ("unknown", "", null) })
        {
            XDocument document = Load($$"""
                <c:ser xmlns:c="{{c}}" xmlns:c15="{{c15}}" xmlns:mc="{{Mc}}" mc:Ignorable="c15" mc:MustUnderstand="c15">
                  <c:extLst><c:ext uri="{{uri}}"><mc:AlternateContent>
                    <mc:Choice Requires="c15">{{Range("preferred")}}{{extra}}</mc:Choice>
                    <mc:Fallback>{{Range("fallback")}}</mc:Fallback>
                  </mc:AlternateContent></c:ext></c:extLst>
                </c:ser>
                """);
            TestAssert.Equal(expected, OoxXml.ReadChartRangeLabelCache(document.Root!)?.Value);
            TestAssert.True(OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document),
                "Selecting an owned chart extension preserves the unsupported namespace diagnostic.");
        }

        static string Range(string value) =>
            $"<c15:datalabelsRange><c15:dlblRangeCache><c:pt idx=\"0\"><c:v>{value}</c:v></c:pt></c15:dlblRangeCache></c15:datalabelsRange>";
    }

    public static void IgnorableStaticDocxSvgKeepsFooterVectorPaint()
    {
        const string fixture = "CompositionProbes/composed-static-svg-report";
        var fonts = new PortableRenderingTests.PinnedResolver(mathFont: true);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(fonts, mode, mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var baseline = Render(false);
            var declared = Render(true);
            TestAssert.Equal(2, baseline.Pages.Length);
            TestAssert.Equal(baseline.Pages.Length, declared.Pages.Length);
            for (int page = 0; page < declared.Pages.Length; page++)
            {
                var control = baseline.Pages[page];
                var actual = declared.Pages[page];
                TestAssert.True(actual.Content.Contains("0 0.667 0.4 rg", StringComparison.Ordinal) &&
                    actual.Content.Contains("0.133 0.333 0.8 rg", StringComparison.Ordinal),
                    "Both authored SVG colors still paint in the footer.");
                TestAssert.Equal(control.Content, actual.Content);
                TestAssert.Equal(control.Images.Count, actual.Images.Count);
                TestAssert.True(control.Annotations.SequenceEqual(actual.Annotations), "The inherited declaration preserves navigation.");
            }
            TestAssert.True(baseline.Diagnostics.SequenceEqual(declared.Diagnostics), "The inherited declaration leaves diagnostics unchanged.");

            (Pdf.PdfPage[] Pages, List<OoxPdfDiagnostic> Diagnostics) Render(bool declareIgnorable)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var source = DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, (xml, _, _) =>
                {
                    if (!declareIgnorable) return;
                    var root = xml.Root!;
                    root.SetAttributeValue(XNamespace.Xmlns + "svg", OoxNamespaces.DrawingSvgNamespace.NamespaceName);
                    root.SetAttributeValue(OoxNamespaces.MarkupCompatibilityNamespace + "Ignorable", "svg");
                }, partOverride: "word/footer1.xml", diagnosticSink: diagnostics.Add);
                var pages = renderer.RenderPagesAsync(source, diagnostics.Add, default).ToBlockingEnumerable().ToArray();
                return (pages, diagnostics);
            }
        }
    }

    public static void IgnorableAttributesUseDeclarationScopeAndKeepKnownMetadata()
    {
        XNamespace e = "urn:first";
        XNamespace rebound = "urn:second";
        XNamespace compatibility = Mc;
        XNamespace w14 = OoxNamespaces.Office2010WordNamespace;
        XNamespace w15 = OoxNamespaces.Office2012WordNamespace;
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="{{e}}"
                        xmlns:w14="{{w14}}" xmlns:w15="{{w15}}" mc:Ignorable="e w14 w15 w">
              <w:p xmlns:e="{{rebound}}" xmlns:original="{{e}}" e:token="rebound"
                   original:token="inherited" w:val="keep" xml:space="preserve"
                   w14:paraId="10000001" w15:paraId="10000002" w15:paraIdParent="10000001"
                   w15:done="1" w15:editingToken="drop"/>
              <w:p xmlns:e="{{rebound}}" mc:Ignorable="e" e:token="local-first"/>
              <w:p xmlns:e="{{rebound}}" e:token="local-last" mc:Ignorable="e"
                   mc:MustUnderstand="e"/>
            </w:document>
            """);
        XElement[] paragraphs = document.Descendants(XName.Get("p", Word)).ToArray();
        TestAssert.Equal(3, paragraphs.Length);
        TestAssert.Equal("rebound", (string?)paragraphs[0].Attribute(rebound + "token"));
        TestAssert.Equal("keep", (string?)paragraphs[0].Attribute(XName.Get("val", Word)));
        TestAssert.Equal("preserve", (string?)paragraphs[0].Attribute(XNamespace.Xml + "space"));
        TestAssert.Equal("10000001", (string?)paragraphs[0].Attribute(w14 + "paraId"));
        TestAssert.Equal("10000002", (string?)paragraphs[0].Attribute(w15 + "paraId"));
        TestAssert.Equal("10000001", (string?)paragraphs[0].Attribute(w15 + "paraIdParent"));
        TestAssert.Equal("1", (string?)paragraphs[0].Attribute(w15 + "done"));
        TestAssert.True(paragraphs[0].Attribute(e + "token") is null && paragraphs[0].Attribute(w15 + "editingToken") is null,
            "Remove only ignorable metadata at its declared scope.");
        TestAssert.True(paragraphs.Skip(1).All(p => p.Attribute(rebound + "token") is null),
            "Local declarations apply regardless of attribute order.");
        TestAssert.True(document.Descendants().Attributes().All(a => a.Name.Namespace != compatibility),
            "The processed rules are consumed before the renderer reads the tree.");
        OoxMarkupCompatibility.Normalize(document);
        TestAssert.True(OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document),
            "Consuming the active rule must retain the diagnostic fact.");
    }

    public static void IgnorableAttributesPreserveInlineFractionsAndTheirDiagnostics()
    {
        XNamespace author = "urn:ooxpdf:authoring";
        XNamespace compatibility = Mc;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            var baseline = Render(null);
            string text = DocxPageFootnoteNumberingTests.DecodeText(baseline.Page).Normalize(NormalizationForm.FormKC);
            TestAssert.Contains("Before formula:", text);
            TestAssert.Contains("a+bc", text);
            TestAssert.Contains("Following prose.", text);
            TestAssert.Equal("DOCX_APPROXIMATED_EQUATION", baseline.Diagnostics.Single().Id);

            foreach (string scope in new[] { "inherited", "local", "undeclared" })
            {
                var modified = Render((document, _, math) =>
                {
                    XElement root = document.Root!;
                    root.SetAttributeValue(XNamespace.Xmlns + "author", author.NamespaceName);
                    XElement fraction = root.Descendants(math + "f").Single();
                    fraction.SetAttributeValue(author + "editToken", "17");
                    XElement? declaration = scope == "inherited" ? root : scope == "local" ? fraction : null;
                    declaration?.SetAttributeValue(compatibility + "Ignorable", "author");
                });
                if (scope == "undeclared")
                {
                    TestAssert.Equal("DOCX_UNSUPPORTED_EQUATION", modified.Diagnostics.Single().Id);
                    continue;
                }
                TestAssert.Equal(baseline.Page.Content, modified.Page.Content);
                TestAssert.True(baseline.Diagnostics.SequenceEqual(modified.Diagnostics),
                    "Ignoring authoring metadata must preserve the complete fraction paint and diagnostics.");
            }

            (Pdf.PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(Action<XDocument, XNamespace, XNamespace>? change)
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var document = DocxInlineCompositionTests.ReadMutation("docx-omml-fraction-inline", mode,
                    bookmark: false, split: false, change, diagnosticSink: diagnostics.Add);
                var page = renderer.RenderPagesAsync(document, diagnostics.Add, default).ToBlockingEnumerable().Single();
                return (page, diagnostics);
            }
        }
    }

    public static void ProcessContentUsesDeclarationNamespaceScope()
    {
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="urn:first"
                        mc:Ignorable="e" mc:ProcessContent="e:box">
              <w:body xmlns:e="urn:second" xmlns:original="urn:first">
                <original:box><w:p>Inherited</w:p></original:box>
                <e:box><w:p>Unrecognized wrapper</w:p></e:box>
                <e:box mc:Ignorable="e" mc:ProcessContent="e:box"><w:p>Local</w:p></e:box>
              </w:body>
            </w:document>
            """);
        XElement body = TestAssert.NotNull(document.Root?.Element(XName.Get("body", Word)));
        TestAssert.Equal("InheritedLocal", string.Concat(body.Elements(XName.Get("p", Word)).Select(p => p.Value)));
        TestAssert.Equal(1, body.Elements(XName.Get("box", "urn:second")).Count());
    }

    public static void ProcessContentRequiresIgnorableNamespaceAndPreservesKnownElements()
    {
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="urn:extension"
                        mc:Ignorable="w" mc:ProcessContent="w:p e:box">
              <w:body><w:p>Known</w:p><e:box><w:p>Not ignorable</w:p></e:box></w:body>
            </w:document>
            """);
        XElement body = TestAssert.NotNull(document.Root?.Element(XName.Get("body", Word)));
        TestAssert.Equal("Known", TestAssert.NotNull(body.Element(XName.Get("p", Word))).Value);
        TestAssert.NotNull(body.Element(XName.Get("box", "urn:extension")));
    }

    public static void ProcessContentSupportsNestedAndWildcardDeclarations()
    {
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="urn:extension"
                        mc:Ignorable="e" mc:ProcessContent="e:*">
              <w:body><e:outer><e:inner><w:p>Kept</w:p></e:inner></e:outer></w:body>
            </w:document>
            """);
        TestAssert.Equal("Kept", document.Root?.Element(XName.Get("body", Word))?.Element(XName.Get("p", Word))?.Value);
        TestAssert.Equal(0, document.Descendants().Count(e => e.Name.NamespaceName == "urn:extension"));
    }

    public static void ProcessContentResolvesOnlySelectedAlternateBranch()
    {
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}">
              <mc:AlternateContent>
                <mc:Choice Requires="w" xmlns:e="urn:extension" mc:Ignorable="e" mc:ProcessContent="e:box">
                  <e:box><w:p>Selected</w:p></e:box>
                </mc:Choice>
                <mc:Fallback xmlns:e="urn:extension" mc:MustUnderstand="e"><w:p>Unselected</w:p></mc:Fallback>
              </mc:AlternateContent>
            </w:document>
            """);
        TestAssert.Equal("Selected", document.Root?.Element(XName.Get("p", Word))?.Value);
        TestAssert.True(!OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document), "Unselected demands must not warn.");
    }

    public static void MustUnderstandUsesPrefixListsAndDeclarationScope()
    {
        foreach (string prefixes in new[] { "w", " w\t w\n" })
        {
            XDocument known = Load($$"""<w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" mc:MustUnderstand="{{prefixes}}"/>""");
            TestAssert.True(!OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(known), "Known prefixes should stay quiet.");
        }
        foreach (string prefixes in new[] { "e", "w e", "unresolved" })
        {
            XDocument unknown = Load($$"""<w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="urn:extension" mc:MustUnderstand="{{prefixes}}"/>""");
            TestAssert.True(OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(unknown), "Unknown or unresolved required prefixes should warn.");
        }
        XDocument rebound = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="{{Word}}" mc:MustUnderstand="e">
              <w:body xmlns:e="urn:extension" mc:MustUnderstand="e"/>
            </w:document>
            """);
        TestAssert.True(OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(rebound), "Child declarations use their own prefix binding.");
    }

    public static void MustUnderstandSurvivesRemovedDeclarationCarriers()
    {
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}">
              <mc:AlternateContent>
                <mc:Choice Requires="w" xmlns:e="urn:extension" mc:Ignorable="e" mc:ProcessContent="e:box">
                  <e:box mc:MustUnderstand="e"><w:p>Kept with warning</w:p></e:box>
                </mc:Choice>
              </mc:AlternateContent>
            </w:document>
            """);
        TestAssert.Equal("Kept with warning", document.Root?.Element(XName.Get("p", Word))?.Value);
        TestAssert.True(OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document), "A removed carrier must not erase its active requirement.");
    }

    public static void MustUnderstandInsideIgnoredWrapperDoesNotBecomeActive()
    {
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="urn:extension" mc:Ignorable="e">
              <e:box><w:p mc:MustUnderstand="e">Ignored</w:p></e:box>
            </w:document>
            """);
        TestAssert.Equal(0, document.Descendants(XName.Get("p", Word)).Count());
        TestAssert.True(!OoxMarkupCompatibility.HasUnrecognizedMustUnderstand(document), "Ignored extension descendants are not selected content.");
    }

    public static void ProcessContentRetainsPreferredChartGalleryAnnotation()
    {
        XDocument document = Load($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="urn:extension"
              xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
              xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart"
              mc:Ignorable="e" mc:ProcessContent="e:box">
              <e:box><c:chartSpace><e:box><mc:AlternateContent>
                <mc:Choice Requires="c14"><c14:style val="108"/></mc:Choice>
                <mc:Fallback><c:style val="2"/></mc:Fallback>
              </mc:AlternateContent></e:box></c:chartSpace></e:box>
            </w:document>
            """);
        TestAssert.Equal<int?>(108, OoxMarkupCompatibility.ReadPreferredChartGalleryStyle(document.Root?.Elements().Single()));
        TestAssert.Equal("2", document.Descendants(OoxNamespaces.ChartNamespace + "style").Single().Attribute("val")?.Value);
    }

    public static void CompatibilityNormalizationHonorsCancellationDuringUnwrap()
    {
        XDocument document = XDocument.Parse($$"""
            <w:document xmlns:w="{{Word}}" xmlns:mc="{{Mc}}" xmlns:e="urn:extension"
                        mc:Ignorable="e" mc:ProcessContent="e:box">
              <e:box><w:p>First</w:p></e:box><w:p>Next</w:p>
            </w:document>
            """);
        using var cancellation = new CancellationTokenSource();
        document.Changed += (_, _) => cancellation.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => OoxMarkupCompatibility.Normalize(document, cancellation.Token));
    }

    public static void ProcessContentDocxBodyCellAndHeaderRenderIdentically()
    {
        byte[] Convert(bool wrapped)
        {
            string Run(string text) => Wrap($"<w:r><w:t>{text}</w:t></w:r>", wrapped);
            string Paragraph(string text) => Wrap($"<w:p>{Run(text)}</w:p>", wrapped);
            string declarations = $"xmlns:w=\"{Word}\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" xmlns:mc=\"{Mc}\" xmlns:e=\"urn:extension\" mc:Ignorable=\"e\" mc:ProcessContent=\"e:box\"";
            return Render(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\"><Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/><Default Extension=\"xml\" ContentType=\"application/xml\"/><Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/><Override PartName=\"/word/header1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/></Types>",
                ["_rels/.rels"] = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"r1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/></Relationships>",
                ["word/document.xml"] = $"<w:document {declarations}><w:body>{Paragraph("Body payload")}<w:tbl><w:tblPr><w:tblW w:w=\"4000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"4000\"/></w:tblGrid><w:tr><w:tc>{Paragraph("Cell payload")}</w:tc></w:tr></w:tbl><w:sectPr><w:headerReference w:type=\"default\" r:id=\"header\"/></w:sectPr></w:body></w:document>",
                ["word/_rels/document.xml.rels"] = "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"header\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/header\" Target=\"header1.xml\"/></Relationships>",
                ["word/header1.xml"] = $"<w:hdr {declarations}>{Paragraph("Header payload")}</w:hdr>"
            }, OoxPdfInputKind.Docx);
        }
        byte[] baseline = Convert(false);
        string text = OoxMissingFontTests.ExtractCidMappedText(Encoding.Latin1.GetString(baseline));
        TestAssert.Contains("Body payload", text);
        TestAssert.Contains("Cell payload", text);
        TestAssert.Contains("Header payload", text);
        TestAssert.True(baseline.SequenceEqual(Convert(true)), "Declared wrappers must preserve the entire DOCX PDF, including body, cell and header content.");
    }

    public static void ProcessContentPptxTextboxRendersIdentically()
    {
        byte[] Convert(bool wrapped) => Render(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
            ["_rels/.rels"] = PptxTests.PackageRelationship(),
            ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
            ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
            ["ppt/slides/slide1.xml"] = $$"""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                  xmlns:mc="{{Mc}}" xmlns:e="urn:extension" mc:Ignorable="e" mc:ProcessContent="e:box">
                  <p:cSld><p:spTree>{{Wrap("""
                    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Payload"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="4000000" cy="1000000"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="2000"/><a:t>Visible payload</a:t></a:r></a:p></p:txBody>
                    </p:sp>
                    """, wrapped)}}</p:spTree></p:cSld>
                </p:sld>
                """
        }, OoxPdfInputKind.Pptx);
        byte[] baseline = Convert(false);
        TestAssert.Contains("Visible payload", OoxMissingFontTests.ExtractCidMappedText(Encoding.Latin1.GetString(baseline)));
        TestAssert.True(baseline.SequenceEqual(Convert(true)), "A declared wrapper must preserve the complete textbox PDF.");
    }

    private static XDocument Load(string xml)
    {
        using var stream = new MemoryStream(Encoding.UTF8.GetBytes(xml));
        return SafeXml.Load(stream, CancellationToken.None);
    }

    private static string Wrap(string content, bool wrapped) => wrapped ? $"<e:box>{content}</e:box>" : content;

    private static byte[] Render(Dictionary<string, string> parts, OoxPdfInputKind kind)
    {
        using MemoryStream input = TestFixtures.CreateZipPackage(parts);
        using var output = new MemoryStream();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = kind, FontResolver = new TestFaceFontResolver() });
        return output.ToArray();
    }
}
