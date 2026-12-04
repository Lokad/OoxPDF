using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxDiagnosticAdmissionTests
{
    public static void PptxDiagnosticAdmissionSuppressesUnusedMasterFeatures()
    {
        foreach (var feature in new[] {
            ("<a:prstGeom prst=\"wedgeRoundRectCallout\"/>", "PPTX_UNSUPPORTED_CALLOUT"),
            ("<a:prstGeom prst=\"rect\"/><a:effectDag/>", "PPTX_UNSUPPORTED_EFFECT"),
            ("<a:custGeom><a:pathLst><a:path><a:unknownPathCommand/></a:path></a:pathLst></a:custGeom>", "PPTX_UNSUPPORTED_CUSTOM_GEOMETRY") })
        {
            WithParts(master: Shape(feature.Item1), shown: false, check: path =>
            {
                var diagnostics = Convert(path);
                TestAssert.Equal(0, diagnostics.Count);
            });
            WithParts(master: Shape(feature.Item1), shown: true, check: path =>
            {
                var diagnostic = Convert(path).Single(item => item.Id == feature.Item2);
                TestAssert.Equal("/ppt/slideMasters/slideMaster1.xml", diagnostic.PartName);
                TestAssert.Equal(1, diagnostic.SlideIndex);
            });
        }
    }

    public static void PptxDiagnosticAdmissionMatchesGroupedMasterAndLayoutPlaceholders()
    {
        foreach (bool master in new[] { false, true })
        foreach (bool placeholder in new[] { false, true })
        {
            string shape = Shape("<a:prstGeom prst=\"wedgeRoundRectCallout\"/>", placeholder);
            string group = "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"3\" name=\"Group\"/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" + shape + "</p:grpSp>";
            WithParts(master: master ? group : "", layout: master ? "" : group, check: path =>
            {
                var diagnostics = Convert(path);
                if (placeholder) TestAssert.Equal(0, diagnostics.Count);
                else TestAssert.Equal(master ? "/ppt/slideMasters/slideMaster1.xml" : "/ppt/slideLayouts/slideLayout1.xml",
                    diagnostics.Single(item => item.Id == "PPTX_UNSUPPORTED_CALLOUT").PartName);
            });
        }
        // A slide's own placeholder is admitted, including inside a group.
        WithParts(slide: Shape("<a:prstGeom prst=\"wedgeRoundRectCallout\"/>", true), check: path =>
            TestAssert.Equal("/ppt/slides/slide1.xml", Convert(path).Single(item => item.Id == "PPTX_UNSUPPORTED_CALLOUT").PartName));
    }

    public static void PptxDiagnosticAdmissionKeepsMasterMarkupChecksAndCancellation()
    {
        WithParts(shown: false, master: "<x:unsupported xmlns:x=\"urn:public-review-unknown\" xmlns:mc=\"http://schemas.openxmlformats.org/markup-compatibility/2006\" mc:MustUnderstand=\"x\"/>", check: path =>
        {
            var diagnostics = Convert(path);
            TestAssert.True(diagnostics.Any(item => item.Id == "OOXML_MUST_UNDERSTAND" && item.PartName == "/ppt/slideMasters/slideMaster1.xml"),
                "Master XML still supplies consumed inheritance and markup-compatibility warnings.");
        });
        WithParts(master: Shape("<a:prstGeom prst=\"wedgeRoundRectCallout\"/>"), check: path =>
        {
            using var cancellation = new CancellationTokenSource();
            using var input = File.OpenRead(path);
            using var output = new MemoryStream();
            bool observed = false;
            TestAssert.Throws<OperationCanceledException>(() => OoxPdfConverter.Convert(input, output,
                new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, DiagnosticSink = diagnostic => {
                    if (diagnostic.Id == "PPTX_UNSUPPORTED_CALLOUT") { observed = true; cancellation.Cancel(); }
                } }, cancellation.Token));
            TestAssert.True(observed, "Cancellation follows an admitted source-owned diagnostic.");
        });
    }

    public static void PptxDiagnosticAdmissionKeepsOrderedWarningsAndFirstVisibleOwner()
    {
        const string effect = "<a:effectDag/>";
        const string callout = "<a:prstGeom prst=\"wedgeRoundRectCallout\"/>";
        const string custom = "<a:custGeom><a:pathLst><a:path><a:unknownPathCommand/></a:path></a:pathLst></a:custGeom>";
        string group = "<p:grpSp><p:nvGrpSpPr><p:cNvPr id=\"3\" name=\"Group\"/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>" +
            Shape(custom) + "</p:grpSp>";
        (string Id, string? PartName)[] expected =
        [
            ("PPTX_UNSUPPORTED_EFFECT", "/ppt/slideMasters/slideMaster1.xml"),
            ("PPTX_UNSUPPORTED_CALLOUT", "/ppt/slideMasters/slideMaster1.xml"),
            ("PPTX_UNSUPPORTED_GRADIENT_FILL", "/ppt/slideLayouts/slideLayout1.xml"),
            ("PPTX_UNSUPPORTED_CUSTOM_GEOMETRY", "/ppt/slides/slide1.xml")
        ];
        WithParts(master: Shape(callout + effect), layout: Shape("<a:gradFill/>" + effect),
            slide: Shape(callout) + group, check: path =>
            {
                var warnings = Convert(path);
                TestAssert.True(warnings.Select(item => (item.Id, item.PartName)).SequenceEqual(expected),
                    "Each warning should appear once, in part and feature order, including grouped shapes.");
            });
    }

    public static void PptxDiagnosticAdmissionUsesTheEffectivePlaceholderOrientation()
    {
        const string unsupported = "PPTX_UNSUPPORTED_TEXT_ORIENTATION";
        string template = PlaceholderText(" vert=\"futureVert\"", "");
        var direct = RenderWithParts(PlaceholderText(" vert=\"futureVert\"", "Orientation control"));
        var inherited = RenderWithParts(PlaceholderText("", "Orientation control"), layout: template);
        var inheritedFromMaster = RenderWithParts(PlaceholderText("", "Orientation control"),
            layout: PlaceholderText("", ""), master: template);
        var overridden = RenderWithParts(PlaceholderText(" vert=\"HORZ\"", "Orientation control"), layout: template);
        var padded = RenderWithParts(PlaceholderText(" vert=\" &#x9;HORZ&#xD; \"", "Orientation control"), layout: template);
        var unused = RenderWithParts("", layout: template);

        foreach (var item in new[] { direct, inherited, inheritedFromMaster })
        {
            var warning = item.Diagnostics.Single();
            TestAssert.Equal(unsupported, warning.Id);
            TestAssert.Equal("/ppt/slides/slide1.xml", warning.PartName);
            TestAssert.Equal(1, warning.SlideIndex);
            TestAssert.True(direct.Pdf.SequenceEqual(item.Pdf), "Direct and inherited origin must preserve identical visible fallback paint.");
        }
        TestAssert.Equal(0, overridden.Diagnostics.Count);
        TestAssert.Equal(0, padded.Diagnostics.Count);
        TestAssert.Equal(0, unused.Diagnostics.Count);
        TestAssert.True(direct.Pdf.SequenceEqual(overridden.Pdf), "The recognized horizontal override paints the same fallback geometry.");
        TestAssert.True(overridden.Pdf.SequenceEqual(padded.Pdf), "XML token padding preserves the shape orientation and fallback geometry.");

        static string PlaceholderText(string bodyAttributes, string text) => Shape("<a:prstGeom prst=\"rect\"/>", placeholder: true)
            .Replace("</p:sp>", $"<p:txBody><a:bodyPr{bodyAttributes}/><a:p><a:r><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>", StringComparison.Ordinal);
    }

    public static void PptxDiagnosticAdmissionWarnsOnlyForObservedShapeEllipsisFallback()
    {
        const string warningId = "PPTX_UNSUPPORTED_TEXT_OVERFLOW";
        const string vertical = " vert=\"vert\"";
        const string ellipsis = " vertOverflow=\"ellipsis\"";
        const int cropWidth = 368300;
        const int fitWidth = 1587500;

        var direct = RenderWithParts(PlaceholderText(vertical + ellipsis, cropWidth, hasText: true));
        var inherited = RenderWithParts(PlaceholderText("", cropWidth, hasText: true),
            layout: PlaceholderText(vertical + ellipsis, cropWidth));
        var split = RenderWithParts(PlaceholderText(ellipsis, cropWidth, hasText: true),
            layout: PlaceholderText(vertical, cropWidth));
        var padded = RenderWithParts(PlaceholderText("", cropWidth, hasText: true),
            layout: PlaceholderText(vertical + " vertOverflow=\" &#x9;ellipsis&#xD; \"", cropWidth));
        foreach (var item in new[] { direct, inherited, split, padded })
        {
            var warning = item.Diagnostics.Single();
            TestAssert.Equal(warningId, warning.Id);
            TestAssert.Equal("/ppt/slides/slide1.xml", warning.PartName);
            TestAssert.Equal(1, warning.SlideIndex);
            TestAssert.True(direct.Pdf.SequenceEqual(item.Pdf), "The declaration owner must preserve the same cropped text and warning.");
        }

        var fits = RenderWithParts(PlaceholderText(vertical + ellipsis, fitWidth, hasText: true));
        var fitsInherited = RenderWithParts(PlaceholderText("", fitWidth, hasText: true),
            layout: PlaceholderText(vertical + ellipsis, fitWidth));
        var empty = RenderWithParts(PlaceholderText(vertical + ellipsis, cropWidth));
        var clip = RenderWithParts(PlaceholderText(" vertOverflow=\"clip\"", cropWidth, hasText: true),
            layout: PlaceholderText(vertical + ellipsis, cropWidth));
        foreach (var item in new[] { fits, fitsInherited, empty, clip })
            TestAssert.Equal(0, item.Diagnostics.Count);
        TestAssert.True(fits.Pdf.SequenceEqual(fitsInherited.Pdf), "Effective fitting frames must paint identically.");

        static string PlaceholderText(string attributes, int width, bool hasText = false)
        {
            const string words = """
                <a:p><a:r><a:rPr sz="1800"/><a:t>Visible</a:t></a:r></a:p>
                <a:p><a:r><a:rPr sz="1800"/><a:t>Second</a:t></a:r></a:p>
                <a:p><a:r><a:rPr sz="1800"/><a:t>Third</a:t></a:r></a:p>
                """;
            return Shape("<a:prstGeom prst=\"rect\"/>", placeholder: true)
                .Replace("cx=\"1828800\" cy=\"914400\"", FormattableString.Invariant($"cx=\"{width}\" cy=\"2032000\""), StringComparison.Ordinal)
                .Replace("</p:sp>", $"<p:txBody><a:bodyPr lIns=\"0\" rIns=\"0\" tIns=\"0\" bIns=\"0\"{attributes}/>{(hasText ? words : "<a:p/>")}</p:txBody></p:sp>", StringComparison.Ordinal);
        }
    }

    public static void PptxVerticalOverflowTokensIgnoreXmlWhitespace()
    {
        var ordinary = Render("overflow");
        var clipped = Render("clip");
        var ellipsis = Render("ellipsis");
        TestAssert.True(!ordinary.Pdf.SequenceEqual(clipped.Pdf) && !clipped.Pdf.SequenceEqual(ellipsis.Pdf),
            "The frame distinguishes overflow, clipping and ellipsis.");

        foreach (var (token, control) in new[] { ("overflow", ordinary), ("clip", clipped), ("ellipsis", ellipsis) })
        {
            var padded = Render($" &#x9;{token}&#xD; ");
            TestAssert.True(control.Pdf.SequenceEqual(padded.Pdf) && control.Diagnostics.SequenceEqual(padded.Diagnostics),
                "XML whitespace preserves the selected overflow mode and diagnostics.");
        }

        static (byte[] Pdf, List<OoxPdfDiagnostic> Diagnostics) Render(string token) => RenderWithParts(
            Shape("<a:prstGeom prst=\"rect\"/>")
                .Replace("cy=\"914400\"", "cy=\"457200\"", StringComparison.Ordinal)
                .Replace("</p:sp>", $"""
                    <p:txBody><a:bodyPr vertOverflow="{token}" tIns="0" bIns="0"/>
                    <a:p><a:r><a:rPr sz="2400"/><a:t>Visible line</a:t></a:r></a:p>
                    <a:p><a:r><a:rPr sz="2400"/><a:t>Hidden line</a:t></a:r></a:p>
                    </p:txBody></p:sp>
                    """, StringComparison.Ordinal));
    }

    private static (byte[] Pdf, List<OoxPdfDiagnostic> Diagnostics) RenderWithParts(string slide, string layout = "", string master = "")
    {
        using var output = new MemoryStream();
        var diagnostics = new List<OoxPdfDiagnostic>();
        WithParts(slide: slide, layout: layout, master: master, check: path =>
        {
            using var input = File.OpenRead(path);
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions
            {
                InputKind = OoxPdfInputKind.Pptx,
                FontResolver = new PortableRenderingTests.PinnedResolver(),
                DiagnosticSink = diagnostics.Add
            });
        });
        return (output.ToArray(), diagnostics);
    }

    public static void PptxLiveStylesHonorNoFillAndRetainLayoutSource()
    {
        string text = "<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz=\"1800\"><a:noFill/><a:latin typeface=\"Arial\"/></a:rPr><a:t>A</a:t></a:r></a:p></p:txBody>";
        WithParts(slide: Shape("<a:prstGeom prst=\"rect\"/>").Replace("</p:sp>", text + "</p:sp>"), check: path =>
        {
            using var input = File.OpenRead(path);
            OoxPackage package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            var scene = new PptxSceneBuilder().Build(document, package, default);
            var node = scene.Slides[0].SlideNodes.Single();
            string before = node.Source.ToString(SaveOptions.DisableFormatting);
            var spans = PptxSceneTextAgreementTests.ReadXmlSpans(node, document, scene);
            var run = spans.First().SourceRun!;
            TestAssert.Equal(0d, run.Style.Alpha);
            TestAssert.Equal(PptxRenderer.PptxRunTextColorSource.RunNoFill, run.Style.ColorSource);
            TestAssert.Equal("A", run.Text);
            TestAssert.True(spans.Sum(span => span.Run.Width) > 0, "No-fill text still occupies its declared layout advance.");
            var snapshot = PptxRenderer.InspectTextFrameModels(document, package, 0).Single().Paragraphs.Single().Runs.Single();
            TestAssert.Equal("RunNoFill", snapshot.ColorSource);
            var page = new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
            TestAssert.DoesNotContain("BT" + Environment.NewLine, page.Content);
            TestAssert.Equal(before, node.Source.ToString(SaveOptions.DisableFormatting));
        });
    }

    private static List<OoxPdfDiagnostic> Convert(string path)
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        using var input = File.OpenRead(path);
        using var output = new MemoryStream();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind=OoxPdfInputKind.Pptx, DiagnosticSink=diagnostics.Add });
        return diagnostics;
    }

    private static string Shape(string geometry, bool placeholder = false) =>
        "<p:sp><p:nvSpPr><p:cNvPr id=\"2\" name=\"Public control\"/><p:cNvSpPr/><p:nvPr>" +
        (placeholder ? "<p:ph type=\"body\"/>" : "") + "</p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x=\"914400\" y=\"914400\"/><a:ext cx=\"1828800\" cy=\"914400\"/></a:xfrm>" + geometry + "</p:spPr></p:sp>";

    private static void WithParts(Action<string> check, string slide = "", string layout = "", string master = "", bool shown = true)
    {
        string Story(string content) => "<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" showMasterSp=\"" + (shown ? "1" : "0") + "\"><p:cSld><p:spTree>" + content + "</p:spTree></p:cSld></p:sld>";
        string Relationship(string kind, string target) => "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/" + kind + "\" Target=\"" + target + "\"/></Relationships>";
        string types = PptxTests.BasicContentTypes().Replace("</Types>", "<Override PartName=\"/ppt/slideLayouts/slideLayout1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml\"/><Override PartName=\"/ppt/slideMasters/slideMaster1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml\"/></Types>");
        string path = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string,string> {
            ["[Content_Types].xml"]=types,
            ["_rels/.rels"]=PptxTests.PackageRelationship(),
            ["ppt/_rels/presentation.xml.rels"]=PptxTests.PresentationRelationship(),
            ["ppt/presentation.xml"]=PptxTests.BasicPresentation(),
            ["ppt/slides/slide1.xml"]=Story(slide),
            ["ppt/slides/_rels/slide1.xml.rels"]=Relationship("slideLayout","../slideLayouts/slideLayout1.xml"),
            ["ppt/slideLayouts/slideLayout1.xml"]=Story(layout),
            ["ppt/slideLayouts/_rels/slideLayout1.xml.rels"]=Relationship("slideMaster","../slideMasters/slideMaster1.xml"),
            ["ppt/slideMasters/slideMaster1.xml"]=Story(master)
        });
        try { check(path); } finally { File.Delete(path); }
    }
}
