using System.Buffers.Binary;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxPictureRecoveryTests
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

    public static void PptxPictureRecoverySvgFallbackMatchesItsUsableSource()
    {
        foreach (bool cropped in new[] { false, true })
        {
            byte[] control = ConvertFallback(FallbackParts("svg-only", cropped: cropped), new RecoveryFontResolver(), out var controlDiagnostics);
            TestAssert.Equal(0, controlDiagnostics.Count);
            AssertRedSvgPicture(control);
            foreach (string variant in new[] { "relationship", "missing", "malformed", "payload" })
            {
                byte[] actual = ConvertFallback(FallbackParts(variant, cropped: cropped), new RecoveryFontResolver(), out var diagnostics);
                TestAssert.True(control.AsSpan().SequenceEqual(actual), "An unusable preview preserves the independently usable SVG's complete PDF.");
                var diagnostic = diagnostics.Single();
                TestAssert.Equal(OoxPdfSeverity.Warning, diagnostic.Severity);
                TestAssert.Equal("Embedded SVG", diagnostic.Fallback);
                TestAssert.Equal(1, diagnostic.SlideIndex);
                TestAssert.Equal(variant == "relationship" ? "IMAGE_MISSING_RELATIONSHIP" : variant == "missing" ? "IMAGE_MISSING_PART" : "IMAGE_UNSUPPORTED_FORMAT", diagnostic.Id);
            }
        }
        ConvertFallback(FallbackParts("both-missing"), new RecoveryFontResolver(), out var missing);
        TestAssert.Equal("Ignored", missing.Single().Fallback);
        TestAssert.Equal(OoxPdfSeverity.Error, missing.Single().Severity);
    }

    public static void PptxPictureRecoveryUsesTheSvgExtensionOwnedByThePictureBlip()
    {
        var parts = FallbackParts("missing");
        var slide = XDocument.Parse(Encoding.UTF8.GetString(parts["ppt/slides/slide1.xml"]));
        XElement blip = slide.Descendants(A + "blip").Single();
        blip.Attribute(R + "embed")!.Remove();
        XElement extensions = blip.Element(A + "extLst")!;
        XElement registeredExtension = extensions.Elements(A + "ext").Single();
        XNamespace foreign = "urn:picture-metadata";
        var imageRelationships = XDocument.Parse(Encoding.UTF8.GetString(parts["ppt/slides/_rels/slide1.xml.rels"]));
        imageRelationships.Root!.Add(new XElement(imageRelationships.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "blue"), new XAttribute("Type", R.NamespaceName + "/image"),
            new XAttribute("Target", "../media/blue.svg")));
        parts["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8(imageRelationships.ToString());
        parts["ppt/media/blue.svg"] = TestFixtures.Utf8(
            Encoding.UTF8.GetString(parts["ppt/media/vector.svg"]).Replace("#ff0000", "#0000ff", StringComparison.Ordinal));

        parts["ppt/slides/slide1.xml"] = TestFixtures.Utf8(slide.ToString());
        byte[] authored = ConvertFallback(parts, new RecoveryFontResolver(), out var authoredDiagnostics);
        TestAssert.Equal(0, authoredDiagnostics.Count);
        AssertRedSvgPicture(authored);
        registeredExtension.SetAttributeValue("uri", "{96DAC541-7B7A-43D3-8B79-37D633B846F1}");
        XName svgBlip = registeredExtension.Elements().Single().Name;
        foreach (XElement metadata in new[] {
            new XElement(svgBlip, new XAttribute(R + "embed", "blue")),
            new XElement(svgBlip, new XAttribute(R + "embed", "unresolved")),
            new XElement(foreign + "svgBlip", new XAttribute(R + "embed", "blue")),
            new XElement(foreign + "svgBlip", new XAttribute(R + "embed", "unresolved")),
            new XElement(foreign + "metadata", new XElement(svgBlip, new XAttribute(R + "embed", "blue")))
        })
        {
            var unrelatedExtension = new XElement(A + "ext", new XAttribute("uri", foreign.NamespaceName), metadata);
            extensions.AddFirst(unrelatedExtension);
            parts["ppt/slides/slide1.xml"] = TestFixtures.Utf8(slide.ToString());
            byte[] actual = ConvertFallback(parts, new RecoveryFontResolver(), out var diagnostics);
            TestAssert.Equal(0, diagnostics.Count);
            TestAssert.True(authored.AsSpan().SequenceEqual(actual), "An unrelated extension must leave the authored red picture intact.");
            unrelatedExtension.Remove();
        }

        registeredExtension.Element(svgBlip)!.SetAttributeValue(R + "embed", "unresolved");
        extensions.AddFirst(new XElement(A + "ext", new XAttribute("uri", "legacy"),
            new XElement(svgBlip, new XAttribute(R + "embed", "svg"))));
        parts["ppt/slides/slide1.xml"] = TestFixtures.Utf8(slide.ToString());
        byte[] missing = ConvertFallback(parts, new RecoveryFontResolver(), out var missingDiagnostics);
        TestAssert.DoesNotContain("1 0 0 rg", Encoding.Latin1.GetString(missing));
        TestAssert.Equal("IMAGE_MISSING_RELATIONSHIP", missingDiagnostics.Single().Id);
    }

    public static void PptxPictureRecoverySelectsAnOwnedEmbeddedSvgChoice()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        const string relationshipsPart = "ppt/slides/_rels/slide1.xml.rels";
        const string uri = "https://example.invalid/svg-choice";
        XNamespace mc = "http://schemas.openxmlformats.org/markup-compatibility/2006";
        var parts = FallbackParts("missing");
        var slide = XDocument.Parse(Encoding.UTF8.GetString(parts[slidePart]));
        var relationships = XDocument.Parse(Encoding.UTF8.GetString(parts[relationshipsPart]));
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship",
            new XAttribute("Id", "click"), new XAttribute("Type", R.NamespaceName + "/hyperlink"),
            new XAttribute("Target", uri), new XAttribute("TargetMode", "External")));
        parts[relationshipsPart] = TestFixtures.Utf8(relationships.ToString());
        slide.Descendants(P + "cNvPr").Single().Add(new XElement(A + "hlinkClick", new XAttribute(R + "id", "click")));

        XElement blip = slide.Descendants(A + "blip").Single();
        blip.Attribute(R + "embed")!.Remove();
        XElement extension = blip.Descendants(A + "ext").Single();
        XElement leaf = extension.Elements().Single();
        slide.Root!.Add(new XAttribute(XNamespace.Xmlns + "asvg", leaf.Name.NamespaceName),
            new XAttribute(XNamespace.Xmlns + "x", "urn:unknown-svg-choice"));
        byte[] direct = Render();
        AssertRedSvgPicture(direct);
        TestAssert.Contains(uri, Encoding.Latin1.GetString(direct));

        var choice = new XElement(mc + "Choice", new XAttribute("Requires", "a"), new XElement(leaf));
        var alternate = new XElement(mc + "AlternateContent", choice);
        leaf.ReplaceWith(alternate);
        TestAssert.True(direct.AsSpan().SequenceEqual(Render()), "An understood core choice retains the picture and link.");
        choice.SetAttributeValue("Requires", "asvg");
        TestAssert.True(direct.AsSpan().SequenceEqual(Render()), "The owned SVG choice retains the picture and link.");

        // Use a distinct relationship so accidentally selecting the mixed choice cannot pass this check.
        choice.SetAttributeValue("Requires", "asvg x");
        choice.Elements().Single().SetAttributeValue(R + "embed", "unresolved");
        alternate.Add(new XElement(mc + "Fallback", leaf));
        TestAssert.True(direct.AsSpan().SequenceEqual(Render()), "An unknown required namespace preserves the usable fallback.");

        byte[] Render()
        {
            parts[slidePart] = TestFixtures.Utf8(slide.ToString());
            byte[] result = ConvertFallback(parts, new RecoveryFontResolver(), out var diagnostics);
            TestAssert.Equal(0, diagnostics.Count);
            return result;
        }
    }

    public static void PptxPictureRecoverySharedPreviewKeepsDiagnosticsOnBothSlides()
    {
        foreach (bool cropped in new[] { false, true })
        foreach (bool recoveryFirst in new[] { true, false })
        {
            var parts = FallbackParts("payload", cropped: cropped);
            byte[] recovering = parts["ppt/slides/slide1.xml"];
            var slide = XDocument.Parse(Encoding.UTF8.GetString(recovering));
            slide.Descendants(A + "extLst").Single().Remove();
            byte[] ordinary = TestFixtures.Utf8(slide.ToString());
            AddSecondPictureSlide(parts);
            parts["ppt/slides/slide1.xml"] = recoveryFirst ? recovering : ordinary;
            parts["ppt/slides/slide2.xml"] = recoveryFirst ? ordinary : recovering;

            byte[] pdf = ConvertFallback(parts, new RecoveryFontResolver(), out var diagnostics);
            AssertRedSvgPicture(pdf);
            TestAssert.Equal(cropped ? 3 : 2, diagnostics.Count);
            int recoveredSlide = recoveryFirst ? 1 : 2;
            int omittedSlide = recoveryFirst ? 2 : 1;
            var recovered = diagnostics.Single(d => d.Fallback == "Embedded SVG");
            TestAssert.Equal("IMAGE_UNSUPPORTED_FORMAT", recovered.Id);
            TestAssert.Equal(OoxPdfSeverity.Warning, recovered.Severity);
            TestAssert.Equal(recoveredSlide, recovered.SlideIndex);
            var omitted = diagnostics.Single(d => d.Fallback == "Ignored");
            TestAssert.Equal("IMAGE_UNSUPPORTED_FORMAT", omitted.Id);
            TestAssert.Equal(OoxPdfSeverity.Error, omitted.Severity);
            TestAssert.Equal(omittedSlide, omitted.SlideIndex);
            if (cropped)
            {
                var clip = diagnostics.Single(d => d.Id == "IMAGE_CROP_UNSUPPORTED_FORMAT");
                TestAssert.Equal(omittedSlide, clip.SlideIndex);
                TestAssert.Contains($"on slide {omittedSlide};", clip.Message);
            }
        }
    }

    private static void AssertRedSvgPicture(byte[] pdf)
    {
        string content = Encoding.Latin1.GetString(pdf).Replace("\r", "", StringComparison.Ordinal);
        // Bind the authored red to the complete filled rectangle, including in the cropped control.
        const string linePoint = @"[-.0-9]+ [-.0-9]+";
        string redRectangle = $"1 0 0 rg\n{linePoint} m\n({linePoint} l\n){{3}}h\nf\n";
        TestAssert.Equal(1, Regex.Matches(content, redRectangle, RegexOptions.CultureInvariant).Count);
        TestAssert.DoesNotContain("/Subtype /Image", content);
    }

    public static void PptxPictureRecoverySvgFontsFollowTheSelectedRepresentation()
    {
        var unused = new RecoveryFontResolver();
        byte[] preview = ConvertFallback(FallbackParts("valid", text: true), unused, out var diagnostics);
        byte[] raster = ConvertFallback(FallbackParts("raster-only", text: true), new RecoveryFontResolver(), out _);
        TestAssert.True(preview.AsSpan().SequenceEqual(raster), "Two usable sources preserve raster-preview precedence.");
        TestAssert.Equal(0, diagnostics.Count);
        TestAssert.True(!unused.Families.Contains("RecoverySvg"), "An unused SVG cannot trigger font acquisition.");
        var selected = new RecoveryFontResolver();
        byte[] recovered = ConvertFallback(FallbackParts("payload", text: true), selected, out _);
        byte[] svg = ConvertFallback(FallbackParts("svg-only", text: true), new RecoveryFontResolver(), out var svgDiagnostics);
        TestAssert.Equal(0, svgDiagnostics.Count);
        TestAssert.True(selected.Families.Contains("RecoverySvg"), "A recovered SVG prepares its selected text fonts before painting.");
        TestAssert.True(svg.AsSpan().SequenceEqual(recovered), "Recovery preserves glyph outlines as well as vector shapes.");
    }

    public static void PptxPictureRecoverySvgPreparationRespectsHiddenGroups()
    {
        foreach (bool group in new[] { false, true })
        {
            var parts = FallbackParts("payload", text: true);
            var slide = XDocument.Parse(Encoding.UTF8.GetString(parts["ppt/slides/slide1.xml"]));
            var picture = slide.Descendants(P + "pic").Single();
            if (!group) picture.Descendants(P + "cNvPr").Single().SetAttributeValue("hidden", "1");
            else
            {
                var wrapper = new XElement(P + "grpSp", new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr", new XAttribute("id", 3), new XAttribute("name", "Group"), new XAttribute("hidden", "true")),
                    new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")), new XElement(P + "grpSpPr"), new XElement(picture));
                picture.ReplaceWith(wrapper);
            }
            parts["ppt/slides/slide1.xml"] = TestFixtures.Utf8(slide.ToString());
            var fonts = new RecoveryFontResolver();
            ConvertFallback(parts, fonts, out var diagnostics);
            TestAssert.Equal(0, diagnostics.Count);
            TestAssert.True(!fonts.Families.Contains("RecoverySvg"), "Hidden nodes cannot prepare fallback fonts.");
        }
    }

    public static void PptxPictureRecoverySvgDiagnosticsPreserveCancellationAndObservers()
    {
        foreach (bool cancel in new[] { false, true })
        {
            string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "ooxpdf-svg-recovery-" + Guid.NewGuid().ToString("N"))).FullName;
            string input = Path.Combine(directory, "input.pptx"), output = Path.Combine(directory, "output.pdf");
            using var package = TestFixtures.CreateZipPackage(FallbackParts("payload"));
            File.WriteAllBytes(input, package.ToArray()); File.WriteAllText(output, "existing destination");
            var pool = new TestMemoryBudget(); var expected = new InvalidOperationException("observer failed");
            using var cancellation = new CancellationTokenSource();
            bool observed = false;
            try
            {
                void Observe(OoxPdfDiagnostic diagnostic)
                {
                    if (diagnostic.Fallback != "Embedded SVG") return;
                    observed = true;
                    if (cancel) cancellation.Cancel(); else throw expected;
                }
                void Convert() => OoxPdfConverter.Convert(input, output, new OoxPdfOptions { FontResolver = new RecoveryFontResolver(), MemoryBudget = pool, DiagnosticSink = Observe }, cancellation.Token);
                if (cancel) TestAssert.Equal(cancellation.Token, TestAssert.Throws<OperationCanceledException>(Convert).CancellationToken);
                else TestAssert.True(ReferenceEquals(expected, TestAssert.Throws<InvalidOperationException>(Convert)), "The observer retains its exception identity.");
                TestAssert.True(observed, "The recovery diagnostic must be delivered.");
                TestAssert.Equal("existing destination", File.ReadAllText(output));
                TestAssert.Equal(0, Directory.GetFiles(directory, "output.pdf.tmp-*").Length);
                TestAssert.Equal(0L, pool.Reserved); TestAssert.Equal(pool.ScopesCreated, pool.ScopesDisposed);
            }
            finally { Directory.Delete(directory, recursive: true); }
        }
    }

    public static void PptxPictureRecoverySvgDoesNotRecoverHostAdmissionRefusal()
    {
        var parts = FallbackParts("valid");
        parts["ppt/media/preview.png"] = TestFixtures.CreateRgbPng(512, 512, new byte[512 * 512 * 3]);
        AddSecondPictureSlide(parts);
        parts["ppt/slides/slide1.xml"] = TestFixtures.Utf8(PptxTests.InheritedShapePart("000000", 0, 0));
        var pool = new TestMemoryBudget(); var storage = new RecoveryRefusalStorage(pool); var diagnostics = new List<OoxPdfDiagnostic>();
        using var input = TestFixtures.CreateZipPackage(parts); using var output = new MemoryStream();
        var error = TestAssert.Throws<OoxPdfLimitExceededException>(() => OoxPdfConverter.Convert(input, output,
            new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, FontResolver = new RecoveryFontResolver(), MemoryBudget = pool, TemporaryStorage = storage,
                ConversionLimits = new() { MaxResidentPageContentBytesPerConversion = 0 }, DiagnosticSink = diagnostics.Add }));
        TestAssert.True(storage.Armed, "The first page arms host refusal before the picture's preparation.");
        TestAssert.Equal(OoxPdfLimitKind.MemoryAdmission, error.Kind);
        TestAssert.True(!diagnostics.Any(d => d.Fallback == "Embedded SVG"), "Host refusal cannot select image recovery.");
        TestAssert.Equal(0L, output.Length); TestAssert.Equal(0L, pool.Reserved);
        TestAssert.Equal(pool.ScopesCreated, pool.ScopesDisposed);
    }

    private static void AddSecondPictureSlide(Dictionary<string, byte[]> parts)
    {
        parts["ppt/slides/slide2.xml"] = parts["ppt/slides/slide1.xml"];
        parts["ppt/slides/_rels/slide2.xml.rels"] = parts["ppt/slides/_rels/slide1.xml.rels"];
        var presentation = XDocument.Parse(Encoding.UTF8.GetString(parts["ppt/presentation.xml"]));
        presentation.Descendants(P + "sldIdLst").Single().Add(new XElement(P + "sldId", new XAttribute("id", 257), new XAttribute(R + "id", "second")));
        parts["ppt/presentation.xml"] = TestFixtures.Utf8(presentation.ToString());
        var relationships = XDocument.Parse(Encoding.UTF8.GetString(parts["ppt/_rels/presentation.xml.rels"]));
        relationships.Root!.Add(new XElement(relationships.Root.Name.Namespace + "Relationship", new XAttribute("Id", "second"), new XAttribute("Type", R.NamespaceName + "/slide"), new XAttribute("Target", "slides/slide2.xml")));
        parts["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(relationships.ToString());
        var types = XDocument.Parse(Encoding.UTF8.GetString(parts["[Content_Types].xml"]));
        types.Root!.Add(new XElement(types.Root.Name.Namespace + "Override", new XAttribute("PartName", "/ppt/slides/slide2.xml"), new XAttribute("ContentType", "application/vnd.openxmlformats-officedocument.presentationml.slide+xml")));
        parts["[Content_Types].xml"] = TestFixtures.Utf8(types.ToString());
    }

    private static Dictionary<string, byte[]> FallbackParts(string variant, bool text = false, bool cropped = false)
    {
        string embed = variant == "svg-only" ? "svg" : "raster";
        string extension = variant is "svg-only" or "raster-only" ? "" : "<a:extLst><a:ext uri=\"svg\"><asvg:svgBlip xmlns:asvg=\"http://schemas.microsoft.com/office/drawing/2016/SVG/main\" r:embed=\"svg\"/></a:ext></a:extLst>";
        string crop = cropped ? "<a:srcRect l=\"10000\" r=\"10000\"/>" : "";
        var parts = new Dictionary<string, byte[]> {
            ["[Content_Types].xml"] = TestFixtures.Utf8(PptxTests.BasicContentTypes().Replace("</Types>", "<Default Extension=\"png\" ContentType=\"image/png\"/><Default Extension=\"svg\" ContentType=\"image/svg+xml\"/></Types>", StringComparison.Ordinal)),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8($"<p:sld xmlns:p=\"{P}\" xmlns:a=\"{A}\" xmlns:r=\"{R}\"><p:cSld><p:spTree><p:pic><p:nvPicPr><p:cNvPr id=\"2\" name=\"Picture\"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed=\"{embed}\">{extension}</a:blip>{crop}<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x=\"914400\" y=\"914400\"/><a:ext cx=\"1270000\" cy=\"1270000\"/></a:xfrm><a:prstGeom prst=\"rect\"/><a:ln><a:noFill/></a:ln></p:spPr></p:pic></p:spTree></p:cSld></p:sld>"),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8($"<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" + (variant == "relationship" ? "" : $"<Relationship Id=\"raster\" Type=\"{R}/image\" Target=\"../media/preview.png\"/>") + $"<Relationship Id=\"svg\" Type=\"{R}/image\" Target=\"../media/vector.svg\"/></Relationships>"),
            ["ppt/media/preview.png"] = TestFixtures.CreateTinyStoredRgbPng(),
            ["ppt/media/vector.svg"] = TestFixtures.Utf8(text ? "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"100\" height=\"100\" viewBox=\"0 0 100 100\"><text x=\"2\" y=\"40\" font-family=\"RecoverySvg\" font-size=\"18\">LABEL</text></svg>" : "<svg xmlns=\"http://www.w3.org/2000/svg\" width=\"100\" height=\"100\" viewBox=\"0 0 100 100\"><rect width=\"100\" height=\"100\" fill=\"#ff0000\"/></svg>")
        };
        if (variant is "missing" or "both-missing") parts.Remove("ppt/media/preview.png");
        if (variant == "both-missing") parts.Remove("ppt/media/vector.svg");
        if (variant == "malformed") parts["ppt/media/preview.png"][0] = 0;
        if (variant == "payload")
        {
            byte[] png = parts["ppt/media/preview.png"];
            for (int offset = 8; offset + 12 <= png.Length; offset += 12 + BinaryPrimitives.ReadInt32BigEndian(png.AsSpan(offset, 4)))
                if (png.AsSpan(offset + 4, 4).SequenceEqual("IDAT"u8)) { png[offset + 8] = 0; break; }
        }
        return parts;
    }

    private static byte[] ConvertFallback(Dictionary<string, byte[]> parts, IFontResolver fonts, out List<OoxPdfDiagnostic> diagnostics)
    {
        var observed = new List<OoxPdfDiagnostic>();
        using var input = TestFixtures.CreateZipPackage(parts); using var output = new MemoryStream();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, FontResolver = fonts, DiagnosticSink = observed.Add });
        diagnostics = observed; return output.ToArray();
    }

    private sealed class RecoveryFontResolver : IFontResolver
    {
        private readonly PortableRenderingTests.PinnedResolver inner = new();
        public readonly List<string> Families = [];
        public FontFaceResolution Resolve(FontRequest request) { Families.Add(request.FamilyName); return inner.Resolve(request); }
    }

    private sealed class RecoveryRefusalStorage(TestMemoryBudget pool) : IOoxPdfTemporaryStorage
    {
        public bool Armed;
        public ValueTask<Stream> CreateAsync(IMemoryBudget? memoryBudget, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            pool.Capacity = pool.Reserved; Armed = true;
            return ValueTask.FromResult<Stream>(new MemoryStream());
        }
    }
}
