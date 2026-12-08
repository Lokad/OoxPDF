using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxImagesTests
{
    public static void PptxImageRecolorResolvesAuthoredPercentages()
    {
        foreach (var (effect, brightness, contrast) in new[]
        {
            ("""<a:lum bright="25000" contrast="-15%"/>""", .25d, -.15d),
            ("""<a:lum bright="120%" contrast="-130000"/>""", 1d, -1d),
            ("<a:lum/>", 0d, 0d)
        })
        {
            PptxSceneImageRecolor recolor = Read(effect);
            TestAssert.Equal(PptxSceneImageRecolorKind.Luminance, recolor.Kind);
            TestAssert.Equal(brightness, recolor.Brightness);
            TestAssert.Equal(contrast, recolor.Contrast);
        }

        foreach (var (effect, threshold) in new[]
        {
            ("""<a:biLevel thresh="62500"/>""", .625d),
            ("""<a:biLevel thresh="125%"/>""", 1d),
            ("""<a:biLevel thresh="-5000"/>""", 0d),
            ("<a:biLevel/>", .5d)
        })
        {
            PptxSceneImageRecolor recolor = Read(effect);
            TestAssert.Equal(PptxSceneImageRecolorKind.BiLevel, recolor.Kind);
            TestAssert.Equal(threshold, recolor.Threshold);
        }

        static PptxSceneImageRecolor Read(string effect) =>
            PptxSceneBuilder.ReadImageRecolor(
                XElement.Parse($"""<a:blip xmlns:a="{OoxNamespaces.DrawingNamespace}">{effect}</a:blip>"""),
                PptxTheme.Empty, PptxColorMap.Default);
    }

    public static void PptxImageTileModeFollowsDrawingMlFill()
    {
        XElement tiledPicture = XElement.Parse("""
            <p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                   xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:blipFill>
                <a:blip/>
                <a:tile algn="tl" flip="xy" sx="75000" sy="125000" tx="12700" ty="-25400"/>
              </p:blipFill>
            </p:pic>
            """);
        XElement fill = tiledPicture.Elements().Single();
        XNamespace drawing = fill.Elements().First().Name.Namespace;
        TestAssert.True(PptxSceneBuilder.ReadPictureSampling(fill, fill.Element(drawing + "blip")).HasTile,
            "The slide picture requests tiling.");
        var shapeFill = new XElement(drawing + "blipFill", fill.Elements());
        TestAssert.True(PptxSceneBuilder.ReadPictureSampling(shapeFill, shapeFill.Element(drawing + "blip")).HasTile,
            "The shape picture fill requests tiling.");
        shapeFill.Element(drawing + "tile")!.ReplaceWith(new XElement(drawing + "stretch"));
        TestAssert.True(!PptxSceneBuilder.ReadPictureSampling(shapeFill, shapeFill.Element(drawing + "blip")).HasTile,
            "The shape picture fill requests stretch.");
    }

    public static void PptxImageAlphaPreservesRawOoxmlTokens()
    {
        XElement slidePicture = XElement.Parse("""
            <p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                   xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <p:blipFill>
                <a:blip><a:alphaModFix amt="37500"/></a:blip>
              </p:blipFill>
            </p:pic>
            """);
        XElement slideFill = slidePicture.Elements().Single();
        var picture = PptxSceneBuilder.ReadPictureSampling(slideFill, slideFill.Element(OoxNamespaces.DrawingNamespace + "blip"));
        TestAssert.Equal(0.375d, picture.Alpha);
        TestAssert.Equal("37500", picture.AlphaValue ?? string.Empty);

        XElement shapePictureFill = XElement.Parse("""
            <p:spPr xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <a:blipFill>
                <a:blip><a:alphaModFix amt="62500"/></a:blip>
              </a:blipFill>
            </p:spPr>
            """);
        XElement shapeFill = shapePictureFill.Elements().Single();
        var shape = PptxSceneBuilder.ReadPictureSampling(shapeFill, shapeFill.Element(OoxNamespaces.DrawingNamespace + "blip"));
        TestAssert.Equal(0.625d, shape.Alpha);
        TestAssert.Equal("62500", shape.AlphaValue ?? string.Empty);
    }

    public static void PptxSyntheticPngPictureRendersImageXObject() =>
        AssertPaintedPng(TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255]), expectedAlpha: null);

    private static void AssertPaintedPng(byte[] png, byte[]? expectedAlpha)
    {
        using var input = CreateSyntheticPngPicturePackage(png);
        using var package = OoxPackage.Open(input, default);
        var document = new PptxReader().Read(package, default);
        var page = new PptxRenderer(new TestFaceFontResolver())
            .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        var resource = page.Images.Single();
        var image = resource.Image;

        TestAssert.Equal("Im1", resource.ResourceName);
        TestAssert.Contains("/Im1 Do", page.Content);
        TestAssert.Equal(1, page.Content.AsSpan().Count("0 0 720 540 re W* n"));
        TestAssert.Contains("72 396 144 72 re W* n", page.Content);
        TestAssert.Equal(2, image.Width);
        TestAssert.Equal(1, image.Height);
        TestAssert.Equal("/DeviceRGB", image.ColorSpace);
        TestAssert.Equal("/FlateDecode", image.Filter);
        TestAssert.Equal(8, image.BitsPerComponent);
        TestAssert.True(TestFixtures.InflateZlib(image.Bytes).SequenceEqual(new byte[] { 255, 0, 0, 0, 0, 255 }),
            "The painted image puts the red sample before the blue sample.");
        if (expectedAlpha is null)
        {
            TestAssert.True(image.Alpha is null, "The opaque picture has no soft mask.");
        }
        else
        {
            TestAssert.True(TestFixtures.InflateZlib(TestAssert.NotNull(image.Alpha)).SequenceEqual(expectedAlpha),
                "The soft mask for the painted image follows the order of the color samples.");
        }
    }

    private static MemoryStream CreateSyntheticPngPicturePackage(byte[] png) =>
        TestFixtures.CreateZipPackage(SyntheticPngPictureParts(png));

    private static Dictionary<string, byte[]> SyntheticPngPictureParts(byte[] png) =>
        new()
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = png
        };

    public static void PptxSyntheticPngPictureOuterShadowUsesRasterSoftMask()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                    <p:spPr>
                      <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                      <a:prstGeom prst="rect"/>
                      <a:effectLst><a:outerShdw blurRad="45720" dist="91440" dir="0"><a:srgbClr val="000000"><a:alpha val="43000"/></a:srgbClr></a:outerShdw></a:effectLst>
                    </p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        int shadowDraw = pdf.IndexOf("/Im1 Do", StringComparison.Ordinal);
        int pictureDraw = pdf.IndexOf("/Im2 Do", StringComparison.Ordinal);
        TestAssert.True(shadowDraw >= 0 && pictureDraw > shadowDraw, "Picture outer shadow should draw before the picture image.");
        TestAssert.Contains("/GS43000F100000S gs", pdf);
        TestAssert.Contains("/SMask", pdf);
        TestAssert.Contains("/Width 153 /Height 81", pdf);
        TestAssert.Contains("/Width 2 /Height 1", pdf);
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_EFFECT"), "Supported picture outer shadow should not emit an unsupported-effect diagnostic.");
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_TRANSPARENCY"), "Rendered picture shadow alpha should not emit an unsupported-transparency diagnostic.");
    }

    public static void PptxSyntheticPngPictureRendersPictureOutline()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                    <p:spPr>
                      <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                      <a:prstGeom prst="rect"/>
                      <a:ln w="25400" cap="sq"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
                    </p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/Im1 Do", pdf);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("2 w", pdf);
        TestAssert.Contains("2 J", pdf);
        TestAssert.Contains("71 395 146 74 re S", pdf);

        using FileStream stream = File.OpenRead(input);
        OoxPackage package = OoxPackage.Open(stream, CancellationToken.None);
        PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
        PptxSceneNode node = new PptxSceneBuilder().Build(document, package, default).Slides.Single().SlideNodes.Single();
        PptxScenePicture picture = TestAssert.NotNull(node.Picture);
        TestAssert.True(picture.Line.HasLine, "Expected an authored picture outline.");
        TestAssert.Equal(2d, picture.Line.Width);
        TestAssert.True(picture.Line.WidthSpecified, "Expected the authored picture outline width to stay visible.");
    }

    public static void PptxRasterPictureKeepsVisibleOutlineWhenSamplingMissesSlide()
    {
        const int opaque = 100000;
        const string backingColor = "0 1 0 rg";
        PdfPage page = Render(-124, opaque);
        TestAssert.Contains("1 0 0 RG", page.Content);
        TestAssert.Contains("-126 394 148 76 re S", page.Content);
        AssertVisibleFrame(page);

        PdfPage backed = Render(-124, null, backingAlpha: opaque);
        TestAssert.Contains(backingColor, backed.Content);
        TestAssert.Contains("-124 396 144 72 re f*", backed.Content);
        AssertVisibleFrame(backed);
        PdfPage backedWithInvisibleLine = Render(-124, 0, backingAlpha: opaque);
        TestAssert.Equal(backed.Content, backedWithInvisibleLine.Content);
        AssertVisibleFrame(backedWithInvisibleLine);

        foreach (PdfPage invisible in new[] { Render(-124, null), Render(-124, 0), Render(-160, opaque),
            Render(-500, opaque, y: -40, width: 1300, height: 620, inset: 75000),
            Render(-124, null, backingAlpha: 0) })
        {
            TestAssert.DoesNotContain("1 0 0 RG", invisible.Content);
            TestAssert.DoesNotContain(backingColor, invisible.Content);
            TestAssert.Equal(0, invisible.Images.Count);
            TestAssert.Equal(0, invisible.Annotations.Count);
            PdfContentValidator.ValidatePage(invisible, 0, default);
        }
        PdfPage offSlideBacking = Render(-160, null, backingAlpha: opaque);
        TestAssert.Equal(0, offSlideBacking.Images.Count);
        TestAssert.Equal(0, offSlideBacking.Annotations.Count);
        PdfContentValidator.ValidatePage(offSlideBacking, 0, default);

        static void AssertVisibleFrame(PdfPage page)
        {
            TestAssert.Equal(0, page.Images.Count);
            var link = page.Annotations.Single();
            TestAssert.Equal((0d, 396d, 20d, 72d), (link.X, link.Y, link.Width, link.Height));
            TestAssert.Equal("https://example.test/outline", link.Uri);
            PdfContentValidator.ValidatePage(page, 0, default);
        }

        static PdfPage Render(int x, int? lineAlpha, int y = 72, int width = 144, int height = 72, int inset = 25000,
            int? backingAlpha = null)
        {
            const string slidePart = "ppt/slides/slide1.xml";
            const string relationsPart = "ppt/slides/_rels/slide1.xml.rels";
            XNamespace p = OoxNamespaces.PresentationNamespace;
            XNamespace a = OoxNamespaces.DrawingNamespace;
            XNamespace r = OoxNamespaces.RelationshipsNamespace;
            var parts = SyntheticPngPictureParts(TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255]));
            XElement slide = XElement.Parse(Encoding.UTF8.GetString(parts[slidePart]));
            XElement picture = slide.Descendants(p + "pic").Single();
            picture.AddFirst(new XElement(p + "nvPicPr",
                new XElement(p + "cNvPr", new XAttribute("id", "3"), new XAttribute("name", "Picture"),
                    new XElement(a + "hlinkClick", new XAttribute(r + "id", "rIdOutline"))),
                new XElement(p + "cNvPicPr"), new XElement(p + "nvPr")));
            picture.Element(p + "blipFill")!.Add(new XElement(a + "stretch",
                new XElement(a + "fillRect", new XAttribute("r", inset))));
            XElement properties = picture.Element(p + "spPr")!;
            properties.Element(a + "xfrm")!.ReplaceNodes(
                new XElement(a + "off", new XAttribute("x", x * 12700), new XAttribute("y", y * 12700)),
                new XElement(a + "ext", new XAttribute("cx", width * 12700), new XAttribute("cy", height * 12700)));
            if (backingAlpha is { } fillOpacity)
            {
                properties.Add(new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "00FF00"),
                    new XElement(a + "alpha", new XAttribute("val", fillOpacity)))));
            }
            if (lineAlpha is { } alpha)
            {
                properties.Add(new XElement(a + "ln", new XAttribute("w", 50800),
                    new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "FF0000"),
                        new XElement(a + "alpha", new XAttribute("val", alpha))))));
            }
            parts[slidePart] = TestFixtures.Utf8(slide.ToString(SaveOptions.DisableFormatting));

            XElement relationships = XElement.Parse(Encoding.UTF8.GetString(parts[relationsPart]));
            relationships.Add(new XElement(relationships.Name.Namespace + "Relationship",
                new XAttribute("Id", "rIdOutline"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
                new XAttribute("Target", "https://example.test/outline"), new XAttribute("TargetMode", "External")));
            parts[relationsPart] = TestFixtures.Utf8(relationships.ToString(SaveOptions.DisableFormatting));

            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            return new PptxRenderer(new TestFaceFontResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }
    }

    public static void PptxSyntheticPngPictureClipIntersectsSlideBounds()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="-45720"/><a:ext cx="914400" cy="274320"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(1, 1, [255, 0, 0])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 522 72 18 re W* n", pdf);
        TestAssert.DoesNotContain("72 522 72 21.6 re W* n", pdf);
    }

    public static void PptxSyntheticTransformedPngPictureUsesSlideClip()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                    <p:spPr><a:xfrm flipV="1"><a:off x="914400" y="-45720"/><a:ext cx="914400" cy="274320"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(1, 1, [255, 0, 0])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(
            pdf.AsSpan().Count("0 0 720 540 re W* n") == 2,
            "Transformed pictures should add a slide clip before applying the picture transform.");
        TestAssert.Contains("72 522 72 21.6 re W* n", pdf);
        TestAssert.Contains("/Im1 Do", pdf);
    }

    private const string SolidSvgPicture = """
        <svg viewBox="0 0 20 10" xmlns="http://www.w3.org/2000/svg">
          <path d="M0 0 L20 0 L20 10 L0 10 Z" fill="#112233"/>
        </svg>
        """;

    private const string SolidSvgPicturePaint =
        "0.067 0.133 0.2 rg\n72 468 m\n216 468 l\n216 396 l\n72 396 l\nh\nf\n";

    public static void PptxSyntheticSvgPictureRendersVectorPath()
    {
        string pdf = RenderSyntheticSvgPicture(SolidSvgPicture);
        TestAssert.Contains(SolidSvgPicturePaint, pdf);
        TestAssert.DoesNotContain("/Subtype /Image", pdf);
    }

    public static void PptxSyntheticSvgPicturePaintsWithInheritedIgnorableDeclaration()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        var parts = SvgPictureParts(SolidSvgPicture);
        XElement slide = XElement.Parse(Encoding.UTF8.GetString(parts[slidePart]));
        XNamespace compatibility = OoxNamespaces.MarkupCompatibilityNamespace;
        slide.SetAttributeValue(XNamespace.Xmlns + "mc", compatibility.NamespaceName);
        slide.SetAttributeValue(compatibility + "Ignorable", "asvg");
        parts[slidePart] = TestFixtures.Utf8(slide.ToString(SaveOptions.DisableFormatting));

        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = RenderSyntheticSvgPicture(parts, diagnostics);
        TestAssert.Contains(SolidSvgPicturePaint, pdf);
        TestAssert.DoesNotContain("/Subtype /Image", pdf);
        TestAssert.True(diagnostics.All(d => d.Id != "IMAGE_MISSING_RELATIONSHIP"),
            "The inherited declaration preserves the embedded SVG relationship.");
    }

    public static void PptxSyntheticSvgUnsupportedContentEmitsDiagnostic()
    {
        string svg = SolidSvgPicture.Replace("</svg>", """
              <text x="10" y="5"><textPath href="#unsupported">Hello</textPath></text>
              <path d="M0 0 A10 10 0 0 1 20 0 Z" fill="#778899"/>
            </svg>
            """, StringComparison.Ordinal);
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = RenderSyntheticSvgPicture(svg, diagnostics: diagnostics);
        TestAssert.Contains(SolidSvgPicturePaint, pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("text", StringComparison.Ordinal)), "Unsupported SVG element must diagnose.");
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unsupported A command", StringComparison.Ordinal)), "Unsupported SVG path command must diagnose.");
    }

    public static void PptxSyntheticSvgPictureAppliesSourceCropBeforeScaling()
    {
        string pdf = RenderSyntheticSvgPicture(SolidSvgPicture, bottomCrop: 50000);
        TestAssert.Contains("216 324 l", pdf);
        TestAssert.DoesNotContain("216 396 l", pdf);
    }

    public static void PptxSyntheticSvgPictureSamplesCompoundPathGradient()
    {
        string pdf = RenderSyntheticSvgPicture("""
            <svg viewBox="0 0 100 20" xmlns="http://www.w3.org/2000/svg">
              <linearGradient id="g" x1="0" y1="0" x2="100" y2="0" gradientUnits="userSpaceOnUse">
                <stop offset="0" stop-color="#FF0000"/>
                <stop offset="1" stop-color="#0000FF"/>
              </linearGradient>
              <path d="M0 0 H20 V20 H0 Z M80 0 H100 V20 H80 Z" fill="url(#g)"/>
            </svg>
            """);
        TestAssert.Contains("0.988 0 0.012 rg", pdf);
        TestAssert.Contains("0.012 0 0.988 rg", pdf);
    }

    private static string RenderSyntheticSvgPicture(string svg, int? bottomCrop = null, List<OoxPdfDiagnostic>? diagnostics = null) =>
        RenderSyntheticSvgPicture(SvgPictureParts(svg, bottomCrop), diagnostics);

    private static string RenderSyntheticSvgPicture(Dictionary<string, byte[]> parts, List<OoxPdfDiagnostic>? diagnostics)
    {
        using var input = TestFixtures.CreateZipPackage(parts);
        using var output = new MemoryStream();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions
        {
            InputKind = OoxPdfInputKind.Pptx,
            DiagnosticSink = diagnostics is null ? null : diagnostics.Add
        });
        return Encoding.ASCII.GetString(output.ToArray()).Replace("\r\n", "\n", StringComparison.Ordinal);
    }

    public static void PptxSvgPictureQuarterTurnClipKeepsTheRotatedFootprint()
    {
        foreach (int rotation in new[] { 90, 270 })
        foreach (bool isolated in new[] { false, true })
        {
            var corners = ReadSvgPictureDeviceClip(rotation, isolated);
            TestAssert.True(Math.Abs(corners.Min(p => p.X) - 180) < .3 && Math.Abs(corners.Max(p => p.X) - 396) < .3 &&
                Math.Abs(corners.Min(p => p.Y) - 144) < .3 && Math.Abs(corners.Max(p => p.Y) - 576) < .3,
                "A quarter-turn viewport must retain the full 216x432 device-space footprint, including content below the unrotated clip.");
        }
    }

    public static void PptxSvgPictureObliqueClipKeepsItsCentreAndRotatedExtent()
    {
        foreach (int rotation in new[] { 30, 45, 165 })
        foreach (bool isolated in new[] { false, true })
        {
            var corners = ReadSvgPictureDeviceClip(rotation, isolated);
            double radians = rotation * Math.PI / 180;
            double expectedWidth = 432 * Math.Abs(Math.Cos(radians)) + 216 * Math.Abs(Math.Sin(radians));
            double expectedHeight = 432 * Math.Abs(Math.Sin(radians)) + 216 * Math.Abs(Math.Cos(radians));
            TestAssert.True(Math.Abs(corners.Average(p => p.X) - 288) < .3 && Math.Abs(corners.Average(p => p.Y) - 360) < .3 &&
                Math.Abs(corners.Max(p => p.X) - corners.Min(p => p.X) - expectedWidth) < .3 &&
                Math.Abs(corners.Max(p => p.Y) - corners.Min(p => p.Y) - expectedHeight) < .3,
                "Oblique picture clipping must retain its centre and the projected rectangle extent, for opaque and isolated SVG paint.");
        }
    }

    // Independent device-space interpretation of the viewport clip. It observes
    // page content instead of calling the renderer's shape-transform helper.
    private static (double X, double Y)[] ReadSvgPictureDeviceClip(int rotation, bool isolated)
    {
        string content = "<path d=\"M0 0H100V50H0Z\" fill=\"#0000FF\"/>";
        if (isolated) { content = "<g opacity=\".5\">" + content + "</g>"; }
        string original = WriteSvgGradientDeck("<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 100 50\">" + content + "</svg>");
        string input = string.Empty;
        string output = Path.Combine(Path.GetTempPath(), "ooxpdf-svg-picture-clip-" + Guid.NewGuid().ToString("N") + ".pdf");
        try
        {
            var entries = new Dictionary<string, byte[]>();
            using (var source = ZipFile.OpenRead(original))
            {
                foreach (ZipArchiveEntry entry in source.Entries)
                {
                    using var bytes = new MemoryStream();
                    using Stream stream = entry.Open();
                    stream.CopyTo(bytes);
                    entries.Add(entry.FullName, bytes.ToArray());
                }
            }
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XDocument slide = XDocument.Parse(Encoding.UTF8.GetString(entries["ppt/slides/slide1.xml"]));
            XElement transform = slide.Descendants(a + "xfrm").Single();
            transform.SetAttributeValue("rot", rotation * 60_000);
            transform.Element(a + "ext")!.SetAttributeValue("cx", 5_486_400);
            transform.Element(a + "ext")!.SetAttributeValue("cy", 2_743_200);
            entries["ppt/slides/slide1.xml"] = Encoding.UTF8.GetBytes(slide.ToString());
            input = TestFixtures.WriteTempPackage(".pptx", entries);
            OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            int start = pdf.IndexOf("stream\n", StringComparison.Ordinal) + "stream\n".Length;
            int end = pdf.IndexOf("endstream", start, StringComparison.Ordinal);
            string page = pdf.Substring(start, end - start);
            double[] matrix = [1, 0, 0, 1, 0, 0];
            foreach (string line in page.Split('\n'))
            {
                string trimmed = line.Trim();
                if (trimmed.EndsWith(" cm", StringComparison.Ordinal))
                {
                    double[] n = trimmed.Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(6).Select(t => double.Parse(t, CultureInfo.InvariantCulture)).ToArray();
                    double[] m = matrix;
                    matrix = [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1],
                        m[0] * n[2] + m[2] * n[3], m[1] * n[2] + m[3] * n[3],
                        m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
                }
                else if (trimmed.EndsWith(" re W n", StringComparison.Ordinal))
                {
                    double[] rectangle = trimmed.Split(' ', StringSplitOptions.RemoveEmptyEntries).Take(4).Select(t => double.Parse(t, CultureInfo.InvariantCulture)).ToArray();
                    double x = rectangle[0], y = rectangle[1], width = rectangle[2], height = rectangle[3];
                    return new[] { (x, y), (x + width, y), (x + width, y + height), (x, y + height) }
                        .Select(p => (matrix[0] * p.Item1 + matrix[2] * p.Item2 + matrix[4], matrix[1] * p.Item1 + matrix[3] * p.Item2 + matrix[5])).ToArray();
                }
            }
            throw new InvalidOperationException("Expected a picture viewport clip.");
        }
        finally { File.Delete(original); if (input.Length > 0) { File.Delete(input); } File.Delete(output); }
    }

    private static string WriteSvgGradientDeck(string svg) => TestFixtures.WriteTempPackage(".pptx", SvgPictureParts(svg));

    private static Dictionary<string, byte[]> SvgPictureParts(string svg, int? bottomCrop = null)
    {
        string crop = bottomCrop is int value ? FormattableString.Invariant($"<a:srcRect b=\"{value}\"/>") : string.Empty;
        return new()
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="svg" ContentType="image/svg+xml"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.svg"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8($$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                       xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rId1"/></a:ext></a:extLst></a:blip>{{crop}}</p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.svg"] = TestFixtures.Utf8(svg)
        };
    }

    // RV07-S1: stretching a picture scales the stroke normal independently
    // of the path tangent. Read the emitted PDF geometry, including its CTM.
    public static void PptxSvgViewportStretchPreservesDirectionalStrokeWidths()
    {
        foreach (double size in new[] { 0.1d, 100d, 1000d })
        {
            string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                <svg viewBox="0 0 {size} {size}" xmlns="http://www.w3.org/2000/svg">
                  <path d="M{size * .15} {size * .25}H{size * .85}" fill="none" stroke="#0000FF" stroke-width="{size * .06}"/>
                  <path d="M{size * .25} {size * .15}V{size * .85}" fill="none" stroke="#0000FF" stroke-width="{size * .06}"/>
                </svg>
                """));
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            List<double> widths = ReadPdfStrokeWidths(File.ReadAllText(output, Encoding.ASCII));
            TestAssert.Equal(2, widths.Count);
            TestAssert.True(Math.Abs(widths[0] - 4.32d) < .004d, $"Horizontal stroke thickness was {widths[0]}pt for source size {size}.");
            TestAssert.True(Math.Abs(widths[1] - 8.64d) < .004d, $"Vertical stroke thickness was {widths[1]}pt for source size {size}.");
        }
    }

    public static void PptxSvgExtremeViewportStrokeKeepsFinitePaint()
    {
        foreach (var probe in new[]
        {
            (ViewBox: "0 0 1000000 100", Path: "M100000 20H900000"),
            (ViewBox: "0 0 100 1000000", Path: "M10 200000H90"),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="{probe.ViewBox}" xmlns="http://www.w3.org/2000/svg">
                  <path d="{probe.Path}" fill="none" stroke="#0000FF" stroke-width="6"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            List<double> widths = ReadPdfStrokeWidths(File.ReadAllText(output, Encoding.ASCII));
            TestAssert.Equal(1, widths.Count);
            TestAssert.True(double.IsFinite(widths[0]) && widths[0] > 0d, "Unrepresentable viewport anisotropy must retain finite stroke paint.");
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Extreme aspect ratios must not discard the picture.");
        }
    }

    public static void PptxSvgElementStrokeUsesOfficeUniformTransformWidth()
    {
        foreach (double size in new[] { .1d, 100d, 1000d })
        foreach (var probe in new[]
        {
            (Transform: "scale(2,1)", Horizontal: 8.64d, Vertical: 8.64d),
            (Transform: "matrix(1,0,0.5,1,0,0)", Horizontal: 4.32d * (Math.Sqrt(4.25d) + .5d) / 2d, Vertical: 4.32d * (Math.Sqrt(4.25d) + .5d) / 2d),
            (Transform: FormattableString.Invariant($"translate({size * 2},0) scale(-2,1)"), Horizontal: 8.64d, Vertical: 8.64d),
        })
        {
            string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                <svg viewBox="0 0 {size * 2} {size}" xmlns="http://www.w3.org/2000/svg">
                  <g transform="{probe.Transform}">
                    <path d="M{size * .15} {size * .25}H{size * .85}" fill="none" stroke="#0000FF" stroke-width="{size * .06}"/>
                    <path d="M{size * .25} {size * .15}V{size * .85}" fill="none" stroke="#0000FF" stroke-width="{size * .06}"/>
                  </g>
                </svg>
                """));
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            List<double> widths = ReadPdfStrokeWidths(File.ReadAllText(output, Encoding.ASCII));
            TestAssert.Equal(2, widths.Count);
            TestAssert.True(Math.Abs(widths[0] - probe.Horizontal) < .006d, $"Horizontal thickness {widths[0]} for {probe.Transform}, size {size}.");
            TestAssert.True(Math.Abs(widths[1] - probe.Vertical) < .006d, $"Vertical thickness {widths[1]} for {probe.Transform}, size {size}.");
        }
    }

    public static void PptxSvgNonScalingElementStrokeRetainsViewportWidths()
    {
        foreach (string transform in new[] { "scale(2,1)", "matrix(1,0,0.5,1,0,0)" })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <g transform="{transform}">
                    <path d="M15 25H85" fill="none" stroke="#0000FF" stroke-width="6" vector-effect="non-scaling-stroke"/>
                    <path d="M25 15V85" fill="none" stroke="#0000FF" stroke-width="6" style="vector-effect:non-scaling-stroke"/>
                  </g>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            List<double> widths = ReadPdfStrokeWidths(File.ReadAllText(output, Encoding.ASCII));
            TestAssert.Equal(2, widths.Count);
            TestAssert.True(widths.All(width => Math.Abs(width - 4.32d) < .001d), "Non-scaling strokes must omit element stretch/shear from their width.");
        }
    }

    public static void PptxSvgExtremeElementStrokeKeepsFinitePaint()
    {
        foreach (string transform in new[] { "matrix(1,0,1000000,1,0,0)", "scale(1000000,0.000001)" })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <path d="M0 0L0.00001 0.00001" transform="{transform}" fill="none" stroke="#0000FF" stroke-width="6"/>
                  <path d="M20 20H40" fill="none" stroke="#FF0000" stroke-width="6"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            List<double> widths = ReadPdfStrokeWidths(File.ReadAllText(output, Encoding.ASCII));
            TestAssert.Equal(2, widths.Count);
            TestAssert.True(widths.All(width => double.IsFinite(width) && width > 0d), "Extreme element transforms must retain finite stroke and sibling paint.");
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Extreme transforms must not drop the picture.");
        }
    }

    public static void PptxSvgFilledElementStrokeUsesOfficeTransformWidth()
    {
        foreach (var probe in new[]
        {
            (Transform: "scale(2,1)", Width: 8.64d),
            (Transform: "matrix(1,0,0.5,1,0,0)", Width: 4.32d * (Math.Sqrt(4.25d) + .5d) / 2d),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <g transform="{probe.Transform}"><path d="M10 20H50V35H10Z" fill="#00FF00" stroke="#0000FF" stroke-width="6"/></g>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            List<double> widths = ReadPdfStrokeWidths(pdf);
            TestAssert.Equal(1, widths.Count);
            TestAssert.True(Math.Abs(widths[0] - probe.Width) < .006d, "Combined solid fill/stroke must use the qualified Office element width.");
            TestAssert.Contains("0 1 0 rg", pdf);
        }
    }

    public static void PptxSvgCombinedPaintViewportPreservesStrokeWidthsAndAlpha()
    {
        foreach (double size in new[] { .1d, 100d, 1000d })
        foreach (bool evenOdd in new[] { false, true })
        {
            string presentation = evenOdd ? "fill-rule=\"evenodd\" fill-opacity=\"0.5\" stroke-opacity=\"0.25\"" : "";
            string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                <svg viewBox="0 0 {size} {size}" xmlns="http://www.w3.org/2000/svg">
                  <path d="M{size * .15} {size * .25}V{size * .32}H{size * .85}V{size * .25}Z"
                        fill="#00FF00" stroke="#0000FF" stroke-width="{size * .06}" {presentation}/>
                  <path d="M{size * .25} {size * .15}H{size * .32}V{size * .85}H{size * .25}Z"
                        fill="#00FF00" stroke="#0000FF" stroke-width="{size * .06}" {presentation}/>
                </svg>
                """));
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            List<double> widths = ReadPdfStrokeWidths(pdf);
            TestAssert.Equal(2, widths.Count);
            TestAssert.True(Math.Abs(widths[0] - 4.32d) < .004d && Math.Abs(widths[1] - 8.64d) < .004d, "Combined paint must preserve directional viewport widths.");
            if (evenOdd)
            {
                TestAssert.Equal(2, Regex.Matches(pdf, @"(?m)^0 1 0 rg\s+(?:[-\d.]+ [-\d.]+ [ml]\s+)+h\s+f\*\r?$").Count);
                TestAssert.Equal(2, Regex.Matches(pdf, @"(?m)^S\r?$").Count);
                TestAssert.Contains("/ca 0.5", pdf);
                TestAssert.Contains("/CA 0.25", pdf);
            }
            else
            {
                TestAssert.Equal(2, Regex.Matches(pdf, @"(?m)^B\r?$").Count);
            }
        }
    }

    public static void PptxSvgCombinedExtremeViewportKeepsFillAndStroke()
    {
        foreach (var probe in new[]
        {
            (ViewBox: "0 0 1000000 100", Path: "M100000 20H900000V80H100000Z"),
            (ViewBox: "0 0 100 1000000", Path: "M10 200000H90V800000H10Z"),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="{probe.ViewBox}" xmlns="http://www.w3.org/2000/svg">
                  <path d="{probe.Path}" fill="#00FF00" stroke="#0000FF" stroke-width="6"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            List<double> widths = ReadPdfStrokeWidths(pdf);
            TestAssert.Equal(1, widths.Count);
            TestAssert.True(double.IsFinite(widths[0]) && widths[0] > 0d, "Extreme combined paint must retain its finite stroke fallback.");
            TestAssert.Contains("0 1 0 rg", pdf);
            TestAssert.Equal(1, pdf.Split('\n').Count(line => line.Trim() == "B"));
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Extreme combined paint must keep the picture.");
        }
    }

    // RV07-D2: unused definitions cannot add paint or paint diagnostics.
    public static void PptxSvgUnusedDefinitionsDoNotPaintOrActivateGradients()
    {
        string visible = "<path d=\"M50 5H95V45H50Z\" fill=\"url(#used)\"/>";
        string definitions = """
            <defs>
              <radialGradient id="used"><stop offset="0" stop-color="#00FF00"/><stop offset="1" stop-color="#0000FF"/></radialGradient>
              <linearGradient id="unused"><stop offset="0" stop-color="#FF0000" stop-opacity="0.25"/><stop offset="1" stop-color="#0000FF"/></linearGradient>
            </defs>
            """;
        string hidden = """
            <defs><g opacity="0.25">
              <path d="M0 0H40V40H0Z" fill="#FF00FF" stroke="#FF00FF"/>
              <rect width="30" height="30" fill="url(#unused)"/>
              <circle cx="20" cy="20" r="10" fill="#FF00FF"/>
              <ellipse cx="20" cy="20" rx="10" ry="5" fill="#FF00FF"/>
              <line x1="0" y1="0" x2="40" y2="40" stroke="#FF00FF"/>
              <polyline points="0,0 10,10 20,0" stroke="#FF00FF"/>
              <polygon points="0,0 10,10 20,0" fill="#FF00FF"/>
              <path d="M0 0A10 10 0 0 1 20 20" fill="#FF00FF"/>
            </g></defs>
            """;
        string? expectedHash = null;
        foreach (string extra in new[] { "", hidden })
        {
            string input = WriteSvgGradientDeck($"<svg viewBox=\"0 0 100 50\" xmlns=\"http://www.w3.org/2000/svg\">{definitions}{extra}{visible}</svg>");
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            string hash = Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(output)));
            if (expectedHash is null) expectedHash = hash;
            else TestAssert.Equal(expectedHash, hash);
            TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" || d.Id == "PPTX_NODE_RENDER_FAILED"), "Unused definitions must not activate paint warnings, unsupported commands or gradient stop opacity.");
            TestAssert.Contains("/ShadingType 3", File.ReadAllText(output, Encoding.ASCII));
        }
    }

    public static void PptxSvgDashOffsetUsesOfficeStrokeWidthUnits()
    {
        foreach (var probe in new[]
        {
            (Width: 3, Offset: -1, Phase: "-2.16"), (Width: 3, Offset: 1, Phase: "2.16"), (Width: 3, Offset: 3, Phase: "6.48"),
            (Width: 6, Offset: -1, Phase: "-4.32"), (Width: 6, Offset: 1, Phase: "4.32"), (Width: 6, Offset: 3, Phase: "12.96"),
            (Width: 9, Offset: -1, Phase: "-6.48"), (Width: 9, Offset: 1, Phase: "6.48"), (Width: 9, Offset: 3, Phase: "19.44"),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <path d="M15 25H85" fill="none" stroke="#0000FF" stroke-width="{probe.Width}" stroke-dasharray="8 4" stroke-dashoffset="{probe.Offset}"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            TestAssert.Contains($"[5.76 2.88 ] {probe.Phase} d", File.ReadAllText(output, Encoding.ASCII));
        }
    }

    public static void PptxSvgDashOffsetIsInvariantToSourceCoordinateScale()
    {
        byte[]? baseline = null;
        foreach (double size in new[] { .1d, 100d, 1000d })
        {
            string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                <svg viewBox="0 0 {size * 2} {size}" xmlns="http://www.w3.org/2000/svg">
                  <path d="M{size * .15} {size * .25}H{size * .85}" fill="none" stroke="#0000FF" stroke-width="{size * .06}" stroke-dasharray="{size * .08} {size * .04}" stroke-dashoffset="3"/>
                </svg>
                """));
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            byte[] pdf = File.ReadAllBytes(output);
            TestAssert.Contains("[5.76 2.88 ] 12.96 d", Encoding.ASCII.GetString(pdf));
            if (baseline is null) baseline = pdf;
            else TestAssert.True(baseline.AsSpan().SequenceEqual(pdf), "Office dash-offset units must survive source-coordinate rescaling.");
        }
    }

    public static void PptxSvgComposedDashOffsetOverflowKeepsFillAndSibling()
    {
        foreach (var probe in new[] { (Width: "1e308", Offset: "4"), (Width: "4", Offset: "1e308") })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                  <path d="M0 0H40V40H0Z" fill="#00FF00" stroke="#FF0000" stroke-width="{probe.Width}" stroke-dasharray="8 4" stroke-dashoffset="{probe.Offset}"/>
                  <path d="M50 25H90" fill="none" stroke="#0000FF"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            TestAssert.Contains("0 1 0 rg", pdf);
            TestAssert.Contains("0 0 1 RG", pdf);
            TestAssert.True(!pdf.Contains("1 0 0 RG", StringComparison.Ordinal), "Overflowing dash phase must omit only the unusable stroke.");
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"), "Composed dash phase overflow must diagnose.");
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Composed dash phase overflow must keep the picture.");
        }
    }

    public static void PptxSvgSquareDashMatchesOfficePaintedFootprint()
    {
        foreach (double width in new[] { 3d, 6d })
        foreach (bool combinedPaint in new[] { false, true })
        {
            byte[]? baseline = null;
            foreach (double size in new[] { .1d, 100d, 1000d })
            {
                string edges = combinedPaint
                    ? FormattableString.Invariant($"V{size * .32}H{size * .85}V{size * .25}Z")
                    : FormattableString.Invariant($"H{size * .85}");
                string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                    <svg viewBox="0 0 {size * 2} {size}" xmlns="http://www.w3.org/2000/svg">
                      <path d="M{size * .15} {size * .25}{edges}" fill="{(combinedPaint ? "#00FF00" : "none")}"
                            stroke="#0000FF" stroke-width="{size * width / 100}" stroke-linecap="square"
                            stroke-dasharray="{size * .08} {size * .04}" stroke-dashoffset="3" stroke-opacity="0.25"/>
                    </svg>
                    """));
                string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                OoxPdfConverter.Convert(input, output);
                byte[] bytes = File.ReadAllBytes(output);
                string pdf = Encoding.ASCII.GetString(bytes);
                Match dash = Regex.Match(pdf, @"\[([\d.]+) ([\d.]+) \] [-\d.]+ d");
                TestAssert.True(dash.Success, "The production picture must retain a dashed stroke.");
                double draw = double.Parse(dash.Groups[1].Value, CultureInfo.InvariantCulture);
                double gap = double.Parse(dash.Groups[2].Value, CultureInfo.InvariantCulture);
                List<double> widths = ReadPdfStrokeWidths(pdf);
                TestAssert.Equal(1, widths.Count);
                // A PDF square cap adds half a width at each dash end. Office's
                // painted dash/gap stay 8/4 source units, at 0.72 points per unit.
                TestAssert.True(Math.Abs(draw + widths[0] - 5.76d) < .001d, "Square caps must not expand the Office painted dash footprint.");
                TestAssert.True(Math.Abs(gap - widths[0] - 2.88d) < .001d, "Square caps must retain the Office white gap.");
                TestAssert.Contains("2 J", pdf);
                TestAssert.Contains("/CA 0.25", pdf);
                TestAssert.Equal(1, Regex.Matches(pdf, @"(?m)^S\r?$").Count);
                TestAssert.Equal(combinedPaint ? 1 : 0,
                    Regex.Matches(pdf, @"(?m)^0 1 0 rg\s+(?:[-\d.]+ [-\d.]+ [ml]\s+)+h\s+f\r?$").Count);
                if (baseline is null) baseline = bytes;
                else TestAssert.True(baseline.AsSpan().SequenceEqual(bytes), "Square dash paint must survive source-coordinate rescaling.");
            }
        }
    }

    public static void PptxSvgSquareDashCompensationOverflowKeepsFillAndSibling()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0H40V40H0Z" fill="#00FF00" stroke="#FF0000" stroke-width="7e307" stroke-linecap="square" stroke-dasharray="8e307 8e307"/>
              <path d="M50 25H90" fill="none" stroke="#0000FF"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 1 0 rg", pdf);
        TestAssert.Contains("0 0 1 RG", pdf);
        TestAssert.True(!pdf.Contains("1 0 0 RG", StringComparison.Ordinal), "Overflow in the cap-adjusted gap must omit only the unusable stroke.");
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"), "Unrepresentable cap-adjusted dash state must diagnose.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Dash compensation must retain the picture and sibling paint.");
    }

    public static void PptxSvgSquareDashPreservesNormalizedPatternCycle()
    {
        foreach (var probe in new[]
        {
            (Width: 3d, Pattern: new[] { 12d, 8d, 10d }, PdfDash: "[6.48 7.92 5.04 10.8 3.6 9.36 ] 6.48 d"),
            (Width: 6d, Pattern: new[] { 10d, 4d, 8d, 6d }, PdfDash: "[2.88 7.2 1.44 8.64 ] 12.96 d"),
        })
        {
            byte[]? baseline = null;
            foreach (double size in new[] { .1d, 100d, 1000d })
            {
                string dash = string.Join(" ", probe.Pattern.Select(length => (size * length / 100d).ToString("R", CultureInfo.InvariantCulture)));
                string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                    <svg viewBox="0 0 {size * 2} {size}" xmlns="http://www.w3.org/2000/svg">
                      <path d="M{size * .15} {size * .25}H{size * .85}" fill="none" stroke="#0000FF" stroke-width="{size * probe.Width / 100}" stroke-linecap="square" stroke-dasharray="{dash}" stroke-dashoffset="3"/>
                    </svg>
                    """));
                string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                OoxPdfConverter.Convert(input, output);
                byte[] pdf = File.ReadAllBytes(output);
                TestAssert.Contains(probe.PdfDash, Encoding.ASCII.GetString(pdf));
                if (baseline is null) baseline = pdf;
                else TestAssert.True(baseline.AsSpan().SequenceEqual(pdf), "Normalized odd and multi-pair dash cycles must survive source-coordinate rescaling.");
            }
        }
    }

    public static void PptxSvgSquareDashRetainsUnqualifiedBoundaryPatterns()
    {
        foreach (var probe in new[]
        {
            (Pattern: "6 4", PdfDash: "[4.32 2.88 ]"),
            (Pattern: "4 12", PdfDash: "[2.88 8.64 ]"),
            (Pattern: "0 4", PdfDash: "[0 2.88 ]"),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <path d="M15 25H85" fill="none" stroke="#0000FF" stroke-width="6" stroke-linecap="square" stroke-dasharray="{probe.Pattern}"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            TestAssert.Contains(probe.PdfDash, pdf);
            TestAssert.Contains("0 0 1 RG", pdf);
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Unqualified boundary patterns must retain finite approximate stroke paint.");
        }
    }

    public static void PptxSvgRoundDashUsesFlatInteriorsAndVisibleTerminalCaps()
    {
        foreach (var probe in new[]
        {
            (Length: 70d, Phase: 0d, First: 15d, Last: 83d, Caps: 2),
            (Length: 70d, Phase: 1d, First: 15d, Last: 85d, Caps: 2),
            (Length: 70d, Phase: 1.5d, First: 18d, Last: 85d, Caps: 2),
            (Length: 70d, Phase: -1d, First: 15d, Last: 85d, Caps: 2),
            (Length: 64d, Phase: 0d, First: 15d, Last: 79d, Caps: 2),
            (Length: 68d, Phase: 0d, First: 15d, Last: 83d, Caps: 2),
            (Length: 72d, Phase: 0d, First: 15d, Last: 83d, Caps: 1),
        })
        {
            byte[]? baseline = null;
            foreach (double size in new[] { .1d, 100d, 1000d })
            {
                string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                    <svg viewBox="0 0 {size * 2} {size}" xmlns="http://www.w3.org/2000/svg">
                      <path d="M{size * .15} {size * .25}H{size * (15 + probe.Length) / 100}" fill="none" stroke="#0000FF" stroke-width="{size * .06}" stroke-linecap="round" stroke-dasharray="{size * .08} {size * .04}" stroke-dashoffset="{probe.Phase}"/>
                    </svg>
                    """));
                string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                OoxPdfConverter.Convert(input, output);
                byte[] bytes = File.ReadAllBytes(output);
                string pdf = Encoding.ASCII.GetString(bytes);
                TestAssert.Contains("0 J", pdf);
                TestAssert.True(!pdf.Contains("1 J", StringComparison.Ordinal), "Interior dashes must retain a flat white gap.");
                TestAssert.Equal(probe.Caps, Regex.Matches(pdf, @"(?m)^f\r?$").Count);
                TestAssert.Equal(probe.Caps * 2, Regex.Matches(pdf, @"(?m)^.* c\r?$").Count);
                if (probe.Caps > 0)
                {
                    MatchCollection moves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) m\r?$");
                    TestAssert.Equal(probe.Caps + 1, moves.Count);
                    double lineStart = double.Parse(moves[0].Groups[1].Value, CultureInfo.InvariantCulture);
                    double first = double.Parse(moves[1].Groups[1].Value, CultureInfo.InvariantCulture);
                    TestAssert.True(Math.Abs(first - lineStart - (probe.First - 15d) * .72d) < .001d, "First cap must sit on the first visible dash, including initial gaps.");
                    if (probe.Caps == 2)
                    {
                        double last = double.Parse(moves[2].Groups[1].Value, CultureInfo.InvariantCulture);
                        TestAssert.True(Math.Abs(last - lineStart - (probe.Last - 15d) * .72d) < .001d, "Last cap must sit on the last visible dash within the endpoint region.");
                    }
                }
                if (baseline is null) baseline = bytes;
                else TestAssert.True(baseline.AsSpan().SequenceEqual(bytes), "Visible terminal caps must survive source-coordinate rescaling.");
            }
        }
    }

    public static void PptxSvgRoundDashUnqualifiedPathsRetainNativeStroke()
    {
        string manySubpaths = string.Join(" ", Enumerable.Repeat("M15 25H85", 129));
        foreach (var probe in new[]
        {
            (Data: "M15 25H85", Alpha: "stroke-opacity=\"0.5\"", Dash: "8 4"),
            (Data: "M15 25C30 0 70 50 85 25", Alpha: "", Dash: "8 4"),
            (Data: "M15 25H85V70", Alpha: "", Dash: "8 4"),
            (Data: "M15 25H85V70Z", Alpha: "", Dash: "8 4"),
            (Data: "M15 25H85", Alpha: "", Dash: "12 8 10"),
            (Data: "M15 25H15", Alpha: "", Dash: "8 4"),
            (Data: "M15 25H85", Alpha: "", Dash: "1e-12 1e-12"),
            (Data: "M15 25H85A10 10 0 0 1 95 35", Alpha: "", Dash: "8 4"),
            (Data: "M15 25H1e308", Alpha: "", Dash: "8 4"),
            (Data: manySubpaths, Alpha: "", Dash: "8 4"),
            (Data: "M15 25H18", Alpha: "", Dash: "8 4"),
            (Data: "M15 25H17", Alpha: "stroke-dashoffset=\"1.5\" stroke-opacity=\"0.5\"", Dash: "8 4"),
            (Data: "M15 25H18", Alpha: "stroke-dashoffset=\"1.5\" stroke-opacity=\"0.5\"", Dash: "8 4"),
            (Data: "M15 25H23", Alpha: "", Dash: "8 4"),
            (Data: "M15 25H27", Alpha: "stroke-opacity=\"0.5\"", Dash: "8 4"),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <path d="{probe.Data}" fill="none" stroke="#0000FF" stroke-width="6" stroke-linecap="round" stroke-dasharray="{probe.Dash}" {probe.Alpha}/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            TestAssert.Contains("1 J", pdf);
            TestAssert.Equal(1, Regex.Matches(pdf, @"(?m)^S\r?$").Count);
            TestAssert.Equal(0, Regex.Matches(pdf, @"(?m)^f\r?$").Count);
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Unqualified round-dash paths must retain native stroke fallback.");
            TestAssert.True(!pdf.Contains("NaN", StringComparison.Ordinal) && !pdf.Contains("Infinity", StringComparison.Ordinal), "The fallback must retain finite PDF paint.");
        }
    }

    public static void PptxSvgRoundDashTerminalCapsPreserveStretchedViewportGeometry()
    {
        byte[]? baseline = null;
        foreach (double size in new[] { .1d, 100d, 1000d })
        {
            string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                <svg viewBox="0 0 {size} {size}" xmlns="http://www.w3.org/2000/svg">
                  <path d="M{size * .15} {size * .25}H{size * .85} M{size * .25} {size * .15}V{size * .85} M{size * .35} {size * .8}L{size * .75} {size * .25}" fill="none" stroke="#0000FF" stroke-width="{size * .06}" stroke-linecap="round" stroke-dasharray="{size * .08} {size * .04}"/>
                </svg>
                """));
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            byte[] bytes = File.ReadAllBytes(output);
            string pdf = Encoding.ASCII.GetString(bytes);
            TestAssert.Contains("1.333 0 0 0.667", pdf);
            TestAssert.Contains("0 J", pdf);
            TestAssert.Equal(1, Regex.Matches(pdf, @"(?m)^S\r?$").Count);
            TestAssert.Equal(6, Regex.Matches(pdf, @"(?m)^f\r?$").Count);
            MatchCollection moves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) m\r?$");
            TestAssert.Equal(9, moves.Count);
            double X(int index) => double.Parse(moves[index].Groups[1].Value, CultureInfo.InvariantCulture);
            double Y(int index) => double.Parse(moves[index].Groups[2].Value, CultureInfo.InvariantCulture);
            MatchCollection curves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) c\r?$");
            TestAssert.Equal(12, curves.Count);
            double TipX(int index) => double.Parse(curves[index].Groups[5].Value, CultureInfo.InvariantCulture);
            TestAssert.True(Math.Abs((TipX(0) - X(0)) * 1.333d + 4.32d) < .003d, "The first horizontal cap must preserve its stretched outward radius.");
            TestAssert.True(Math.Abs((TipX(2) - X(0)) * 1.333d - 102.24d) < .003d, "The last horizontal cap must sit on source dash end 83, before the trailing gap.");
            TestAssert.True(Math.Abs((Y(6) - Y(1)) * .667d + 48.96d) < .002d, "The last vertical cap must retain the viewport's independent vertical scale.");
            if (baseline is null) baseline = bytes;
            else TestAssert.True(baseline.AsSpan().SequenceEqual(bytes), "Stretched terminal caps must survive source-coordinate rescaling.");
        }
    }

    public static void PptxSvgRoundDashCapsStayWithinOfficeEndpointRegions()
    {
        foreach (var probe in new[]
        {
            (Width: 3, Length: 27, Phase: 3, Caps: 0, CapRightFromStart: 0d),
            (Width: 3, Length: 70, Phase: 0, Caps: 1, CapRightFromStart: 0d),
            (Width: 3, Length: 70, Phase: 3, Caps: 1, CapRightFromStart: 70d),
            (Width: 6, Length: 72, Phase: 0, Caps: 1, CapRightFromStart: 0d),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <path d="M15 25H{15 + probe.Length}" fill="none" stroke="#0000FF" stroke-width="{probe.Width}" stroke-linecap="round" stroke-dasharray="8 4" stroke-dashoffset="{probe.Phase}"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            TestAssert.Contains("0 J", pdf);
            TestAssert.Equal(probe.Caps, Regex.Matches(pdf, @"(?m)^f\r?$").Count);
            MatchCollection moves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) m\r?$");
            TestAssert.Equal(probe.Caps + 1, moves.Count);
            if (probe.Caps == 1)
            {
                double start = double.Parse(moves[0].Groups[1].Value, CultureInfo.InvariantCulture);
                double cap = double.Parse(moves[1].Groups[1].Value, CultureInfo.InvariantCulture);
                TestAssert.True(Math.Abs(cap - start - probe.CapRightFromStart * .72d) < .001d, "A cap must retain the independently observed Office endpoint region.");
            }
        }
    }

    public static void PptxSvgRoundDashPartialTerminalCapsDoNotPaintInteriorGaps()
    {
        foreach (var probe in new[] { (Length: 70, Phase: 1), (Length: 62, Phase: 0) })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <path d="M15 25H{15 + probe.Length}" fill="none" stroke="#0000FF" stroke-width="6" stroke-linecap="round" stroke-dasharray="8 4" stroke-dashoffset="{probe.Phase}"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            MatchCollection moves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) m\r?$");
            MatchCollection curves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) c\r?$");
            TestAssert.Equal(3, moves.Count);
            TestAssert.Equal(4, curves.Count);
            double start = double.Parse(moves[0].Groups[1].Value, CultureInfo.InvariantCulture);
            double last = start + probe.Length * .72d;
            for (int index = 0; index < curves.Count; index++)
            foreach (int group in new[] { 1, 3, 5 })
            {
                double x = double.Parse(curves[index].Groups[group].Value, CultureInfo.InvariantCulture);
                TestAssert.True(index < 2 ? x <= start + .001d : x >= last - .001d,
                    "A terminal cap must stay outward of its dash end, retaining the adjacent partial-dash gap.");
            }
        }
    }

    public static void PptxSvgRoundDashUnpaintedShortPathsUseOfficeSolidFallback()
    {
        foreach (int width in new[] { 3, 6, 9 })
        foreach (int length in new[] { 2, 3 })
        {
            byte[]? baseline = null;
            foreach (double size in new[] { .1d, 100d, 1000d })
            {
                string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                    <svg viewBox="0 0 {size * 2} {size}" xmlns="http://www.w3.org/2000/svg">
                      <path d="M{size * .15} {size * .25}H{size * (15 + length) / 100}" fill="none" stroke="#0000FF" stroke-width="{size * width / 100}" stroke-linecap="round" stroke-dasharray="{size * .08} {size * .04}" stroke-dashoffset="{9d / width}"/>
                    </svg>
                    """));
                string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                var diagnostics = new List<OoxPdfDiagnostic>();
                OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
                byte[] bytes = File.ReadAllBytes(output);
                string pdf = Encoding.ASCII.GetString(bytes);
                TestAssert.Contains("[] 0 d", pdf);
                TestAssert.Contains("1 J", pdf);
                TestAssert.Equal(2, Regex.Matches(pdf, @"(?m)^S\r?$").Count);
                MatchCollection moves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) m\r?$");
                MatchCollection lines = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) l\r?$");
                TestAssert.Equal(2, moves.Count);
                TestAssert.Equal(2, lines.Count);
                TestAssert.Equal(moves[0].Value, moves[1].Value);
                TestAssert.Equal(lines[0].Value, lines[1].Value);
                TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "The opaque Office short-line fallback must retain the picture.");
                if (baseline is null) baseline = bytes;
                else TestAssert.True(baseline.AsSpan().SequenceEqual(bytes), "Solid fallback geometry must survive source-coordinate rescaling.");
            }
        }
    }

    public static void PptxSvgRoundDashUnpaintedPathFallbackIsOpaqueAndLocal()
    {
        foreach (bool whollyUnpainted in new[] { false, true })
        foreach (bool transparent in new[] { false, true })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 200 100" xmlns="http://www.w3.org/2000/svg">
                  <path d="M15 25H17 M25 15V{(whollyUnpainted ? "17" : "85")}" fill="none" stroke="#0000FF" stroke-width="6" stroke-linecap="round" stroke-dasharray="8 4" stroke-dashoffset="1.5" stroke-opacity="{(transparent ? "0.5" : "1")}"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            bool solidFallback = whollyUnpainted && !transparent;
            TestAssert.Equal(solidFallback ? 2 : 1, Regex.Matches(pdf, @"(?m)^S\r?$").Count);
            TestAssert.Equal(0, Regex.Matches(pdf, @"(?m)^f\r?$").Count);
            if (transparent)
            {
                TestAssert.Contains("/CA 0.5", pdf);
                TestAssert.True(!pdf.Contains("[] 0 d", StringComparison.Ordinal), "Unqualified alpha must retain native dash paint without opaque augmentation.");
            }
            if (solidFallback)
            {
                MatchCollection moves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) m\r?$");
                MatchCollection lines = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) l\r?$");
                TestAssert.Equal(4, moves.Count);
                TestAssert.Equal(4, lines.Count);
                TestAssert.Equal(moves[0].Value, moves[2].Value);
                TestAssert.Equal(lines[0].Value, lines[2].Value);
                TestAssert.Equal(moves[1].Value, moves[3].Value);
                TestAssert.Equal(lines[1].Value, lines[3].Value);
            }
            else
            {
                TestAssert.True(!pdf.Contains("[] 0 d", StringComparison.Ordinal), "A mixed painted path must retain its existing dash paint.");
            }
        }
    }

    public static void PptxSvgRoundDashSingleVisibleDashKeepsOfficeEndpointRegions()
    {
        foreach (var probe in new[]
        {
            (Width: 3, Length: 4, PhaseSource: 9, Caps: 1, CapPosition: 4d),
            (Width: 3, Length: 12, PhaseSource: 0, Caps: 1, CapPosition: 0d),
            (Width: 3, Length: 15, PhaseSource: 9, Caps: 0, CapPosition: 0d),
            (Width: 6, Length: 12, PhaseSource: 0, Caps: 1, CapPosition: 0d),
            (Width: 6, Length: 15, PhaseSource: 9, Caps: 1, CapPosition: 3d),
        })
        foreach (bool stretched in new[] { false, true })
        {
            byte[]? baseline = null;
            foreach (double size in new[] { .1d, 100d, 1000d })
            {
                string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                    <svg viewBox="0 0 {size * (stretched ? 1 : 2)} {size}" xmlns="http://www.w3.org/2000/svg">
                      <path d="M{size * .15} {size * .25}H{size * (15 + probe.Length) / 100}" fill="none" stroke="#0000FF" stroke-width="{size * probe.Width / 100}" stroke-linecap="round" stroke-dasharray="{size * .08} {size * .04}" stroke-dashoffset="{(double)probe.PhaseSource / probe.Width}"/>
                    </svg>
                    """));
                string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                OoxPdfConverter.Convert(input, output);
                byte[] bytes = File.ReadAllBytes(output);
                string pdf = Encoding.ASCII.GetString(bytes);
                TestAssert.Contains("0 J", pdf);
                TestAssert.Equal(1, Regex.Matches(pdf, @"(?m)^S\r?$").Count);
                TestAssert.Equal(probe.Caps, Regex.Matches(pdf, @"(?m)^f\r?$").Count);
                TestAssert.Equal(probe.Caps * 2, Regex.Matches(pdf, @"(?m)^.* c\r?$").Count);
                MatchCollection moves = Regex.Matches(pdf, @"(?m)^([-\d.]+) ([-\d.]+) m\r?$");
                TestAssert.Equal(probe.Caps + 1, moves.Count);
                if (probe.Caps == 1)
                {
                    double start = double.Parse(moves[0].Groups[1].Value, CultureInfo.InvariantCulture);
                    double cap = double.Parse(moves[1].Groups[1].Value, CultureInfo.InvariantCulture);
                    double meanScale = stretched ? 1.08d : .72d;
                    TestAssert.True(Math.Abs(cap - start - probe.CapPosition * meanScale) < .002d,
                        "A single visible dash must retain the independently measured Office endpoint cap position.");
                }
                if (baseline is null) baseline = bytes;
                else TestAssert.True(baseline.AsSpan().SequenceEqual(bytes), "Single-dash endpoint regions must survive source-coordinate rescaling.");
            }
        }
    }

    private static List<double> ReadPdfStrokeWidths(string pdf)
    {
        var widths = new List<double>();
        var states = new Stack<(double A, double B, double C, double D, double Width)>();
        (double A, double B, double C, double D, double Width) state = (1d, 0d, 0d, 1d, 1d);
        double startX = 0d, startY = 0d, endX = 0d, endY = 0d;
        foreach (string line in pdf.Split('\n'))
        {
            string[] words = line.Trim().Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (words.Length == 0) continue;
            double Number(int index) => double.Parse(words[index], CultureInfo.InvariantCulture);
            switch (words[^1])
            {
                case "q": states.Push(state); break;
                case "Q": state = states.Pop(); break;
                case "cm":
                    double a = Number(0), b = Number(1), c = Number(2), d = Number(3);
                    state = (state.A * a + state.C * b, state.B * a + state.D * b,
                        state.A * c + state.C * d, state.B * c + state.D * d, state.Width);
                    break;
                case "w": state.Width = Number(0); break;
                case "m": startX = endX = Number(0); startY = endY = Number(1); break;
                case "l": endX = Number(0); endY = Number(1); break;
                case "S":
                case "B":
                case "B*":
                    double dx = endX - startX, dy = endY - startY;
                    double sourceLength = Math.Sqrt(dx * dx + dy * dy);
                    double pageLength = Math.Sqrt(Math.Pow(state.A * dx + state.C * dy, 2) + Math.Pow(state.B * dx + state.D * dy, 2));
                    widths.Add(state.Width * Math.Abs(state.A * state.D - state.B * state.C) * sourceLength / pageLength);
                    break;
            }
        }
        return widths;
    }

    // RV07: default objectBoundingBox gradients normalize into path space.
    public static void PptxSyntheticSvgObjectBoundingBoxGradientVariesAcrossStrips()
    {
        AssertSvgGradientPaint(20, 1, 0, "FC0003", "0300FC", topToBottom: false);
    }

    // RV07: vertical gradients tessellate along the dominant axis.
    public static void PptxSyntheticSvgVerticalGradientVariesTopToBottom()
    {
        AssertSvgGradientPaint(100, 0, 1, "FC0003", "0300FC", topToBottom: true);
    }

    // RV07: diagonal gradients project onto the dominant axis.
    public static void PptxSyntheticSvgDiagonalGradientProjectsOntoDominantAxis()
    {
        AssertSvgGradientPaint(100, 1, 1, "BE0041", "4100BE", topToBottom: false);
    }

    private static void AssertSvgGradientPaint(int sourceHeight, int x2, int y2,
        string startColor, string endColor, bool topToBottom)
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = RenderSyntheticSvgPicture(FormattableString.Invariant($"""
            <svg viewBox="0 0 100 {sourceHeight}" xmlns="http://www.w3.org/2000/svg">
              <linearGradient id="g" x1="0" y1="0" x2="{x2}" y2="{y2}">
                <stop offset="0" stop-color="#FF0000"/>
                <stop offset="1" stop-color="#0000FF"/>
              </linearGradient>
              <path d="M0 0 H100 V{sourceHeight} H0 Z" fill="url(#g)"/>
            </svg>
            """), diagnostics: diagnostics);
        TestAssert.Equal(0, diagnostics.Count);

        var strips = DocxParagraphShadingTests.ReadRectangles(pdf).ToArray();
        // The authored picture occupies x=[72,216], y=[396,468] in PDF points.
        // Sample inside the two ends of each axis and away from the center seams.
        string left = ColorAt(72.72, 433), right = ColorAt(215.28, 433);
        string top = ColorAt(145, 467.28), bottom = ColorAt(145, 396.72);
        var (start, end, crossStart, crossEnd) = topToBottom
            ? (top, bottom, left, right)
            : (left, right, top, bottom);
        TestAssert.Equal(startColor, start);
        TestAssert.Equal(endColor, end);
        TestAssert.Equal(crossStart, crossEnd);
        TestAssert.True(crossStart != start && crossStart != end, "The middle of the gradient must have an intermediate color.");

        string ColorAt(double x, double y) => strips.Single(strip =>
            strip.X < x && x < strip.X + strip.Width && strip.Y < y && y < strip.Y + strip.Height).Color;
    }

    // RV07: path transforms shift emitted coordinates.
    public static void PptxSyntheticSvgTranslateShiftsPath()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V100 H0 Z" fill="#FF0000" transform="translate(10,20)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("86.4 453.6 m", pdf);
        TestAssert.Contains("230.4 453.6 l", pdf);
    }

    // RV07: path scale transforms scale emitted coordinates.
    public static void PptxSyntheticSvgScaleScalesPath()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V100 H0 Z" fill="#FF0000" transform="scale(2)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 468 m", pdf);
        TestAssert.Contains("360 468 l", pdf);
    }

    // RV07: path rotation rotates emitted coordinates.
    public static void PptxSyntheticSvgRotateTurnsPath()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V100 H0 Z" fill="#FF0000" transform="rotate(90)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 468 m", pdf);
        TestAssert.Contains("72 396 l", pdf);
        TestAssert.Contains("-72 396 l", pdf);
    }

    // RV07: ancestor group transforms apply to nested paths.
    public static void PptxSyntheticSvgGroupTransformShiftsNestedPath()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <g transform="translate(0,20)"><path d="M0 0 H100 V100 H0 Z" fill="#FF0000"/></g>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 453.6 m", pdf);
    }

    // RV07: unsupported transforms skip the path with a diagnostic while siblings render.
    public static void PptxSyntheticSvgUnsupportedTransformSkipsPath()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V100 H0 Z" fill="#FF0000"/>
              <path d="M10 10 H20 V20 H10 Z" fill="#FF0000" transform="bogus(1)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unsupported transforms", StringComparison.Ordinal)), "Unsupported transforms must diagnose.");
        TestAssert.Contains("72 468 m", pdf);
        TestAssert.DoesNotContain("86.4 460.8 m", pdf);
    }

    // RV07: style-attribute fills paint like fill attributes.
    public static void PptxSyntheticSvgStyleFillPaintsLikeFillAttribute()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 20" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V20 H0 Z" style="fill:#00FF00"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 1 0 rg", pdf);
    }

    // RV07: style fills win over fill attributes per CSS priority.
    public static void PptxSyntheticSvgStyleFillBeatsFillAttribute()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 20" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V20 H0 Z" fill="#FF0000" style="fill:#0000FF"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 0 1 rg", pdf);
        TestAssert.DoesNotContain("1 0 0 rg", pdf);
    }

    // RV07: fill opacity emits a matching transparency group.
    public static void PptxSyntheticSvgFillOpacityEmitsTransparency()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 20" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V20 H0 Z" fill="#FF0000" fill-opacity="0.5"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/GS50000F100000S gs", pdf);
        TestAssert.Contains("1 0 0 rg", pdf);
    }

    // RV07: style named strokes resolve while the default black fill renders (second falsification: the diagnose expectation pinned hex-only parsing and was never Office-measured).
    public static void PptxSyntheticSvgStyleNamedStrokeRenders()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 20" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V20 H0 Z" style="stroke:blue"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\n0 g\n", pdf.Replace("\r\n", "\n"));
        TestAssert.Contains("\n0 0 1 RG\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: stroked-only paths render their stroke instead of vanishing.
    public static void PptxSyntheticSvgStrokedOnlyPathRendersStroke()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("1.44 w", pdf);
        TestAssert.Contains("\nS\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: paths with both fill and stroke paint both.
    public static void PptxSyntheticSvgFillAndStrokePathPaintsBoth()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="#FF0000" stroke="#0000FF"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("0 0 1 RG", pdf);
        TestAssert.Contains("\nB\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: stroke widths scale from user units to points with the viewBox mapping.
    public static void PptxSyntheticSvgStrokeWidthScalesWithViewBox()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-width="2"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("2.88 w", pdf);
    }

    // RV07: a missing fill attribute defaults to black instead of vanishing the path.
    public static void PptxSyntheticSvgMissingFillDefaultsToBlack()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" stroke="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\n0 g\n", pdf.Replace("\r\n", "\n"));
        TestAssert.Contains("1 0 0 RG", pdf);
    }

    // RV07: gradient strokes diagnose while the fill still renders.
    public static void PptxSyntheticSvgGradientStrokeDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="#FF0000" stroke="url(#missing)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("stroke", StringComparison.Ordinal)), "Gradient strokes must diagnose.");
    }

    // RV07: dashed strokes render their pattern (second falsification: the diagnose-and-solid expectation pinned unmapped dashes and was never Office-measured).
    public static void PptxSyntheticSvgDashedStrokeRendersDash()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="#FF0000" stroke="#FF0000" stroke-dasharray="4 2"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("[5.76 2.88 ] 0 d", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"), "Mapped dashes must render without diagnostics.");
    }

    // RV07: group fills inherit into paths without their own fill.
    public static void PptxSyntheticSvgGroupFillInheritsToPath()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <g fill="#00FF00"><path d="M0 0 H100 V50 H0 Z"/></g>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 1 0 rg", pdf);
    }

    // RV07: group strokes inherit into paths without their own stroke.
    public static void PptxSyntheticSvgGroupStrokeInheritsToPath()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <g stroke="#0000FF"><path d="M0 0 H100 V50 H0 Z" fill="none"/></g>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 0 1 RG", pdf);
    }

    // RV07: element paint beats inherited paint (guard: cascade order never regresses).
    public static void PptxSyntheticSvgSelfAttributeBeatsInheritedStyle()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <g style="fill:#00FF00"><path d="M0 0 H100 V50 H0 Z" fill="#FF0000"/></g>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
    }

    // SVG stroke width inherits; the source value 3 scales by this viewport's 1.44.
    public static void PptxSyntheticSvgGroupStrokeWidthInherits()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <g stroke-width="3"><path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000"/></g>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("4.32 w", pdf);
    }

    // RV07: CSS named fills resolve instead of diagnosing.
    public static void PptxSyntheticSvgNamedColorFillRenders()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="red"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
    }

    // RV07: CSS named strokes resolve instead of vanishing.
    public static void PptxSyntheticSvgNamedColorStrokeRenders()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="blue"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0 0 1 RG", pdf);
    }

    // RV07: short hex fills expand per CSS instead of diagnosing.
    public static void PptxSyntheticSvgShortHexFillRenders()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="#F00"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
    }

    public static void PptxSyntheticSvgMalformedRgbFunctionFillDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="rgb(255,0,)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unparsable paint", StringComparison.Ordinal)), "An incomplete RGB color must diagnose.");
    }

    // RV07: rect elements render their box instead of diagnosing.
    public static void PptxSyntheticSvgRectRendersBox()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <rect x="0" y="0" width="100" height="50" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("72 468 m", pdf);
        TestAssert.Contains("216 396 l", pdf);
    }

    // RV07: circle elements render beziers instead of diagnosing.
    public static void PptxSyntheticSvgCircleRendersBeziers()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <circle cx="50" cy="25" r="10" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("158.4 432 m", pdf);
        TestAssert.Contains(" c\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: ellipse elements render beziers instead of diagnosing.
    public static void PptxSyntheticSvgEllipseRendersBeziers()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <ellipse cx="50" cy="25" rx="20" ry="10" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("172.8 432 m", pdf);
    }

    // RV07: line elements stroke their segment instead of diagnosing.
    public static void PptxSyntheticSvgLineRendersSegment()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <line x1="10" y1="10" x2="90" y2="40" fill="none" stroke="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("86.4 453.6 m", pdf);
        TestAssert.Contains("201.6 410.4 l", pdf);
    }

    // RV07: polyline elements stroke their points instead of diagnosing.
    public static void PptxSyntheticSvgPolylineRendersPoints()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <polyline points="10,10 90,10 90,40" fill="none" stroke="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("201.6 453.6 l", pdf);
        TestAssert.Contains("201.6 410.4 l", pdf);
    }

    // RV07: polygon elements fill their closed points instead of diagnosing.
    public static void PptxSyntheticSvgPolygonRendersClosedPoints()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <polygon points="10,10 90,10 50,40" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("86.4 453.6 m", pdf);
        TestAssert.Contains("144 410.4 l", pdf);
    }

    // RV07: rounded rect corners render beziers instead of diagnosing.
    public static void PptxSyntheticSvgRoundedRectRendersCorners()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <rect x="10" y="10" width="80" height="30" rx="5" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.Contains("93.6 453.6 m", pdf);
        TestAssert.Contains(" c\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: evenodd fill rules punch holes instead of filling them.
    public static void PptxSyntheticSvgEvenOddFillRulePunchesHole()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0H100V50H0Z M25 10H75V40H25 10Z" fill="#FF0000" fill-rule="evenodd"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\nf*\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: explicit nonzero fill rules keep the default operator (guard).
    public static void PptxSyntheticSvgNonzeroFillRuleKeepsOperator()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0H100V50H0Z" fill="#FF0000" fill-rule="nonzero"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\nf\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07-E2: source coordinate units must not determine printed gradient quality.
    public static void PptxSvgRadialSamplingIsInvariantToSourceCoordinateScale()
    {
        foreach (bool userSpace in new[] { false, true })
        {
            byte[]? baseline = null;
            foreach (int width in new[] { 10, 100, 1000 })
            {
                string units = userSpace
                    ? FormattableString.Invariant($"gradientUnits=\"userSpaceOnUse\" cx=\"{width / 2d}\" cy=\"{width / 4d}\" r=\"{width / 5d}\"")
                    : "cx=\"0.5\" cy=\"0.5\" r=\"0.2\"";
                string input = WriteSvgGradientDeck($"""
                    <svg viewBox="0 0 {width} {width / 2d}" xmlns="http://www.w3.org/2000/svg">
                      <defs><radialGradient id="g" {units}><stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/></radialGradient></defs>
                      <path d="M0 0H{width}V{width / 2d}H0Z" fill="url(#g)"/>
                    </svg>
                    """);
                string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                var diagnostics = new List<OoxPdfDiagnostic>();
                OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
                byte[] pdf = File.ReadAllBytes(output);
                TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" || d.Id == "PPTX_NODE_RENDER_FAILED"),
                    "Equivalent supported radial gradients should remain renderable.");
                if (baseline is null) { baseline = pdf; }
                else { TestAssert.True(baseline.AsSpan().SequenceEqual(pdf),
                    "Changing SVG coordinate units without changing printed geometry must preserve radial sampling and PDF bytes."); }
            }
        }
    }

    public static void PptxSyntheticSvgRadialGradientPaintsSmoothShading()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <defs><radialGradient id="g" cx="0.5" cy="0.5" r="0.5"><stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/></radialGradient></defs>
              <path d="M0 0H100V50H0Z" fill="url(#g)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/ShadingType 3", pdf);
        TestAssert.Contains("/C0 [1 0 0]", pdf);
        TestAssert.Contains("/C1 [0 0 1]", pdf);
        TestAssert.Contains("/Sh1 sh", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unresolvable", StringComparison.Ordinal)), "Resolvable radial gradients must render.");
    }

    public static void PptxSvgGradientStopColorsUseLocalDeclarationsAndCurrentColor()
    {
        const string literal = """<stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/>""";
        foreach (string kind in new[] { "linearGradient", "radialGradient" })
        {
            byte[] expected = RenderSvgOpacityTest(Svg(kind, "", literal));
            foreach (var (gradientColor, stops) in new[]
            {
                ("", """<stop offset="0" style="stop-color:red"/><stop offset="1" style="stop-color:blue"/>"""),
                ("", """
                    <stop offset="0" stop-color="blue" style="stop-color:red"/>
                    <stop offset="1" stop-color="red" style="stop-color:blue"/>
                    """),
                ("", """
                    <stop offset="0" stop-color="red" style="stop-color:bogus"/>
                    <stop offset="1" stop-color="blue"/>
                    """),
                (""" color="red" """, """
                    <stop offset="0" stop-color="currentColor"/>
                    <stop offset="1" color="green" style="color:blue;stop-color:currentColor"/>
                    """)
            })
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                byte[] actual = RenderSvgOpacityTest(Svg(kind, gradientColor, stops), diagnostics);
                TestAssert.True(actual.AsSpan().SequenceEqual(expected),
                    $"{kind} stops must paint their used color.");
                TestAssert.Equal(0, diagnostics.Count);
            }
        }

        static string Svg(string kind, string gradientColor, string stops) => $$"""
            <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50">
              <defs><{{kind}} id="g"{{gradientColor}}>{{stops}}</{{kind}}></defs>
              <path d="M0 0H100V50H0Z" fill="url(#g)"/>
            </svg>
            """;
    }

    public static void PptxSvgUniformNumericStopOpacityMatchesFillOpacity()
    {
        foreach (string kind in new[] { "linearGradient", "radialGradient" })
        foreach (double alpha in new[] { 0d, .25d, .5d, 1d })
        {
            string value = alpha.ToString(CultureInfo.InvariantCulture);
            string actual = $"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 100 50\"><defs><{kind} id=\"g\"><stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\"{value}\"/><stop offset=\"1\" stop-color=\"#0000FF\" stop-opacity=\"{value}\"/></{kind}></defs><path d=\"M0 0H100V50H0Z\" fill=\"url(#g)\" fill-opacity=\"0.5\" opacity=\"0.5\"/></svg>";
            string expected = $"<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 100 50\"><defs><{kind} id=\"g\"><stop offset=\"0\" stop-color=\"#FF0000\"/><stop offset=\"1\" stop-color=\"#0000FF\"/></{kind}></defs><path d=\"M0 0H100V50H0Z\" fill=\"url(#g)\" fill-opacity=\"{(alpha * .25d).ToString(CultureInfo.InvariantCulture)}\"/></svg>";
            var diagnostics = new List<OoxPdfDiagnostic>();
            TestAssert.True(RenderSvgOpacityTest(actual, diagnostics).AsSpan().SequenceEqual(RenderSvgOpacityTest(expected)),
                "Uniform stop alpha must match equivalent fill alpha, including node/fill multiplication and zero opacity.");
            TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" || d.Id == "PPTX_NODE_RENDER_FAILED"),
                "Qualified numeric uniform stop opacity must render without fallback diagnostics.");
        }
    }

    public static void PptxSvgNumericStopStyleMatchesPresentationOpacity()
    {
        foreach (string kind in new[] { "linearGradient", "radialGradient" })
        foreach (var (first, last) in new[] { ("0", "0"), (".25", ".75") })
        {
            byte[] expected = RenderSvgOpacityTest(Svg(kind, first, last, inlineStyle: false));
            var diagnostics = new List<OoxPdfDiagnostic>();
            byte[] actual = RenderSvgOpacityTest(Svg(kind, first, last, inlineStyle: true), diagnostics);
            TestAssert.True(actual.AsSpan().SequenceEqual(expected),
                $"{kind} must apply numeric inline opacity even when the presentation attribute is opaque.");
            TestAssert.Equal(0, diagnostics.Count);
        }

        static string Svg(string kind, string first, string last, bool inlineStyle) => $$"""
            <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50">
              <defs><{{kind}} id="g">
                <stop offset="0" stop-color="red" {{Opacity(first, inlineStyle)}}/>
                <stop offset="1" stop-color="blue" {{Opacity(last, inlineStyle)}}/>
              </{{kind}}></defs>
              <rect x="12" y="12" width="60" height="20" fill="lime"/>
              <path d="M0 0H100V50H0Z" fill="url(#g)"/>
            </svg>
            """;

        static string Opacity(string value, bool inlineStyle) => inlineStyle
            ? $"""stop-opacity="1" style="stop-opacity:{value}" """
            : $"""stop-opacity="{value}" """;
    }

    public static void PptxSvgDiscardedGradientStopsKeepOpacityFallback()
    {
        const string opaque = """<stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/>""";
        const string halfOpacity = """<stop offset="0" stop-color="#FF0000" stop-opacity=".5"/><stop offset="1" stop-color="#0000FF" stop-opacity=".5"/>""";
        foreach (string kind in new[] { "linearGradient", "radialGradient" })
        {
            byte[] expected = RenderSvgOpacityTest(Svg(kind, opaque));
            foreach (string discarded in new[]
            {
                """<stop offset="bad" stop-color="#00FF00" style="stop-opacity:.25"/>""",
                """<stop offset=".5" stop-color="unknown" style="stop-opacity:.25"/>"""
            })
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                byte[] actual = RenderSvgOpacityTest(Svg(kind, halfOpacity + discarded), diagnostics);
                TestAssert.True(actual.AsSpan().SequenceEqual(expected),
                    $"{kind} must retain opaque paint when an authored stop prevents numeric alpha admission.");
                TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" &&
                    d.Message.Contains("ignores stop-opacity on 3 gradient stops", StringComparison.Ordinal)),
                    $"{kind} must report the existing opacity fallback for all three stops.");
            }
        }

        static string Svg(string kind, string stops) => $$"""
            <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50">
              <defs><{{kind}} id="g">{{stops}}</{{kind}}></defs>
              <path d="M0 0H100V50H0Z" fill="url(#g)"/>
            </svg>
            """;
    }

    public static void PptxSvgZeroOpacityContainersMatchRemovedContent()
    {
        const string blue = "<path d=\"M0 0H100V50H0Z\" fill=\"#0000FF\"/>";
        const string hidden = "<text>Unused content</text><path d=\"M0 0H100V50H0Z\" fill=\"url(#g)\"/><path d=\"M10 5H90V45H10Z\" fill=\"#FF0000\" stroke=\"#00FF00\"/>";
        string Wrap(string contents, string attributes = "") => "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 100 50\" " + attributes + "><defs><linearGradient id=\"g\"><stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\"0.25\"/><stop offset=\"1\" stop-color=\"#0000FF\"/></linearGradient></defs>" + contents + "</svg>";
        byte[] emptyControl = RenderSvgOpacityTest(Wrap(""));
        byte[] blueControl = RenderSvgOpacityTest(Wrap(blue));
        foreach ((string actual, byte[] expected) in new[]
        {
            (Wrap(blue + hidden, "opacity=\"0\""), emptyControl),
            (Wrap(blue + "<g opacity=\"0.0\">" + hidden + "</g>"), blueControl),
            (Wrap(blue + "<g opacity=\"0\"><g opacity=\"1\">" + hidden + "</g></g>"), blueControl)
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            TestAssert.True(RenderSvgOpacityTest(actual, diagnostics).AsSpan().SequenceEqual(expected),
                "Zero-opacity containers must match removal of their contents, including nested unit-opacity descendants.");
            TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" || d.Id == "PPTX_NODE_RENDER_FAILED"),
                "Invisible containers must not activate unsupported-content or used-gradient diagnostics.");
        }
    }

    public static void PptxSvgUnqualifiedOpacityRetainsPaintAndDiagnostics()
    {
        string Wrap(string gradient, string root = "", string container = "") => "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 100 50\" " + root + "><defs><radialGradient id=\"g\">" + gradient + "</radialGradient></defs><g " + container + "><path d=\"M0 0H100V50H0Z\" fill=\"url(#g)\"/></g></svg>";
        const string opaque = "<stop offset=\"0\" stop-color=\"#FF0000\"/><stop offset=\"1\" stop-color=\"#0000FF\"/>";
        byte[] expected = RenderSvgOpacityTest(Wrap(opaque));
        foreach (string actual in new[]
        {
            Wrap("<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\"garbage\"/><stop offset=\"1\" stop-color=\"#0000FF\" style=\"stop-opacity:0.5\"/>"),
            Wrap("<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\"NaN\"/><stop offset=\"1\" stop-color=\"#0000FF\" style=\"stop-opacity:0.5\"/>"),
            Wrap(opaque).Replace("<g >", "<svg opacity=\".5\">", StringComparison.Ordinal).Replace("</g>", "</svg>", StringComparison.Ordinal)
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            TestAssert.True(RenderSvgOpacityTest(actual, diagnostics).AsSpan().SequenceEqual(expected),
                "Unqualified opacity must retain the previous opaque paint fallback.");
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT") &&
                !diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "The retained opacity fallback must diagnose without losing the picture.");
        }
    }

    public static void PptxSvgNumericContainerOpacityIsolatesOverlappingChildren()
    {
        const string paint = "<path d=\"M0 0H100V50H0Z\" fill=\"#0000FF\"/><path d=\"M10 5H90V45H10Z\" fill=\"#FF0000\"/>";
        foreach (string svg in new[]
        {
            "<svg viewBox=\"0 0 100 50\" opacity=\".5\">" + paint + "</svg>",
            "<svg viewBox=\"0 0 100 50\"><g opacity=\".5\">" + paint + "</g></svg>"
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(svg, diagnostics));
            TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/Subtype /Form").Count);
            TestAssert.Contains("/I true /K false", pdf);
            TestAssert.Contains("/ca 0.5 /CA 0.5", pdf);
            TestAssert.True(!diagnostics.Any(d => d.Id is "SVG_UNSUPPORTED_CONTENT" or "PPTX_NODE_RENDER_FAILED"), "Qualified numeric container alpha must retain both paints without fallback.");
        }
    }

    public static void PptxSvgNestedAndSiblingContainerOpacityPreservesPaintOrder()
    {
        const string svg = "<svg viewBox=\"0 0 100 50\"><g opacity=\".5\"><path d=\"M0 0H100V50H0Z\" fill=\"#0000FF\"/><g opacity=\".25\"><path d=\"M10 5H90V45H10Z\" fill=\"#FF0000\"/></g><path d=\"M25 10H75V40H25Z\" fill=\"#00FF00\"/></g><g opacity=\".75\"><path d=\"M30 15H70V35H30Z\"/></g></svg>";
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(svg, diagnostics));
        TestAssert.Equal(3, System.Text.RegularExpressions.Regex.Matches(pdf, "/Subtype /Form").Count);
        int blue = pdf.IndexOf("0 0 1 rg", StringComparison.Ordinal);
        int nested = pdf.IndexOf("/Tr1 Do", blue, StringComparison.Ordinal);
        int green = pdf.IndexOf("0 1 0 rg", nested, StringComparison.Ordinal);
        TestAssert.True(blue >= 0 && nested > blue && green > nested, "Nested invocation must remain between its surrounding sibling paints.");
        TestAssert.True(!diagnostics.Any(d => d.Id is "SVG_UNSUPPORTED_CONTENT" or "PPTX_NODE_RENDER_FAILED"), "Nested numeric groups must render without fallback.");
    }

    public static void PptxSvgContainerIsolationDepthHasDiagnosedFallback()
    {
        string opening = string.Concat(Enumerable.Repeat("<g opacity=\".5\">", 33));
        string closing = string.Concat(Enumerable.Repeat("</g>", 33));
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest("<svg viewBox=\"0 0 100 50\">" + opening + "<path d=\"M0 0H100V50H0Z\"/>" + closing + "</svg>", diagnostics));
        TestAssert.Equal(32, System.Text.RegularExpressions.Regex.Matches(pdf, "/Subtype /Form").Count);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("ignores opacity on 1 container", StringComparison.Ordinal)) && !diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Excess nesting must keep bounded painted output and diagnose the excluded alpha.");
    }


    public static void PptxSvgVaryingNumericRadialStopAlphaUsesOneVectorMask()
    {
        const string stops = "<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\".25\"/><stop offset=\".5\" stop-color=\"#00FF00\" stop-opacity=\".75\"/><stop offset=\"1\" stop-color=\"#0000FF\" stop-opacity=\".5\"/>";
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(VaryingRadialSvg(stops, bodyAttrs: "opacity=\".5\" fill-opacity=\".5\""), diagnostics));
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/S /Luminosity").Count);
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/Subtype /Form").Count);
        TestAssert.Equal(2, System.Text.RegularExpressions.Regex.Matches(pdf, "/ShadingType 3").Count);
        TestAssert.Contains("/ca 0.25 /CA 1 /SMask", pdf);
        TestAssert.Contains("/C0 [0.251 0.251 0.251]", pdf);
        TestAssert.Contains("/C1 [0.749 0.749 0.749]", pdf);
        TestAssert.Contains("/C1 [0.502 0.502 0.502]", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id is "SVG_UNSUPPORTED_CONTENT" or "PPTX_NODE_RENDER_FAILED"),
            "Admitted numeric radial stop alpha must render without an ignored-alpha diagnostic.");
    }

    public static void PptxSvgVaryingRadialMaskRestoresBeforeStrokeAndLaterPaint() =>
        AssertVaryingSvgMaskRestoration(VaryingRadialSvg, VaryingRadialStops);

    public static void PptxSvgVaryingLinearMaskRestoresBeforeStrokeAndLaterPaint() =>
        AssertVaryingSvgMaskRestoration(VaryingLinearSvg, VaryingLinearStops);

    private static void AssertVaryingSvgMaskRestoration(Func<string, string, string, string, string> buildSvg, string stops)
    {
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(buildSvg(stops, "",
            "stroke=\"#00FF00\" stroke-width=\"2\"",
            "<rect x=\"10\" y=\"5\" width=\"20\" height=\"15\" fill=\"#00FF00\"/>")));
        int start = pdf.IndexOf("stream\n", StringComparison.Ordinal) + "stream\n".Length;
        string page = pdf.Substring(start, pdf.IndexOf("endstream", start, StringComparison.Ordinal) - start);
        var stack = new Stack<bool>(); bool masked = false; int gradients = 0, strokes = 0, laterPaint = 0;
        foreach (string raw in page.Split('\n'))
        {
            string line = raw.Trim();
            if (line == "q") { stack.Push(masked); }
            else if (line == "Q") { masked = stack.Pop(); }
            else if (line.EndsWith(" gs", StringComparison.Ordinal) && line.StartsWith("/GSV", StringComparison.Ordinal)) { masked = true; }
            else if (line.EndsWith(" sh", StringComparison.Ordinal))
            {
                TestAssert.True(masked, "The clipped color shading must receive the varying mask."); gradients++;
            }
            else if (line == "S") { TestAssert.True(!masked, "The independently painted stroke must restore its mask."); strokes++; }
            else if (gradients > 0 && line == "f") { TestAssert.True(!masked, "Later paths must restore the prior mask state."); laterPaint++; }
        }
        TestAssert.Equal(1, gradients); TestAssert.Equal(1, strokes); TestAssert.Equal(1, laterPaint); TestAssert.Equal(0, stack.Count);
    }

    public static void PptxSvgVaryingRadialAlphaRetainsExcludedGeometryFallbacks()
    {
        foreach (string attrs in new[] { "spreadMethod=\"repeat\" r=\".2\"", "spreadMethod=\"reflect\" r=\".2\"",
            "gradientTransform=\"scale(.75,.6)\"", "fx=\".2\" fy=\".1\"" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            byte[] actual = RenderSvgOpacityTest(VaryingRadialSvg(VaryingRadialStops, attrs), diagnostics);
            byte[] opaque = RenderSvgOpacityTest(VaryingRadialSvg(VaryingRadialStops.Replace(" stop-opacity=\".25\"", string.Empty, StringComparison.Ordinal), attrs));
            TestAssert.True(actual.AsSpan().SequenceEqual(opaque), "Excluded varying-alpha geometry must retain prior color paint bytes.");
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)) &&
                !diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Excluded alpha must diagnose and preserve the picture.");
        }
        string tiny = "<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\".25\"/><stop offset=\".00001\" stop-color=\"#00FF00\" stop-opacity=\".5\"/><stop offset=\"1\" stop-color=\"#0000FF\"/>";
        var smallDiagnostics = new List<OoxPdfDiagnostic>();
        string smallPdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(VaryingRadialSvg(tiny), smallDiagnostics));
        TestAssert.True(!smallPdf.Contains("/S /Luminosity", StringComparison.Ordinal) && smallDiagnostics.Any(d => d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)),
            "Unrepresentable native stop intervals must retain diagnosed sampling.");
    }

    public static void PptxSvgVaryingRadialMaskBoundsStopCountAndIsolationDepth() =>
        AssertVaryingSvgMaskBounds(VaryingRadialSvg, VaryingRadialStops);

    public static void PptxSvgVaryingLinearMaskBoundsStopCountAndIsolationDepth() =>
        AssertVaryingSvgMaskBounds(VaryingLinearSvg, VaryingLinearStops);

    private static void AssertVaryingSvgMaskBounds(Func<string, string, string, string, string> buildSvg, string fixtureStops)
    {
        foreach (int count in new[] { 256, 257 })
        {
            string stops = string.Concat(Enumerable.Range(0, count).Select(i => "<stop offset=\"" +
                ((double)i / (count - 1)).ToString("R", CultureInfo.InvariantCulture) + "\" stop-color=\"#FF0000\" stop-opacity=\"" +
                (i == 0 ? ".25" : "1") + "\"/>"));
            var diagnostics = new List<OoxPdfDiagnostic>();
            string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(buildSvg(stops, "", "", ""), diagnostics));
            TestAssert.Equal(count == 256, pdf.Contains("/S /Luminosity", StringComparison.Ordinal));
            TestAssert.Equal(count > 256, diagnostics.Any(d => d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)));
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Stop-count admission must preserve fallback paint.");
        }
        foreach (int depth in new[] { 31, 32 })
        {
            string svg = buildSvg(fixtureStops, "", "", "");
            svg = svg.Replace("</defs>", "</defs>" + string.Concat(Enumerable.Repeat("<g opacity=\".5\">", depth)), StringComparison.Ordinal)
                .Replace("</svg>", string.Concat(Enumerable.Repeat("</g>", depth)) + "</svg>", StringComparison.Ordinal);
            var diagnostics = new List<OoxPdfDiagnostic>();
            string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(svg, diagnostics));
            TestAssert.Equal(32, System.Text.RegularExpressions.Regex.Matches(pdf, "/Subtype /Form").Count);
            TestAssert.Equal(depth == 31, pdf.Contains("/S /Luminosity", StringComparison.Ordinal));
            TestAssert.Equal(depth == 32, diagnostics.Any(d => d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)));
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Mask admission must preserve the maximum existing isolation depth.");
        }
        string mixed = buildSvg(fixtureStops, "", "",
            string.Concat(Enumerable.Repeat("<g opacity=\".5\">", 32)) +
            "<path d=\"M0 0H100V50H0Z\" fill=\"url(#paint)\"/>" + string.Concat(Enumerable.Repeat("</g>", 32)));
        var mixedDiagnostics = new List<OoxPdfDiagnostic>();
        string mixedPdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(mixed, mixedDiagnostics));
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(mixedPdf, "/S /Luminosity").Count);
        TestAssert.True(mixedDiagnostics.Any(d => d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)) &&
            !mixedDiagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "One admitted use must not suppress another use's depth fallback diagnostic.");
    }

    public static void PptxSvgVaryingNumericLinearStopAlphaUsesOneVectorMask()
    {
        const string stops = "<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\".25\"/><stop offset=\".5\" stop-color=\"#00FF00\" stop-opacity=\".75\"/><stop offset=\"1\" stop-color=\"#0000FF\" stop-opacity=\".5\"/>";
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(VaryingLinearSvg(stops, bodyAttrs: "opacity=\".5\" fill-opacity=\".5\""), diagnostics));
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/S /Luminosity").Count);
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/Subtype /Form").Count);
        TestAssert.Equal(2, System.Text.RegularExpressions.Regex.Matches(pdf, "/ShadingType 2").Count);
        TestAssert.Contains("/ca 0.25 /CA 1 /SMask", pdf);
        TestAssert.Contains("/C0 [0.251 0.251 0.251]", pdf);
        TestAssert.Contains("/C1 [0.749 0.749 0.749]", pdf);
        TestAssert.Contains("/C1 [0.502 0.502 0.502]", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id is "SVG_UNSUPPORTED_CONTENT" or "PPTX_NODE_RENDER_FAILED"),
            "Admitted numeric linear stop alpha must render without an ignored-alpha diagnostic.");
    }

    public static void PptxSvgVaryingLinearProjectionPreservesBoxAndUserUnits()
    {
        foreach ((double width, double height) in new[] { (144d, 72d), (216d, 36d) })
        {
            double[] box = LinearNativeMatrix(VaryingLinearSvg(VaryingLinearStops, "x2=\"1\" y2=\"1\""), width, height);
            TestAssert.Equal(width, box[0]); TestAssert.Equal(-height, box[1]);
            TestAssert.Equal(-width, box[2]); TestAssert.Equal(-height, box[3]);
            TestAssert.True(Math.Abs(LinearProjection(box, box[4] + width, box[5]) - .5d) < .00001d &&
                Math.Abs(LinearProjection(box, box[4], box[5] - height) - .5d) < .00001d,
                "Object-box diagonal projection must assign equal fractions to the right/top and left/bottom corners under stretch.");
            double[] user = LinearNativeMatrix(VaryingLinearSvg(VaryingLinearStops,
                "gradientUnits=\"userSpaceOnUse\" x2=\"100\" y2=\"50\""), width, height);
            TestAssert.True(Math.Abs(LinearProjection(user, user[4] + width, user[5]) - .8d) < .00001d &&
                Math.Abs(LinearProjection(user, user[4], user[5] - height) - .2d) < .00001d,
                "User-unit diagonal projection must retain source-unit fractions under stretch.");
        }
        double[] rounded = LinearNativeMatrix(VaryingLinearSvg(VaryingLinearStops, "x1=\".123456\" x2=\".987654\""), 144d, 72d);
        foreach (double fraction in new[] { 0d, 1d })
        {
            double actual = LinearProjection(rounded, 72d + fraction * 144d, rounded[5]);
            double expected = (fraction - .123456d) / (.987654d - .123456d);
            TestAssert.True(Math.Abs(actual - expected) <= .001d, "Serialized native projection must meet its corner-error bound.");
        }
        double[] scaled = LinearNativeMatrix(VaryingLinearSvg(VaryingLinearStops, "y2=\"1\"",
            "transform=\"translate(8,3) scale(.8,.7)\""), 144d, 72d);
        TestAssert.Equal(115.2d, scaled[0]); TestAssert.Equal(-50.4d, scaled[1]);
        TestAssert.Equal(-115.2d, scaled[2]); TestAssert.Equal(-50.4d, scaled[3]);
    }

    public static void PptxSvgVaryingLinearAlphaRetainsExcludedGeometryFallbacks()
    {
        foreach (string attrs in new[] { "spreadMethod=\"repeat\" x2=\".2\"", "spreadMethod=\"reflect\" x2=\".2\"",
            "gradientTransform=\"scale(.75,.6)\"", "x1=\"1\" x2=\"0\"", "x2=\"0\" y1=\"1\" y2=\"0\"",
            "x1=\".314159\" x2=\".31417\"" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            byte[] actual = RenderSvgOpacityTest(VaryingLinearSvg(VaryingLinearStops, attrs), diagnostics);
            byte[] opaque = RenderSvgOpacityTest(VaryingLinearSvg(VaryingLinearStops.Replace(" stop-opacity=\".25\"", string.Empty, StringComparison.Ordinal), attrs));
            TestAssert.True(actual.AsSpan().SequenceEqual(opaque), "Excluded varying linear geometry must retain prior sampled paint bytes.");
            TestAssert.True(diagnostics.Any(d => d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)) &&
                !diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Excluded linear alpha must diagnose without losing the picture.");
        }
        foreach (string stops in new[]
        {
            "<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\"garbage\"/><stop offset=\"1\" stop-color=\"#0000FF\" stop-opacity=\".5\"/>",
            "<stop offset=\"0\" stop-color=\"#FF0000\" style=\"stop-opacity:NaN\"/><stop offset=\"1\" stop-color=\"#0000FF\" stop-opacity=\".5\"/>",
            "<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\".25\"/><stop offset=\".00001\" stop-color=\"#00FF00\"/><stop offset=\"1\" stop-color=\"#0000FF\"/>"
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(VaryingLinearSvg(stops), diagnostics));
            TestAssert.True(!pdf.Contains("/S /Luminosity", StringComparison.Ordinal) && diagnostics.Any(d => d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)),
                "Excluded syntax or native stop spacing must retain diagnosed sampling.");
        }
        foreach (var (gradientAttrs, transform) in new[] {
            ("gradientUnits=\"userSpaceOnUse\" x2=\"100\"", "scale(.5,1)"),
            ("", "rotate(30,50,25)"), ("", "skewX(20)"), ("", "translate(100,0) scale(-1,1)") })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string bodyAttrs = "transform=\"" + transform + "\"";
            byte[] actual = RenderSvgOpacityTest(VaryingLinearSvg(VaryingLinearStops, gradientAttrs, bodyAttrs), diagnostics);
            byte[] opaque = RenderSvgOpacityTest(VaryingLinearSvg(VaryingLinearStops.Replace(" stop-opacity=\".25\"", string.Empty, StringComparison.Ordinal), gradientAttrs, bodyAttrs));
            TestAssert.True(actual.AsSpan().SequenceEqual(opaque) && diagnostics.Any(d => d.Message.Contains("ignores stop-opacity", StringComparison.Ordinal)),
                "Excluded SVG element transforms must retain their diagnosed sampling.");
        }
    }

    private const string VaryingLinearStops = VaryingRadialStops;
    private static string VaryingLinearSvg(string stops, string attrs = "", string bodyAttrs = "", string after = "") =>
        VaryingRadialSvg(stops, attrs, bodyAttrs, after).Replace("radialGradient", "linearGradient", StringComparison.Ordinal);
    private static double LinearProjection(double[] matrix, double x, double y) =>
        (matrix[3] * (x - matrix[4]) - matrix[2] * (y - matrix[5])) / (matrix[0] * matrix[3] - matrix[1] * matrix[2]);
    private static double[] LinearNativeMatrix(string svg, double width, double height)
    {
        string original = WriteSvgGradientDeck(svg), input = original;
        string output = Path.Combine(Path.GetTempPath(), "ooxpdf-svg-linear-projection-" + Guid.NewGuid().ToString("N") + ".pdf");
        try
        {
            var entries = new Dictionary<string, byte[]>();
            using (ZipArchive source = ZipFile.OpenRead(original))
            {
                foreach (ZipArchiveEntry entry in source.Entries)
                {
                    using var bytes = new MemoryStream(); using Stream stream = entry.Open(); stream.CopyTo(bytes);
                    entries.Add(entry.FullName, bytes.ToArray());
                }
            }
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            XDocument slide = XDocument.Parse(Encoding.UTF8.GetString(entries["ppt/slides/slide1.xml"]));
            XElement ext = slide.Descendants(a + "xfrm").Single().Element(a + "ext")!;
            ext.SetAttributeValue("cx", width * 12700d); ext.SetAttributeValue("cy", height * 12700d);
            entries["ppt/slides/slide1.xml"] = Encoding.UTF8.GetBytes(slide.ToString());
            input = TestFixtures.WriteTempPackage(".pptx", entries); OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            int start = pdf.IndexOf("stream\n", StringComparison.Ordinal) + "stream\n".Length;
            string page = pdf.Substring(start, pdf.IndexOf("endstream", start, StringComparison.Ordinal) - start);
            TestAssert.True(page.Split('\n').Any(line => line.Trim().EndsWith(" sh", StringComparison.Ordinal)), "Native linear paint must expose its projection matrix.");
            string matrix = page.Split('\n').Last(line => line.Trim().EndsWith(" cm", StringComparison.Ordinal));
            return matrix.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries).Take(6).Select(v => double.Parse(v, CultureInfo.InvariantCulture)).ToArray();
        }
        finally { File.Delete(original); if (input != original) { File.Delete(input); } File.Delete(output); }
    }

    private const string VaryingRadialStops = "<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\".25\"/><stop offset=\"1\" stop-color=\"#0000FF\"/>";
    private static string VaryingRadialSvg(string stops, string attrs = "", string bodyAttrs = "", string after = "") =>
        "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 100 50\"><defs><radialGradient id=\"paint\" " + attrs + ">" + stops +
        "</radialGradient></defs><path d=\"M0 0H100V50H0Z\" fill=\"url(#paint)\" " + bodyAttrs + "/>" + after + "</svg>";

    public static void PptxSvgLinearGradientStrokeUsesNativePatternAndMultipliesAlpha()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(LinearStrokeSvg(
            LinearStrokeStops.Replace("/>", " stop-opacity=\".5\"/>", StringComparison.Ordinal),
            pathAttrs: "opacity=\".5\" stroke-opacity=\".5\""), diagnostics));
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/PatternType 2").Count);
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/ShadingType 2").Count);
        TestAssert.Contains("/Pattern CS /Ps1 SCN", pdf);
        TestAssert.Contains("/ca 1 /CA 0.125", pdf);
        TestAssert.DoesNotContain("/SMask", pdf);
        TestAssert.DoesNotContain("/Subtype /Image", pdf);
        TestAssert.True(diagnostics.Count == 0, "Qualified numeric linear stroke alpha must render without fallback diagnostics.");
    }

    public static void PptxSvgGradientStrokesFollowPicturePlacementAndFormOwnership()
    {
        const string gradient = """gradientUnits="userSpaceOnUse" x1="10" y1="5" x2="90" y2="45" """;
        var local = new PdfPatternMatrix(115.2, -57.6, -57.6, -115.2, 86.4, 460.8);
        // The authored picture occupies (72, 396) to (216, 468) in PDF space.
        (int Rotation, bool FlipX, bool FlipY, PdfPatternMatrix PageMatrix)[] placements =
        [
            (0, false, false, local),
            (90, false, false, new(-57.6, -115.2, -115.2, 57.6, 172.8, 489.6)),
            (0, true, false, new(-115.2, -57.6, 57.6, -115.2, 201.6, 460.8)),
            (0, false, true, new(115.2, 57.6, -57.6, 115.2, 86.4, 403.2))
        ];
        const string path = """<path d="M10 5H90V45H10Z" fill="#00AA00" stroke="url(#s)" stroke-width="4"/>""";
        string[] bodies =
        [
            path,
            """<g opacity=".5">""" + path + "</g>",
            path.Replace("<path ", """<path opacity=".5" """, StringComparison.Ordinal)
        ];
        foreach ((int rotation, bool flipX, bool flipY, PdfPatternMatrix pageMatrix) in placements)
        foreach (string body in bodies)
        {
            bool isolated = body != path;
            string svg = LinearStrokeSvg(LinearStrokeStops, gradient, """overflow="hidden" """, body: body);
            var parts = SvgPictureParts(svg);
            const string slidePart = "ppt/slides/slide1.xml";
            var slide = XDocument.Parse(Encoding.UTF8.GetString(parts[slidePart]));
            XElement transform = slide.Descendants(XName.Get("xfrm", "http://schemas.openxmlformats.org/drawingml/2006/main")).Single();
            transform.SetAttributeValue("rot", rotation * 60_000);
            transform.SetAttributeValue("flipH", flipX ? "1" : "0");
            transform.SetAttributeValue("flipV", flipY ? "1" : "0");
            parts[slidePart] = TestFixtures.Utf8(slide.ToString());
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, diagnostics.Add, default)
                .ToBlockingEnumerable().Single();
            TestAssert.Equal(0, diagnostics.Count);
            TestAssert.Equal(isolated ? 0 : 1, page.ShadingPatterns.Count);
            TestAssert.Equal(isolated ? 1 : 0, page.Groups.Count);
            PdfShadingPatternResource pattern = isolated
                ? page.Groups.Single().Group.ShadingPatterns.Single()
                : page.ShadingPatterns.Single();
            TestAssert.Equal(isolated ? local : pageMatrix, pattern.Pattern.Matrix);
            string content = isolated ? page.Groups.Single().Group.Content : page.Content;
            TestAssert.Contains("/Pattern CS /" + pattern.ResourceName + " SCN", content);
            TestAssert.True(content.Split('\n').Any(line => line.Trim() == "S"), "The bound shading pattern must stroke the path.");
        }
    }

    public static void PptxSvgLinearGradientStrokePreservesProjectionAcrossSourceUnits()
    {
        foreach (bool sourceUnits in new[] { false, true })
        {
            byte[]? expected = null;
            foreach (double size in new[] { .1d, 100d, 1000d })
            {
                string gradient = sourceUnits
                    ? FormattableString.Invariant($"gradientUnits=\"userSpaceOnUse\" x1=\"{size * .1}\" y1=\"{size * .1}\" x2=\"{size * .9}\" y2=\"{size * .9}\"")
                    : "x2=\"1\" y2=\"1\"";
                string svg = FormattableString.Invariant($"""
                    <svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {size} {size}">
                      <defs><linearGradient id="s" {gradient}>{LinearStrokeStops}</linearGradient></defs>
                      <path d="M{size * .1} {size * .1}H{size * .9}V{size * .9}H{size * .1}Z" fill="none" stroke="url(#s)" stroke-width="{size * .04}"/>
                    </svg>
                    """);
                var diagnostics = new List<OoxPdfDiagnostic>();
                byte[] actual = RenderSvgOpacityTest(svg, diagnostics);
                TestAssert.Contains("/PatternType 2", Encoding.ASCII.GetString(actual));
                TestAssert.True(diagnostics.Count == 0, "Stretched source-unit and box projections must remain supported.");
                if (expected is null) { expected = actual; }
                else { TestAssert.True(expected.AsSpan().SequenceEqual(actual), "Equivalent printed geometry must retain pattern matrices and PDF bytes across source units."); }
            }
        }
    }

    public static void PptxSvgLinearGradientStrokeBindsPatternsInsideNestedIsolation()
    {
        const string path = "<path d=\"M10 5H90V45H10Z\" fill=\"none\" stroke=\"url(#s)\" stroke-width=\"4\"/>";
        string svg = LinearStrokeSvg(LinearStrokeStops, rootAttrs: "opacity=\".5\"",
            body: "<g opacity=\".5\" style=\"fill:red\">" + path + "</g>");
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(svg, diagnostics));
        TestAssert.Equal(2, System.Text.RegularExpressions.Regex.Matches(pdf, "/Subtype /Form").Count);
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(pdf, "/PatternType 2").Count);
        TestAssert.Contains("/Pattern << /Ps1 ", pdf);
        TestAssert.Contains("/Pattern CS /Ps1 SCN", pdf);
        TestAssert.DoesNotContain("/Subtype /Image", pdf);
        TestAssert.True(diagnostics.Count == 0, "Nested numeric composition must retain local stroke-pattern bindings.");
    }

    public static void PptxSvgLinearGradientStrokeRestoresFillMaskAndLaterSolidPaint()
    {
        string svg = LinearStrokeSvg(LinearStrokeStops, body: """
            <defs><linearGradient id="f"><stop offset="0" stop-color="#FFFF00" stop-opacity=".25"/><stop offset="1" stop-color="#00FFFF"/></linearGradient></defs>
            <path d="M10 5H90V45H10Z" fill="url(#f)" stroke="url(#s)" stroke-width="4"/>
            <path d="M20 10H80V40H20Z" fill="none" stroke="#00FF00" stroke-width="2"/>
            """);
        var diagnostics = new List<OoxPdfDiagnostic>();
        string pdf = Encoding.ASCII.GetString(RenderSvgOpacityTest(svg, diagnostics));
        int start = pdf.IndexOf("stream\n", StringComparison.Ordinal) + "stream\n".Length;
        string page = pdf.Substring(start, pdf.IndexOf("endstream", start, StringComparison.Ordinal) - start);
        var stack = new Stack<(bool Masked, bool Pattern)>();
        bool masked = false, pattern = false; int gradient = 0, nativeStroke = 0, solidStroke = 0;
        foreach (string raw in page.Split('\n'))
        {
            string line = raw.Trim();
            if (line == "q") { stack.Push((masked, pattern)); }
            else if (line == "Q") { (masked, pattern) = stack.Pop(); }
            else if (line.StartsWith("/GSV", StringComparison.Ordinal) && line.EndsWith(" gs", StringComparison.Ordinal)) { masked = true; }
            else if (line.Contains("/Pattern CS", StringComparison.Ordinal)) { pattern = true; }
            else if (line.EndsWith(" RG", StringComparison.Ordinal)) { pattern = false; }
            else if (line.EndsWith(" sh", StringComparison.Ordinal)) { TestAssert.True(masked, "The fill receives its varying mask."); gradient++; }
            else if (line == "S")
            {
                TestAssert.True(!masked, "Fill masks must restore before either stroke.");
                if (pattern) { nativeStroke++; } else { solidStroke++; }
            }
        }
        TestAssert.Equal(1, gradient); TestAssert.Equal(1, nativeStroke); TestAssert.Equal(1, solidStroke); TestAssert.Equal(0, stack.Count);
        TestAssert.True(diagnostics.Count == 0, "Supported fill masks, pattern strokes and later solid paint must compose without fallback.");
    }

    public static void PptxSvgLinearGradientStrokeKeepsOfficeSquareAndRoundDashPaint()
    {
        string square = Encoding.ASCII.GetString(RenderSvgOpacityTest(LinearStrokeSvg(LinearStrokeStops,
            pathAttrs: "stroke-linecap=\"square\" stroke-dasharray=\"10 5\" stroke-dashoffset=\"2\"")));
        TestAssert.Contains("2 J", square);
        TestAssert.Contains("[14.4 7.2 ] 11.52 d", square);
        TestAssert.Contains("/Pattern CS /Ps1 SCN", square);
        string round = Encoding.ASCII.GetString(RenderSvgOpacityTest(LinearStrokeSvg(LinearStrokeStops,
            body: "<path d=\"M10 5L90 45\" fill=\"none\" stroke=\"url(#s)\" stroke-width=\"4\" stroke-linecap=\"round\" stroke-dasharray=\"10 5\"/>")));
        TestAssert.Contains("/Pattern cs /Ps1 scn", round);
        TestAssert.Contains("/Pattern CS /Ps1 SCN", round);
        TestAssert.Equal(1, System.Text.RegularExpressions.Regex.Matches(round, "/PatternType 2").Count);
    }

    public static void PptxSvgLinearGradientStrokeRetainsBoundedFallbackPaint()
    {
        const string varying = "<stop offset=\"0\" stop-color=\"#FF0000\" stop-opacity=\".25\"/><stop offset=\"1\" stop-color=\"#0000FF\"/>";
        const string sibling = "<rect x=\"40\" y=\"15\" width=\"20\" height=\"20\" fill=\"#00FF00\"/>";
        var excluded = new List<string>
        {
            LinearStrokeSvg(LinearStrokeStops, gradientAttrs: "x1=\"1\" x2=\"0\""),
            LinearStrokeSvg(LinearStrokeStops, gradientAttrs: "gradientTransform=\"scale(.5,.6)\""),
            LinearStrokeSvg(LinearStrokeStops, gradientAttrs: "spreadMethod=\"repeat\" x2=\".2\""),
            LinearStrokeSvg(LinearStrokeStops, gradientAttrs: "spreadMethod=\"reflect\" x2=\".2\""),
            LinearStrokeSvg(varying),
            LinearStrokeSvg(LinearStrokeStops, rootAttrs: "style=\"opacity:garbage\""),
            LinearStrokeSvg(LinearStrokeStops, pathAttrs: "stroke-opacity=\"Infinity\""),
            LinearStrokeSvg(LinearStrokeStops, pathAttrs: "opacity=\"garbage\""),
            LinearStrokeSvg(LinearStrokeStops, pathAttrs: "transform=\"rotate(20 50 25)\""),
            LinearStrokeSvg(LinearStrokeStops, gradientAttrs: "gradientUnits=\"userSpaceOnUse\"", pathAttrs: "transform=\"scale(.5,1)\""),
            LinearStrokeSvg(LinearStrokeStops).Replace("linearGradient", "radialGradient", StringComparison.Ordinal),
            LinearStrokeSvg("<stop offset=\"0\" stop-color=\"#FF0000\"/><stop offset=\".00001\" stop-color=\"#00FF00\"/><stop offset=\"1\" stop-color=\"#0000FF\"/>")
        };
        string path = "<path d=\"M10 5H90V45H10Z\" fill=\"none\" stroke=\"url(#s)\" stroke-width=\"4\"/>";
        excluded.Add(LinearStrokeSvg(LinearStrokeStops, body: "<svg>" + path + "</svg>"));
        excluded.Add(LinearStrokeSvg(LinearStrokeStops, body: NestOpacity(path, PdfTransparencyGroup.MaxDepth + 1)));
        string filled = path.Replace("fill=\"none\"", "fill=\"#EECC66\" opacity=\".5\"", StringComparison.Ordinal);
        excluded.Add(LinearStrokeSvg(LinearStrokeStops, body: NestOpacity(filled, PdfTransparencyGroup.MaxDepth)));
        string masked = """<defs><linearGradient id="f">""" + varying + "</linearGradient></defs>" +
            filled.Replace("#EECC66", "url(#f)", StringComparison.Ordinal);
        excluded.Add(LinearStrokeSvg(LinearStrokeStops, body: NestOpacity(masked, PdfTransparencyGroup.MaxDepth - 1)));
        string tooMany = string.Concat(Enumerable.Range(0, 257).Select(i => "<stop offset=\"" + ((double)i / 256).ToString("R", CultureInfo.InvariantCulture) + "\" stop-color=\"#FF0000\"/>"));
        excluded.Add(LinearStrokeSvg(tooMany));
        foreach (string svg in excluded)
        {
            string actualSvg = svg.Replace("</svg>", sibling + "</svg>", StringComparison.Ordinal);
            var diagnostics = new List<OoxPdfDiagnostic>();
            byte[] actual = RenderSvgOpacityTest(actualSvg, diagnostics);
            byte[] expected = RenderSvgOpacityTest(actualSvg.Replace("stroke=\"url(#s)\"", "stroke=\"none\"", StringComparison.Ordinal));
            TestAssert.True(actual.AsSpan().SequenceEqual(expected), "Unqualified gradient strokes must preserve the existing omitted-stroke fallback and sibling bytes.");
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("stroke", StringComparison.Ordinal)) && !diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"),
                "Unqualified paint must diagnose and keep the picture.");
            if (svg.Contains("url(#f)", StringComparison.Ordinal))
            {
                TestAssert.Contains("/S /Luminosity", Encoding.ASCII.GetString(actual));
            }
        }
        string atLimit = LinearStrokeSvg(LinearStrokeStops, body: NestOpacity(filled, PdfTransparencyGroup.MaxDepth - 1));
        TestAssert.Contains("/PatternType 2", Encoding.ASCII.GetString(RenderSvgOpacityTest(atLimit)));
        string boundaryStops = string.Concat(Enumerable.Range(0, 256).Select(i => "<stop offset=\"" + ((double)i / 255).ToString("R", CultureInfo.InvariantCulture) + "\" stop-color=\"#FF0000\"/>"));
        TestAssert.Contains("/PatternType 2", Encoding.ASCII.GetString(RenderSvgOpacityTest(LinearStrokeSvg(boundaryStops))));

        static string NestOpacity(string body, int depth) =>
            string.Concat(Enumerable.Repeat("<g opacity=\".5\">", depth)) + body +
                string.Concat(Enumerable.Repeat("</g>", depth));
    }

    private const string LinearStrokeStops = "<stop offset=\"0\" stop-color=\"#FF0000\"/><stop offset=\"1\" stop-color=\"#0000FF\"/>";
    private static string LinearStrokeSvg(string stops, string gradientAttrs = "", string rootAttrs = "", string pathAttrs = "", string? body = null) =>
        "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 100 50\" " + rootAttrs + "><defs><linearGradient id=\"s\" " + gradientAttrs + ">" + stops + "</linearGradient></defs>" +
        (body ?? "<path d=\"M10 5H90V45H10Z\" fill=\"none\" stroke=\"url(#s)\" stroke-width=\"4\" " + pathAttrs + "/>") + "</svg>";

    public static void PptxSvgNegativeGeometryDeclarationsKeepValidDimensions()
    {
        const string literal = """
            <svg viewBox="0 0 240 120">
              <defs><circle id="badge" cx="98" cy="32" fill="blue" r="14"/></defs>
              <rect x="12" y="20" fill="red" width="44" height="24"/>
              <use href="#badge"/>
              <ellipse cx="156" cy="32" fill="lime" rx="24" ry="12"/>
              <rect x="-6" y="62" width="34" height="24" fill="cyan"/>
              <circle cx="214" cy="32" fill="magenta" r="0"/>
            </svg>
            """;
        string authored = literal.Replace("r=\"14\"", "style=\"r:-8px !important;r:14px\"", StringComparison.Ordinal)
            .Replace("width=\"44\" height=\"24\"", "style=\"width:44px;width:-5px !important;height:24px\"", StringComparison.Ordinal)
            .Replace("rx=\"24\" ry=\"12\"", "style=\"rx:24px;rx:-7%;ry:-5% !important;ry:12px\"", StringComparison.Ordinal)
            .Replace("x=\"-6\"", "style=\"x:-6px\"", StringComparison.Ordinal)
            .Replace("r=\"0\"", "style=\"r:10px;r:0px\"", StringComparison.Ordinal);
        var diagnostics = new List<OoxPdfDiagnostic>();
        byte[] expected = RenderSvgOpacityTest(literal);
        byte[] actual = RenderSvgOpacityTest(authored, diagnostics);
        TestAssert.Equal(0, diagnostics.Count);
        TestAssert.True(expected.AsSpan().SequenceEqual(actual),
            "Declaration selection admits valid dimensions and preserves signed coordinates and explicit zero.");
    }

    private static byte[] RenderSvgOpacityTest(string svg, List<OoxPdfDiagnostic>? diagnostics = null)
    {
        string input = WriteSvgGradientDeck(svg);
        string output = Path.Combine(Path.GetTempPath(), "ooxpdf-svg-opacity-" + Guid.NewGuid().ToString("N") + ".pdf");
        try
        {
            OoxPdfOptions options = diagnostics is null ? new() : new() { DiagnosticSink = diagnostics.Add };
            OoxPdfConverter.Convert(input, output, options);
            return File.ReadAllBytes(output);
        }
        finally { File.Delete(input); File.Delete(output); }
    }

    public static void PptxSvgIgnoredContainerAndStopOpacityDiagnosesOnlyUsedPaint()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg" opacity="0.5">
              <defs>
                <g opacity="0.5"><path d="M0 0H5V5H0Z"/></g>
                <radialGradient id="unused"><stop offset="0" stop-color="#FF0000" stop-opacity="0.5"/><stop offset="1" stop-color="#0000FF"/></radialGradient>
                <radialGradient id="g" gradientTransform="scale(.75,.6)"><stop offset="0" stop-color="#FF0000" stop-opacity=".25"/><stop offset="1" stop-color="#0000FF" style="stop-opacity:0.5"/></radialGradient>
              </defs>
              <svg opacity="1" style="opacity:0.25"><path d="M0 0H100V50H0Z" fill="url(#g)"/><path d="M0 0H100V50H0Z" fill="url(#g)"/></svg>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
        TestAssert.Equal(1, diagnostics.Count(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("ignores opacity on 1 container", StringComparison.Ordinal)));
        TestAssert.Equal(1, diagnostics.Count(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("ignores stop-opacity on 2 gradient stops", StringComparison.Ordinal)));
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Ignored opacity must preserve the picture.");

        string control = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg" opacity="0.5" style="opacity:1">
              <defs><radialGradient id="unused"><stop offset="0" stop-color="#FF0000" stop-opacity="0.5"/><stop offset="1" stop-color="#0000FF"/></radialGradient></defs>
              <path d="M0 0H100V50H0Z" fill="#0000FF" opacity="0.5"/>
            </svg>
            """);
        diagnostics.Clear();
        OoxPdfConverter.Convert(control, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
        TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"), "Unused definitions and effective unit container opacity must not warn.");
    }

    public static void PptxSvgRadialSpreadIsInvariantToSourceCoordinateScale()
    {
        foreach (string spread in new[] { "repeat", "reflect" })
        {
            byte[]? baseline = null;
            foreach (int width in new[] { 10, 100, 1000 })
            {
                string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                    <svg viewBox="0 0 {width} {width / 2d}" xmlns="http://www.w3.org/2000/svg">
                      <defs><radialGradient id="g" gradientUnits="userSpaceOnUse" cx="{width / 2d}" cy="{width / 4d}" r="{width / 5d}" spreadMethod="{spread}"><stop offset="0" stop-color="#FF0000"/><stop offset="0.4" stop-color="#00FF00"/><stop offset="1" stop-color="#0000FF"/></radialGradient></defs>
                      <path d="M0 0H{width}V{width / 2d}H0Z" fill="url(#g)"/>
                    </svg>
                    """));
                string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                var diagnostics = new List<OoxPdfDiagnostic>();
                OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
                byte[] pdf = File.ReadAllBytes(output);
                TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Repeated radial fills must remain renderable.");
                if (baseline is null) { baseline = pdf; }
                else { TestAssert.True(baseline.AsSpan().SequenceEqual(pdf),
                    "Source coordinate units must not alter the printed repeated gradient or PDF bytes."); }
            }
        }
    }

    public static void PptxSvgRadialUnrepresentableFunctionBoundsKeepPaintedFallback()
    {
        foreach (string offsets in new[] { "0.5,0.500001", "0.000001,0.5", "0.5,0.999999" })
        {
            string[] pair = offsets.Split(',');
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                  <defs><radialGradient id="g"><stop offset="{pair[0]}" stop-color="#FF0000"/><stop offset="{pair[1]}" stop-color="#0000FF"/></radialGradient></defs>
                  <path d="M0 0H100V50H0Z" fill="url(#g)"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            TestAssert.DoesNotContain("/ShadingType 3", pdf);
            TestAssert.Contains("0 0 1 rg", pdf);
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"),
                "Sub-precision intervals must retain their painted fill.");
        }
    }

    public static void PptxSvgRadialSpreadExpansionRetainsBoundedFallback()
    {
        foreach ((double radius, int stopCount) in new[] { (0.1d, 2), (2d, 12), (1d, 4) })
        {
            string stops = string.Concat(Enumerable.Range(0, stopCount).Select(index =>
                FormattableString.Invariant($"<stop offset=\"{(stopCount == 4 ? 0.2d + 0.6d * index / (stopCount - 1) : (double)index / (stopCount - 1))}\" stop-color=\"#0000FF\"/>")));
            string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                  <defs><radialGradient id="g" gradientUnits="userSpaceOnUse" cx="50" cy="25" r="{radius}" spreadMethod="repeat">{stops}</radialGradient></defs>
                  <path d="M0 0H100V50H0Z" fill="url(#g)"/>
                  <path d="M0 0H10V10H0Z" fill="#00FF00"/>
                </svg>
                """));
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            byte[] bytes = File.ReadAllBytes(output);
            string pdf = Encoding.ASCII.GetString(bytes);
            TestAssert.True(bytes.Length < 50_000, "Dense repetition must not expand an unbounded PDF function graph.");
            TestAssert.DoesNotContain("/ShadingType 3", pdf);
            TestAssert.Contains("0 0 1 rg", pdf);
            TestAssert.Contains("0 1 0 rg", pdf);
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Bounded sampling must preserve neighboring paint.");
        }
    }

    public static void PptxSvgRadialOpacityPaintsOnceThroughTheClip()
    {
        foreach (string spread in new[] { "pad", "repeat", "reflect" })
        {
            foreach (double opacity in new[] { 0.25d, 0.5d, 0.75d })
            {
                foreach (string attribute in new[] { "opacity", "fill-opacity" })
                {
                    string input = WriteSvgGradientDeck(FormattableString.Invariant($"""
                        <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                          <defs><radialGradient id="g" gradientUnits="userSpaceOnUse" cx="50" cy="25" r="20" spreadMethod="{spread}"><stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/></radialGradient></defs>
                          <path d="M0 0H100V50H0Z" fill="url(#g)" {attribute}="{opacity}"/>
                        </svg>
                        """));
                    string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
                    OoxPdfConverter.Convert(input, output);
                    string pdf = File.ReadAllText(output, Encoding.ASCII);
                    TestAssert.Contains("/ShadingType 3", pdf);
                    TestAssert.Contains(FormattableString.Invariant($"/ca {opacity} /CA 1"), pdf);
                    TestAssert.Equal(1, Regex.Matches(pdf, @"/Sh\d+ sh").Count);
                    TestAssert.DoesNotContain("1 0 0 rg", pdf);
                    TestAssert.DoesNotContain("0 0 1 rg", pdf);
                }
            }
        }
    }

    // RV07-E1: pad extends the last stop beyond the outer circle, through the clipped shape.
    public static void PptxSyntheticSvgRadialPadPaintsCorners()
    {
        foreach (string units in new[] { "cx=\"50%\" cy=\"50%\" r=\"20%\"", "gradientUnits=\"userSpaceOnUse\" cx=\"50\" cy=\"25\" r=\"10\"" })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                  <defs><radialGradient id="g" {units}><stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/></radialGradient></defs>
                  <path d="M0 0H100V50H0Z" fill="url(#g)"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            OoxPdfConverter.Convert(input, output);
            string pdf = File.ReadAllText(output, Encoding.ASCII).Replace("\r\n", "\n");

            // The path clip and extended final stop cover corners beyond the outer circle.
            TestAssert.Contains("72 468 m\n216 468 l\n216 396 l\n72 396 l\nh\nW n\n", pdf);
            TestAssert.Contains("/Extend [true true]", pdf);
            TestAssert.Contains("/C0 [1 0 0]", pdf);
            TestAssert.Contains("/C1 [0 0 1]", pdf);
        }
    }

    // RV07-F1: PowerPoint 16 exports focal variants centered. Keep that Office
    // appearance while reporting the unsupported SVG focus to callers.
    public static void PptxSyntheticSvgRadialFocalFallbackMatchesOfficeCenter()
    {
        (byte[] Pdf, List<OoxPdfDiagnostic> Diagnostics) Render(string focalAttributes)
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                  <defs><radialGradient id="g" gradientUnits="userSpaceOnUse" cx="50" cy="25" r="20" {focalAttributes}><stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/></radialGradient></defs>
                  <path d="M0 0H100V50H0Z" fill="url(#g)"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            return (File.ReadAllBytes(output), diagnostics);
        }

        var centered = Render("fx=\"50\" fy=\"25\"");
        TestAssert.True(!centered.Diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"), "A centered supported gradient does not warn.");
        foreach (string focal in new[] { "fx=\"25\" fy=\"15\"", "fx=\"99\" fy=\"15\"", "fx=\"25\" fy=\"15\" fr=\"0\"" })
        {
            var candidate = Render(focal);
            TestAssert.True(centered.Pdf.AsSpan().SequenceEqual(candidate.Pdf), "Focal fallback preserves the Office-centered PDF bytes.");
            TestAssert.Equal(1, candidate.Diagnostics.Count(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("ignores focal points", StringComparison.Ordinal)));
            TestAssert.True(!candidate.Diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Focal fallback keeps the picture.");
        }
    }

    // RV07: percentage gradient vectors resolve as fractions in bounding boxes.
    public static void PptxSyntheticSvgPercentGradientVectorRenders()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <defs><linearGradient id="g" x1="0%" y1="0" x2="100%" y2="0"><stop offset="0" stop-color="#FF0000"/><stop offset="1" stop-color="#0000FF"/></linearGradient></defs>
              <path d="M0 0H100V50H0Z" fill="url(#g)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains(" rg", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unresolvable", StringComparison.Ordinal)), "Percentage vectors must resolve.");
    }

    public static void PptxSvgUserSpacePercentGradientsMatchViewportUnits()
    {
        const string sourceBox = """width="680" height="280" viewBox="10 20 340 140" """;
        const string fixedViewport = """width="340px" height="140px" """;
        string Picture(string viewport, string linear, string radial) => $"""
            <svg {viewport} xmlns="http://www.w3.org/2000/svg">
              <defs>
                <linearGradient id="linear" gradientUnits="userSpaceOnUse" {linear}>
                  <stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/>
                </linearGradient>
                <radialGradient id="radial" gradientUnits="userSpaceOnUse" {radial}>
                  <stop offset="0" stop-color="yellow"/><stop offset="1" stop-color="green"/>
                </radialGradient>
              </defs>
              <rect x="20" y="25" width="120" height="100" fill="url(#linear)"/>
              <circle cx="204" cy="70" r="52" fill="url(#radial)"/>
              <path d="M270 35H320V110H270Z" fill="none" stroke="url(#linear)" stroke-width="6"/>
            </svg>
            """;
        const string linearUnits = """x1="34" y1="28" x2="272" y2="84" """;
        const string radialUnits = """cx="204" cy="70" r="52" fx="204" fy="70" """;
        const string linearPercent = """x1="10%" y1="20%" x2="80%" y2="60%" """;
        // The normalized diagonal of the 340 by 140 frame is 260 user units.
        const string radialPercent = """cx="60%" cy="50%" r="20%" fx="60%" fy="50%" """;
        var diagnostics = new List<OoxPdfDiagnostic>();
        foreach (var (viewport, crop) in new[] { (sourceBox, (int?)null), (sourceBox, 5000), (fixedViewport, null) })
        {
            string expected = RenderSyntheticSvgPicture(Picture(viewport, linearUnits, radialUnits), crop, diagnostics);
            TestAssert.Contains("/PatternType 2", expected);
            TestAssert.Contains("/ShadingType 3", expected);
            string actual = RenderSyntheticSvgPicture(Picture(viewport, linearPercent, radialPercent), crop, diagnostics);
            TestAssert.True(expected == actual, $"Percentage coordinates must match literal viewport units for {viewport} and crop {crop}.");
        }

        string explicitDefaults = RenderSyntheticSvgPicture(Picture(sourceBox, """x2="340" """,
            """cx="170" cy="70" r="130" """), diagnostics: diagnostics);
        TestAssert.Contains("/PatternType 2", explicitDefaults);
        TestAssert.Contains("/ShadingType 3", explicitDefaults);
        TestAssert.True(explicitDefaults == RenderSyntheticSvgPicture(Picture(sourceBox, "", ""), diagnostics: diagnostics),
            "Omitted user-space gradient coordinates use the same viewport basis as their percentage defaults.");
        TestAssert.Equal(0, diagnostics.Count);
    }

    public static void PptxSyntheticSvgUnsupportedGradientUnitsKeepSiblingPaint()
    {
        foreach (var (units, coordinate) in new[]
        {
            ("userSpaceOnUse", "bad%"), ("userSpaceOnUse", "50px%"), ("userSpaceOnUse", "1e308in"),
            ("objectBoundingBox", "1px"), ("objectBoundingBox", "0.75pt")
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string pdf = RenderSyntheticSvgPicture($$"""
                <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                  <defs>
                    <linearGradient id="source" gradientUnits="userSpaceOnUse" x2="{{coordinate}}">
                      <stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/>
                    </linearGradient>
                    <linearGradient id="g" href="#source" gradientUnits="{{units}}"/>
                  </defs>
                  <path d="M0 0H100V50H0Z" fill="url(#g)"/>
                  <rect x="20" y="10" width="40" height="20" fill="fuchsia"/>
                </svg>
                """, diagnostics: diagnostics);
            TestAssert.Contains("1 0 1 rg", pdf);
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" &&
                d.Message.Contains("unresolvable gradient g.", StringComparison.Ordinal)),
                $"{units} coordinate {coordinate} keeps the gradient diagnostic and sibling paint.");
        }
    }

    // RV07: garbage opacities fall back to opaque instead of killing conversion.
    public static void PptxSyntheticSvgGarbageOpacityFallsBack()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0H100V50H0Z" fill="#FF0000" opacity="bogus%"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
    }

    // RV07: garbage stop offsets drop the stop instead of killing conversion.
    public static void PptxSyntheticSvgGarbageStopOffsetDropsStop()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="0"><stop offset="0" stop-color="#FF0000"/><stop offset="bogus" stop-color="#0000FF"/></linearGradient></defs>
              <path d="M0 0H100V50H0Z" fill="url(#g)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
    }

    // RV07: dashed strokes render their pattern instead of solid fallback.
    public static void PptxSyntheticSvgDashedStrokeRendersDashPattern()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-dasharray="4 2"/>
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-dasharray="3"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("[5.76 2.88 ] 0 d", pdf);
        TestAssert.Contains("[4.32 4.32 ] 0 d", pdf);
    }

    // RV07: round line caps map to PDF caps.
    public static void PptxSyntheticSvgRoundLineCapRenders()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-linecap="round"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\n1 J\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: round line joins map to PDF joins.
    public static void PptxSyntheticSvgRoundLineJoinRenders()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-linejoin="round"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\n1 j\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: dash offsets shift the pattern phase in points.
    public static void PptxSyntheticSvgDashOffsetShiftsPhase()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-dasharray="4 2" stroke-dashoffset="1"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("[5.76 2.88 ] 1.44 d", pdf);
    }

    // RV07: invalid cap values diagnose and render butt instead of vanishing.
    public static void PptxSyntheticSvgInvalidStrokePresentationDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-linecap="bogus"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("default stroke effects", StringComparison.Ordinal)), "Invalid stroke presentation must diagnose.");
    }

    // RV07: scaled strokes without vector-effect keep the element-transform scale.
    public static void PptxSyntheticSvgScaledStrokeWithoutVectorEffectKeepsTransformScale()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H25 V12.5 H0 Z" fill="none" stroke="#FF0000" stroke-width="2" transform="scale(4)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("11.52 w", pdf);
    }

    // RV07: non-scaling-stroke keeps the untransformed stroke width.
    public static void PptxSyntheticSvgNonScalingStrokeIgnoresElementTransform()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H25 V12.5 H0 Z" fill="none" stroke="#FF0000" stroke-width="2" transform="scale(4)" vector-effect="non-scaling-stroke"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("2.88 w", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("vector-effect", StringComparison.Ordinal)), "Honored non-scaling-stroke must not diagnose.");
    }

    // RV07: unknown vector-effect values diagnose while the scaled stroke still renders.
    public static void PptxSyntheticSvgUnknownVectorEffectDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" vector-effect="bogus-effect"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("vector-effect", StringComparison.Ordinal)), "Unknown vector effects must diagnose.");
    }

    // RV07: out-of-range path coordinates keep the sibling picture instead of dropping it.
    public static void PptxSyntheticSvgHugePathCoordinateKeepsSiblingPicture()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H1e999 V50 H0 Z" fill="#0000FF"/>
              <path d="M50 0 H100 V50 H50 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range coordinates must not drop the whole SVG picture.");
    }

    // RV07: out-of-range viewBox dimensions diagnose as unusable instead of dropping the picture.
    public static void PptxSyntheticSvgHugeViewBoxDiagnosesUnusable()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 1e999 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("no usable viewBox", StringComparison.Ordinal)), "Out-of-range viewBox must diagnose as unusable.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range viewBox must not drop the picture through node recovery.");
    }

    // RV07: subnormal viewBox dimensions overflow the picture scale and diagnose as unusable.
    public static void PptxSyntheticSvgTinyViewBoxDiagnosesUnusable()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 1e-320 1e-320" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("no usable viewBox", StringComparison.Ordinal)), "Overflowing picture scale must diagnose as unusable.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Overflowing picture scale must not drop the picture through node recovery.");
    }

    // RV07: out-of-range stroke widths diagnose as unparsable while the fill still paints.
    public static void PptxSyntheticSvgHugeStrokeWidthDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="#FF0000" stroke="#FF0000" stroke-width="1e999"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unparsable stroke paint", StringComparison.Ordinal)), "Out-of-range stroke width must diagnose.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range stroke width must not drop the whole SVG picture.");
    }

    // RV07: out-of-range dash lengths fall back to a solid stroke with a diagnosis.
    public static void PptxSyntheticSvgHugeDashPatternFallsBackToSolid()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-dasharray="1e999 2"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("default stroke effects", StringComparison.Ordinal)), "Out-of-range dash pattern must diagnose.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range dash pattern must not drop the whole SVG picture.");
    }

    // RV07: out-of-range miter limits diagnose and render the default.
    public static void PptxSyntheticSvgHugeMiterLimitDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-miterlimit="1e999"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("\n4 M\n", pdf.Replace("\r\n", "\n"));
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("default stroke effects", StringComparison.Ordinal)), "Out-of-range miter limit must diagnose.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range miter limit must not drop the whole SVG picture.");
    }

    // RV07: out-of-range dash offsets fall back to a solid stroke with a diagnosis.
    public static void PptxSyntheticSvgHugeDashOffsetDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-dasharray="4 2" stroke-dashoffset="1e999"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("default stroke effects", StringComparison.Ordinal)), "Out-of-range dash offset must diagnose.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range dash offset must not drop the whole SVG picture.");
    }

    // RV07: out-of-range gradient vectors skip the gradient so referencing paths diagnose.
    public static void PptxSyntheticSvgHugeGradientVectorDiagnosesUnresolvable()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <linearGradient id="g" gradientUnits="userSpaceOnUse" x1="0" y1="0" x2="1e999" y2="0">
                <stop offset="0" stop-color="#0000FF"/>
                <stop offset="1" stop-color="#0000FF"/>
              </linearGradient>
              <path d="M0 0 H100 V50 H0 Z" fill="url(#g)"/>
              <path d="M50 0 H100 V50 H50 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unresolvable gradient g", StringComparison.Ordinal)), "Out-of-range gradient vectors must diagnose as unresolvable.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range gradient vectors must not drop the whole SVG picture.");
    }

    // RV07: out-of-range radial radii skip the gradient so referencing paths diagnose.
    public static void PptxSyntheticSvgHugeRadialRadiusDiagnosesUnresolvable()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <radialGradient id="r" cx="0.5" cy="0.5" r="1e999">
                <stop offset="0" stop-color="#0000FF"/>
                <stop offset="1" stop-color="#0000FF"/>
              </radialGradient>
              <path d="M0 0 H100 V50 H0 Z" fill="url(#r)"/>
              <path d="M50 0 H100 V50 H50 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unresolvable gradient r", StringComparison.Ordinal)), "Out-of-range radial radii must diagnose as unresolvable.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range radial radii must not drop the whole SVG picture.");
    }

    // RV07: transforms composing past double range keep the sibling picture instead of dropping it.
    public static void PptxSyntheticSvgHugeTransformKeepsSiblingPicture()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H10 V5 H0 Z" fill="#0000FF" transform="scale(1e308)"/>
              <path d="M50 0 H100 V50 H50 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Overflowing transforms must not drop the whole SVG picture.");
    }

    // RV07: out-of-range shape geometry renders nothing instead of misdiagnosing a command.
    public static void PptxSyntheticSvgHugeShapeGeometrySkipsShape()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <rect x="10" y="10" width="1e999" height="30" fill="#0000FF"/>
              <path d="M50 0 H100 V50 H50 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unsupported I command", StringComparison.Ordinal)), "Out-of-range shape geometry must not misdiagnose a path command.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Out-of-range shape geometry must not drop the whole SVG picture.");
    }
    // RV07-N1: composed gradient overflow omits only the fill and keeps adjacent
    // shapes and the invalid fill's independently usable solid stroke.
    public static void PptxSyntheticSvgExtremeGradientGeometryKeepsOtherShapes()
    {
        foreach (var probe in new[]
        {
            (Gradient: "<linearGradient id=\"g\"><stop offset=\"0\" stop-color=\"#00FF00\"/><stop offset=\"1\" stop-color=\"#0000FF\"/></linearGradient>", Path: "M-1e308 0H1e308V20H-1e308Z", Transform: ""),
            (Gradient: "<radialGradient id=\"g\" cx=\"1e308\" cy=\"0.5\" r=\"1e308\"><stop offset=\"0\" stop-color=\"#00FF00\"/><stop offset=\"1\" stop-color=\"#0000FF\"/></radialGradient>", Path: "M0 0H10V5H0Z", Transform: ""),
            (Gradient: "<linearGradient id=\"g\" gradientUnits=\"userSpaceOnUse\" x1=\"1e308\" y1=\"0\" x2=\"1e308\" y2=\"1\"><stop offset=\"0\" stop-color=\"#00FF00\"/><stop offset=\"1\" stop-color=\"#0000FF\"/></linearGradient>", Path: "M0 0H10V5H0Z", Transform: "transform=\"scale(2)\""),
            (Gradient: "<linearGradient id=\"g\" gradientUnits=\"userSpaceOnUse\" x1=\"0\" y1=\"0\" x2=\"1e155\" y2=\"0\"><stop offset=\"0\" stop-color=\"#00FF00\"/><stop offset=\"1\" stop-color=\"#0000FF\"/></linearGradient>", Path: "M0 0H10V5H0Z", Transform: ""),
            (Gradient: "<linearGradient id=\"g\" gradientUnits=\"userSpaceOnUse\" x1=\"0\" y1=\"0\" x2=\"1e154\" y2=\"0\" spreadMethod=\"repeat\"><stop offset=\"0\" stop-color=\"#00FF00\"/><stop offset=\"1\" stop-color=\"#0000FF\"/></linearGradient>", Path: "M1e160 0H2e160V20H1e160Z", Transform: ""),
        })
        {
            string input = WriteSvgGradientDeck($"""
                <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
                  <defs>{probe.Gradient}</defs>
                  <path d="{probe.Path}" fill="url(#g)" stroke="#FF00FF" {probe.Transform}/>
                  <path d="M50 0H100V50H50Z" fill="#FF0000"/>
                </svg>
                """);
            string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
            string pdf = File.ReadAllText(output, Encoding.ASCII);
            TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Composed gradient overflow must not discard the entire SVG picture.");
            TestAssert.Contains("1 0 0 rg", pdf);
            TestAssert.Contains("1 0 1 RG", pdf);
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("non-finite gradient geometry", StringComparison.Ordinal)), "Composed gradient overflow must diagnose its omitted fill.");
        }
    }

    // RV07: stroke state overflowing past double range drops the stroke with a diagnosis, not the picture.
    public static void PptxSyntheticSvgHugeTransformStrokeStateDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H10 V5 H0 Z" fill="#FF0000" stroke="#FF0000" transform="scale(1e308)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 rg", pdf);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unparsable stroke paint", StringComparison.Ordinal)), "Overflowing stroke state must diagnose.");
        TestAssert.True(!diagnostics.Any(d => d.Id == "PPTX_NODE_RENDER_FAILED"), "Overflowing stroke state must not drop the whole SVG picture.");
    }
    // RV07: miter joins emit the SVG default miter limit instead of the PDF default.
    public static void PptxSyntheticSvgMiterJoinEmitsDefaultMiterLimit()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\n4 M\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: explicit miter limits map to PDF miter limits.
    public static void PptxSyntheticSvgExplicitMiterLimitMaps()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-miterlimit="2"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("\n2 M\n", pdf.Replace("\r\n", "\n"));
    }

    // RV07: invalid miter limits diagnose and render the default.
    public static void PptxSyntheticSvgInvalidMiterLimitDiagnoses()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 50" xmlns="http://www.w3.org/2000/svg">
              <path d="M0 0 H100 V50 H0 Z" fill="none" stroke="#FF0000" stroke-miterlimit="bogus"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 0 0 RG", pdf);
        TestAssert.Contains("\n4 M\n", pdf.Replace("\r\n", "\n"));
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("miter", StringComparison.Ordinal)), "Invalid miter limits must diagnose.");
    }

    // RV07: repeating gradients wrap strip offsets instead of clamping.
    public static void PptxSyntheticSvgRepeatSpreadWrapsStripOffsets() =>
        AssertSvgSpreadPaint("repeat", left: "0.698 0 0.302", right: "0.298 0 0.698");

    // RV07: reflecting gradients mirror strip offsets instead of clamping.
    public static void PptxSyntheticSvgReflectSpreadMirrorsStripOffsets() =>
        AssertSvgSpreadPaint("reflect", left: "0.298 0 0.698", right: "0.698 0 0.302");

    private static void AssertSvgSpreadPaint(string spread, string left, string right)
    {
        string input = WriteSvgGradientDeck($$"""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <linearGradient id="g" x1="0" y1="0" x2="50" y2="0" gradientUnits="userSpaceOnUse" spreadMethod="{{spread}}">
                <stop offset="0" stop-color="#FF0000"/>
                <stop offset="1" stop-color="#0000FF"/>
              </linearGradient>
              <path d="M60 0 H100 V20 H60 Z" fill="url(#g)"/>
            </svg>
            """);
        string output = TestFixtures.NewTemporaryPath(".pdf");
        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII).ReplaceLineEndings("\n");
        // Both strips must paint inside the authored polygon on the page.
        TestAssert.Contains("\n158.4 468 m\n216 468 l\n216 453.6 l\n158.4 453.6 l\nh\nW n\n", pdf);
        TestAssert.Contains($"\n{left} rg\n164.16 396 2.88 72 re f\n", pdf);
        TestAssert.Contains($"\n{right} rg\n192.96 396 2.88 72 re f\n", pdf);
    }

    // RV07: a missing stop-color defaults to black (PowerPoint normalizes black stops by
    // dropping the attribute).
    public static void PptxSyntheticSvgMissingStopColorDefaultsToBlack()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <linearGradient id="g" x1="0" y1="0" x2="1" y2="0">
                <stop offset="0" stop-color="#FFFFFF"/>
                <stop offset="1"/>
              </linearGradient>
              <path d="M0 0 H100 V100 H0 Z" fill="url(#g)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });
        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("1 g", pdf);
        TestAssert.Contains("0.012 g", pdf);
        TestAssert.True(diagnostics.All(d => d.Id != "SVG_UNSUPPORTED_CONTENT"), "Defaulted black stops must not diagnose.");
    }

    // RV07: gradient transforms shift the sampled vector.
    public static void PptxSyntheticSvgGradientTransformShiftsVector()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <linearGradient id="g" x1="0" y1="0" x2="50" y2="0" gradientUnits="userSpaceOnUse" gradientTransform="translate(50,0)">
                <stop offset="0" stop-color="#FF0000"/>
                <stop offset="1" stop-color="#0000FF"/>
              </linearGradient>
              <path d="M60 0 H100 V20 H60 Z" fill="url(#g)"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0.78 0 0.22 rg", pdf);
        TestAssert.Contains("0.02 0 0.98 rg", pdf);
    }

    // RV07: unparseable gradient transforms resolve to no gradient with a diagnostic.
    public static void PptxSyntheticSvgBadGradientTransformResolvesNoGradient()
    {
        string input = WriteSvgGradientDeck("""
            <svg viewBox="0 0 100 100" xmlns="http://www.w3.org/2000/svg">
              <linearGradient id="g" x1="0" y1="0" x2="50" y2="0" gradientUnits="userSpaceOnUse" gradientTransform="bogus(1)">
                <stop offset="0" stop-color="#FF0000"/>
                <stop offset="1" stop-color="#0000FF"/>
              </linearGradient>
              <path d="M60 0 H100 V20 H60 Z" fill="url(#g)"/>
              <path d="M0 0 H20 V20 H0 Z" fill="#FF0000"/>
            </svg>
            """);
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains("unresolvable gradient g", StringComparison.Ordinal)), "Bad gradient transforms must diagnose.");
        TestAssert.Contains("1 0 0 rg", pdf);
    }

    public static void PptxSyntheticPngPictureAppliesLuminanceRecolor()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:pic>
                      <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    </p:pic>
                    <p:pic>
                      <p:blipFill><a:blip r:embed="rId1"><a:lum bright="70000" contrast="-70000"/></a:blip></p:blipFill>
                      <p:spPr><a:xfrm><a:off x="1828800" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    </p:pic>
                  </p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(1, 1, [32, 64, 96])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(pdf.AsSpan().Count("/Subtype /Image") >= 2, "The same image part with and without recolor must use distinct cached image XObjects.");
        List<byte[]> imageRgbStreams = PptxTests.ReadPdfDeviceRgbImageStreams(output, width: 1, height: 1);
        TestAssert.True(imageRgbStreams.Any(rgb => rgb.SequenceEqual(new byte[] { 32, 64, 96 })), "Expected the original image RGB stream to remain unchanged.");
        TestAssert.True(imageRgbStreams.Any(rgb => rgb.SequenceEqual(new byte[] { 215, 224, 234 })),
            "The painted channels should follow the PowerPoint contrast pivot and coupled brightness offset.");
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_IMAGE_RECOLOR"), "Supported PNG luminance recolor should not emit unsupported diagnostics.");
    }

    public static void PptxSyntheticPngPictureAppliesDuotoneRecolor()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8(PptxTests.BasicContentTypes().Replace("</Types>",
                "<Default Extension=\"png\" ContentType=\"image/png\"/></Types>", StringComparison.Ordinal)),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"><a:duotone><a:srgbClr val="FF0000"/><a:prstClr val="white"/></a:duotone></a:blip></p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255])
        });
        string output = Path.ChangeExtension(input, ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        byte[] rgb = PptxTests.ReadPdfDeviceRgbImageStreams(output, width: 2, height: 1).Single();
        TestAssert.True(rgb.AsSpan().SequenceEqual(new byte[] { 255, 54, 54, 255, 18, 18 }),
            "The PDF image samples should map each source luminance through the authored red-to-white palette.");
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_IMAGE_RECOLOR"), "Supported PNG duotone recolor should not emit unsupported diagnostics.");
    }

    public static void PptxSyntheticJpegPictureDuotoneRecolorEmitsDiagnostic()
    {
        byte[] jpegHeader = TestFixtures.CreateBaselineRgbJpegHeader();
        string input = WriteJpegDuotonePicture(jpegHeader, "000000", "FFFFFF", """<a:alphaModFix amt="50000"/>""");
        string output = Path.ChangeExtension(input, ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/DCTDecode", pdf);
        TestAssert.True(diagnostics.Any(d =>
            d.Id == "PPTX_UNSUPPORTED_IMAGE_RECOLOR" &&
            d.Feature == "image recolor" &&
            d.Fallback == "Original image" &&
            d.Message.Contains("duotone", StringComparison.Ordinal) &&
            d.Message.Contains("image/jpeg", StringComparison.Ordinal) &&
            d.Message.Contains("baseline DCT", StringComparison.Ordinal)),
            "The JPEG header-only control should preserve its original image and report the recolor fallback.");
    }

    public static void PptxSyntheticBaselineJpegPictureAppliesDuotoneRecolor()
    {
        byte[] jpeg = Convert.FromBase64String(
            TestFixtures.BaselineRgbJpegBase64);
        string input = WriteJpegDuotonePicture(jpeg, "00FF00", "FF0000");
        string output = Path.ChangeExtension(input, ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("/Subtype /Image", pdf);
        TestAssert.True(!pdf.Contains("/DCTDecode", StringComparison.Ordinal), "Recolored JPEG output should be materialized as decoded RGB image data.");
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_IMAGE_RECOLOR"), "Supported baseline JPEG duotone recolor should not emit unsupported diagnostics.");

        // The two source samples have luminances 60 and 29. Green-to-red maps
        // luminance to red and its complement to green, with no blue.
        byte[] rgb = PptxTests.ReadPdfDeviceRgbImageStreams(output, width: 2, height: 1).Single();
        TestAssert.True(rgb.AsSpan().SequenceEqual(new byte[] { 60, 195, 0, 29, 226, 0 }),
            "Each decoded JPEG sample must use the authored chromatic duotone palette.");
    }

    private static string WriteJpegDuotonePicture(byte[] jpeg, string low, string high, string alphaEffect = "")
    {
        return TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="jpeg" ContentType="image/jpeg"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.jpeg"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8($$"""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill>
                      <a:blip r:embed="rId1">
                        <a:duotone><a:srgbClr val="{{low}}"/><a:srgbClr val="{{high}}"/></a:duotone>{{alphaEffect}}
                      </a:blip>
                    </p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.jpeg"] = jpeg
        });
    }

    public static void PptxSyntheticPngPictureAppliesGrayAndBilevelRecolor()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:pic>
                      <p:blipFill><a:blip r:embed="rId1"><a:grayscl/></a:blip></p:blipFill>
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    </p:pic>
                    <p:pic>
                      <p:blipFill><a:blip r:embed="rId1"><a:biLevel thresh="60000"/></a:blip></p:blipFill>
                      <p:spPr><a:xfrm><a:off x="1828800" y="914400"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    </p:pic>
                  </p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(1, 1, [128, 16, 240])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.True(pdf.AsSpan().Count("/Subtype /Image") >= 2, "Distinct grayscale and bi-level recolors should use distinct cached image XObjects.");
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_IMAGE_RECOLOR"), "Supported PNG gray/bi-level recolor should not emit unsupported diagnostics.");
    }

    public static void PptxSyntheticShapePictureFillRendersImageXObject()
    {
        var parts = new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr>
                      <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                      <a:prstGeom prst="rect"/>
                      <a:blipFill><a:blip r:embed="rId1"/></a:blipFill>
                    </p:spPr>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(1, 1, [255, 0, 0])
        };
        const string Slide = "ppt/slides/slide1.xml";
        string authoredSlide = Encoding.UTF8.GetString(parts[Slide]);
        const string closedPath = """
            <a:path w="21600" h="21600" fill="norm" stroke="0">
              <a:moveTo><a:pt x="0" y="0"/></a:moveTo>
              <a:lnTo><a:pt x="18000" y="0"/></a:lnTo>
              <a:lnTo><a:pt x="18000" y="21600"/></a:lnTo>
              <a:lnTo><a:pt x="0" y="21600"/></a:lnTo>
              <a:close/>
            </a:path>
            """;
        foreach (var (customPaths, cropped, paintsPicture, unsupported) in new (string?, bool, bool, bool)[]
        {
            (null, false, true, false),
            (null, true, true, false),
            (closedPath, true, true, false),
            (closedPath.Replace("fill=\"norm\"", "fill=\"none\"", StringComparison.Ordinal), true, false, false),
            (closedPath + closedPath, true, false, true),
            (closedPath.Replace("<a:close/>", "", StringComparison.Ordinal), true, false, true)
        })
        {
            string slide = authoredSlide;
            if (customPaths is not null)
                slide = slide.Replace("<a:prstGeom prst=\"rect\"/>",
                    $"<a:custGeom><a:pathLst>{customPaths}</a:pathLst></a:custGeom>", StringComparison.Ordinal);
            if (cropped)
                slide = slide.Replace("</a:blipFill>",
                    """<a:srcRect l="25000" r="25000"/><a:stretch><a:fillRect l="25000"/></a:stretch></a:blipFill>""",
                    StringComparison.Ordinal);
            parts[Slide] = TestFixtures.Utf8(slide);
            using var input = TestFixtures.CreateZipPackage(parts);
            using var output = new MemoryStream();
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, DiagnosticSink = diagnostics.Add });

            string pdf = NormalizeGeometryContent(Encoding.ASCII.GetString(output.ToArray()));
            var pictureWarnings = diagnostics.Where(d => d.Id == "PPTX_UNSUPPORTED_PICTURE_FILL").ToArray();
            TestAssert.Equal(unsupported ? 1 : 0, pictureWarnings.Length);
            if (unsupported)
                TestAssert.Equal("/ppt/slides/slide1.xml", pictureWarnings[0].PartName);
            TestAssert.Equal(paintsPicture, pdf.Contains("/Subtype /Image", StringComparison.Ordinal));
            TestAssert.Equal(paintsPicture, pdf.Contains("/Im1 Do", StringComparison.Ordinal));
            int frame = pdf.IndexOf("108 396 108 72 re W* n", StringComparison.Ordinal);
            if (cropped && paintsPicture)
            {
                int image = pdf.IndexOf("216 0 0 72 54 396 cm /Im1 Do", StringComparison.Ordinal);
                TestAssert.True(frame >= 0 && frame < image,
                    "Clip the destination fill rectangle before painting the scaled source crop.");
                if (customPaths is not null)
                {
                    int mask = pdf.IndexOf("72 468 m 192 468 l 192 396 l 72 396 l h W* n", StringComparison.Ordinal);
                    TestAssert.True(mask >= 0 && mask < frame, "Clip the picture to the authored custom silhouette before its crop.");
                }
            }
            else
                TestAssert.Equal(-1, frame);
        }

        var (localPicture, localDiagnostics) = RenderGrouped(inheritFill: false);
        var (inheritedPicture, inheritedDiagnostics) = RenderGrouped(inheritFill: true);
        var (distinctFrame, distinctDiagnostics) = RenderGrouped(inheritFill: true, narrowChild: true);
        TestAssert.Contains("/Im1 Do", Encoding.ASCII.GetString(localPicture));
        TestAssert.True(localPicture.AsSpan().SequenceEqual(inheritedPicture), "Coincident group and child frames should produce the same image paint.");
        TestAssert.Equal(0, localDiagnostics.Count);
        TestAssert.Equal(0, inheritedDiagnostics.Count);
        var (fixedTexture, fixedDiagnostics) = RenderGrouped(inheritFill: true, fixedTexture: true);
        TestAssert.True(inheritedPicture.AsSpan().SequenceEqual(fixedTexture),
            "An unturned group and child share the fixed texture's sampling basis.");
        TestAssert.Equal(0, fixedDiagnostics.Count);

        var (turnedFrame, turnedDiagnostics) = RenderGrouped(inheritFill: true, fixedTexture: true, groupTurn: 5400000);
        TestAssert.True(!Encoding.ASCII.GetString(turnedFrame).Contains("/Im1 Do", StringComparison.Ordinal),
            "A turned group still requires an independent fixed texture frame.");
        TestAssert.Equal("PPTX_UNSUPPORTED_GROUP_PICTURE_FRAME", turnedDiagnostics.Single().Id);
        TestAssert.True(!Encoding.ASCII.GetString(distinctFrame).Contains("/Im1 Do", StringComparison.Ordinal),
            "A differently sized child requires an independent image sampling frame.");
        TestAssert.Equal("PPTX_UNSUPPORTED_GROUP_PICTURE_FRAME", distinctDiagnostics.Single().Id);
        TestAssert.Equal("/ppt/slides/slide1.xml", distinctDiagnostics.Single().PartName);

        (byte[] Pdf, List<OoxPdfDiagnostic> Diagnostics) RenderGrouped(bool inheritFill, bool narrowChild = false,
            bool fixedTexture = false, int groupTurn = 0)
        {
            XNamespace a = OoxNamespaces.DrawingNamespace;
            XNamespace p = OoxNamespaces.PresentationNamespace;
            var xml = XDocument.Parse(authoredSlide);
            XElement shape = xml.Descendants(p + "sp").Single();
            XElement properties = shape.Element(p + "spPr")!;
            XElement transform = properties.Element(a + "xfrm")!;
            XElement offset = transform.Element(a + "off")!;
            XElement size = transform.Element(a + "ext")!;
            XElement fill = properties.Element(a + "blipFill")!;
            fill.Add(new XElement(a + "stretch", new XElement(a + "fillRect", new XAttribute("l", 25000))));
            if (fixedTexture) fill.SetAttributeValue("rotWithShape", "0");
            var group = new XElement(p + "grpSp",
                new XElement(p + "nvGrpSpPr",
                    new XElement(p + "cNvPr", new XAttribute("id", 2), new XAttribute("name", "Picture group")),
                    new XElement(p + "cNvGrpSpPr"), new XElement(p + "nvPr")),
                new XElement(p + "grpSpPr",
                    new XElement(a + "xfrm", new XElement(offset), new XElement(size),
                        new XElement(a + "chOff", offset.Attributes()), new XElement(a + "chExt", size.Attributes())),
                    new XElement(fill)));
            if (groupTurn != 0)
                group.Element(p + "grpSpPr")!.Element(a + "xfrm")!.SetAttributeValue("rot", groupTurn);
            if (inheritFill)
                fill.ReplaceWith(new XElement(a + "grpFill"));
            if (narrowChild)
                size.SetAttributeValue("cx", 914400);
            shape.ReplaceWith(group);
            group.Add(shape);
            parts[Slide] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            using var input = TestFixtures.CreateZipPackage(parts);
            using var output = new MemoryStream();
            var diagnostics = new List<OoxPdfDiagnostic>();
            OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, DiagnosticSink = diagnostics.Add });
            return (output.ToArray(), diagnostics);
        }
    }

    public static void PptxSyntheticRgbaPngPicturePreservesSoftMask() =>
        AssertPaintedPng(TestFixtures.CreateRgbaPng(2, 1, [255, 0, 0, 255, 0, 0, 255, 64]), expectedAlpha: [255, 64]);

    public static void PptxSyntheticEllipsePictureFillClipsImage()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:sp>
                    <p:spPr>
                      <a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm>
                      <a:prstGeom prst="ellipse"/>
                      <a:blipFill><a:blip r:embed="rId1"/></a:blipFill>
                    </p:spPr>
                  </p:sp></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(1, 1, [255, 0, 0])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("W n", pdf);
        TestAssert.Contains("/Im1 Do", pdf);
    }

    public static void PptxSyntheticBmpPictureAppliesDuotoneRecolor()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="bmp" ContentType="image/bmp"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.bmp"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree>
                    <p:pic>
                      <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                      <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    </p:pic>
                    <p:pic>
                      <p:blipFill><a:blip r:embed="rId1"><a:duotone><a:srgbClr val="000000"/><a:srgbClr val="FFFFFF"/></a:duotone></a:blip></p:blipFill>
                      <p:spPr><a:xfrm><a:off x="3657600" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                    </p:pic>
                  </p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.bmp"] = TestFixtures.CreateRgbBmp(2, 1, [255, 0, 0, 0, 0, 255])
        });
        string output = Path.ChangeExtension(input, ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        List<byte[]> images = PptxTests.ReadPdfDeviceRgbImageStreams(output, width: 2, height: 1);
        TestAssert.Equal(2, images.Count);
        MatchCollection imageObjects = Regex.Matches(pdf, @"(?m)^(?<id>\d+) 0 obj\s+<< /Type /XObject /Subtype /Image\b");
        TestAssert.Equal(2, imageObjects.Count);
        TestAssert.Contains($"/Im1 {imageObjects[0].Groups["id"].Value} 0 R", pdf);
        TestAssert.Contains($"/Im2 {imageObjects[1].Groups["id"].Value} 0 R", pdf);
        TestAssert.True(Regex.IsMatch(pdf, @"144 0 0 72 72 396 cm\s+/Im1 Do\b"),
            "The left picture must paint the original resource at its authored size and position.");
        TestAssert.True(Regex.IsMatch(pdf, @"144 0 0 72 288 396 cm\s+/Im2 Do\b"),
            "The right picture must paint the recolored resource at its authored size and position.");
        TestAssert.True(images[0].AsSpan().SequenceEqual(new byte[] { 255, 0, 0, 0, 0, 255 }),
            "The painted original must keep both authored RGB samples.");
        TestAssert.True(images[1].AsSpan().SequenceEqual(new byte[] { 54, 54, 54, 18, 18, 18 }),
            "The painted duotone must map the red and blue samples to their authored black-to-white luminances.");
        TestAssert.True(diagnostics.All(d => d.Id != "PPTX_UNSUPPORTED_IMAGE_RECOLOR"), "Supported BMP duotone recolor should not emit unsupported diagnostics.");
        TestAssert.True(diagnostics.All(d => d.Id != "IMAGE_UNSUPPORTED_FORMAT"), "Supported BMP duotone recolor should render instead of emitting unsupported image diagnostics.");
    }

    public static void PptxUnsupportedPngImageEmitsDiagnostic()
    {
        using var input = CreateSyntheticPngPicturePackage(TestFixtures.CreateUnsupportedHighBitDepthPng());
        using var output = new MemoryStream();
        var collector = new DiagnosticCollector();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, DiagnosticSink = collector.Add });

        string pdf = Encoding.ASCII.GetString(output.ToArray());
        TestAssert.Contains("/Type /Page ", pdf);
        TestAssert.DoesNotContain("/Subtype /Image", pdf);
        TestAssert.DoesNotContain("/Im1 Do", pdf);
        var diagnostic = collector.Diagnostics.Single();
        TestAssert.Equal("IMAGE_UNSUPPORTED_FORMAT", diagnostic.Id);
        TestAssert.Equal(OoxPdfSeverity.Error, diagnostic.Severity);
        TestAssert.Equal("/ppt/media/image1.png", diagnostic.PartName);
        TestAssert.Equal(1, diagnostic.SlideIndex ?? 0);
        TestAssert.Equal("Ignored", diagnostic.Fallback);
    }

    public static void PptxSyntheticCroppedPictureUsesClipping()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"/><a:srcRect l="25000" r="25000"/></p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.png"] = TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255])
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("72 396 144 72 re W* n", pdf);
        TestAssert.DoesNotContain(" re W n", pdf);
        TestAssert.Contains("144 0 0 72 72 396 cm", pdf);
        TestAssert.DoesNotContain("288 0 0 72 0 396 cm", pdf);
        TestAssert.Contains("/Im1 Do", pdf);

        byte[] source =
        [
            255, 0, 0, 0, 255, 0, 0, 0, 255,
            255, 255, 0, 18, 191, 216, 255, 0, 255,
            128, 0, 0, 0, 128, 0, 0, 0, 128
        ];
        foreach (var (inset, size, expected) in new (string Inset, int Size, byte[] Expected)[]
        {
            ("33333", 1, [18, 191, 216]),
            ("33.333%", 1, [18, 191, 216]),
            ("25000", 3, source),
            ("33.3331%", 3, source)
        })
        {
            var parts = SyntheticPngPictureParts(TestFixtures.CreateRgbPng(3, 3, source));
            const string slide = "ppt/slides/slide1.xml";
            var xml = XElement.Parse(Encoding.UTF8.GetString(parts[slide]));
            XNamespace a = OoxNamespaces.DrawingNamespace;
            xml.Descendants(a + "blip").Single().AddAfterSelf(
                new XElement(a + "srcRect", new XAttribute("l", inset), new XAttribute("t", inset),
                    new XAttribute("r", inset), new XAttribute("b", inset)));
            parts[slide] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));

            using var croppedInput = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(croppedInput, default);
            var document = new PptxReader().Read(package, default);
            var page = new PptxRenderer(new TestFaceFontResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
            var image = page.Images.Single().Image;

            TestAssert.Contains("72 396 144 72 re W* n", page.Content);
            TestAssert.Contains("144 0 0 72 72 396 cm", page.Content);
            TestAssert.Contains("/Im1 Do", page.Content);
            TestAssert.Equal(size, image.Width);
            TestAssert.Equal(size, image.Height);
            TestAssert.True(TestFixtures.InflateZlib(image.Bytes).SequenceEqual(expected),
                $"The painted crop retains the expected source pixels for an inset of {inset}.");
        }
    }

    // RV18: numbers trailing a close used to hang the path walk because Z
    // consumed no tokens. The shared parser stops there instead, so the
    // conversion terminates and the supported prefix still paints.
    public static void PptxSyntheticSvgPathNumbersAfterCloseTerminate()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                <Default Extension="xml" ContentType="application/xml"/>
                <Default Extension="svg" ContentType="image/svg+xml"/>
                <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.svg"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"
                       xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                       xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"
                       xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip r:embed="rId1"/></a:ext></a:extLst></a:blip></p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """),
            ["ppt/media/image1.svg"] = TestFixtures.Utf8("""
                <svg viewBox="0 0 20 10" xmlns="http://www.w3.org/2000/svg">
                <path d="M0 0 L20 0 L20 10 L0 10 Z 5" fill="#112233"/>
                </svg>
                """)
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");

        OoxPdfConverter.Convert(input, output);

        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.Contains("0.067 0.133 0.2 rg", pdf);
        TestAssert.Contains(" m", pdf);
        TestAssert.DoesNotContain("/Subtype /Image", pdf);
    }

    // RV08: a dangling image relationship errors visibly instead of failing the conversion.
    public static void PptxMissingImagePartDiagnosesErrorAndContinues()
    {
        string input = TestFixtures.WriteTempPackage(".pptx", new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Default Extension="xml" ContentType="application/xml"/>
                  <Default Extension="png" ContentType="image/png"/>
                  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
                  <Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>
                </Types>
                """),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image1.png"/>
                </Relationships>
                """),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <?xml version="1.0" encoding="UTF-8"?>
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <p:cSld><p:spTree><p:pic>
                    <p:blipFill><a:blip r:embed="rId1"/></p:blipFill>
                    <p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"/></p:spPr>
                  </p:pic></p:spTree></p:cSld>
                </p:sld>
                """)
        });
        string output = Path.ChangeExtension(Path.GetTempFileName(), ".pdf");
        var diagnostics = new List<OoxPdfDiagnostic>();

        OoxPdfConverter.Convert(input, output, new OoxPdfOptions { DiagnosticSink = diagnostics.Add });

        OoxPdfDiagnostic[] matches = diagnostics.Where(d => d.Id == "IMAGE_MISSING_PART").ToArray();
        TestAssert.Equal(1, matches.Length);
        TestAssert.Equal(OoxPdfSeverity.Error, matches[0].Severity);
        TestAssert.Equal("Ignored", matches[0].Fallback);
        string pdf = File.ReadAllText(output, Encoding.ASCII);
        TestAssert.DoesNotContain("/Subtype /Image", pdf);
    }
}
