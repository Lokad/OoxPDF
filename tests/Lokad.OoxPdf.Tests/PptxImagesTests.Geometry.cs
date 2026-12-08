using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxImagesTests
{
    public static void PptxSvgRectanglePercentagesSurviveCoincidentNestedViewports()
    {
        const string mediaPart = "ppt/media/image5.svg";
        const string orange = "1 0.533 0 rg";
        XNamespace svg = "http://www.w3.org/2000/svg";
        var source = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-svg-extensions.pptx"),
            "FFF2E02F08E7092010028D7E6A63F96AE0299A9DF0A4C73EEB575DCC8E0217B8");

        var root = Render(rectangle => rectangle);
        string content = root.Page.Content.ReplaceLineEndings("\n");
        TestAssert.Contains("/GS60000F100000S gs\n" + orange + "\n372 225 m\n588 225 l\n588 63 l\n372 63 l\nh\nf", content);
        TestAssert.Equal(0, root.Diagnostics.Count);
        AssertEquivalent(root, Render(rectangle => Viewport(rectangle, explicitOrigin: true)));
        AssertEquivalent(root, Render(rectangle => Viewport(rectangle, size: "100%")));
        AssertEquivalent(root, Render(rectangle => Viewport(Viewport(rectangle, size: "100%"), size: "100%")));
        foreach (string matrix in new[] { "matrix(1 0 0 1 0 0)", "matrix(1, 0, 0, 1, 0, 0)" })
        {
            AssertEquivalent(root, Render(rectangle =>
            {
                var viewport = Viewport(rectangle, explicitOrigin: true, size: "100%");
                viewport.SetAttributeValue("transform", matrix);
                return viewport;
            }));
        }
        foreach (string viewBox in new[] { "0 0 100 100", "0, 0, 100, 100" })
        {
            AssertEquivalent(root, Render(rectangle =>
            {
                var viewport = Viewport(rectangle, explicitOrigin: true, size: "100%");
                viewport.SetAttributeValue("viewBox", viewBox);
                return viewport;
            }));
        }
        AssertEquivalent(root, Render(rectangle =>
        {
            rectangle.SetAttributeValue("rx", "0%");
            return Viewport(rectangle);
        }));

        var rounded = Render(rectangle =>
        {
            rectangle.SetAttributeValue("rx", 10);
            rectangle.SetAttributeValue("ry", 15);
            return Viewport(rectangle);
        });
        TestAssert.True(rounded.Page.Content != root.Page.Content, "The literal radii round the corners.");
        AssertEquivalent(rounded, Render(rectangle =>
        {
            rectangle.SetAttributeValue("rx", "10%");
            rectangle.SetAttributeValue("ry", "15%");
            return Viewport(Viewport(rectangle));
        }));
        AssertEquivalent(rounded, Render(rectangle =>
        {
            rectangle.SetAttributeValue("style", "rx:10%;ry:15%");
            return Viewport(rectangle);
        }));

        var translated = Render(rectangle => Translate(rectangle));
        TestAssert.Contains(orange, translated.Page.Content);
        AssertEquivalent(translated, Render(rectangle => Viewport(Translate(Viewport(rectangle)), explicitOrigin: true)));

        var unresolved = Render(rectangle =>
        {
            var narrowerAncestor = Viewport(Viewport(new XElement(rectangle)));
            narrowerAncestor.SetAttributeValue("width", 80);
            var narrowerPercentage = Viewport(Viewport(new XElement(rectangle), size: "100%"));
            narrowerPercentage.SetAttributeValue("width", "80%");
            var fontRelative = Viewport(new XElement(rectangle), size: "1em");
            var translatedViewport = Viewport(new XElement(rectangle));
            translatedViewport.SetAttributeValue("x", 5);
            var transformedViewport = Viewport(new XElement(rectangle));
            transformedViewport.SetAttributeValue("transform", "translate(2 3)");
            var translatedMatrix = Viewport(new XElement(rectangle));
            translatedMatrix.SetAttributeValue("transform", "matrix(1 0 0 1 2 3)");
            var malformedMatrix = Viewport(new XElement(rectangle));
            malformedMatrix.SetAttributeValue("transform", "matrix(1,, 0 0 1 0 0)");
            var withViewBox = Viewport(new XElement(rectangle));
            withViewBox.SetAttributeValue("viewBox", "0 0 50 50");
            var shiftedViewBox = Viewport(new XElement(rectangle));
            shiftedViewBox.SetAttributeValue("viewBox", "5 0 100 100");
            var malformedViewBox = Viewport(rectangle);
            malformedViewBox.SetAttributeValue("viewBox", "0,, 0 100 100");
            return new XElement(svg + "g", narrowerAncestor, narrowerPercentage, fontRelative, translatedViewport,
                transformedViewport, translatedMatrix, malformedMatrix, withViewBox, shiftedViewBox, malformedViewBox);
        });
        TestAssert.DoesNotContain(orange, unresolved.Page.Content);

        (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) Render(Func<XElement, XElement> wrap)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            PptxInheritanceFixture.Edit(parts, mediaPart, image =>
            {
                XElement path = image.Root!.Element(svg + "path")!;
                var rectangle = new XElement(svg + "rect", new XAttribute("x", "5%"), new XAttribute("y", "5%"),
                    new XAttribute("width", "90%"), new XAttribute("height", "90%"), path.Attribute("fill"), path.Attribute("fill-opacity"));
                path.ReplaceWith(wrap(rectangle));
            });
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage page = new PptxRenderer(fontResolver: null).RenderPagesAsync(new PptxReader().Read(package, default), package,
                diagnostics.Add, default).ToBlockingEnumerable().Single();
            PdfContentValidator.ValidatePage(page, 0, default);
            return (page, diagnostics);
        }

        XElement Viewport(XElement child, bool explicitOrigin = false, string size = "100")
        {
            var viewport = new XElement(svg + "svg", new XAttribute("width", size), new XAttribute("height", size),
                new XAttribute("overflow", "visible"), child);
            if (explicitOrigin)
            {
                viewport.SetAttributeValue("x", 0);
                viewport.SetAttributeValue("y", 0);
            }
            return viewport;
        }

        XElement Translate(XElement child) => new(svg + "g", new XAttribute("transform", "translate(2 3)"), child);

        static void AssertEquivalent((PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) expected,
            (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) actual)
        {
            TestAssert.Equal(expected.Page.Content, actual.Page.Content);
            TestAssert.True(expected.Diagnostics.SequenceEqual(actual.Diagnostics), "The equivalent viewport retains the same diagnostics.");
        }
    }

    private static string PictureGeometryCase(string name) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "PictureGeometry", name + ".pptx"));

    public static void PptxPicturePlaceholderInheritsMatchingLayoutFrame()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        const string layoutPart = "ppt/slideLayouts/slideLayout7.xml";
        const string relationshipsPart = "ppt/slides/_rels/slide1.xml.rels";
        const string uri = "https://example.invalid/picture-frame";
        XNamespace p = OoxNamespaces.PresentationNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        var source = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        using (var archive = ZipFile.OpenRead(TestFixtures.PublicCasePath("pptx-ladder-08-shape-picture-zorder.pptx")))
        {
            foreach (ZipArchiveEntry entry in archive.Entries)
            {
                using var input = entry.Open();
                using var payload = new MemoryStream();
                input.CopyTo(payload);
                source.Add(entry.FullName, payload.ToArray());
            }
        }

        PdfPage direct = Render(null, 914400, "0", hasSlidePlaceholder: false);
        PdfPage inherited = Render("42", null);
        TestAssert.Equal(direct.Content, inherited.Content);
        AssertPictureFrame(direct, 72);
        AssertPictureFrame(inherited, 72);
        foreach (var (slideIndex, layoutIndex) in new (string?, string?)[]
                 { ("+42", "42"), ("42", "+42"), ("0", "0"), (null, "0"), ("0", null), (null, null) })
        {
            PdfPage equivalent = Render(slideIndex, null, layoutIndex);
            TestAssert.Equal(inherited.Content, equivalent.Content);
            AssertPictureFrame(equivalent, 72);
        }
        PdfPage emptyTransform = Render("42", null, editTransform: transform => transform.ReplaceWith(new XElement(a + "xfrm")));
        TestAssert.Equal(inherited.Content, emptyTransform.Content);
        AssertPictureFrame(emptyTransform, 72);
        foreach (XAttribute[] attributes in new XAttribute[][]
                 {
                     [new("flipH", "false")], [new("flipH", "0")], [new("flipV", "0")],
                     [new("flipH", "false"), new("flipV", "false")], [new("rot", "0")]
                 })
        {
            PdfPage equivalent = Render("42", null, editTransform: ReplaceTransform(attributes));
            TestAssert.Equal(emptyTransform.Content, equivalent.Content);
            AssertPictureFrame(equivalent, 72);
        }

        foreach (var (axis, otherAxis) in new[] { ("flipH", "flipV"), ("flipV", "flipH") })
        {
            Action<XElement> layoutFlip = layout => layout.SetAttributeValue(otherAxis, "1");
            PdfPage layoutOnly = Render("42", null, editLayoutTransform: layoutFlip);
            PdfPage explicitOtherDefault = Render("42", null, editTransform: ReplaceTransform(new XAttribute(axis, "0")),
                editLayoutTransform: layoutFlip);
            TestAssert.Equal(1, layoutOnly.Images.Count);
            TestAssert.Equal(layoutOnly.Content, explicitOtherDefault.Content);
            TestAssert.Equal(layoutOnly.Annotations.Single(), explicitOtherDefault.Annotations.Single());
            AssertNoPicture(Render("42", null, editTransform: ReplaceTransform(new XAttribute(otherAxis, "0")),
                editLayoutTransform: layoutFlip));
        }
        AssertNoPicture(Render("42", null, editTransform: ReplaceTransform(new XAttribute("rot", "0")),
            editLayoutTransform: layout => layout.SetAttributeValue("rot", "5400000")));
        AssertNoPicture(Render("42", null, editTransform: ReplaceTransform(new XAttribute("flipH", "true"))));
        AssertNoPicture(Render("42", null, editTransform: ReplaceTransform(new XAttribute("flipH", "invalid"))));
        AssertNoPicture(Render("42", null, editTransform: ReplaceTransform(new XAttribute("rot", "invalid"))));
        AssertNoPicture(Render("43", null, editTransform: transform => transform.ReplaceWith(new XElement(a + "xfrm"))));
        AssertNoPicture(Render("42", null, editTransform: transform => transform.Element(a + "ext")!.Remove()));
        AssertNoPicture(Render("42", null, editTransform: transform =>
            transform.ReplaceWith(new XElement(a + "xfrm", new XAttribute("rot", 5400000)))));
        AssertPictureFrame(Render("42", 1143000), 90);
        AssertNoPicture(Render("43", null));
        AssertNoPicture(Render("invalid", null, "0"));
        AssertNoPicture(Render("0", null, "invalid"));
        AssertNoPicture(Render("4294967295", null, "4294967295"));
        AssertNoPicture(Render(null, null, "0", hasSlidePlaceholder: false));

        Action<XElement> ReplaceTransform(params XAttribute[] attributes) =>
            local => local.ReplaceWith(new XElement(a + "xfrm", attributes));

        PdfPage Render(string? placeholderIndex, int? localX, string? layoutIndex = "42", bool hasSlidePlaceholder = true,
            Action<XElement>? editTransform = null, Action<XElement>? editLayoutTransform = null)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            XDocument slide = ReadXml(slidePart);
            XElement picture = slide.Descendants(p + "pic").Single();
            XElement nonVisual = picture.Element(p + "nvPicPr")!;
            nonVisual.Element(p + "cNvPr")!.Add(new XElement(a + "hlinkClick", new XAttribute(r + "id", "frameLink")));
            XElement transform = picture.Element(p + "spPr")!.Element(a + "xfrm")!;
            if (hasSlidePlaceholder)
                nonVisual.Element(p + "nvPr")!.Add(Placeholder(placeholderIndex));
            XDocument layout = ReadXml(layoutPart);
            XElement layoutTransform = new(transform);
            editLayoutTransform?.Invoke(layoutTransform);
            layout.Descendants(p + "spTree").Single().Add(new XElement(p + "sp",
                new XElement(p + "nvSpPr", new XElement(p + "cNvPr", new XAttribute("id", 99), new XAttribute("name", "Picture placeholder")),
                    new XElement(p + "cNvSpPr"), new XElement(p + "nvPr", Placeholder(layoutIndex))),
                new XElement(p + "spPr", layoutTransform)));
            parts[layoutPart] = TestFixtures.Utf8(layout.ToString());
            if (localX is { } x)
                transform.Element(a + "off")!.SetAttributeValue("x", x);
            else if (editTransform is not null)
                editTransform(transform);
            else
                transform.Remove();
            parts[slidePart] = TestFixtures.Utf8(slide.ToString());

            XDocument relationships = ReadXml(relationshipsPart);
            XElement root = relationships.Root!;
            root.Add(new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "frameLink"),
                new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri),
                new XAttribute("TargetMode", "External")));
            parts[relationshipsPart] = TestFixtures.Utf8(relationships.ToString());
            using var package = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(package);
        }

        XDocument ReadXml(string name)
        {
            using var stream = new MemoryStream(source[name]);
            return XDocument.Load(stream);
        }

        XElement Placeholder(string? index) => new(p + "ph", new XAttribute("type", "pic"),
            index is null ? null : new XAttribute("idx", index));

        static void AssertNoPicture(PdfPage page)
        {
            TestAssert.Equal(0, page.Images.Count);
            TestAssert.Equal(0, page.Annotations.Count);
        }

        static void AssertPictureFrame(PdfPage page, int left)
        {
            string image = page.Images.Single().ResourceName;
            TestAssert.Contains(FormattableString.Invariant($"144 0 0 72 {left} 396 cm /{image} Do"), NormalizeGeometryContent(page.Content));
            PdfLinkAnnotation link = page.Annotations.Single();
            TestAssert.Equal(uri, link.Uri);
            TestAssert.Equal(new PdfRectangle(left, 396, 144, 72), new PdfRectangle(link.X, link.Y, link.Width, link.Height));
        }
    }

    public static void PptxPictureGeometrySceneRetainsPresetAndAdjustmentOwners()
    {
        string path = PictureGeometryCase("picture-geometry-controls");
        TestAssert.Equal("E6130C6E1BF4382CDDDB1201866154EF7ACE0E053713288270BE927E1FE6DFD6",
            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))));
        using var stream = File.OpenRead(path);
        var package = OoxPackage.Open(stream, default);
        var document = new PptxReader().Read(package, default);
        var scene = new PptxSceneBuilder().Build(document, package, default);
        var expected = new[] { "rect", "ellipse", "roundRect", "roundRect", "triangle", "ellipse", "ellipse" };
        for (int i = 0; i < expected.Length; i++)
        {
            var picture = scene.Slides[i].SlideNodes.Single().Picture!;
            TestAssert.Equal(expected[i], picture.Preset);
            TestAssert.True(!picture.HasCustomGeometry, "Preset pictures retain their own geometry kind.");
            if (i == 3) TestAssert.Equal(40000d, picture.PresetAdjustments["adj"]);
        }
    }

    public static void PptxPictureSolidBackingPaintsBeneathTransparentImage()
    {
        const string fillPaint = "0.133 0.667 0.267 rg 144 252 144 144 re f*";
        const string imagePaint = "144 0 0 144 144 252 cm /Im1 Do";
        const string slidePart = "ppt/slides/slide1.xml";
        XNamespace p = OoxNamespaces.PresentationNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        string source = TestFixtures.PublicCasePath("pptx-ladder-07-image-alpha.pptx");
        var template = PptxInheritanceFixture.ReadParts(source,
            "98352E06FB01A461126D858D080F5C1761D9A9BB9FFB8F25D371A2FEB5C6F940");

        PdfPage control = Render((picture, properties) => picture.AddBeforeSelf(new XElement(p + "sp",
            new XElement(p + "nvSpPr", new XElement(p + "cNvPr", new XAttribute("id", 100), new XAttribute("name", "Backing")),
                new XElement(p + "cNvSpPr"), new XElement(p + "nvPr")),
            new XElement(p + "spPr", properties.Elements(), Backing()))));
        PdfPage backed = Render((_, properties) => properties.Add(Backing()));
        TestAssert.True(string.Equals(control.Content, backed.Content, StringComparison.Ordinal),
            "The backing and an equivalent independent underlay must paint the same picture.");
        PdfPage groupedDirect = Render((picture, properties) =>
        {
            properties.Add(Backing());
            WrapInGroup(picture, Backing());
        });
        PdfPage groupedInherited = Render((picture, properties) =>
        {
            properties.Add(new XElement(a + "grpFill"));
            WrapInGroup(picture, Backing());
        });
        TestAssert.Equal(groupedDirect.Content, groupedInherited.Content);
        foreach (PdfPage page in new[] { control, backed, groupedInherited })
        {
            string content = NormalizeGeometryContent(page.Content);
            int fill = content.IndexOf(fillPaint, StringComparison.Ordinal);
            TestAssert.True(fill >= 0 && fill < content.IndexOf(imagePaint, StringComparison.Ordinal),
                "The solid backing must occupy the picture frame underneath the original image.");
            var image = page.Images.Single().Image;
            TestAssert.Equal(2, image.Width);
            TestAssert.Equal(2, image.Height);
            byte[] rgb = TestFixtures.InflateZlib(image.Bytes);
            TestAssert.True(rgb.AsSpan(0, 3).SequenceEqual(new byte[] { 255, 0, 0 }) &&
                rgb.AsSpan(6, 3).SequenceEqual(new byte[] { 0, 0, 255 }),
                "The opaque red and blue pixels keep their original colors.");
            TestAssert.True(TestFixtures.InflateZlib(TestAssert.NotNull(image.Alpha)).SequenceEqual(new byte[] { 255, 0, 255, 0 }),
                "The two transparent picture pixels reveal the backing beneath them.");
            PdfContentValidator.ValidatePage(page, 0, default);
        }

        using var unmodified = File.OpenRead(source);
        PdfPage absent = PptxTests.RenderSingleSlidePage(unmodified);
        TestAssert.Equal(absent.Content, Render((_, properties) => properties.Add(new XElement(a + "noFill"))).Content);
        TestAssert.Equal(absent.Content, Render((_, properties) => properties.Add(Backing(0))).Content);
        PdfPage groupNoFill = Render((picture, properties) =>
        {
            properties.Add(new XElement(a + "grpFill"));
            WrapInGroup(picture, new XElement(a + "noFill"));
        });
        TestAssert.DoesNotContain(fillPaint, NormalizeGeometryContent(groupNoFill.Content));
        TestAssert.Equal(groupNoFill.Content, Render((picture, properties) =>
        {
            properties.Add(new XElement(a + "noFill"));
            WrapInGroup(picture, Backing());
        }).Content);

        PdfPage rotated = Render((picture, properties) =>
        {
            properties.Element(a + "prstGeom")!.SetAttributeValue("prst", "ellipse");
            properties.Element(a + "xfrm")!.SetAttributeValue("rot", 1800000);
            properties.Add(Backing(50000));
            picture.Element(p + "blipFill")!.Element(a + "blip")!.Add(new XElement(a + "alphaModFix", new XAttribute("amt", 25000)));
        });
        string rotationPaint = NormalizeGeometryContent(rotated.Content);
        string backingState = rotated.ExtGStates.Single(state => state.FillAlpha == .5d).ResourceName;
        string imageState = rotated.ExtGStates.Single(state => state.FillAlpha == .25d).ResourceName;
        const string ellipseStart = "288 324 m";
        TestAssert.Contains($"/{backingState} gs 0.133 0.667 0.267 rg {ellipseStart}", rotationPaint);
        TestAssert.Contains($"/{imageState} gs q {ellipseStart}", rotationPaint);
        TestAssert.Equal(2, rotationPaint.AsSpan().Count("0.866025 -0.5 0.5 0.866025"));
        PdfContentValidator.ValidatePage(rotated, 0, default);

        XElement Backing(int? alpha = null) => new(a + "solidFill",
            new XElement(a + "srgbClr", new XAttribute("val", "22AA44"),
                alpha is { } amount ? new XElement(a + "alpha", new XAttribute("val", amount)) : null));

        void WrapInGroup(XElement picture, XElement fill)
        {
            picture.ReplaceWith(new XElement(p + "grpSp",
                new XElement(p + "nvGrpSpPr", new XElement(p + "cNvPr", new XAttribute("id", 100), new XAttribute("name", "Picture group")),
                    new XElement(p + "cNvGrpSpPr"), new XElement(p + "nvPr")),
                new XElement(p + "grpSpPr", new XElement(a + "xfrm",
                    new XElement(a + "off", new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(a + "ext", new XAttribute("cx", 12192000), new XAttribute("cy", 6858000)),
                    new XElement(a + "chOff", new XAttribute("x", 0), new XAttribute("y", 0)),
                    new XElement(a + "chExt", new XAttribute("cx", 12192000), new XAttribute("cy", 6858000))), fill),
                picture));
        }

        PdfPage Render(Action<XElement, XElement> edit)
        {
            var parts = new Dictionary<string, byte[]>(template, StringComparer.Ordinal);
            PptxInheritanceFixture.Edit(parts, slidePart, slide =>
            {
                var picture = slide.Descendants(p + "pic").Single();
                edit(picture, picture.Element(p + "spPr")!);
            });
            using var stream = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(stream);
        }
    }

    public static void PptxPictureThemeOutlineKeepsAuthoredFramePaint()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        const string themePart = "ppt/theme/theme1.xml";
        const string magenta = "1 0 0.502 RG";
        XNamespace p = OoxNamespaces.PresentationNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var source = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-07-image-alpha.pptx"),
            "98352E06FB01A461126D858D080F5C1761D9A9BB9FFB8F25D371A2FEB5C6F940");
        var resolver = new PortableRenderingTests.PinnedResolver();
        using var unmodified = TestFixtures.CreateZipPackage(source);
        PdfPage original = PptxTests.RenderSingleSlidePage(unmodified, resolver);

        XElement magentaOutline = Outline(101600, "FF0080");
        magentaOutline.Add(new XElement(a + "miter", new XAttribute("lim", "100000")));
        PptxInheritanceFixture.Edit(source, themePart, theme => theme.Descendants(a + "lnStyleLst").Single()
            .Elements(a + "ln").ElementAt(2).ReplaceWith(new XElement(magentaOutline)));

        PdfPage local = Render(0, magentaOutline);
        PdfPage indexed = Render(3);
        string indexedPaint = NormalizeGeometryContent(indexed.Content);
        TestAssert.Contains($"{magenta} 8 w 0 j q 1 M 140 248 152 152 re S Q 0 j", indexedPaint);
        TestAssert.Equal(local.Content, indexed.Content);

        PdfPage localOverride = Render(3, Outline(50800, "00FF00"));
        string overridePaint = NormalizeGeometryContent(localOverride.Content);
        TestAssert.Contains("0 1 0 RG 4 w 0 j q 1 M 142 250 148 148 re S Q 0 j", overridePaint);
        TestAssert.DoesNotContain(magenta, overridePaint);
        TestAssert.Equal(original.Content, Render(0).Content);
        TestAssert.Equal(original.Content, Render(3, new XElement(a + "ln", new XElement(a + "noFill"))).Content);

        foreach (PdfPage page in new[] { local, indexed, localOverride })
        {
            TestAssert.Contains("144 0 0 144 144 252 cm /Im1 Do", NormalizeGeometryContent(page.Content));
            TestAssert.True(original.Images.Single().Image.HasIdenticalContent(page.Images.Single().Image),
                "The picture bytes and alpha mask are independent of the outline owner.");
            PdfContentValidator.ValidatePage(page, 0, default);
        }

        PdfPage Render(int index, XElement? directLine = null)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            PptxInheritanceFixture.Edit(parts, slidePart, slide =>
            {
                var picture = slide.Descendants(p + "pic").Single();
                if (directLine is not null)
                    picture.Element(p + "spPr")!.Add(new XElement(directLine));
                picture.Add(new XElement(p + "style", Reference("lnRef", index), Reference("fillRef", 0),
                    Reference("effectRef", 0), Reference("fontRef", "minor")));
            });
            using var input = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(input, resolver);
        }

        XElement Reference(string name, object index) => new(a + name, new XAttribute("idx", index),
            new XElement(a + "schemeClr", new XAttribute("val", "accent1")));

        XElement Outline(int width, string color) => new(a + "ln", new XAttribute("w", width), new XAttribute("cap", "flat"),
            new XAttribute("cmpd", "sng"), new XAttribute("algn", "ctr"),
            new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", color))),
            new XElement(a + "prstDash", new XAttribute("val", "solid")));
    }

    public static void PptxPictureGeometryHeartFillUsesItsCurvedBounds()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        string path = TestFixtures.PublicCasePath("pptx-ladder-12-picture-fill-diagnostic.pptx");
        PdfPage page = RenderGeometryPages(path, diagnostics).Single();
        TestAssert.Equal(0, diagnostics.Count);
        string image = page.Images.Single().ResourceName;
        string content = NormalizeGeometryContent(page.Content);
        // The PowerPoint reference's two-sided silhouette has a notch and
        // lobes that extend beyond the nominal width. Use its actual fill box.
        const string clip = "390 320 m 427.5 413.333 573.75 320 390 200 c 206.25 320 352.5 413.333 390 320 c h W* n";
        string paint = $"181.312 0 0 158.018 299.344 200 cm /{image} Do";
        int clipStart = content.IndexOf(clip, StringComparison.Ordinal);
        TestAssert.True(clipStart >= 0 && clipStart < content.IndexOf(paint, StringComparison.Ordinal),
            "The heart mask must clip the correctly stretched image.");
    }

    public static void PptxPictureGeometryPaintClipsTheAuthoredFrameAndKeepsSourceCrop()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var pages = RenderGeometryPages(PictureGeometryCase("picture-geometry-controls"), diagnostics);
        TestAssert.Equal(9, pages.Length);
        TestAssert.Equal(0, diagnostics.Count);
        // The ellipse passes through each frame midpoint, with four cubic arcs.
        // A rectangular viewport clip elsewhere on the page cannot satisfy this.
        foreach (int index in new[] { 1, 5, 6, 7 })
        {
            string content = NormalizeGeometryContent(pages[index].Content);
            TestAssert.Contains("360 288 m", content);
            TestAssert.Contains("311.647 396 252 396 c", content);
            TestAssert.Contains("144 347.647 144 288 c", content);
            TestAssert.Contains("192.353 180 252 180 c", content);
            TestAssert.Contains("360 228.353 360 288 c h W n", content);
            TestAssert.True(content.IndexOf("h W n", StringComparison.Ordinal) < content.IndexOf("/Im1 Do", StringComparison.Ordinal),
                "The authored mask is established before image paint.");
        }
        TestAssert.True(!NormalizeGeometryContent(pages[0].Content).Contains(" c ", StringComparison.Ordinal),
            "An authored rectangle retains its established viewport path.");
        TestAssert.Contains("252 396 m", NormalizeGeometryContent(pages[4].Content));
        TestAssert.Contains("360 180 l", NormalizeGeometryContent(pages[4].Content));
        TestAssert.Contains("144 180 l", NormalizeGeometryContent(pages[4].Content));
        TestAssert.True(pages[1].Images[0].Image.Width != pages[5].Images[0].Image.Width,
            "Source crop changes retained image pixels while leaving the frame mask intact.");
        TestAssert.True(NormalizeGeometryContent(pages[2].Content) != NormalizeGeometryContent(pages[3].Content),
            "Rounded-rectangle adjustment guides change the actual clip path.");
    }

    public static void PptxPictureGeometryNonSquareSvgGroupsAndFollowingPaintRetainFrames()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var pages = RenderGeometryPages(PictureGeometryCase("picture-geometry-extended"), diagnostics);
        TestAssert.Equal(4, pages.Length);
        TestAssert.True(diagnostics.Count == 0, string.Join("; ", diagnostics.Select(d => d.Id + ": " + d.Message)));
        foreach (int index in new[] { 0, 2, 3 })
        {
            string content = NormalizeGeometryContent(pages[index].Content);
            TestAssert.Contains("432 324 m", content);
            TestAssert.Contains("144 363.765 144 324 c", content);
            TestAssert.Contains("432 284.235 432 324 c h W n", content);
        }
        TestAssert.Equal(0, pages[2].Images.Count); // native SVG paint, not the raster branch
        PdfImageResource cropped = pages[3].Images.Single();
        TestAssert.Equal(2, cropped.Image.Width);
        TestAssert.Equal(2, cropped.Image.Height);
        // The signed stretch changes the sampling matrix inside the authored mask.
        TestAssert.Contains($"172.8 252 288 122.4 re W* n q 288 0 0 122.4 172.8 252 cm /{cropped.ResourceName} Do",
            NormalizeGeometryContent(pages[3].Content));
        foreach (var page in pages)
        {
            var states = new Stack<bool>(); bool masked = false, sawMask = false, sawFollowing = false;
            foreach (string line in page.Content.Split('\n'))
            {
                string item = line.Trim();
                if (item == "q") states.Push(masked);
                else if (item == "Q") { TestAssert.True(states.Count != 0, "Picture state restores without underflow."); masked = states.Pop(); }
                else if (item == "W n") { masked = true; sawMask = true; }
                else if (item.StartsWith("0.667 0 0.667", StringComparison.Ordinal))
                {
                    TestAssert.True(sawMask && !masked, "Following corner paint is outside the picture mask's graphics state.");
                    sawFollowing = true;
                }
            }
            TestAssert.True(sawFollowing && states.Count == 0 && !masked, "The following object paints after a complete mask-state restore.");
        }
    }

    public static void PptxRectangularPictureOutsetsStayInsideAuthoredFrames()
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var png = TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255]);

        XElement Stretch(string right) => new(a + "stretch", new XElement(a + "fillRect", new XAttribute("r", right)));
        AssertRaster(RenderPictureWithSampling(SyntheticPngPictureParts(png), Stretch("-25000")), "W*");
        AssertRaster(RenderPictureWithSampling(SyntheticPngPictureParts(png), Stretch("-25000"), shapeFill: true), "W");
        PdfPage svg = RenderPictureWithSampling(SvgPictureParts(SolidSvgPicture), Stretch("-25%"));
        string svgContent = NormalizeGeometryContent(svg.Content);
        TestAssert.Equal(0, svg.Images.Count);
        TestAssert.Contains("72 396 144 72 re W n 0.067 0.133 0.2 rg 72 468 m 252 468 l 252 396 l", svgContent);
        TestAssert.Equal(0, RenderPictureWithSampling(SyntheticPngPictureParts(png), Stretch("-25000"), xOffsetEmu: -1828800).Images.Count);

        static void AssertRaster(PdfPage page, string clipRule)
        {
            string image = page.Images.Single().ResourceName;
            TestAssert.Contains($"72 396 144 72 re {clipRule} n q 180 0 0 72 72 396 cm /{image} Do",
                NormalizeGeometryContent(page.Content));
        }
    }

    public static void PptxPictureGeometrySourceOutsetsPreserveTheIntrinsicImageClip()
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var png = TestFixtures.CreateRgbPng(2, 2, [255, 0, 0, 0, 0, 255, 0, 255, 0, 255, 255, 0]);
        var signed = new XElement(a + "srcRect", new XAttribute("l", "-25%"), new XAttribute("r", "25000"),
            new XAttribute("t", "25000"), new XAttribute("b", "-25000"));
        var clipped = new XElement(a + "srcRect", new XAttribute("r", "25000"), new XAttribute("t", "25000"));
        var inset = new XElement(a + "fillRect", new XAttribute("l", "25000"), new XAttribute("b", "25000"));
        foreach (bool shapeFill in new[] { false, true })
        {
            PdfPage actual = RenderPictureWithSampling(SyntheticPngPictureParts(png), new XElement(a + "stretch"), signed, shapeFill);
            PdfPage control = RenderPictureWithSampling(SyntheticPngPictureParts(png), new XElement(a + "stretch", inset), clipped, shapeFill);
            TestAssert.Equal(control.Content, actual.Content);
            TestAssert.Equal(1, actual.Images.Count);
            TestAssert.Contains("108 414 108 54", NormalizeGeometryContent(actual.Content));
        }

        const string svg = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><rect x='-50' width='150' height='100' fill='#112233'/></svg>";
        PdfPage vector = RenderPictureWithSampling(SvgPictureParts(svg), new XElement(a + "stretch"),
            new XElement(a + "srcRect", new XAttribute("l", "-25000")));
        PdfPage vectorControl = RenderPictureWithSampling(SvgPictureParts(svg.Replace("<svg ", "<svg overflow='hidden' ", StringComparison.Ordinal)),
            new XElement(a + "stretch", new XElement(a + "fillRect", new XAttribute("l", "20000"))));
        TestAssert.Equal(0, vector.Images.Count);
        TestAssert.Equal(vectorControl.Content, vector.Content);
        TestAssert.Contains("100.8 396 115.2 72 re W n", NormalizeGeometryContent(vector.Content));

        PdfPage tiled = RenderPictureWithSampling(SyntheticPngPictureParts(png), new XElement(a + "tile"), signed);
        PdfPage tiledControl = RenderPictureWithSampling(SyntheticPngPictureParts(png), new XElement(a + "tile"), clipped);
        TestAssert.Equal(tiledControl.Content, tiled.Content);
    }

    public static void PptxShapePictureFillKeepsTextureOrientationAtOrthogonalTurns()
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var png = TestFixtures.CreateRgbPng(4, 1, [255, 0, 0, 0, 255, 0, 0, 0, 255, 255, 255, 0]);

        PdfPage original = Render(0);
        PdfPage fixedQuarterTurn = Render(90, "false");
        TestAssert.Equal(ImagePaint(original).Transform, ImagePaint(fixedQuarterTurn).Transform);
        TestAssert.Contains("216 396 m", NormalizeGeometryContent(fixedQuarterTurn.Content));
        TestAssert.Contains("h W n", NormalizeGeometryContent(fixedQuarterTurn.Content));
        PdfPage rotating = Render(90);
        TestAssert.True(ImagePaint(rotating).Transform.M12 < -143d,
            "The default rotates the directional image clockwise through the circle.");
        TestAssert.Equal(rotating.Content, Render(90, "true").Content);
        TestAssert.Equal(rotating.Content, Render(90, "invalid").Content);
        TestAssert.Equal(Render(45).Content, Render(45, "false").Content);

        TestAssert.Equal(ImagePaint(original).Transform, ImagePaint(Render(180, "0")).Transform);
        var fixedRectangle = ImagePaint(Render(270, "0", rectangle: true, flip: true));
        var literalRectangle = ImagePaint(Render(0, rectangle: true, flip: true, verticalFrame: true));
        TestAssert.Equal(literalRectangle.Transform, fixedRectangle.Transform);
        TestAssert.Equal(literalRectangle.Clip, fixedRectangle.Clip);
        TestAssert.True(fixedRectangle.Transform.M11 < 0d,
            "The cropped image keeps its leaf reflection in the quarter-turned physical frame.");

        PdfPage Render(int degrees, string? rotateWithShape = null, bool rectangle = false,
            bool flip = false, bool verticalFrame = false)
        {
            XElement? inset = rectangle ? new XElement(a + "fillRect", new XAttribute("l", "25000"),
                new XAttribute("b", "12500")) : null;
            XElement? crop = rectangle ? new XElement(a + "srcRect", new XAttribute("r", "25000")) : null;
            PdfPage page = RenderPictureWithSampling(SyntheticPngPictureParts(png), new XElement(a + "stretch", inset),
                crop, shapeFill: true, editProperties: properties =>
                {
                    XElement transform = properties.Element(a + "xfrm")!;
                    transform.SetAttributeValue("rot", degrees * 60000);
                    transform.SetAttributeValue("flipH", flip ? "1" : null);
                    XElement extents = transform.Element(a + "ext")!;
                    if (!rectangle)
                    {
                        properties.Element(a + "prstGeom")!.SetAttributeValue("prst", "ellipse");
                        extents.SetAttributeValue("cy", 1828800);
                    }
                    if (verticalFrame)
                    {
                        XElement offset = transform.Element(a + "off")!;
                        offset.SetAttributeValue("x", 1371600);
                        offset.SetAttributeValue("y", 457200);
                        extents.SetAttributeValue("cx", 914400);
                        extents.SetAttributeValue("cy", 1828800);
                    }
                    properties.Element(a + "blipFill")!.SetAttributeValue("rotWithShape", rotateWithShape);
                });
            PdfContentValidator.ValidatePage(page, 0, default);
            return page;
        }

        static DocxNoteClippingTests.PhysicalPaintFrame ImagePaint(PdfPage page) =>
            DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Single(frame => frame.Block == "/" + page.Images.Single().ResourceName + " Do");
    }

    private static PdfPage RenderPictureWithSampling(Dictionary<string, byte[]> parts, XElement sampling,
        XElement? crop = null, bool shapeFill = false, long? xOffsetEmu = null, Action<XElement>? editProperties = null)
    {
        const string slidePart = "ppt/slides/slide1.xml";
        XNamespace p = OoxNamespaces.PresentationNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        using var xml = new MemoryStream(parts[slidePart]);
        XDocument slide = XDocument.Load(xml);
        XElement picture = slide.Descendants(p + "pic").Single();
        XElement fill = picture.Element(p + "blipFill")!;
        fill.Element(a + "srcRect")?.Remove();
        fill.Element(a + "stretch")?.Remove();
        fill.Element(a + "tile")?.Remove();
        fill.Add(crop, sampling);
        XElement properties = picture.Element(p + "spPr")!;
        if (shapeFill)
        {
            picture.Name = p + "sp";
            properties.Add(new XElement(a + "blipFill", fill.Elements()));
            fill.Remove();
        }
        if (xOffsetEmu is { } x)
            properties.Element(a + "xfrm")!.Element(a + "off")!.SetAttributeValue("x", x);
        editProperties?.Invoke(properties);
        parts[slidePart] = TestFixtures.Utf8(slide.ToString(SaveOptions.DisableFormatting));
        using var package = TestFixtures.CreateZipPackage(parts);
        return PptxTests.RenderSingleSlidePage(package);
    }

    public static void PptxPictureGeometryKeepsUnknownAndCustomFallbacks()
    {
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        foreach (string variant in new[] { "missing", "unknown", "custom", "outline", "shadow", "blur", "polygon-blur" })
        {
            var entries = new Dictionary<string, byte[]>();
            using (var archive = ZipFile.OpenRead(PictureGeometryCase("picture-geometry-controls")))
                foreach (var entry in archive.Entries)
                { using var bytes = new MemoryStream(); using var input = entry.Open(); input.CopyTo(bytes); entries[entry.FullName] = bytes.ToArray(); }
            var slide = XDocument.Parse(System.Text.Encoding.UTF8.GetString(entries["ppt/slides/slide1.xml"]));
            var props = slide.Descendants(p + "pic").Single().Element(p + "spPr")!;
            var preset = props.Element(a + "prstGeom")!;
            if (variant == "missing") preset.Remove();
            else if (variant == "custom") { preset.Remove(); props.Add(new XElement(a + "custGeom")); }
            else if (variant == "unknown") preset.SetAttributeValue("prst", "unimplementedPictureMask");
            else if (variant is "shadow" or "blur" or "polygon-blur")
            {
                preset.SetAttributeValue("prst", variant == "polygon-blur" ? "triangle" : "ellipse");
                props.Add(new XElement(a + "effectLst", new XElement(a + "outerShdw", new XAttribute("blurRad", variant is "blur" or "polygon-blur" ? 12700 : 0),
                    new XAttribute("dist", 12700), new XAttribute("dir", 5400000), new XElement(a + "srgbClr", new XAttribute("val", "000000")))));
            }
            else { preset.SetAttributeValue("prst", "ellipse"); props.Element(a + "ln")!.ReplaceWith(new XElement(a + "ln", new XAttribute("w", 12700), new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "000000"))))); }
            entries["ppt/slides/slide1.xml"] = TestFixtures.Utf8(slide.ToString());
            string path = TestFixtures.WriteTempPackage(".pptx", entries);
            try
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var pages = RenderGeometryPages(path, diagnostics, 1);
                var relevant = diagnostics.Where(d => d.SlideIndex == 1).ToArray();
                string expected = "PPTX_PICTURE_GEOMETRY_UNSUPPORTED";
                TestAssert.Equal(variant is "missing" or "outline" or "shadow" or "blur" or "polygon-blur" ? 0 : 1, relevant.Length);
                if (relevant.Length != 0) TestAssert.Equal(expected, relevant[0].Id);
                bool hasEllipse = NormalizeGeometryContent(pages[0].Content).Contains("360 288 m", StringComparison.Ordinal);
                TestAssert.Equal(variant is "outline" or "shadow" or "blur", hasEllipse);
                using var canceled = new CancellationTokenSource(); canceled.Cancel();
                using var stream = File.OpenRead(path); var package = OoxPackage.Open(stream, default); var document = new PptxReader().Read(package, default);
                TestAssert.Throws<OperationCanceledException>(() => new PptxRenderer(null).RenderPagesAsync(document, package, null, canceled.Token).ToBlockingEnumerable().ToArray());
            }
            finally { File.Delete(path); }
        }
    }

    public static void PptxPictureGeometryVectorEffectsRetainIndependentOfficeExtents()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var pages = RenderGeometryPages(PictureGeometryCase("picture-geometry-effects"), diagnostics);
        TestAssert.Equal(6, pages.Length);
        TestAssert.Equal(0, diagnostics.Count);
        // Independent PowerPoint outline centerline bounds: x=142..434, y=250..398,
        // 4pt stroke around the authored x=144..432, y=252..396 image frame.
        string outline = NormalizeGeometryContent(pages[0].Content);
        TestAssert.Contains("434 324 m", outline);
        TestAssert.Contains("368.634 398 288 398 c", outline);
        TestAssert.Contains("142 364.869 142 324 c", outline);
        TestAssert.Contains("207.366 250 288 250 c", outline);
        TestAssert.Contains("434 283.131 434 324 c h S", outline);
        TestAssert.True(outline.IndexOf("434 324 m", StringComparison.Ordinal) > outline.IndexOf("/Im1 Do", StringComparison.Ordinal),
            "The complete external outline paints after the image mask restores.");
        string rounded = NormalizeGeometryContent(pages[1].Content);
        TestAssert.True(Regex.Matches(rounded, @" c ").Count == 8 && rounded.Contains(" h S", StringComparison.Ordinal),
            "Adjusted rounded picture mask and outline both retain curved corners.");
        string shadow = NormalizeGeometryContent(pages[3].Content);
        TestAssert.Contains("437.091 318.909 m", shadow);
        TestAssert.Contains("149.091 279.144 213.562 246.909 293.091 246.909 c", shadow);
        TestAssert.True(shadow.IndexOf("437.091 318.909 m", StringComparison.Ordinal) < shadow.IndexOf("432 324 m", StringComparison.Ordinal),
            "The offset ellipse shadow paints behind the unchanged authored picture mask.");
        TestAssert.True(pages.All(page => NormalizeGeometryContent(page.Content).Contains("144 376 20 20 re f*", StringComparison.Ordinal)),
            "Following corner markers remain painted after outlines, transforms and shadows.");
        AssertBlurMask(pages[5]);
    }

    public static void PptxPictureGeometryOutlineSurvivesAWhollyClippedRaster()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        XNamespace p = OoxNamespaces.PresentationNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var parts = new Dictionary<string, byte[]>(StringComparer.Ordinal);
        using (var archive = ZipFile.OpenRead(PictureGeometryCase("picture-geometry-effects")))
        {
            foreach (var entry in archive.Entries)
            {
                using var input = entry.Open();
                using var bytes = new MemoryStream();
                input.CopyTo(bytes);
                parts.Add(entry.FullName, bytes.ToArray());
            }
        }
        byte[] sourceSlide = parts[slidePart];

        PdfPage cropped = Render(-1828800);
        PdfPage transparent = Render(-1828800, transparentImage: true);
        string expected = Outline(transparent);
        TestAssert.True(expected.Length > 0, "The transparent-image control retains the 4pt ellipse outline.");
        TestAssert.Equal(expected, Outline(cropped));
        TestAssert.Equal(0, cropped.Images.Count);
        TestAssert.Equal(1, transparent.Images.Count);
        TestAssert.Contains("144 376 20 20 re f*", NormalizeGeometryContent(cropped.Content));
        TestAssert.Equal("", Outline(Render(-1828800, noLine: true)));
        TestAssert.Equal("", Outline(Render(-5486400)));

        PdfPage Render(int x, bool transparentImage = false, bool noLine = false)
        {
            using var xml = new MemoryStream(sourceSlide);
            var slide = XDocument.Load(xml);
            var picture = slide.Descendants(p + "pic").Single();
            var properties = picture.Element(p + "spPr")!;
            var offset = properties.Element(a + "xfrm")!.Element(a + "off")!;
            offset.SetAttributeValue("x", x);
            offset.SetAttributeValue("y", 2286000);
            var fill = picture.Element(p + "blipFill")!;
            if (transparentImage)
                fill.Element(a + "blip")!.AddFirst(new XElement(a + "alphaModFix", new XAttribute("amt", 0)));
            else
                fill.Element(a + "stretch")!.Element(a + "fillRect")!.SetAttributeValue("r", 75000);
            if (noLine) properties.Element(a + "ln")!.ReplaceNodes(new XElement(a + "noFill"));
            parts[slidePart] = TestFixtures.Utf8(slide.ToString(SaveOptions.DisableFormatting));
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            var document = new PptxReader().Read(package, default);
            return new PptxRenderer(null).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().First();
        }

        static string Outline(PdfPage page) => Regex.Match(NormalizeGeometryContent(page.Content), @"(?:^| )4 w -?[0-9.]+ -?[0-9.]+ m .*? c h S").Value;
    }

    public static void PptxPictureGeometryBlurMasksKeepCornersTransparent()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var pages = RenderGeometryPages(PictureGeometryCase("picture-geometry-blur"), diagnostics);
        TestAssert.Equal(0, diagnostics.Count);
        TestAssert.Equal(4, pages.Length);
        var rounded = pages[0].Images[0].Image;
        byte[] roundedAlpha = AssertBlurMask(pages[0]);
        int topEdge = (rounded.Height - 144) / 2;
        int center = rounded.Width / 2;
        TestAssert.True(roundedAlpha[(topEdge - 1) * rounded.Width + center] is > 0 and < 128,
            "The shadow fades outside the picture edge.");
        TestAssert.True(roundedAlpha[topEdge * rounded.Width + center] is > 128 and < 255,
            "The inside fades toward the same edge.");
        for (int i = 1; i < 3; i++) AssertBlurMask(pages[i]);

        var triangle = pages[3].Images[0].Image;
        byte[] triangleAlpha = AssertBlurMask(pages[3]);
        TestAssert.Equal((byte)0, SampleShadowAlpha(triangle, triangleAlpha, .25d, .2d));
        TestAssert.Equal((byte)255, SampleShadowAlpha(triangle, triangleAlpha, .25d, .8d));
    }

    public static void PptxPictureGeometryCssKeywordsAndInvalidHexNeverThrow()
    {
        foreach (var pair in new[] { ("yellow", new RgbColor(255, 255, 0)), ("orange", new RgbColor(255, 165, 0)),
            ("purple", new RgbColor(128, 0, 128)), ("silver", new RgbColor(192, 192, 192)), ("maroon", new RgbColor(128, 0, 0)) })
        {
            TestAssert.True(RgbColor.TryParseCssColor(pair.Item1, out var color, out _), "A six-letter CSS keyword is not a malformed hex token.");
            TestAssert.Equal(pair.Item2, color);
        }
        foreach (string invalid in new[] { "yellow", "GG0000", "00xx00", "0000zz", "-10000" })
            TestAssert.True(!RgbColor.TryParse(invalid, out _), "Invalid hex reports false instead of aborting the enclosing picture.");
        foreach (string invalid in new[] { "#GG0000", "#xyz", "#abcg", "#112233g0", "#1 223344", "#12345", "nocolor" })
            TestAssert.True(!RgbColor.TryParseCssColor(invalid, out _, out _), "Malformed CSS paint retains the explicit unsupported-paint path.");
        TestAssert.True(RgbColor.TryParseCssColor("#fF0", out var shortColor, out _) && shortColor == new RgbColor(255, 255, 0), "Safe hex parsing preserves supported shorthand.");
        foreach (string value in new[] { "#F0a6", "#ff00AA66" })
        {
            TestAssert.True(RgbColor.TryParseCssColor(value, out RgbColor color, out double opacity), value);
            TestAssert.Equal(new RgbColor(255, 0, 170), color);
            TestAssert.Equal(.4d, opacity);
        }
        TestAssert.True(RgbColor.TryParseCssColor("#aBc0", out _, out double transparent) && transparent == 0d,
            "An explicit zero alpha hides the paint.");
        TestAssert.True(RgbColor.TryParseCssColor("#aabbccFF", out _, out double opaque) && opaque == 1d,
            "A full alpha preserves opaque paint.");
    }

    public static void PptxSvgRgbFunctionsParseSrgbChannelsAndOpacity()
    {
        foreach (var (value, expected) in new[]
        {
            ("rgb(235,20,10)", new RgbColor(235, 20, 10)),
            ("RGB(100%, 50%, 0%)", new RgbColor(255, 128, 0)),
            (" rgb(100% 17.5 4%) ", new RgbColor(255, 18, 10)),
            ("rgb( -1e2 , +3e2 , 127.5 )", new RgbColor(0, 255, 128)),
            ("rgb(-5%\t45%\r\n115%)", new RgbColor(0, 115, 255))
        })
        {
            TestAssert.True(RgbColor.TryParseCssColor(value, out RgbColor color, out double opacity), value);
            TestAssert.Equal(expected, color);
            TestAssert.Equal(1d, opacity);
        }

        foreach (var (value, expectedOpacity) in new[]
        {
            ("rgba(255,0,0,.5)", .5d),
            ("rgb(255 0 0/25%)", .25d),
            ("RGBA(100% 0 0% / 250%)", 1d),
            ("rgb(255,0,0,-10%)", 0d)
        })
        {
            TestAssert.True(RgbColor.TryParseCssColor(value, out RgbColor color, out double opacity), value);
            TestAssert.Equal(new RgbColor(255, 0, 0), color);
            TestAssert.Equal(expectedOpacity, opacity);
        }

        foreach (string invalid in new[] { "rgb()", "rgb(255 0)", "rgb(255,0,0,)", "rgb(255,0%,0)",
            "rgb(255,0 0)", "rgb(255,0,0) trailing", "rgb(10 % 0 0)", "rgb(1e999 0 0)", "rgb(NaN 0 0)",
            "rgb(255 0 0 /)", "rgba(255,0,0,1e999)", "rgb(255 0 0 / 50 %)", "rgba(255,0,0/.5)",
            "rgb(255 0 0 / .5 / .5)", "rgba(255,0,0,.5,1)" })
        {
            TestAssert.True(!RgbColor.TryParseCssColor(invalid, out _, out _), $"Malformed RGB color {invalid} must retain its fallback.");
        }
    }

    public static void PptxPictureGeometryPolygonBlurPreservesImageRowsAndConcaveMasks()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var pages = RenderGeometryPages(PictureGeometryCase("picture-geometry-polygon-blur"), diagnostics);
        TestAssert.Equal(0, diagnostics.Count);
        TestAssert.Equal(3, pages.Length);
        for (int i = 0; i < pages.Length; i++)
        {
            PdfPage page = pages[i];
            var shadow = page.Images[0].Image;
            byte[] alpha = InflateShadowAlpha(shadow);
            TestAssert.True(shadow.Width <= 2048 && shadow.Height <= 2048, "Polygon shadows retain existing raster bounds.");
            TestAssert.Contains("144 376 20 20 re f*", NormalizeGeometryContent(page.Content));
            if (i == 0)
            {
                TestAssert.True(SampleShadowAlpha(shadow, alpha, .5d, .5d) is > 0 and < 255,
                    "The center falls on the triangle's diagonal and keeps partial shadow paint.");
                TestAssert.Equal((byte)255, SampleShadowAlpha(shadow, alpha, .1d, .2d));
                TestAssert.Equal((byte)0, SampleShadowAlpha(shadow, alpha, .9d, .2d));
            }
            else TestAssert.Equal((byte)255, SampleShadowAlpha(shadow, alpha, .5d, .5d));
        }
    }

    private static byte[] AssertBlurMask(PdfPage page)
    {
        var shadow = page.Images[0].Image;
        TestAssert.True(shadow.Width <= 2048 && shadow.Height <= 2048, "Shape shadows retain existing raster bounds.");
        byte[] alpha = InflateShadowAlpha(shadow);
        TestAssert.Equal((byte)0, SampleShadowAlpha(shadow, alpha, .05d, .05d));
        TestAssert.Equal((byte)255, SampleShadowAlpha(shadow, alpha, .5d, .5d));
        TestAssert.Contains("144 376 20 20 re f*", NormalizeGeometryContent(page.Content));
        return alpha;
    }

    private static byte SampleShadowAlpha(PdfImageXObject image, byte[] alpha, double x, double y) =>
        alpha[(int)(image.Height * y) * image.Width + (int)(image.Width * x)];

    private static byte[] InflateShadowAlpha(PdfImageXObject image)
    {
        TestAssert.True(image.Alpha is not null, "An outer shadow retains its soft mask.");
        using var bytes = new MemoryStream(image.Alpha!);
        using var inflater = new ZLibStream(bytes, CompressionMode.Decompress);
        using var pixels = new MemoryStream(); inflater.CopyTo(pixels);
        byte[] alpha = pixels.ToArray();
        TestAssert.Equal(image.Width * image.Height, alpha.Length);
        return alpha;
    }

    private static PdfPage[] RenderGeometryPages(string path, List<OoxPdfDiagnostic> diagnostics, int count = int.MaxValue)
    {
        using var stream = File.OpenRead(path);
        using var package = OoxPackage.Open(stream, default);
        var document = new PptxReader().Read(package, default);
        return new PptxRenderer(null).RenderPagesAsync(document, package, diagnostics.Add, default).ToBlockingEnumerable().Take(count).ToArray();
    }

    private static string NormalizeGeometryContent(string content) => Regex.Replace(content, @"\s+", " ").Trim();
}
