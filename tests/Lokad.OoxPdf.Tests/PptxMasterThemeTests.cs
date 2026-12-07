using System.Numerics;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Tests.PptxInheritanceFixture;

namespace Lokad.OoxPdf.Tests;

internal static class PptxMasterThemeTests
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";

    public static void PptxMasterThemesPreserveOfficeFillOwnership()
    {
        using var gold = JsonDocument.Parse(File.ReadAllText(Case("pptx-master-themes-office.json")));
        foreach (var expected in gold.RootElement.GetProperty("Rows").EnumerateArray().Where(row => row.GetProperty("OfficeApp").GetString() == "PowerPoint"))
        {
            string path = Case(expected.GetProperty("File").GetString()!);
            var parts = ReadParts(path, TestAssert.NotNull(expected.GetProperty("InputSha256").GetString()));
            PdfPage[] authored = [];
            WithDeck(parts, (document, package) =>
            {
                var pages = new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().ToArray();
                authored = pages;
                TestAssert.Equal(2, pages.Length);
                // Exercise paint before scene metadata, so the preceding runtime
                // also fails this regression on the demonstrated wrong color.
                for (int index = 0; index < pages.Length; index++)
                {
                    var rgb = expected.GetProperty("Pages")[index].GetProperty("ThemeRectangles")[0].GetProperty("Fill");
                    string fill = rgb[2].GetDouble() == 1d ? "0 0 1 rg" : "1 0 0 rg";
                    TestAssert.Contains(fill, pages[index].Content);
                }
                var scene = new PptxSceneBuilder().Build(document, package, default);
                for (int index = 0; index < scene.Slides.Count; index++)
                {
                    bool blue = expected.GetProperty("Pages")[index].GetProperty("ThemeRectangles")[0].GetProperty("Fill")[2].GetDouble() == 1d;
                    TestAssert.Equal(blue ? new RgbColor(0, 0, 255) : new RgbColor(255, 0, 0), scene.Slides[index].SlideNodes.Last().Shape!.Fill.Color);
                }
            });
            foreach (var (token, matchesAuthored) in new[] { ("\t accent1 \r", true), ("accent9", false), ("\u00A0accent1\u00A0", false) })
            {
                var edited = new Dictionary<string, byte[]>(parts, StringComparer.Ordinal);
                Edit(edited, "ppt/slides/slide1.xml", xml =>
                    xml.Descendants(A + "schemeClr").Single().SetAttributeValue("val", token));
                WithDeck(edited, (document, package) =>
                {
                    PdfPage[] pages = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                        .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().ToArray();
                    if (matchesAuthored) TestAssert.Equal(authored[0].Content, pages[0].Content);
                    else TestAssert.DoesNotContain("1 0 0 rg", pages[0].Content);
                    TestAssert.Equal(authored[1].Content, pages[1].Content);
                });
            }
        }
    }

    public static void PptxMasterThemesCarryBackgroundAndTextOwnership()
    {
        var parts = Parts();
        for (int index = 1; index <= 2; index++)
        {
            Edit(parts, $"ppt/theme/theme{index}.xml", xml =>
            {
                XElement schemes = xml.Root!.Element(A + "themeElements")!;
                XElement fonts = schemes.Element(A + "fontScheme")!;
                fonts.Element(A + "minorFont")!.Element(A + "latin")!
                    .SetAttributeValue("typeface", index == 1 ? "Arial" : "Courier New");
                if (index == 2)
                {
                    var extensionFonts = new XElement(fonts);
                    extensionFonts.Element(A + "minorFont")!.Element(A + "latin")!.SetAttributeValue("typeface", "Arial");
                    schemes.Element(A + "clrScheme")!.Add(new XElement(A + "extLst",
                        new XElement(A + "ext", new XAttribute("uri", "{D45CD705-7F3E-492B-9294-714542419647}"),
                            new XElement(XName.Get("metadata", "urn:ooxpdf:theme-font-test"), extensionFonts))));
                }
            });
            Edit(parts, $"ppt/slideMasters/slideMaster{index}.xml", xml => xml.Root!.Element(P + "cSld")!.AddFirst(
                new XElement(P + "bg", new XElement(P + "bgPr", new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "accent1")))))));
            Edit(parts, $"ppt/slides/slide{index}.xml", xml => xml.Descendants(A + "latin").Single().SetAttributeValue("typeface", "+mn-lt"));
        }
        WithDeck(parts, (document, package) =>
        {
            var scene = new PptxSceneBuilder().Build(document, package, default);
            TestAssert.Equal(new RgbColor(255, 0, 0), scene.Slides[0].MasterBackground.Color);
            TestAssert.Equal(new RgbColor(0, 0, 255), scene.Slides[1].MasterBackground.Color);
            for (int index = 0; index < 2; index++)
                TestAssert.Equal(index == 0 ? "Arial" : "Courier New", PptxRenderer.InspectTextFrameModels(document, package, index).First().Paragraphs.Single().Runs.Single().Typeface);
            var pages = new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().ToArray();
            TestAssert.Contains("1 0 0 rg", pages[0].Content);
            TestAssert.Contains("0 0 1 rg", pages[1].Content);
        });
    }

    public static void PptxShapeUsesTheSelectedOpaqueSlideBackground()
    {
        const string inputHash = "E7673487BEC8F045D936249E144BC7D86EDF5EC76CB6F3DFA386331C6F7E44F4";
        const string inherited = "315EA8";
        const string uri = "https://example.invalid/background-shape";
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        var source = ReadParts(Case("pptx-ladder-08-composite-port-a.pptx"), inputHash);
        Edit(source, "ppt/presentation.xml", xml =>
        {
            XElement[] slides = xml.Root!.Element(P + "sldIdLst")!.Elements(P + "sldId").ToArray();
            slides.Where((_, index) => index != 2).Remove();
        });
        Edit(source, "ppt/slides/_rels/slide3.xml.rels", xml =>
        {
            XElement root = xml.Root!;
            root.Add(new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "backgroundShape"),
                new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri),
                new XAttribute("TargetMode", "External")));
        });
        var fonts = new PortableRenderingTests.PinnedResolver();

        PdfPage inheritedPaint = Render("1", inherited);
        PdfPage explicitSolid = Render(null, inherited, localColor: inherited);
        PdfPage transparentShape = Render(null, inherited);
        TestAssert.Equal(explicitSolid.Content, inheritedPaint.Content);
        TestAssert.Equal(inheritedPaint.Content, Render("1", inherited, localColor: "FF00FF").Content);
        TestAssert.True(inheritedPaint.Content != transparentShape.Content,
            "The inherited solid covers the underlying rectangle in the text box frame.");
        TestAssert.Equal(uri, inheritedPaint.Annotations.Single().Uri);
        TestAssert.Equal(explicitSolid.Annotations.Single(), inheritedPaint.Annotations.Single());
        TestAssert.Equal(transparentShape.Annotations.Single(), inheritedPaint.Annotations.Single());
        PortableRenderingTests.ReadPaintedSourceLabels(inheritedPaint,
            ["Overlaid Title", "Body text overlaid on a rectangle shape"]);

        TestAssert.Equal(Render(null, null, localColor: "FFFFFF").Content, Render("true", null).Content);
        TestAssert.Equal(transparentShape.Content, Render("0", inherited).Content);
        TestAssert.Equal(Render(null, inherited, alpha: 50000).Content, Render("1", inherited, alpha: 50000).Content);

        PdfPage Render(string? selector, string? masterColor, string? localColor = null, int? alpha = null)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            Edit(parts, "ppt/slideMasters/slideMaster1.xml", xml =>
            {
                XElement common = xml.Root!.Element(P + "cSld")!;
                common.Element(P + "bg")?.Remove();
                if (masterColor is not null)
                    common.AddFirst(new XElement(P + "bg", new XElement(P + "bgPr", SolidFill(masterColor, alpha))));
            });
            Edit(parts, "ppt/slides/slide3.xml", xml =>
            {
                XElement shape = xml.Descendants(P + "sp").Single(e =>
                    (string?)e.Element(P + "nvSpPr")?.Element(P + "cNvPr")?.Attribute("name") == "TextBox 2");
                shape.SetAttributeValue("useBgFill", selector);
                shape.Element(P + "nvSpPr")!.Element(P + "cNvPr")!
                    .AddFirst(new XElement(A + "hlinkClick", new XAttribute(r + "id", "backgroundShape")));
                XElement oldFill = shape.Element(P + "spPr")!.Element(A + "noFill")!;
                if (localColor is not null) oldFill.ReplaceWith(SolidFill(localColor));
                else oldFill.Remove();
            });

            PdfPage? output = null;
            WithDeck(parts, (document, package) => output = new PptxRenderer(fonts)
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single());
            PdfPage page = output ?? throw new InvalidOperationException("Expected the overlay slide to render.");
            PdfContentValidator.ValidatePage(page, 0, default);
            return page;
        }

        static XElement SolidFill(string rgb, int? alpha = null) =>
            new(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", rgb),
                alpha is int value ? new XElement(A + "alpha", new XAttribute("val", value)) : null));
    }

    public static void PptxBackgroundShapeSamplesOpaqueGradientInPhysicalSlideFrame()
    {
        const string inputHash = "97E1D189E87DB1CA22050F581413C7E0CA503CF00D74F35EF20D2D941CCE5B3E";
        var source = ReadParts(Case("pptx-ladder-12-gradient-diagnostic.pptx"), inputHash);
        var fonts = new PortableRenderingTests.PinnedResolver();
        var expectedClip = new PdfRectangle(216d, 324d, 144d, 72d);

        var unselected = Render(useBackground: false, transformed: false);
        TestAssert.Equal(1, ReadShadings(unselected).Length);
        TestAssert.Contains("1 0 1 rg", unselected.Content);
        foreach (bool transformed in new[] { false, true })
        {
            var page = Render(useBackground: true, transformed);
            var shades = ReadShadings(page);
            TestAssert.Equal(2, shades.Length);
            int underlay = page.Content.IndexOf("1 0 1 rg", StringComparison.Ordinal);
            TestAssert.True(shades[0].ContentOffset < underlay && underlay < shades[1].ContentOffset,
                "The background fill in the shape must cover the intervening opaque rectangle.");
            TestAssert.Equal(new PdfRectangle(0d, 0d, page.Width, page.Height), shades[0].Clip);
            TestAssert.Equal(expectedClip, shades[1].Clip);

            foreach (var shade in shades)
            {
                string resourceName = shade.Block[1..shade.Block.IndexOf(' ')];
                var axial = TestAssert.NotNull(page.Shadings.Single(entry => entry.ResourceName == resourceName).Shading as PdfAxialShading);
                TestAssert.True(axial.Stops.SequenceEqual([
                    new PdfShadingStop(0d, 0x2F, 0x80, 0xED), new PdfShadingStop(1d, 0x27, 0xAE, 0x60)]),
                    "Both paints preserve the authored slide colors and stop order.");
                var start = Vector2.Transform(new((float)axial.X0, (float)axial.Y0), shade.Transform);
                var end = Vector2.Transform(new((float)axial.X1, (float)axial.Y1), shade.Transform);
                TestAssert.True(Vector2.Distance(new((float)page.Width / 2f, (float)page.Height), start) < .001f,
                    "The first stop remains at the top center of the physical slide.");
                TestAssert.True(Vector2.Distance(new((float)page.Width / 2f, 0f), end) < .001f,
                    "The rotation or reflection changes the shape clip, while the slide gradient keeps its physical axis.");
            }
        }

        static DocxNoteClippingTests.PhysicalPaintFrame[] ReadShadings(PdfPage page) =>
            DocxNoteClippingTests.ReadPhysicalPaintFrames(page, includeShadings: true)
                .Where(frame => frame.Block.EndsWith(" sh", StringComparison.Ordinal)).ToArray();

        PdfPage Render(bool useBackground, bool transformed)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            Edit(parts, "ppt/slides/slide1.xml", slide =>
            {
                XElement common = slide.Root!.Element(P + "cSld")!;
                XElement shape = common.Descendants(P + "sp").Single();
                XElement properties = shape.Element(P + "spPr")!;
                XElement gradient = properties.Element(A + "gradFill")!;
                common.Element(P + "bg")?.Remove();
                common.AddFirst(new XElement(P + "bg", new XElement(P + "bgPr", new XElement(gradient))));
                gradient.ReplaceWith(new XElement(A + "noFill"));
                shape.SetAttributeValue("useBgFill", useBackground ? "1" : "0");
                properties.Element(A + "xfrm")!.ReplaceWith(transformed
                    ? Frame(252, 108, 72, 144, transformed: true)
                    : Frame(216, 144, 144, 72));

                var underlay = new XElement(shape);
                underlay.Attribute("useBgFill")!.Remove();
                underlay.Descendants(P + "cNvPr").Single().SetAttributeValue("id", 3);
                XElement underlayProperties = underlay.Element(P + "spPr")!;
                underlayProperties.Element(A + "xfrm")!.ReplaceWith(Frame(72, 72, 504, 288));
                underlayProperties.Element(A + "noFill")!.ReplaceWith(
                    new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "FF00FF"))));
                shape.AddBeforeSelf(underlay);
            });
            PdfPage? output = null;
            WithDeck(parts, (document, package) => output = new PptxRenderer(fonts)
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single());
            PdfPage page = output ?? throw new InvalidOperationException("Expected the gradient background slide to render.");
            PdfContentValidator.ValidatePage(page, 0, default);
            TestAssert.Contains("72 180 504 288 re f*", page.Content);
            return page;
        }

        static XElement Frame(int x, int y, int width, int height, bool transformed = false) =>
            new(A + "xfrm",
                transformed ? new XAttribute("rot", 5400000) : null,
                transformed ? new XAttribute("flipH", "1") : null,
                new XElement(A + "off", new XAttribute("x", x * 12700), new XAttribute("y", y * 12700)),
                new XElement(A + "ext", new XAttribute("cx", width * 12700), new XAttribute("cy", height * 12700)));
    }

    public static void PptxMasterThemesShareActualPartsAndKeepFallbacks()
    {
        foreach (bool sameMaster in new[] { true, false })
        {
            var parts = Parts();
            Edit(parts, sameMaster ? "ppt/slides/_rels/slide2.xml.rels" : "ppt/slideMasters/_rels/slideMaster2.xml.rels", xml =>
                xml.Root!.Elements().Single(e => ((string?)e.Attribute("Type"))?.EndsWith(sameMaster ? "/slideLayout" : "/theme", StringComparison.Ordinal) == true)
                    .SetAttributeValue("Target", sameMaster ? "../slideLayouts/slideLayout1.xml" : "../theme/theme1.xml"));
            WithDeck(parts, (document, package) =>
            {
                var scene = new PptxSceneBuilder().Build(document, package, default);
                TestAssert.True(ReferenceEquals(scene.Slides[0].Theme, scene.Slides[1].Theme), "One parsed model per actual theme part, including different masters sharing it.");
            });
        }
        foreach (bool noTheme in new[] { false, true })
        {
            var parts = Parts();
            Edit(parts, "ppt/slideMasters/_rels/slideMaster2.xml.rels", xml => xml.Root!.Elements().Where(IsTheme).Remove());
            if (noTheme) Edit(parts, "ppt/slideMasters/_rels/slideMaster1.xml.rels", xml => xml.Root!.Elements().Where(IsTheme).Remove());
            WithDeck(parts, (document, package) =>
            {
                var scene = new PptxSceneBuilder().Build(document, package, default);
                TestAssert.True(ReferenceEquals(scene.Slides[0].Theme, scene.Slides[1].Theme), "Missing master theme retains the presentation/first-master fallback.");
                TestAssert.Equal(noTheme, ReferenceEquals(PptxTheme.Empty, scene.Slides[1].Theme));
                using var cancelled = new CancellationTokenSource(); cancelled.Cancel();
                TestAssert.Throws<OperationCanceledException>(() => new PptxSceneBuilder().Build(document, package, cancelled.Token));
            });
        }
    }

    public static void PptxThemeSlotsKeepSupportedBaseColorForms()
    {
        (string Slot, string Color, RgbColor Expected)[] colors =
        [
            ("accent1", "<a:scrgbClr r=\"50000\" g=\"50000\" b=\"50000\"/>", new(188, 188, 188)),
            ("accent2", "<a:hslClr hue=\"7200000\" sat=\"100000\" lum=\"50000\"/>", new(0, 255, 0)),
            ("accent3", "<a:prstClr val=\"red\"/>", new(255, 0, 0)),
            ("accent4", "<a:srgbClr val=\"BCBCBC\"/>", new(188, 188, 188)),
            ("accent5", "<a:sysClr val=\"windowText\" lastClr=\"123456\"/>", new(18, 52, 86)),
            ("accent6", "<a:srgbClr val=\"0000FF\"><a:shade val=\"50000\"/></a:srgbClr>", new(0, 0, 188))
        ];
        var parts = Parts();
        Edit(parts, "ppt/theme/theme1.xml", xml =>
        {
            var scheme = xml.Descendants(A + "clrScheme").Single();
            foreach (var color in colors)
                scheme.Element(A + color.Slot)!.ReplaceNodes(ReadColor(color.Color));
            // Preserve the existing unresolved-reference fallback, including a
            // self-reference. Loading a theme is not a recursive scheme evaluator.
            scheme.Element(A + "hlink")!.ReplaceNodes(new XElement(A + "schemeClr", new XAttribute("val", "hlink")));
        });
        Edit(parts, "ppt/slides/slide1.xml", xml =>
        {
            var tree = xml.Descendants(P + "spTree").Single();
            tree.RemoveNodes();
            for (int owner = 0; owner < 2; owner++)
            for (int index = 0; index < colors.Length; index++)
            {
                var color = colors[index];
                tree.Add(new XElement(P + "sp",
                    new XElement(P + "nvSpPr", new XElement(P + "cNvPr",
                        new XAttribute("id", 2 + owner * colors.Length + index),
                        new XAttribute("name", (owner == 0 ? "Direct " : "Theme ") + color.Slot)),
                        new XElement(P + "cNvSpPr"), new XElement(P + "nvPr")),
                    new XElement(P + "spPr",
                        new XElement(A + "xfrm",
                            new XElement(A + "off", new XAttribute("x", (72 + index * 88) * 12700),
                                new XAttribute("y", (72 + owner * 88) * 12700)),
                            new XElement(A + "ext", new XAttribute("cx", 60 * 12700), new XAttribute("cy", 60 * 12700))),
                        new XElement(A + "prstGeom", new XAttribute("prst", "rect")),
                        new XElement(A + "solidFill", owner == 0 ? ReadColor(color.Color)
                            : new XElement(A + "schemeClr", new XAttribute("val", color.Slot))),
                        new XElement(A + "ln", new XElement(A + "noFill")))));
            }
        });
        WithDeck(parts, (document, package) =>
        {
            var pages = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().ToArray();
            // Two literal gray columns, each painted through both owners. A
            // direct-only control must not conceal the missing themed rectangle.
            TestAssert.Equal(4, pages[0].Content.AsSpan().Count("0.737 g"));
            TestAssert.Contains("0 0 1 rg", pages[1].Content);
            var scene = new PptxSceneBuilder().Build(document, package, default);
            TestAssert.True(!scene.Slides[0].Theme.Colors.ContainsKey("hlink"), "Unresolved theme references stay unresolved.");
            for (int index = 0; index < colors.Length; index++)
            {
                var color = colors[index];
                TestAssert.Equal(color.Expected, scene.Slides[0].Theme.Colors[color.Slot]);
                foreach (int offset in new[] { 0, colors.Length })
                {
                    var fill = scene.Slides[0].SlideNodes[index + offset].Shape!.Fill;
                    TestAssert.True(fill.HasFill, "Every supported direct/theme source color retains a painted fill.");
                    TestAssert.Equal(color.Expected, fill.Color);
                }
            }
        });

        XElement ReadColor(string source) => XElement.Parse($"<a:color xmlns:a=\"{A}\">{source}</a:color>").Elements().Single();
    }

    private static bool IsTheme(XElement element) => ((string?)element.Attribute("Type"))?.EndsWith("/theme", StringComparison.Ordinal) == true;
    private static Dictionary<string, byte[]> Parts() => ReadParts(Case("pptx-master-themes-distinct.pptx"));
    private static string Case(string name) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", name));
}
