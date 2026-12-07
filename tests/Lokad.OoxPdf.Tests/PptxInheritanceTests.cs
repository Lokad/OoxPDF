using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;
using static Lokad.OoxPdf.Tests.PptxInheritanceFixture;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxInheritanceTests
{
    private static readonly XNamespace P = "http://schemas.openxmlformats.org/presentationml/2006/main";
    private static readonly XNamespace A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    private static readonly XNamespace R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    private static readonly (string Part, string Color, string Paint)[] BackgroundLayers =
    [
        ("ppt/slideMasters/slideMaster1.xml", "FF0000", "1 0 0 rg"),
        ("ppt/slideLayouts/slideLayout1.xml", "00FF00", "0 1 0 rg"),
        ("ppt/slides/slide1.xml", "0000FF", "0 0 1 rg")
    ];

    public static void PptxInheritanceOfficeBackgroundOverridesMaster()
    {
        WithDeck(Parts("background-inheritance"), (document, package) =>
        {
            var pages = Render(document, package);
            TestAssert.Equal(2, pages.Length);
            foreach (var page in pages) CheckBackground(page, "0 0 1 rg");
            TestAssert.True(pages[0].ExtGStates.Any(state => state.FillAlpha == 0.5d),
                "Keep authored transparency; the overridden red master must not be underneath it.");
        });
    }

    public static void PptxInheritanceBackgroundFallbacksPaintOneFill()
    {
        foreach (int owner in new[] { -1, 0, 1, 2 })
        foreach (bool transparent in new[] { false, true })
        {
            var parts = Parts("background-inheritance");
            for (int index = 0; index < BackgroundLayers.Length; index++)
            {
                SetBackground(parts, BackgroundLayers[index].Part, index <= owner ? SolidBackground(index, transparent) : null);
            }
            WithDeck(parts, (document, package) => CheckBackground(Render(document, package)[0],
                owner < 0 ? "1 g" : BackgroundLayers[owner].Paint));
        }

        foreach (int owner in new[] { 1, 2 })
        {
            var parts = Parts("background-inheritance");
            for (int index = 0; index < BackgroundLayers.Length; index++)
            {
                XElement? background = index < owner ? SolidBackground(index) : null;
                if (index == owner)
                    background = new XElement(P + "bgPr", new XElement(A + "noFill"));
                SetBackground(parts, BackgroundLayers[index].Part, background);
            }
            WithDeck(parts, (document, package) => CheckBackground(Render(document, package)[0], "1 g"));
        }
    }

    public static void PptxEmbeddedPictureBackgroundUsesItsOwningPartAndPaintsBehindContent()
    {
        foreach (int owner in new[] { 0, 1, 2 })
        {
            var parts = Parts("background-inheritance");
            var (ownerPart, _, _) = BackgroundLayers[owner];
            AddBackgroundPictureAsset(parts);
            int partSeparator = ownerPart.LastIndexOf('/');
            string rels = ownerPart[..partSeparator] + "/_rels" + ownerPart[partSeparator..] + ".rels";
            Edit(parts, rels, xml => xml.Root!.Add(new XElement(xml.Root.Name.Namespace + "Relationship",
                new XAttribute("Id", "backgroundImage"), new XAttribute("Type", R.NamespaceName + "/image"),
                new XAttribute("Target", "../media/background-regression.png"))));

            foreach (var layer in BackgroundLayers) SetBackground(parts, layer.Part, null);
            if (owner > 0) SetBackground(parts, BackgroundLayers[0].Part, SolidBackground(0));
            SetBackground(parts, ownerPart, new XElement(P + "bgPr", new XElement(A + "blipFill",
                new XElement(A + "blip", new XAttribute(R + "embed", "backgroundImage"),
                    new XElement(A + "alphaModFix", new XAttribute("amt", "50000"))),
                new XElement(A + "srcRect"), new XElement(A + "stretch", new XElement(A + "fillRect")))));

            WithDeck(parts, (document, package) =>
            {
                PdfPage page = Render(document, package)[0];
                var background = page.Images.Single();
                TestAssert.Equal(2, background.Image.Width);
                TestAssert.Equal(1, background.Image.Height);
                string matrix = $"{PdfDocumentWriter.FormatNumber(page.Width)} 0 0 {PdfDocumentWriter.FormatNumber(page.Height)} 0 0 cm";
                string paint = "/" + background.ResourceName + " Do";
                int imagePaint = page.Content.IndexOf(paint, StringComparison.Ordinal);
                TestAssert.True(page.Content.Contains(matrix, StringComparison.Ordinal) && imagePaint >= 0,
                    "Paint the referenced image on the full slide.");
                TestAssert.True(page.ExtGStates.Any(state => state.FillAlpha == 0.5d), "Retain the image opacity.");
                string backgroundPaint = page.Content[..imagePaint];
                TestAssert.True(!backgroundPaint.Contains("1 0 0 rg", StringComparison.Ordinal), "The selected picture replaces the master fill.");
            });

            if (owner < 2)
            {
                SetBackground(parts, BackgroundLayers[2].Part, SolidBackground(2));
                WithDeck(parts, (document, package) =>
                {
                    var page = Render(document, package)[0];
                    CheckBackground(page, BackgroundLayers[2].Paint);
                    TestAssert.Equal(0, page.Images.Count);
                });
            }
            else
            {
                Edit(parts, ownerPart, xml => xml.Descendants(A + "stretch").Single().ReplaceWith(new XElement(A + "tile")));
                WithDeck(parts, (document, package) =>
                {
                    var diagnostics = new List<OoxPdfDiagnostic>();
                    var page = Render(document, package, diagnostics)[0];
                    CheckBackground(page, BackgroundLayers[0].Paint);
                    TestAssert.Equal(0, page.Images.Count);
                    TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Id == "PPTX_UNSUPPORTED_IMAGE_TILE" &&
                        diagnostic.PartName == "/" + ownerPart), "Report the unsupported tile on its owning part.");
                });
            }
        }
    }

    public static void PptxInheritanceResolvesThemePictureBackgroundFromThemeRelationship()
    {
        const string theme = "ppt/theme/theme1.xml";
        const string themeRelationships = "ppt/theme/_rels/theme1.xml.rels";
        const string image = "../media/background-regression.png";
        const string imageId = "backgroundImage";
        XNamespace opc = "http://schemas.openxmlformats.org/package/2006/relationships";
        var template = Parts("background-inheritance");
        AddBackgroundPictureAsset(template);

        foreach (var (owner, _, _) in BackgroundLayers)
        {
            var direct = new Dictionary<string, byte[]>(template);
            var themed = new Dictionary<string, byte[]>(template);
            foreach (var layer in BackgroundLayers)
            {
                SetBackground(direct, layer.Part, null);
                SetBackground(themed, layer.Part, null);
            }

            SetBackground(direct, owner, new XElement(P + "bgPr", PictureFill(DarkColor("srgbClr", "204060"))));
            int separator = owner.LastIndexOf('/');
            string ownerRelationships = owner[..separator] + "/_rels" + owner[separator..] + ".rels";
            Edit(direct, ownerRelationships, xml => xml.Root!.Add(ImageRelationship()));

            int index = 0;
            Edit(themed, theme, xml =>
            {
                XElement styles = xml.Descendants(A + "bgFillStyleLst").Single();
                index = 1001 + styles.Elements().Count();
                styles.Add(PictureFill(DarkColor("schemeClr", "phClr")));
            });
            SetBackground(themed, owner, new XElement(P + "bgRef", new XAttribute("idx", index), DarkColor("srgbClr", "204060")));
            var expected = RenderBackground(direct);
            var unbound = RenderBackground(themed);
            Edit(themed, ownerRelationships, xml => xml.Root!.Add(ImageRelationship()));
            var wrongOwner = RenderBackground(themed);
            foreach (var result in new[] { unbound, wrongOwner })
            {
                TestAssert.Equal(0, result.Page.Images.Count);
                TestAssert.Equal("IMAGE_MISSING_RELATIONSHIP", result.Diagnostics.Single().Id);
            }
            TestAssert.Equal(unbound.Page.Content, wrongOwner.Page.Content);

            themed[themeRelationships] = Encoding.UTF8.GetBytes(new XElement(opc + "Relationships", ImageRelationship()).ToString());
            var actual = RenderBackground(themed);
            TestAssert.Equal(0, actual.Diagnostics.Count);
            TestAssert.Equal(expected.Page.Content, actual.Page.Content);
            TestAssert.True(expected.Page.Images.Single().Image.HasIdenticalContent(actual.Page.Images.Single().Image),
                "The theme relationship resolves the same image and applies the reference's duotone color.");
            TestAssert.True(actual.Page.ExtGStates.Any(state => state.FillAlpha == 0.5d), "Theme references preserve picture opacity.");
        }

        static XElement DarkColor(string name, string color) => new(A + name, new XAttribute("val", color));

        static XElement PictureFill(XElement dark) => new(A + "blipFill",
            new XElement(A + "blip", new XAttribute(R + "embed", imageId),
                new XElement(A + "duotone", dark, DarkColor("srgbClr", "E0F0FA")),
                new XElement(A + "alphaModFix", new XAttribute("amt", "50000"))),
            new XElement(A + "srcRect"), new XElement(A + "stretch", new XElement(A + "fillRect")));

        XElement ImageRelationship() => new(opc + "Relationship", new XAttribute("Id", imageId),
            new XAttribute("Type", R.NamespaceName + "/image"), new XAttribute("Target", image));

        static (PdfPage Page, List<OoxPdfDiagnostic> Diagnostics) RenderBackground(Dictionary<string, byte[]> parts)
        {
            PdfPage page = default;
            var diagnostics = new List<OoxPdfDiagnostic>();
            WithDeck(parts, (document, package) => page = Render(document, package, diagnostics)[0]);
            return (page, diagnostics);
        }
    }

    private static void AddBackgroundPictureAsset(Dictionary<string, byte[]> parts)
    {
        parts["ppt/media/background-regression.png"] = TestFixtures.CreateRgbPng(2, 1, [255, 0, 0, 0, 0, 255]);
        Edit(parts, "[Content_Types].xml", xml =>
        {
            var name = xml.Root!.Name.Namespace + "Default";
            if (!xml.Root.Elements(name).Any(element => (string?)element.Attribute("Extension") == "png"))
                xml.Root.Add(new XElement(name, new XAttribute("Extension", "png"), new XAttribute("ContentType", "image/png")));
        });
    }

    public static void PptxExplicitMasterColorMapRestoresVisibleSlideTitle()
    {
        const string title = "Dashboard: Monthly KPIs";
        const string slidePart = "ppt/slides/slide1.xml";
        var template = ReadParts(TestFixtures.PublicCasePath("pptx-ladder-11-dashboard-table-chart-port.pptx"),
            "F05546B846FD3430C7588F21C961D903BC5863F32BFD6B96473E08656A320C6F");
        var masterMap = new XElement(A + "overrideClrMapping");
        Edit(template, "ppt/slideMasters/slideMaster1.xml", xml =>
        {
            XElement source = xml.Root!.Element(P + "clrMap")!;
            source.SetAttributeValue("accent6", "accent5");
            masterMap.ReplaceAttributes(source.Attributes());
        });
        Edit(template, "ppt/theme/theme1.xml", xml =>
            xml.Descendants(A + "clrScheme").Single().Element(A + "accent5")!.ReplaceNodes(
                new XElement(A + "srgbClr", new XAttribute("val", "0000FF"))));
        Edit(template, "ppt/slideLayouts/slideLayout7.xml", xml =>
        {
            var layoutMap = new XElement(masterMap);
            layoutMap.SetAttributeValue("accent6", "lt1");
            xml.Root!.Element(P + "clrMapOvr")!.ReplaceNodes(layoutMap);
        });
        Edit(template, slidePart, xml =>
        {
            XElement run = xml.Descendants(A + "r").Single(candidate => (string?)candidate.Element(A + "t") == title);
            run.AddFirst(new XElement(A + "rPr",
                new XElement(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "accent6")))));
        });

        var masterSelection = new XElement(A + "masterClrMapping");
        PdfPage selected = RenderChoice(masterSelection);
        PdfPage explicitCopy = RenderChoice(masterMap);
        TestAssert.Equal(explicitCopy.Content, selected.Content);
        AssertTitlePaint(selected, "0 0 1 rg");
        TestAssert.Equal(title.Count(character => !char.IsWhiteSpace(character)),
            PortableRenderingTests.ReadPaintedSourceLabel(selected, title).Count);

        PdfPage inherited = RenderChoice();
        AssertTitlePaint(inherited, "1 g");
        TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(selected, "Revenue").SequenceEqual(
            PortableRenderingTests.ReadPaintedSourceLabel(inherited, "Revenue")),
            "The other table text keeps its exact glyph ink and origins.");

        var explicitOverride = new XElement(masterMap);
        explicitOverride.SetAttributeValue("accent6", "dk1");
        PdfPage overridden = RenderChoice(explicitOverride);
        AssertTitlePaint(overridden, "0 g");
        TestAssert.Equal(overridden.Content, RenderChoice(masterSelection, explicitOverride).Content);

        PdfPage RenderChoice(params XElement[] choices)
        {
            var parts = new Dictionary<string, byte[]>(template, StringComparer.Ordinal);
            Edit(parts, slidePart, xml =>
            {
                XElement mapping = xml.Root!.Element(P + "clrMapOvr")!;
                if (choices.Length == 0) mapping.Remove();
                else mapping.ReplaceNodes(choices);
            });
            PdfPage? page = null;
            WithDeck(parts, (document, package) => page = Render(document, package).Single());
            return page ?? throw new InvalidOperationException("The master color control produced no page.");
        }

        static void AssertTitlePaint(PdfPage page, string command)
        {
            var firstText = DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .First(frame => frame.Block.StartsWith("BT", StringComparison.Ordinal));
            TestAssert.True(firstText.Block.Split('\n').Any(line => line.TrimEnd('\r') == command),
                "The title must paint with the color map selected by its slide.");
        }
    }

    public static void PptxInheritanceResolvesSolidBackgroundStyleReferences()
    {
        (int Owner, string Index, bool Overridden, string Paint, string? Warning, double? Alpha)[] cases =
        [
            (0, "1001", false, "1 0 1 rg", null, null),
            (1, "1", false, "0 1 1 rg", null, null),
            (2, "1002", false, "1 0 1 rg", null, .5d),
            (2, "4", false, "1 0 1 rg", null, .25d),
            (2, "5", false, "1 0 1 rg", null, .75d),
            (2, "2", false, "0 g", null, null),
            (2, "0", false, "1 g", null, null),
            (2, "1000", false, "1 g", null, null),
            (2, "3", false, "1 g", null, null),
            (1, "1004", false, "1 g", null, null),
            (0, "invalid", false, "1 g", BackgroundLayers[0].Part, null),
            (1, "1003", false, "1 0 0 rg", BackgroundLayers[1].Part, null),
            (2, "1005", false, "0 1 0 rg", BackgroundLayers[2].Part, null),
            (1, "1003", true, "0 0 1 rg", null, null)
        ];
        var template = Parts("background-inheritance");
        Edit(template, "ppt/theme/theme1.xml", xml =>
        {
            var scheme = xml.Descendants(A + "clrScheme").Single();
            scheme.Element(A + "accent1")!.ReplaceNodes(new XElement(A + "srgbClr", new XAttribute("val", "FF00FF")));
            scheme.Element(A + "accent2")!.ReplaceNodes(new XElement(A + "srgbClr", new XAttribute("val", "00FFFF")));
            var format = xml.Descendants(A + "fmtScheme").Single();
            format.Element(A + "fillStyleLst")!.ReplaceNodes(PlaceholderFill(),
                new XElement(A + "solidFill", new XElement(A + "srgbClr", new XAttribute("val", "000000"))),
                new XElement(A + "noFill"), PlaceholderFill("alphaMod"), PlaceholderFill("alphaOff", 25_000));
            var backgrounds = format.Element(A + "bgFillStyleLst")!;
            var gradient = new XElement(backgrounds.Element(A + "gradFill")!);
            gradient.Element(A + "gsLst")!.Elements(A + "gs").First().Element(A + "schemeClr")!.Add(Opacity());
            backgrounds.ReplaceNodes(PlaceholderFill(), PlaceholderFill("alpha"), gradient,
                new XElement(A + "noFill"));
        });
        foreach (var (owner, styleIndex, overridden, paint, warning, alpha) in cases)
        {
            var parts = new Dictionary<string, byte[]>(template);
            for (int index = 0; index < BackgroundLayers.Length; index++)
            {
                XElement? background = index < owner || (overridden && index == 2) ? SolidBackground(index) : null;
                if (index == owner)
                {
                    var color = new XElement(A + "schemeClr", new XAttribute("val", "accent1"));
                    if (alpha.HasValue) color.Add(Opacity());
                    background = new XElement(P + "bgRef", new XAttribute("idx", styleIndex), color);
                }
                SetBackground(parts, BackgroundLayers[index].Part, background);
            }
            if (styleIndex == "1")
            {
                var masterMap = XDocument.Parse(Encoding.UTF8.GetString(parts[BackgroundLayers[0].Part])).Root!
                    .Element(P + "clrMap")!;
                for (int index = 1; index <= 2; index++)
                {
                    var map = new XElement(A + "overrideClrMapping", masterMap.Attributes());
                    map.SetAttributeValue("accent1", index == 1 ? "accent2" : "accent3");
                    Edit(parts, BackgroundLayers[index].Part, xml =>
                    {
                        xml.Root!.Elements(P + "clrMapOvr").Remove();
                        xml.Root.Element(P + "cSld")!.AddAfterSelf(new XElement(P + "clrMapOvr", map));
                    });
                }
            }
            WithDeck(parts, (document, package) =>
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = Render(document, package, diagnostics)[0];
                CheckBackground(page, paint);
                TestAssert.Equal(0, page.Shadings.Count);
                var diagnostic = diagnostics.SingleOrDefault(item => item.SlideIndex == 1);
                TestAssert.Equal(warning is null ? null : "/" + warning, diagnostic?.PartName);
                TestAssert.Equal(warning is null ? null : "PPTX_UNSUPPORTED_BACKGROUND_STYLE", diagnostic?.Id);
                if (alpha is { } expected)
                    TestAssert.True(page.ExtGStates.Any(state => state.FillAlpha == expected), "The style transform applies to the reference opacity.");
            });
        }

        static XElement PlaceholderFill(string? transform = null, int value = 50_000) =>
            new(A + "solidFill", new XElement(A + "schemeClr", new XAttribute("val", "phClr"),
                transform is null ? null : Opacity(transform, value)));
        static XElement Opacity(string transform = "alpha", int value = 50_000) =>
            new(A + transform, new XAttribute("val", value));
    }

    public static void PptxInheritanceLinearBackgroundsPaintOneShading()
    {
        var template = Parts("background-inheritance");
        foreach (var (owner, fallback, overridden) in new[]
        {
            (0, "", false), (1, "", false), (2, "", false),
            (0, "mixed-alpha", false), (2, "mixed-alpha", false), (2, "title", false),
            (0, "invalid-color", false), (1, "invalid-color", false), (2, "invalid-color", false),
            (1, "invalid-color", true)
        })
        foreach (bool referenced in fallback.Length == 0 ? new[] { false, true } : new[] { false })
        {
            var parts = new Dictionary<string, byte[]>(template);
            for (int index = 0; index < BackgroundLayers.Length; index++)
            {
                XElement? background = index < owner || (overridden && index == 2) ? SolidBackground(index) : null;
                if (index == owner)
                {
                    var gradient = new XElement(A + "gradFill",
                        new XElement(A + "gsLst", Stop(0, "FF0000", 50000),
                            Stop(100000, fallback == "invalid-color" ? "NOTRGB" : "0000FF",
                                fallback == "mixed-alpha" ? 100000 : 50000)),
                        new XElement(A + "lin", new XAttribute("ang", 5400000)));
                    if (referenced)
                    {
                        XElement firstStop = gradient.Element(A + "gsLst")!.Elements(A + "gs").First();
                        XElement referenceColor = firstStop.Elements().Single();
                        referenceColor.ReplaceWith(new XElement(A + "schemeClr", new XAttribute("val", "phClr")));
                        Edit(parts, "ppt/theme/theme1.xml", xml =>
                            xml.Descendants(A + "bgFillStyleLst").Single().Elements(A + "gradFill").Single().ReplaceWith(gradient));
                        background = new XElement(P + "bgRef", new XAttribute("idx", "1003"), referenceColor);
                    }
                    else
                    {
                        background = new XElement(P + "bgPr", gradient);
                        if (fallback == "title") background.SetAttributeValue("shadeToTitle", "1");
                    }
                }
                SetBackground(parts, BackgroundLayers[index].Part, background);
            }

            WithDeck(parts, (document, package) =>
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = Render(document, package, diagnostics)[0];
                TestAssert.True(!diagnostics.Any(d => d.SlideIndex == 1 && d.Id == "PPTX_UNSUPPORTED_BACKGROUND_STYLE"),
                    "A supported theme gradient paints without a background style warning.");
                var gradientWarning = diagnostics.SingleOrDefault(d => d.SlideIndex == 1 && d.Id == "PPTX_UNSUPPORTED_GRADIENT_FILL");
                string? expectedOwner = fallback.Length != 0 && !overridden ? "/" + BackgroundLayers[owner].Part : null;
                TestAssert.Equal(expectedOwner, gradientWarning?.PartName);
                if (fallback.Length != 0)
                {
                    TestAssert.Equal(0, page.Shadings.Count);
                    int paintedOwner = overridden ? 2 : owner - 1;
                    CheckBackground(page, paintedOwner < 0 ? "1 g" : BackgroundLayers[paintedOwner].Paint);
                    return;
                }

                PdfShadingResource resource = page.Shadings.Single();
                var fill = (PdfAxialShading)resource.Shading;
                TestAssert.True(Math.Abs(fill.X0 - page.Width / 2d) < 1e-8 &&
                    Math.Abs(fill.X1 - page.Width / 2d) < 1e-8 &&
                    Math.Abs(fill.Y0 - page.Height) < 1e-8 && Math.Abs(fill.Y1) < 1e-8,
                    "The background gradient uses the full slide frame.");
                TestAssert.Equal(new PdfShadingStop(0d, 255, 0, 0), fill.Stops.First());
                TestAssert.Equal(new PdfShadingStop(1d, 0, 0, 255), fill.Stops.Last());
                TestAssert.Contains("/" + resource.ResourceName + " sh", page.Content);
                TestAssert.DoesNotContain(FullSlideFill(page), page.Content);
                TestAssert.True(page.ExtGStates.Any(state => state.FillAlpha == .5d), "The selected background retains its uniform alpha.");
            });
        }

        static XElement Stop(int offset, string rgb, int alpha) =>
            new(A + "gs", new XAttribute("pos", offset),
                new XElement(A + "srgbClr", new XAttribute("val", rgb), new XElement(A + "alpha", new XAttribute("val", alpha))));
    }

    public static void PptxInheritanceOfficeLayoutAndSlideMasterPermissions()
    {
        using var gold = JsonDocument.Parse(File.ReadAllText(Case("pptx-inheritance-office.json")));
        foreach (var row in gold.RootElement.GetProperty("Rows").EnumerateArray().Where(row => row.GetProperty("Id").GetString() != "background-inheritance"))
        {
            WithDeck(Parts(row.GetProperty("Id").GetString()!), (document, package) =>
            {
                var pages = Render(document, package);
                var scene = new PptxSceneBuilder().Build(document, package, default);
                for (int index = 0; index < pages.Length; index++)
                {
                    int expected = row.GetProperty("MasterRectangles")[index].GetInt32();
                    TestAssert.Equal(expected, Regex.Matches(pages[index].Content, @"(?m)^1 0 0 rg\r?$").Count);
                    TestAssert.Equal(expected == 1, scene.Slides[index].ShowMasterShapes);
                }
            });
        }
        // Missing layouts retain the slide's ordinary default permission.
        var missing = Parts("layout-master-suppression");
        Edit(missing, "ppt/slides/_rels/slide1.xml.rels", xml =>
            xml.Root!.Elements().Where(e => ((string?)e.Attribute("Type"))?.EndsWith("/slideLayout", StringComparison.Ordinal) == true).Remove());
        WithDeck(missing, (document, package) =>
            TestAssert.True(new PptxSceneBuilder().Build(document, package, default).Slides[0].ShowMasterShapes, "Absent layout does not suppress artwork."));
    }

    public static void PptxInheritanceLayoutPermissionReachesGroupsLinksAndDiagnostics()
    {
        foreach (bool shown in new[] { false, true })
        {
            var parts = Parts("layout-master-suppression");
            Edit(parts, "ppt/slides/slide1.xml", xml => xml.Root!.SetAttributeValue("showMasterSp", "1"));
            Edit(parts, "ppt/slideLayouts/slideLayout1.xml", xml => xml.Root!.SetAttributeValue("showMasterSp", shown ? "1" : "0"));
            Edit(parts, "ppt/slideMasters/slideMaster1.xml", xml =>
            {
                var root = xml.Root!;
                root.SetAttributeValue(XNamespace.Xmlns + "review", "urn:public-inheritance-review");
                root.SetAttributeValue(XName.Get("MustUnderstand", "http://schemas.openxmlformats.org/markup-compatibility/2006"), "review");
                var tree = root.Element(P + "cSld")!.Element(P + "spTree")!;
                var shape = tree.Elements(P + "sp").Single();
                shape.Element(P + "nvSpPr")!.Element(P + "cNvPr")!.Add(new XElement(A + "hlinkClick", new XAttribute(R + "id", "reviewLink")));
                shape.ReplaceWith(new XElement(P + "grpSp", new XElement(P + "nvGrpSpPr", new XElement(P + "cNvPr", new XAttribute("id", "40"), new XAttribute("name", "Master group")), new XElement(P + "cNvGrpSpPr"), new XElement(P + "nvPr")), new XElement(P + "grpSpPr"), new XElement(shape)));
            });
            Edit(parts, "ppt/slideMasters/_rels/slideMaster1.xml.rels", xml => xml.Root!.Add(
                new XElement(xml.Root.Name.Namespace + "Relationship", new XAttribute("Id", "reviewLink"), new XAttribute("Type", R.NamespaceName + "/hyperlink"), new XAttribute("Target", "https://example.test/master"), new XAttribute("TargetMode", "External"))));
            WithDeck(parts, (document, package) =>
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                var page = Render(document, package, diagnostics)[0];
                TestAssert.Equal(shown ? 1 : 0, page.Annotations.Count);
                TestAssert.Equal(shown, page.Content.Contains("1 0 0 rg", StringComparison.Ordinal));
                TestAssert.True(diagnostics.Any(d => d.Id == "OOXML_MUST_UNDERSTAND" && d.PartName == "/ppt/slideMasters/slideMaster1.xml"),
                    "Master part compatibility checks survive artwork suppression.");
            });
            Edit(parts, "ppt/slideMasters/slideMaster1.xml", xml => xml.Descendants(A + "prstGeom").Single().SetAttributeValue("prst", "wedgeRoundRectCallout"));
            WithDeck(parts, (document, package) =>
            {
                var diagnostics = new List<OoxPdfDiagnostic>();
                Render(document, package, diagnostics);
                TestAssert.Equal(shown, diagnostics.Any(d => d.Id == "PPTX_UNSUPPORTED_CALLOUT" && d.SlideIndex == 1));
            });
        }
    }

    private static void CheckBackground(PdfPage page, string expected)
    {
        TestAssert.Equal(expected, Regex.Match(page.Content, @"(?m)^(?:[\d.]+ [\d.]+ [\d.]+ rg|[\d.]+ g)\r?$").Value.TrimEnd('\r'));
        string rectangle = FullSlideFill(page);
        TestAssert.Equal(1, page.Content.Split('\n').Count(line => line.TrimEnd('\r') == rectangle));
    }

    private static string FullSlideFill(PdfPage page) =>
        "0 0 " + PdfDocumentWriter.FormatNumber(page.Width) + " " + PdfDocumentWriter.FormatNumber(page.Height) + " re f*";

    private static XElement SolidBackground(int owner, bool transparent = false)
    {
        var color = new XElement(A + "srgbClr", new XAttribute("val", BackgroundLayers[owner].Color));
        if (transparent) color.Add(new XElement(A + "alpha", new XAttribute("val", "50000")));
        return new XElement(P + "bgPr", new XElement(A + "solidFill", color));
    }

    private static void SetBackground(Dictionary<string, byte[]> parts, string part, XElement? background) =>
        Edit(parts, part, xml =>
        {
            var story = xml.Root!.Element(P + "cSld")!;
            story.Elements(P + "bg").Remove();
            if (background is not null) story.AddFirst(new XElement(P + "bg", background));
        });
    private static PdfPage[] Render(PptxDocument document, OoxPackage package, List<OoxPdfDiagnostic>? diagnostics = null) =>
        new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, package, diagnostics is null ? null : diagnostics.Add, default).ToBlockingEnumerable().ToArray();
    private static Dictionary<string, byte[]> Parts(string id)
    {
        using var gold = JsonDocument.Parse(File.ReadAllText(Case("pptx-inheritance-office.json")));
        var row = gold.RootElement.GetProperty("Rows").EnumerateArray().Single(row => row.GetProperty("Id").GetString() == id);
        string path = Case(row.GetProperty("File").GetString()!);
        return ReadParts(path, TestAssert.NotNull(row.GetProperty("InputSha256").GetString()));
    }
    private static string Case(string name) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", name));
}
