using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxEffectColorTests
{
    public static void PptxDrawingMlPresetFillsMatchNumericPaint()
    {
        (string Preset, string Hex, string Operator)[] swatches =
        [
            ("red", "FF0000", "1 0 0 rg"),
            ("DKBlue", "00008B", "0 0 0.545 rg"),
            ("ltBlue", "ADD8E6", "0.678 0.847 0.902 rg"),
            ("medPurple", "9370DB", "0.576 0.439 0.859 rg"),
            ("dkSeaGreen", "8FBC8B", "0.561 0.737 0.545 rg"),
            ("darkSeaGreen", "8FBC8F", "0.561 0.737 0.561 rg"),
            ("ltGoldenrodYellow", "FAFA78", "0.98 0.98 0.471 rg"),
            ("lightGoldenrodYellow", "FAFAD2", "0.98 0.98 0.824 rg")
        ];
        PdfPage numeric = RenderSwatches("srgbClr", swatches.Select(swatch => swatch.Hex));
        PdfPage preset = RenderSwatches("prstClr", swatches.Select(swatch => swatch.Preset));
        PdfPage padded = RenderSwatches("prstClr", swatches.Select(swatch => $" &#x9;{swatch.Preset}&#xA; "));
        foreach (var swatch in swatches)
            TestAssert.Contains(swatch.Operator, numeric.Content);
        TestAssert.True(numeric.ExtGStates.Any(state => state.FillAlpha == .5d), "Swatches retain their authored opacity.");
        TestAssert.Equal(numeric.Content, preset.Content);
        TestAssert.True(numeric.ExtGStates.SequenceEqual(preset.ExtGStates), "Presets retain the same paint state.");
        TestAssert.Equal(preset.Content, padded.Content);
        TestAssert.True(preset.ExtGStates.SequenceEqual(padded.ExtGStates), "XML token padding preserves preset opacity.");

        foreach (string invalid in new[] { "unknown-color", "dkRebeccaPurple", "RebeccaPurple", "\u00A0dkBlue\u00A0", "#00008B", "rgb(0,0,139)" })
            TestAssert.True(!PptxPresetColors.TryResolve(invalid, out _), "Only DrawingML color keywords resolve here: " + invalid);
        TestAssert.True(RgbColor.TryParseCssColor(" RebeccaPurple ", out RgbColor css, out double opacity), "CSS retains its distinct keyword.");
        TestAssert.Equal(new RgbColor(102, 51, 153), css);
        TestAssert.Equal(1d, opacity);
        TestAssert.True(!RgbColor.TryParseCssColor("dkBlue", out _, out _), "DrawingML abbreviations stay scoped to DrawingML.");

        static PdfPage RenderSwatches(string colorElement, IEnumerable<string> values)
        {
            string shapes = string.Concat(values.Select((value, index) => $$"""
                <p:sp><p:nvSpPr><p:cNvPr id="{{index + 2}}" name="Swatch"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr><a:xfrm><a:off x="{{914400 + 914400 * index}}" y="914400"/><a:ext cx="457200" cy="457200"/></a:xfrm>
                    <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:{{colorElement}} val="{{value}}"><a:alpha val="50000"/></a:{{colorElement}}></a:solidFill>
                    <a:ln><a:noFill/></a:ln>
                  </p:spPr>
                </p:sp>
                """));
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree>{{shapes}}</p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(new PptxReader().Read(package, default), package, diagnostics.Add, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(0, diagnostics.Count);
            return page;
        }
    }

    public static void PptxOpaqueCardinalGradientOutlinePaintsThePresetStroke()
    {
        const string stops = """
            <a:gsLst>
              <a:gs pos="0"><a:srgbClr val="FF0000"/></a:gs>
              <a:gs pos="50000"><a:srgbClr val="00CC00"/></a:gs>
              <a:gs pos="100000"><a:srgbClr val="0000FF"/></a:gs>
            </a:gsLst>
            """;
        const string linear = """<a:lin ang="5400000" scaled="0"/>""";
        (PdfPage page, IReadOnlyList<OoxPdfDiagnostic> diagnostics) = Render(stops + linear, gradient: true);
        TestAssert.Equal(0, diagnostics.Count);
        PdfShadingPatternResource pattern = page.ShadingPatterns.Single();
        TestAssert.True(pattern.Pattern.Shading is PdfAxialShading, "Paint the outline with a native axial stroke.");
        var axial = (PdfAxialShading)pattern.Pattern.Shading;
        TestAssert.True(Math.Abs(axial.X0 - (360d + 1500000d / 12700d)) < .001d && Math.Abs(axial.X0 - axial.X1) < .001d,
            "The stroke shading follows the authored vertical axis.");
        TestAssert.True(Math.Abs(axial.Y0 - (page.Height - 33d)) < .001d &&
            Math.Abs(axial.Y1 - (page.Height - 39d - 2400000d / 12700d)) < .001d,
            "Use the full centered stroke bounds as the stop domain.");
        TestAssert.True(axial.Stops.SequenceEqual(new[]
        {
            new PdfShadingStop(0d, 255, 0, 0), new PdfShadingStop(.5d, 0, 204, 0), new PdfShadingStop(1d, 0, 0, 255)
        }), "Preserve every authored stop in order.");
        TestAssert.Contains("/Pattern CS /" + pattern.ResourceName + " SCN", page.Content);
        TestAssert.Contains("6 w", page.Content);
        TestAssert.Contains("0.667 G", page.Content);
        TestAssert.Contains("[3 2.25 ] 0 d", page.Content);

        foreach (var group in new[] { (0, 0, 0), (76200, 127000, 0) })
        {
            (PdfPage grouped, var groupedDiagnostics) = Render(stops + linear, gradient: true, group: group);
            TestAssert.Equal(0, groupedDiagnostics.Count);
            TestAssert.Equal(page.Content, grouped.Content);
            var groupedAxial = (PdfAxialShading)grouped.ShadingPatterns.Single().Pattern.Shading;
            TestAssert.Equal((axial.X0, axial.Y0, axial.X1, axial.Y1),
                (groupedAxial.X0, groupedAxial.Y0, groupedAxial.X1, groupedAxial.Y1));
            TestAssert.True(axial.Stops.SequenceEqual(groupedAxial.Stops),
                "Translation-only groups preserve the stroke shading in page coordinates.");
        }

        var scaledGroup = (0, 0, 254000);
        (PdfPage scaled, var scaledDiagnostics) = Render(stops + linear, gradient: true, group: scaledGroup);
        (PdfPage scaledNoOutline, var scaledNone) = Render("<a:noFill/>", gradient: false, group: scaledGroup);
        TestAssert.Equal(0, scaled.ShadingPatterns.Count);
        TestAssert.Equal(scaledNoOutline.Content, scaled.Content);
        TestAssert.Equal(0, scaledNone.Count);
        TestAssert.Equal("PPTX_UNSUPPORTED_GRADIENT_FILL", scaledDiagnostics.Single().Id);

        (PdfPage fallback, var unsupported) = Render(stops + "<a:path/>", gradient: true);
        (PdfPage noOutline, var none) = Render("<a:noFill/>", gradient: false);
        TestAssert.Equal(0, fallback.ShadingPatterns.Count);
        TestAssert.Equal(noOutline.Content, fallback.Content);
        TestAssert.Equal(0, none.Count);
        TestAssert.Equal("PPTX_UNSUPPORTED_GRADIENT_FILL", unsupported.Single().Id);

        static (PdfPage Page, IReadOnlyList<OoxPdfDiagnostic> Diagnostics) Render(string linePaint, bool gradient,
            (int X, int Y, int WidthDelta)? group = null)
        {
            if (gradient) linePaint = "<a:gradFill>" + linePaint + "</a:gradFill>";
            const int shapeX = 4572000;
            const int shapeY = 457200;
            const int shapeWidth = 3000000;
            const int shapeHeight = 2400000;
            int localX = shapeX - (group?.X ?? 0);
            int localY = shapeY - (group?.Y ?? 0);
            string outlinedShape = $$"""
                <p:sp><p:nvSpPr><p:cNvPr id="2" name="GradOutline"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                  <p:spPr>
                    <a:xfrm><a:off x="{{localX}}" y="{{localY}}"/><a:ext cx="{{shapeWidth}}" cy="{{shapeHeight}}"/></a:xfrm>
                    <a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>
                    <a:solidFill><a:srgbClr val="E8F4FD"/></a:solidFill>
                    <a:ln w="76200">{{linePaint}}</a:ln>
                  </p:spPr>
                </p:sp>
                """;
            if (group is { } transform)
            {
                outlinedShape = $$"""
                    <p:grpSp>
                      <p:nvGrpSpPr><p:cNvPr id="4" name="Outline group"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
                      <p:grpSpPr><a:xfrm>
                        <a:off x="{{shapeX}}" y="{{shapeY}}"/><a:ext cx="{{shapeWidth + transform.WidthDelta}}" cy="{{shapeHeight}}"/>
                        <a:chOff x="{{localX}}" y="{{localY}}"/><a:chExt cx="{{shapeWidth}}" cy="{{shapeHeight}}"/>
                      </a:xfrm></p:grpSpPr>
                      {{outlinedShape}}
                    </p:grpSp>
                    """;
            }

            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                ["ppt/slides/slide1.xml"] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree>
                        {{outlinedShape}}
                        <p:sp><p:nvSpPr><p:cNvPr id="3" name="Ordinary outline"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                          <p:spPr>
                            <a:xfrm><a:off x="457200" y="457200"/><a:ext cx="3429000" cy="2400000"/></a:xfrm>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/>
                            <a:ln w="9525" cap="rnd">
                              <a:solidFill><a:srgbClr val="AAAAAA"/></a:solidFill><a:prstDash val="dash"/>
                            </a:ln>
                          </p:spPr>
                        </p:sp>
                      </p:spTree></p:cSld>
                    </p:sld>
                    """
            });
            using var package = OoxPackage.Open(input, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var document = new PptxReader().Read(package, default);
            var page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, diagnostics.Add, default).ToBlockingEnumerable().Single();
            return (page, diagnostics);
        }
    }

    public static void PptxOpaqueCrossPatternKeepsTheOfficeTileAndOtherShapeFills()
    {
        (PdfPage page, IReadOnlyList<OoxPdfDiagnostic> diagnostics) = Render("cross");
        TestAssert.Equal(0, diagnostics.Count);
        PdfTilingPatternResource resource = page.Patterns.Single();
        PdfTilingPattern tile = resource.Pattern;
        TestAssert.Equal(16d, tile.XStep);
        TestAssert.Equal(16d, tile.YStep);
        TestAssert.Equal(new PdfPatternMatrix(.375d, 0d, 0d, .375d, 0d, 0d), tile.Matrix!.Value);
        TestAssert.Contains("/Pattern cs /" + resource.ResourceName + " scn", page.Content);
        TestAssert.Contains("200 140 re f", page.Content);
        byte[] rgb = TestFixtures.InflateZlib(tile.Images.Single().Image.Bytes);
        TestAssert.Equal(16 * 16 * 3, rgb.Length);
        for (int y = 0; y < 16; y++)
        {
            for (int x = 0; x < 16; x++)
            {
                int offset = (y * 16 + x) * 3;
                TestAssert.Equal(new RgbColor(0, x < 2 || y < 2 ? (byte)0 : (byte)255, 255),
                    new RgbColor(rgb[offset], rgb[offset + 1], rgb[offset + 2]));
            }
        }

        // The vector diagonal sibling still emits its existing stroke operators.
        const string diagonalPaint = "1 0 0 RG";
        TestAssert.Contains(diagonalPaint, page.Content);
        foreach (long fullTurn in new[] { 21_600_000L, -21_600_000L })
        {
            (PdfPage turned, var turnDiagnostics) = Render("cross", rotation: fullTurn);
            TestAssert.Equal(0, turnDiagnostics.Count);
            TestAssert.Equal(page.Content, turned.Content);
            byte[] turnedRgb = TestFixtures.InflateZlib(turned.Patterns.Single().Pattern.Images.Single().Image.Bytes);
            TestAssert.True(rgb.SequenceEqual(turnedRgb), "The hatch tile is identical after a full turn.");
        }
        foreach (var group in new[] { (0, 0, 0), (76200, 127000, 0) })
        foreach (bool inheritPattern in new[] { false, true })
        {
            (PdfPage grouped, var groupDiagnostics) = Render("cross", group: group, inheritPattern: inheritPattern);
            TestAssert.Equal(0, groupDiagnostics.Count);
            TestAssert.Equal(page.Content, grouped.Content);
            PdfTilingPattern groupedTile = grouped.Patterns.Single().Pattern;
            TestAssert.Equal((tile.XStep, tile.YStep, tile.Matrix), (groupedTile.XStep, groupedTile.YStep, groupedTile.Matrix));
            byte[] groupedRgb = TestFixtures.InflateZlib(groupedTile.Images.Single().Image.Bytes);
            TestAssert.True(rgb.SequenceEqual(groupedRgb),
                "A group with the same physical frame preserves both local and inherited tile colors and page phase.");
        }

        var scaledGroup = (0, 0, 254000);
        (PdfPage scaled, var scaleDiagnostics) = Render("cross", group: scaledGroup);
        PdfPage scaledUnsupported = Render("pct40", group: scaledGroup).Page;
        TestAssert.Equal(0, scaled.Patterns.Count);
        TestAssert.Equal(scaledUnsupported.Content, scaled.Content);
        TestAssert.Equal("PPTX_UNSUPPORTED_PATTERN_FILL", scaleDiagnostics.Single().Id);

        (PdfPage widerGroup, var widerDiagnostics) =
            Render("cross", group: scaledGroup, inheritPattern: true, preserveChildScale: true);
        TestAssert.Equal(0, widerGroup.Patterns.Count);
        TestAssert.Equal("PPTX_UNSUPPORTED_PATTERN_FILL", widerDiagnostics.Single().Id);

        (PdfPage rotated, var rotationDiagnostics) = Render("cross", rotation: 60_000L);
        TestAssert.Equal(0, rotated.Patterns.Count);
        TestAssert.Equal("PPTX_UNSUPPORTED_PATTERN_FILL", rotationDiagnostics.Single().Id);

        (PdfPage unsupported, var unsupportedDiagnostics) = Render("pct40");
        (PdfPage translucent, var translucentDiagnostics) = Render("cross", """<a:alpha val="50000"/>""");
        TestAssert.Equal(0, unsupported.Patterns.Count);
        TestAssert.Equal(unsupported.Content, translucent.Content);
        TestAssert.Equal("PPTX_UNSUPPORTED_PATTERN_FILL", unsupportedDiagnostics.Single().Id);
        TestAssert.True(translucentDiagnostics.Any(item => item.Id == "PPTX_UNSUPPORTED_PATTERN_FILL"),
            "Unsupported pattern alpha keeps its diagnosed fallback.");
        (PdfPage translucentGroup, var translucentGroupDiagnostics) =
            Render("cross", """<a:alpha val="50000"/>""", group: (0, 0, 0), inheritPattern: true);
        TestAssert.Equal(0, translucentGroup.Patterns.Count);
        TestAssert.Equal(1, translucentGroupDiagnostics.Count(item => item.Id == "PPTX_UNSUPPORTED_PATTERN_FILL"));
        TestAssert.Equal(unsupported.Content[unsupported.Content.IndexOf(diagonalPaint, StringComparison.Ordinal)..],
            page.Content[page.Content.IndexOf(diagonalPaint, StringComparison.Ordinal)..]);

        static (PdfPage Page, IReadOnlyList<OoxPdfDiagnostic> Diagnostics) Render(string pattern, string alpha = "",
            long rotation = 0L, (int X, int Y, int WidthDelta)? group = null,
            bool inheritPattern = false, bool preserveChildScale = false)
        {
            const string slidePart = "ppt/slides/slide1.xml";
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = PptxTests.BasicContentTypes(),
                ["_rels/.rels"] = PptxTests.PackageRelationship(),
                ["ppt/_rels/presentation.xml.rels"] = PptxTests.PresentationRelationship(),
                ["ppt/presentation.xml"] = PptxTests.BasicPresentation(),
                [slidePart] = $$"""
                    <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                      <p:cSld><p:spTree>
                        <p:sp><p:nvSpPr><p:cNvPr id="2" name="Cross pattern"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                          <p:spPr>
                            <a:xfrm rot="{{rotation}}"><a:off x="1778000" y="698500"/><a:ext cx="2540000" cy="1778000"/></a:xfrm>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                            <a:pattFill prst="{{pattern}}">
                              <a:fgClr><a:srgbClr val="0000FF">{{alpha}}</a:srgbClr></a:fgClr>
                              <a:bgClr><a:srgbClr val="00FFFF"/></a:bgClr>
                            </a:pattFill>
                            <a:ln><a:noFill/></a:ln>
                          </p:spPr>
                        </p:sp>
                        <p:sp><p:nvSpPr><p:cNvPr id="3" name="Diagonal pattern"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                          <p:spPr>
                            <a:xfrm><a:off x="4572000" y="698500"/><a:ext cx="2540000" cy="1778000"/></a:xfrm>
                            <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                            <a:pattFill prst="ltUpDiag">
                              <a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>
                              <a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr>
                            </a:pattFill>
                            <a:ln><a:noFill/></a:ln>
                          </p:spPr>
                        </p:sp>
                      </p:spTree></p:cSld>
                    </p:sld>
                    """
            };
            if (group is { } placement)
            {
                XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
                XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                var slide = XDocument.Parse(parts[slidePart]);
                XElement shape = slide.Descendants(p + "sp").First();
                XElement properties = shape.Element(p + "spPr")!;
                XElement transform = properties.Element(a + "xfrm")!;
                XElement offset = transform.Element(a + "off")!;
                XElement extent = transform.Element(a + "ext")!;
                var parentOffset = new XElement(offset);
                var parentExtent = new XElement(extent);
                offset.SetAttributeValue("x", (int)parentOffset.Attribute("x")! - placement.X);
                offset.SetAttributeValue("y", (int)parentOffset.Attribute("y")! - placement.Y);
                parentExtent.SetAttributeValue("cx", (int)extent.Attribute("cx")! + placement.WidthDelta);
                var groupProperties = new XElement(p + "grpSpPr", new XElement(a + "xfrm",
                    parentOffset, parentExtent, new XElement(a + "chOff", offset.Attributes()),
                    new XElement(a + "chExt", (preserveChildScale ? parentExtent : extent).Attributes())));
                if (inheritPattern)
                {
                    XElement fill = properties.Element(a + "pattFill")!;
                    fill.ReplaceWith(new XElement(a + "grpFill"));
                    groupProperties.Add(fill);
                }
                var wrapper = new XElement(p + "grpSp",
                    new XElement(p + "nvGrpSpPr",
                        new XElement(p + "cNvPr", new XAttribute("id", 4), new XAttribute("name", "Pattern group")),
                        new XElement(p + "cNvGrpSpPr"), new XElement(p + "nvPr")), groupProperties);
                shape.ReplaceWith(wrapper);
                wrapper.Add(shape);
                parts[slidePart] = slide.ToString();
            }

            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var document = new PptxReader().Read(package, default);
            var page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, diagnostics.Add, default).ToBlockingEnumerable().Single();
            return (page, diagnostics);
        }
    }

    public static void PptxEffectColorFormsKeepPaintAcrossSupportedOwners()
    {
        string[] colors =
        [
            "<a:srgbClr val=\"FF0000\">{0}</a:srgbClr>",
            "<a:scrgbClr r=\"100000\" g=\"0\" b=\"0\">{0}</a:scrgbClr>",
            "<a:sysClr val=\"windowText\" lastClr=\"FF0000\">{0}</a:sysClr>",
            "<a:prstClr val=\"red\">{0}</a:prstClr>",
            "<a:hslClr hue=\"0\" sat=\"100000\" lum=\"50000\">{0}</a:hslClr>"
        ];
        const string alpha = "<a:alpha val=\"60000\"/><a:alphaMod val=\"50000\"/><a:alphaOff val=\"20000\"/>";
        foreach (string owner in new[] { "shape-shadow", "shape-glow", "picture-shadow" })
        {
            PdfPage baseline = Render(owner, string.Format(System.Globalization.CultureInfo.InvariantCulture, colors[0], alpha));
            PdfImageXObject paint = baseline.Images.Select(resource => resource.Image).Single(image => image.Width > 1);
            byte[] rgb = TestFixtures.InflateZlib(paint.Bytes);
            TestAssert.True(Enumerable.Range(0, rgb.Length / 3).All(i => rgb[i * 3] == 255 && rgb[i * 3 + 1] == 0 && rgb[i * 3 + 2] == 0),
                "The actual effect image retains the independently specified red samples: " + owner);
            TestAssert.True(TestFixtures.InflateZlib(TestAssert.NotNull(paint.Alpha)).Any(value => value > 0), "The effect has visible mask samples.");
            TestAssert.True(baseline.ExtGStates.Any(state => state.FillAlpha == .5d), "Ordered opacity transforms produce half opacity.");
            foreach (string color in colors.Skip(1))
            {
                PdfPage actual = Render(owner, string.Format(System.Globalization.CultureInfo.InvariantCulture, color, alpha));
                TestAssert.True(HasSamePaint(baseline, actual), "Equivalent colors retain image samples and paint state: " + owner);
            }
            PdfPage green = Render(owner, $"<a:srgbClr val=\"00FF00\">{alpha}</a:srgbClr>");
            TestAssert.Equal(baseline.Content, green.Content);
            TestAssert.Equal(baseline.Images.Count, green.Images.Count);
            TestAssert.True(baseline.ExtGStates.SequenceEqual(green.ExtGStates), "The color control retains the same opacity.");
            TestAssert.True(!HasSamePaint(baseline, green), "The paint comparison detects changed pixels with identical drawing commands: " + owner);
        }
    }

    public static void PptxEffectColorFallbacksPreserveMissingPaintAndRecolorPolicy()
    {
        foreach (string owner in new[] { "shape-shadow", "shape-glow", "picture-shadow" })
        {
            PdfPage baseline = Render(owner, null);
            foreach (string color in new[] { "", "<a:prstClr val=\"unknown-color\"/>", "<a:srgbClr val=\"invalid\"/>", "<x:srgbClr xmlns:x=\"urn:ignored\" val=\"FF0000\"/>" })
            {
                PdfPage actual = Render(owner, color);
                TestAssert.True(HasSamePaint(baseline, actual), $"Unsupported effect color retains fallback paint: {owner}/{color}.");
            }
        }
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement props = XElement.Parse($$"""
            <a:spPr xmlns:a="{{a}}"><a:effectLst>
              <a:glow rad="38100"><a:prstClr val="red"/></a:glow>
              <a:outerShdw dist="76200"><a:scrgbClr r="100000" g="0" b="0"/></a:outerShdw>
            </a:effectLst></a:spPr>
            """);
        var style = PptxSceneBuilder.ReadChartShapeStyle(props, PptxTheme.Empty, PptxColorMap.Default);
        TestAssert.True(style.Glow.HasGlow && style.OuterShadow.HasShadow, "Chart furniture consumes the same supported effect colors.");
        TestAssert.Equal(new RgbColor(255, 0, 0), style.Glow.Color);
        TestAssert.Equal(new RgbColor(255, 0, 0), style.OuterShadow.Color);
        XElement recolor = XElement.Parse($$"""
            <p:pic xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="{{a}}">
              <p:blipFill><a:blip><a:duotone><a:prstClr val="unknown-color"/><a:prstClr val="white"/></a:duotone></a:blip></p:blipFill>
            </p:pic>
            """);
        XElement blip = recolor.Descendants(a + "blip").Single();
        TestAssert.Equal(PptxSceneImageRecolorKind.None, PptxSceneBuilder.ReadImageRecolor(blip, PptxTheme.Empty, PptxColorMap.Default).Kind);
    }

    public static void PptxOuterShadowThemeReferenceKeepsShapeAndPicturePaint()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        const string themePart = "ppt/theme/theme1.xml";
        XNamespace p = OoxNamespaces.PresentationNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var shapeParts = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-12-shadow-diagnostic.pptx"),
            "BF54A4A643268983CB756592C59EFE817299081B6C7EDF916ADD625921392436");
        XElement sourceShape = XDocument.Parse(Encoding.UTF8.GetString(shapeParts[slidePart])).Descendants(p + "sp").Single();
        XElement sourceEffects = sourceShape.Element(p + "spPr")!.Element(a + "effectLst")!;
        XElement sourceStyle = sourceShape.Element(p + "style")!;
        var pictureParts = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-07-image-alpha.pptx"),
            "98352E06FB01A461126D858D080F5C1761D9A9BB9FFB8F25D371A2FEB5C6F940");
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (bool picture in new[] { false, true })
        {
            PdfPage local = Render(referenceIndex: 0, localEffects: sourceEffects);
            PdfPage themed = Render(referenceIndex: 2);
            PdfPage themedPlaceholder = Render(referenceIndex: 2, usePlaceholderColor: true);
            PdfPage absent = Render(referenceIndex: 0);
            PdfPage explicitEmpty = Render(referenceIndex: 2, localEffects: new XElement(a + "effectLst"));

            TestAssert.Equal(absent.Images.Count + 1, local.Images.Count);
            TestAssert.Contains("/" + local.Images[0].ResourceName + " Do", local.Content);
            TestAssert.True(TestFixtures.InflateZlib(TestAssert.NotNull(local.Images[0].Image.Alpha)).Any(value => value > 0),
                "The shadow paints visible mask samples.");
            TestAssert.True(local.ExtGStates.Any(state => state.FillAlpha == .4d), "The shadow keeps its authored opacity.");
            TestAssert.True(HasSamePaint(local, themed), "Changing the effect owner preserves the shadow and original drawing paint.");
            TestAssert.True(HasSamePaint(local, themedPlaceholder), "The effect reference supplies the placeholder color.");
            TestAssert.True(HasSamePaint(absent, explicitEmpty), "An empty local list blocks the theme shadow.");

            PdfPage Render(int referenceIndex, XElement? localEffects = null, bool usePlaceholderColor = false)
            {
                var parts = new Dictionary<string, byte[]>(picture ? pictureParts : shapeParts, StringComparer.Ordinal);
                PptxInheritanceFixture.Edit(parts, themePart, theme =>
                {
                    var effect = new XElement(sourceEffects);
                    if (usePlaceholderColor)
                    {
                        XElement color = effect.Descendants(a + "srgbClr").Single();
                        color.ReplaceWith(new XElement(a + "schemeClr", new XAttribute("val", "phClr"), color.Elements()));
                    }
                    theme.Descendants(a + "effectStyleLst").Single().Elements(a + "effectStyle").ElementAt(1)
                        .Element(a + "effectLst")!.ReplaceWith(effect);
                });
                PptxInheritanceFixture.Edit(parts, slidePart, slide =>
                {
                    XElement drawing = slide.Descendants(p + (picture ? "pic" : "sp")).Single();
                    var properties = drawing.Element(p + "spPr")!;
                    properties.Element(a + "effectLst")?.Remove();
                    if (localEffects is not null) properties.Add(new XElement(localEffects));
                    var style = new XElement(sourceStyle);
                    var reference = style.Element(a + "effectRef")!;
                    reference.SetAttributeValue("idx", referenceIndex);
                    if (usePlaceholderColor)
                        reference.ReplaceNodes(new XElement(a + "srgbClr", new XAttribute("val", "000000")));
                    drawing.Element(p + "style")?.Remove();
                    properties.AddAfterSelf(style);
                });
                using var input = TestFixtures.CreateZipPackage(parts);
                return PptxTests.RenderSingleSlidePage(input, resolver);
            }
        }
    }

    public static void PptxThemeEffectReferencePreservesShapeGlowAndShadowPaintOrder()
    {
        const string slidePart = "ppt/slides/slide1.xml";
        const string themePart = "ppt/theme/theme1.xml";
        XNamespace p = OoxNamespaces.PresentationNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var source = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-12-shadow-diagnostic.pptx"),
            "BF54A4A643268983CB756592C59EFE817299081B6C7EDF916ADD625921392436");
        XElement sourceShape = XDocument.Parse(Encoding.UTF8.GetString(source[slidePart])).Descendants(p + "sp").Single();
        var effects = new XElement(sourceShape.Element(p + "spPr")!.Element(a + "effectLst")!);
        effects.AddFirst(new XElement(a + "glow", new XAttribute("rad", "91440"),
            new XElement(a + "srgbClr", new XAttribute("val", "0000FF"),
                new XElement(a + "alpha", new XAttribute("val", "25000")))));
        PptxInheritanceFixture.Edit(source, themePart, theme =>
            theme.Descendants(a + "effectStyleLst").Single().Elements(a + "effectStyle").ElementAt(1)
                .Element(a + "effectLst")!.ReplaceWith(new XElement(effects)));

        var resolver = new PortableRenderingTests.PinnedResolver();
        PdfPage direct = Render(referenceIndex: 0, localEffects: effects);
        PdfPage themed = Render(referenceIndex: 2);
        PdfPage absent = Render(referenceIndex: 0);
        PdfPage explicitEmpty = Render(referenceIndex: 2, localEffects: new XElement(a + "effectLst"));

        TestAssert.Equal(2, direct.Images.Count);
        TestAssert.Equal(0, absent.Images.Count);
        var glow = direct.Images[0];
        var shadow = direct.Images[1];
        TestAssert.True(TestFixtures.InflateZlib(glow.Image.Bytes).Take(3).SequenceEqual(new byte[] { 0, 0, 255 }),
            "The first native image is the authored blue glow.");
        TestAssert.True(TestFixtures.InflateZlib(shadow.Image.Bytes).Take(3).SequenceEqual(new byte[] { 0, 0, 0 }),
            "The second native image is the existing black shadow.");
        byte[] glowMask = TestFixtures.InflateZlib(TestAssert.NotNull(glow.Image.Alpha));
        TestAssert.True(glowMask.Any(value => value > 0) &&
            glowMask[glow.Image.Height / 2 * glow.Image.Width + glow.Image.Width / 2] == 0,
            "The glow paints around the shape, with no mask paint through its center.");
        TestAssert.True(direct.ExtGStates.Any(state => state.FillAlpha == .25d) &&
            direct.ExtGStates.Any(state => state.FillAlpha == .4d), "The authored glow and shadow each retain their opacity.");
        int glowPaint = direct.Content.IndexOf($"/{glow.ResourceName} Do", StringComparison.Ordinal);
        int shadowPaint = direct.Content.IndexOf($"/{shadow.ResourceName} Do", StringComparison.Ordinal);
        int shapePaint = direct.Content.IndexOf("0.184 0.502 0.929 rg", StringComparison.Ordinal);
        TestAssert.True(glowPaint >= 0 && glowPaint < shadowPaint && shadowPaint < shapePaint,
            "The glow and shadow retain their respective paint positions behind the opaque shape.");

        TestAssert.True(HasSamePaint(direct, themed),
            "Selecting the identical effect list through the theme keeps both image resources, opacities and paint order.");
        TestAssert.True(HasSamePaint(absent, explicitEmpty), "An explicitly empty local effect list blocks both theme effects.");

        PdfPage Render(int referenceIndex, XElement? localEffects = null)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            PptxInheritanceFixture.Edit(parts, slidePart, slide =>
            {
                XElement drawing = slide.Descendants(p + "sp").Single();
                XElement properties = drawing.Element(p + "spPr")!;
                properties.Element(a + "effectLst")!.Remove();
                if (localEffects is not null) properties.Add(new XElement(localEffects));
                drawing.Element(p + "style")!.Element(a + "effectRef")!.SetAttributeValue("idx", referenceIndex);
            });
            using var input = TestFixtures.CreateZipPackage(parts);
            PdfPage page = PptxTests.RenderSingleSlidePage(input, resolver);
            PdfContentValidator.ValidatePage(page, 0, default);
            return page;
        }
    }

    public static void PptxRectangularShapeAndPictureShadowFadeAcrossTheAuthoredContour()
    {
        const string black = "<a:srgbClr val=\"000000\"/>";
        PdfImageXObject shape = Render("shape-shadow", black, blurRadius: 50800).Images.Single().Image;
        PdfImageXObject picture = Render("picture-shadow", black, blurRadius: 50800).Images.First().Image;
        TestAssert.True(shape.HasIdenticalContent(picture), "Pictures and shapes share the rectangular shadow mask.");
        TestAssert.Equal((82, 46), (shape.Width, shape.Height));

        byte[] mask = TestFixtures.InflateZlib(TestAssert.NotNull(shape.Alpha));
        int middleRow = shape.Height / 2 * shape.Width;
        int outside = mask[middleRow + 4];
        int inside = mask[middleRow + 5];
        TestAssert.True(outside is > 0 and < 128 && inside is > 128 and < 255 &&
            outside + inside is 255 or 256, "The penumbra fades on both sides of the straight edge.");
        TestAssert.Equal((byte)0, mask[middleRow]);
        TestAssert.Equal((byte)255, mask[middleRow + shape.Width / 2]);
    }

    public static void PptxRoundRectangleShadowBlursItsAuthoredContour()
    {
        const string black = "<a:srgbClr val=\"000000\"/>";
        PdfPage rounded = Render("shape-shadow", black, roundRectangleAdjustment: 45000, blurRadius: 50800);
        PdfPage square = Render("shape-shadow", black, roundRectangleAdjustment: 0, blurRadius: 50800);
        PdfPage hard = Render("shape-shadow", black, roundRectangleAdjustment: 45000, blurRadius: 0);

        PdfImageResource resource = rounded.Images.Single();
        PdfImageXObject raster = resource.Image;
        PdfImageXObject squareRaster = square.Images.Single().Image;
        TestAssert.Equal((raster.Width, raster.Height), (squareRaster.Width, squareRaster.Height));
        byte[] roundedMask = TestFixtures.InflateZlib(TestAssert.NotNull(raster.Alpha));
        byte[] squareMask = TestFixtures.InflateZlib(TestAssert.NotNull(squareRaster.Alpha));
        int corner = raster.Height / 7 * raster.Width + raster.Width / 12;
        TestAssert.Equal((byte)255, squareMask[corner]);
        TestAssert.True(roundedMask[corner] < squareMask[corner], "The authored radius clears shadow paint near the corner.");
        int center = raster.Width / 2;
        TestAssert.Equal((byte)0, roundedMask[center]);
        int middleRow = raster.Height / 2 * raster.Width;
        TestAssert.Equal((byte)255, roundedMask[middleRow + center]);
        int leftEdge = (raster.Width - 72) / 2;
        TestAssert.True(roundedMask[middleRow + leftEdge - 1] is > 0 and < 128, "The shadow fades outside its contour.");
        TestAssert.True(roundedMask[middleRow + leftEdge] is > 128 and < 255, "The inside fades toward the same edge.");
        TestAssert.Equal((byte)255, squareMask[middleRow + leftEdge]);
        string shadow = "/" + resource.ResourceName + " Do";
        string fill = "0 0 1 rg";
        TestAssert.Contains(shadow, rounded.Content);
        TestAssert.Contains(fill, rounded.Content);
        TestAssert.True(rounded.Content.IndexOf(shadow, StringComparison.Ordinal) < rounded.Content.IndexOf(fill, StringComparison.Ordinal),
            "The shadow paints behind the shape.");
        TestAssert.Equal(0, hard.Images.Count);
        TestAssert.Contains(fill, hard.Content);
    }

    public static void PptxPolygonShadowBlursItsAuthoredContour()
    {
        const string black = "<a:srgbClr val=\"000000\"/>";
        foreach (var (preset, recessX, recessY) in new[]
        {
            ("rightArrow", .12d, .12d),
            ("chevron", .14d, .50d)
        })
        {
            PdfPage page = Render("shape-shadow", black, blurRadius: 50800, presetName: preset);
            PdfImageResource resource = page.Images.Single();
            PdfImageXObject raster = resource.Image;
            byte[] alpha = TestFixtures.InflateZlib(TestAssert.NotNull(raster.Alpha));
            int recess = (int)(raster.Height * recessY) * raster.Width + (int)(raster.Width * recessX);
            TestAssert.Equal((byte)0, alpha[recess]);
            TestAssert.Equal((byte)255, alpha[raster.Height / 2 * raster.Width + raster.Width / 2]);
            TestAssert.True(alpha.Any(sample => sample is > 0 and < 255), "The polygon shadow has a visible soft edge.");
            if (preset == "rightArrow")
            {
                // The center of the arrow's left edge lies at the transition
                // from the allocation's blur padding to the 72pt shape.
                int leftEdge = (raster.Width - 72) / 2;
                int row = raster.Height / 2 * raster.Width;
                TestAssert.True(alpha[row + leftEdge - 1] is > 0 and < 128, "Outside paint approaches half opacity.");
                TestAssert.True(alpha[row + leftEdge] is > 128 and < 255, "Inside paint fades toward the same edge.");
            }
            int shadow = page.Content.IndexOf("/" + resource.ResourceName + " Do", StringComparison.Ordinal);
            int shape = page.Content.IndexOf("0 0 1 rg", StringComparison.Ordinal);
            TestAssert.True(shadow >= 0 && shadow < shape, "The shadow paints behind the shape.");
            PdfPage hard = Render("shape-shadow", black, blurRadius: 0, presetName: preset);
            TestAssert.Equal(0, hard.Images.Count);
        }
    }

    public static void PptxEffectRasterStorageRefundsOnCompletionRefusalAndCancellation()
    {
        const string color = "<a:srgbClr val=\"A627D6\"/>";
        foreach (string owner in new[] { "shape-glow", "shape-shadow" })
        {
            PdfPage expected = Render(owner, color);
            PdfImageXObject raster = expected.Images.Single().Image;
            long rawBytes = 4L * raster.Width * raster.Height;

            var admitted = new TestMemoryBudget();
            IMemoryReservation? scratch = null;
            admitted.ReservationCreated = reservation =>
            {
                if (reservation.Bytes == rawBytes) scratch = reservation;
            };
            using (OoxConversionBudget.BeginScope(null, admitted))
            {
                PdfPage page = Render(owner, color);
                TestAssert.True(HasSamePaint(expected, page), "Host admission preserves image samples and paint order.");
                TestAssert.Equal(0L, TestAssert.NotNull(scratch).Bytes);
                TestAssert.True(admitted.Reserved >= raster.Bytes.Length + TestAssert.NotNull(raster.Alpha).Length,
                    "Compressed image data stays funded through page emission.");
            }
            TestAssert.Equal(0L, admitted.Reserved);

            foreach (bool cancel in new[] { false, true })
            {
                using var cancellation = new CancellationTokenSource();
                var pool = new TestMemoryBudget();
                bool reached = false;
                pool.RefuseChange = (before, after) =>
                {
                    if (before != 0 || after != rawBytes) return false;
                    reached = true;
                    if (cancel) cancellation.Cancel();
                    return !cancel;
                };
                using (OoxConversionBudget.BeginScope(null, pool))
                {
                    void RenderEffect() => Render(owner, color, cancellation.Token);
                    if (cancel)
                        TestAssert.Equal(cancellation.Token, TestAssert.Throws<OperationCanceledException>(RenderEffect).CancellationToken);
                    else
                        TestAssert.Equal(OoxPdfLimitKind.MemoryAdmission, TestAssert.Throws<OoxPdfLimitExceededException>(RenderEffect).Kind);
                }
                TestAssert.True(reached, "The failure reaches the actual effect raster admission.");
                TestAssert.Equal(0L, pool.Reserved);
                TestAssert.Equal(pool.ScopesCreated, pool.ScopesDisposed);
            }
        }
    }

    private static PdfPage Render(string owner, string? color, CancellationToken cancellationToken = default,
        int? roundRectangleAdjustment = null, int blurRadius = 12700, string presetName = "rect")
    {
        string effect = color is null ? "" : owner == "shape-glow"
            ? $"<a:effectLst><a:glow rad=\"38100\">{color}</a:glow></a:effectLst>"
            : $"<a:effectLst><a:outerShdw dist=\"76200\" dir=\"0\" blurRad=\"{blurRadius}\">{color}</a:outerShdw></a:effectLst>";
        string preset = roundRectangleAdjustment is int adjustment
            ? $"<a:prstGeom prst=\"roundRect\"><a:avLst><a:gd name=\"adj\" fmla=\"val {adjustment}\"/></a:avLst></a:prstGeom>"
            : $"<a:prstGeom prst=\"{presetName}\"/>";
        string geometry = "<a:xfrm><a:off x=\"914400\" y=\"914400\"/><a:ext cx=\"914400\" cy=\"457200\"/></a:xfrm>" + preset;
        string node = owner == "picture-shadow"
            ? $"<p:pic><p:blipFill><a:blip r:embed=\"image\"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>{geometry}{effect}</p:spPr></p:pic>"
            : $"<p:sp><p:spPr>{geometry}<a:solidFill><a:srgbClr val=\"0000FF\"/></a:solidFill><a:ln><a:noFill/></a:ln>{effect}</p:spPr></p:sp>";
        var entries = new Dictionary<string, byte[]>
        {
            ["[Content_Types].xml"] = TestFixtures.Utf8(PptxTests.BasicContentTypes().Replace("</Types>", "<Default Extension=\"png\" ContentType=\"image/png\"/></Types>", StringComparison.Ordinal)),
            ["_rels/.rels"] = TestFixtures.Utf8(PptxTests.PackageRelationship()),
            ["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship()),
            ["ppt/presentation.xml"] = TestFixtures.Utf8(PptxTests.BasicPresentation()),
            ["ppt/slides/_rels/slide1.xml.rels"] = TestFixtures.Utf8("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"><Relationship Id=\"image\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image\" Target=\"../media/image.png\"/></Relationships>"),
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8($"<p:sld xmlns:p=\"http://schemas.openxmlformats.org/presentationml/2006/main\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\"><p:cSld><p:spTree>{node}</p:spTree></p:cSld></p:sld>"),
            ["ppt/media/image.png"] = TestFixtures.CreateRgbPng(1, 1, [0, 0, 255])
        };
        using var input = TestFixtures.CreateZipPackage(entries);
        using var package = OoxPackage.Open(input, cancellationToken);
        var diagnostics = new List<OoxPdfDiagnostic>();
        var page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, cancellationToken), package, diagnostics.Add, cancellationToken).ToBlockingEnumerable().Single();
        TestAssert.Equal(0, diagnostics.Count);
        return page;
    }

    private static bool HasSamePaint(PdfPage expected, PdfPage actual)
    {
        return expected.Content == actual.Content &&
            expected.ExtGStates.SequenceEqual(actual.ExtGStates) &&
            expected.Images.Count == actual.Images.Count &&
            expected.Images.Zip(actual.Images).All(pair =>
                pair.First.ResourceName == pair.Second.ResourceName &&
                pair.First.Image.HasIdenticalContent(pair.Second.Image));
    }
}
