using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class SvgTextTests
{
    private const string Label = "KEEP THIS LABEL";
    private const string LabelColor = "0.067 0.133 0.2 rg";
    private static string Svg(string contents) =>
        "<svg xmlns=\"http://www.w3.org/2000/svg\" viewBox=\"0 0 400 160\" font-family=\"DejaVu Sans\">" + contents + "</svg>";

    public static void SvgLabelsRetainEveryGlyphInDocxAndPptxPictures()
    {
        string svg = Svg("<rect x=\"5\" y=\"5\" width=\"390\" height=\"150\" fill=\"#cce5ff\"/>" +
            "<g font-size=\"16\"><g font-size=\"150%\">" +
            "<text x=\"20\" y=\"80\" font-size=\"8\" style=\"font-size: inherit\" fill=\"#112233\">" + Label + "</text></g></g>");
        foreach (bool docx in new[] { true, false })
        foreach (bool review in docx ? new[] { false, true } : new[] { false })
        {
            string input = Input(docx, svg);
            var diagnostics = new List<OoxPdfDiagnostic>();
            using OoxPackage package = OoxPackage.Open(input, default);
            var resolver = new PortableRenderingTests.PinnedResolver();
            PdfPage page = docx
                ? new DocxRenderer(resolver, review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final,
                    review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                    .RenderPagesAsync(DocxTests.ReadDocx(input, review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final),
                        diagnostics.Add, default).ToBlockingEnumerable().Single()
                : new PptxRenderer(resolver).RenderPagesAsync(new PptxReader().Read(package, default), package,
                    diagnostics.Add, default).ToBlockingEnumerable().Single();
            TestAssert.Contains("0.8 0.898 1 rg", page.Content);
            TestAssert.Equal(13, LabelPaths(page.Content));
            TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"),
                "Ordinary labels must paint, rather than retain the former unsupported-text warning.");
            Write(page); // The real writer also checks balanced content and declared resources.
        }
    }

    public static void SvgLabelsShareInheritedFontSizeColorAndMeasuredAnchors()
    {
        double[] positions = new double[3];
        int index = 0;
        foreach (string anchor in new[] { "start", "middle", "end" })
        {
            string inherited = Svg("<g font-size=\"20\" fill=\"#112233\"><g font-size=\"150%\"><g font-size=\"inherit\">" +
                "<text x=\"200\" y=\"80\" font-size=\".5em\" text-anchor=\"" + anchor + "\">I</text></g></g></g>");
            var graphics = Paint(inherited);
            TestAssert.Equal(Paint(Svg("<text x=\"200\" y=\"80\" font-size=\"15\" fill=\"#112233\" text-anchor=\"" +
                anchor + "\">I</text>")).ToString(), graphics.ToString());
            Match move = Regex.Match(graphics.ToString(), @"(?m)^([-\d.]+) [-\d.]+ m\r?$");
            TestAssert.True(move.Success, "The label must contain a visible glyph contour.");
            positions[index++] = double.Parse(move.Groups[1].Value, CultureInfo.InvariantCulture);
        }
        var face = new PortableRenderingTests.PinnedResolver().Resolve(new FontRequest("DejaVu Sans"));
        var font = TestAssert.NotNull(FontProgramLoader.LoadAsync(face, default).GetAwaiter().GetResult());
        double width = font.GetAdvanceWidth(font.MapCodePoint('I')) * 15d / font.UnitsPerEm;
        TestAssert.True(Math.Abs(positions[0] - positions[1] - width / 2d) < .002d, "Middle anchors use the measured advance.");
        TestAssert.True(Math.Abs(positions[0] - positions[2] - width) < .002d, "End anchors use the measured advance.");
    }

    public static void SvgInitialFontSizePreservesLocalAndRelativeLabelsInBothFormats()
    {
        const string expected = """
            <text x="12" y="30" font-size="16" fill="#112233">INK</text>
            <text x="12" y="71" font-size="24" fill="#2254b4">NEXT</text>
            <text x="12" y="115" font-size="32" fill="green">STAY</text>
            """;
        const string source = """
            <g font-size="32">
              <text x="12" y="30" font-size="7" fill="#112233"
                    style="font-size:InItIaL !important; font-size:8px">INK</text>
              <g font-size="38" style="font-size:initial">
                <g font-size="150%">
                  <text x="12" y="71" font-size="7" fill="#2254b4" style="font-size:inherit">NEXT</text>
                </g>
              </g>
              <text x="12" y="115" fill="green">STAY</text>
            </g>
            """;
        AssertSvgPaintInBothFormats(Svg(expected), Svg(source), pdf =>
        {
            TestAssert.Equal(3, LabelPaths(pdf));
            TestAssert.Equal(4, LabelPaths(pdf, "0.133 0.329 0.706 rg"));
            TestAssert.Equal(4, LabelPaths(pdf, "0 0.502 0 rg"));
        });
    }

    public static void SvgPercentageLabelPositionsMatchViewportUnits()
    {
        foreach (string frame in new[] { "width=\"300\" height=\"160\" viewBox=\"10 10 150 80\"", "width=\"150\" height=\"80\"" })
        {
            string Picture(string x, string y, string dx, string dy) => $"""
                <svg xmlns="http://www.w3.org/2000/svg" {frame} font-family="DejaVu Sans">
                  <g transform="translate(4 1)">
                    <text x="{x}" y="{y}" font-size="14" fill="#112233">NORTH</text>
                    <text x="45" y="56" dx="{dx}" dy="{dy}" font-size="14" fill="#2254b4">A B</text>
                  </g>
                  <rect x="112" y="62" width="23" height="9" fill="green"/>
                </svg>
                """;

            AssertSvgPaintInBothFormats(Picture("45", "30", "15", "4"),
                Picture("30%", "37.5%", "10%", "5%"), pdf =>
                {
                    TestAssert.Equal(5, LabelPaths(pdf));
                    TestAssert.Equal(2, LabelPaths(pdf, "0.133 0.329 0.706 rg"));
                }, "0 0.502 0 rg");
        }
    }

    public static void SvgFontRelativeLabelPositionsMatchUserUnits()
    {
        const string expected = """
            <g transform="translate(4 1)">
              <text x="40" y="32" font-size="20" fill="#112233">NORTH</text>
              <text x="45" y="60" dx="15" dy="-5" font-size="20" fill="#2254b4">A B</text>
            </g>
            """;
        const string source = """
            <g transform="translate(4 1)" font-size="16">
              <text x="2em" y="32" font-size="125%" fill="#112233">NORTH</text>
              <text x="45" y="3em" dx=".75em" dy="-.25em" font-size="125%" fill="#2254b4">A B</text>
            </g>
            """;
        const string sibling = """<rect x="112" y="72" width="23" height="9" fill="green"/>""";
        AssertSvgPaintInBothFormats(Svg(expected + sibling), Svg(source + sibling), pdf =>
        {
            TestAssert.Equal(5, LabelPaths(pdf));
            TestAssert.Equal(2, LabelPaths(pdf, "0.133 0.329 0.706 rg"));
        }, "0 0.502 0 rg");
    }

    public static void SvgAbsoluteLabelLengthsMatchUserUnits()
    {
        const string expected = """
            <g font-size="16">
              <text x="24" y="48" fill="#112233">NORTH</text>
              <text x="48" y="32" dx="24" dy="-12" font-size="16" fill="#2254b4">A B</text>
            </g>
            """;
        const string source = """
            <g font-size="1pc">
              <text x=".25in" y="1.27CM" fill="#112233">NORTH</text>
              <text x="12.7mm" y="2pc" dx="25.4Q" dy="-.125in" font-size="12pt" fill="#2254b4">A B</text>
            </g>
            """;
        const string sibling = """<rect x="112" y="72" width="23" height="9" fill="green"/>""";
        AssertSvgPaintInBothFormats(Svg(expected + sibling), Svg(source + sibling), pdf =>
        {
            TestAssert.Equal(5, LabelPaths(pdf));
            TestAssert.Equal(2, LabelPaths(pdf, "0.133 0.329 0.706 rg"));
        }, "0 0.502 0 rg");
    }

    public static void SvgLabelTransformsUseThePictureCoordinateSystem()
    {
        const string transform = "matrix(0.965925826 0.258819045 -0.258819045 0.965925826 5 7)";
        string text = "<text x=\"20\" y=\"80\" font-size=\"24\" fill=\"#112233\">I</text>";
        var group = Paint(Svg("<g transform=\"" + transform + "\">" + text + "</g>"));
        var own = Paint(Svg(text.Replace("<text ", "<text transform=\"" + transform + "\" ", StringComparison.Ordinal)));
        TestAssert.Equal(own.ToString(), group.ToString());
        Match matrix = Regex.Match(group.ToString(), @"(?m)^([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) ([-\d.]+) cm\r?$");
        TestAssert.True(matrix.Success, "The SVG transform must reach the glyph coordinate map.");
        double[] expected = [Math.Cos(Math.PI / 12d), -Math.Sin(Math.PI / 12d), Math.Sin(Math.PI / 12d), Math.Cos(Math.PI / 12d), 5d, 153d];
        for (int i = 0; i < expected.Length; i++)
            TestAssert.True(Math.Abs(double.Parse(matrix.Groups[i + 1].Value, CultureInfo.InvariantCulture) - expected[i]) < .000001d,
                $"Glyph/picture matrix component {i} must be {expected[i]:R}; got {matrix.Groups[i + 1].Value}.");
        TestAssert.Contains("0 0 400 160 re", group.ToString());
        TestAssert.Equal(0, group.StateDepth);
        TestAssert.Equal(1, LabelPaths(group.ToString()));
        const string compound = "translate(5 7) rotate(15)";
        TestAssert.Equal(group.ToString(), Paint(Svg("<g transform=\"" + compound + "\">" + text + "</g>")).ToString());
        TestAssert.Equal(group.ToString(), Paint(Svg(text.Replace("<text ", "<text transform=\"" + compound + "\" ", StringComparison.Ordinal))).ToString());
    }

    public static void SvgTransformFormsPreservePicturePlacement()
    {
        const string translation = """transform="translate(160 10)" """;
        const string scale = """transform="scale(3 2)" """;
        const string sibling = """<rect x="1" y="1" width="5" height="5" fill="#0055ff"/>""";
        string Shape(string transform = "") => $"<rect x=\"5\" y=\"10\" width=\"10\" height=\"10\" fill=\"#ff00aa\" {transform}/>";
        string matrix = Shape("""transform="matrix(3 0 0 2 160 10)" """);
        var placements = new (string Name, string Source)[]
        {
            ("list", Shape("""transform="translate(160 10) scale(3 2)" """)),
            ("nested groups", $"<g {translation}><g {scale}>{Shape()}</g></g>"),
            ("group and local", $"<g {translation}>{Shape(scale)}</g>")
        };

        foreach (bool docx in new[] { true, false })
        {
            var resolver = new PortableRenderingTests.PinnedResolver();
            byte[] Render(string source)
            {
                string path = Input(docx, Svg(source + sibling));
                try
                {
                    using var input = File.OpenRead(path);
                    using var output = new MemoryStream();
                    var diagnostics = new List<OoxPdfDiagnostic>();
                    OoxPdfConverter.Convert(input, output, new OoxPdfOptions
                    {
                        InputKind = docx ? OoxPdfInputKind.Docx : OoxPdfInputKind.Pptx,
                        FontResolver = resolver,
                        DiagnosticSink = diagnostics.Add
                    });
                    TestAssert.True(!diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"), "These SVG transforms are supported.");
                    return output.ToArray();
                }
                finally { File.Delete(path); }
            }
            byte[] expected = Render(matrix);
            string pdf = Encoding.ASCII.GetString(expected);
            TestAssert.Contains("1 0 0.667 rg", pdf);
            TestAssert.Contains("0 0.333 1 rg", pdf);
            foreach (var (name, source) in placements)
            {
                TestAssert.True(Render(source).AsSpan().SequenceEqual(expected),
                    $"{(docx ? "DOCX" : "PPTX")}: a transform {name} must preserve the matrix control's full picture and sibling.");
            }
        }
    }

    public static void SvgRootOverflowClipsThePictureViewport()
    {
        const string shape = """<rect x="370" y="70" width="125" height="40" fill="#ff00ff"/>""";
        string Render(string attributes)
        {
            string svg = Svg(shape).Replace("viewBox=", attributes + " viewBox=", StringComparison.Ordinal);
            string path = Input(docx: false, svg);
            try
            {
                using OoxPackage package = OoxPackage.Open(path, default);
                var renderer = new PptxRenderer(new PortableRenderingTests.PinnedResolver());
                return renderer.RenderPagesAsync(new PptxReader().Read(package, default), package, null, default)
                    .ToBlockingEnumerable().Single().Content;
            }
            finally { File.Delete(path); }
        }

        string visible = Render("overflow=\"hidden\" style=\"overflow: visible\"");
        string clipped = Render("overflow=\"hidden\"");
        string[] visibleLines = visible.Split('\n');
        string clip = clipped.Split('\n').SingleOrDefault(line =>
            line.TrimEnd().EndsWith(" re W n", StringComparison.Ordinal) && !visibleLines.Contains(line)) ?? "";
        int clipIndex = clipped.IndexOf(clip, StringComparison.Ordinal);
        int paintIndex = clipped.IndexOf("1 0 1 rg", StringComparison.Ordinal);
        TestAssert.True(clip.Length > 0 && paintIndex > clipIndex, "The image viewport must clip authored geometry before it paints.");
        TestAssert.Equal(visible, clipped.Remove(clipIndex, clip.Length + 1));
        TestAssert.Equal(clipped, Render("overflow=\"visible\" style=\"overflow: scroll\""));
        TestAssert.Equal(visible, Render(""));
    }

    public static void PptxSvgVisibleOverflowSurvivesContainerOpacity()
    {
        const string rect = """<rect x="370" y="70" width="125" height="40" fill="#ff00ff"/>""";
        const string grouped = """<g opacity=".5">""" + rect + "</g>";
        const string viewportClip = "72 288 240 180 re W n";
        const double left = 294, right = 369, bottom = 344.25, top = 389.25;

        PdfPage direct = Render("visible", rect.Replace("/>", """ fill-opacity=".5"/>""", StringComparison.Ordinal));
        PdfPage visible = Render("visible", grouped);
        PdfPage hidden = Render("hidden", grouped);
        PdfTransparencyGroupResource visibleResource = visible.Groups.Single();
        PdfTransparencyGroupResource hiddenResource = hidden.Groups.Single();
        PdfRectangle bounds = visibleResource.Group.Bounds;

        TestAssert.Equal(0, direct.Groups.Count);
        TestAssert.Equal(Fill(direct.Content), Fill(visibleResource.Group.Content));
        TestAssert.Equal(Fill(visibleResource.Group.Content), Fill(hiddenResource.Group.Content));
        TestAssert.Contains(FormattableString.Invariant($"{right} {bottom} l"), Fill(visibleResource.Group.Content));
        TestAssert.True(direct.ExtGStates.Any(state => state.FillAlpha == .5 && state.StrokeAlpha == 1),
            "The equivalent direct fill must paint with half opacity.");
        TestAssert.True(visible.ExtGStates.Any(state => state.FillAlpha == .5 && state.StrokeAlpha == .5),
            "The grouped fill must isolate its half opacity at the page invocation.");

        TestAssert.True(bounds.X <= left && bounds.X + bounds.Width >= right &&
            bounds.Y <= bottom && bounds.Y + bounds.Height >= top,
            "The transparency Form must contain the entire authored fill when SVG overflow is visible.");
        TestAssert.DoesNotContain(viewportClip, direct.Content);
        TestAssert.DoesNotContain(viewportClip, visible.Content);
        TestAssert.Contains($"/{visibleResource.ResourceName} Do", visible.Content);
        TestAssert.Equal(new PdfRectangle(72, 288, 240, 180), hiddenResource.Group.Bounds);
        int clip = hidden.Content.IndexOf(viewportClip, StringComparison.Ordinal);
        int draw = hidden.Content.IndexOf($"/{hiddenResource.ResourceName} Do", StringComparison.Ordinal);
        TestAssert.True(clip >= 0 && clip < draw, "Hidden overflow must clip the same fill before invoking its Form.");

        static string Fill(string content) => Regex.Match(content, @"(?m)^1 0 1 rg\r?\n[\s\S]+?^f\r?$").Value;

        static PdfPage Render(string overflow, string contents)
        {
            string svg = Svg(contents).Replace("viewBox=", $"overflow=\"{overflow}\" viewBox=", StringComparison.Ordinal);
            string path = Input(docx: false, svg);
            try
            {
                using OoxPackage package = OoxPackage.Open(path, default);
                var diagnostics = new List<OoxPdfDiagnostic>();
                var renderer = new PptxRenderer(new PortableRenderingTests.PinnedResolver());
                PdfPage page = renderer.RenderPagesAsync(new PptxReader().Read(package, default), package, diagnostics.Add, default)
                    .ToBlockingEnumerable().Single();
                TestAssert.True(!diagnostics.Any(diagnostic => diagnostic.Id is "SVG_UNSUPPORTED_CONTENT" or "PPTX_NODE_RENDER_FAILED"),
                    "The authored overflow and opacity must use native SVG paint.");
                return page;
            }
            finally { File.Delete(path); }
        }
    }

    public static void SvgGradientTransformListsMatchExplicitMatrices()
    {
        foreach (var (gradient, geometry) in new[]
        {
            ("linearGradient", """x1="0" y1="0" x2="60" y2="0" """),
            ("radialGradient", """cx="15" cy="30" r="20" """)
        })
        {
            string Definition(string transform) => Svg($"""
                <defs><{gradient} id="g" gradientUnits="userSpaceOnUse" {geometry} gradientTransform="{transform}">
                  <stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/>
                </{gradient}></defs>
                <rect width="250" height="130" fill="url(#g)"/>
                """);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var expected = Paint(Definition("matrix(2 0 0 2 40 10)"), diagnostics);
            var actual = Paint(Definition("translate(40 10) scale(2)"), diagnostics);
            TestAssert.Equal(0, diagnostics.Count);
            TestAssert.True(expected.Shadings.Count > 0 || expected.ToString().Contains(" rg", StringComparison.Ordinal),
                "The reference must paint gradient colors or publish a shading.");
            AssertEquivalentSvgPaint(expected, actual, gradient);
            TestAssert.True(expected.Shadings.Select(resource => resource.Shading.ResourceKey)
                .SequenceEqual(actual.Shadings.Select(resource => resource.Shading.ResourceKey)),
                $"{gradient}: native shading coordinates follow the same transform order as sampled paint.");
        }
    }

    public static void SvgBoundingBoxLinearFillFollowsTheShapeTransform()
    {
        const string box = """x1="0" x2="1" y1="0" y2="0" """;
        const string user = """x1="5" x2="35" y1="10" y2="10" """;
        foreach (string transform in new[]
        {
            "matrix(0 1 -1 0 75 5)", "translate(75 5) rotate(90)", "matrix(-1 0 0 1 70 0)"
        })
        {
            string Definition(string units, string geometry) => Svg($"""
                <defs><linearGradient id="g" gradientUnits="{units}" {geometry}>
                  <stop offset="0" stop-color="red"/><stop offset=".5" stop-color="red"/>
                  <stop offset=".5" stop-color="blue"/><stop offset="1" stop-color="blue"/>
                </linearGradient></defs>
                <rect x="5" y="10" width="30" height="30" transform="{transform}" fill="url(#g)"/>
                """);
            var diagnostics = new List<OoxPdfDiagnostic>();
            var expected = Paint(Definition("userSpaceOnUse", user), diagnostics);
            var actual = Paint(Definition("objectBoundingBox", box), diagnostics);
            TestAssert.Equal(0, diagnostics.Count);
            TestAssert.Contains("1 0 0 rg", expected.ToString());
            TestAssert.Contains("0 0 1 rg", expected.ToString());
            AssertEquivalentSvgPaint(expected, actual, transform);
        }
    }

    public static void SvgBezierGradientBoundsMatchExplicitUserCoordinates()
    {
        const string arch = "M10 70 C30 -10 70 -10 90 70 L90 90 H10 Z";
        const string asymmetric = "M10 80 C30 53 70 53 90 161 L90 180 H10 Z";
        const string boxLinear = """x1=".5" x2=".5" y1="0" y2="1" """;
        const string userLinear = """x1="50" x2="50" y1="10" y2="90" """;
        foreach (var (path, kind, box, user, paint) in new[]
        {
            // The arch reaches its upper edge at t=.5. The asymmetric curve
            // has a quadratic derivative and reaches its upper edge at t=1/3.
            (arch, "linearGradient", boxLinear, userLinear, """fill="url(#g)" """),
            (asymmetric, "linearGradient", boxLinear, """x1="50" x2="50" y1="65" y2="180" """, """fill="url(#g)" """),
            (arch, "radialGradient", """cx=".5" cy=".5" r=".5" """, """cx="50" cy="50" r="40" """, """fill="url(#g)" """),
            (arch, "linearGradient", boxLinear, userLinear, """fill="none" stroke="url(#g)" stroke-width="6" """)
        })
        {
            string Definition(string units, string geometry) => Svg($"""
                <defs><{kind} id="g" gradientUnits="{units}" {geometry}>
                  <stop offset="0" stop-color="red"/><stop offset="1" stop-color="blue"/>
                </{kind}></defs>
                <path d="{path}" {paint}/>
                """);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfGraphicsBuilder expected = Paint(Definition("userSpaceOnUse", user), diagnostics);
            PdfGraphicsBuilder actual = Paint(Definition("objectBoundingBox", box), diagnostics);
            TestAssert.Equal(0, diagnostics.Count);
            TestAssert.Contains(" c", actual.ToString());
            TestAssert.True(actual.Shadings.Count > 0 || actual.ShadingPatterns.Count > 0 ||
                actual.ToString().Contains(" rg", StringComparison.Ordinal), "The path must paint its gradient.");
            AssertEquivalentSvgPaint(expected, actual, $"{kind} {paint}");
            TestAssert.True(expected.Shadings.Select(resource => resource.Shading.ResourceKey)
                .SequenceEqual(actual.Shadings.Select(resource => resource.Shading.ResourceKey)),
                "Matching curve extents must publish the same shading coordinates.");
            TestAssert.True(expected.ShadingPatterns.Select(resource => resource.Pattern.ResourceKey)
                .SequenceEqual(actual.ShadingPatterns.Select(resource => resource.Pattern.ResourceKey)),
                "Matching curve extents must publish the same pattern projection.");
        }
    }

    public static void SvgLabelOpacityGroupsRemainVectorOnlyAndKeepUnsupportedSiblingsExplicit()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var graphics = Paint(Svg("<rect width=\"400\" height=\"160\" fill=\"#cce5ff\"/>" +
            "<g opacity=\"0.5\"><text x=\"20\" y=\"80\" fill=\"#112233\">I</text></g>" +
            "<text>Before <tspan dx=\"10\">unsupported positioned text</tspan></text><text fill=\"url(#missing)\">unsupported gradient</text>"), diagnostics);
        TestAssert.Equal(1, graphics.Groups.Count);
        TestAssert.Equal(1, LabelPaths(graphics.Groups[0].Group.Content));
        TestAssert.True(!graphics.Groups[0].Group.Content.Contains(" BT", StringComparison.Ordinal) &&
            !graphics.Groups[0].Group.Content.Contains(" Tf", StringComparison.Ordinal), "Isolated labels borrow paths without unbound fonts.");
        TestAssert.True(diagnostics.Any(d => d.Fallback == "Partial" && d.Message.Contains("2 unsupported text elements", StringComparison.Ordinal)),
            "Unsupported text features must not be declared supported because a sibling label painted.");
        TestAssert.True(diagnostics.Any(d => d.Message.Contains("tspan", StringComparison.Ordinal)), "Positioned spans retain their diagnostic.");
        TestAssert.Equal(0, graphics.UsedFontResourceNames.Count);
        Write(Page(graphics));
    }

    public static void SvgLabelsShareFractionalOpacityAcrossOnePaintScope()
    {
        static string Text(string content, string attributes = "") =>
            $"""<text x="120" y="80" text-anchor="middle" fill="#112233" {attributes}>{content}</text>""";
        static string Picture(string content) => Svg(content + """<rect x="155" y="90" width="20" height="10" fill="lime"/>""");
        static string Group(string content, string opacity) => $"""<g opacity="{opacity}">{content}</g>""";

        const string label = "AX<tspan>IS</tspan> LABEL";
        const string half = """<tspan style="opacity:50% !important;opacity:1">AX<tspan>IS</tspan> LABEL</tspan>""";
        AssertSvgPaintInBothFormats(Picture(Group(Text(label), ".5")), Picture(Text(half)),
            pdf => TestAssert.Equal(9, LabelPaths(pdf)), "/ca 0.5 /CA 0.5", "0 1 0 rg");
        const string translucentFill = "fill-opacity=\".75\"";
        AssertSvgPaintInBothFormats(Picture(Group(Text(label, translucentFill), ".25")),
            [Picture(Text($"""<tspan opacity=".5">{half}</tspan>""", translucentFill)),
             Picture(Text(half, translucentFill + " opacity=\".5\""))],
            pdf => TestAssert.Equal(9, LabelPaths(pdf)), "/ca 0.25 /CA 0.25", "/ca 0.75 /CA 1");

        const string hiddenPrefix = """<tspan opacity="0">AX</tspan>""";
        AssertSvgPaintInBothFormats(Picture(Group(Text(hiddenPrefix + "IS LABEL"), ".5")),
            Picture(Text(hiddenPrefix + """<tspan opacity=".5">IS LABEL</tspan>""")),
            pdf => TestAssert.Equal(7, LabelPaths(pdf)), "/ca 0.5 /CA 0.5", "0 1 0 rg");

        foreach (string split in new[]
        {
            """<tspan opacity=".5">AX</tspan>IS LABEL""",
            """<tspan opacity=".5">AX</tspan><tspan opacity=".5">IS LABEL</tspan>""",
            """<tspan opacity="invalid">AXIS LABEL</tspan>"""
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfGraphicsBuilder graphics = Paint(Picture(Text(split)), diagnostics);
            TestAssert.Equal(0, graphics.Groups.Count);
            TestAssert.DoesNotContain(LabelColor, graphics.ToString());
            TestAssert.Contains("0 1 0 rg", graphics.ToString());
            TestAssert.True(diagnostics.Any(d => d.Message == "SVG picture omits 1 unsupported text element."),
                "Split or invalid opacity keeps the unsupported label diagnostic.");
        }
    }

    public static void SvgLabelsPreserveWhitespaceAndDoNotRevealHiddenText()
    {
        string Text(string value, string extra = "") => Svg("<text x=\"20\" y=\"80\" fill=\"#112233\" " + extra + ">" + value + "</text>");
        TestAssert.Equal(Paint(Text("AB")).ToString(), Paint(Text("A\nB")).ToString());
        TestAssert.Equal(Paint(Text("A B", "xml:space=\"preserve\"")).ToString(), Paint(Text("A\nB", "xml:space=\"preserve\"")).ToString());
        string SpacedLabel(string value, string space = "") => Svg($"""
            <text x="120" y="80" text-anchor="middle" fill="#112233" {space}>{value}</text>
            <rect x="120" y="90" width="20" height="10" fill="lime"/>
            """);
        const string preserve = "xml:space=\"preserve\"";
        const string spaced = "&#160;AB&#160;&#160;";
        var preserved = SpacedLabel(spaced, preserve);
        AssertSvgPaintInBothFormats(preserved,
            [SpacedLabel("  &#160;A<tspan xml:space=\"default\">B</tspan>&#160;&#160;  "),
             SpacedLabel("&#160;A<tspan xml:space=\"preserve\">B</tspan>&#160;&#160;", preserve)],
            pdf => TestAssert.Equal(2, LabelPaths(pdf)), "0 1 0 rg");
        TestAssert.True(Paint(preserved).ToString() != Paint(SpacedLabel("AB")).ToString(),
            "Asymmetric no-break spaces move the centered glyphs.");
        foreach (string hidden in new[] { "display=\"none\"", "visibility=\"hidden\"", "opacity=\"0\"" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var graphics = Paint(Svg("<g " + hidden + "><text><tspan>HIDDEN</tspan></text></g>"), diagnostics);
            TestAssert.Equal(0, Regex.Matches(graphics.ToString(), @"(?m)^f\r?$").Count);
            TestAssert.Equal(0, diagnostics.Count);
        }
    }

    public static void SvgLabelsKeepTextAcrossPlainAndMetadataSpans()
    {
        string Picture(string name, string initials) => Svg($"""
            <text x="20" y="45" font-size="20" fill="#112233">{name}</text>
            <text x="20" y="80" font-size="20" fill="#114499">{initials}</text>
            <rect x="120" y="90" width="20" height="10" fill="lime"/>
            """);
        AssertSvgPaintInBothFormats(Picture("NORTH", "A B"),
            [Picture("""NO<tspan id="direction" xml:space="default">R<tspan>T</tspan></tspan>H""",
                """A <tspan class="caption" data-key="initials" role="presentation" aria-hidden="true"> B</tspan>"""),
             Picture("""NO<tspan display="block">RT</tspan>H""",
                """A<tspan display="none" style="display:inline !important;display:none"> B</tspan>"""),
             Picture("""NO<tspan display="none" x="100"><tspan display="inline">HIDDEN</tspan></tspan>RTH""",
                """A<tspan display="inline" style="display:none !important;display:inline">WRONG</tspan> B""")], pdf =>
            {
                TestAssert.Equal(5, LabelPaths(pdf));
                TestAssert.Equal(2, LabelPaths(pdf, "0.067 0.267 0.6 rg"));
            }, "0 1 0 rg");
    }

    public static void SvgTextChildrenKeepMixedWhitespacePolicies()
    {
        string Picture(string north, string edge, string inner, string northSpace = "default", string edgeSpace = "default") => Svg($"""
            <text x="95" y="32" xml:space="{northSpace}" text-anchor="middle" font-size="20" fill="#112233">{north}</text>
            <text x="95" y="64" xml:space="{edgeSpace}" text-anchor="middle" font-size="20" fill="#114499">{edge}</text>
            <text x="95" y="96" xml:space="preserve" text-anchor="middle" font-size="20" fill="#6a3caa">{inner}</text>
            <rect x="120" y="118" width="20" height="10" fill="lime"/>
            """);
        const string north = """N <tspan xml:space="preserve">  OR  <tspan display="none" x="200">INVISIBLE</tspan></tspan> TH""";
        const string edge = """ <tspan xml:space="preserve">  EDGE  </tspan> """;
        const string inner = """<tspan xml:space="default">  EDGE  </tspan>""";
        string control = Picture("N   OR   TH", "  EDGE  ", "EDGE", "preserve", "preserve");
        AssertSvgPaintInBothFormats(control, Picture(north, edge, inner), pdf =>
        {
            TestAssert.Equal(5, LabelPaths(pdf));
            TestAssert.Equal(4, LabelPaths(pdf, "0.067 0.267 0.6 rg"));
            TestAssert.Equal(4, LabelPaths(pdf, "0.416 0.235 0.667 rg"));
        }, "0 1 0 rg");

        var diagnostics = new List<OoxPdfDiagnostic>();
        var hiddenControl = Paint(Picture("""N   <tspan visibility="hidden">OR</tspan>   TH""", "  EDGE  ", "EDGE", "preserve", "preserve"));
        var hidden = Paint(Picture("""N <tspan xml:space="preserve">  <tspan visibility="hidden">OR</tspan>  </tspan> TH""", edge, inner), diagnostics);
        AssertEquivalentSvgPaint(hiddenControl, hidden, "Hidden glyphs retain their advances through changes in whitespace policy.");
        TestAssert.Equal(3, LabelPaths(hidden.ToString()));
        TestAssert.Equal(0, diagnostics.Count);
    }

    public static void SvgCssWhitespaceKeepsSingleLineTextAndAdvances()
    {
        static string Picture(string content, string label = "", string group = "") => Svg($"""
            <g {group}><text x="145" y="80" text-anchor="end" font-size="20" fill="#112233" {label}>{content}</text></g>
            <rect x="155" y="90" width="20" height="10" fill="lime"/>
            """);
        static void CheckLabel(string pdf) => TestAssert.Equal(9, LabelPaths(pdf));

        string collapsed = Picture("North Star");
        AssertSvgPaintInBothFormats(collapsed,
            [Picture("""North<tspan style="white-space:normal">   Star</tspan>"""),
             Picture("  North\n  Star  ", """xml:space="preserve" white-space="pre" style="white-space:normal !important;white-space:pre" """),
             Picture("""North<tspan style="white-space:initial">   Star  </tspan>""", group: """style="white-space:pre" """)],
            CheckLabel, "0 1 0 rg");

        string spaced = Picture("North   Star", """xml:space="preserve" """);
        AssertSvgPaintInBothFormats(spaced,
            [Picture("North   Star", """style="white-space:pre" """),
             Picture("""North<tspan xml:space="default" style="white-space:inherit">   Star</tspan>""",
                 group: """white-space="pre-wrap" """),
             Picture("""North<tspan style="white-space:break-spaces">   Star</tspan>""")],
            CheckLabel, "0 1 0 rg");
        TestAssert.True(Paint(collapsed).ToString() != Paint(spaced).ToString(),
            "The authored spaces must change the end-anchored label's glyph positions.");

        string preLine = Picture("North\t  Star", """style="white-space:pre-line" """);
        TestAssert.Equal(Paint(collapsed).ToString(), Paint(preLine).ToString());
        foreach (var (value, style) in new[]
        {
            ("North\nStar", "pre"),
            ("North\nStar", "pre-line"),
            ("North\tStar", "pre")
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture(value, $"""style="white-space:{style}" """), diagnostics).ToString();
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.True(!paint.Contains(LabelColor, StringComparison.Ordinal),
                "Unsupported preserved lines and tabs must not produce incorrectly positioned glyphs.");
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"),
                "A label requiring forced lines or tab stops must report its fallback.");
        }
    }

    public static void SvgPlainSpansShareTheAnchorOfTheFirstPositionedCharacter()
    {
        static string Picture(string content, string anchor) => Svg($"""
            <text x="145" y="80" text-anchor="{anchor}" font-size="20" fill="#112233">{content}</text>
            <rect x="155" y="90" width="20" height="10" fill="lime"/>
            """);
        static void CheckLabel(string pdf) => TestAssert.Equal(9, LabelPaths(pdf));
        const string label = "North Star";

        string middle = Picture(label, "middle");
        AssertSvgPaintInBothFormats(middle,
            [Picture("""North <tspan text-anchor="middle">Star</tspan>""", "middle"),
             Picture("""North <tspan style="text-anchor:end">Star</tspan>""", "middle")],
            CheckLabel, "0 1 0 rg");

        string end = Picture(label, "end");
        AssertSvgPaintInBothFormats(end,
            [Picture("""  <tspan text-anchor="start" style="text-anchor:end">North</tspan> Star""", "middle"),
             Picture("""<tspan text-anchor="end"><tspan style="text-anchor:inherit">North</tspan></tspan> Star""", "middle"),
             Picture("""<tspan text-anchor="start">&#173;</tspan><tspan text-anchor="end">North</tspan> Star""", "middle")],
            CheckLabel, "0 1 0 rg");
        TestAssert.True(Paint(middle).ToString() != Paint(end).ToString(),
            "The middle and end controls must place their complete labels at different coordinates.");

        var diagnostics = new List<OoxPdfDiagnostic>();
        string positioned = Paint(Picture("""North <tspan x="140" text-anchor="end">Star</tspan>""", "middle"),
            diagnostics).ToString();
        TestAssert.Contains("0 1 0 rg", positioned);
        TestAssert.True(!positioned.Contains(LabelColor, StringComparison.Ordinal) &&
            diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT"), "Explicit span positions still require separate chunks.");
    }

    public static void SvgTextChildrenCanRepeatTheLabelLanguage()
    {
        static string Picture(string owner, string span) => Svg($"""
            <g {owner}>
              <text x="100" y="80" text-anchor="middle" font-size="24" fill="#112233">LA<tspan {span}>B</tspan>EL</text>
            </g>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);
        const string xmlEnglish = "xml:lang=\"en-US\"";
        AssertSvgPaintInBothFormats(Picture(xmlEnglish, ""),
            [Picture(xmlEnglish, xmlEnglish), Picture("lang=\"en-US\"", "lang=\"EN-us\""),
             Picture(xmlEnglish, "lang=\"en-us\" " + xmlEnglish)],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        foreach (string change in new[] { "lang=\"tr\"", "xml:lang=\"\"" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture(xmlEnglish, change), diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Fallback == "Partial" &&
                d.Message.Contains("unsupported text element", StringComparison.Ordinal)), "A change in language keeps the existing fallback.");
        }
    }

    public static void SvgTextChildrenKeepInitialFontDefaults()
    {
        static string Picture(string span, string labelFont = """font-family="serif" """) => Svg($"""
            <text x="60" y="80" font-size="24" fill="#112233" {labelFont}>LA<tspan {span}>B</tspan>EL</text>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);

        AssertSvgPaintInBothFormats(Picture(""),
            [Picture("""style="font-style:initial" """), Picture("""font-weight="initial" """),
             Picture("""font-family="initial" """),
             Picture("""font-style="italic" font-weight="bold" style="font-style: InItIaL; font-weight: initial" """)],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        foreach (var (span, font) in new[]
        {
            ("""style="font-style:initial" """, """font-style="italic" """),
            ("""font-weight="initial" """, """font-weight="bold" """),
            ("""font-family="initial" """, """font-family="DejaVu Sans" """)
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture(span, font), diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Fallback == "Partial" &&
                d.Message.Contains("unsupported text element", StringComparison.Ordinal)), "A mixed face retains the existing fallback.");
        }
    }

    public static void SvgLabelsKeepEquivalentNumericFontWeights()
    {
        static string Picture(string weight, string span = "") => Svg($"""
            <text x="60" y="80" font-family="DejaVu Sans" font-size="24" font-weight="{weight}" fill="#112233">LA<tspan {span}>B</tspan>EL</text>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);

        AssertSvgPaintInBothFormats(Picture("normal"),
            [Picture("400.0"), Picture("normal", """style="font-weight:400.000" """), Picture("4.0e+2")],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");
        // The pinned portable resolver supplies regular outlines for all requests.
        // Compare bold admission at the SVG painter without its substitution diagnostic.
        PdfGraphicsBuilder bold = Paint(Picture("bold"));
        TestAssert.Equal(5, LabelPaths(bold.ToString()));
        AssertEquivalentSvgPaint(bold, Paint(Picture("700.0")), "An integer-equivalent weight keeps the bold label.");
        AssertEquivalentSvgPaint(bold, Paint(Picture("bold", """font-weight="700.000" """)),
            "A span with the same numeric weight keeps the complete bold label.");
        AssertEquivalentSvgPaint(bold, Paint(Picture("bolder")),
            "A label with the default parent weight resolves bolder to 700.");

        static string WithWeightOwners(string group, string text, string span) => Svg($"""
            <g style="font-weight:{group}">
              <text x="60" y="80" font-family="DejaVu Sans" font-size="24" font-weight="{text}" fill="#112233"><tspan style="font-weight:{span}">LABEL</tspan></text>
            </g>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);
        AssertSvgPaintInBothFormats(WithWeightOwners("700", "700", "400"),
            [WithWeightOwners("bolder", "inherit", "lighter"), WithWeightOwners("700", "inherit", "lighter"),
             WithWeightOwners("300", "bolder", "inherit")],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        foreach (string rejected in new[] { "700.", "700.5", "700%", "901", "NaN" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture(rejected), diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Message.Contains("unsupported text element", StringComparison.Ordinal)),
                $"Unsupported weight '{rejected}' should keep the omission diagnostic.");
        }
    }

    public static void SvgLabelsKeepEquivalentFontFamilyLists()
    {
        static string Picture(string label) => Svg($"""
            <text x="60" y="80" font-family="DejaVu Sans, serif" font-size="24" fill="#112233">{label}</text>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);

        AssertSvgPaintInBothFormats(Picture("LABEL"),
            [Picture("""LA<tspan font-family="'DejaVu Sans',serif">B</tspan>EL"""),
             Picture("""<tspan style="font-family:DejaVu   Sans , serif">LA</tspan>BEL""")],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        foreach (string families in new[] { "DejaVu Sans,monospace", "DejaVu Sans,'serif'", "serif,DejaVu Sans", "'DejaVu  Sans',serif" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture($"""LA<tspan font-family="{families}">B</tspan>EL"""), diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic.Message.Contains("unsupported text element", StringComparison.Ordinal)),
                $"A different family list '{families}' must retain the fallback.");
        }
    }

    public static void SvgTextChildrenKeepInheritedFontAndFill()
    {
        string Picture(string north, string south, string northAttributes = "") => Svg($"""
            <text x="95" y="45" text-anchor="middle" font-size="20" fill="currentColor" color="#112233" {northAttributes}>{north}</text>
            <text x="20" y="80" xml:space="preserve" font-size="20" fill="#114499" fill-opacity=".75">{south}</text>
            <rect id="marker" x="120" y="90" width="20" height="10" fill="lime"/>
            """);
        const string plainSouth = "&#160;SOUTH";
        const string northSpan = """NO<tspan font-family="inherit" font-size="unset" color="inherit" fill="inherit">RT</tspan>H""";
        const string southSpan = """&#160;SO<tspan fill="red" style="FILL:inherit !important;fill:lime;fill-opacity:unset;font-size:inherit">UT</tspan>H""";
        const string sameSizeNorth = """NO<tspan font-size="20px"><tspan style="font-size:1em">RT</tspan></tspan>H""";
        const string sameSizeSouth = """&#160;SO<tspan font-size="11" style="font-size:100% !important;font-size:120%">UT</tspan>H""";
        const string sameFillNorth = """NO<tspan fill="rgb(17,34,51)"><tspan fill="currentColor">RT</tspan></tspan>H""";
        const string sameFillSouth = """&#160;SO<tspan fill="red" style="fill:#114499 !important;fill:lime">UT</tspan>H""";
        const string sameTypefaceNorth = """NO<tspan font-family="dejavu sans" font-style="normal">RT</tspan>H""";
        const string sameTypefaceSouth = """&#160;SO<tspan font-weight="900" style="font-weight:400 !important;font-weight:bold">UT</tspan>H""";
        const string sameOpacityNorth = """NO<tspan fill-opacity="initial"><tspan fill-opacity="100%">RT</tspan></tspan>H""";
        const string sameOpacitySouth = """&#160;SO<tspan fill-opacity=".2" style="fill-opacity:75% !important;fill-opacity:.3">UT</tspan>H""";
        const string sameColorNorth = """NO<tspan color="red" style="color:rgb(17,34,51) !important;color:green">RT</tspan>H""";
        const string literalColorNorth = """NO<tspan color="green" fill="#112233"><tspan color="blue">RT</tspan></tspan>H""";
        const string literalColorSouth = """&#160;SO<tspan color="red">UT</tspan>H""";
        const string restoredFillNorth = """NO<tspan fill="red" color="green"><tspan fill="currentColor" color="#112233">RT</tspan></tspan>H""";
        const string restoredOpacitySouth = """&#160;SO<tspan fill-opacity=".25"><tspan style="fill-opacity:75%">UT</tspan></tspan>H""";
        const string neutralSpacingNorth = """NO<tspan letter-spacing="0em">RT</tspan>H""";
        const string neutralSpacingSouth = """&#160;SO<tspan word-spacing="2px" style="word-spacing:0.0pt !important;word-spacing:3px">UT</tspan>H""";
        const string neutralTypographyNorth = """NO<tspan style="font-variant:normal;text-decoration:none"><tspan font-stretch="normal">RT</tspan></tspan>H""";
        const string normalWidthSpan = """NO<tspan font-stretch="condensed" style="font-stretch:100% !important">RT</tspan>H""";
        const string neutralDirectionNorth = """NO<tspan direction="ltr" unicode-bidi="normal">RT</tspan>H""";
        const string neutralWritingSouth = """&#160;SO<tspan writing-mode="vertical-rl" style="writing-mode:horizontal-tb !important;writing-mode:vertical-lr">UT</tspan>H""";
        const string neutralBaselineNorth = """NO<tspan style="dominant-baseline:alphabetic;alignment-baseline:baseline"><tspan baseline-shift="0%">RT</tspan></tspan>H""";
        const string noStrokeNorth = """NO<tspan stroke="none">RT</tspan>H""";
        const string noStrokeSouth = """&#160;SO<tspan stroke="red" style="stroke-opacity:0% !important;stroke-opacity:.3">UT</tspan>H""";
        const string zeroWidthNorth = """NO<tspan stroke="red"><tspan stroke="blue">RT</tspan></tspan>H""";
        const string resetStrokeNorth = """<tspan stroke="none">NORTH</tspan>""";
        const string nestedResetNorth = """<tspan stroke="red"><tspan stroke-width="0">NORTH</tspan></tspan>""";
        const string inactiveStrokeStyle = """NO<tspan style="paint-order:stroke fill;stroke-linecap:round;stroke-dasharray:2 1">RT</tspan>H""";
        string control = Picture("NORTH", plainSouth);
        AssertSvgPaintInBothFormats(control,
            [Picture(northSpan, southSpan), Picture(sameSizeNorth, sameSizeSouth),
                Picture(sameFillNorth, sameFillSouth), Picture(sameTypefaceNorth, sameTypefaceSouth),
                Picture(sameOpacityNorth, sameOpacitySouth),
                Picture(sameColorNorth, literalColorSouth), Picture(literalColorNorth, plainSouth),
                Picture(restoredFillNorth, restoredOpacitySouth),
                Picture(neutralSpacingNorth, neutralSpacingSouth, """style="letter-spacing:0mm;word-spacing:0em;baseline-shift:0pt" """),
                Picture(neutralTypographyNorth, plainSouth),
                Picture(normalWidthSpan, plainSouth, """font-stretch="100.0%" """),
                Picture(neutralDirectionNorth, neutralWritingSouth), Picture(neutralBaselineNorth, plainSouth),
                Picture(noStrokeNorth, noStrokeSouth), Picture(zeroWidthNorth, plainSouth, """stroke-width="0" """),
                Picture(resetStrokeNorth, plainSouth, """stroke="red" """),
                Picture(nestedResetNorth, plainSouth), Picture(inactiveStrokeStyle, plainSouth)], pdf =>
        {
            TestAssert.Equal(5, LabelPaths(pdf));
            TestAssert.Equal(5, LabelPaths(pdf, "0.067 0.267 0.6 rg"));
        }, "0 1 0 rg");

        var diagnostics = new List<OoxPdfDiagnostic>();
        string link = northSpan.Replace("<tspan ", """<a href="#marker" """, StringComparison.Ordinal)
            .Replace("</tspan>", "</a>", StringComparison.Ordinal);
        AssertEquivalentSvgPaint(Paint(control), Paint(Picture(link, southSpan), diagnostics),
            "A link uses the same inherited glyph paint as a span.");
        TestAssert.Contains("unsupported a element", diagnostics.Single().Message);

        foreach (var (attribute, parent) in new[]
        {
            ("""fill="inherit" style="fill:red" """, ""),
            ("""fill="rgba(17,34,51,.5)" """, ""),
            ("""color="red" """, ""),
            ("""color="red" """, """style="color:transparent;fill:#112233" stroke="currentColor" """),
            ("""fill-opacity="50%" """, ""),
            ("""fill-opacity="initial" """, """fill-opacity=".5" """),
            ("""fill-opacity="NaN" """, ""),
            ("""stroke="red" """, ""),
            ("""stroke="none" """, """stroke="red" """),
            ("""stroke-opacity="1" """, """stroke="red" stroke-opacity="0" """),
            ("""opacity="inherit" """, """opacity=".5" """),
            ("""opacity=".5" """, ""),
            ("""opacity="NaN" """, ""),
            ("""font-size="2em" """, ""),
            ("""font-size="initial" """, ""),
            ("""font-family="monospace" """, ""),
            ("""font-weight="700" """, ""),
            ("""font-style="italic" """, ""),
            ("""letter-spacing="1px" """, ""),
            ("""word-spacing="1px" """, ""),
            ("""font-variant="small-caps" """, ""),
            ("""font-stretch="condensed" """, ""),
            ("""font-stretch="75%" """, ""),
            ("""font-stretch="100 %" """, ""),
            ("""text-decoration="underline" """, ""),
            ("""direction="rtl" """, ""),
            ("""unicode-bidi="bidi-override" """, ""),
            ("""writing-mode="vertical-rl" """, ""),
            ("""dominant-baseline="central" """, ""),
            ("""alignment-baseline="hanging" """, ""),
            ("""baseline-shift="4pt" """, ""),
        })
        {
            diagnostics.Clear();
            var fallback = Paint(Picture($"""NO<tspan {attribute}>RT</tspan>H""", plainSouth, parent), diagnostics);
            TestAssert.DoesNotContain(LabelColor, fallback.ToString());
            TestAssert.Equal(5, LabelPaths(fallback.ToString(), "0.067 0.267 0.6 rg"));
            TestAssert.True(diagnostics.Any(d => d.Message.Contains("unsupported text element", StringComparison.Ordinal)),
                "A local typeface, size or paint change retains the diagnosed fallback.");
        }
    }

    public static void SvgLabelsUseFillFromVisibleGlyphOwners()
    {
        string Picture(string text, string paint = """fill="#112233" """, string space = "") => Svg($"""
            <defs>
              <linearGradient id="unused"><stop stop-color="red"/><stop offset="1" stop-color="orange"/></linearGradient>
              <linearGradient id="transparent-fill"><stop stop-color="red" stop-opacity="0"/><stop offset="1" stop-color="orange" stop-opacity="0"/></linearGradient>
              <radialGradient id="transparent-stops"><stop stop-color="transparent"/><stop offset="1" stop-color="rgba(255,165,0,0)"/></radialGradient>
              <radialGradient id="transparent-stroke" href="#transparent-stops"/>
            </defs>
            <text x="120" y="80" font-size="20" text-anchor="middle" {space} {paint}>{text}</text>
            <rect x="120" y="90" width="20" height="10" fill="lime"/>
            """);

        const string child = """<tspan fill="#112233">LABEL</tspan>""";
        const string preserved = """xml:space="preserve" """;
        AssertSvgPaintInBothFormats(Picture("LABEL"),
            [Picture(child, """fill="red" """), Picture(child, """fill="none" """),
                Picture(child, """fill="url(#unused)" """)],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture(" LABEL ", space: preserved),
            Picture(" " + child + " ", """fill="red" """, preserved),
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture("""<tspan visibility="hidden">AB</tspan>LABEL"""),
            [Picture("AB" + child, """fill="none" """),
                Picture("""<tspan style="fill-opacity:0">AB</tspan>LABEL"""),
                Picture("""<tspan fill="url(#unused)" fill-opacity="0">AB</tspan>LABEL"""),
                Picture("""<tspan fill="url(#transparent-fill)">AB</tspan>LABEL"""),
                Picture("""<tspan fill="none" stroke="url(#transparent-stroke)">AB</tspan>LABEL"""),
                Picture("""<tspan fill-opacity="0"><tspan fill="url(#unused)">AB</tspan></tspan>LABEL"""),
                Picture("""AB<tspan fill="#112233" fill-opacity="1">LABEL</tspan>""",
                    """fill="url(#unused)" fill-opacity="0" """)],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        var diagnostics = new List<OoxPdfDiagnostic>();
        string stroked = Paint(Picture("""<tspan fill="url(#unused)" fill-opacity="0" stroke="red">AB</tspan>LABEL"""), diagnostics).ToString();
        TestAssert.DoesNotContain(LabelColor, stroked);
        TestAssert.Contains("0 1 0 rg", stroked);
        OoxPdfDiagnostic omittedText = diagnostics.Single(d => d.Message == "SVG picture omits 1 unsupported text element.");
        TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", omittedText.Id);
        TestAssert.Equal("Partial", omittedText.Fallback);
        AssertSvgPaintInBothFormats(Picture("LABEL", """fill="#112233" fill-opacity=".375" """),
            Picture("""<tspan fill="rgba(17,34,51,.5)" fill-opacity=".75">LABEL</tspan>""",
                """fill="#112233" fill-opacity=".25" """),
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");
        const string sameFillOpacity = """fill="#112233" fill-opacity=".56" """;
        AssertSvgPaintInBothFormats(Picture("LABEL", sameFillOpacity),
            Picture("""LA<tspan fill="rgba(17,34,51,.7)" fill-opacity=".8">BE</tspan>L""", sameFillOpacity),
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "/ca 0.56 /CA 1", "0 1 0 rg");
    }

    public static void SvgLabelsUseMetricsFromAdvancingGlyphOwners()
    {
        string Picture(string text, string metrics = """font-size="20" """, string x = "120") => Svg($"""
            <text x="{x}" y="80" text-anchor="middle" fill="#112233" {metrics}>{text}</text>
            <rect x="120" y="90" width="20" height="10" fill="lime"/>
            """);

        const string child = """<tspan font-size="20">LABEL</tspan>""";
        AssertSvgPaintInBothFormats(Picture("LABEL"),
            [Picture(child, """font-size="10" """), Picture(child, """font-size="10" """, x: "12em"),
                Picture("""<tspan font-family="DejaVu Sans">LABEL</tspan>""", """font-size="20" font-family="Courier New" """),
                Picture("""<tspan font-size="50%"><tspan style="font-size:2em">LABEL</tspan></tspan>""")],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture("LABEL", """font-size="16" """),
            Picture("""<tspan style="font-size:initial">LABEL</tspan>"""),
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture("""<tspan visibility="hidden">AB</tspan>LABEL"""),
            Picture("""<tspan visibility="hidden" font-size="20">AB</tspan>""" + child, """font-size="10" """),
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        var diagnostics = new List<OoxPdfDiagnostic>();
        string mixed = Paint(Picture("""<tspan visibility="hidden" font-size="10">AB</tspan>LABEL"""), diagnostics).ToString();
        TestAssert.DoesNotContain(LabelColor, mixed);
        TestAssert.Contains("0 1 0 rg", mixed);
        TestAssert.Contains("unsupported text element", diagnostics.Single().Message);
    }

    public static void SvgTextChildrenKeepEffectiveKerning()
    {
        static string Picture(string defaultLabel, string disabledLabel, string legacyLabel) => Svg($"""
            <text x="20" y="45" font-size="24" fill="#112233">{defaultLabel}</text>
            <g font-kerning="none"><text x="20" y="85" font-size="24" fill="#2254b4">{disabledLabel}</text></g>
            <g kerning="0px"><text x="20" y="125" font-size="24" fill="#a02a20">{legacyLabel}</text></g>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);

        const string word = "AVAIL";
        AssertSvgPaintInBothFormats(Picture(word, word, word),
            Picture("""A<tspan style="font-kerning: auto">V</tspan>AIL""",
                """A<tspan font-kerning="normal" style="font-kerning: inherit !important; font-kerning: normal"><tspan font-kerning="unset">V</tspan></tspan>AIL""",
                """A<tspan font-kerning="auto" kerning="0PX">V</tspan>AIL"""), pdf =>
            {
                TestAssert.Equal(5, LabelPaths(pdf));
                TestAssert.Equal(5, LabelPaths(pdf, "0.133 0.329 0.706 rg"));
                TestAssert.Equal(5, LabelPaths(pdf, "0.627 0.165 0.125 rg"));
            }, "0 1 0 rg");

        string enabled = Paint(Svg("""<text x="20" y="45" font-size="24" fill="#112233">AVAIL</text>""")).ToString();
        string disabled = Paint(Svg("""<text x="20" y="45" font-size="24" fill="#112233" font-kerning="none">AVAIL</text>""")).ToString();
        TestAssert.True(enabled != disabled, "The pinned face must produce different positions with kerning disabled.");

        foreach (var (defaultLabel, disabledLabel, removedColor) in new[]
        {
            ("""A<tspan font-kerning="none">V</tspan>AIL""", word, LabelColor),
            (word, """A<tspan style="font-kerning: initial">V</tspan>AIL""", "0.133 0.329 0.706 rg"),
            ("""A<tspan kerning="1px">V</tspan>AIL""", word, LabelColor)
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture(defaultLabel, disabledLabel, word), diagnostics).ToString();
            TestAssert.DoesNotContain(removedColor, paint);
            TestAssert.Equal(5, LabelPaths(paint, removedColor == LabelColor ? "0.133 0.329 0.706 rg" : LabelColor));
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.Equal(1, diagnostics.Count(d => d.Id == "SVG_UNSUPPORTED_CONTENT" &&
                d.Message == "SVG picture omits 1 unsupported text element."));
        }
    }

    public static void SvgTextChildrenKeepNeutralEffects()
    {
        static string Picture(string north, string west, string east) => Svg($"""
            <text x="20" y="45" font-size="24" fill="#112233">{north}</text>
            <text x="20" y="85" font-size="24" fill="#2254b4">{west}</text>
            <text x="20" y="125" font-size="24" fill="#a02a20">{east}</text>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);

        const string westColor = "0.133 0.329 0.706 rg";
        AssertSvgPaintInBothFormats(Picture("NORTH", "WEST", "EAST"),
            Picture("""NO<tspan clip-path="none">RT</tspan>H""",
                """WE<tspan mask="none">S</tspan>T""",
                """E<tspan filter="blur(1px)" style="filter: initial">AS</tspan>T"""), pdf =>
            {
                TestAssert.Equal(5, LabelPaths(pdf));
                TestAssert.Equal(4, LabelPaths(pdf, westColor));
                TestAssert.Equal(4, LabelPaths(pdf, "0.627 0.165 0.125 rg"));
            }, "0 1 0 rg");

        foreach (string effect in new[] { "style=\"clip-path: inset(10%)\"", "mask=\"url(#mask)\"", "filter=\"blur(1px)\"" })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture($"NO<tspan {effect}>RT</tspan>H", "WEST", "EAST"), diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Equal(4, LabelPaths(paint, westColor));
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.Equal(1, diagnostics.Count(d => d.Id == "SVG_UNSUPPORTED_CONTENT" &&
                d.Message == "SVG picture omits 1 unsupported text element."));
        }
    }

    public static void SvgLengthAdjustUsesNaturalWidthWithoutTextLength()
    {
        static string Picture(string label, string span) => Svg($"""
            <text x="104" y="45" font-size="24" text-anchor="middle" fill="#112233" {label}>NO<tspan {span}>RT</tspan>H</text>
            <rect x="200" y="88" width="20" height="10" fill="lime"/>
            """);

        const string spacing = """lengthAdjust="spacing" """;
        const string spacingAndGlyphs = """lengthAdjust="spacingAndGlyphs" """;
        AssertSvgPaintInBothFormats(Picture("", ""),
            [Picture(spacing, ""), Picture("", spacingAndGlyphs)],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        const string length = """textLength="100" lengthAdjust="spacingAndGlyphs" """;
        foreach (string explicitLength in new[] { Picture(length, ""), Picture("", length) })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(explicitLength, diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            var warning = diagnostics.Single(d => d.Message == "SVG picture omits 1 unsupported text element.");
            TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", warning.Id);
            TestAssert.Equal("Partial", warning.Fallback);
        }
    }

    public static void SvgTextChildrenIgnoreTransformDeclarations()
    {
        static string Picture(string north, string west, string east) => Svg($"""
            <g transform="translate(5 2)">
              <text x="20" y="40" font-size="24" fill="#112233">{north}</text>
              <text x="20" y="80" font-size="24" fill="#2254b4">{west}</text>
              <text x="20" y="120" font-size="24" fill="#a02a20">{east}</text>
            </g>
            <rect x="200" y="100" width="20" height="10" fill="lime"/>
            """);

        string control = Picture("NORTH", "WEST", "EAST");
        string variant = Picture(
            """NO<tspan transform="translate(24)">RT</tspan>H""",
            """WE<tspan transform="translate(8 -3) translate(-8 3)">S</tspan>T""",
            """E<tspan style="transform: translateX(24px); transform-origin: center; transform-box: fill-box">AS</tspan>T""");
        AssertSvgPaintInBothFormats(control, variant, pdf =>
        {
            TestAssert.Equal(5, LabelPaths(pdf));
            TestAssert.Equal(4, LabelPaths(pdf, "0.133 0.329 0.706 rg"));
            TestAssert.Equal(4, LabelPaths(pdf, "0.627 0.165 0.125 rg"));
        }, "0 1 0 rg");
    }

    public static void SvgTextInteractionKeepsStaticLabelPaint()
    {
        static string Picture(string attributes) => Svg($"""
            <text x="104" y="45" font-size="24" text-anchor="middle" fill="#112233">NO<tspan {attributes}>RT</tspan>H</text>
            <rect x="200" y="88" width="20" height="10" fill="lime"/>
            """);

        AssertSvgPaintInBothFormats(Picture(""),
            [Picture("""tabindex="0" """), Picture("""pointer-events="none" """), Picture("""style="pointer-events: none" """)],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        var diagnostics = new List<OoxPdfDiagnostic>();
        string rotated = Paint(Picture("""rotate="18" """), diagnostics).ToString();
        TestAssert.DoesNotContain(LabelColor, rotated);
        TestAssert.Contains("0 1 0 rg", rotated);
        var warning = diagnostics.Single(d => d.Message == "SVG picture omits 1 unsupported text element.");
        TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", warning.Id);
        TestAssert.Equal("Partial", warning.Fallback);
    }

    public static void SvgZeroPositioningKeepsLabelsWithNaturalGeometry()
    {
        static string Picture(string root, string label) => Svg($"""
            <text x="104" y="45" font-size="24" text-anchor="middle" fill="#112233" {root}>{label}</text>
            <rect x="200" y="88" width="20" height="10" fill="lime"/>
            """);

        AssertSvgPaintInBothFormats(Picture("", "NORTH"),
            [
                Picture("""rotate="0, -0 0.0" """, "NORTH"),
                Picture("", """NO<tspan rotate="0.0 0">RT</tspan>H"""),
                Picture("", """NO<tspan dx="0%, -0" dy="0em">RT</tspan>H""")
            ], pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 1 0 rg");

        foreach (string unsupported in new[]
        {
            Picture("", """NO<tspan dx="12">RT</tspan>H"""),
            Picture("", """NO<tspan rotate="0,">RT</tspan>H""")
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(unsupported, diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            var warning = diagnostics.Single(d => d.Message == "SVG picture omits 1 unsupported text element.");
            TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", warning.Id);
            TestAssert.Equal("Partial", warning.Fallback);
        }
    }

    public static void SvgRootRelativeOffsetsKeepLabelsWithZeroTails()
    {
        static string Picture(string attributes, string label = "NO<tspan>RT</tspan>H") => Svg($"""
            <text {attributes} x="104" y="45" font-size="24" text-anchor="middle" fill="#112233">{label}</text>
            <rect x="200" y="88" width="20" height="10" fill="lime"/>
            """);

        static void FullLabel(string paint) => TestAssert.Equal(5, LabelPaths(paint));
        AssertSvgPaintInBothFormats(Picture(""),
            Picture("""dx="0 -0 0" dy="0 0" """), FullLabel, "0 1 0 rg");
        const string shift = """dx="20" dy="8" """;
        AssertSvgPaintInBothFormats(Picture(shift),
            [Picture("""dx="20 0 0" dy="8 0" """), Picture("""dx="20px, 0em -0%" dy="8,0px" """)],
            FullLabel, "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture("""dy="8" """),
            Picture("""dx="20 0" dy="8 0" """, """<tspan dx="0">NO</tspan>RTH"""),
            FullLabel, "0 1 0 rg");

        foreach (string attributes in new[] { """dx="0 20" """, """dy="8 4" """, """dx="0, 0," """, """dy="8,,0" """ })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture(attributes), diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.True(diagnostics.Any(diagnostic => diagnostic is
            {
                Id: "SVG_UNSUPPORTED_CONTENT", Fallback: "Partial",
                Message: "SVG picture omits 1 unsupported text element."
            }), "Relative positioning beyond a single label shift retains its text diagnostic.");
        }
    }

    public static void SvgSpanOffsetsFollowTheFirstAddressableCharacter()
    {
        static string Picture(string root, string label) => Svg($"""
            <text x="104" y="45" font-size="24" text-anchor="middle" fill="#112233" {root}>{label}</text>
            <rect x="200" y="88" width="20" height="10" fill="lime"/>
            """);

        const string shiftX = """dx="20" """;
        const string shiftY = """dy="8" """;
        const string resetX = """<tspan dx="0">NO</tspan>RTH""";
        static void FullLabel(string paint) => TestAssert.Equal(5, LabelPaths(paint));

        AssertSvgPaintInBothFormats(Picture("", "NORTH"),
            [Picture(shiftX, resetX), Picture(shiftX, "\u00AD " + resetX)], FullLabel, "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture(shiftX, "NORTH"),
            [
                Picture(shiftX, """NO<tspan dx="0">RT</tspan>H"""),
                Picture(shiftX + shiftY, """<tspan dy="0%">NO</tspan>RTH""")
            ], FullLabel, "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture(shiftY, "NORTH"),
            Picture(shiftX + shiftY, """  <tspan display="none">IGNORED</tspan><tspan dx="0"><tspan>NO</tspan></tspan>RTH"""),
            FullLabel, "0 1 0 rg");

        const string hiddenPrefix = """<tspan visibility="hidden">NO</tspan>""";
        AssertSvgPaintInBothFormats(Picture(shiftX, hiddenPrefix + "RTH"),
            Picture(shiftX, hiddenPrefix + """<tspan dx="0">RT</tspan>H"""),
            paint => TestAssert.Equal(3, LabelPaths(paint)), "0 1 0 rg");

        const string preserved = """xml:space="preserve" """;
        AssertSvgPaintInBothFormats(Picture(shiftX + preserved, " NORTH"),
            Picture(shiftX + preserved, " " + resetX), FullLabel, "0 1 0 rg");
    }

    public static void SvgInitialSpanCoordinatesMatchRootPositions()
    {
        static string Picture(string position, string label) => Svg($"""
            <text {position} font-size="24" text-anchor="middle" fill="#112233">{label}</text>
            <rect x="200" y="88" width="20" height="10" fill="lime"/>
            """);

        const string resolved = """x="120" y="48" dx="12" dy="4" """;
        const string plain = """<tspan><tspan>NO</tspan></tspan>RTH""";
        const string ignored = """ <tspan display="none" x="100">IGNORED</tspan> """;
        static void FullLabel(string paint) => TestAssert.Equal(5, LabelPaths(paint));
        AssertSvgPaintInBothFormats(Picture(resolved, plain),
            [
                Picture("""x="104" y="45" dx="12" dy="4" """,
                    """<tspan x="120" y="48"><tspan>NO</tspan></tspan>RTH"""),
                Picture("""x="120" y="48" dx="3" dy="7" """,
                    """<tspan><tspan dx="0.5em, 0" dy="4">NO</tspan></tspan>RTH"""),
                Picture("""x="104" y="45" dx="3" dy="7" """,
                    """<tspan x="110" y="36pt" dx="12"><tspan x="120" dy="4">NO</tspan></tspan>RTH"""),
                Picture("", ignored + """<tspan display="none" style="display:inline" x="120" y="48" dx="12" dy="4"><tspan>NO</tspan></tspan>RTH""")
            ], FullLabel, "0 1 0 rg");

        foreach (string label in new[]
        {
            """N<tspan x="120">ORTH</tspan>""",
            """<tspan visibility="hidden">N</tspan><tspan dx="12">ORTH</tspan>""",
            """<tspan x="120 140">NO</tspan>RTH"""
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Picture(resolved, label), diagnostics).ToString();
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.Contains("0 1 0 rg", paint);
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Fallback == "Partial" &&
                d.Message == "SVG picture omits 1 unsupported text element."),
                "Positioning beyond the initial character retains its diagnosed fallback.");
        }
    }

    public static void SvgInlineLinkTextKeepsPaintAndDiagnosesActions()
    {
        string Picture(string north, string south) => Svg($"""
            <text x="95" y="45" text-anchor="middle" font-size="20" fill="#112233">{north}</text>
            <text x="20" y="80" xml:space="preserve" font-size="20" fill="#114499">{south}</text>
            <rect id="marker" x="120" y="90" width="20" height="10" fill="lime"/>
            """);
        const string plainSouth = "&#160;SOUTH";
        const string modern = """NO<a href="#marker" target="_blank" rel="noopener" hreflang="en" type="image/svg+xml" tabindex="0" style="pointer-events: all"><tspan>RT</tspan></a><a display="none" transform="translate(200)">INVISIBLE</a>H""";
        const string legacy = """&#160;SO<tspan><a xmlns:xlink="http://www.w3.org/1999/xlink" xlink:href="#marker" xlink:show="new" xlink:actuate="onRequest" xlink:title="Marker">UT</a></tspan>H""";
        var expected = Paint(Picture("NORTH", plainSouth));
        TestAssert.Equal(5, LabelPaths(expected.ToString()));
        TestAssert.Equal(5, LabelPaths(expected.ToString(), "0.067 0.267 0.6 rg"));
        var diagnostics = new List<OoxPdfDiagnostic>();
        var linked = Paint(Picture(modern, legacy), diagnostics);
        AssertEquivalentSvgPaint(expected, linked, "Link action attributes preserve authored glyphs and advances.");
        var warning = diagnostics.Single();
        TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", warning.Id);
        TestAssert.Contains("2 unsupported a elements", warning.Message);
        Write(Page(linked));

        diagnostics.Clear();
        var hidden = Paint(Picture("""NO<a href="#marker" visibility="hidden">RT</a>H""", plainSouth), diagnostics);
        AssertEquivalentSvgPaint(Paint(Picture("""NO<tspan visibility="hidden">RT</tspan>H""", plainSouth)), hidden,
            "Hidden link text keeps its advances.");
        TestAssert.Equal(3, LabelPaths(hidden.ToString()));
        TestAssert.Equal(0, diagnostics.Count);

        diagnostics.Clear();
        var transformed = Paint(Picture("""NO<a href="#marker" transform="translate(20)">RT</a>H""", plainSouth), diagnostics);
        AssertEquivalentSvgPaint(expected, transformed, "Transforms on inline text links leave the label intact.");
        var transformedWarning = diagnostics.Single();
        TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", transformedWarning.Id);
        TestAssert.Contains("1 unsupported a element", transformedWarning.Message);
    }

    public static void SvgLabelsRetainVisibilityAndHiddenAdvances()
    {
        const string hiddenB = """A<tspan visibility="hidden">B</tspan>C D""";
        const string explicitVisibility = """A<tspan visibility="visible">B</tspan>C D""";
        const string inheritedVisibility = """  A<tspan visibility="collapse">B<tspan style="visibility:initial !important;visibility:hidden">C</tspan></tspan>  D  """;
        const string transparentB = """A<tspan opacity="0"><tspan opacity="1" visibility="visible">B</tspan></tspan>C D""";
        const string hiddenPaint = """A<tspan visibility="hidden" fill="red" stroke="orange">B</tspan>C D""";
        const string transparentPaint = """A<tspan opacity="0" fill="red"><tspan visibility="visible" stroke="orange">B</tspan></tspan>C D""";
        const string revealedPaint = """A<tspan visibility="collapse" fill="red">B<tspan visibility="visible" fill="#112233">C</tspan></tspan> D""";
        const string unitOpacity = """A<tspan opacity="100%"><tspan opacity="inherit">B</tspan></tspan>C D""";
        const string resetOpacity = """A<tspan opacity=".3" style="opacity:initial !important;opacity:.5">B</tspan>C D""";
        string Picture(string value, string attributes = "") => Svg($"""
            <text x="120" y="80" font-size="20" text-anchor="middle" fill="#112233" {attributes}>{value}</text>
            <rect x="120" y="90" width="20" height="10" fill="lime"/>
            """);

        var diagnostics = new List<OoxPdfDiagnostic>();
        string[] complete = Glyphs(Paint(Picture("ABC D"), diagnostics).ToString());
        TestAssert.Equal(4, complete.Length);
        TestAssert.True(complete.SequenceEqual(Glyphs(Paint(Picture(explicitVisibility), diagnostics).ToString())),
            "Explicit visibility on a plain span preserves every glyph.");
        TestAssert.True(new[] { complete[0], complete[2], complete[3] }.SequenceEqual(Glyphs(Paint(Picture(hiddenB), diagnostics).ToString())),
            "The hidden glyph retains its advance without changing the visible outlines or their centered positions.");
        string revealed = Picture("""AB<tspan visibility="initial">C</tspan> D""", "visibility=\"hidden\"");
        TestAssert.Equal(complete[2], Glyphs(Paint(revealed, diagnostics).ToString()).Single());
        TestAssert.Equal(0, diagnostics.Count);

        AssertSvgPaintInBothFormats(Picture(hiddenB),
            [Picture(inheritedVisibility), Picture(transparentB), Picture(hiddenPaint), Picture(transparentPaint), Picture(revealedPaint)],
            pdf => TestAssert.Equal(3, LabelPaths(pdf)), "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture("ABC D"), Picture(unitOpacity),
            pdf => TestAssert.Equal(4, LabelPaths(pdf)), "0 1 0 rg");
        AssertSvgPaintInBothFormats(Picture("ABC D", """opacity=".8" """), Picture(resetOpacity, """opacity=".8" """),
            pdf => TestAssert.Equal(4, LabelPaths(pdf)), "0 1 0 rg");

        var mixedFill = Paint(Picture("""A<tspan visibility="hidden" fill="red">B<tspan visibility="visible">C</tspan></tspan> D"""), diagnostics).ToString();
        TestAssert.DoesNotContain(LabelColor, mixedFill);
        TestAssert.Contains("0 1 0 rg", mixedFill);
        TestAssert.True(diagnostics.Any(d => d.Message.Contains("unsupported text element", StringComparison.Ordinal)),
            "A revealed span using a different fill keeps the mixed-paint fallback.");

        static string[] Glyphs(string content)
        {
            string normalized = content.ReplaceLineEndings("\n");
            int color = normalized.IndexOf(LabelColor + "\n", StringComparison.Ordinal);
            TestAssert.True(color >= 0, "The label must emit its authored paint.");
            int first = color + LabelColor.Length + 1;
            int end = normalized.IndexOf("\nQ", first, StringComparison.Ordinal);
            return (normalized[first..end] + "\n").Split("\nf\n", StringSplitOptions.RemoveEmptyEntries);
        }
    }

    public static void SvgLabelsKeepNonPrintingBreakControlsOutOfGlyphs()
    {
        const string hiddenPrefix = """<tspan visibility="hidden">H</tspan>""";
        string Picture(string contents, string neighbor = "") => Svg($"""
            <rect width="35" height="25" fill="green"/>
            <text x="200" y="80" text-anchor="middle" fill="#112233">{contents}</text>
            {neighbor}
            """);
        string direct = Picture(hiddenPrefix + "LABEL");
        string marked = Picture(hiddenPrefix + "L\u2060A<tspan>\uFEFF\u200B</tspan>B\u00ADEL",
            "<text font-family=\"LABEL-FONT\">\u2060\uFEFF\u200B\u00AD</text>");
        AssertSvgPaintInBothFormats(direct, marked, pdf => TestAssert.Equal(5, LabelPaths(pdf)), "0 0.502 0 rg");
    }

    public static void SvgLabelsPrepareFontsOnlyForVisiblePictureUses()
    {
        const string family = "LABEL-FONT";
        XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        foreach (var (text, transparent, secondVisible) in new[] {
            (Label, false, false), (Label, true, false), (Label, true, true), ("\u2060\uFEFF\u200B\u00AD", false, false) })
        {
            string svg = Svg($"<text x=\"20\" y=\"80\" font-family=\"{family}\" font-weight=\"bold\" fill=\"#112233\">{text}</text>");
            string input = Input(false, svg, picture =>
            {
                if (secondVisible)
                {
                    var visible = new XElement(picture);
                    visible.Descendants(p + "cNvPr").Single().SetAttributeValue("id", "1000");
                    visible.Descendants(a + "off").First().SetAttributeValue("x", "4572000");
                    picture.AddAfterSelf(visible);
                }
                if (transparent)
                    picture.Descendants(a + "blip").Single().AddFirst(new XElement(a + "alphaModFix", new XAttribute("amt", 0)));
            });
            var diagnostics = new List<OoxPdfDiagnostic>();
            int requests = 0;
            var resolver = new PortableRenderingTests.ObservingResolver(request => { if (request.FamilyName == family) requests++; });
            using OoxPackage package = OoxPackage.Open(input, default);
            PdfPage page = new PptxRenderer(resolver).RenderPagesAsync(new PptxReader().Read(package, default),
                package, diagnostics.Add, default).ToBlockingEnumerable().Single();

            bool paintsLabel = text == Label && (!transparent || secondVisible);
            TestAssert.Equal(paintsLabel ? 1 : 0, requests);
            TestAssert.Equal(paintsLabel ? 1 : 0, diagnostics.Count(d => d.Fallback == "SubstitutedFont" &&
                d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Message.Contains(family, StringComparison.Ordinal)));
            if (paintsLabel)
                TestAssert.Equal(13, LabelPaths(page.Content));
            else
                TestAssert.DoesNotContain(LabelColor, page.Content);
            Write(page);
        }
    }

    public static void SvgLabelsKeepHarmlessAttributesAndNonRenderingMetadata()
    {
        string text = "<text x=\"20\" y=\"80\" fill=\"#112233\">" + Label + "</text>";
        string plain = Paint(Svg(text)).ToString();
        foreach (string changed in new[] {
            Svg(text.Replace("<text ", "<text class=\"source-label\" id=\"caption\" data-source=\"public\" ", StringComparison.Ordinal)),
            Svg("<g class=\"diagram\">" + text + "</g>"),
            Svg(text).Replace("<svg ", "<svg class=\"diagram\" ", StringComparison.Ordinal),
            Svg(text.Replace("</text>", "<title>NOT A LABEL</title><desc>NOT A LABEL</desc><metadata><style>.unused{fill:red}</style><rect width=\"400\" height=\"160\"/></metadata></text>", StringComparison.Ordinal)) })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            var graphics = Paint(changed, diagnostics);
            TestAssert.True(plain == graphics.ToString(), "Non-painting SVG metadata must preserve every visible label path.");
            TestAssert.Equal(13, LabelPaths(graphics.ToString()));
            TestAssert.Equal(0, diagnostics.Count);
        }
        var stylesheetDiagnostics = new List<OoxPdfDiagnostic>();
        var styled = Paint(Svg("<style>.source-label{fill:red}</style>" + text), stylesheetDiagnostics);
        TestAssert.True(stylesheetDiagnostics.Any(d => d.Fallback == "Partial" && d.Message.Contains("text", StringComparison.Ordinal)),
            "An actual unsupported stylesheet remains distinct from harmless class metadata.");
        TestAssert.DoesNotContain(LabelColor, styled.ToString());
    }

    public static void SvgNestedStylesheetInstructionsDoNotSuppressLabels()
    {
        const string instruction = """<?xml-stylesheet href="unavailable.css" type="text/css"?>""";
        const string artwork = """
            <rect width="40" height="30" fill="red"/>
            <text x="60" y="85" fill="#112233">NORTH</text>
            """;
        string control = Svg(artwork);
        AssertSvgPaintInBothFormats(control, [Svg(artwork + instruction), Svg(artwork + "<g>" + instruction + "</g>")],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "1 0 0 rg");

        foreach (string stylesheet in new[] { instruction + control, control + instruction })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(stylesheet, diagnostics).ToString();
            var diagnostic = diagnostics.Single();
            TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", diagnostic.Id);
            TestAssert.Equal("Partial", diagnostic.Fallback);
            TestAssert.Contains("unsupported text", diagnostic.Message);
            TestAssert.Contains("1 0 0 rg", paint);
            TestAssert.DoesNotContain(LabelColor, paint);
        }
    }

    public static void SvgInactiveStylesheetsPreserveVisibleLabels()
    {
        const string artwork = """
            <rect width="40" height="30" fill="red"/>
            <text class="caption" x="60" y="85" fill="#112233">NORTH</text>
            """;
        AssertSvgPaintInBothFormats(Svg(artwork),
            [Svg("<style> /* .caption { display: none } */\n/* @import 'unused.css'; */ </style>" + artwork),
             Svg("<style>/<![CDATA[* .caption { fill: red } *]]>/</style>" + artwork),
             Svg("<style media=\"not all\">.caption { display: none }</style>" + artwork),
             Svg("<style media=\" NOT&#x9;  ALL \">.caption { display: none }</style>" + artwork),
             Svg("<style type=\"text/plain\">.caption { display: none }</style>" + artwork),
             Svg("<style type=\"application/json\">.caption { display: none }</style>" + artwork)],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "1 0 0 rg");

        foreach (string stylesheet in new[]
        {
            "<style>/* comment */ .caption { display: none }</style>",
            "<style type=\"\">.caption { display: none }</style>",
            "<style type=\"TeXt/CsS\">.caption { display: none }</style>",
            "<style>/* unfinished comment</style>",
            "<style media=\"not all, print\">.caption { display: none }</style>",
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Svg(stylesheet + artwork), diagnostics).ToString();
            OoxPdfDiagnostic diagnostic = diagnostics.Single();
            TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", diagnostic.Id);
            TestAssert.Contains("unsupported text", diagnostic.Message);
            TestAssert.Contains("1 0 0 rg", paint);
            TestAssert.DoesNotContain(LabelColor, paint);
        }
    }

    public static void SvgInlineStyleCommentsPreservePaintAndVisibility()
    {
        const string artwork = """
            <rect width="40" height="30" style="fill:red"/>
            <text x="60" y="85" style="fill:#112233">NORTH</text>
            <text x="60" y="125" fill="#0000ff" style="display:none">SOUTH</text>
            """;
        string commented = artwork.Replace("fill:red", "/*;opacity:0;*/ fill/**/:red", StringComparison.Ordinal)
            .Replace("fill:#112233", "fill:/* value */#112233", StringComparison.Ordinal)
            .Replace("display:none", "display:/* visibility */none", StringComparison.Ordinal);
        AssertSvgPaintInBothFormats(Svg(artwork), Svg(commented),
            AssertInlineStyleLabelOwners, "1 0 0 rg");

        const string gradient = """
            <defs><linearGradient id="ink/*literal*/"><stop stop-color="#112233"/></linearGradient></defs>
            """;
        const string label = """<text x="60" y="85" style="fill:url('#ink/*literal*/')">NORTH</text>""";
        string unquoted = label.Replace("'#ink/*literal*/'", "#ink/*literal*/", StringComparison.Ordinal);
        AssertSvgPaintInBothFormats(Svg(gradient + label),
            [Svg(gradient + label.Replace("fill:url", "fill:/* before URL */url", StringComparison.Ordinal)),
             Svg(gradient + unquoted.Replace("fill:url", "fill:/* before URL */url", StringComparison.Ordinal))],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)));
    }

    public static void SvgInlineStyleSeparatorsKeepLiteralValuesTogether()
    {
        const string visible = """<text x="60" y="85" style="fill:#112233">NORTH</text>""";
        const string hidden = """<text x="60" y="125" fill="#0000ff" style="display:none">SOUTH</text>""";
        string control = Svg(visible + hidden);
        string WithValue(string value) =>
            Svg(visible.Replace("fill:", value + ";fill:", StringComparison.Ordinal) + hidden);
        AssertSvgPaintInBothFormats(control,
            [WithValue("--note:'begin;display:none;end'"),
             WithValue("--note:{[begin;display:none;end]}"),
             WithValue("--note:fn(begin;display:none;end)"),
             Svg(visible + hidden.Replace("display:none", "display:none;--note:'begin;display:inline;end'",
                 StringComparison.Ordinal)),
             Svg(visible + hidden.Replace("display:none", "display:none;/* unfinished ;display:inline",
                 StringComparison.Ordinal))],
            AssertInlineStyleLabelOwners);

        const string gradient = """<defs><linearGradient id="ink;key"><stop stop-color="#112233"/></linearGradient></defs>""";
        AssertSvgPaintInBothFormats(Svg(visible),
            [Svg(gradient + visible.Replace("#112233", "url('#ink;key')", StringComparison.Ordinal)),
             Svg(gradient + visible.Replace("#112233", "url(#ink;key)", StringComparison.Ordinal)),
             Svg(gradient + visible.Replace("#112233", """url(#ink\;key)""", StringComparison.Ordinal)),
             Svg(gradient + visible.Replace("#112233", """url('#ink\3B key')""", StringComparison.Ordinal))],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)));
    }

    public static void SvgPresentationCommentsPreservePaintAndVisibility()
    {
        const string artwork = """
            <defs><linearGradient id="ink/*literal*/">
              <stop stop-color="#f30030"/>
              <stop offset="1" stop-color="#554400" stop-opacity=".75"/>
            </linearGradient></defs>
            <rect width="40" height="30" fill="url('#ink/*literal*/')"/>
            <text x="60" y="85" fill="rgb(17 34 51)">NORTH</text>
            <text x="60" y="125" fill="#0000ff" display="none">SOUTH</text>
            """;
        string commented = artwork
            .Replace("rgb(17 34 51)", "rgb(17 /* channels */ 34 51)", StringComparison.Ordinal)
            .Replace("display=\"none\"", "display=\"/* hidden */none\"", StringComparison.Ordinal)
            .Replace("stop-color=\"#f30030\"", "stop-color=\"/* dawn */#f30030\"", StringComparison.Ordinal)
            .Replace("stop-opacity=\".75\"", "stop-opacity=\".75/* dusk */\"", StringComparison.Ordinal)
            .Replace("fill=\"url(", "fill=\"/* gradient */url(", StringComparison.Ordinal);
        string unquotedUrl = commented.Replace("'#ink/*literal*/'", "#ink/*literal*/", StringComparison.Ordinal);
        AssertSvgPaintInBothFormats(Svg(artwork), [Svg(commented), Svg(unquotedUrl)],
            AssertInlineStyleLabelOwners, "/ShadingType 2", "/S /Luminosity");
    }

    private static void AssertInlineStyleLabelOwners(string pdf)
    {
        TestAssert.Equal(5, LabelPaths(pdf));
        TestAssert.DoesNotContain("0 0 1 rg", pdf);
    }

    public static void SvgForeignTextAttributesKeepAuthoredLabelsInBothFormats()
    {
        const string rectangle = """<rect x="5" y="5" width="40" height="30" fill="red"/>""";
        const string attributes = """x="60" y="85" font-size="20" fill="#112233" """;
        const string ns = """xmlns:author="urn:authoring-metadata" """;
        string control = Svg(rectangle + $"<text {attributes}>NORTH</text>");
        string foreignText = Svg(rectangle + $"""
            <text {attributes} {ns} author:rotate="15" author:textLength="40" author:lengthAdjust="spacing">NORTH</text>
            """);
        string foreignSpan = Svg(rectangle + $"""
            <text {attributes} {ns}>NO<tspan author:x="15" author:baseline="source">RTH</tspan></text>
            """);
        AssertSvgPaintInBothFormats(control, [foreignText, foreignSpan],
            pdf => TestAssert.Equal(5, LabelPaths(pdf)), "1 0 0 rg");

        foreach (string positioned in new[]
        {
            $"""<text {attributes} rotate="15">NORTH</text>""",
            $"""<text {attributes}>NO<tspan x="15">RTH</tspan></text>"""
        })
        {
            var diagnostics = new List<OoxPdfDiagnostic>();
            string paint = Paint(Svg(rectangle + positioned), diagnostics).ToString();
            TestAssert.Contains("1 0 0 rg", paint);
            TestAssert.DoesNotContain(LabelColor, paint);
            TestAssert.True(diagnostics.Any(d => d.Id == "SVG_UNSUPPORTED_CONTENT" && d.Fallback == "Partial"),
                "Authored positioning retains the existing SVG fallback.");
        }
    }

    public static void SvgRootAdmissionPreservesAuthoredFallbackAndValidPaint()
    {
        const string rectangle = """<rect width="40" height="30" fill="red"/>""";
        const string label = """<text x="60" y="85" fill="#112233">NORTH</text>""";
        string valid = Svg(rectangle + label);
        string wrongName = valid.Replace("<svg ", "<g ", StringComparison.Ordinal)
            .Replace("</svg>", "</g>", StringComparison.Ordinal);
        string foreignRoot = valid.Replace("<svg ", """<author:svg xmlns:author="urn:authoring-metadata" """, StringComparison.Ordinal)
            .Replace("</svg>", "</author:svg>", StringComparison.Ordinal);
        var cases = new[]
        {
            (Svg: valid, HasPaint: true, InvalidRoot: false),
            (Svg: valid.Replace(" xmlns=\"http://www.w3.org/2000/svg\"", "", StringComparison.Ordinal), HasPaint: true, InvalidRoot: false),
            (Svg: Svg(""), HasPaint: false, InvalidRoot: false),
            (Svg: wrongName, HasPaint: false, InvalidRoot: true),
            (Svg: foreignRoot, HasPaint: false, InvalidRoot: true)
        };

        foreach (var (kind, mode, geometry) in new[]
        {
            (OoxPdfInputKind.Docx, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfInputKind.Docx, OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup),
            (OoxPdfInputKind.Pptx, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
        })
        foreach (var (svg, hasPaint, invalidRoot) in cases)
        {
            bool docx = kind == OoxPdfInputKind.Docx;
            string path = Input(docx, svg);
            var diagnostics = new List<OoxPdfDiagnostic>();
            try
            {
                using var input = File.OpenRead(path);
                using var output = new MemoryStream();
                OoxPdfConverter.Convert(input, output, new OoxPdfOptions
                {
                    InputKind = kind, DocxMarkupMode = mode, DocxMarkupGeometryMode = geometry,
                    FontResolver = new PortableRenderingTests.PinnedResolver(), DiagnosticSink = diagnostics.Add
                });
                string pdf = Encoding.Latin1.GetString(output.ToArray());
                if (hasPaint)
                {
                    TestAssert.Contains("1 0 0 rg", pdf);
                    TestAssert.Equal(5, LabelPaths(pdf));
                }
                else
                {
                    TestAssert.DoesNotContain("1 0 0 rg", pdf);
                    TestAssert.DoesNotContain(LabelColor, pdf);
                }
                TestAssert.Equal(invalidRoot && docx ? 1 : 0, Regex.Matches(pdf, @"/Im\d+ Do\b").Count);
                if (!invalidRoot)
                {
                    TestAssert.Equal(0, diagnostics.Count);
                    continue;
                }
                OoxPdfDiagnostic diagnostic = diagnostics.Single();
                TestAssert.Equal("SVG_UNSUPPORTED_CONTENT", diagnostic.Id);
                TestAssert.Contains("no supported SVG root", diagnostic.Message);
                TestAssert.True(diagnostic.PartName?.EndsWith(".svg", StringComparison.Ordinal) == true,
                    "The rejection identifies the SVG source part.");
                TestAssert.Equal(docx ? "RasterImage" : "Ignored", diagnostic.Fallback);
                TestAssert.Equal(docx ? OoxPdfSeverity.Warning : OoxPdfSeverity.Error, diagnostic.Severity);
                TestAssert.Equal(docx ? (int?)1 : null, diagnostic.PageIndex);
                TestAssert.Equal(docx ? null : (int?)1, diagnostic.SlideIndex);
            }
            finally { File.Delete(path); }
        }
    }

    public static void SvgLabelsRejectUnsupportedPositioningAndNonFinitePaintWithoutLosingShapes()
    {
        var diagnostics = new List<OoxPdfDiagnostic>();
        var graphics = Paint(Svg("<rect width=\"400\" height=\"160\" fill=\"#cce5ff\"/>" +
            "<text x=\"10 20\">array positions</text><text dx=\"10% 20%\">percentage positions</text>" +
            "<text y=\"1e308in\">overflowing length</text>" +
            "<text transform=\"matrix(1e308 0 0 1e308 1e308 0)\">overflow</text>" +
            "<text><tspan display=\"none\" style=\"display:inline\" x=\"40 60\">visible positioned span</tspan></text>" +
            "<text x=\"20\" y=\"80\" fill=\"#112233\">I</text>"), diagnostics);
        TestAssert.Contains("0.8 0.898 1 rg", graphics.ToString());
        TestAssert.Equal(1, LabelPaths(graphics.ToString()));
        TestAssert.True(diagnostics.Any(d => d.Message.Contains("5 unsupported text elements", StringComparison.Ordinal)),
            "Unimplemented positions and non-finite outlines retain diagnostics.");
        TestAssert.Equal(0, graphics.StateDepth);
        Write(Page(graphics));
    }

    public static void SvgLabelFontPreparationRefundsScratchOnRefusalAndCancellation()
    {
        byte[] bytes = Encoding.UTF8.GetBytes(Svg("<text>I</text>"));
        foreach (bool cancel in new[] { false, true })
        {
            using var cancellation = new CancellationTokenSource();
            var pool = new TestMemoryBudget { RefuseChange = (_, after) => {
                if (after == 0) return false;
                if (cancel) cancellation.Cancel();
                return !cancel;
            }};
            bool loaded = false;
            using (var operation = OoxConversionBudget.BeginScope(null, pool))
            {
                void Prepare() => PptxRenderer.PrepareSvgTextFontsAsync([bytes], new PortableRenderingTests.PinnedResolver(),
                    (_, _) => { loaded = true; return ValueTask.FromResult<OpenTypeFont?>(null); }, null, cancellation.Token).GetAwaiter().GetResult();
                if (cancel) TestAssert.Equal(cancellation.Token, TestAssert.Throws<OperationCanceledException>(Prepare).CancellationToken);
                else TestAssert.Equal(OoxPdfLimitKind.MemoryAdmission, TestAssert.Throws<OoxPdfLimitExceededException>(Prepare).Kind);
                TestAssert.True(!loaded, "Preparation refusal/cancellation precedes font acquisition.");
                TestAssert.Equal(0L, pool.Reserved);
            }
            TestAssert.Equal(pool.ScopesCreated, pool.ScopesDisposed);
        }
    }

    public static void SvgLabelPreparationFailurePreservesDestinationAndCleansTemporaryFiles()
    {
        foreach (bool docx in new[] { true, false })
        foreach (bool cancel in new[] { false, true })
        {
            string svg = Svg("<text x=\"20\" y=\"80\" font-family=\"LABEL-FONT\">" + Label + "</text>");
            string input = Input(docx, svg);
            string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "svg-label-publication-" + Guid.NewGuid().ToString("N"))).FullName;
            string output = Path.Combine(directory, "unchanged.pdf");
            byte[] prior = "UNCHANGED DESTINATION"u8.ToArray(); File.WriteAllBytes(output, prior);
            using var cancellation = new CancellationTokenSource();
            bool requested = false;
            var resolver = new PortableRenderingTests.ObservingResolver(request => {
                if (request.FamilyName != "LABEL-FONT") return;
                requested = true;
                if (cancel) cancellation.Cancel();
            });
            var pool = new TestMemoryBudget { RefuseChange = (_, after) => !cancel && requested && after != 0 };
            var options = new OoxPdfOptions { FontResolver = resolver, MemoryBudget = pool };
            void Convert() => OoxPdfConverter.Convert(input, output, options, cancellation.Token);
            if (cancel) TestAssert.Equal(cancellation.Token, TestAssert.Throws<OperationCanceledException>(Convert).CancellationToken);
            else TestAssert.Equal(OoxPdfLimitKind.MemoryAdmission, TestAssert.Throws<OoxPdfLimitExceededException>(Convert).Kind);
            TestAssert.True(requested, "The failure must reach the SVG label's own font preparation.");
            TestAssert.True(prior.AsSpan().SequenceEqual(File.ReadAllBytes(output)), "Label failure cannot publish partial diagram output.");
            TestAssert.Equal(1, Directory.GetFiles(directory).Length);
            TestAssert.Equal(0L, pool.Reserved);
            TestAssert.Equal(pool.ScopesCreated, pool.ScopesDisposed);
        }
    }

    private static PdfGraphicsBuilder Paint(string svg, List<OoxPdfDiagnostic>? diagnostics = null)
    {
        byte[] bytes = Encoding.UTF8.GetBytes(svg);
        var fonts = PptxRenderer.PrepareSvgTextFontsAsync([bytes], new PortableRenderingTests.PinnedResolver(),
            FontProgramLoader.LoadAsync, null, default).GetAwaiter().GetResult();
        var graphics = new PdfGraphicsBuilder();
        TestAssert.True(PptxRenderer.TryRenderSvgImage(graphics, 0, 0, 400, 160, bytes,
            diagnostics is null ? null : diagnostics.Add, 1, "/test.svg", default, fonts), "SVG must remain paintable.");
        return graphics;
    }

    private static int LabelPaths(string content, string color = LabelColor)
    {
        int start = content.IndexOf(color, StringComparison.Ordinal);
        TestAssert.True(start >= 0, "The authored label color must reach visible paths.");
        int end = content.IndexOf("\nQ", start, StringComparison.Ordinal);
        return Regex.Matches(content[start..(end < 0 ? content.Length : end)], @"(?m)^f\r?$").Count;
    }

    private static PdfPage Page(PdfGraphicsBuilder graphics) => new(400, 160, graphics.ToString(), [], [],
        graphics.ExtGStates, graphics.Shadings, graphics.Patterns, [], groups: graphics.Groups, shadingPatterns: graphics.ShadingPatterns);

    private static void Write(PdfPage page)
    {
        using var stream = new MemoryStream();
        PdfDocumentWriter.WriteStagedAsync(stream, AsyncEnumerable.ToAsyncEnumerable<PdfPage>([page]), new OoxConversionLimits(), null,
            default, temporaryStorage: new OoxPdfFileTemporaryStorage(Path.GetTempPath())).GetAwaiter().GetResult();
        TestAssert.True(stream.Length > 0, "The writer must accept the actual label content and group resources.");
    }

    private static string Input(bool docx, string svg, Action<XElement>? editPptxPicture = null)
    {
        string file = docx ? "docx-svg-inline.docx" : "pptx-svg-extensions.pptx";
        string source = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", file));
        using var archive = ZipFile.OpenRead(source);
        var parts = archive.Entries.ToDictionary(e => e.FullName, e => {
            using var stream = e.Open(); using var bytes = new MemoryStream(); stream.CopyTo(bytes); return bytes.ToArray();
        });
        foreach (string name in parts.Keys.Where(name => name.EndsWith(".svg", StringComparison.Ordinal)).ToArray())
            parts[name] = Encoding.UTF8.GetBytes(svg);
        if (!docx)
        {
            XNamespace p = "http://schemas.openxmlformats.org/presentationml/2006/main";
            var xml = XDocument.Parse(Encoding.UTF8.GetString(parts["ppt/slides/slide1.xml"]));
            var first = xml.Descendants(p + "pic").First();
            foreach (var sibling in first.Parent!.Elements().Where(e => e.Name == p + "pic" && e != first).ToArray()) sibling.Remove();
            editPptxPicture?.Invoke(first);
            parts["ppt/slides/slide1.xml"] = Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting));
        }
        return TestFixtures.WriteTempPackage(docx ? ".docx" : ".pptx", parts);
    }
}
