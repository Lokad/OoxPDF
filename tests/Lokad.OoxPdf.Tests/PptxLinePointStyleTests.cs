using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxLinePointStyleTests
{
    public static void PptxAuthoredLinePointMarkerKeepsDrawingMlSizeRange()
    {
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        var source = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-11-chart-line-markers-port.pptx"),
            "A8160F9500F58632CF6E9D77FA2DA72C217CFE556B089B9B7DFD7F8516403C87");
        PdfPage original = RenderMarker(null);
        var target = new RgbColor(255, 0, 170);
        var neighbor = new RgbColor(192, 80, 77);
        var neighborMarkers = PptxChartLabelDefaultsTests.MarkerRectangles(original, neighbor);
        TestAssert.Equal(9, neighborMarkers.Length);
        var originalSegments = SeriesStrokes(original);
        TestAssert.Equal(14, originalSegments.Length);
        var markerCenter = originalSegments.Where(segment => segment.Color == new RgbColor(74, 126, 187)).ElementAt(3).End;
        string[] labels = LabelText(original);
        TestAssert.True(labels.Contains("W5") && labels.Contains("Actual") && labels.Contains("Target"),
            "The category and both series keys are visible in the original chart.");

        foreach (var (size, expected) in new[] { (30, 30d), (60, 60d), (72, 72d), (73, 72d) })
        {
            PdfPage page = RenderMarker(size);
            var square = PptxChartLabelDefaultsTests.MarkerRectangles(page, target).Single();
            TestAssert.Equal(expected, square.Width);
            TestAssert.Equal(expected, square.Height);
            var center = (X: square.X + square.Width / 2d, Y: square.Y + square.Height / 2d);
            TestAssert.True(Math.Abs(markerCenter.X - center.X) < .002d &&
                Math.Abs(markerCenter.Y - center.Y) < .002d, "Size changes preserve the W5 point center.");
            TestAssert.True(SeriesStrokes(page).SequenceEqual(originalSegments), "Both plotted series lines retain their geometry.");
            TestAssert.True(PptxChartLabelDefaultsTests.MarkerRectangles(page, neighbor).SequenceEqual(neighborMarkers),
                "The other series retains its square marker paint and geometry.");
            TestAssert.True(LabelText(page).SequenceEqual(labels), "The chart labels and series keys retain their text.");
            PdfContentValidator.ValidatePage(page, 0, default);
        }

        PdfPage RenderMarker(int? size)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            if (size is { } value)
            {
                var fill = new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "FF00AA")));
                var marker = new XElement(c + "marker",
                    new XElement(c + "symbol", new XAttribute("val", "square")),
                    new XElement(c + "size", new XAttribute("val", value)), new XElement(c + "spPr", fill));
                var point = new XElement(c + "dPt", new XElement(c + "idx", new XAttribute("val", 4)), marker);
                PptxInheritanceFixture.Edit(parts, "ppt/charts/chart1.xml", xml => xml.Descendants(c + "lineChart").Single()
                    .Elements(c + "ser").First().Element(c + "cat")!.AddBeforeSelf(point));
            }
            using var input = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(input, default);
            return Render(package);
        }

        static string[] LabelText(PdfPage page) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false)
            .Select(show => show.Text).ToArray();

        static StrokeSegment[] SeriesStrokes(PdfPage page) => NativeSegments(page)
            .Select(segment => segment with { PathIndex = 0 }).ToArray();
    }

    public static void PptxSyntheticChartSeriesLineUsesRoundCapsAndJoins()
    {
        var series = NativeSegments(RenderSeries(string.Empty)).Single();
        TestAssert.Equal("l", series.Operator);
        TestAssert.Equal(1, series.Cap);
        TestAssert.Equal(1, series.Join);
        PdfRectangle clip = series.Clip;
        TestAssert.True(clip.X >= 72d && clip.Y >= 252d && clip.X + clip.Width <= 360.001d &&
            clip.Y + clip.Height <= 468.001d && clip.Width > 0d && clip.Height > 0d,
            "The stroke must be clipped to the plot inside the authored chart frame.");
        TestAssert.True(Math.Abs(series.Start.X - (clip.X + clip.Width / 4d)) < .01d &&
            Math.Abs(series.End.X - (clip.X + clip.Width * .75d)) < .01d &&
            Math.Abs(series.Start.Y - (clip.Y + clip.Height / 2d)) < .01d &&
            Math.Abs(series.End.Y - (clip.Y + clip.Height)) < .01d,
            $"Expected the 2 and 4 values at the centers of the two category slots, found {series.Start} and {series.End} in {clip}.");

        const string decoy = """
            <p:sp><p:nvSpPr><p:cNvPr id="7" name="Decoy"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="6350000" y="3556000"/><a:ext cx="914400" cy="508000"/></a:xfrm>
                <a:prstGeom prst="rect"/><a:noFill/>
                <a:ln w="38100" cap="rnd"><a:solidFill><a:srgbClr val="FC00BE"/></a:solidFill><a:round/></a:ln>
              </p:spPr>
            </p:sp>
            """;
        PdfPage hidden = RenderSeries("<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>", decoy);
        TestAssert.Contains("500 220 72 40 re S", hidden.Content);
        TestAssert.Contains("1 J", hidden.Content);
        TestAssert.Contains("1 j", hidden.Content);
        TestAssert.Equal(0, NativeSegments(hidden).Count());

        static PdfPage RenderSeries(string stroke, string sibling = "")
        {
            using var input = PptxTests.CreateSingleChartPackageStream($$"""
                <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                              xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
                  <c:chart><c:plotArea>
                    <c:lineChart><c:ser>
                      <c:tx><c:strRef><c:strCache><c:pt idx="0"><c:v>Wave</c:v></c:pt></c:strCache></c:strRef></c:tx>
                      {{stroke}}<c:marker><c:symbol val="none"/></c:marker>
                      <c:val><c:numLit><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt></c:numLit></c:val>
                    </c:ser><c:axId val="10"/><c:axId val="20"/></c:lineChart>
                    <c:catAx><c:axId val="10"/><c:axPos val="b"/><c:crossAx val="20"/><c:tickLblPos val="none"/></c:catAx>
                    <c:valAx><c:axId val="20"/><c:scaling><c:max val="4"/><c:min val="0"/></c:scaling>
                      <c:axPos val="l"/><c:crossAx val="10"/>
                    </c:valAx>
                  </c:plotArea></c:chart>
                </c:chartSpace>
                """, siblingShapes: sibling);
            using var package = OoxPackage.Open(input, default);
            return Render(package);
        }
    }

    public static void PptxLineDefaultsInheritThemeAndPreserveDeclaredSmoothing()
    {
        foreach (double basis in new[] { .5d, .75d, 1d })
        foreach (int style in new[] { 2, 18, 26 })
        foreach (int count in new[] { 3, 8 })
        foreach (string? smooth in new string?[] { null, "0", "1" })
        {
            PdfPage page = DefaultProbe(basis, style, count, smooth);
            var segments = NativeSegments(page).ToArray();
            TestAssert.Equal(count - 1, segments.Length);
            foreach (var segment in segments)
            {
                TestAssert.Equal(smooth == "0" ? "l" : "c", segment.Operator);
                TestAssert.Equal(new RgbColor(74, 126, 187), segment.Color);
                double width = basis * (style == 18 ? 5d : style == 26 ? 7d : 3d);
                TestAssert.True(Math.Abs(segment.Width - width) < .001d,
                    "The source theme line supplies the stroke basis; smoothing changes geometry, not paint.");
            }
        }
    }

    public static void PptxLinePartialStrokeAndNoFillPreserveAutomaticMarkersAndKeys()
    {
        foreach (string declaration in new[] { "color", "width", "both", "none" })
        {
            PdfPage page = DefaultProbe(.75d, 2, 8, null, declaration);
            var segments = NativeSegments(page).ToArray();
            TestAssert.Equal(declaration == "none" ? 0 : 7, segments.Length);
            foreach (var segment in segments)
            {
                TestAssert.Equal("c", segment.Operator);
                TestAssert.Equal(declaration is "color" or "both" ? new RgbColor(255, 0, 0) : new RgbColor(74, 126, 187), segment.Color);
                TestAssert.True(Math.Abs(segment.Width - (declaration is "width" or "both" ? 4d : 2.25d)) < .001d,
                    "Authored width wins while an omitted width inherits the theme, including color-only lines.");
            }
            var fills = PptxChartPaletteTests.ReadColoredPaints(page.Content, strokes: false).ToArray();
            TestAssert.Equal(9, fills.Count(c => c == new RgbColor(79, 129, 189)));
            TestAssert.True(LegendNames(page).SequenceEqual(new[] { "Series" }),
                "Keep eight automatic markers and the named key when the line is suppressed or independently colored.");
        }
    }

    public static void PptxLineMissingThemeRetainsItsExistingFallback()
    {
        foreach (string? smooth in new string?[] { null, "0", "1" })
        {
            var segments = NativeSegments(DefaultProbe(null, 2, 3, smooth)).ToArray();
            TestAssert.Equal(2, segments.Length);
            TestAssert.True(segments.All(s => s.Operator == (smooth == "1" ? "c" : "l") &&
                Math.Abs(s.Width - (smooth == "1" ? 3d : 2.25d)) < .001d),
                "Office refuses the missing-theme controls; preserve the established library fallback.");
        }
    }

    public static void PptxLineThemePlaceholderAcceptsXmlWhitespace()
    {
        TestAssert.Equal(DefaultProbe(.75d, 2, 3, null).Content,
            DefaultProbe(.75d, 2, 3, null, themeColorToken: "&#x9; phClr &#xD;").Content);
    }

    private static PdfPage DefaultProbe(double? basis, int style, int count, string? smooth,
        string? declaration = null, string themeColorToken = "phClr")
    {
        string shape = declaration is null ? "" : "<c:spPr><a:ln" + (declaration is "width" or "both" ? " w=\"50800\"" : "") + ">" +
            (declaration is "color" or "both" ? "<a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill>" : "") +
            (declaration == "none" ? "<a:noFill/>" : "") + "</a:ln></c:spPr>";
        string chart = $$"""
            <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
              <c:style val="{{style}}"/><c:chart><c:autoTitleDeleted val="1"/><c:plotArea><c:lineChart><c:varyColors val="0"/>
                <c:ser><c:tx><c:v>Series</c:v></c:tx>{{shape}}
                  <c:cat><c:strLit>{{string.Concat(Enumerable.Range(0, count).Select(i => $"<c:pt idx=\"{i}\"><c:v>P{i}</c:v></c:pt>"))}}</c:strLit></c:cat>
                  <c:val><c:numLit>{{string.Concat(Enumerable.Range(0, count).Select(i => $"<c:pt idx=\"{i}\"><c:v>{i % 3 + 1}</c:v></c:pt>"))}}</c:numLit></c:val>
                  {{(smooth is null ? "" : "<c:smooth val=\"" + smooth + "\"/>")}}
                </c:ser><c:axId val="1"/><c:axId val="2"/></c:lineChart>
                <c:catAx><c:axId val="1"/><c:axPos val="b"/><c:tickLblPos val="none"/></c:catAx>
                <c:valAx><c:axId val="2"/><c:scaling><c:min val="0"/><c:max val="5"/></c:scaling><c:axPos val="l"/><c:tickLblPos val="none"/></c:valAx>
              </c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart>
            </c:chartSpace>
            """;
        var parts = new Dictionary<string, byte[]>
        {
            ["ppt/slides/slide1.xml"] = TestFixtures.Utf8("""
                <p:sld xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                <p:cSld><p:spTree><p:graphicFrame><p:xfrm><a:off x="914400" y="457200"/><a:ext cx="9144000" cy="5486400"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart r:id="rId1"/></a:graphicData></a:graphic></p:graphicFrame></p:spTree></p:cSld></p:sld>
                """)
        };
        if (basis is { } width)
        {
            parts["ppt/_rels/presentation.xml.rels"] = TestFixtures.Utf8(PptxTests.PresentationRelationship().Replace("</Relationships>",
                "<Relationship Id=\"theme\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme\" Target=\"theme/theme1.xml\"/></Relationships>", StringComparison.Ordinal));
            parts["ppt/theme/theme1.xml"] = TestFixtures.Utf8($$"""
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Probe"><a:themeElements>
                  <a:clrScheme name="Probe"><a:dk1><a:srgbClr val="000000"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1><a:accent1><a:srgbClr val="4F81BD"/></a:accent1></a:clrScheme>
                  <a:fontScheme name="Probe"><a:majorFont><a:latin typeface="DejaVu Sans"/></a:majorFont><a:minorFont><a:latin typeface="DejaVu Sans"/></a:minorFont></a:fontScheme>
                  <a:fmtScheme name="Probe"><a:lnStyleLst><a:ln w="{{(long)(width * 12700)}}"><a:solidFill><a:schemeClr val="{{themeColorToken}}"><a:shade val="95000"/><a:satMod val="105000"/></a:schemeClr></a:solidFill></a:ln></a:lnStyleLst></a:fmtScheme>
                </a:themeElements></a:theme>
                """);
        }
        using var stream = PptxTests.CreateSingleChartPackageStream(chart, parts);
        using var package = OoxPackage.Open(stream, default);
        return Render(package);
    }

    public static void PptxColorSaturationPreservesGrayAndTransformOrder()
    {
        RgbColor Transform(string source, string transforms)
        {
            XElement color = XElement.Parse($"<a:srgbClr xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" val=\"{source}\">{transforms}</a:srgbClr>");
            TestAssert.True(RgbColor.TryParse(source, out var initial), "Expected RGB fixture.");
            return PptxColorResolver.ApplyColorTransforms(color, initial);
        }
        TestAssert.Equal(new RgbColor(128, 128, 128), Transform("808080", "<a:satMod val=\"500000\"/>"));
        TestAssert.Equal(new RgbColor(127, 127, 127), Transform("FE0000", "<a:satMod val=\"0\"/>"));
        TestAssert.Equal(new RgbColor(255, 65, 65), Transform("C08080", "<a:satMod val=\"500000\"/>"));
        TestAssert.Equal(Transform("335577", ""), Transform("335577", "<a:satMod val=\"100000\"/>"));
        RgbColor shadeFirst = Transform("FE0000", "<a:shade val=\"50000\"/><a:satMod val=\"0\"/>");
        RgbColor saturationFirst = Transform("FE0000", "<a:satMod val=\"0\"/><a:shade val=\"50000\"/>");
        TestAssert.True(shadeFirst.Red == shadeFirst.Green && shadeFirst.Green == shadeFirst.Blue &&
            saturationFirst.Red == saturationFirst.Green && saturationFirst.Green == saturationFirst.Blue && shadeFirst != saturationFirst,
            "Preserve ordered transformations and HSL lightness when saturation changes.");
    }

    public static void PptxLinePointPaintAndLegendNamesMatchIndependentOffice()
    {
        string directory = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "LinePointStyles"));
        using var reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(directory, "office.json")));
        foreach (var row in reference.RootElement.GetProperty("Rows").EnumerateArray())
        {
            string id = row.GetProperty("Id").GetString()!;
            using var stream = File.OpenRead(Path.Combine(directory, row.GetProperty("Input").GetString()!));
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(stream)));
            stream.Position = 0;
            using var package = OoxPackage.Open(stream, default);
            PdfPage page = Render(package);
            string[] names = LegendNames(page);
            TestAssert.True(names.SequenceEqual(row.GetProperty("LegendNames").EnumerateArray().Select(v => v.GetString()!)), id + ": preserve Office legend-role names and source order.");
            var segments = NativeSegments(page).ToArray();
            var expected = row.GetProperty("Segments").EnumerateArray().ToArray();
            TestAssert.Equal(expected.Length, segments.Length);
            for (int index = 0; index < segments.Length; index++)
            {
                byte[] color = Convert.FromHexString(expected[index].GetProperty("Color").GetString()!);
                int error = Math.Max(Math.Abs(color[0] - segments[index].Color.Red), Math.Max(Math.Abs(color[1] - segments[index].Color.Green), Math.Abs(color[2] - segments[index].Color.Blue)));
                TestAssert.True(error <= reference.RootElement.GetProperty("MaxRgbChannelError").GetInt32(), $"{id} segment{index}: RGB error{error}.");
                TestAssert.True(Math.Abs(segments[index].Width - expected[index].GetProperty("Width").GetDouble()) <= .001d, id + ": preserve segment stroke width.");
                TestAssert.Equal(expected[index].GetProperty("Operator").GetString(), segments[index].Operator);
            }
        }
    }

    public static void PptxLinePointLegendsSharePathAndDataLabelPaint()
    {
        foreach (int count in new[] { 2, 4, 8, 19 })
        foreach (bool keys in new[] { false, true })
        {
            PdfPage explicitOn = Probe(count, "1", keys), omitted = Probe(count, null, keys), off = Probe(count, "0", keys);
            TestAssert.Equal(explicitOn.Content, omitted.Content);
            TestAssert.Equal(count, LegendNames(explicitOn).Length);
            TestAssert.True(LegendNames(explicitOn).SequenceEqual(Enumerable.Range(0, count).Select(i => "P" + i)), "Keep every category key in source order.");
            TestAssert.True(LegendNames(off).SequenceEqual(new[] { "Series" }), "Explicit false keeps a series legend.");
            RgbColor[] paints = PptxChartPaletteTests.ReadColoredPaints(explicitOn.Content, strokes: true).ToArray();
            TestAssert.Equal((keys ? 3 : 2) * count - 1, paints.Length);
            var legend = paints.Skip(count - 1).Take(count).ToArray();
            TestAssert.True(paints.Take(count - 1).SequenceEqual(legend.Skip(1)), "Each incoming segment shares its destination point's legend paint.");
            if (keys) TestAssert.True(legend.SequenceEqual(paints.Skip(2 * count - 1)), "Data-label keys share point paint.");
        }
    }

    public static void PptxLineAutomaticMarkersRetainSeriesNoneAcrossPlotSwitches()
    {
        string[] switches =
        [
            "",
            "<c:marker val=\"0\"/>",
            "<c:marker val=\"1\"/>",
            "<c:marker/>",
            "<c:marker val=\"bogus\"/>"
        ];
        foreach (string plotSwitch in switches)
        {
            var chart = PptxTests.BuildSingleChartScene($$"""
                <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart>
                  {{plotSwitch}}
                  <c:ser/><c:ser><c:marker><c:symbol val="none"/></c:marker></c:ser>
                </c:lineChart></c:plotArea></c:chart></c:chartSpace>
                """)!;
            var plot = chart.Plots.Single();
            TestAssert.Equal(PptxSceneChartMarkerSymbol.Diamond, plot.Series[0].Marker.SymbolKind);
            TestAssert.Equal(7d, plot.Series[0].Marker.Size);
            TestAssert.True(!plot.Series[0].Marker.IsDefined && plot.Series[1].Marker.IsDefined, "Keep source marker provenance.");
            TestAssert.Equal(PptxSceneChartMarkerSymbol.None, plot.Series[1].Marker.SymbolKind);
        }
    }

    public static void PptxLinePointMarkersPreserveDotPositionAcrossPlotAndLegend()
    {
        PdfPage page = Probe(19, "1", keys: false, automaticMarkers: true);
        // Independent19-point Office PDF: points8/17 and their two legend keys
        // paint data-anchored3.48x1.44pt dot rectangles at the default7pt size.
        // Inspect actual painted geometry so a shortened automatic cycle fails.
        var dots = Regex.Matches(page.Content, @"([-\d.]+) ([-\d.]+) 3\.48 1\.44 re f");
        TestAssert.Equal(4, dots.Count);
        var strokes = new List<string>();
        _ = PptxChartPaletteTests.ReadColoredPaints(page.Content, strokes.Add, strokes: true).ToArray();
        var incoming = strokes.Take(18).Select(line => line.Split(' ')).ToArray();
        double Number(string value) => double.Parse(value, CultureInfo.InvariantCulture);
        foreach (int edge in new[] { 6, 15 })
        {
            double x = Number(incoming[edge][3]), y = Number(incoming[edge][4]);
            TestAssert.True(dots.Cast<Match>().Any(dot => Math.Abs(Number(dot.Groups[1].Value) - x) < .002d &&
                Math.Abs(Number(dot.Groups[2].Value) - (y - .72d)) < .002d),
                "Dots follow source points8/17; a nine-symbol cycle must not swap dot and dash.");
        }
        TestAssert.Equal(19, LegendNames(page).Length);
    }

    private static PdfPage Probe(int count, string? vary, bool keys, bool automaticMarkers = false)
    {
        string labels = string.Concat(Enumerable.Range(0, count).Select(i => $"<c:pt idx=\"{i}\"><c:v>P{i}</c:v></c:pt>"));
        string values = string.Concat(Enumerable.Range(0, count).Select(i => $"<c:pt idx=\"{i}\"><c:v>4</c:v></c:pt>"));
        string chart = $$"""
            <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart><c:plotArea><c:lineChart>
              {{(vary is null ? "" : "<c:varyColors val=\"" + vary + "\"/>")}}
              <c:ser><c:tx><c:v>Series</c:v></c:tx>{{(automaticMarkers ? "" : "<c:marker><c:symbol val=\"none\"/></c:marker>")}}
                <c:cat><c:strLit><c:ptCount val="{{count}}"/>{{labels}}</c:strLit></c:cat>
                <c:val><c:numLit><c:ptCount val="{{count}}"/>{{values}}</c:numLit></c:val></c:ser>
              {{(keys ? "<c:dLbls><c:showLegendKey val=\"1\"/><c:showVal val=\"0\"/></c:dLbls>" : "")}}
              <c:axId val="1"/><c:axId val="2"/>
            </c:lineChart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:tickLblPos val="none"/></c:catAx>
              <c:valAx><c:axId val="2"/><c:scaling><c:min val="0"/><c:max val="5"/></c:scaling><c:axPos val="l"/><c:tickLblPos val="none"/></c:valAx>
            </c:plotArea><c:legend><c:legendPos val="b"/></c:legend></c:chart></c:chartSpace>
            """;
        var parts = new Dictionary<string, byte[]>
        {
            ["ppt/charts/_rels/chart1.xml.rels"] = TestFixtures.Utf8("""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="colors" Type="http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" Target="colors.xml"/></Relationships>
                """),
            ["ppt/charts/colors.xml"] = TestFixtures.Utf8("""
                <cs:colorStyle xmlns:cs="http://schemas.microsoft.com/office/drawing/2012/chartStyle" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" meth="cycle"><a:srgbClr val="156082"/><a:srgbClr val="E97132"/><a:srgbClr val="196B24"/><a:srgbClr val="0F9ED5"/><a:srgbClr val="A02B93"/><a:srgbClr val="4EA72E"/></cs:colorStyle>
                """)
        };
        using var stream = PptxTests.CreateSingleChartPackageStream(chart, parts);
        using var package = OoxPackage.Open(stream, default);
        return Render(package);
    }

    private static PdfPage Render(OoxPackage package) => new PptxRenderer(new PortableRenderingTests.PinnedResolver())
        .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default).ToBlockingEnumerable().Single();

    private static string[] LegendNames(PdfPage page)
    {
        return DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
            fontResourceFilter: name => name.StartsWith("CL", StringComparison.Ordinal) && name.Length > 2 && char.IsAsciiDigit(name[2]))
            .Select(show => show.Text).ToArray();
    }

    private readonly record struct StrokeState(RgbColor Color, double Width, double Opacity, int Cap, int Join, PdfRectangle Clip);

    internal readonly record struct StrokeSegment(RgbColor Color, double Width, double Opacity, string Operator, int Cap, int Join,
        (double X, double Y) Start, (double X, double Y) End, PdfRectangle Clip, int PathIndex);

    // These fixtures use segments over 40pt wide and shorter markers and keys.
    private static IEnumerable<StrokeSegment> NativeSegments(PdfPage page) =>
        ReadStrokeSegments(page).Where(segment => segment.Opacity > 0d &&
            Math.Abs(segment.End.X - segment.Start.X) > 40d &&
            (segment.Color.Red != segment.Color.Green || segment.Color.Green != segment.Color.Blue));

    // Read the graphics state at the generated PDF's line and curve strokes.
    internal static IEnumerable<StrokeSegment> ReadStrokeSegments(PdfPage page)
    {
        var stroke = new StrokeState(default, 1d, 1d, 0, 0, new PdfRectangle(0d, 0d, page.Width, page.Height));
        var states = new Stack<StrokeState>();
        var edges = new List<(string Operator, (double X, double Y) Start, (double X, double Y) End)>();
        (double X, double Y) current = default;
        int pathIndex = 0;
        foreach (string raw in page.Content.Split('\n'))
        {
            string line = raw.Trim(); string[] words = line.Split(' ', StringSplitOptions.RemoveEmptyEntries);
            if (words.Length == 0) continue;
            string op = words[^1];
            double N(int index) => double.Parse(words[index], CultureInfo.InvariantCulture);
            if (line == "q") states.Push(stroke);
            else if (line == "Q") stroke = states.Pop();
            else if (op == "RG")
            {
                var color = new RgbColor((byte)Math.Round(N(0) * 255), (byte)Math.Round(N(1) * 255), (byte)Math.Round(N(2) * 255));
                stroke = stroke with { Color = color };
            }
            else if (op == "G")
            {
                byte gray = (byte)Math.Round(N(0) * 255d);
                stroke = stroke with { Color = new RgbColor(gray, gray, gray) };
            }
            else if (op == "w") stroke = stroke with { Width = N(0) };
            else if (op == "J") stroke = stroke with { Cap = (int)N(0) };
            else if (op == "j") stroke = stroke with { Join = (int)N(0) };
            else if (op == "gs")
            {
                var resource = page.ExtGStates.Single(state => state.ResourceName == words[0][1..]);
                stroke = stroke with { Opacity = resource.StrokeAlpha };
            }
            else if (words.Length == 7 && words[4] == "re" && (words[5] is "W" or "W*") && op == "n")
            {
                stroke = stroke with { Clip = new PdfRectangle(N(0), N(1), N(2), N(3)) };
            }
            else if (op == "m") current = (N(0), N(1));
            else if (op is "l" or "c")
            {
                int endpoint = op == "c" ? 4 : 0;
                var next = (N(endpoint), N(endpoint + 1));
                edges.Add((op, current, next));
                current = next;
            }

            if (op is "S" or "s")
            {
                if (words.Length == 7 && words[2] == "m" && words[5] == "l")
                    edges.Add(("l", (N(0), N(1)), (N(3), N(4))));
                foreach (var edge in edges)
                    yield return new StrokeSegment(stroke.Color, stroke.Width, stroke.Opacity, edge.Operator, stroke.Cap, stroke.Join,
                        edge.Start, edge.End, stroke.Clip, pathIndex);
                pathIndex++;
                edges.Clear();
            }
            else if (op is "n" or "f" or "f*") edges.Clear();
        }

    }
}
