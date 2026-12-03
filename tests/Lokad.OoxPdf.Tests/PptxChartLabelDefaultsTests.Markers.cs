using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxChartLabelDefaultsTests
{
    public static void PptxComposedLinePointMarkerReplacesOnlyItsOwnPlotMarker()
    {
        string fixture = Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "ComposedAxes", "shared-column-line.pptx");
        var parts = PptxInheritanceFixture.ReadParts(fixture);
        var original = PaintDiamonds(Render());
        TestAssert.Equal(8, original.Length);

        const int pointIndex = 2;
        PptxInheritanceFixture.Edit(parts, "ppt/charts/chart1.xml", xml =>
            xml.Descendants(C + "lineChart").Single().Element(C + "ser")!.Element(C + "cat")!.AddBeforeSelf(
                XElement.Parse($"<point xmlns:c=\"{C}\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">{PointMarker(pointIndex, RedMarker)}</point>").Elements()));
        PdfPage edited = Render();
        var square = MarkerRectangles(edited, new RgbColor(255, 0, 0)).Single();
        TestAssert.True(Math.Abs(square.Width - 5.04d) < .002d && Math.Abs(square.Height - 5.04d) < .002d,
            "The authored W3 square uses the point marker's own default size.");
        TestAssert.True(Math.Abs(square.X + square.Width / 2d - original[pointIndex].X) < .002d &&
            Math.Abs(square.Y + square.Height / 2d - original[pointIndex].Y) < .002d,
            "The square is painted at the original W3 marker center.");
        TestAssert.True(PaintDiamonds(edited).SequenceEqual(original.Where((_, index) => index != pointIndex)),
            "The other seven markers keep their appearance and position.");

        PdfPage Render()
        {
            PdfPage page = default;
            PptxInheritanceFixture.WithDeck(parts, (document, package) => page =
                new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                    .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single());
            return page;
        }

        static (double X, double Y)[] PaintDiamonds(PdfPage page) => Regex.Matches(page.Content,
            @"0\.753 0\.314 0\.302 rg\s+([0-9.]+) [0-9.]+ m\s+[0-9.]+ ([0-9.]+) l")
            .Select(match => (double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture),
                double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture))).ToArray();
    }

    public static void PptxComposedLineLabelsTrackTheirMarkers()
    {
        string cases = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "ComposedAxes"));
        XNamespace c = OoxNamespaces.ChartNamespace;
        foreach (var (source, reversedAxis, columnsReversed, lineReversed) in new[]
        {
            ("shared-column-line", -1, false, false), ("distinct-secondary", -1, false, false),
            ("shared-column-line", 0, true, true), ("shared-line-column", 0, true, true),
            ("distinct-secondary", 0, true, false), ("distinct-secondary", 1, false, false)
        })
        {
            var parts = PptxInheritanceFixture.ReadParts(Path.Combine(cases, source + ".pptx"));
            string[] values = [];
            PptxInheritanceFixture.Edit(parts, "ppt/charts/chart1.xml", xml =>
            {
                var line = xml.Descendants(c + "lineChart").Single();
                if (reversedAxis >= 0)
                    xml.Descendants(c + "catAx").ElementAt(reversedAxis).Element(c + "scaling")!
                        .Element(c + "orientation")!.SetAttributeValue("val", "maxMin");
                values = line.Element(c + "ser")!.Element(c + "val")!.Descendants(c + "v")
                    .Select(value => value.Value).ToArray();
                line.Element(c + "axId")!.AddBeforeSelf(new XElement(c + "dLbls",
                    new XElement(c + "dLblPos", new XAttribute("val", "ctr")),
                    new XElement(c + "showLegendKey", new XAttribute("val", 0)),
                    new XElement(c + "showVal", new XAttribute("val", 1)),
                    new XElement(c + "showCatName", new XAttribute("val", 0)),
                    new XElement(c + "showSerName", new XAttribute("val", 0))));
            });
            PptxInheritanceFixture.WithDeck(parts, (document, package) =>
            {
                PdfPage page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                    .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
                // Both retained Office charts use the same red diamonds. A
                // diamond's first vertex has its center's horizontal origin.
                double[] markerX = Regex.Matches(page.Content, @"0\.753 0\.314 0\.302 rg\s+([0-9.]+) [0-9.]+ m")
                    .Select(match => double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture)).ToArray();
                TestAssert.Equal(8, markerX.Length);
                TestAssert.Equal(markerX.Length, values.Length);
                var labels = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
                    fontResourceFilter: name => name.StartsWith("CLD", StringComparison.Ordinal));
                TestAssert.True(markerX.SequenceEqual(lineReversed ? markerX.OrderDescending() : markerX.Order()),
                    $"Each line marker follows its source category order in {source}.");
                if (columnsReversed)
                {
                    var captions = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
                        fontResourceFilter: name => name.StartsWith("CCA", StringComparison.Ordinal));
                    var columns = Regex.Matches(page.Content, @"0\.31 0\.506 0\.741 rg\s+([0-9.]+) [0-9.]+ ([0-9.]+) [0-9.]+ re f");
                    TestAssert.Equal(values.Length, columns.Count);
                    for (int i = 0; i < values.Length; i++)
                    {
                        var caption = captions.Single(show => show.Text == $"W{i + 1}");
                        double columnX = double.Parse(columns[i].Groups[1].Value, CultureInfo.InvariantCulture) +
                            double.Parse(columns[i].Groups[2].Value, CultureInfo.InvariantCulture) / 2d;
                        double captionX = caption.X + caption.Font.MeasureTextPoints(caption.Text, caption.Size) / 2d;
                        double expectedSlot = markerX[lineReversed ? i : values.Length - 1 - i];
                        TestAssert.True(Math.Abs(columnX - expectedSlot) < .02d && Math.Abs(captionX - columnX) < 1d,
                            $"Column and caption W{i + 1} follow their declared category axis in {source}.");
                    }
                }
                for (int i = 0; i < values.Length; i++)
                {
                    var label = labels.Single(show => show.Text == values[i]);
                    double labelX = label.X + label.Font.MeasureTextPoints(label.Text, label.Size) / 2d;
                    TestAssert.True(Math.Abs(labelX - markerX[i]) < 1d,
                        $"The visible value {values[i]} is centered on its line marker in {source}.");
                }
            });
        }
    }

    public static void PptxSceneRetainsNestedPointMarkerSourceAndDefaultState()
    {
        string[] markers = ["", "<c:spPr/>", "<c:symbol val=\"square\"/><c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></c:spPr>",
            "<c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></c:spPr>", "<c:symbol val=\"none\"/><c:size val=\"12\"/>"];
        foreach (string marker in markers)
        {
            XDocument xml = MarkerSource([PointMarker(1, marker)]);
            var point = PptxTests.BuildSingleChartScene(xml.ToString())!.Plots[0].Series[0].PointStyles.Single();
            TestAssert.True(point.Marker is { IsDefined: true }, "Even an ignored empty marker retains container presence.");
            TestAssert.Equal(marker.Contains("symbol", StringComparison.Ordinal), point.Marker!.SymbolSpecified);
            TestAssert.Equal(marker is not ("" or "<c:spPr/>"), point.HasMarkerAppearance);
            TestAssert.Equal(marker.Contains("size", StringComparison.Ordinal) ? 12d : point.Marker.SymbolSpecified ? 5d : 7d, point.Marker.Size);
            TestAssert.Equal(marker.Contains("size", StringComparison.Ordinal) ? "12" : null, point.Marker.SizeValue);
            if (!marker.Contains("symbol", StringComparison.Ordinal)) TestAssert.Equal(PptxSceneChartMarkerSymbol.Square, point.Marker.SymbolKind);
        }
    }

    public static void PptxPointMarkersPaintPlotAndKeysWithoutColorVariation()
    {
        foreach (bool vary in new[] { false, true })
        foreach (int index in new[] { 0, 2 })
        {
            var page = RenderChartPage(MarkerSource([PointMarker(index, RedMarker)], vary: vary));
            var red = MarkerRectangles(page, new RgbColor(255, 0, 0));
            TestAssert.Equal(2, red.Length);
            TestAssert.True(red.All(r => Math.Abs(r.Width - 5.04d) < .002d && Math.Abs(r.Height - 5.04d) < .002d),
                "The independently observed point-container default is nominal5 for both plot and key.");
        }
    }

    public static void PptxPointMarkerDefaultsDoNotInheritSeriesSizeOrEmptyContainers()
    {
        foreach (int size in new[] { 7, 18 })
        {
            var plain = RenderChartPage(MarkerSource([""], seriesSize: size, legend: true));
            foreach (string empty in new[] { "", "<c:spPr/>" })
                TestAssert.Equal(plain.Content, RenderChartPage(MarkerSource([PointMarker(1, empty)], seriesSize: size, legend: true)).Content);
            var own = RenderChartPage(MarkerSource([PointMarker(1, RedMarker)], seriesSize: size));
            TestAssert.Equal(2, MarkerRectangles(own, new RgbColor(255, 0, 0)).Length);
            TestAssert.True(MarkerRectangles(own, new RgbColor(255, 0, 0)).All(r => Math.Abs(r.Width - 5.04d) < .002d),
                "A defined point marker owns the default size rather than borrowing the series size.");
            string formatOnly = RedMarker.Replace("<c:symbol val=\"square\"/>", "", StringComparison.Ordinal);
            var inherited = RenderChartPage(MarkerSource([PointMarker(1, formatOnly)], seriesSize: size));
            double[] dimensions = MarkerRectangles(inherited, new RgbColor(255, 0, 0)).Select(r => r.Width).Order().ToArray();
            TestAssert.Equal(2, dimensions.Length);
            TestAssert.True(Math.Abs(dimensions[0] - (size == 7 ? 6.96d : 9.96d)) < .002d && Math.Abs(dimensions[1] - (size == 7 ? 6.96d : 18d)) < .002d,
                "Formatting without a point symbol keeps series geometry; key bounds stay independent.");
        }
    }

    public static void PptxPointMarkersKeepSeriesAndSparseSourceOwnership()
    {
        const string green = "<c:symbol val=\"square\"/><c:spPr><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></c:spPr>";
        var page = RenderChartPage(MarkerSource([PointMarker(0, RedMarker), PointMarker(2, green)], sparse: true, legend: true));
        TestAssert.Equal(1, MarkerRectangles(page, new RgbColor(255, 0, 0)).Length);
        TestAssert.Equal(1, MarkerRectangles(page, new RgbColor(0, 255, 0)).Length);
        TestAssert.Equal("ActualSecond", MarkerLegendText(page));
        var single = RenderChartPage(MarkerSource([PointMarker(2, RedMarker)], sparse: true));
        TestAssert.Equal(2, MarkerRectangles(single, new RgbColor(255, 0, 0)).Length);
    }

    public static void PptxPointAppearanceControlsLegendIdentityWithoutChangingSeriesColors()
    {
        var plain = RenderChartPage(MarkerSource([""], legend: true));
        TestAssert.Equal("Actual", MarkerLegendText(plain));
        var owned = RenderChartPage(MarkerSource([PointMarker(1, RedMarker)], legend: true));
        TestAssert.Equal("W1W2W3", MarkerLegendText(owned));
        TestAssert.Equal(3, MarkerRectangles(owned, new RgbColor(255, 0, 0)).Length);
    }

    public static void PptxPointMarkerKeysKeepIndependentSizeBoundsAcrossTextSizes()
    {
        string large = RedMarker.Replace("<c:spPr>", "<c:size val=\"12\"/><c:spPr>", StringComparison.Ordinal);
        foreach (int font in new[] { 9, 18, 36 })
        {
            // Native controls vary the label font while the chart root stays18.
            // Changing the root instead changes the key's independent capacity.
            var xml = MarkerSource([PointMarker(1, large)]);
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            xml.Descendants(C + "dLbls").Single().Add(new XElement(C + "txPr",
                new XElement(a + "p", new XElement(a + "pPr", new XElement(a + "defRPr", new XAttribute("sz", font * 100))))));
            var page = RenderChartPage(xml);
            double[] sizes = MarkerRectangles(page, new RgbColor(255, 0, 0)).Select(r => r.Width).Order().ToArray();
            TestAssert.Equal(2, sizes.Length);
            TestAssert.True(Math.Abs(sizes[0] - 9.96d) < .002d && Math.Abs(sizes[1] - 12d) < .002d,
                "Native point-size12/font9,18,36 controls retain nominal10 key bounds and authored plot bounds.");
        }
    }

    public static void PptxPointMarkerNoFillAndNoneKeepVisibleTextAndPathPaint()
    {
        int filled = PptxChartPaletteTests.ReadColoredPaints(RenderChartPage(MarkerSource([PointMarker(1, RedMarker)])).Content).Count();
        foreach (string marker in new[] { "<c:symbol val=\"none\"/>", "<c:symbol val=\"square\"/><c:spPr><a:noFill/></c:spPr>" })
        {
            var page = RenderChartPage(MarkerSource([PointMarker(1, marker)]));
            TestAssert.Equal(0, MarkerRectangles(page, new RgbColor(255, 0, 0)).Length);
            TestAssert.Equal(filled - 2, PptxChartPaletteTests.ReadColoredPaints(page.Content).Count());
            string labels = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, false,
                fontResourceFilter: resource => resource.StartsWith("CLD", StringComparison.Ordinal)).Select(s => s.Text));
            TestAssert.Equal("243", labels);
        }
    }

    public static void PptxSeriesAndMarkerNoFillKeepPointOverridesAndLabels()
    {
        XNamespace drawing = OoxNamespaces.DrawingNamespace;
        foreach (string orientation in new[] { "bar", "col", "line" })
        {
            XDocument source;
            XElement owner;
            if (orientation == "line")
            {
                source = MarkerSource([PointMarker(1, RedMarker)]);
                owner = source.Descendants(C + "ser").Single().Element(C + "marker")!;
            }
            else
            {
                const string flags = """
                    <c:dLbls><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/>
                      <c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>
                    """;
                var (_, plot) = Source(flags);
                plot.AddFirst(new XElement(C + "barDir", new XAttribute("val", orientation)));
                source = plot.Document!;
                owner = plot.Element(C + "ser")!;
                owner.Element(C + "cat")!.AddBeforeSelf(new XElement(C + "dPt",
                    new XElement(C + "idx", new XAttribute("val", 1)),
                    new XElement(C + "spPr",
                        new XElement(drawing + "solidFill", new XElement(drawing + "srgbClr", new XAttribute("val", "FF0000"))))));
            }

            var shape = new XElement(C + "spPr", new XElement(drawing + "noFill"));
            owner.Element(C + (orientation == "line" ? "size" : "tx"))!.AddAfterSelf(shape);
            PdfPage authored = RenderChartPage(source);

            shape.ReplaceNodes(new XElement(drawing + "solidFill",
                new XElement(drawing + "srgbClr", new XAttribute("val", "000000"),
                    new XElement(drawing + "alpha", new XAttribute("val", "0")))));
            TestAssert.Equal(RenderChartPage(source).Content, authored.Content);

            shape.RemoveNodes();
            int painted = PptxChartPaletteTests.ReadColoredPaints(authored.Content).Count();
            TestAssert.True(PptxChartPaletteTests.ReadColoredPaints(RenderChartPage(source).Content).Count() > painted,
                $"An omitted fill retains automatic paint for the {orientation} series.");
            TestAssert.True(PptxChartPaletteTests.ReadColoredPaints(authored.Content).Contains(new RgbColor(255, 0, 0)),
                $"The {orientation} series preserves the authored point override.");
            string labelFont = orientation == "line" ? "CLD" : "CBD";
            var labels = DocxCommentsTests.ReadEmbeddedGlyphTextShows(authored, false,
                fontResourceFilter: resource => resource.StartsWith(labelFont, StringComparison.Ordinal));
            TestAssert.Equal("234", new string(labels.SelectMany(show => show.Text).Order().ToArray()));
        }
    }

    private const string RedMarker = "<c:symbol val=\"square\"/><c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></c:spPr>";

    private static string PointMarker(int index, string marker) => $"<c:dPt><c:idx val=\"{index}\"/><c:marker>{marker}</c:marker></c:dPt>";

    private static string MarkerLegendText(PdfPage page) => string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, false,
        fontResourceFilter: resource => resource.StartsWith("CL", StringComparison.Ordinal) && !resource.StartsWith("CLD", StringComparison.Ordinal)).Select(s => s.Text));

    internal static (double X, double Y, double Width, double Height)[] MarkerRectangles(PdfPage page, RgbColor paint)
    {
        var paths = new List<string>();
        var colors = PptxChartPaletteTests.ReadColoredPaints(page.Content, paths.Add).ToArray();
        return colors.Select((color, i) => (color, path: paths[i])).Where(x => x.color == paint && x.path.EndsWith(" re f", StringComparison.Ordinal))
            .Select(x => x.path[..^5].Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(v => double.Parse(v, CultureInfo.InvariantCulture)).ToArray())
            .Select(v => (v[0], v[1], v[2], v[3])).ToArray();
    }

    private static XDocument MarkerSource(string[] points, bool vary = false, int seriesSize = 7, bool legend = false, bool sparse = false, int fontSize = 18)
    {
        string flags = string.Concat(Components.Select(c => $"<c:{c.Element} val=\"{(c.Property is "ShowValue" or "ShowLegendKey" ? 1 : 0)}\"/>"));
        var (_, plot) = Source("<c:dLbls>" + flags + "</c:dLbls>");
        plot.Name = C + "lineChart";
        plot.AddFirst(new XElement(C + "varyColors", new XAttribute("val", vary ? 1 : 0)));
        XElement prototype = new(plot.Element(C + "ser")!);
        plot.Elements(C + "ser").Remove();
        for (int i = 0; i < points.Length; i++)
        {
            XElement series = new(prototype);
            series.Element(C + "idx")!.SetAttributeValue("val", i);
            series.Element(C + "order")!.SetAttributeValue("val", i);
            series.Element(C + "tx")!.Element(C + "v")!.Value = i == 0 ? "Actual" : "Second";
            series.AddFirst(new XElement(C + "marker", new XElement(C + "symbol", new XAttribute("val", "square")), new XElement(C + "size", new XAttribute("val", seriesSize))));
            if (points[i].Length != 0)
                series.Add(XElement.Parse("<c:holder xmlns:c=\"" + C + "\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" + points[i] + "</c:holder>").Elements());
            if (sparse && i == 0) series.Element(C + "val")!.Descendants(C + "pt").Single(p => (string?)p.Attribute("idx") == "1").Remove();
            if (i != 0)
                foreach (var value in series.Element(C + "val")!.Descendants(C + "v"))
                    value.Value = (double.Parse(value.Value, CultureInfo.InvariantCulture) * .7d).ToString(CultureInfo.InvariantCulture);
            plot.Add(series);
        }
        var chart = plot.Parent!.Parent!;
        chart.AddFirst(new XElement(C + "autoTitleDeleted", new XAttribute("val", 1)));
        if (legend) chart.Add(new XElement(C + "legend", new XElement(C + "legendPos", new XAttribute("val", "r")), new XElement(C + "overlay", new XAttribute("val", 0))));
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        plot.Document!.Root!.Element(C + "txPr")!.Descendants(a + "defRPr").Single().SetAttributeValue("sz", fontSize * 100);
        return new XDocument(plot.Document);
    }
}
