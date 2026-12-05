using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxScatterIntervalTests
{
    public static void PptxScatterMarkersFollowSparseSourceIndices()
    {
        const string chartPart = "ppt/charts/chart1.xml";
        var parts = ReadChartParts("pptx-ladder-11-chart-scatter-clusters-port.pptx");
        var xml = XDocument.Parse(Encoding.UTF8.GetString(parts[chartPart]));
        XElement series = xml.Descendants(CurveC + "scatterChart").Single().Elements(CurveC + "ser").First();
        foreach (string values in new[] { "xVal", "yVal" })
            series.Element(CurveC + values)!.Descendants(CurveC + "pt").Single(point => (int?)point.Attribute("idx") == 1).Remove();

        var fonts = new PortableRenderingTests.PinnedResolver();
        PdfPage baseline = Render();
        var diamonds = FirstSeriesDiamonds(baseline);
        TestAssert.Equal(4, diamonds.Length);
        string[] legend = BubbleText(baseline, "CL");
        TestAssert.Contains("Cluster A", string.Concat(legend));
        TestAssert.Contains("Cluster B", string.Concat(legend));

        XNamespace a = OoxNamespaces.DrawingNamespace;
        var symbol = new XElement(CurveC + "symbol", new XAttribute("val", "square"));
        var pointIndex = new XElement(CurveC + "idx", new XAttribute("val", 2));
        series.Element(CurveC + "xVal")!.AddBeforeSelf(new XElement(CurveC + "dPt", pointIndex,
            new XElement(CurveC + "marker", symbol, new XElement(CurveC + "size", new XAttribute("val", 12)),
                new XElement(CurveC + "spPr", new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "FF0000"))),
                    new XElement(a + "ln", new XElement(a + "noFill"))))));
        PdfPage square = Render();
        var red = new RgbColor(255, 0, 0);
        var marker = PptxChartLabelDefaultsTests.MarkerRectangles(square, red).Single();
        TestAssert.Equal(12d, marker.Width);
        TestAssert.Equal(12d, marker.Height);
        TestAssert.True(Math.Abs(marker.X + marker.Width / 2d - diamonds[1].X) < 0.002d &&
            Math.Abs(marker.Y + marker.Height / 2d - diamonds[1].Y) < 0.002d,
            "Source point 2 keeps its center after the earlier point is absent.");

        symbol.SetAttributeValue("val", "none");
        PdfPage hidden = Render();
        TestAssert.Equal(0, PptxChartLabelDefaultsTests.MarkerRectangles(hidden, red).Length);
        foreach (PdfPage page in new[] { square, hidden })
        {
            TestAssert.True(FirstSeriesDiamonds(page).SequenceEqual(diamonds.Where((_, index) => index != 1)),
                "Only the source point's previous marker disappears.");
            TestAssert.True(legend.SequenceEqual(BubbleText(page, "CL")),
                "Point markers leave the series legend text unchanged.");
        }

        pointIndex.SetAttributeValue("val", 1);
        TestAssert.Equal(baseline.Content, Render().Content);

        PdfPage Render()
        {
            parts[chartPart] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            using var stream = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(stream, fonts);
        }

        static (double X, double Y)[] FirstSeriesDiamonds(PdfPage page) => Regex.Matches(page.Content,
            @"0\.31 0\.506 0\.741 rg\s+([-\d.]+) [-\d.]+ m\s+[-\d.]+ ([-\d.]+) l")
            .Select(match => (double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture),
                double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture))).ToArray();
    }

    public static void PptxScatterConnectionOpacityDoesNotHideAuthoredPointMarker()
    {
        const string chartPart = "ppt/charts/chart1.xml";
        var parts = ReadChartParts("pptx-ladder-11-chart-scatter-clusters-port.pptx");
        var xml = XDocument.Parse(Encoding.UTF8.GetString(parts[chartPart]));
        XElement series = xml.Descendants(CurveC + "scatterChart").Single().Elements(CurveC + "ser").First();
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XElement connection = series.Element(CurveC + "spPr")!.Element(a + "ln")!;
        TestAssert.True(connection.Element(a + "noFill") is not null, "The donor starts with its connection hidden.");
        var markerColor = new XElement(a + "srgbClr", new XAttribute("val", "FF00FF"));
        series.Element(CurveC + "xVal")!.AddBeforeSelf(new XElement(CurveC + "dPt",
            new XElement(CurveC + "idx", new XAttribute("val", 2)),
            new XElement(CurveC + "marker",
                new XElement(CurveC + "symbol", new XAttribute("val", "plus")),
                new XElement(CurveC + "size", new XAttribute("val", 10)),
                new XElement(CurveC + "spPr", new XElement(a + "noFill"),
                    new XElement(a + "ln", new XAttribute("w", 38100),
                        new XElement(a + "solidFill", markerColor))))));

        var fonts = new PortableRenderingTests.PinnedResolver();
        PdfPage hiddenConnection = Render();
        var marker = ReadMarker(hiddenConnection);
        TestAssert.Equal(2, marker.Length);
        TestAssert.True(marker.All(stroke => stroke.Width == 3d && stroke.Opacity == 1d),
            "The point owns an opaque 3-point outline.");
        string[] labels = BubbleText(hiddenConnection, "CL");
        TestAssert.Contains("Cluster A", string.Concat(labels));
        TestAssert.Contains("Cluster B", string.Concat(labels));

        var alpha = new XElement(a + "alpha", new XAttribute("val", 100000));
        connection.ReplaceNodes(new XElement(a + "solidFill",
            new XElement(a + "srgbClr", new XAttribute("val", "123456"), alpha)));
        PdfPage opaquePage = Render();
        var opaque = ReadConnection(opaquePage);
        TestAssert.True(opaque.Length > 0, "The opaque connection paints the connecting path.");
        foreach (int opacity in new[] { 100000, 0, 50000 })
        {
            alpha.SetAttributeValue("val", opacity);
            PdfPage page = opacity == 100000 ? opaquePage : Render();
            TestAssert.True(marker.SequenceEqual(ReadMarker(page)),
                "Changing the series connection opacity must leave both point-marker strokes intact.");
            TestAssert.True(labels.SequenceEqual(BubbleText(page, "CL")), "The series labels keep their text.");
            var strokes = ReadConnection(page);
            if (opacity == 0)
            {
                TestAssert.Equal(0, strokes.Length);
            }
            else
            {
                TestAssert.True(opaque.Select(stroke => (stroke.Start, stroke.End, stroke.Width))
                    .SequenceEqual(strokes.Select(stroke => (stroke.Start, stroke.End, stroke.Width))),
                    "The visible connecting path retains its geometry.");
                TestAssert.True(strokes.All(stroke => stroke.Opacity == opacity / 100000d),
                    "The connection retains its authored opacity.");
            }
        }

        markerColor.Add(new XElement(a + "alpha", new XAttribute("val", 65000)));
        TestAssert.True(marker.Select(stroke => (stroke.Width, 0.65d, stroke.Start, stroke.End))
            .SequenceEqual(ReadMarker(Render())), "Only the marker's own opacity controls its strokes.");

        PdfPage Render()
        {
            parts[chartPart] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
            using var stream = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(stream, fonts);
        }

        static (double Width, double Opacity, (double X, double Y) Start, (double X, double Y) End)[] ReadMarker(PdfPage page) =>
            PptxLinePointStyleTests.ReadStrokeSegments(page).Where(stroke => stroke.Color == new RgbColor(255, 0, 255))
                .Select(stroke => (stroke.Width, stroke.Opacity, stroke.Start, stroke.End)).ToArray();

        static PptxLinePointStyleTests.StrokeSegment[] ReadConnection(PdfPage page) =>
            PptxLinePointStyleTests.ReadStrokeSegments(page).Where(stroke => stroke.Color == new RgbColor(18, 52, 86) &&
                Math.Abs(stroke.End.X - stroke.Start.X) > 20d).ToArray();
    }

    public static void PptxScatterAndBubbleOutlinesFollowTheirAuthoredValueAxes()
    {
        var defaultColor = new RgbColor(90, 90, 90);
        var authoredColor = new RgbColor(255, 0, 255);
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (bool bubble in new[] { false, true })
        {
            var source = bubble
                ? PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-11-chart-bubble-port.pptx"),
                    "869A31FA10BE32C9056A1D443A941F15FDD1309E3F5A29E1ED83466238B17697")
                : PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-11-chart-scatter-clusters-port.pptx"),
                    "839FE4E213AD867622C479CC5C2228DAB7C1256C6BC06B02BD60701B2A42D90B");
            // Exercise the Y outline on scatter and the X outline on bubble.
            PdfPage baseline = Render(source);
            var baselineStrokes = PptxLinePointStyleTests.ReadStrokeSegments(baseline).ToArray();
            var target = baselineStrokes.Single(stroke => stroke.Color == defaultColor && stroke.Width == 0.75d &&
                (bubble ? stroke.End.Y == stroke.Start.Y && stroke.End.X - stroke.Start.X > 100d
                    : stroke.End.X == stroke.Start.X && stroke.End.Y - stroke.Start.Y > 100d));
            var otherStrokes = baselineStrokes.Where(stroke => stroke != target).Select(Paint).ToArray();
            var captions = Captions(baseline).ToArray();
            var fills = PptxChartPaletteTests.ReadColoredPaints(baseline.Content).ToArray();
            TestAssert.True(captions.Length > 0 && fills.Length > 0,
                "The baseline has visible captions and series paint.");
            int?[] opacities = bubble ? [45000, null] : [100000, 45000, 0, null];
            foreach (int? opacity in opacities)
            {
                var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
                PptxInheritanceFixture.Edit(parts, "ppt/charts/chart1.xml", xml =>
                {
                    XNamespace a = OoxNamespaces.DrawingNamespace;
                    string side = bubble ? "b" : "l";
                    XElement axis = xml.Descendants(CurveC + "valAx").Single(item =>
                        (string?)item.Element(CurveC + "axPos")?.Attribute("val") == side);
                    TestAssert.True(axis.Element(CurveC + "spPr") is null,
                        "The baseline axis uses automatic paint.");
                    XElement paint = opacity is int alpha
                        ? new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "FF00FF"),
                            new XElement(a + "alpha", new XAttribute("val", alpha))))
                        : new XElement(a + "noFill");
                    (axis.Element(CurveC + "txPr") ?? axis.Element(CurveC + "crossAx")!)
                        .AddBeforeSelf(new XElement(CurveC + "spPr", new XElement(a + "ln", new XAttribute("w", 47625), paint)));
                });

                PdfPage page = Render(parts);
                var strokes = PptxLinePointStyleTests.ReadStrokeSegments(page).ToArray();
                var authored = strokes.Where(stroke => stroke.Color == authoredColor).ToArray();
                if (opacity is > 0)
                {
                    var stroke = authored.Single();
                    TestAssert.Equal((target.Start, target.End, 3.75d, opacity.Value / 100000d),
                        (stroke.Start, stroke.End, stroke.Width, stroke.Opacity));
                }
                else
                {
                    TestAssert.Equal(0, authored.Length);
                }
                TestAssert.True(otherStrokes.SequenceEqual(strokes.Where(stroke => stroke.Color != authoredColor).Select(Paint)),
                    "The opposite axis, grid, ticks and other strokes retain their paint and geometry.");
                TestAssert.True(captions.SequenceEqual(Captions(page)), "Axis paint preserves its captions.");
                TestAssert.True(fills.SequenceEqual(PptxChartPaletteTests.ReadColoredPaints(page.Content)),
                    "Axis paint preserves series fills.");
            }
        }

        PdfPage Render(Dictionary<string, byte[]> parts)
        {
            using var stream = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(stream, fonts);
        }

        static PptxLinePointStyleTests.StrokeSegment Paint(PptxLinePointStyleTests.StrokeSegment stroke) => stroke with { PathIndex = 0 };
        static IEnumerable<(string Text, double X, double Y)> Captions(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true).Select(show => (show.Text, show.X, show.Y));
    }

    public static void PptxScatterStringReferenceKeepsMarkersWithoutItsCache()
    {
        const string chartPart = "ppt/charts/chart1.xml";
        const string workbookPart = "ppt/embeddings/Microsoft_Excel_Sheet1.xlsx";
        const string sheetPart = "xl/worksheets/sheet1.xml";
        string[] labels = ["Alpha", "Beta", "Gamma", "Delta", "Epsilon"];
        var parts = ReadChartParts("pptx-ladder-11-chart-scatter-clusters-port.pptx");
        var chart = XDocument.Parse(Encoding.UTF8.GetString(parts[chartPart]));
        var xValues = chart.Descendants(CurveC + "scatterChart").Single()
            .Elements(CurveC + "ser").First().Element(CurveC + "xVal")!;
        var formula = xValues.Element(CurveC + "numRef")!.Element(CurveC + "f")!;
        TestAssert.Equal("Sheet1!$A$2:$A$6", formula.Value);
        var cache = new XElement(CurveC + "strCache", new XElement(CurveC + "ptCount", new XAttribute("val", labels.Length)),
            labels.Select((label, index) => new XElement(CurveC + "pt", new XAttribute("idx", index), new XElement(CurveC + "v", label))));
        xValues.ReplaceNodes(new XElement(CurveC + "strRef", new XElement(formula), cache));

        using var workbook = new MemoryStream();
        workbook.Write(parts[workbookPart]);
        workbook.Position = 0;
        using (var zip = new ZipArchive(workbook, ZipArchiveMode.Update, leaveOpen: true))
        {
            ZipArchiveEntry entry = zip.GetEntry(sheetPart)!;
            XDocument sheet;
            using (var input = entry.Open())
                sheet = XDocument.Load(input);
            XNamespace s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            for (int i = 0; i < labels.Length; i++)
            {
                string address = FormattableString.Invariant($"A{i + 2}");
                XElement cell = sheet.Descendants(s + "c").Single(element => (string?)element.Attribute("r") == address);
                cell.SetAttributeValue("t", "inlineStr");
                cell.ReplaceNodes(new XElement(s + "is", new XElement(s + "t", labels[i])));
            }
            entry.Delete();
            using var output = zip.CreateEntry(sheetPart).Open();
            sheet.Save(output);
        }
        parts[workbookPart] = workbook.ToArray();

        var fonts = new PortableRenderingTests.PinnedResolver();
        PdfPage cached = Render();
        cache.Remove();
        PdfPage uncached = Render();
        foreach (PdfPage page in new[] { cached, uncached })
        {
            var paints = PptxChartPaletteTests.ReadColoredPaints(page.Content).ToArray();
            TestAssert.Equal(5, paints.Count(fill => fill == new RgbColor(0x4F, 0x81, 0xBD)));
            TestAssert.Equal(5, paints.Count(fill => fill == new RgbColor(0xC0, 0x50, 0x4D)));
        }
        TestAssert.Equal(cached.Content, uncached.Content);

        PdfPage Render()
        {
            parts[chartPart] = TestFixtures.Utf8(chart.ToString(SaveOptions.DisableFormatting));
            using var stream = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(stream, fonts);
        }
    }

    public static void PptxSparsePointSeriesKeepAuthoredLabelsLinksAndPaint()
    {
        foreach (var (input, marks) in new[]
        {
            ("pptx-ladder-11-chart-scatter-clusters-port.pptx", 5),
            ("bubble-two-series-source.pptx", 2)
        })
        {
            const string chartPart = "ppt/charts/chart1.xml";
            var parts = ReadChartParts(input);
            var xml = XDocument.Parse(Encoding.UTF8.GetString(parts[chartPart]));
            var chart = xml.Descendants(CurveC + "chart").Single();
            chart.Element(CurveC + "legend")?.Remove();
            var plot = chart.Element(CurveC + "plotArea")!.Elements().Single(node => node.Elements(CurveC + "ser").Any());
            plot.Element(CurveC + "dLbls")?.Remove();
            XElement[] series = plot.Elements(CurveC + "ser").ToArray();
            const string firstLink = "https://example.invalid/empty-owner";
            const string nextLink = "https://example.invalid/live-owner";
            string relationshipsPart = OoxPath.GetRelationshipPartName("/" + chartPart).TrimStart('/');
            XNamespace relationships = "http://schemas.openxmlformats.org/package/2006/relationships";
            var rels = parts.TryGetValue(relationshipsPart, out var existing)
                ? XDocument.Parse(Encoding.UTF8.GetString(existing))
                : new XDocument(new XElement(relationships + "Relationships"));
            SetSeries(series[0], "EmptyOwner", "A51515", "rIdEmptyOwner", firstLink);
            SetSeries(series[1], "LiveOwner", "067649", "rIdLiveOwner", nextLink);
            parts[relationshipsPart] = TestFixtures.Utf8(rels.ToString(SaveOptions.DisableFormatting));

            PdfPage full = Render();
            AssertSeries(full, ["EmptyOwner", "LiveOwner"], [firstLink, nextLink], marks, marks);
            DropPoints(series[0]);
            PdfPage sparse = Render();
            AssertSeries(sparse, ["LiveOwner"], [nextLink], 0, marks);
            series[0].Remove();
            PdfPage literal = Render();
            var circles = BubbleCircles(sparse);
            TestAssert.Equal(marks, circles.Length);
            TestAssert.True(BubbleCircles(literal).SequenceEqual(circles),
                "The surviving circles keep their coordinates and size.");
            TestAssert.Equal(literal.Annotations.Single(), sparse.Annotations.Single());
            DropPoints(series[1]);
            var diagnostics = new List<OoxPdfDiagnostic>();
            PdfPage empty = Render(diagnostics.Add);
            AssertSeries(empty, [], [], 0, 0);
            TestAssert.Equal(1, diagnostics.Count(d => d.Id == "PPTX_CHART_MISSING_CACHED_DATA"));

            PdfPage Render(Action<OoxPdfDiagnostic>? sink = null)
            {
                parts[chartPart] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
                using var stream = TestFixtures.CreateZipPackage(parts);
                using var package = OoxPackage.Open(stream, default);
                return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                    .RenderPagesAsync(new PptxReader().Read(package, default), package, sink, default)
                    .ToBlockingEnumerable().Single();
            }

            void SetSeries(XElement owner, string text, string color, string linkId, string link)
            {
                const string relationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                const string disabled = """
                    <c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/>
                    <c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>
                    """;
                XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
                XNamespace r = relationshipType;
                owner.Element(CurveC + "dLbls")?.Remove();
                owner.Add(XElement.Parse($"""
                    <c:dLbls xmlns:c="{CurveC}" xmlns:a="{a}" xmlns:r="{r}">
                      <c:dLbl><c:idx val="0"/><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p>
                        <a:r><a:rPr sz="1000"><a:hlinkClick r:id="{linkId}"/></a:rPr><a:t>{text}</a:t></a:r>
                      </a:p></c:rich></c:tx>{disabled}</c:dLbl>
                      {disabled}
                    </c:dLbls>
                    """));
                rels.Root!.Add(new XElement(relationships + "Relationship", new XAttribute("Id", linkId),
                    new XAttribute("Type", relationshipType + "/hyperlink"), new XAttribute("Target", link),
                    new XAttribute("TargetMode", "External")));
                var fill = new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", color)));
                var style = owner.Element(CurveC + "spPr");
                if (style is null) owner.Add(style = new XElement(CurveC + "spPr"));
                style.Element(a + "solidFill")?.Remove();
                style.AddFirst(fill);
                if (plot.Name != CurveC + "scatterChart") return;
                owner.Element(CurveC + "marker")?.Remove();
                owner.Add(new XElement(CurveC + "marker",
                    new XElement(CurveC + "symbol", new XAttribute("val", "circle")),
                    new XElement(CurveC + "size", new XAttribute("val", "9")),
                    new XElement(CurveC + "spPr", new XElement(fill), new XElement(a + "ln", new XElement(a + "noFill")))));
            }
        }

        static void DropPoints(XElement series)
        {
            foreach (var source in series.Elements().Where(node => node.Name.LocalName is "xVal" or "yVal" or "bubbleSize"))
            {
                source.Descendants(CurveC + "pt").Remove();
                foreach (var count in source.Descendants(CurveC + "ptCount"))
                    count.SetAttributeValue("val", "0");
            }
        }

        static void AssertSeries(PdfPage page, string[] labels, string[] links, int red, int green)
        {
            TestAssert.True(BubbleText(page, "CSD").SequenceEqual(labels), "Data labels retain their authored point series.");
            TestAssert.True(page.Annotations.Select(link => link.Uri).SequenceEqual(links), "Only the painted label owners publish links.");
            RgbColor[] fills = PptxChartPaletteTests.ReadColoredPaints(page.Content).ToArray();
            TestAssert.Equal(red, fills.Count(fill => fill == new RgbColor(0xA5, 0x15, 0x15)));
            TestAssert.Equal(green, fills.Count(fill => fill == new RgbColor(0x06, 0x76, 0x49)));
        }
    }
}
