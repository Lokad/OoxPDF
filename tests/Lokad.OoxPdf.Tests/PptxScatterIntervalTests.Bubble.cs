using System.Globalization;
using System.IO.Compression;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxScatterIntervalTests
{
    public static void PptxBubbleLegendWhitespaceKeepsMeasuredInkCenter()
    {
        BubbleCase sample = BubbleCases().Single(c => c.Id == "bubble-query-base");
        double? originalOffset = null;
        foreach (string name in new[] { "RevenueGrowth", "Revenue Growth" })
        {
            PdfPage page = RenderBubble(sample, xml =>
                xml.Descendants(CurveC + "ser").Single().Element(CurveC + "tx")!
                    .ReplaceWith(new XElement(CurveC + "tx", new XElement(CurveC + "v", name))));
            var show = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, false,
                fontResourceFilter: resource => resource.StartsWith("CL", StringComparison.Ordinal)).Single();
            TestAssert.Equal(name, show.Text);
            var font = show.Font.Font;
            var ink = name.Where(c => !char.IsWhiteSpace(c)).Select(character =>
            {
                TestAssert.True(font.TryGetGlyphBounds(font.MapCodePoint(character), out var bounds),
                    "The portable source letters have known actual ink.");
                return bounds;
            }).ToArray();
            double center = show.Y + (ink.Min(b => b.YMin) + ink.Max(b => b.YMax)) * show.Size / (2d * font.UnitsPerEm);
            var marker = BubbleCircles(page).Single(circle => circle.Radius <= 8d);
            double offset = center - marker.Y;
            if (originalOffset is { } expected)
                TestAssert.True(Math.Abs(offset - expected) < .001d,
                    "Adding a nonpainting space cannot switch the legend from measured ink to a nominal baseline.");
            else originalOffset = offset;
            TestAssert.Equal(4, BubbleCircles(page).Count(circle => circle.Radius > 8d));
            TestAssert.True(BubbleText(page, "CSD").Contains("79"), "Changing the name retains the source value label.");
        }
    }

    public static void PptxBubbleMeasuredScalesPreserveNativeIntervalsAndContent()
    {
        var maxima = new Dictionary<int, double>();
        foreach (BubbleCase sample in BubbleCases())
        {
            PdfPage page = RenderBubble(sample);
            var circles = BubbleCircles(page);
            TestAssert.Equal("0.5,1.75,3,4.25,5.5,6.75,8," + string.Join(",", sample.ExpectedYLabels), string.Join(",", AutoLabels(page)));
            TestAssert.Equal(sample.ExpectedCircles, circles.Count(c => c.Radius > 8d));
            TestAssert.True(BubbleText(page, "CSD").Contains(sample.ExpectedValueLabel), sample.Id + ": source value label must survive.");
            if (sample.YFactor == 1d && sample.YShift == 0d && sample.Input == "bubble-measured-source.pptx" && sample.Scale > 0)
                maxima.Add(sample.Scale, circles.Max(circle => circle.Radius));
        }
        // Ratios are independent native observations on an unchanged container.
        TestAssert.True(Math.Abs(maxima[50] / maxima[100] - 13d / 23d) < .001d, "Native50% circle ratio.");
        TestAssert.True(Math.Abs(maxima[125] / maxima[100] - 13d / 11d) < .001d, "Native125% circle ratio.");
        TestAssert.True(Math.Abs(maxima[200] / maxima[100] - 13d / 8d) < .001d, "Native200% circle ratio.");
    }

    public static void PptxBubbleSubunitMeasuresKeepPhysicalCircles()
    {
        BubbleCase original = BubbleCases().Single(c => c.Id == "bubble-query-base");
        BubbleCase scaled = BubbleCases().Single(c => c.Id == "bubble-heldout-subunit");
        var before = BubbleCircles(RenderBubble(original)).Where(c => c.Radius > 8d).ToArray();
        var after = BubbleCircles(RenderBubble(scaled)).Where(c => c.Radius > 8d).ToArray();
        TestAssert.Equal(4, before.Length);
        TestAssert.Equal(4, after.Length);
        for (int i = 0; i < before.Length; i++)
        {
            TestAssert.True(Math.Abs(before[i].Radius - after[i].Radius) < .002d, "Changing Y/Z units must not shrink a circle.");
            TestAssert.True(Math.Abs(before[i].Y - after[i].Y) < .002d, "Source rescaling must retain physical Y placement.");
        }
    }

    public static void PptxBubbleCompoundSeriesShareGeometryAndCircularKeys()
    {
        BubbleCase compound = BubbleCases().Single(c => c.Id == "bubble-heldout-two-series");
        BubbleCase original = BubbleCases().Single(c => c.Id == "bubble-query-base");
        PdfPage single = RenderBubble(original, xml => xml.Descendants(CurveC + "autoTitleDeleted").Single().SetAttributeValue("val", "1"));
        PdfPage actual = RenderBubble(compound);
        TestAssert.Equal("Markets,Supply", string.Join(",", BubbleText(actual, "CL")));
        TestAssert.True(BubbleText(actual, "CSD").Contains("79"), "Splitting a series must preserve its authored value label.");
        var actualCircles = BubbleCircles(actual);
        TestAssert.Equal(2, actualCircles.Count(c => c.Radius <= 8d));
        var before = BubbleCircles(single).Where(c => c.Radius > 8d).ToArray();
        var after = actualCircles.Where(c => c.Radius > 8d).ToArray();
        TestAssert.Equal(4, before.Length);
        TestAssert.Equal(4, after.Length);
        for (int i = 0; i < before.Length; i++)
            TestAssert.True(Math.Abs(before[i].Radius - after[i].Radius) < .002d &&
                Math.Abs(before[i].X - after[i].X) < .002d && Math.Abs(before[i].Y - after[i].Y) < .002d,
                "Series composition must keep the shared source geometry.");
    }

    public static void PptxBubbleAuthoredOutlineSurvivesAHiddenFill()
    {
        BubbleCase sample = BubbleCases().Single(c => c.Id == "bubble-heldout-two-series");
        PdfPage original = RenderBubble(sample);
        var defaultCircles = BubbleCircles(original).Where(circle => circle.Radius > 8d).ToArray();
        TestAssert.Equal(4, defaultCircles.Length);
        TestAssert.Equal(0, BubbleCircles(original, outlined: true).Length);
        var neighbors = defaultCircles.Skip(2).ToArray();
        string[] labels = AutoLabels(original);
        string[] names = BubbleText(original, "CL");

        (int? Fill, int? Stroke)[] cases = [(100000, 100000), (null, 100000), (0, 100000), (null, 45000), (null, 0), (null, null)];
        foreach (var (fill, stroke) in cases)
        {
            PdfPage page = RenderBubble(sample, xml =>
            {
                XNamespace a = OoxNamespaces.DrawingNamespace;
                XElement series = xml.Descendants(CurveC + "ser").First();
                series.Element(CurveC + "invertIfNegative")!.AddBeforeSelf(new XElement(CurveC + "spPr",
                    Paint("00E040", fill), new XElement(a + "ln", new XAttribute("w", 50800), Paint("FF00FF", stroke))));

                XElement Paint(string rgb, int? opacity) => opacity is int alpha
                    ? new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", rgb),
                        new XElement(a + "alpha", new XAttribute("val", alpha))))
                    : new XElement(a + "noFill");
            });
            var filled = BubbleCircles(page).Where(circle => circle.Radius > 8d).ToArray();
            var outlined = BubbleCircles(page, outlined: true).Where(circle => circle.Radius > 8d).ToArray();
            if (stroke is > 0)
            {
                TestAssert.True(outlined.SequenceEqual(defaultCircles.Take(2)), "Both outlined marks keep their original circle geometry.");
                TestAssert.True(filled.SequenceEqual(neighbors), "Only the authored series gains an outline.");
                string content = page.Content.ReplaceLineEndings("\n");
                TestAssert.Contains("1 0 1 RG\n4 w\n", content);
                if (fill is null or 0 || stroke != 100000)
                {
                    var alpha = page.ExtGStates.Single(state => state.FillAlpha == (fill ?? 0) / 100000d &&
                        state.StrokeAlpha == stroke.Value / 100000d);
                    TestAssert.Contains($"/{alpha.ResourceName} gs\n1 0 1 RG\n4 w\n", content);
                }
            }
            else
            {
                TestAssert.Equal(0, outlined.Length);
                TestAssert.True(filled.SequenceEqual(defaultCircles), "Suppressing the stroke keeps every original circle frame.");
            }
            TestAssert.True(labels.SequenceEqual(AutoLabels(page)) && names.SequenceEqual(BubbleText(page, "CL")),
                "Bubble paint keeps the axis labels and legend names.");
            TestAssert.True(BubbleText(page, "CSD").Contains(sample.ExpectedValueLabel),
                "Bubble paint keeps the authored value label.");
        }
    }

    public static void PptxBubbleTextCacheEncodingKeepsOrdinalCenters()
    {
        BubbleCase sample = BubbleCases().Single(c => c.Id == "bubble-query-base");
        PdfPage flat = Render(multilevel: false);
        PdfPage layered = Render(multilevel: true);
        TestAssert.Equal(sample.ExpectedCircles, BubbleCircles(flat).Count(circle => circle.Radius > 8d));
        TestAssert.Equal(flat.Content, layered.Content);

        PdfPage Render(bool multilevel) => RenderBubble(sample, xml =>
        {
            var xValues = xml.Descendants(CurveC + "xVal").Single();
            var reference = xValues.Element(CurveC + "numRef")!;
            var numericCache = reference.Element(CurveC + "numCache")!;
            var cache = new XElement(CurveC + (multilevel ? "multiLvlStrCache" : "strCache"),
                numericCache.Element(CurveC + "ptCount"));
            var points = numericCache.Elements(CurveC + "pt");
            if (multilevel) cache.Add(new XElement(CurveC + "lvl", points));
            else cache.Add(points);
            reference.ReplaceWith(new XElement(CurveC + (multilevel ? "multiLvlStrRef" : "strRef"),
                reference.Element(CurveC + "f"), cache));
        });
    }

    public static void PptxBubbleMeasuredGeometryAcceptsEquivalentFalseFlags()
    {
        BubbleCase sample = BubbleCases().Single(c => c.Id == "bubble-query-base");
        PdfPage measured = RenderBubble(sample);
        PdfPage fallback = RenderWithFlag("1");
        foreach (PdfPage page in new[] { measured, fallback })
        {
            TestAssert.Equal(4, BubbleCircles(page).Count(c => c.Radius > 8d));
            TestAssert.True(BubbleText(page, "CSD").Contains("79"), "Both layouts retain the authored value label.");
        }
        TestAssert.True(!AutoLabels(measured).SequenceEqual(AutoLabels(fallback)), "The measured and fallback axis ticks must differ in this fixture.");
        foreach (string value in new[] { "false", " 0 ", " \tfalse\r\n " })
        {
            TestAssert.Equal(measured.Content, RenderWithFlag(value).Content);
        }
        foreach (string value in new[] { "off", "FALSE", "\u00a0false\u00a0" })
        {
            TestAssert.Equal(fallback.Content, RenderWithFlag(value).Content);
        }

        PdfPage RenderWithFlag(string value) => RenderBubble(sample, xml =>
            xml.Descendants(CurveC + "showNegBubbles").Single().SetAttributeValue("val", value));
    }

    public static void PptxBubbleSceneScaleAndRejectedDeclarationsKeepOwnership()
    {
        BubbleCase sample = BubbleCases().Single(c => c.Id == "bubble-query-base");
        var parts = ReadChartParts(sample.Input);
        string name = parts.Keys.Single(p => p.StartsWith("ppt/charts/chart", StringComparison.Ordinal) && p.EndsWith(".xml", StringComparison.Ordinal));
        var chart = PptxTests.BuildSingleChartScene(System.Text.Encoding.UTF8.GetString(parts[name]))!;
        var plot = chart.Plots.Single();
        TestAssert.Equal(100d, plot.BubbleScale);
        TestAssert.Equal("100", plot.BubbleScaleValue);
        XElement scale = plot.Source.Element(CurveC + "bubbleScale")!;
        scale.SetAttributeValue("val", "0");
        TestAssert.Equal(100d, plot.BubbleScale);
        TestAssert.Equal("100", plot.BubbleScaleValue);

        foreach (var (raw, expected) in new (string, double?)[]
            { ("100%", 100), ("0%", 0), ("0300%", 300), ("301%", null), ("+100%", null), ("1.5%", null) })
        {
            scale.SetAttributeValue("val", raw);
            var parsed = PptxTests.BuildSingleChartScene(scale.Document!.ToString())!.Plots.Single();
            TestAssert.Equal(expected, parsed.BubbleScale);
            TestAssert.Equal(raw, parsed.BubbleScaleValue);
        }

        TestAssert.Equal(RenderBubble(sample).Content, RenderWithScale("100%").Content);
        TestAssert.Equal(RenderWithScale("150").Content, RenderWithScale("150%").Content);
        foreach (string rejected in new[] { "-1", "301", "0.5", "NaN", "Infinity", "301%" })
        {
            PdfPage page = RenderWithScale(rejected);
            TestAssert.True(BubbleText(page, "CSD").Contains("79"), "Rejected source options keep supported neighboring content.");
            TestAssert.Equal(4, BubbleCircles(page).Count(c => c.Radius > 8d));
        }

        PdfPage RenderWithScale(string value) => RenderBubble(sample, xml =>
            xml.Descendants(CurveC + "bubbleScale").Single().SetAttributeValue("val", value));
    }

    public static void PptxBubbleFixedBoundsAndReversalSharePreparedPlacement()
    {
        BubbleCase sample = BubbleCases().Single(c => c.Id == "bubble-query-base");
        PdfPage Render(bool reversed) => RenderBubble(sample, xml => {
            XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            foreach (XElement valueAxis in xml.Descendants(CurveC + "valAx"))
            {
                valueAxis.Element(CurveC + "majorGridlines")?.Remove();
                valueAxis.Add(new XElement(CurveC + "majorGridlines", new XElement(CurveC + "spPr", new XElement(a + "ln",
                    new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "0000FF")))))));
            }
            XElement axis = xml.Descendants(CurveC + "valAx").Last();
            axis.Element(CurveC + "scaling")!.Add(new XElement(CurveC + "min", new XAttribute("val", "-7")),
                new XElement(CurveC + "max", new XAttribute("val", "103")));
            axis.Add(new XElement(CurveC + "majorUnit", new XAttribute("val", "25")));
            if (reversed) foreach (var orientation in xml.Descendants(CurveC + "orientation")) orientation.SetAttributeValue("val", "maxMin");
        });
        PdfPage normal = Render(false), reverse = Render(true);
        TestAssert.Equal("0.5,1.75,3,4.25,5.5,6.75,8,-7,18,43,68,93", string.Join(",", AutoLabels(reverse)));
        var before = BubbleCircles(normal).Where(c => c.Radius > 8d).ToArray();
        var after = BubbleCircles(reverse).Where(c => c.Radius > 8d).ToArray();
        TestAssert.Equal(4, before.Length);
        TestAssert.Equal(4, after.Length);
        var first = BubblePlot(normal); var second = BubblePlot(reverse);
        for (int i = 0; i < before.Length; i++)
        {
            TestAssert.True(Math.Abs(before[i].Radius - after[i].Radius) < .002d, "Reversal does not change circle size.");
            TestAssert.True(Math.Abs((before[i].X - first.Left) / first.Width + (after[i].X - second.Left) / second.Width - 1d) < .00005d &&
                Math.Abs((before[i].Y - first.Bottom) / first.Height + (after[i].Y - second.Bottom) / second.Height - 1d) < .00005d,
                "Source reversal reflects centers through their own admitted plot.");
        }
    }

    private sealed record BubbleCase(string Id, string Input, int Scale, double YFactor, double SizeFactor,
        double YShift, string[] ExpectedYLabels, int ExpectedCircles, string ExpectedValueLabel);

    private static BubbleCase[] BubbleCases()
    {
        using var json = JsonDocument.Parse(File.ReadAllText(ChartCasePath("bubble-measured-office.json")));
        return JsonSerializer.Deserialize<BubbleCase[]>(json.RootElement.GetProperty("Cases").GetRawText())!;
    }
    private static string ChartCasePath(string name) => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", name));
    private static Dictionary<string, byte[]> ReadChartParts(string name)
    {
        using var input = File.OpenRead(ChartCasePath(name));
        using var archive = new ZipArchive(input);
        return archive.Entries.Where(e => !string.IsNullOrEmpty(e.Name)).ToDictionary(e => e.FullName, e => {
            using var source = e.Open(); using var buffer = new MemoryStream(); source.CopyTo(buffer); return buffer.ToArray();
        });
    }
    private static PdfPage RenderBubble(BubbleCase sample, Action<XDocument>? transform = null)
    {
        var parts = ReadChartParts(sample.Input);
        string name = parts.Keys.Single(p => p.StartsWith("ppt/charts/chart", StringComparison.Ordinal) && p.EndsWith(".xml", StringComparison.Ordinal));
        XDocument xml = XDocument.Parse(System.Text.Encoding.UTF8.GetString(parts[name]));
        xml.Descendants(CurveC + "bubbleScale").Single().SetAttributeValue("val", sample.Scale.ToString(CultureInfo.InvariantCulture));
        foreach (var value in xml.Descendants(CurveC + "yVal").Descendants(CurveC + "v"))
            value.Value = (double.Parse(value.Value, CultureInfo.InvariantCulture) * sample.YFactor + sample.YShift).ToString("R", CultureInfo.InvariantCulture);
        foreach (var value in xml.Descendants(CurveC + "bubbleSize").Descendants(CurveC + "v"))
            value.Value = (double.Parse(value.Value, CultureInfo.InvariantCulture) * sample.SizeFactor).ToString("R", CultureInfo.InvariantCulture);
        transform?.Invoke(xml);
        parts[name] = TestFixtures.Utf8(xml.ToString(SaveOptions.DisableFormatting));
        using var stream = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(stream, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(new PptxReader().Read(package, default), package, null, default).ToBlockingEnumerable().Single();
    }
    private static string[] BubbleText(PdfPage page, string role) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, false,
        fontResourceFilter: name => name.StartsWith(role, StringComparison.Ordinal)).Select(s => s.Text).ToArray();

    // Inspect the fixture's four-arc circles before plot clipping.
    private static (double X, double Y, double Radius)[] BubbleCircles(PdfPage page, bool outlined = false) =>
        Regex.Matches(page.Content, @"(?<path>[-\d.]+ [-\d.]+ m(?:\s+[-\d.]+ [-\d.]+ [-\d.]+ [-\d.]+ [-\d.]+ [-\d.]+ c){4})\s+(?:h\s+)?" +
            (outlined ? @"B\*" : @"f\*?"))
            .Select(m => Regex.Matches(m.Groups["path"].Value, @"-?\d+(?:\.\d+)?").Select(n => double.Parse(n.Value, CultureInfo.InvariantCulture)).ToArray())
            .Select(v => { var x = v.Where((_, i) => i % 2 == 0).ToArray(); var y = v.Where((_, i) => i % 2 != 0).ToArray();
                return ((x.Min() + x.Max()) / 2d, (y.Min() + y.Max()) / 2d, (x.Max() - x.Min()) / 2d); }).ToArray();
    private static (double Left, double Bottom, double Width, double Height) BubblePlot(PdfPage page)
    {
        var lines = PptxColumnIntervalTests.Lines(page);
        var x = lines.Single(p => p.Color == default && Math.Abs(p.V[1] - p.V[3]) < .001d && Math.Abs(p.V[0] - p.V[2]) > 100d).V;
        var y = lines.Single(p => p.Color == default && Math.Abs(p.V[0] - p.V[2]) < .001d && Math.Abs(p.V[1] - p.V[3]) > 100d).V;
        return (x[0], y[1], x[2] - x[0], y[3] - y[1]);
    }
}
