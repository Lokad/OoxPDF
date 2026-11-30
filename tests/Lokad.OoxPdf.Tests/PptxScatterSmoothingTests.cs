using System.Collections;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxScatterSmoothingTests
{
    public static void PptxScatterSmoothingKeepsSourceAuthorityAndExplicitFalse()
    {
        var read = typeof(PptxRenderer).GetMethod("ReadSceneChartScatterOptions", BindingFlags.NonPublic | BindingFlags.Static)!;
        foreach (string style in new[] { "lineMarker", "smoothMarker" })
        foreach (string? smooth in new string?[] { null, "", "0", "1", "unknown" })
        {
            var scene = TestAssert.NotNull(PptxTests.BuildSingleChartScene(Chart(style, smooth)));
            object options = read.Invoke(null, [scene.Plots[0]])!;
            object option = ((IEnumerable)options.GetType().GetProperty("SmoothSeries")!.GetValue(options)!).Cast<object>().Single();
            bool? declared = smooth is null ? null : smooth is "" or "1";
            TestAssert.Equal(declared, scene.Plots[0].Series[0].Smooth);
            TestAssert.Equal(declared ?? true, PptxTests.ChartBooleanOptionValue(option));
            TestAssert.Equal(declared.HasValue, PptxTests.ChartBooleanOptionIsDefined(option));
        }
    }

    public static void PptxScatterSmoothingDefaultsPaintCurvesAndKeepStraightAndHiddenLines()
    {
        string absent = Render(Chart("lineMarker", null));
        string enabled = Render(Chart("lineMarker", "1"));
        string straight = Render(Chart("lineMarker", "0"));
        string straightStyle = Render(Chart("smoothMarker", "0"));
        string hidden = Render(Chart("lineMarker", null, hidden: true));
        TestAssert.Equal(enabled, absent);
        TestAssert.Equal(straight, straightStyle);
        TestAssert.True(Curves(absent) == 2, "An omitted smoothing element paints the same connected curves as explicit true.");
        TestAssert.True(Curves(straight) == 0 && Curves(hidden) == 0,
            "Explicit false keeps straight segments and series noFill suppresses the connection.");

        static int Curves(string content) => content.Split('\n').Count(line => line.TrimEnd().EndsWith(" c", StringComparison.Ordinal));
    }

    public static void PptxScatterConnectionDefaultsKeepSceneOwnershipAndRawStyles()
    {
        var read = typeof(PptxRenderer).GetMethod("ReadSceneChartScatterOptions", BindingFlags.NonPublic | BindingFlags.Static)!;
        foreach (string? style in new string?[] { null, "marker", "line", "smooth", "none", "bogus" })
        {
            var scene = TestAssert.NotNull(PptxTests.BuildSingleChartScene(Chart(style, null)));
            object options = read.Invoke(null, [scene.Plots[0]])!;
            TestAssert.Equal(style is not ("none" or "bogus"), (bool)options.GetType().GetProperty("ConnectLines")!.GetValue(options)!);
            TestAssert.Equal(style ?? string.Empty, scene.Plots[0].ScatterStyle);
            if (style is null)
                TestAssert.Equal(PptxSceneChartScatterStyle.Unknown, scene.Plots[0].ScatterStyleKind);
        }
    }

    public static void PptxScatterConnectionsFollowSeriesSmoothingAndLineVisibility()
    {
        foreach (string? smooth in new string?[] { null, "0", "1" })
        {
            string expected = Render(Chart("lineMarker", smooth));
            foreach (string? style in new string?[] { null, "marker", "line", "lineMarker", "smooth", "smoothMarker" })
            {
                string actual = Render(Chart(style, smooth));
                TestAssert.Equal(expected, actual);
                TestAssert.Equal(1, Connections(actual));
                TestAssert.Equal(0, Connections(Render(Chart(style, smooth, hidden: true))));
            }
        }
        foreach (string style in new[] { "none", "bogus" })
            TestAssert.Equal(0, Connections(Render(Chart(style, null))));

        static int Connections(string content) => Regex.Matches(content,
            @"(?m)^[^\r\n]+ m\r?\n(?:[^\r\n]+ [lc]\r?\n){2,}S(?:\r?\n|$)").Count;
    }

    public static void PptxScatterTextAndMissingXUseTheNumericYSlots()
    {
        XDocument chart = XDocument.Parse(Chart("lineMarker", "0"));
        XNamespace c = chart.Root!.Name.Namespace;
        XElement series = chart.Descendants(c + "ser").Single();
        XElement xValues = series.Element(c + "xVal")!;
        // Slot 1 has no Y value. The last point must keep position 3.
        series.Element(c + "yVal")!.Descendants(c + "pt").ElementAt(1).Remove();
        string expected = Render(chart.ToString());
        xValues.ReplaceNodes(new XElement(c + "strRef", new XElement(c + "strCache",
            new XElement(c + "ptCount", new XAttribute("val", 3)),
            new[] { "2023", "2024", "2025e" }.Select((text, index) =>
                new XElement(c + "pt", new XAttribute("idx", index), new XElement(c + "v", text))))));
        TestAssert.Equal(expected, Render(chart.ToString()));
        xValues.Remove();
        TestAssert.Equal(expected, Render(chart.ToString()));
    }

    private static string Render(string source)
    {
        using var stream = PptxTests.CreateSingleChartPackageStream(source);
        using var package = OoxPackage.Open(stream, default);
        var page = new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default).ToBlockingEnumerable().Single();
        return page.Content;
    }

    private static string Chart(string? style, string? smooth, bool hidden = false) => $$"""
        <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:autoTitleDeleted val="1"/><c:plotArea>
          <c:scatterChart>{{(style is null ? "" : $"<c:scatterStyle val=\"{style}\"/>")}}<c:ser><c:idx val="0"/><c:order val="0"/>
            {{(hidden ? "<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>" : "")}}
            <c:marker><c:symbol val="none"/></c:marker>
            <c:xVal><c:numLit><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>2</c:v></c:pt><c:pt idx="2"><c:v>3</c:v></c:pt></c:numLit></c:xVal>
            <c:yVal><c:numLit><c:pt idx="0"><c:v>1</c:v></c:pt><c:pt idx="1"><c:v>7</c:v></c:pt><c:pt idx="2"><c:v>2</c:v></c:pt></c:numLit></c:yVal>
            {{(smooth is null ? "" : smooth.Length == 0 ? "<c:smooth/>" : $"<c:smooth val=\"{smooth}\"/>")}}
          </c:ser><c:axId val="1"/><c:axId val="2"/></c:scatterChart>
          <c:valAx><c:axId val="1"/><c:scaling><c:min val="0"/><c:max val="4"/></c:scaling><c:axPos val="b"/><c:crossAx val="2"/><c:majorUnit val="1"/></c:valAx>
          <c:valAx><c:axId val="2"/><c:scaling><c:min val="0"/><c:max val="8"/></c:scaling><c:axPos val="l"/><c:crossAx val="1"/><c:majorUnit val="2"/></c:valAx>
        </c:plotArea></c:chart></c:chartSpace>
        """;
}
