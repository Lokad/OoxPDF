using System.Collections;
using System.Reflection;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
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
        XElement marker = series.Element(c + "marker")!;
        marker.Element(c + "symbol")!.SetAttributeValue("val", "square");
        marker.Add(new XElement(c + "size", new XAttribute("val", 6)));
        var sibling = new XElement(series);
        sibling.Element(c + "idx")!.SetAttributeValue("val", 1);
        sibling.Element(c + "order")!.SetAttributeValue("val", 1);
        sibling.Element(c + "marker")!.Element(c + "size")!.SetAttributeValue("val", 8);
        sibling.Element(c + "xVal")!.Descendants(c + "v").First().Value = "0.5";
        series.AddAfterSelf(sibling);

        XElement xValues = series.Element(c + "xVal")!;
        XElement yPoints = series.Element(c + "yVal")!.Element(c + "numLit")!;
        // Slot 1 has no Y value. Five points still occupy their original slots.
        yPoints.Elements(c + "pt").ElementAt(1).Remove();
        for (int index = 3; index <= 5; index++)
        {
            xValues.Element(c + "numLit")!.Add(new XElement(c + "pt", new XAttribute("idx", index), new XElement(c + "v", index + 1)));
            yPoints.Add(new XElement(c + "pt", new XAttribute("idx", index), new XElement(c + "v", index)));
        }
        chart.Descendants(c + "max").First().SetAttributeValue("val", 7);
        string expected = Render(chart.ToString());
        TestAssert.Equal(5, Regex.Matches(expected, @"(?m)^[-\d.]+ [-\d.]+ 6 6 re f\r?$").Count);
        TestAssert.Equal(3, Regex.Matches(expected, @"(?m)^[-\d.]+ [-\d.]+ 8 8 re f\r?$").Count);

        var formula = new XElement(c + "f", "Sheet1!$A$2:$A$7");
        string[] labels = ["2023", "2024", "2025e", "2026e", "2027e", "2028e"];
        var pointCount = new XElement(c + "ptCount", new XAttribute("val", labels.Length));
        var points = labels.Select((text, index) =>
            new XElement(c + "pt", new XAttribute("idx", index), new XElement(c + "v", text))).ToArray();
        xValues.ReplaceNodes(new XElement(c + "strRef", formula, new XElement(c + "strCache", pointCount, points)));
        TestAssert.Equal(expected, Render(chart.ToString()));
        xValues.ReplaceNodes(new XElement(c + "multiLvlStrRef", formula,
            new XElement(c + "multiLvlStrCache", pointCount, new XElement(c + "lvl", points))));
        TestAssert.Equal(expected, Render(chart.ToString()));
        xValues.Remove();
        TestAssert.Equal(expected, Render(chart.ToString()));
    }

    public static void PptxColumnScatterKeepsPlotAndLegendOwners()
    {
        XDocument chart = XDocument.Parse(Chart("lineMarker", "0"));
        XNamespace c = chart.Root!.Name.Namespace;
        XElement plot = chart.Descendants(c + "plotArea").Single();
        XElement series = plot.Descendants(c + "ser").Single();
        series.Element(c + "order")!.AddAfterSelf(new XElement(c + "tx", new XElement(c + "v", "Points")));
        series.Element(c + "xVal")!.Remove();
        XElement[] scatterAxes = plot.Elements(c + "valAx").ToArray();
        foreach (XElement axis in scatterAxes)
        {
            XElement position = axis.Element(c + "axPos")!;
            position.SetAttributeValue("val", (string?)position.Attribute("val") == "b" ? "t" : "r");
            axis.Element(c + "crossAx")!.AddAfterSelf(new XElement(c + "crosses", new XAttribute("val", "max")));
        }

        plot.AddFirst(XElement.Parse($"""
            <c:barChart xmlns:c="{c}"><c:barDir val="col"/><c:grouping val="clustered"/>
              <c:ser><c:idx val="1"/><c:order val="1"/><c:tx><c:v>Columns</c:v></c:tx>
                <c:cat><c:strLit><c:pt idx="0"><c:v>A</c:v></c:pt><c:pt idx="1"><c:v>B</c:v></c:pt><c:pt idx="2"><c:v>C</c:v></c:pt></c:strLit></c:cat>
                <c:val><c:numLit><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>4</c:v></c:pt><c:pt idx="2"><c:v>6</c:v></c:pt></c:numLit></c:val>
              </c:ser><c:axId val="3"/><c:axId val="4"/>
            </c:barChart>
            """));
        plot.Add(XElement.Parse($"""<c:catAx xmlns:c="{c}"><c:axId val="3"/><c:scaling/><c:axPos val="b"/><c:crossAx val="4"/></c:catAx>"""),
            XElement.Parse($"""<c:valAx xmlns:c="{c}"><c:axId val="4"/><c:scaling/><c:axPos val="l"/><c:crossAx val="3"/></c:valAx>"""));
        plot.AddAfterSelf(XElement.Parse($"""
            <c:legend xmlns:c="{c}"><c:legendPos val="b"/><c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry></c:legend>
            """));

        PdfPage page = RenderPage(chart.ToString());
        var names = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
            fontResourceFilter: name => name.StartsWith("CL", StringComparison.Ordinal));
        TestAssert.True(names.Select(show => show.Text).SequenceEqual(["Points"]),
            "The legend removes the column entry at slot zero while retaining scatter source index zero.");
        var numericLabels = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
            fontResourceFilter: name => name.StartsWith("CVA", StringComparison.Ordinal));
        TestAssert.True(numericLabels.GroupBy(show => (show.Text, show.X, show.Y)).All(group => group.Count() == 1),
            "The independently scaled scatter axis owns its captions once.");
        TestAssert.True(Regex.IsMatch(page.Content, @"(?m)^[^\r\n]+ m\r?\n(?:[^\r\n]+ l\r?\n){2}S\r?$"),
            "The three scatter points paint as one connected path in the mixed chart.");
        TestAssert.Equal(3, Regex.Matches(page.Content, @"[-\d.]+ [-\d.]+ ([\d.]+) ([\d.]+) re f(?:\r?\n|$)")
            .Count(match => double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) is > 20 and < 150 &&
                            double.Parse(match.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture) > 20));

        var scatterCrossings = scatterAxes.Select(axis => axis.Element(c + "crossAx")!.Attribute("val")!)
            .Select(attribute => (Attribute: attribute, Original: attribute.Value)).ToArray();
        foreach (var (attribute, original) in scatterCrossings) attribute.Value = "0" + original;
        TestAssert.Equal(page.Content, Render(chart.ToString()));
        foreach (var (attribute, original) in scatterCrossings) attribute.Value = original;

        XElement columnValueAxis = plot.Element(c + "barChart")!.Elements(c + "axId").Last();
        columnValueAxis.SetAttributeValue("val", "2");
        PdfPage sharedAxis = RenderPage(chart.ToString());
        TestAssert.True(!DocxCommentsTests.ReadEmbeddedGlyphTextShows(sharedAxis, usePageCoordinates: false,
                fontResourceFilter: name => name.StartsWith("CL", StringComparison.Ordinal)).Any(show => show.Text == "Points"),
            "A shared axis keeps the unsupported scatter group out of the legend.");
        columnValueAxis.SetAttributeValue("val", "02");
        TestAssert.Equal(sharedAxis.Content, Render(chart.ToString()));
    }

    private static string Render(string source) => RenderPage(source).Content;

    private static PdfPage RenderPage(string source)
    {
        using var stream = PptxTests.CreateSingleChartPackageStream(source);
        using var package = OoxPackage.Open(stream, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
            .RenderPagesAsync(new PptxReader().Read(package, default), package, null, default).ToBlockingEnumerable().Single();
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
