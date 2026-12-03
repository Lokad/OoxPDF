using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class PptxAxisIdentityTests
{
    private static readonly XNamespace C = "http://schemas.openxmlformats.org/drawingml/2006/chart";

    public static void PptxNonstackedColumnLabelsRespectAuthoredValueLimits()
    {
        byte[] source = File.ReadAllBytes(TestFixtures.PublicCasePath("pptx-ladder-11-chart-data-label-legend-keys-probe.pptx"));
        TestAssert.Equal("CEE3A9B2E3DCDA71822AD212388C4935196CE179A99BF31D75668A7736664E6A",
            Convert.ToHexString(SHA256.HashData(source)));
        var resolver = new PortableRenderingTests.PinnedResolver();
        var demandColor = new RgbColor(68, 114, 196);
        foreach (var (bound, limit, point, outside, boundary) in new[]
        {
            ("max", 11, 3, "12", "11"),
            ("min", 5, 0, "4", "5")
        })
        {
            PdfPage show = RenderVariant("1");
            PdfPage hide = RenderVariant("false");
            PdfPage deleted = RenderVariant("1", delete: true);
            TestAssert.Equal(deleted.Content, hide.Content);
            if (point == 3)
                TestAssert.Equal(show.Content, RenderVariant(null).Content);

            string[] shownLabels = PointLabels(show);
            string[] hiddenLabels = PointLabels(hide);
            TestAssert.Equal(8, shownLabels.Length);
            TestAssert.Equal(7, hiddenLabels.Length);
            TestAssert.True(hiddenLabels.Contains(boundary) && shownLabels.Contains(outside) &&
                hiddenLabels.SequenceEqual(shownLabels.Where(label => label != outside)),
                "Only the out-of-range point label is suppressed. A point on the limit still has a label.");
            var shownPaints = PptxChartPaletteTests.ReadColoredPaints(show.Content).ToArray();
            var hiddenPaints = PptxChartPaletteTests.ReadColoredPaints(hide.Content).ToArray();
            TestAssert.Equal(shownPaints.Length - 1, hiddenPaints.Length);
            TestAssert.Equal(shownPaints.Count(color => color == demandColor) - 1,
                hiddenPaints.Count(color => color == demandColor));
            PdfContentValidator.ValidatePage(hide, 0, default);

            PdfPage RenderVariant(string? flag, bool delete = false) => Render(source, xml =>
            {
                XElement chart = xml.Root!.Element(C + "chart")!;
                XElement showOutside = chart.Element(C + "showDLblsOverMax")!;
                if (flag is null) showOutside.Remove();
                else showOutside.SetAttributeValue("val", flag);
                XElement plot = chart.Element(C + "plotArea")!;
                plot.Element(C + "valAx")!.Element(C + "scaling")!.Element(C + bound)!.SetAttributeValue("val", limit);
                if (delete)
                    plot.Element(C + "barChart")!.Elements(C + "ser").First().Element(C + "dLbls")!.AddFirst(
                        new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", point)),
                            new XElement(C + "delete", new XAttribute("val", 1))));
            }, resolver).Page;
        }

        static string[] PointLabels(PdfPage page) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
            usePageCoordinates: false, fontResourceFilter: name => name.StartsWith("CLD", StringComparison.Ordinal))
            .Select(show => show.Text).ToArray();
    }

    public static void PptxChartAxisNumericSpellingsPreserveScaleAndGeometry()
    {
        string cases = Cases();
        using var oracle = JsonDocument.Parse(File.ReadAllText(Path.Combine(cases, "office-labels.json")));
        var resolver = new PortableRenderingTests.PinnedResolver();
        foreach (string name in new[] { "solo-column", "shared-reversed", "distinct-secondary" })
        {
            var row = oracle.RootElement.GetProperty("Rows").EnumerateArray()
                .Single(row => row.GetProperty("Id").GetString() == name);
            byte[] source = File.ReadAllBytes(Path.Combine(cases, row.GetProperty("Input").GetString()!));
            TestAssert.Equal(row.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(source)));
            PdfPage baseline = Render(source, _ => { }, resolver).Page;
            string[] expected = row.GetProperty("OfficeNumericLabels").EnumerateArray()
                .Select(value => value.GetString()!).Order(StringComparer.Ordinal).ToArray();
            TestAssert.True(expected.SequenceEqual(NumericLabels(baseline)), "Independent Office scale: " + name);

            foreach (string owner in new[] { "value-definition", "category-definition", "plot-reference", "cross-reference", "all" })
            {
                var actual = Render(source, xml =>
                {
                    foreach (XElement id in xml.Descendants().Where(element => element.Name == C + "axId" || element.Name == C + "crossAx"))
                    {
                        string parent = id.Parent!.Name.LocalName;
                        bool selected = owner == "all" || (owner switch
                        {
                            "value-definition" => parent == "valAx" && id.Name == C + "axId",
                            "category-definition" => parent == "catAx" && id.Name == C + "axId",
                            "plot-reference" => parent.EndsWith("Chart", StringComparison.Ordinal),
                            _ => id.Name == C + "crossAx"
                        });
                        if (selected) id.SetAttributeValue("val", " +00" + (string)id.Attribute("val")! + " ");
                    }
                }, resolver).Page;
                TestAssert.True(expected.SequenceEqual(NumericLabels(actual)), "Numeric identity retains authored scale: " + name + "/" + owner);
                TestAssert.Equal(baseline.Content, actual.Content);
            }
        }
    }

    public static void PptxChartAxisIdentityPreservesRawAndMalformedRecovery()
    {
        byte[] source = File.ReadAllBytes(Path.Combine(Cases(), "solo-column.pptx"));
        var resolver = new PortableRenderingTests.PinnedResolver();
        PdfPage baseline = Render(source, _ => { }, resolver).Page;
        foreach (var pair in new[]
        {
            (Definition: " +004294967295 ", Reference: "4294967295", Match: true),
            (Definition: "-0", Reference: "+000", Match: true),
            (Definition: "opaque", Reference: "opaque", Match: true),
            (Definition: "Opaque", Reference: "opaque", Match: false),
            (Definition: "04294967296", Reference: "4294967296", Match: false),
            (Definition: "-1", Reference: "4294967295", Match: false),
            (Definition: "\u00a02140495176\u00a0", Reference: "2140495176", Match: false),
            (Definition: "", Reference: "2140495176", Match: false)
        })
        {
            var actual = Render(source, xml =>
            {
                string oldId = (string)xml.Descendants(C + "valAx").Single().Element(C + "axId")!.Attribute("val")!;
                foreach (var id in xml.Descendants().Where(element => element.Name == C + "axId" || element.Name == C + "crossAx"))
                    if ((string?)id.Attribute("val") == oldId)
                        id.SetAttributeValue("val", id.Parent?.Name == C + "valAx" && id.Name == C + "axId" ? pair.Definition : pair.Reference);
            }, resolver, inspect: true);
            TestAssert.Equal(pair.Match, baseline.Content == actual.Page.Content);
            if (pair.Definition.Length != 0)
                TestAssert.Equal(pair.Definition, actual.Scene!.Slides.Single().SlideNodes.Single().Chart!.Axes
                    .Single(axis => axis.AxisKind == PptxSceneChartAxisKind.Value).Id);
        }
    }

    public static void PptxComposedLineKeepsItsOwnMarkerAndLegendColors()
    {
        byte[] source = File.ReadAllBytes(Path.Combine(Cases(), "distinct-secondary.pptx"));
        TestAssert.Equal("22DED79F722C5D131EC7BA6DC6CDDF34F4F9FC1717772ED19ED8F878AB06A994",
            Convert.ToHexString(SHA256.HashData(source)));
        var resolver = new PortableRenderingTests.PinnedResolver();
        XNamespace a = OoxNamespaces.DrawingNamespace;
        RgbColor column = new(79, 129, 189);
        RgbColor marker = new(192, 80, 77);
        RgbColor line = new(190, 75, 72);
        (double X, double Y, double Size)? inheritedLabel = null;
        string? inheritedKeyPath = null;
        foreach (string strokeMode in new[] { "inherited", "explicit", "noFill", "zeroAlpha", "halfAlpha" })
        {
            bool lineVisible = strokeMode is "inherited" or "explicit" or "halfAlpha";
            PdfPage page = Render(source, xml =>
            {
                var plot = xml.Descendants(C + "plotArea").Single();
                plot.AddAfterSelf(new XElement(C + "legend",
                    new XElement(C + "legendPos", new XAttribute("val", "b")),
                    new XElement(C + "overlay", new XAttribute("val", 1))));
                var series = plot.Element(C + "lineChart")!.Element(C + "ser")!;
                series.Element(C + "cat")!.AddBeforeSelf(KeyedCategoryLabel());
                if (strokeMode == "inherited") return;
                XElement stroke = strokeMode == "noFill" ? new XElement(a + "noFill") : Solid("BE4B48");
                if (strokeMode is "zeroAlpha" or "halfAlpha")
                    stroke.Elements().Single().Add(new XElement(a + "alpha", new XAttribute("val", strokeMode == "halfAlpha" ? 50000 : 0)));
                series.Element(C + "tx")!.AddAfterSelf(
                    new XElement(C + "spPr", new XElement(a + "ln",
                        strokeMode == "explicit" ? null : new XAttribute("w", 28575), stroke)),
                    new XElement(C + "marker", new XElement(C + "symbol", new XAttribute("val", "diamond")),
                        new XElement(C + "size", new XAttribute("val", 7)),
                        new XElement(C + "spPr", Solid("C0504D"), new XElement(a + "ln", Solid("BE4B48")))));
            }, resolver).Page;

            var fills = PptxChartPaletteTests.ReadColoredPaints(page.Content).ToArray();
            TestAssert.Equal(9, fills.Count(color => color == column)); // Eight columns and their key.
            TestAssert.Equal(10, fills.Count(color => color == marker)); // Eight secondary markers and both keys.
            string operation = "";
            var linePaints = PptxChartPaletteTests.ReadColoredPaints(page.Content, painted => operation = painted, strokes: true)
                .Select(color => (Color: color, Operation: operation)).Where(paint => paint.Color == line).ToArray();
            TestAssert.Equal(lineVisible ? 13 : 10, linePaints.Length); // The ten marker rims always paint.
            var keySegments = linePaints.Where(paint => paint.Operation.EndsWith(" l S", StringComparison.Ordinal)).ToArray();
            TestAssert.Equal(lineVisible ? 2 : 0, keySegments.Length);
            if (lineVisible)
            {
                inheritedKeyPath ??= keySegments[0].Operation;
                TestAssert.Equal(inheritedKeyPath, keySegments[0].Operation);
            }
            if (strokeMode == "halfAlpha")
            {
                var segments = PptxLinePointStyleTests.ReadStrokeSegments(page).Where(segment => segment.Color == line).ToArray();
                var keyAndPlot = segments.Where(segment => segment.Width == 2.25d).ToArray();
                TestAssert.Equal(9, keyAndPlot.Length);
                TestAssert.Equal(3, keyAndPlot.Select(segment => segment.PathIndex).Distinct().Count());
                TestAssert.True(keyAndPlot.All(segment => segment.Opacity == .5d),
                    "The plot stroke and both key segments use the authored opacity.");
                var rims = segments.Where(segment => segment.Width == 1d).ToArray();
                TestAssert.Equal(10, rims.Select(segment => segment.PathIndex).Distinct().Count());
                TestAssert.True(rims.All(segment => segment.Opacity == 1d), "Marker rims retain their own opacity.");
                TestAssert.Equal(1d, page.ExtGStates.Single(state => state.StrokeAlpha == .5d).FillAlpha);
            }
            var label = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, false,
                fontResourceFilter: name => name.StartsWith("CLD", StringComparison.Ordinal)).Single();
            TestAssert.Equal("W4", label.Text);
            var labelGeometry = (label.X, label.Y, label.Size);
            if (inheritedLabel is { } inherited) TestAssert.Equal(inherited, labelGeometry);
            else inheritedLabel = labelGeometry;
            string legend = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, false,
                fontResourceFilter: name => name.StartsWith("CL", StringComparison.Ordinal) &&
                    !name.StartsWith("CLD", StringComparison.Ordinal)).Select(show => show.Text));
            TestAssert.Equal("ActualActual", legend);
            TestAssert.Equal(10, NumericLabels(page).Length);
            PdfContentValidator.ValidatePage(page, 0, default);
        }

        XElement Solid(string rgb) => new(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", rgb)));
        XElement KeyedCategoryLabel() => new(C + "dLbls",
            new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", 3)),
                new XElement(C + "txPr", new XElement(a + "bodyPr"), new XElement(a + "lstStyle"),
                    new XElement(a + "p", new XElement(a + "pPr", new XElement(a + "defRPr",
                        new XAttribute("sz", 1200), new XElement(a + "latin", new XAttribute("typeface", "Calibri")))))),
                new XElement(C + "dLblPos", new XAttribute("val", "t")), DisplayFlags(1)),
            DisplayFlags(0));
        IEnumerable<XElement> DisplayFlags(int visible)
        {
            yield return new XElement(C + "showLegendKey", new XAttribute("val", visible));
            yield return new XElement(C + "showVal", new XAttribute("val", 0));
            yield return new XElement(C + "showCatName", new XAttribute("val", visible));
            yield return new XElement(C + "showSerName", new XAttribute("val", 0));
            yield return new XElement(C + "showPercent", new XAttribute("val", 0));
            yield return new XElement(C + "showBubbleSize", new XAttribute("val", 0));
        }
    }

    private static string Cases() => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "ComposedAxes"));

    private static string[] NumericLabels(PdfPage page) => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page,
        usePageCoordinates: false, fontResourceFilter: name => name.StartsWith("CVA", StringComparison.Ordinal))
        .Select(show => show.Text).Order(StringComparer.Ordinal).ToArray();

    private static (PdfPage Page, PptxScene? Scene) Render(byte[] source, Action<XDocument> change,
        PortableRenderingTests.PinnedResolver resolver, bool inspect = false)
    {
        using var stream = new MemoryStream();
        stream.Write(source); stream.Position = 0;
        using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
        {
            var entry = archive.GetEntry("ppt/charts/chart1.xml")!;
            XDocument xml;
            using (var input = entry.Open()) xml = XDocument.Load(input);
            change(xml);
            entry.Delete();
            using var output = archive.CreateEntry("ppt/charts/chart1.xml").Open();
            xml.Save(output);
        }
        stream.Position = 0;
        using var package = OoxPackage.Open(stream, default);
        var document = new PptxReader().Read(package, default);
        var scene = inspect ? new PptxSceneBuilder().Build(document, package, default) : null;
        var diagnostics = new List<Lokad.OoxPdf.Diagnostics.OoxPdfDiagnostic>();
        var page = new PptxRenderer(resolver).RenderPagesAsync(document, package, diagnostics.Add, default)
            .ToBlockingEnumerable().Single();
        TestAssert.Equal(0, diagnostics.Count);
        return (page, scene);
    }
}
