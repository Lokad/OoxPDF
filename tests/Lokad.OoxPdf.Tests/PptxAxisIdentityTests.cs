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
            usePageCoordinates: false, fontResourceFilter: name => name.StartsWith("CBD", StringComparison.Ordinal))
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

    public static void PptxComposedNextToAxesKeepTheirOwnStrokesAndTicks()
    {
        byte[] source = File.ReadAllBytes(Path.Combine(Cases(), "distinct-secondary.pptx"));
        TestAssert.Equal("22DED79F722C5D131EC7BA6DC6CDDF34F4F9FC1717772ED19ED8F878AB06A994",
            Convert.ToHexString(SHA256.HashData(source)));
        var resolver = new PortableRenderingTests.PinnedResolver();
        var red = new RgbColor(255, 0, 0);
        PdfPage original = Render(source, _ => { }, resolver).Page;
        var (rules, ticks) = RedAxisPaint(original);
        TestAssert.Equal(2, rules.Length);
        TestAssert.Equal(10, ticks.Length);
        // The exact PowerPoint export places the outer rule about 1.52 pt
        // before the primary labels. The portable font can shift both bands.
        double outerX = rules[0].Start.X;
        double innerX = rules[1].Start.X;
        var labels = DocxCommentsTests.ReadEmbeddedGlyphTextShows(original,
            usePageCoordinates: false, fontResourceFilter: name => name.StartsWith("CVA", StringComparison.Ordinal));
        var primaryLabels = labels.Where(label => label.X > outerX && label.X < innerX).ToArray();
        TestAssert.Equal(5, primaryLabels.Length);
        TestAssert.Equal(5, labels.Count(label => label.X < outerX));
        TestAssert.True(Math.Abs(primaryLabels.Min(label => label.X) - outerX - 1.52d) < 0.1d,
            "The outer rule separates the measured numeric strips under font substitution.");
        foreach (var rule in rules)
        {
            var ownedTicks = ticks.Where(tick => tick.End.X == rule.Start.X).ToArray();
            TestAssert.Equal(5, ownedTicks.Length);
            TestAssert.True(ownedTicks.All(tick => Math.Abs(tick.End.X - tick.Start.X - 5.71d) < .1d),
                "Each axis uses its own five outward major ticks at the native length.");
            double bottom = Math.Min(rule.Start.Y, rule.End.Y);
            double interval = Math.Abs(rule.Start.Y - rule.End.Y) / 4d;
            TestAssert.True(ownedTicks.OrderBy(tick => tick.Start.Y)
                .Select((tick, index) => Math.Abs(tick.Start.Y - bottom - index * interval))
                .All(error => error < .005d), "Ticks follow the owning axis intervals.");
        }

        PdfPage defaultLabels = Render(source, xml =>
        {
            foreach (XElement axis in xml.Descendants(C + "valAx"))
                axis.Element(C + "tickLblPos")!.Attribute("val")!.Remove();
        }, resolver).Page;
        TestAssert.Equal(original.Content, defaultLabels.Content);

        XNamespace a = OoxNamespaces.DrawingNamespace;
        foreach (string mode in new[] { "none", "noFill", "zeroAlpha", "halfAlpha", "deleted", "custom" })
        {
            PdfPage edited = Render(source, xml =>
            {
                XElement axis = xml.Descendants(C + "valAx").Last();
                XElement line = axis.Element(C + "spPr")!.Element(a + "ln")!;
                if (mode == "none") axis.Element(C + "majorTickMark")!.SetAttributeValue("val", "none");
                else if (mode == "deleted") axis.Element(C + "delete")!.SetAttributeValue("val", 1);
                else if (mode == "noFill") line.Element(a + "solidFill")!.ReplaceWith(new XElement(a + "noFill"));
                else if (mode == "custom")
                {
                    line.SetAttributeValue("w", 25400);
                    axis.Element(C + "majorUnit")!.SetAttributeValue("val", 100);
                }
                else line.Descendants(a + "srgbClr").Single().Add(new XElement(a + "alpha",
                    new XAttribute("val", mode == "halfAlpha" ? 50000 : 0)));
            }, resolver).Page;
            var (editedRules, editedTicks) = RedAxisPaint(edited);
            bool outerVisible = mode is "none" or "halfAlpha" or "custom";
            TestAssert.Equal(outerVisible ? 2 : 1, editedRules.Length);
            TestAssert.Equal(mode == "halfAlpha" ? 10 : mode == "custom" ? 8 : 5, editedTicks.Length);
            if (mode != "deleted")
                TestAssert.Equal(innerX, editedRules[^1].Start.X);
            if (mode is not ("deleted" or "custom"))
                TestAssert.True(NumericLabels(original).SequenceEqual(NumericLabels(edited)),
                    "Editing the secondary paint leaves both numeric strips intact.");
            if (outerVisible)
            {
                TestAssert.Equal(outerX, editedRules[0].Start.X);
                TestAssert.Equal(mode == "halfAlpha" ? .5d : 1d, editedRules[0].Opacity);
            }
            if (mode == "halfAlpha")
                TestAssert.True(editedTicks.Where(tick => tick.End.X == outerX).All(tick => tick.Opacity == .5d),
                    "The outer ticks inherit their axis stroke opacity.");
            if (mode == "custom")
            {
                TestAssert.Equal(2d, editedRules[0].Width);
                var outerTicks = editedTicks.Where(tick => tick.End.X == outerX).ToArray();
                TestAssert.Equal(3, outerTicks.Length);
                TestAssert.True(outerTicks.All(tick => tick.Width == 2d),
                    "The secondary major unit and authored stroke width own only the outer axis.");
            }
        }

        byte[] shared = File.ReadAllBytes(Path.Combine(Cases(), "shared-column-line.pptx"));
        var (sharedRules, sharedTicks) = RedAxisPaint(Render(shared, _ => { }, resolver).Page);
        TestAssert.Equal(1, sharedRules.Length);
        TestAssert.Equal(5, sharedTicks.Length);

        (PptxLinePointStyleTests.StrokeSegment[] Rules, PptxLinePointStyleTests.StrokeSegment[] Ticks) RedAxisPaint(PdfPage page)
        {
            var strokes = PptxLinePointStyleTests.ReadStrokeSegments(page)
                .Where(segment => segment.Color == red && segment.Width is 1d or 2d && segment.Opacity > 0d).ToArray();
            return (strokes.Where(segment => segment.Start.X == segment.End.X && Math.Abs(segment.Start.Y - segment.End.Y) > 300d)
                    .OrderBy(segment => segment.Start.X).ToArray(),
                strokes.Where(segment => segment.Start.Y == segment.End.Y && segment.End.X - segment.Start.X is > 5d and < 6d)
                    .ToArray());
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
