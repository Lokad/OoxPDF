using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxChartLabelDefaultsTests
{
    // Independent Office controls cover these five families.
    // A key is an adornment of label text, not a standalone label unit.
    private static readonly (string Input, int Keys, bool Stroke, string[] UnformattedComponents)[] VisibilityCases =
    [
        ("BuiltinPalettes/line-3.pptx", 18, true, ["showPercent", "showBubbleSize"]),
        ("BuiltinPalettes/area-3.pptx", 18, false, ["showPercent", "showBubbleSize"]),
        ("BuiltinPalettes/count-series-3.pptx", 18, false, ["showPercent", "showBubbleSize"]),
        ("BuiltinPalettes/pie-vary.pptx", 6, false, ["showBubbleSize"]),
        ("pptx-ladder-11-chart-scatter-clusters-port.pptx", 10, false, ["showPercent"])
    ];

    public static void PptxEmptyDataLabelKeysPreserveDisabledContentAcrossPlotKinds()
    {
        foreach (var source in VisibilityCases)
        {
            var disabled = RenderVisibilityCase(source.Input, key: false, value: false);
            var keyOnly = RenderVisibilityCase(source.Input, key: true, value: false);
            TestAssert.Equal(disabled.Content, keyOnly.Content);
            TestAssert.True(disabled.Annotations.SequenceEqual(keyOnly.Annotations), source.Input + ": key-only labels add no annotations.");

            var baselineFills = PptxChartPaletteTests.ReadColoredPaints(keyOnly.Content, strokes: false).ToArray();
            var baselineStrokes = PptxChartPaletteTests.ReadColoredPaints(keyOnly.Content, strokes: true).ToArray();
            foreach (string component in source.UnformattedComponents)
            {
                var empty = RenderVisibilityCase(source.Input, key: true, value: false,
                    labels => labels.Element(C + component)!.SetAttributeValue("val", "1"));
                TestAssert.True(baselineFills.SequenceEqual(PptxChartPaletteTests.ReadColoredPaints(empty.Content, strokes: false)) &&
                    baselineStrokes.SequenceEqual(PptxChartPaletteTests.ReadColoredPaints(empty.Content, strokes: true)),
                    $"{source.Input}: {component} adds no key paint without formatted text.");
                TestAssert.True(keyOnly.Annotations.SequenceEqual(empty.Annotations),
                    $"{source.Input}: {component} adds no annotations without formatted text.");
            }
        }
    }

    public static void PptxEmptyDataLabelKeysDoNotCreateBackgrounds()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        void Background(XElement labels) => labels.AddFirst(new XElement(C + "spPr",
            new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "F7E188")))));
        var disabled = RenderVisibilityCase(VisibilityCases[0].Input, key: false, value: false, Background);
        var keyOnly = RenderVisibilityCase(VisibilityCases[0].Input, key: true, value: false, Background);
        TestAssert.Equal(disabled.Content, keyOnly.Content);
        TestAssert.True(!PptxChartPaletteTests.ReadColoredPaints(keyOnly.Content)
            .Any(color => color.Red == 0xF7 && color.Green == 0xE1 && color.Blue == 0x88),
            "Empty label units do not paint their authored background.");
    }

    public static void PptxVisibleDataLabelsKeepKeysAcrossPlotKinds()
    {
        foreach (var source in VisibilityCases)
        {
            var plain = RenderVisibilityCase(source.Input, key: false, value: true);
            var keys = RenderVisibilityCase(source.Input, key: true, value: true);
            int before = PptxChartPaletteTests.ReadColoredPaints(plain.Content, strokes: source.Stroke).Count();
            int after = PptxChartPaletteTests.ReadColoredPaints(keys.Content, strokes: source.Stroke).Count();
            TestAssert.Equal(source.Keys, after - before);
        }
    }

    public static void PptxCustomDataLabelTextKeepsItsKeysWithoutEmptySiblings()
    {
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        var page = RenderVisibilityCase(VisibilityCases[0].Input, key: true, value: false, labels =>
            labels.AddFirst(new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", "2")),
                new XElement(C + "tx", new XElement(C + "rich", new XElement(a + "bodyPr"), new XElement(a + "lstStyle"),
                    new XElement(a + "p", new XElement(a + "pPr", new XElement(a + "defRPr", new XAttribute("sz", "1800"))),
                        new XElement(a + "r", new XElement(a + "t", "NamedPoint"))))))));
        // Three plot paths, three legend keys and three custom-label keys.
        TestAssert.Equal(9, PptxChartPaletteTests.ReadColoredPaints(page.Content, strokes: true).Count());
    }

    public static void PptxPointDataLabelUsesSavedLocalCellWhenCacheIsAbsent()
    {
        const string chartPart = "ppt/charts/chart1.xml";
        const string localCell = "Sheet1!$C$1";
        var parts = ReadChartFixtureParts("pptx-ladder-11-chart-area-2series-port.pptx");
        var original = XDocument.Parse(Encoding.UTF8.GetString(parts[chartPart]));
        parts.Remove(chartPart);
        var resolver = new PortableRenderingTests.PinnedResolver();

        var cached = Render(localCell, "Cost");
        TestAssert.Equal("Cost", AreaLabelText(cached));
        TestAssert.Equal(cached.Content, Render(localCell).Content);
        TestAssert.Equal(cached.Content, Render(localCell, string.Empty).Content);

        var conflict = Render(localCell, "Published");
        TestAssert.Equal("Published", AreaLabelText(conflict));
        TestAssert.Equal(conflict.Content, Render("Sheet1!$Z$99", "Published").Content);

        var unavailable = Render("[Other.xlsx]Sheet1!$C$1");
        TestAssert.Equal(string.Empty, AreaLabelText(unavailable));
        TestAssert.Equal(unavailable.Content, Render("Sheet1!$C$1:$C$2").Content);
        TestAssert.Equal(unavailable.Content, Render(localCell, deleted: true).Content);

        PdfPage Render(string reference, string? cache = null, bool deleted = false)
        {
            var chart = new XDocument(original);
            var source = new XElement(C + "strRef", new XElement(C + "f", reference));
            if (cache is not null)
                source.Add(new XElement(C + "strCache",
                    new XElement(C + "ptCount", new XAttribute("val", cache.Length == 0 ? 0 : 1)),
                    cache.Length == 0 ? null : new XElement(C + "pt",
                        new XAttribute("idx", 0), new XElement(C + "v", cache))));

            var point = new XElement(C + "dLbl", new XElement(C + "idx", new XAttribute("val", 2)),
                deleted ? new XElement(C + "delete", new XAttribute("val", 1)) : null,
                new XElement(C + "tx", source),
                new XElement(C + "dLblPos", new XAttribute("val", "r")), DisabledComponents());
            chart.Descendants(C + "areaChart").Single().Elements(C + "ser").First()
                .Element(C + "cat")!.AddBeforeSelf(new XElement(C + "dLbls", point, DisabledComponents()));
            return RenderChartPage(chart, parts, resolver);
        }

        static IEnumerable<XElement> DisabledComponents() =>
            Components.Select(component => new XElement(C + component.Element, new XAttribute("val", 0)));
    }

    private static Dictionary<string, byte[]> ReadChartFixtureParts(string input)
    {
        using var archive = ZipFile.OpenRead(TestFixtures.PublicCasePath(input));
        var parts = new Dictionary<string, byte[]>();
        foreach (var entry in archive.Entries)
        {
            using var source = entry.Open();
            using var copy = new MemoryStream();
            source.CopyTo(copy);
            parts.Add(entry.FullName, copy.ToArray());
        }
        return parts;
    }

    private static PdfPage RenderVisibilityCase(string input, bool key, bool value, Action<XElement>? customize = null)
    {
        var parts = ReadChartFixtureParts(input);
        var xml = XDocument.Parse(Encoding.UTF8.GetString(parts["ppt/charts/chart1.xml"]));
        var plot = xml.Descendants(C + "plotArea").Single().Elements().Single(element => element.Name.LocalName.EndsWith("Chart", StringComparison.Ordinal));
        var labels = plot.Element(C + "dLbls");
        if (labels is null)
        {
            labels = new XElement(C + "dLbls");
            plot.Elements(C + "ser").Last().AddAfterSelf(labels);
        }
        foreach (var component in Components)
        {
            var flag = labels.Element(C + component.Element);
            if (flag is null) { flag = new XElement(C + component.Element); labels.Add(flag); }
            flag.SetAttributeValue("val", component.Element == "showLegendKey" ? key ? "1" : "0" :
                component.Element == "showVal" && value ? "1" : "0");
        }
        customize?.Invoke(labels);
        parts["ppt/charts/chart1.xml"] = Encoding.UTF8.GetBytes(xml.ToString());
        using var bytes = TestFixtures.CreateZipPackage(parts);
        using var package = OoxPackage.Open(bytes, default);
        var document = new PptxReader().Read(package, default);
        return new PptxRenderer(new PortableRenderingTests.PinnedResolver()).RenderPagesAsync(document, package, null, default)
            .ToBlockingEnumerable().Single();
    }
}
