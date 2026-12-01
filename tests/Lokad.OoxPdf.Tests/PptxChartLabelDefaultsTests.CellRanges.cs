using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxChartLabelDefaultsTests
{
    private static readonly XNamespace CellRangeExtension = "http://schemas.microsoft.com/office/drawing/2012/chart";

    public static void PptxCachedCellRangeLabelsUseTheirSeriesPointAndVisibility()
    {
        XDocument source = MarkerSource(["", ""]);
        DeclareIgnorableCellRangeNamespace(source);
        XElement plot = source.Descendants(C + "lineChart").Single();
        XElement labels = plot.Element(C + "dLbls")!;
        labels.ReplaceNodes(Components.Select(component =>
            new XElement(C + component.Element, new XAttribute("val", component.Property == "ShowValue" ? 1 : 0))));
        labels.Add(ShowCellRange(null));
        var series = plot.Elements(C + "ser").ToArray();
        series[0].Add(CellRangeCache((2, "East"), (0, "West")));
        series[1].Add(CellRangeCache((1, "Central")));
        var labelText = LabelText(RenderChartPage(source));
        foreach (string label in new[] { "West, 2", "4", "East, 3", "Central, 2.8" })
            TestAssert.True(labelText.Contains(label, StringComparer.Ordinal), $"Expected the complete data label '{label}'.");

        XElement firstPoint = new(C + "dLbl", new XElement(C + "idx", new XAttribute("val", 0)), ShowCellRange(false));
        XElement hiddenPoint = new(C + "dLbl", new XElement(C + "idx", new XAttribute("val", 2)),
            new XElement(C + "delete", new XAttribute("val", 1)));
        labels.AddFirst(firstPoint, hiddenPoint);
        labelText = LabelText(RenderChartPage(source));
        TestAssert.DoesNotContain("West", string.Concat(labelText));
        TestAssert.DoesNotContain("East", string.Concat(labelText));
        TestAssert.True(labelText.Contains("Central, 2.8", StringComparer.Ordinal), "The second series keeps its own cached label.");
    }

    public static void PptxCachedCellRangeFieldsKeepAuthoredFormattingAndLiteralText()
    {
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XDocument source = MarkerSource([""]);
        XElement plot = source.Descendants(C + "lineChart").Single();
        XElement series = plot.Element(C + "ser")!;
        series.Add(CellRangeCache((1, "Point owner")));
        XElement plotLabels = plot.Element(C + "dLbls")!;
        plotLabels.ReplaceNodes(Components.Select(component =>
            new XElement(C + component.Element, new XAttribute("val", 0))));
        XElement owner = new(C + "dLbl", new XElement(C + "idx", new XAttribute("val", 1)));
        var field = new XElement(a + "fld", new XAttribute("type", "CELLRANGE"),
            new XAttribute("id", "{77777777-7777-7777-7777-777777777777}"),
            new XElement(a + "rPr", new XAttribute("sz", "1300"), new XAttribute("b", "1")),
            new XElement(a + "t", "[Localized range]"));
        owner.Add(new XElement(C + "tx", new XElement(C + "rich", new XElement(a + "bodyPr"),
            new XElement(a + "p", new XElement(a + "r", new XElement(a + "t", "Caption ")),
                field, new XElement(a + "r", new XElement(a + "t", " [CELLRANGE]"))))));
        owner.Add(ShowCellRange(true));
        plotLabels.AddFirst(owner);
        PdfPage authored = RenderChartPage(source);
        TestAssert.Equal("Caption Point owner [CELLRANGE]", string.Concat(LabelText(authored)));
        DeclareIgnorableCellRangeNamespace(source);
        TestAssert.Equal(authored.Content, RenderChartPage(source).Content);

        field.Name = a + "r";
        field.RemoveAttributes();
        field.Element(a + "t")!.Value = "Point owner";
        TestAssert.Equal(RenderChartPage(source).Content, authored.Content);
    }

    private static void DeclareIgnorableCellRangeNamespace(XDocument source)
    {
        XElement root = source.Root!;
        XNamespace compatibility = OoxNamespaces.MarkupCompatibilityNamespace;
        root.SetAttributeValue(XNamespace.Xmlns + "mc", compatibility.NamespaceName);
        root.SetAttributeValue(XNamespace.Xmlns + "c15", CellRangeExtension.NamespaceName);
        root.SetAttributeValue(compatibility + "Ignorable", "c15");
    }

    private static XElement ShowCellRange(bool? show) =>
        new(C + "extLst", new XElement(C + "ext", new XAttribute("uri", "{CE6537A1-D6FC-4f65-9D91-7224C49458BB}"),
            new XElement(CellRangeExtension + "showDataLabelsRange", show is { } value ? new XAttribute("val", value ? 1 : 0) : null)));

    private static XElement CellRangeCache(params (int Index, string Text)[] text) =>
        new(C + "extLst", new XElement(C + "ext", new XAttribute("uri", "{02D57815-91ED-43CB-92C2-25804820EDAC}"),
            new XElement(CellRangeExtension + "datalabelsRange", new XElement(CellRangeExtension + "f", "Sheet1!$D$2:$D$4"),
                new XElement(CellRangeExtension + "dlblRangeCache",
                    new XElement(C + "ptCount", new XAttribute("val", 3)),
                    text.Select(point => new XElement(C + "pt", new XAttribute("idx", point.Index), new XElement(C + "v", point.Text)))))));

    private static string[] LabelText(PdfPage page) =>
        DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, false,
            fontResourceFilter: resource => resource.StartsWith("CLD", StringComparison.Ordinal)).Select(show => show.Text).ToArray();
}
