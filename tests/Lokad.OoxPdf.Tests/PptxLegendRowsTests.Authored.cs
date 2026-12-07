using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxLegendRowsTests
{
    public static void PptxLineSeriesLegendDeletionUsesDisplaySlots()
    {
        foreach (var (deleted, surviving) in new (int[], int[])[]
        {
            ([0], [2, 3]),
            ([2], [1, 2]),
            ([0, 1, 2], []),
            ([8], [1, 2, 3]),
        })
        {
            string deletions = string.Concat(deleted.Select(index =>
                $"<c:legendEntry><c:idx val=\"{index}\"/><c:delete val=\"1\"/></c:legendEntry>"));
            PdfPage page = Render(840, 12, 3, overlay: false, legendMetadata: deletions).Page;
            var names = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
                fontResourceFilter: name => name.StartsWith("CL", StringComparison.Ordinal));
            TestAssert.True(names.Select(show => show.Text).SequenceEqual(surviving.Select(slot => $"North West Region {slot}")),
                "A line chart paints only the surviving legend entries in display order.");
        }
    }

    public static void PptxExplicitSeriesLegendDeletionKeepsThePlottedSeries()
    {
        const string fixture = "PointLegends/multiple-series.pptx";
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", fixture));
        byte[] source = File.ReadAllBytes(path);
        TestAssert.Equal("61C8A00DF69BF961D9D8EF808D741415FC890A6DB17166CBC0801E3210720EC5",
            Convert.ToHexString(SHA256.HashData(source)));
        XNamespace c = "http://schemas.openxmlformats.org/drawingml/2006/chart";
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";

        foreach (bool combo in new[] { false, true })
        {
            // Moving the first source series to a line group changes its
            // legend slot while preserving both its source index and order.
            string first = combo ? "Series 2" : "Series 1";
            string second = combo ? "Series 1" : "Series 2";
            PdfPage baseline = Render(combo, []);
            Check(baseline, [first, second], combo);
            TestAssert.Equal(baseline.Content, Render(combo, [Entry(1, "0"), Entry(8, "1")]).Content);

            Check(Render(combo, [Entry(1, "1")]), [first], combo);
            PdfPage deletesFirst = Render(combo, [Entry(0, null)]);
            Check(deletesFirst, [second], combo);
            if (!combo)
            {
                TestAssert.Equal(deletesFirst.Content,
                    Render(false, [Entry(0, "1")], reverseSource: true).Content);
                TestAssert.Equal(Render(false, [], duplicateOrder: true).Content,
                    Render(false, [Entry(0, "1")], duplicateOrder: true).Content);
            }
            Check(Render(combo, [Entry(0, "true"), Entry(1, "1")]), [], combo);

            var captionPaint = new XElement(c + "legendEntry", new XElement(c + "idx", new XAttribute("val", 1)),
                new XElement(c + "txPr", new XElement(a + "bodyPr"),
                    new XElement(a + "p", new XElement(a + "pPr", new XElement(a + "defRPr",
                        new XElement(a + "solidFill", new XElement(a + "srgbClr", new XAttribute("val", "123456"))))))));
            PdfPage painted = Render(combo, [Entry(0, "1"), captionPaint]);
            Check(painted, [second], combo);
            string caption = Regex.Matches(painted.Content, @"(?s)BT\s+.*?\s+ET")
                .Single(block => Regex.IsMatch(block.Value, @"/CL[0-9]+ [0-9.]+ Tf")).Value;
            TestAssert.Contains("0.071 0.204 0.337 rg", caption);
        }
        XElement Entry(int index, string? value) => new(c + "legendEntry",
            new XElement(c + "idx", new XAttribute("val", index)),
            new XElement(c + "delete", value is null ? null : new XAttribute("val", value)));

        PdfPage Render(bool combo, XElement[] entries, bool reverseSource = false, bool duplicateOrder = false)
        {
            using var stream = new MemoryStream();
            stream.Write(source);
            stream.Position = 0;
            if (combo || reverseSource || duplicateOrder || entries.Length > 0)
            {
                using var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true);
                const string part = "ppt/charts/chart1.xml";
                ZipArchiveEntry chartEntry = archive.GetEntry(part)!;
                XDocument chart;
                using (Stream input = chartEntry.Open()) chart = XDocument.Load(input);
                XElement chartBody = chart.Root!.Element(c + "chart")!;
                chartBody.Element(c + "legend")!.Element(c + "legendPos")!.AddAfterSelf(entries);
                if (combo || reverseSource || duplicateOrder)
                {
                    XElement bars = chartBody.Element(c + "plotArea")!.Element(c + "barChart")!;
                    XElement first = bars.Elements(c + "ser").First();
                    XElement last = bars.Elements(c + "ser").Last();
                    if (duplicateOrder)
                        last.Element(c + "order")!.SetAttributeValue("val", (string?)first.Element(c + "order")!.Attribute("val"));
                    else
                    {
                        first.Remove();
                        if (combo)
                            bars.AddAfterSelf(new XElement(c + "lineChart",
                                new XElement(c + "grouping", new XAttribute("val", "standard")), first,
                                bars.Elements(c + "axId")));
                        else
                            last.AddAfterSelf(first);
                    }
                }
                chartEntry.Delete();
                using Stream output = archive.CreateEntry(part).Open();
                chart.Save(output);
            }

            stream.Position = 0;
            using var package = OoxPackage.Open(stream, default);
            var document = new PptxReader().Read(package, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, null, default).ToBlockingEnumerable().Single();
        }

        static void Check(PdfPage page, string[] expectedNames, bool combo)
        {
            var names = DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
                fontResourceFilter: name => name.StartsWith("CL", StringComparison.Ordinal));
            TestAssert.True(names.Select(show => show.Text).SequenceEqual(expectedNames),
                "The legend paints precisely the surviving series names in order.");
            var fills = Regex.Matches(page.Content, @"[-\d.]+ [-\d.]+ ([-\d.]+) ([-\d.]+) re f")
                .Select(match => (Width: double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture),
                    Height: double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture))).ToArray();
            if (!combo)
                TestAssert.Equal(expectedNames.Length, fills.Count(fill => fill.Width is > 3d and < 10d && fill.Width == fill.Height));
            TestAssert.Equal(combo ? 6 : 12, fills.Count(fill => fill.Width is > 15d and < 100d && fill.Height > 100d));
        }
    }

    public static void PptxAuthoredPolarLegendKeepsEveryCompleteNameInsideItsClip()
    {
        // This is the unchanged public source whose independent Office export
        // paints six names in an authored144x108pt legend. A whole-page image
        // gate also passed the old candidate even though four names were clipped.
        string path = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "PolarLegends", "authored-top.pptx"));
        var source = PptxInheritanceFixture.ReadParts(path, "367BD89B5D867DB15B95DA48BF26F1A502982A6011612F5A76CA1D51AE3FB634");
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace metadata = "urn:ooxpdf:qualification:inert";
        var diagnostics = new List<OoxPdfDiagnostic>();
        PdfPage page = Render();
        var names = ReadNames(page);
        TestAssert.Equal(string.Concat(Enumerable.Range(1, 6).Select(i => $"Category {i}")),
            string.Concat(names.Select(show => show.Text)));
        AssertLegendTextInsideClip(names, ReadPolarLegendClip(page, 144));
        TestAssert.True(!diagnostics.Any(item => item.Message.Contains("overflowing entries", StringComparison.Ordinal)),
            "All six names fit the supplied container without shrinking their text.");

        foreach (string owner in new[] { "plotArea", "chart" })
        {
            PdfPage foreignLegend = Render(chart =>
                AddMetadata(owner == "chart" ? chart : chart.Element(c + owner)!,
                    new XElement(c + "legend", Deletions())));
            TestAssert.True(page.Content == foreignLegend.Content,
                "A legend inside an extension cannot change the authored legend, its keys, or the plot.");
        }

        PdfPage actualDeletion = Render(chart =>
            chart.Element(c + "legend")!.Element(c + "legendPos")!.AddAfterSelf(Deletions()));
        TestAssert.Equal(0, ReadNames(actualDeletion).Length);

        var titled = Render(chart => AddTitle(chart));
        var foreignPlot = Render(chart => AddMetadata(AddTitle(chart), new XElement(c + "plotArea", new XElement(c + "layout"))));
        TestAssert.True(titled.Content == foreignPlot.Content,
            "An extension under the title cannot replace its chart's plot.");

        XElement AddTitle(XElement chart)
        {
            var title = new XElement(c + "title", new XElement(c + "layout"));
            chart.AddFirst(title);
            return title;
        }

        IEnumerable<XElement> Deletions() => Enumerable.Range(0, 6).Select(index =>
            new XElement(c + "legendEntry", new XElement(c + "idx", new XAttribute("val", index)),
                new XElement(c + "delete", new XAttribute("val", "1"))));

        void AddMetadata(XElement owner, XElement payload)
        {
            XElement? extensions = owner.Element(c + "extLst");
            if (extensions is null)
            {
                extensions = new XElement(c + "extLst");
                owner.Add(extensions);
            }
            extensions.Add(new XElement(c + "ext", new XAttribute("uri", "{C1DBEC6A-6D22-422F-9B63-FD9D4F5DBF16}"),
                new XElement(metadata + "metadata", payload)));
        }

        PdfPage Render(Action<XElement>? mutate = null)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            if (mutate is not null)
                PptxInheritanceFixture.Edit(parts, "ppt/charts/chart1.xml", chart => mutate(chart.Root!.Element(c + "chart")!));
            using var stream = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(stream, default);
            var document = new PptxReader().Read(package, default);
            return new PptxRenderer(new PortableRenderingTests.PinnedResolver())
                .RenderPagesAsync(document, package, diagnostics.Add, default).ToBlockingEnumerable().Single();
        }

        static (PdfEmbeddedFont Font, string Text, double Size, double X, double Y)[] ReadNames(PdfPage page) =>
            DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: false,
                fontResourceFilter: name => name.StartsWith("CL", StringComparison.Ordinal)).ToArray();
    }

    private static void AssertLegendTextInsideClip(
        IEnumerable<(PdfEmbeddedFont Font, string Text, double Size, double X, double Y)> names, double[] clip)
    {
        foreach (var show in names)
        {
            var font = show.Font.Font;
            double scale = show.Size / font.UnitsPerEm;
            double x = show.X;
            foreach (char character in show.Text)
            {
                ushort glyph = font.MapCodePoint(character);
                bool measured = font.TryGetGlyphBounds(glyph, out var ink);
                TestAssert.True(measured || char.IsWhiteSpace(character), "The pinned font supplies bounds for every painted letter and digit.");
                if (measured)
                    TestAssert.True(x + ink.XMin * scale >= clip[0] - .01d &&
                        x + ink.XMax * scale <= clip[0] + clip[2] + .01d &&
                        show.Y + ink.YMin * scale >= clip[1] - .01d &&
                        show.Y + ink.YMax * scale <= clip[1] + clip[3] + .01d,
                        $"Every glyph in {show.Text} must paint inside the actual legend clip; emitted text alone is insufficient.");
                x += font.GetAdvanceWidth(glyph) * scale;
            }
        }
    }
}
