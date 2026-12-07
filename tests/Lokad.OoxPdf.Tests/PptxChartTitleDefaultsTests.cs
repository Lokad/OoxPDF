using System.Globalization;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxChartTitleDefaultsTests
{
    private const string AutomaticTitleFixture = "ChartTitles/automatic-title-default.pptx";

    public static void PptxInferredTitleUsesWorkbookWhenSeriesNameCacheIsAbsent()
    {
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        byte[] source = File.ReadAllBytes(TestFixtures.PublicCasePath(AutomaticTitleFixture));
        byte[] cached = RenderAutomaticTitleFixture(source);
        TestAssert.True(HasTitle(cached), "The Office fixture must paint an automatic chart title.");
        byte[] uncached = RenderAutomaticTitleFixture(source, chart => SeriesReference(chart).Element(c + "strCache")!.Remove());
        TestAssert.True(cached.AsSpan().SequenceEqual(uncached),
            "The same series name in the workbook must retain the chart title, plot layout, and complete PDF.");
        byte[] withExtension = RenderAutomaticTitleFixture(source, chart =>
            SeriesReference(chart).Element(c + "strCache")!.ReplaceWith(ChartStringCache(null, withCacheExtension: true)!));
        TestAssert.True(uncached.AsSpan().SequenceEqual(withExtension),
            "Extension metadata cannot replace the saved series name used by the inferred title and legend.");

        byte[] suppressed = RenderAutomaticTitleFixture(source, chart =>
        {
            SeriesReference(chart).Element(c + "strCache")!.Remove();
            chart.Element(c + "autoTitleDeleted")!.SetAttributeValue("val", 1);
        });
        byte[] missing = RenderAutomaticTitleFixture(source, chart =>
        {
            SeriesReference(chart).Element(c + "strCache")!.Remove();
            SeriesReference(chart).Element(c + "f")!.Value = "Sheet1!$Z$99";
        });
        TestAssert.True(!HasTitle(suppressed) && suppressed.AsSpan().SequenceEqual(missing),
            "A suppressed title or missing workbook name must not create a title from a generic series label.");

        byte[] explicitTitle = RenderAutomaticTitleFixture(source, AddTitle);
        byte[] explicitUncachedTitle = RenderAutomaticTitleFixture(source, chart =>
        {
            SeriesReference(chart).Element(c + "strCache")!.Remove();
            AddTitle(chart);
        });
        TestAssert.True(HasTitle(explicitTitle) && explicitTitle.AsSpan().SequenceEqual(explicitUncachedTitle),
            "An explicit title must remain in charge when the series-name cache is absent.");

        XElement SeriesReference(XElement chart) =>
            chart.Descendants(c + "ser").Single().Element(c + "tx")!.Element(c + "strRef")!;

        void AddTitle(XElement chart) => chart.AddFirst(new XElement(c + "title",
            new XElement(c + "tx", new XElement(c + "rich", new XElement(a + "bodyPr"),
                new XElement(a + "lstStyle"), new XElement(a + "p",
                    new XElement(a + "r", new XElement(a + "t", "Reviewed forecast")))))));
    }

    public static void PptxExplicitChartTitleUsesSavedLocalCellWhenCacheIsAbsent()
    {
        const string savedCell = "Sheet1!$C$1";
        const string savedText = "Series 2";
        byte[] source = File.ReadAllBytes(TestFixtures.PublicCasePath(AutomaticTitleFixture));
        byte[] cached = RenderTitle(savedCell, savedText);
        TestAssert.True(HasTitle(cached), "The styled explicit title must paint with its own font.");
        byte[] fromWorkbook = RenderTitle(savedCell);
        TestAssert.True(cached.AsSpan().SequenceEqual(fromWorkbook),
            "The same saved local text must preserve explicit title styling, layout, and complete PDF.");
        TestAssert.True(fromWorkbook.AsSpan().SequenceEqual(RenderTitle(savedCell, withCacheExtension: true)),
            "A value in foreign extension metadata cannot replace the title from the saved worksheet cell.");
        TestAssert.True(cached.AsSpan().SequenceEqual(RenderTitle("'Sheet1'!$C$1", " ")),
            "An unusable cache must allow the quoted local worksheet to supply its saved title.");

        const string authoredText = "Published forecast";
        byte[] authoredCache = RenderTitle(savedCell, authoredText);
        TestAssert.True(HasTitle(authoredCache) && !authoredCache.AsSpan().SequenceEqual(cached) &&
            authoredCache.AsSpan().SequenceEqual(RenderTitle("Sheet1!$Z$99", authoredText)) &&
            authoredCache.AsSpan().SequenceEqual(RenderTitle(savedCell, authoredText, withCacheExtension: true)),
            "A distinct cached title must retain authority independent of the workbook value.");

        foreach (string? formula in new[]
        {
            null, "Sheet1!$A$1", "Sheet1!$Z$99", "[Other.xlsx]Sheet1!$C$1",
            "Sheet1!$C$1:$D$1", "Sheet1!$C$1,Sheet1!$C$1", "NotAReference"
        })
        {
            TestAssert.True(!HasTitle(RenderTitle(formula)),
                $"An unresolved explicit title must not use the unrelated series name: {formula ?? "<missing>"}");
        }

        byte[] RenderTitle(string? formula, string? cache = null, bool withCacheExtension = false) =>
            RenderAutomaticTitleFixture(source, chart => chart.AddFirst(ReferencedTitle(formula, cache, withCacheExtension)));
    }

    public static void PptxAxisTitleUsesSavedLocalCellBeforeLayout()
    {
        XNamespace c = OoxNamespaces.ChartNamespace;
        const string cell = "Sheet1!$C$1";
        byte[] source = File.ReadAllBytes(TestFixtures.PublicCasePath(AutomaticTitleFixture));
        byte[] cached = Render(cell, "Series 2");
        TestAssert.True(HasAxisTitle(cached), "The explicit axis title must have native text operators.");
        byte[] fromWorkbook = Render(cell);
        TestAssert.True(cached.AsSpan().SequenceEqual(fromWorkbook),
            "The saved local title must reserve the same axis space and paint the same page as the cache.");
        TestAssert.True(fromWorkbook.AsSpan().SequenceEqual(Render(cell, withCacheExtension: true)),
            "An axis title must ignore extension values before measuring the title from the saved cell.");
        TestAssert.True(!HasAxisTitle(Render("[Other.xlsx]Sheet1!$C$1")),
            "An unavailable title should retain the existing fallback.");
        TestAssert.True(cached.AsSpan().SequenceEqual(Render("Sheet1!$Z$99", "Series 2")),
            "The cached axis text must keep priority over workbook resolution.");

        byte[] Render(string formula, string? cache = null, bool withCacheExtension = false) =>
            RenderAutomaticTitleFixture(source, chart => chart.Descendants(c + "valAx").Single()
                .Element(c + "numFmt")!.AddBeforeSelf(ReferencedTitle(formula, cache, withCacheExtension)));

        static bool HasAxisTitle(byte[] pdf) => Regex.IsMatch(Encoding.ASCII.GetString(pdf), @"/CAT[0-9]+ [0-9.]+ Tf");
    }

    private static XElement ReferencedTitle(string? formula, string? cache, bool withCacheExtension)
    {
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        return new XElement(c + "title",
            new XElement(c + "tx", new XElement(c + "strRef",
                formula is null ? null : new XElement(c + "f", formula), ChartStringCache(cache, withCacheExtension))),
            new XElement(c + "overlay", new XAttribute("val", 0)),
            new XElement(c + "txPr", new XElement(a + "bodyPr"), new XElement(a + "lstStyle"),
                new XElement(a + "p", new XElement(a + "pPr", new XElement(a + "defRPr",
                    new XAttribute("sz", 1500))))));
    }

    private static XElement? ChartStringCache(string? cache, bool withCacheExtension)
    {
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace foreign = "urn:ooxpdf:test:chart-cache-metadata";
        return cache is null && !withCacheExtension ? null : new XElement(c + "strCache",
            new XElement(c + "ptCount", new XAttribute("val", cache is null ? 0 : 1)),
            cache is null ? null : new XElement(c + "pt", new XAttribute("idx", 0), new XElement(c + "v", cache)),
            withCacheExtension ? new XElement(c + "extLst", new XElement(c + "ext",
                new XAttribute("uri", foreign.NamespaceName),
                new XElement(foreign + "metadata", new XElement(c + "v", "Extension metadata")))) : null);
    }

    private static byte[] RenderAutomaticTitleFixture(byte[] source, Action<XElement>? edit = null)
    {
        using var input = new MemoryStream();
        input.Write(source);
        input.Position = 0;
        if (edit is not null)
        {
            using var package = new ZipArchive(input, ZipArchiveMode.Update, leaveOpen: true);
            const string chartPart = "ppt/charts/chart1.xml";
            ZipArchiveEntry entry = package.GetEntry(chartPart)!;
            XDocument xml;
            using (Stream stream = entry.Open())
                xml = XDocument.Load(stream);
            edit(xml.Root!.Element(OoxNamespaces.ChartNamespace + "chart")!);
            entry.Delete();
            using Stream replacement = package.CreateEntry(chartPart).Open();
            xml.Save(replacement, SaveOptions.DisableFormatting);
        }
        input.Position = 0;
        using var output = new MemoryStream();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions
        {
            InputKind = OoxPdfInputKind.Pptx,
            FontResolver = new TestFaceFontResolver()
        });
        return output.ToArray();
    }

    private static bool HasTitle(byte[] pdf) => Regex.IsMatch(Encoding.ASCII.GetString(pdf), @"/CT[0-9]+ [0-9.]+ Tf");

    public static void PptxInferredTitleDefaultsMatchIndependentOfficeSizes()
    {
        string directory = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "ChartTitles"));
        using JsonDocument golden = JsonDocument.Parse(File.ReadAllText(Path.Combine(directory, "automatic-title-defaults-office.json")));
        double tolerance = golden.RootElement.GetProperty("FontSizeTolerancePoints").GetDouble();
        foreach (JsonElement control in golden.RootElement.GetProperty("Cases").EnumerateArray())
        {
            string input = Path.Combine(directory, control.GetProperty("Input").GetString()!);
            TestAssert.Equal(control.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            OoxPackage package = OoxPackage.Open(input, CancellationToken.None);
            PptxDocument document = new PptxReader().Read(package, CancellationToken.None);
            PptxSceneChart chart = new PptxSceneBuilder().Build(document, package, CancellationToken.None)
                .Slides[0].SlideNodes.Select(node => node.Chart).OfType<PptxSceneChart>().Single();
            TestAssert.True(chart.Title.IsAutoGenerated, "Each independent control must exercise an inferred title.");
            TestAssert.Equal(control.GetProperty("NominalSize").GetDouble(), PptxSceneBuilder.ResolveChartTitleTextStyleOverride(chart).FontSize!.Value);

            using var source = File.OpenRead(input);
            using var output = new MemoryStream();
            OoxPdfConverter.Convert(source, output, new OoxPdfOptions { InputKind = OoxPdfInputKind.Pptx, FontResolver = new TestFaceFontResolver() });
            Match show = Regex.Match(Encoding.ASCII.GetString(output.ToArray()), @"/CT[0-9]+ (?<size>[0-9.]+) Tf");
            TestAssert.True(show.Success, "The inferred title must paint with its own font resource.");
            double actual = double.Parse(show.Groups["size"].Value, CultureInfo.InvariantCulture);
            TestAssert.True(Math.Abs(actual - control.GetProperty("OfficeSize").GetDouble()) <= tolerance,
                "Inferred title size must match its independent Office control: " + Path.GetFileName(input));
        }
    }

    public static void PptxInferredTitleSizeFollowsSourcePrecedence()
    {
        const string modern = """
            <mc:AlternateContent><mc:Choice Requires="c14"><c14:style val="118"/></mc:Choice><mc:Fallback><c:style val="18"/></mc:Fallback></mc:AlternateContent>
            """;
        foreach (var row in new (string Selector, int? ChartSize, int? TitleSize, double Expected)[]
        {
            ("<c:style val=\"1\"/>", null, null, 18),
            ("<c:style val=\"48\"/>", null, null, 18),
            (modern, null, null, 18),
            ("<c14:style val=\"148\"/>", null, null, 18),
            ("", null, null, 10),
            ("<c:style val=\"2\"/>", 900, null, 10.8),
            ("", 1800, null, 21.6),
            ("<c:style val=\"2\"/>", 900, 1400, 14)
        })
        {
            string chartText = TextProperties(row.ChartSize);
            string title = row.TitleSize is null ? "" : "<c:title>" + TextProperties(row.TitleSize) + "</c:title>";
            PptxSceneChart chart = TestAssert.NotNull(PptxTests.BuildSingleChartScene($$"""
                <c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"
                    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
                    xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
                    xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">
                  {{row.Selector}}
                  <c:chart>{{title}}<c:autoTitleDeleted val="0"/><c:plotArea><c:barChart><c:ser>
                    <c:tx><c:v>Series</c:v></c:tx><c:val><c:numLit><c:pt idx="0"><c:v>2</c:v></c:pt></c:numLit></c:val>
                  </c:ser></c:barChart></c:plotArea></c:chart>{{chartText}}
                </c:chartSpace>
                """));
            TestAssert.True(chart.Title.IsAutoGenerated, "Source precedence must retain inferred-title ownership.");
            TestAssert.True(Math.Abs(row.Expected - PptxSceneBuilder.ResolveChartTitleTextStyleOverride(chart).FontSize!.Value) < 1e-9,
                "An inferred title size must use title-local, chart-global, then built-in/default precedence.");
        }
    }

    private static string TextProperties(int? size) => size is null ? "" :
        $"<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz=\"{size}\"/></a:pPr></a:p></c:txPr>";
}
