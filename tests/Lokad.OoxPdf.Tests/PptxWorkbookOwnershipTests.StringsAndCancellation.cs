using System.Reflection;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxWorkbookOwnershipTests
{
    public static void PptxWorkbookFreshRangesUseOwnedCancellationAndPreserveMemoHits()
    {
        using var cancellation = new CancellationTokenSource();
        var workbook = Read(Parts(PptxTests.EmbeddedChartWorkbook()), cancellation.Token);
        var cached = workbook.ReadRangeCells("Sheet1!A2");
        cancellation.Cancel();
        TestAssert.True(ReferenceEquals(cached, workbook.ReadRangeCells("Sheet1!A2")),
            "A completed memo hit still returns its existing immutable range without expansion.");
        var failure = TestAssert.Throws<OperationCanceledException>(() => workbook.ReadRangeCells("Sheet1!A1:A100000"));
        TestAssert.Equal(cancellation.Token, failure.CancellationToken);
        workbook.ClearRangeMemo();
        TestAssert.Throws<OperationCanceledException>(() => workbook.ReadRangeCells("Sheet1!A2"));
    }

    public static void PptxWorkbookLiveProjectionsObserveOwnedCancellation()
    {
        foreach (string consumer in new[] { "ReadWorkbookNumberPoints", "ReadWorkbookTextPoints" })
        {
            using var cancellation = new CancellationTokenSource();
            var workbook = Read(Parts(PptxTests.EmbeddedChartWorkbook()), cancellation.Token);
            MethodInfo projection = typeof(PptxRenderer).GetMethod(consumer, BindingFlags.NonPublic | BindingFlags.Static)!;
            cancellation.Cancel();
            var failure = TestAssert.Throws<OperationCanceledException>(() => Invoke());
            TestAssert.Equal(cancellation.Token, failure.CancellationToken);

            void Invoke()
            {
                try { projection.Invoke(null, [workbook, "Sheet1!A1:A100000"]); }
                catch (TargetInvocationException ex) { throw ex.InnerException ?? ex; }
            }
        }
    }

    public static void PptxWorkbookBaseTextExcludesPhoneticsAcrossStorageAndRuns()
    {
        const string encoded = " North_x000D_West_x005F_x000D_ ";
        const string expected = " North\rWest_x000D_ ";
        const string worksheet = "xl/worksheets/sheet1.xml";
        XNamespace s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        foreach (bool inline in new[] { false, true })
        foreach (bool rich in new[] { false, true })
        foreach (bool annotated in new[] { false, true })
        {
            var parts = Parts(PptxTests.EmbeddedChartWorkbook());
            var item = new XElement(s + (inline ? "is" : "si"));
            XElement Text(string value) => new(s + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), value);
            // Joining the last two runs produces a literal escape spelling.
            if (rich) item.Add(new XElement(s + "r", Text(" No")),
                new XElement(s + "r", Text("rth_x000D_West_x00")), new XElement(s + "r", Text("0D_ ")));
            else item.Add(Text(encoded));
            if (annotated) item.Add(Phonetic(s));
            if (inline)
                ChangeXml(parts, worksheet, xml =>
                {
                    var cell = xml.Descendants(s + "c").Single(c => (string?)c.Attribute("r") == "A2");
                    cell.SetAttributeValue("t", "inlineStr"); cell.ReplaceNodes(item);
                });
            else ChangeXml(parts, "xl/sharedStrings.xml", xml => xml.Root!.Elements(s + "si").First().ReplaceWith(item));
            var value = Read(parts).ReadRangeCells("Sheet1!A2").Single();
            TestAssert.Equal(expected, value.Text);
            TestAssert.True(value.HasValue, "Both storage forms preserve the authored string value.");
        }

        var directParts = Parts(PptxTests.EmbeddedChartWorkbook());
        ChangeXml(directParts, worksheet, xml =>
        {
            var cell = xml.Descendants(s + "c").Single(c => (string?)c.Attribute("r") == "A2");
            cell.SetAttributeValue("t", "str");
            cell.ReplaceNodes(new XElement(s + "f", "\"Uncomputed\""), new XElement(s + "v", encoded));
        });
        var saved = Read(directParts).ReadRangeCells("Sheet1!A2:B2");
        TestAssert.True(saved[0].HasValue, "The formula carries saved string text.");
        TestAssert.Equal(expected, saved[0].Text);
        TestAssert.Equal("8.2", saved[1].Text);
    }

    public static void PptxWorkbookEscapedSharedStringPreservesAutomaticChartTitle()
    {
        const string chart = "ppt/charts/chart1.xml";
        const string embedded = "ppt/embeddings/Microsoft_Excel_Sheet1.xlsx";
        const string sharedStrings = "xl/sharedStrings.xml";
        const string worksheet = "xl/worksheets/sheet1.xml";
        XNamespace c = OoxNamespaces.ChartNamespace;
        XNamespace s = OoxNamespaces.SpreadsheetNamespace;
        var source = PptxInheritanceFixture.ReadParts(TestFixtures.PublicCasePath("pptx-ladder-11-chart-bar-clustered-port.pptx"),
            "9659FE5E168A7DF196D879D79C2E126D6624360BD40A9ECD75B898D7BCAEEF55");
        ChangeXml(source, chart, xml => xml.Descendants(c + "ser").Single().Element(c + "tx")!
            .Element(c + "strRef")!.Element(c + "strCache")!.Remove());

        var resolver = new PortableRenderingTests.PinnedResolver();
        PdfPage direct = Render("&#13;");
        PdfPage encoded = Render("_x000D_");
        TestAssert.Equal(direct.Content, encoded.Content);
        var title = PortableRenderingTests.ReadPaintedSourceLabels(encoded, ["Headcount", "Forecast"], fontPrefix: "CT");
        TestAssert.True(title[0][0].Origin.X < title[1][0].Origin.X &&
            title[0][0].Origin.Y == title[1][0].Origin.Y, "The saved title words paint in order on one baseline.");
        PdfContentValidator.ValidatePage(encoded, 0, default);

        XNamespace metadata = "urn:ooxpdf:qualification:inert";
        PdfPage withMetadata = Render("_x000D_", sheet => sheet.Add(new XElement(s + "extLst",
            new XElement(s + "ext", new XAttribute("uri", "{D4687B71-4BB9-4944-8871-76FE096730AB}"),
                new XElement(metadata + "metadata", ReplacementCell())))));
        TestAssert.Equal(encoded.Content, withMetadata.Content);
        PortableRenderingTests.ReadPaintedSourceLabels(withMetadata, ["Headcount", "Forecast"], fontPrefix: "CT");

        PdfPage changed = Render("_x000D_", sheet => sheet.Element(s + "sheetData")!.Elements(s + "row")
            .SelectMany(row => row.Elements(s + "c")).Single(cell => (string?)cell.Attribute("r") == "B1")
            .ReplaceWith(ReplacementCell()));
        PortableRenderingTests.ReadPaintedSourceLabels(changed, ["Owned", "Caption"], fontPrefix: "CT");

        XElement ReplacementCell() => new(s + "c", new XAttribute("r", "B1"),
            new XAttribute("t", "str"), new XElement(s + "v", "Owned Caption"));

        PdfPage Render(string separator, Action<XElement>? editWorksheet = null)
        {
            var parts = new Dictionary<string, byte[]>(source, StringComparer.Ordinal);
            var book = Parts(parts[embedded]);
            string strings = Encoding.UTF8.GetString(book[sharedStrings]);
            TestAssert.Contains("<t>Headcount</t>", strings);
            book[sharedStrings] = TestFixtures.Utf8(strings.Replace("<t>Headcount</t>",
                $"<t>Headcount{separator}Forecast</t>", StringComparison.Ordinal));
            if (editWorksheet is not null)
                ChangeXml(book, worksheet, xml => editWorksheet(xml.Root!));
            using (var workbook = TestFixtures.CreateZipPackage(book)) parts[embedded] = workbook.ToArray();
            using var input = TestFixtures.CreateZipPackage(parts);
            return PptxTests.RenderSingleSlidePage(input, resolver);
        }
    }

    public static void PptxWorkbookPhoneticWhitespacePreservesBaseText()
    {
        var parts = Parts(PptxTests.EmbeddedChartWorkbook());
        ChangeXml(parts, "xl/sharedStrings.xml", xml =>
        {
            XNamespace s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var phonetic = Phonetic(s);
            phonetic.Element(s + "t")!.SetAttributeValue(XNamespace.Xml + "space", "preserve");
            xml.Root!.Elements(s + "si").First().ReplaceNodes(new XElement(s + "t", "North"), phonetic);
        });
        var value = Read(parts).ReadRangeCells("Sheet1!A2").Single();
        TestAssert.Equal("North", value.Text);
        TestAssert.True(value.HasValue, "Phonetic whitespace must not alter the stored base value.");
    }

    public static void PptxWorkbookPhoneticsAndStorageKeepCachedChartPaint()
    {
        string source = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "pptx-ladder-11-chart-bar-clustered-port.pptx"));
        var original = Parts(File.ReadAllBytes(source));
        var baseline = Convert(original);
        foreach (bool inline in new[] { false, true })
        {
            var parts = new Dictionary<string, byte[]>(original);
            const string embedded = "ppt/embeddings/Microsoft_Excel_Sheet1.xlsx";
            var workbook = Parts(parts[embedded]);
            XNamespace s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var strings = XDocument.Parse(System.Text.Encoding.UTF8.GetString(workbook["xl/sharedStrings.xml"]))
                .Root!.Elements(s + "si").Select(item => new XElement(item)).ToArray();
            foreach (var item in strings.Where(item => item.Value.Length != 0)) item.Add(Phonetic(s));
            if (inline)
            {
                foreach (string sheet in workbook.Keys.Where(key => key.StartsWith("xl/worksheets/", StringComparison.Ordinal) &&
                    key.EndsWith(".xml", StringComparison.Ordinal)).ToArray())
                    ChangeXml(workbook, sheet, xml =>
                    {
                        foreach (var cell in xml.Descendants(s + "c").Where(c => (string?)c.Attribute("t") == "s"))
                        {
                            int index = int.Parse(cell.Element(s + "v")!.Value, System.Globalization.CultureInfo.InvariantCulture);
                            cell.SetAttributeValue("t", "inlineStr");
                            cell.ReplaceNodes(new XElement(s + "is", strings[index].Nodes()));
                        }
                    });
            }
            else ChangeXml(workbook, "xl/sharedStrings.xml", xml => xml.Root!.ReplaceNodes(strings));
            using (var bytes = TestFixtures.CreateZipPackage(workbook)) parts[embedded] = bytes.ToArray();
            var current = Convert(parts);
            TestAssert.True(baseline.Bytes.AsSpan().SequenceEqual(current.Bytes),
                "Workbook string representation/provenance must not change active chart-cache paint.");
            TestAssert.True(baseline.Diagnostics.SequenceEqual(current.Diagnostics), "Cached-chart diagnostics remain exact.");
        }
    }

    private static XElement Phonetic(XNamespace s) => new(s + "rPh", new XAttribute("sb", "0"),
        new XAttribute("eb", "1"), new XElement(s + "t", "HINT"));
}
