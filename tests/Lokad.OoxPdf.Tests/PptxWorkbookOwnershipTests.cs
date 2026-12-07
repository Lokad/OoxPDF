using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static partial class PptxWorkbookOwnershipTests
{
    public static void PptxWorkbookOptionalPartsIgnoreUnrelatedStylesAndStrings()
    {
        foreach (string kind in new[] { "styles", "sharedStrings" })
        {
            var parts = Parts(PptxTests.EmbeddedChartWorkbook());
            RemoveRelationship(parts, kind);
            parts["xl/" + kind + ".xml"] = TestFixtures.Utf8("<unreferenced-broken-xml");
            var workbook = Read(parts);
            var value = workbook.ReadRangeCells("Sheet1!$B$2").Single();
            TestAssert.Equal("8.2", value.Text);
            TestAssert.True(value.ColumnHidden, "Related worksheet visibility must survive orphan metadata.");
            TestAssert.Equal(kind == "styles" ? null : "m/d/yy", value.StyleNumberFormatCode);
            var label = workbook.ReadRangeCells("Sheet1!$A$2").Single();
            TestAssert.Equal(kind == "sharedStrings" ? "0" : "North", label.Text);
        }
    }

    public static void PptxWorkbookOptionalPartsKeepRelatedMetadataAndAlternateTargets()
    {
        foreach (bool alternate in new[] { false, true })
        {
            var parts = Parts(PptxTests.EmbeddedChartWorkbook());
            if (alternate)
            {
                foreach (string kind in new[] { "styles", "sharedStrings" })
                {
                    string name = "xl/" + kind + ".xml", target = "metadata/" + kind + ".xml";
                    parts["xl/" + target] = parts[name];
                    parts[name] = TestFixtures.Utf8("<orphan-at-the-usual-name");
                    LinkAlternate(parts, "xl/_rels/workbook.xml.rels", kind, target);
                    ChangeXml(parts, "[Content_Types].xml", xml =>
                    {
                        XElement entry = xml.Root!.Elements().Single(element => (string?)element.Attribute("PartName") == "/" + name);
                        var related = new XElement(entry);
                        related.SetAttributeValue("PartName", "/xl/" + target);
                        xml.Root.Add(related);
                    });
                }

                parts["xl/linkedWorkbook.xml"] = parts["xl/workbook.xml"];
                parts["xl/_rels/linkedWorkbook.xml.rels"] = parts["xl/_rels/workbook.xml.rels"];
                parts["xl/workbook.xml"] = TestFixtures.Utf8("<broken-content-type-fallback");
                LinkAlternate(parts, "_rels/.rels", "officeDocument", "xl/linkedWorkbook.xml");
            }
            var workbook = Read(parts);
            var value = workbook.ReadRangeCells("Sheet1!$B$2").Single();
            TestAssert.Equal("m/d/yy", value.StyleNumberFormatCode);
            TestAssert.True(value.StyleAppliesNumberFormat == true,
                "Owned custom date formatting must remain intact.");
            TestAssert.True(value.ColumnHidden && workbook.ReadRangeCells("Sheet1!$B$3").Single().RowHidden,
                "Related row/column visibility remains available.");
            TestAssert.Equal("North", workbook.ReadRangeCells("Sheet1!$A$2").Single().Text);
        }

        static void LinkAlternate(Dictionary<string, byte[]> parts, string relationshipsPart, string kind, string target)
        {
            ChangeXml(parts, relationshipsPart, xml =>
            {
                XElement live = Relationship(xml, kind);
                var missing = new XElement(live);
                missing.SetAttributeValue("Id", (string?)live.Attribute("Id") + "Missing");
                missing.SetAttributeValue("Target", target + ".missing");
                live.AddBeforeSelf(missing);
                live.SetAttributeValue("Target", target);
            });
        }
    }

    public static void PptxWorkbookOptionalPartsRetainReferencedFailuresAndCancellation()
    {
        foreach (string kind in new[] { "styles", "sharedStrings" })
        {
            var parts = Parts(PptxTests.EmbeddedChartWorkbook());
            parts["xl/" + kind + ".xml"] = TestFixtures.Utf8("<referenced-broken-xml");
            TestAssert.Throws<InvalidDataException>(() => Read(parts));
        }
        using var cancellation = new CancellationTokenSource();
        cancellation.Cancel();
        TestAssert.Throws<OperationCanceledException>(() => Read(Parts(PptxTests.EmbeddedChartWorkbook()), cancellation.Token));
    }

    public static void PptxWorkbookOptionalPartsKeepCachedChartPaintWhenMetadataIsUnrelated()
    {
        string source = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "pptx-ladder-11-chart-bar-clustered-port.pptx"));
        var original = Parts(File.ReadAllBytes(source));
        var baseline = Convert(original);
        foreach (string kind in new[] { "styles", "sharedStrings" })
            foreach (bool orphan in new[] { false, true })
            {
                var package = new Dictionary<string, byte[]>(original);
                const string embedded = "ppt/embeddings/Microsoft_Excel_Sheet1.xlsx";
                var workbook = Parts(package[embedded]);
                RemoveRelationship(workbook, kind);
                string name = "xl/" + kind + ".xml";
                if (orphan) workbook[name] = TestFixtures.Utf8("<unrelated-broken-xml");
                else workbook.Remove(name);
                using (var bytes = TestFixtures.CreateZipPackage(workbook)) package[embedded] = bytes.ToArray();
                var current = Convert(package);
                TestAssert.True(baseline.Bytes.AsSpan().SequenceEqual(current.Bytes),
                    "An unrelated optional workbook part must not erase or change cached chart paint.");
                TestAssert.True(baseline.Diagnostics.SequenceEqual(current.Diagnostics),
                    "Unrelated metadata must not introduce chart-node recovery diagnostics.");
            }
    }

    public static void PptxWorkbookRepeatedHiddenColumnRunsKeepRangeVisibility()
    {
        foreach (int runs in new[] { 1, 7 })
        {
            var parts = Parts(PptxTests.EmbeddedChartWorkbook());
            SetHiddenColumnRuns(parts, 2, runs);
            ChangeXml(parts, "xl/worksheets/sheet1.xml", xml =>
            {
                XNamespace s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
                XNamespace vendor = "urn:ooxpdf:worksheet-visibility-test";
                xml.Root!.Add(new XElement(s + "extLst",
                    new XElement(s + "ext", new XAttribute("uri", "{0C5385D3-C54E-4AB5-8FE9-419A0F63A264}"),
                        new XElement(vendor + "worksheetProperties",
                            new XElement(s + "row", new XAttribute("r", 2), new XAttribute("hidden", 1)),
                            new XElement(s + "col", new XAttribute("min", 1), new XAttribute("max", 1),
                                new XAttribute("hidden", 1))))));
            });
            var workbook = Read(parts);
            var values = workbook.ReadRangeCells("Sheet1!A2:B2");
            TestAssert.True(!values[0].ColumnHidden && values[1].ColumnHidden,
                "Only worksheet column definitions can hide chart range cells.");
            TestAssert.True(!values[0].RowHidden && !values[1].RowHidden,
                "Row visibility comes from the owned worksheet row.");
            TestAssert.Equal("North", values[0].Text);
            TestAssert.Equal("8.2", values[1].Text);
            var lastColumns = workbook.ReadRangeCells("Sheet1!XFC2:XFD2");
            TestAssert.True(lastColumns[0].ColumnHidden && !lastColumns[1].ColumnHidden,
                "The last declared column is hidden; the next grid column remains visible.");
            TestAssert.True(workbook.ReadRangeCells("Sheet1!B3").Single().RowHidden,
                "Column declarations preserve independent row visibility.");
        }
    }

    public static void PptxWorkbookRepeatedHiddenColumnRunsKeepChartPaint()
    {
        string source = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases",
            "pptx-ladder-11-chart-bar-clustered-port.pptx"));
        var original = Parts(File.ReadAllBytes(source));
        var baseline = Convert(original);
        TestAssert.True(baseline.Bytes.Length > 1_000, "Use a complete rendered chart as the control.");
        foreach (int runs in new[] { 1, 7 })
        {
            var parts = new Dictionary<string, byte[]>(original);
            const string embedded = "ppt/embeddings/Microsoft_Excel_Sheet1.xlsx";
            var workbook = Parts(parts[embedded]);
            SetHiddenColumnRuns(workbook, 4, runs);
            using (var bytes = TestFixtures.CreateZipPackage(workbook)) parts[embedded] = bytes.ToArray();
            var current = Convert(parts);
            TestAssert.True(baseline.Bytes.AsSpan().SequenceEqual(current.Bytes),
                "Hidden columns outside the chart's source range must preserve the complete PDF.");
            TestAssert.True(baseline.Diagnostics.SequenceEqual(current.Diagnostics),
                "Repeated visibility declarations must not fail conversion or introduce recovery diagnostics.");
        }
    }

    private static void SetHiddenColumnRuns(Dictionary<string, byte[]> parts, int firstColumn, int runs) =>
        ChangeXml(parts, "xl/worksheets/sheet1.xml", xml =>
        {
            XNamespace s = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            xml.Root!.Elements(s + "cols").Remove();
            xml.Root.AddFirst(new XElement(s + "cols", Enumerable.Range(0, runs).Select(_ =>
                new XElement(s + "col", new XAttribute("min", firstColumn),
                    new XAttribute("max", 16_383), new XAttribute("hidden", 1)))));
        });

    private static (byte[] Bytes, OoxPdfDiagnostic[] Diagnostics) Convert(Dictionary<string, byte[]> parts)
    {
        using var input = TestFixtures.CreateZipPackage(parts);
        using var output = new MemoryStream();
        var diagnostics = new List<OoxPdfDiagnostic>();
        OoxPdfConverter.Convert(input, output, new OoxPdfOptions
        {
            InputKind = OoxPdfInputKind.Pptx,
            FontResolver = new PortableRenderingTests.PinnedResolver(),
            DiagnosticSink = diagnostics.Add
        });
        return (output.ToArray(), diagnostics.ToArray());
    }

    private static Dictionary<string, byte[]> Parts(byte[] bytes)
    {
        using var input = new MemoryStream(bytes, writable: false);
        using var archive = new ZipArchive(input, ZipArchiveMode.Read);
        return archive.Entries.ToDictionary(entry => entry.FullName, entry =>
        {
            using var stream = entry.Open(); using var result = new MemoryStream(); stream.CopyTo(result); return result.ToArray();
        });
    }

    private static XElement Relationship(XDocument xml, string kind) => xml.Root!.Elements()
        .Single(element => ((string?)element.Attribute("Type"))?.EndsWith("/" + kind, StringComparison.Ordinal) == true);

    private static void RemoveRelationship(Dictionary<string, byte[]> parts, string kind) =>
        ChangeXml(parts, "xl/_rels/workbook.xml.rels", xml => Relationship(xml, kind).Remove());

    private static void ChangeXml(Dictionary<string, byte[]> parts, string name, Action<XDocument> change)
    {
        XDocument xml = XDocument.Parse(Encoding.UTF8.GetString(parts[name]));
        change(xml); parts[name] = TestFixtures.Utf8(xml.ToString());
    }

    private static PptxRenderer.ChartWorkbookData Read(Dictionary<string, byte[]> parts, CancellationToken token = default)
    {
        using var input = TestFixtures.CreateZipPackage(parts);
        using OoxPackage package = OoxPackage.Open(input, default);
        return PptxChartRangeTests.ReadWorkbook(package, token);
    }
}
