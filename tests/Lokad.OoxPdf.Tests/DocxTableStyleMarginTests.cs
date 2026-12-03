using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;

namespace Lokad.OoxPdf.Tests;

internal static class DocxTableStyleMarginTests
{
    private static readonly string Cases = Path.GetFullPath(Path.Combine(
        AppContext.BaseDirectory, "..", "..", "..", "Cases", "TableStyleMargins"));

    public static void DocxCustomTableMarginsMatchIndependentWordContentOrigins()
    {
        using var reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
        foreach (var control in reference.RootElement.GetProperty("Controls").EnumerateArray())
        {
            string input = Path.Combine(Cases, control.GetProperty("Input").GetString()!);
            TestAssert.Equal(control.GetProperty("InputSha256").GetString(),
                Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            foreach (var expected in control.GetProperty("Rows").EnumerateArray())
            {
                bool final = expected.GetProperty("Mode").GetString() == "final-preserve";
                var source = DocxTests.ReadDocx(input, final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup);
                var cell = FindCell(source, final);
                double left = control.GetProperty("LeftMargin").ValueKind == JsonValueKind.Null
                    ? double.NaN : control.GetProperty("LeftMargin").GetDouble();
                double right = control.GetProperty("RightMargin").ValueKind == JsonValueKind.Null
                    ? double.NaN : control.GetProperty("RightMargin").GetDouble();
                TestAssert.True(double.IsNaN(left) ? cell.Cell.Margins.LeftPoints is null : cell.Cell.Margins.LeftPoints == left,
                    "The resolved left padding keeps its source/style owner.");
                TestAssert.True(double.IsNaN(right) ? cell.Cell.Margins.RightPoints is null : cell.Cell.Margins.RightPoints == right,
                    "The resolved right padding keeps its source/style owner.");
                double expectedLeft = control.GetProperty("RightAligned").GetBoolean()
                    ? 77.424d : expected.GetProperty("FirstX").GetDouble();
                TestAssert.True(Math.Abs(cell.X + cell.ContentPaddingLeft - expectedLeft) <= 1d,
                    "Cell content uses the unchanged one-point independent Word origin gate: " + control.GetProperty("Id").GetString());
            }
        }
    }

    public static void DocxCustomTableMarginsKeepIncompleteInheritanceFallbacks()
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        foreach (string parent in new[] { "MissingParent", "edges" })
        {
            var parts = new Dictionary<string, string>();
            using (var archive = ZipFile.OpenRead(Path.Combine(Cases, "named.docx")))
                foreach (var entry in archive.Entries)
                {
                    using var reader = new StreamReader(entry.Open());
                    parts[entry.FullName] = reader.ReadToEnd();
                }
            var styles = XDocument.Parse(parts["word/styles.xml"]);
            styles.Root!.Elements(w + "style").First().Element(w + "name")!
                .AddAfterSelf(new XElement(w + "basedOn", new XAttribute(w + "val", parent)));
            parts["word/styles.xml"] = styles.ToString();
            string input = TestFixtures.WriteTempPackage(".docx", parts);
            try
            {
                var cell = FindCell(DocxTests.ReadDocx(input, OoxPdfDocxMarkupMode.Final), true);
                TestAssert.True(cell.Cell.Margins.LeftPoints is null, "An incomplete/cyclic chain retains the unset-margin fallback.");
                TestAssert.True(Math.Abs(cell.X + cell.ContentPaddingLeft - 72.48d) < 1e-9,
                    "Unknown inheritance keeps the previous bare-table anchor.");
            }
            finally { File.Delete(input); }
        }
    }

    public static void DocxCustomTableMarginsUseZeroForAutoAndPercentLogicalDefaults()
    {
        using var reference = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
        JsonElement control = reference.RootElement.GetProperty("Controls").EnumerateArray()
            .Single(row => row.GetProperty("Id").GetString() == "named-direct-zero-canonical");
        byte[] source = File.ReadAllBytes(Path.Combine(Cases, control.GetProperty("Input").GetString()!));
        TestAssert.Equal(control.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(source)));

        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        foreach (var (type, width) in new[] { ("dxa", "0"), ("auto", "0"), ("pct", "5000") })
        foreach (bool rowException in new[] { false, true })
        {
            using var stream = new MemoryStream();
            stream.Write(source);
            stream.Position = 0;
            using (var archive = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true))
            {
                const string part = "word/document.xml";
                ZipArchiveEntry entry = archive.GetEntry(part)!;
                XDocument document;
                using (var input = entry.Open()) document = XDocument.Load(input);
                XElement margins = document.Descendants(w + "tblCellMar").Single();
                if (rowException)
                {
                    margins.Remove();
                    var row = document.Descendants(w + "tr").Skip(1).First();
                    row.AddFirst(new XElement(w + "tblPrEx", margins));
                }
                foreach (var (physical, logical) in new[] { ("left", "start"), ("right", "end") })
                {
                    XElement edge = margins.Element(w + physical)!;
                    edge.Name = w + logical;
                    edge.SetAttributeValue(w + "type", type);
                    edge.SetAttributeValue(w + "w", width);
                }
                entry.Delete();
                using var output = archive.CreateEntry(part).Open();
                document.Save(output);
            }

            foreach (JsonElement word in control.GetProperty("Rows").EnumerateArray())
            {
                bool final = word.GetProperty("Mode").GetString() == "final-preserve";
                stream.Position = 0;
                using var package = OoxPackage.Open(stream, default);
                var doc = new DocxReader().Read(package, null, default,
                    final ? OoxPdfDocxMarkupMode.Final : OoxPdfDocxMarkupMode.AllMarkup);
                var cell = FindCell(doc, final, rowException ? "edges-10" : "edges-00");
                TestAssert.Equal(0d, cell.Cell.Margins.LeftPoints);
                TestAssert.Equal(0d, cell.Cell.Margins.RightPoints);
                TestAssert.True(Math.Abs(cell.X + cell.ContentPaddingLeft - word.GetProperty("FirstX").GetDouble()) <= 1d,
                    "Both logical defaults preserve the position of the explicitly zero Word control.");
                if (rowException)
                {
                    TestAssert.Equal(5.4d, FindCell(doc, final, "edges-00").Cell.Margins.LeftPoints);
                    TestAssert.Equal(5.4d, FindCell(doc, final, "edges-20").Cell.Margins.LeftPoints);
                }
            }
        }
    }

    private static DocxTableCellLayout FindCell(DocxDocument source, bool final, string text = "edges-00")
    {
        var layout = new DocxLayoutEngine(final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
            : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup,
            // These sources have no revisions or balloons. Like the renderer,
            // retain their full-size page frame in Word-compatible mode.
            wordCompatiblePrintScale: 1d)
            .Create(source, new DocxTests.FamilyWidthTextMeasurer(), default);
        return layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>().Concat(page.StaticTableRows))
            .SelectMany(row => row.Cells).First(cell => cell.Cell.Paragraphs.Any(paragraph =>
                paragraph.Runs.Any(run => run.Text == text)));
    }
}
