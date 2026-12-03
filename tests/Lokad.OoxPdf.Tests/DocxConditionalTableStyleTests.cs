using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxConditionalTableStyleTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly string Cases = Path.GetFullPath(Path.Combine(
        AppContext.BaseDirectory, "..", "..", "..", "Cases", "ConditionalTableStyles"));

    public static void DocxConditionalTableStylesMatchIndependentOfficeFills()
    {
        using var references = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
        foreach (var control in references.RootElement.GetProperty("Controls").EnumerateArray())
        {
            string path = Path.Combine(Cases, control.GetProperty("Input").GetString()!);
            TestAssert.Equal(control.GetProperty("InputSha256").GetString(),
                Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path))));
            AssertOfficeFills(Read(path), control);
        }
    }

    public static void DocxConditionalTableStylesRetainCascadeAcrossInheritanceAndSourceOrder()
    {
        using var references = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
        foreach (var control in references.RootElement.GetProperty("Controls").EnumerateArray())
        {
            string path = Path.Combine(Cases, control.GetProperty("Input").GetString()!);
            var transformed = Read(path, (document, styles) =>
            {
                foreach (var style in styles.Root!.Elements(W + "style").ToArray())
                {
                    string id = (string)style.Attribute(W + "styleId")!;
                    var regions = style.Elements(W + "tblStylePr").Reverse().ToArray();
                    foreach (var region in regions) region.Remove();
                    // Word binds table formatting to earlier parents. Keep that
                    // ownership while reversing the conditional region order.
                    style.AddBeforeSelf(new XElement(W + "style", new XAttribute(W + "type", "table"),
                        new XAttribute(W + "styleId", id + "Base"), regions));
                    style.AddFirst(new XElement(W + "basedOn", new XAttribute(W + "val", id + "Base")));
                }
            });
            AssertOfficeFills(transformed, control);
        }
    }

    public static void DocxConditionalTableStylesKeepFalseFlagsAndDirectFormatting()
    {
        var source = Read(Path.Combine(Cases, "explicit.docx"), (document, styles) =>
        {
            var style = styles.Root!.Elements(W + "style").First();
            style.Element(W + "tblPr")!.AddAfterSelf(new XElement(W + "tcPr",
                new XElement(W + "shd", new XAttribute(W + "fill", "123456"))));
            // All explicit false values suppress positional membership, even
            // at a real first-row/first-column intersection.
            var cells = document.Descendants(W + "tc").Take(2).ToArray();
            foreach (var flag in cells[0].Descendants(W + "cnfStyle").Single().Attributes())
                flag.Value = "0";
            cells[1].Element(W + "tcPr")!.Add(new XElement(W + "shd", new XAttribute(W + "fill", "FEDCBA")));
            // The same cascade also merges run properties. Direct formatting
            // remains above the resolved conditional style.
            foreach (var region in style.Elements(W + "tblStylePr"))
                region.AddFirst(new XElement(W + "rPr", new XElement(W + "color",
                    new XAttribute(W + "val", (string)region.Descendants(W + "shd").Single().Attribute(W + "fill")!))));
            cells[1].Descendants(W + "rPr").Single().Add(new XElement(W + "color", new XAttribute(W + "val", "010203")));
        });
        var cells = source.Tables[0].Rows[0].Cells;
        TestAssert.Equal("123456", cells[0].FillHex);
        TestAssert.True(cells[0].ConditionalFormat?.FirstRow == false &&
            cells[0].ConditionalFormat?.FirstColumn == false, "Explicit false source flags remain false.");
        TestAssert.Equal("FEDCBA", cells[1].FillHex);
        TestAssert.Equal("010203", cells[1].Paragraphs[0].Runs[0].ColorHex);
        TestAssert.Equal("0066CC", cells[2].Paragraphs[0].Runs[0].ColorHex);
    }

    public static void DocxConditionalTableStylesKeepTrailingPropertiesUnderLeadingEdges()
    {
        var document = Read(Path.Combine(Cases, "single-cell.docx"), (_, styles) =>
        {
            var regions = styles.Root!.Elements(W + "style").First()
                .Elements(W + "tblStylePr").ToDictionary(e => (string)e.Attribute(W + "type")!);
            regions["lastRow"].AddFirst(new XElement(W + "rPr",
                new XElement(W + "b", new XAttribute(W + "val", "0")), new XElement(W + "i")));
            regions["firstRow"].AddFirst(new XElement(W + "rPr", new XElement(W + "b")));
            regions["lastCol"].Element(W + "tcPr")!.Add(new XElement(W + "vAlign", new XAttribute(W + "val", "bottom")));
            regions["firstCol"].Element(W + "tcPr")!.Add(new XElement(W + "vAlign", new XAttribute(W + "val", "top")));
        });
        var cell = document.Tables[0].Rows[0].Cells[0];
        var run = cell.Paragraphs[0].Runs[0];
        TestAssert.Equal("0066CC", cell.FillHex);
        TestAssert.Equal("top", cell.VerticalAlignmentValue);
        TestAssert.True(run.Bold && run.Italic,
            "Leading formatting overrides conflicting properties while retaining independent trailing properties.");
    }

    public static void DocxConditionalTableStylesApplyVerticalAlignmentAcrossRow()
    {
        string source = TestFixtures.PublicCasePath("docx-omml-table-frame-align-center.docx");
        TestAssert.Equal("0E7BB19F6A84C071CD5FF1F7332496AA1452965393A125E9FB2B8A0D50219AFF",
            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source))));

        var direct = ReadAlignment(conditional: false);
        var conditional = ReadAlignment(conditional: true);
        var cells = conditional.Tables.Single().Rows.Single().Cells;
        TestAssert.Equal("top", cells[0].VerticalAlignmentValue);
        TestAssert.Equal("center", cells[1].VerticalAlignmentValue);

        var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true),
            OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        PdfPage expected = renderer.RenderPagesAsync(direct, null, default).ToBlockingEnumerable().Single();
        PdfPage actual = renderer.RenderPagesAsync(conditional, null, default).ToBlockingEnumerable().Single();
        TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(expected, usePageCoordinates: true,
            honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)).Any(),
            "The centered control paints its formula.");
        TestAssert.Equal(expected.Content, actual.Content);

        var conflicting = ReadAlignment(conditional: true, conflicting: true).Tables.Single().Rows.Single().Cells;
        TestAssert.Equal("center", conflicting[0].VerticalAlignmentValue);
        TestAssert.Equal("bottom", conflicting[1].VerticalAlignmentValue);

        DocxDocument ReadAlignment(bool conditional, bool conflicting = false) => Read(source, (document, styles) =>
        {
            const string styleId = "RowAlignmentProbe";
            XElement table = document.Descendants(W + "tbl").Single();
            XElement tableProperties = table.Element(W + "tblPr")!;
            tableProperties.AddFirst(AlignmentProperty("tblStyle", styleId));
            tableProperties.Add(new XElement(W + "tblLook",
                new XAttribute(W + "firstColumn", "1"), new XAttribute(W + "lastColumn", conflicting ? "1" : "0"),
                new XAttribute(W + "firstRow", "0"), new XAttribute(W + "lastRow", "0"),
                new XAttribute(W + "noHBand", "1"), new XAttribute(W + "noVBand", "1")));
            var cellProperties = table.Descendants(W + "tcPr").ToArray();
            if (!conflicting) cellProperties[0].Add(AlignmentProperty("vAlign", "top"));
            if (conditional) cellProperties[1].Element(W + "vAlign")!.Remove();

            var style = new XElement(W + "style", new XAttribute(W + "type", "table"),
                new XAttribute(W + "styleId", styleId), new XAttribute(W + "customStyle", "1"),
                AlignmentProperty("name", "Row Alignment Probe"),
                new XElement(W + "tcPr", AlignmentProperty("vAlign", "top")));
            if (conditional) style.Add(Region("firstCol", "center"));
            if (conflicting) style.Add(Region("lastCol", "bottom"));
            styles.Root!.Add(style);
        });

        static XElement AlignmentProperty(string name, string value) =>
            new(W + name, new XAttribute(W + "val", value));

        static XElement Region(string name, string alignment) => new(W + "tblStylePr",
            new XAttribute(W + "type", name), new XElement(W + "tcPr", AlignmentProperty("vAlign", alignment)));
    }

    public static void DocxConditionalTableCellMarginsApplyAcrossRowAndRespectDirectOverrides()
    {
        string source = TestFixtures.PublicCasePath("docx-omml-table-frame-align-center.docx");
        TestAssert.Equal("0E7BB19F6A84C071CD5FF1F7332496AA1452965393A125E9FB2B8A0D50219AFF",
            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source))));

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            foreach (bool reset in new[] { false, true })
            {
                var direct = ReadMargins(mode, conditional: false, reset: reset);
                var conditional = ReadMargins(mode, conditional: true, reset: reset);
                var cells = conditional.Tables.Single().Rows.Single().Cells;
                TestAssert.Equal(72d, cells[0].Margins.LeftPoints);
                TestAssert.Equal(reset ? 0d : 72d, cells[1].Margins.LeftPoints);
                TestAssert.Equal(5.4d, cells[1].Margins.RightPoints);

                PdfPage expected = renderer.RenderPagesAsync(direct, null, default).ToBlockingEnumerable().Single();
                PdfPage actual = renderer.RenderPagesAsync(conditional, null, default).ToBlockingEnumerable().Single();
                TestAssert.True(DocxCommentsTests.ReadEmbeddedGlyphTextShows(actual, usePageCoordinates: true,
                    honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)).Any(),
                    "The formula remains visible after applying conditional margins.");
                TestAssert.Equal(expected.Content, actual.Content);
            }
        }

        var overrides = ReadMargins(OoxPdfDocxMarkupMode.Final, conditional: true, reset: false,
            directTableStart: "240", directRowStart: "360").Tables.Single().Rows.Single().Cells;
        TestAssert.Equal(18d, overrides[0].Margins.LeftPoints);
        TestAssert.Equal(18d, overrides[1].Margins.LeftPoints);
        var tableOverride = ReadMargins(OoxPdfDocxMarkupMode.Final, conditional: true, reset: false,
            directTableStart: "240").Tables.Single().Rows.Single().Cells;
        TestAssert.Equal(12d, tableOverride[0].Margins.LeftPoints);
        TestAssert.Equal(12d, tableOverride[1].Margins.LeftPoints);
        var equivalent = ReadMargins(OoxPdfDocxMarkupMode.Final, conditional: true, reset: false,
            lastColumnStart: "72pt").Tables.Single().Rows.Single().Cells;
        TestAssert.Equal(72d, equivalent[1].Margins.LeftPoints);
        var conflicting = ReadMargins(OoxPdfDocxMarkupMode.Final, conditional: true, reset: false,
            lastColumnStart: "480").Tables.Single().Rows.Single().Cells;
        TestAssert.Equal(6d, conflicting[0].Margins.LeftPoints);
        TestAssert.Equal(6d, conflicting[1].Margins.LeftPoints);
        TestAssert.Equal(9d, conflicting[0].Margins.TopPoints);
        TestAssert.Equal(9d, conflicting[1].Margins.TopPoints);

        DocxDocument ReadMargins(OoxPdfDocxMarkupMode mode, bool conditional, bool reset,
            string? directTableStart = null, string? directRowStart = null, string? lastColumnStart = null) =>
            Read(source, (document, styles) =>
            {
                const string styleId = "RowMarginProbe";
                XElement table = document.Descendants(W + "tbl").Single();
                XElement tableProperties = table.Element(W + "tblPr")!;
                XElement tableMargins = tableProperties.Element(W + "tblCellMar")!;
                tableMargins.Element(W + "left")!.Remove();
                if (directTableStart is not null) tableMargins.Add(Margin("start", directTableStart));
                if (lastColumnStart is not null) tableMargins.Element(W + "top")!.Remove();
                tableProperties.AddFirst(AlignmentProperty("tblStyle", styleId));
                tableProperties.Add(new XElement(W + "tblLook",
                    new XAttribute(W + "firstColumn", "1"), new XAttribute(W + "lastColumn", lastColumnStart is null ? "0" : "1"),
                    new XAttribute(W + "firstRow", "0"), new XAttribute(W + "lastRow", "0"),
                    new XAttribute(W + "noHBand", "1"), new XAttribute(W + "noVBand", "1")));

                XElement row = table.Element(W + "tr")!;
                if (!conditional || directRowStart is not null)
                    row.AddFirst(new XElement(W + "tblPrEx",
                        new XElement(W + "tblCellMar", Margin("start", directRowStart ?? "1440"))));
                XElement rightCell = row.Elements(W + "tc").Last().Element(W + "tcPr")!;
                rightCell.Element(W + "vAlign")!.Remove();
                if (reset) rightCell.Add(new XElement(W + "tcMar", Margin("start", "0")));

                var firstCol = new XElement(W + "tcPr", AlignmentProperty("vAlign", "center"));
                if (conditional)
                    firstCol.Add(new XElement(W + "tcMar", Margin("start", "1440"),
                        lastColumnStart is null ? null : Margin("top", "180")));
                var style = new XElement(W + "style", new XAttribute(W + "type", "table"),
                    new XAttribute(W + "styleId", styleId), new XAttribute(W + "customStyle", "1"),
                    new XElement(W + "tblPr", new XElement(W + "tblCellMar", Margin("start", "120"))),
                    Region("firstCol", firstCol));
                if (lastColumnStart is not null)
                    style.Add(Region("lastCol", new XElement(W + "tcPr",
                        new XElement(W + "tcMar", Margin("start", lastColumnStart)))));
                styles.Root!.Add(style);
            }, mode);

        static XElement Margin(string side, string value) =>
            new(W + side, new XAttribute(W + "w", value), new XAttribute(W + "type", "dxa"));

        static XElement AlignmentProperty(string name, string value) =>
            new(W + name, new XAttribute(W + "val", value));

        static XElement Region(string name, XElement properties) =>
            new(W + "tblStylePr", new XAttribute(W + "type", name), properties);
    }

    private static void AssertOfficeFills(DocxDocument document, JsonElement control)
    {
        var expected = control.GetProperty("Fills");
        int count = 0;
        foreach (var cell in document.Tables.SelectMany(table => table.Rows).SelectMany(row => row.Cells))
        {
            TestAssert.Equal(expected.GetProperty(DocxTests.GetCellText(cell)).GetString(), cell.FillHex);
            count++;
        }
        TestAssert.Equal(expected.EnumerateObject().Count(), count);
    }

    private static DocxDocument Read(string path, Action<XDocument, XDocument>? transform = null,
        OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final)
    {
        string? temporary = null;
        try
        {
            if (transform is not null)
            {
                var parts = new Dictionary<string, string>();
                using (var archive = ZipFile.OpenRead(path))
                    foreach (var entry in archive.Entries)
                    {
                        using var reader = new StreamReader(entry.Open());
                        parts[entry.FullName] = reader.ReadToEnd();
                    }
                var document = XDocument.Parse(parts["word/document.xml"]);
                var styles = XDocument.Parse(parts["word/styles.xml"]);
                transform(document, styles);
                parts["word/document.xml"] = document.ToString();
                parts["word/styles.xml"] = styles.ToString();
                path = temporary = TestFixtures.WriteTempPackage(".docx", parts);
            }
            using var stream = File.OpenRead(path);
            var package = OoxPackage.Open(stream, default);
            return new DocxReader().Read(package, null, default, mode);
        }
        finally { if (temporary is not null) File.Delete(temporary); }
    }
}
