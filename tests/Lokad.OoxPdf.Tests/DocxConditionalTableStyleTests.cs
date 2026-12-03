using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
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

    public static void DocxConditionalTableShadingTreatsOmittedFillAsAuto()
    {
        string source = TestFixtures.PublicCasePath("docx-tables.docx");
        TestAssert.Equal("9B0EB89F7B7CCE7B5BF3B89E0F5DE0DE186B4364FECA3F113EDDC800FCC6473A",
            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(source))));
        var fonts = new PortableRenderingTests.PinnedResolver();
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(fonts, mode, geometry);
            var implicitDirect = ReadSource(inStyle: false, null);
            var implicitStyle = ReadSource(inStyle: true, null);
            PdfPage auto = Render(ReadSource(inStyle: false, "auto"));
            PdfPage inherited = Render(ReadSource(inStyle: false, null, hasShading: false));
            TestAssert.Equal(auto.Content, Render(ReadSource(inStyle: true, "auto")).Content);
            foreach (var document in new[] { implicitDirect, implicitStyle })
            {
                var cell = document.Tables.SelectMany(table => table.Rows).SelectMany(row => row.Cells)
                    .Single(item => DocxTests.GetCellText(item) == "Region");
                TestAssert.Equal("clear", cell.ShadingValue);
                TestAssert.True(cell.FillHex is null && cell.ShadingColor is null,
                    "The selected declaration keeps its automatic defaults instead of borrowing the lower-layer colors.");
                TestAssert.Equal(auto.Content, Render(document).Content);
            }

            var label = DocxCommentsTests.ReadEmbeddedGlyphTextShows(auto, usePageCoordinates: true)
                .Single(show => show.Text == "Region");
            TestAssert.True(HasBlackBacking(inherited) && !HasBlackBacking(auto),
                "Only the absent shading element inherits the black backing behind the black Region label.");

            bool HasBlackBacking(PdfPage page) => DocxParagraphShadingTests.ReadRectangles(page.Content)
                .Any(fill => fill.Color == "000000" && fill.X <= label.X && fill.X + fill.Width > label.X &&
                    fill.Y <= label.Y && fill.Y + fill.Height > label.Y);

            PdfPage Render(DocxDocument document) =>
                renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();

            DocxDocument ReadSource(bool inStyle, string? fill, bool hasShading = true) => Read(source, (document, styles) =>
            {
                const string styleId = "AutoShadingProbe";
                var region = document.Descendants(W + "tc")
                    .Single(cell => string.Concat(cell.Descendants(W + "t").Select(text => text.Value)) == "Region");
                var table = region.Ancestors(W + "tbl").First();
                var properties = table.Element(W + "tblPr")!;
                properties.AddFirst(new XElement(W + "tblStyle", new XAttribute(W + "val", styleId)));
                var look = properties.Element(W + "tblLook")!;
                look.SetAttributeValue(W + "val", "00A0");
                look.SetAttributeValue(W + "firstRow", "1");
                look.SetAttributeValue(W + "firstColumn", "1");
                foreach (var color in region.Descendants(W + "color"))
                    color.SetAttributeValue(W + "val", "000000");
                var cellProperties = region.Element(W + "tcPr")!;
                cellProperties.Element(W + "shd")!.Remove();
                if (hasShading && !inStyle) cellProperties.Add(Shading(fill));
                styles.Root!.Add(new XElement(W + "style", new XAttribute(W + "type", "table"),
                    new XAttribute(W + "styleId", styleId), new XAttribute(W + "customStyle", "1"),
                    new XElement(W + "tblStylePr", new XAttribute(W + "type", "firstRow"),
                        new XElement(W + "tcPr", Shading("000000", color: "FF00FF"))),
                    hasShading && inStyle ? new XElement(W + "tblStylePr", new XAttribute(W + "type", "nwCell"),
                        new XElement(W + "tcPr", Shading(fill))) : null));
            }, mode);
        }

        static XElement Shading(string? fill, string? color = null) =>
            new(W + "shd", new XAttribute(W + "val", "clear"),
                fill is null ? null : new XAttribute(W + "fill", fill),
                color is null ? null : new XAttribute(W + "color", color));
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
                if (reset)
                {
                    var omitted = ReadMargins(mode, conditional: true, reset: true, omitResetWidth: true);
                    var margin = omitted.Tables.Single().Rows.Single().Cells[1].Margins;
                    TestAssert.Equal(0d, margin.LeftPoints);
                    TestAssert.Equal<string?>(null, margin.LeftValue);
                    TestAssert.Equal(expected.Content, renderer.RenderPagesAsync(omitted, null, default).ToBlockingEnumerable().Single().Content);
                }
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
            string? directTableStart = null, string? directRowStart = null, string? lastColumnStart = null,
            bool omitResetWidth = false) =>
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
                if (reset)
                {
                    var margin = Margin("start", "0");
                    if (omitResetWidth) margin.Attribute(W + "w")!.Remove();
                    rightCell.Add(new XElement(W + "tcMar", margin));
                }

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

    public static void DocxConditionalTableNoWrapRestoresAutofitPeerPictureAndPageOwnership()
    {
        const string fixture = "docx-omml-table-frame-align-center";
        const string uri = "https://example.test/no-wrap-table-peer";
        const double pictureWidth = 118d;
        XNamespace wp = OoxNamespaces.WordprocessingDrawingNamespace;
        XNamespace a = OoxNamespaces.DrawingNamespace;
        XNamespace r = OoxNamespaces.RelationshipsNamespace;
        XNamespace pic = OoxNamespaces.PictureNamespace;
        TestAssert.Equal("0E7BB19F6A84C071CD5FF1F7332496AA1452965393A125E9FB2B8A0D50219AFF",
            Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(TestFixtures.PublicCasePath(fixture + ".docx")))));
        using var bitmapDonor = ZipFile.OpenRead(TestFixtures.PublicCasePath("Composition/composed-static-cell-report.docx"));
        using var bitmap = new MemoryStream();
        using (var input = bitmapDonor.GetEntry("word/media/static-cell-image.png")!.Open()) input.CopyTo(bitmap);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode, geometry);
            foreach (bool peerOff in new[] { false, true })
            {
                PdfPage[] direct = Render(firstCol: null, directPeer: peerOff ? "0" : "1");
                PdfPage[] style = Render(firstCol: "1", directPeer: peerOff ? "0" : null);
                TestAssert.Equal(direct.Length, style.Length);
                foreach (var (expected, actual) in direct.Zip(style))
                {
                    TestAssert.Equal(expected.Content, actual.Content);
                    TestAssert.True(expected.Annotations.SequenceEqual(actual.Annotations),
                        "The styled and directly formatted cells must produce the same navigation.");
                }
                var link = style.SelectMany(page => page.Annotations).Single(link => link.Uri == uri);
                TestAssert.True(Math.Abs(link.Width - (peerOff ? 79.2d : pictureWidth)) < .01d,
                    "Only explicit off leaves the peer's picture and link reduced to the narrow cell.");
                TestAssert.Equal(1, style.Sum(page => page.Images.Count));
                string math = string.Concat(style.SelectMany(page => DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true,
                    honorActualText: false, fontResourceFilter: name => name.StartsWith("Eq", StringComparison.Ordinal)))
                    .Select(show => show.Text)).Normalize(NormalizationForm.FormKC).Replace(" ", string.Empty, StringComparison.Ordinal);
                TestAssert.Equal("x+2y", math);
                int following = Enumerable.Range(0, style.Length).Single(index =>
                    DocxPageFootnoteNumberingTests.DecodeText(style[index]).Contains("After public math table.", StringComparison.Ordinal));
                TestAssert.Equal(peerOff, following == 0);
            }

            PdfPage[] Render(string? firstCol, string? directPeer) =>
                renderer.RenderPagesAsync(ReadSource(mode, firstCol, directPeer), null, default)
                    .ToBlockingEnumerable().ToArray();
        }

        var fallback = ReadSource(OoxPdfDocxMarkupMode.Final, "1", null, lastCol: "0", leftOff: false).Tables.Single().Rows.Single().Cells;
        TestAssert.True(fallback[0].NoWrap && !fallback[1].NoWrap,
            "Conflicting conditional flags retain their respective cell settings.");
        var inherited = ReadSource(OoxPdfDocxMarkupMode.Final, "0", null, baseFlag: "1").Tables.Single().Rows.Single().Cells;
        TestAssert.True(!inherited[1].NoWrap, "A conditional row flag overrides an inherited table-wide flag.");
        var malformed = ReadSource(OoxPdfDocxMarkupMode.Final, "invalid", null, baseFlag: "1", leftOff: false).Tables.Single().Rows.Single().Cells;
        TestAssert.True(!malformed[0].NoWrap && malformed[1].NoWrap,
            "A malformed conditional flag retains its old per-cell fallback without changing its peer.");

        DocxDocument ReadSource(OoxPdfDocxMarkupMode mode, string? firstCol, string? directPeer,
            string? lastCol = null, string? baseFlag = null, bool leftOff = true) =>
            DocxInlineCompositionTests.ReadMutation(fixture, mode, false, false, (xml, w, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                var properties = table.Element(w + "tblPr")!;
                properties.AddFirst(new XElement(w + "tblStyle", new XAttribute(w + "val", "NoWrapPeer")));
                properties.Element(w + "tblW")!.SetAttributeValue(w + "w", "3600");
                properties.Element(w + "tblLayout")!.SetAttributeValue(w + "type", "autofit");
                properties.Add(new XElement(w + "tblLook", new XAttribute(w + "firstColumn", "1"),
                    new XAttribute(w + "lastColumn", lastCol is null ? "0" : "1"),
                    new XAttribute(w + "firstRow", "0"), new XAttribute(w + "lastRow", "0"),
                    new XAttribute(w + "noHBand", "1"), new XAttribute(w + "noVBand", "1")));
                foreach (var column in table.Element(w + "tblGrid")!.Elements(w + "gridCol"))
                    column.SetAttributeValue(w + "w", "2600");
                var cells = table.Element(w + "tr")!.Elements(w + "tc").ToArray();
                var left = cells[0].Element(w + "tcPr")!;
                var right = cells[1].Element(w + "tcPr")!;
                left.Element(w + "tcW")!.Remove();
                if (leftOff) left.Add(Flag("0"));
                right.Element(w + "tcW")!.SetAttributeValue(w + "w", "2600");
                if (directPeer is not null) right.Add(Flag(directPeer));

                var picture = XElement.Parse($"""
                    <w:p xmlns:w="{w}" xmlns:wp="{wp}" xmlns:a="{a}" xmlns:r="{r}" xmlns:pic="{pic}">
                      {TestFixtures.DocxInlinePngRun}
                    </w:p>
                    """);
                var drawing = picture.Descendants(wp + "inline").Single();
                var extent = drawing.Element(wp + "extent")!;
                extent.SetAttributeValue("cx", "1498600");
                extent.SetAttributeValue("cy", "749300");
                extent.AddAfterSelf(new XElement(wp + "docPr", new XAttribute("id", "42"), new XAttribute("name", "Peer picture"),
                    new XElement(a + "hlinkClick", new XAttribute(r + "id", "rProbeUri"))));
                cells[1].Add(picture);
            }, packageChange: zip =>
            {
                RewriteXml(zip, "word/styles.xml", root =>
                {
                    if (baseFlag is not null)
                        root.Add(new XElement(W + "style", new XAttribute(W + "type", "table"),
                            new XAttribute(W + "styleId", "NoWrapBase"), new XElement(W + "tcPr", Flag(baseFlag))));
                    root.Add(new XElement(W + "style", new XAttribute(W + "type", "table"),
                        new XAttribute(W + "styleId", "NoWrapPeer"), new XAttribute(W + "customStyle", "1"),
                        baseFlag is null ? null : new XElement(W + "basedOn", new XAttribute(W + "val", "NoWrapBase")),
                        firstCol is null ? null : Region("firstCol", firstCol),
                        lastCol is null ? null : Region("lastCol", lastCol)));
                });
                RewriteXml(zip, "[Content_Types].xml", root => root.Add(
                    new XElement(root.Name.Namespace + "Default", new XAttribute("Extension", "png"),
                        new XAttribute("ContentType", "image/png"))));
                RewriteXml(zip, "word/_rels/document.xml.rels", root => root.Add(
                    new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "rIdImage1"),
                        new XAttribute("Type", r.NamespaceName + "/image"), new XAttribute("Target", "media/peer.png")),
                    new XElement(root.Name.Namespace + "Relationship", new XAttribute("Id", "rProbeUri"),
                        new XAttribute("Type", r.NamespaceName + "/hyperlink"), new XAttribute("Target", uri),
                        new XAttribute("TargetMode", "External"))));
                using var output = zip.CreateEntry("word/media/peer.png").Open();
                bitmap.WriteTo(output);
            });

        static XElement Flag(string value) => new(W + "noWrap", new XAttribute(W + "val", value));
        static XElement Region(string name, string value) =>
            new(W + "tblStylePr", new XAttribute(W + "type", name), new XElement(W + "tcPr", Flag(value)));

        static void RewriteXml(ZipArchive zip, string part, Action<XElement> change)
        {
            var entry = zip.GetEntry(part)!;
            XDocument document;
            using (var input = entry.Open()) document = XDocument.Load(input);
            change(document.Root!);
            entry.Delete();
            using var output = zip.CreateEntry(part).Open();
            document.Save(output);
        }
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
