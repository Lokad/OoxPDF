using System.Globalization;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;
using Lokad.OoxPdf.Pptx;

namespace Lokad.OoxPdf.Tests;

internal static class DocxAutomaticColorTests
{
    private static string Cases => Path.GetFullPath(Path.Combine(AppContext.BaseDirectory,
        "..", "..", "..", "Cases", "AutomaticColor"));

    public static void DocxAutomaticColorMatchesIndependentWordPaletteAndHeldOutThreshold()
    {
        using var oracle = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
        foreach (var control in oracle.RootElement.GetProperty("Controls").EnumerateArray().Take(2))
        foreach (var sample in control.GetProperty("Colors").EnumerateArray())
        {
            string? declared = sample.GetProperty("DeclaredColor").GetString();
            TestAssert.True(RgbColor.TryParse(sample.GetProperty("Fill").GetString(), out var background), "Expected a pinned RGB fill.");
            var actual = DocxTextColor.Read(declared) ?? DocxTextColor.Automatic(background);
            TestAssert.Equal(sample.GetProperty("WordColor").GetString(), Hex(actual));
        }
        TestAssert.True(DocxTextColor.Read(null) is null && DocxTextColor.Read("auto") is null,
            "Absent and explicit automatic foregrounds must retain their ownership until painting.");
        TestAssert.True(DocxTextColor.Read("000000") == default(RgbColor) &&
            DocxTextColor.Read("invalid") == default(RgbColor), "Literal black and malformed-color fallback remain explicit black.");
        TestAssert.Equal(default(RgbColor), DocxTextColor.Automatic(null));
    }

    public static void DocxRunThemeColorUsesTheMappedRunStyleCascade()
    {
        const string themeLink = """
            <Relationship Id="theme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>
            """;
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/_rels/document.xml.rels"] = $"""
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                  <Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                  <Relationship Id="numbering" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
                  {themeLink}
                </Relationships>
                """,
            ["word/theme/theme1.xml"] = """
                <a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="Test">
                  <a:dk1><a:sysClr val="windowText" lastClr="030405"/></a:dk1>
                  <a:accent1><a:srgbClr val="156082"/></a:accent1><a:accent2><a:srgbClr val="FF6600"/></a:accent2>
                </a:clrScheme></a:themeElements></a:theme>
                """,
            ["word/settings.xml"] = WordPart("settings", """<w:clrSchemeMapping w:accent1="accent2" w:t1="accent1"/>"""),
            ["word/styles.xml"] = WordPart("styles", """
                <w:docDefaults><w:rPrDefault><w:rPr><w:color w:val="AAAAAA" w:themeColor="text1"/></w:rPr></w:rPrDefault></w:docDefaults>
                <w:style w:type="character" w:styleId="C"><w:rPr><w:color w:val="FFFFFF" w:themeColor="accent1"/>
                  <w:shd w:val="clear" w:fill="FFFFFF" w:themeFill="accent1"/></w:rPr></w:style>
                <w:style w:type="table" w:styleId="T"><w:rPr><w:color w:val="BBBBBB" w:themeColor="accent1"/>
                  <w:shd w:val="clear" w:fill="FFFFFF" w:themeFill="text1"/></w:rPr></w:style>
                """),
            ["word/numbering.xml"] = WordPart("numbering", """
                <w:abstractNum w:abstractNumId="7"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>
                  <w:rPr><w:color w:val="FFFFFF" w:themeColor="accent1"/></w:rPr></w:lvl></w:abstractNum>
                <w:num w:numId="8"><w:abstractNumId w:val="7"/></w:num>
                """),
            ["word/document.xml"] = WordPart("document", """
                <w:body><w:p>
                  <w:r><w:rPr><w:color w:val="FFFFFF" w:themeColor="accent1"/>
                    <w:shd w:val="clear" w:fill="FFFFFF" w:themeFill="dark1"/></w:rPr><w:t>Direct</w:t></w:r>
                  <w:r><w:rPr><w:rStyle w:val="C"/></w:rPr><w:t>Styled</w:t></w:r>
                  <w:r><w:rPr><w:rStyle w:val="C"/><w:color w:val="ABCDEF"/></w:rPr><w:t>Override</w:t></w:r>
                  <w:r><w:rPr><w:color w:val="123456" w:themeColor="none"/>
                    <w:shd w:val="clear" w:fill="102030" w:themeFill="none"/></w:rPr><w:t>Fallback</w:t></w:r>
                  <w:r><w:rPr><w:color w:val="654321" w:themeColor="accent1" w:themeTint="80"/>
                    <w:shd w:val="clear" w:fill="203040" w:themeFill="accent1" w:themeFillTint="80"/></w:rPr><w:t>Tint</w:t></w:r>
                  <w:r><w:rPr><w:color w:val="432100" w:themeColor="accent1" w:themeShade="80"/>
                    <w:shd w:val="clear" w:fill="304050" w:themeFill="accent1" w:themeFillShade="80"/></w:rPr><w:t>Shade</w:t></w:r>
                  <w:r><w:rPr><w:color w:val="FFFFFF" w:themeColor="dark1"/>
                    <w:shd w:val="nil" w:fill="405060" w:themeFill="dark1"/></w:rPr><w:t>System</w:t></w:r>
                  <w:r><w:t>Default</w:t></w:r>
                </w:p>
                <w:tbl><w:tblPr><w:tblStyle w:val="T"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>
                  <w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
                <w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="8"/></w:numPr></w:pPr><w:r><w:t>Item</w:t></w:r></w:p>
                <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body>
                """)
        };

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var doc = Read(mode);
            TestAssert.Equal("FF6600,FF6600,ABCDEF,123456,654321,432100,030405,156082",
                string.Join(',', doc.Paragraphs[0].Runs.Select(run => run.ColorHex)));
            TestAssert.Equal("030405,FF6600,FF6600,102030,203040,304050,405060,",
                string.Join(',', doc.Paragraphs[0].Runs.Select(run => run.ShadingFillHex)));
            var tableRun = doc.Tables.Single().Rows.Single().Cells.Single().Paragraphs.Single().Runs.Single();
            TestAssert.Equal("FF6600", tableRun.ColorHex);
            TestAssert.Equal("156082", tableRun.ShadingFillHex);
            TestAssert.Equal("FF6600", doc.Paragraphs.Last().ListLabel!.Style.ColorHex);
        }

        parts["word/_rels/document.xml.rels"] = parts["word/_rels/document.xml.rels"].Replace(themeLink, "", StringComparison.Ordinal);
        var fallback = Read(OoxPdfDocxMarkupMode.Final).Paragraphs[0].Runs[0];
        TestAssert.Equal("FFFFFF", fallback.ColorHex);
        TestAssert.Equal("FFFFFF", fallback.ShadingFillHex);

        DocxDocument Read(OoxPdfDocxMarkupMode mode)
        {
            using var stream = TestFixtures.CreateZipPackage(parts);
            using var package = OoxPackage.Open(stream, default);
            return new DocxReader().Read(package, null, default, mode);
        }

        static string WordPart(string name, string content) =>
            $"<w:{name} xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">{content}</w:{name}>";
    }

    public static void DocxTableCellThemeFillSharesLiteralAndStyledPaint()
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string styleId = "CellThemeProbe";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var literal = Read(mode, themed: false);
            var themed = Read(mode, themed: true);
            var rows = themed.Tables.Single().Rows;
            TestAssert.Equal("156082,E97132,2F80ED", string.Join(',', rows[0].Cells.Select(cell => cell.FillHex)));
            TestAssert.Equal("196B24,E8F4FD,E8F4FD", string.Join(',', rows[1].Cells.Select(cell => cell.FillHex)));

            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            PdfPage Paint(DocxDocument document) => renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(Paint(literal).Content, Paint(themed).Content);
        }

        DocxDocument Read(OoxPdfDocxMarkupMode mode, bool themed) =>
            DocxInlineCompositionTests.ReadMutation("docx-tables", mode, false, false, (xml, _, _) =>
            {
                var table = xml.Descendants(w + "tbl").Single();
                var properties = table.Element(w + "tblPr")!;
                properties.AddFirst(new XElement(w + "tblStyle", new XAttribute(w + "val", styleId)));
                properties.Element(w + "tblLook")!.SetAttributeValue(w + "firstRow", "1");
                var cells = table.Elements(w + "tr").SelectMany(row => row.Elements(w + "tc"))
                    .ToDictionary(cell => string.Concat(cell.Descendants(w + "t").Select(text => text.Value)));

                SetFill("Region", "156082", "accent1", "FFFFFF");
                cells["Q1"].Element(w + "tcPr")!.Element(w + "shd")!.Remove();
                SetFill("Q2", "2F80ED", "none");
                SetFill("42", "E8F4FD", "accent1", adjustment: "themeFillTint");
                SetFill("48", "E8F4FD", "accent1", adjustment: "themeFillShade");

                void SetFill(string text, string literal, string role, string? cachedFill = null, string? adjustment = null)
                {
                    var cellProperties = cells[text].Element(w + "tcPr")!;
                    cellProperties.Element(w + "shd")?.Remove();
                    var shading = Shading(literal, role, themed, cachedFill);
                    if (themed && adjustment is not null) shading.SetAttributeValue(w + adjustment, "80");
                    cellProperties.Add(shading);
                }
            }, packageChange: zip =>
            {
                const string part = "word/styles.xml";
                var entry = zip.GetEntry(part)!;
                XDocument styles;
                using (var stream = entry.Open()) styles = XDocument.Load(stream);
                styles.Root!.Add(new XElement(w + "style", new XAttribute(w + "type", "table"),
                    new XAttribute(w + "styleId", styleId), new XElement(w + "name", new XAttribute(w + "val", styleId)),
                    new XElement(w + "tcPr", Shading("196B24", "accent3", themed, "FFFFFF")),
                    new XElement(w + "tblStylePr", new XAttribute(w + "type", "firstRow"),
                        new XElement(w + "tcPr", Shading("E97132", "accent2", themed, "FFFFFF")))));
                entry.Delete();
                using var output = zip.CreateEntry(part).Open();
                styles.Save(output);
            });

        XElement Shading(string literal, string role, bool themed, string? cachedFill) =>
            new(w + "shd", new XAttribute(w + "val", "clear"), new XAttribute(w + "color", "auto"),
                new XAttribute(w + "fill", themed ? cachedFill ?? literal : literal),
                themed ? new XAttribute(w + "themeFill", role) : null);
    }

    public static void DocxTableBordersHonorUnadjustedThemeColorsAcrossOwners()
    {
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        const string styleId = "ThemeBorderProbe";
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode,
                mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                    OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
            PdfPage literalBlack = Paint(Read(mode, themed: false));
            PdfPage themeOverWhite = Paint(Read(mode, themed: true));
            PdfPage literalWhite = Paint(Read(mode, themed: false, gridColor: "FFFFFF"));

            TestAssert.Equal(literalBlack.Content, themeOverWhite.Content);
            TestAssert.True(literalBlack.Content != literalWhite.Content, "The literal-white grid changes the native paint.");
            string text = DocxPageFootnoteNumberingTests.DecodeText(themeOverWhite);
            foreach (string label in new[] { "Region", "North", "South" })
                TestAssert.Contains(label, text);

            DocxDocument composed = Read(mode, themed: true, composed: true);
            var cells = composed.Tables.Single().Rows.Select(row => row.Cells).ToArray();
            AssertColor(cells[0][0], "left", "000000");    // Table style grid.
            AssertColor(cells[0][0], "top", "E97132");     // First-row conditional style.
            AssertColor(cells[0][0], "right", "156082");   // Direct cell override.
            AssertColor(cells[1][0], "bottom", "0F9ED5");  // Table style cell default.
            AssertColor(cells[1][0], "right", "196B24");   // Row table exception.
            AssertColor(cells[2][0], "bottom", "A52A2A");  // Unresolved theme role.
            AssertColor(cells[2][1], "bottom", "008080");  // Explicit theme tint.
            AssertColor(cells[2][2], "bottom", "9400D3");  // Explicit theme shade.
            TestAssert.Equal(Paint(Read(mode, themed: false, composed: true)).Content, Paint(composed).Content);

            PdfPage Paint(DocxDocument document) =>
                renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
        }

        static void AssertColor(DocxTableCell cell, string edge, string expected) =>
            TestAssert.Equal(expected, cell.Borders.Single(border => border.Edge == edge).Color);

        DocxDocument Read(OoxPdfDocxMarkupMode mode, bool themed, bool composed = false, string gridColor = "000000")
        {
            XElement? styleGrid = null;
            return DocxInlineCompositionTests.ReadMutation("docx-tables", mode, false, false, (xml, _, _) =>
            {
                XElement table = xml.Descendants(w + "tbl").Single();
                XElement properties = table.Element(w + "tblPr")!;
                XElement grid = properties.Element(w + "tblBorders")!;
                foreach (XElement edge in grid.Elements()) SetColor(edge, gridColor, "dark1", themed);
                if (!composed) return;

                styleGrid = new XElement(grid);
                grid.Remove();
                properties.AddFirst(new XElement(w + "tblStyle", new XAttribute(w + "val", styleId)));
                properties.Element(w + "tblLook")!.SetAttributeValue(w + "firstRow", "1");
                var rows = table.Elements(w + "tr").ToArray();
                AddCellBorder(rows[0].Element(w + "tc")!, Border("right", "156082", "accent1", themed));
                rows[1].AddFirst(new XElement(w + "tblPrEx",
                    new XElement(w + "tblBorders", Border("insideV", "196B24", "accent3", themed))));
                var finalCells = rows[2].Elements(w + "tc").ToArray();
                AddCellBorder(finalCells[0], Border("bottom", "A52A2A", "none", themed, preserveLiteral: true));
                AddCellBorder(finalCells[1], Border("bottom", "008080", "accent2", themed,
                    preserveLiteral: true, adjustment: "themeTint"));
                AddCellBorder(finalCells[2], Border("bottom", "9400D3", "accent2", themed,
                    preserveLiteral: true, adjustment: "themeShade"));
            }, packageChange: zip =>
            {
                if (!composed) return;
                var entry = zip.GetEntry("word/styles.xml")!;
                XDocument styles;
                using (var stream = entry.Open()) styles = XDocument.Load(stream);
                styles.Root!.Add(new XElement(w + "style", new XAttribute(w + "type", "table"),
                    new XAttribute(w + "styleId", styleId), new XElement(w + "name", new XAttribute(w + "val", styleId)),
                    new XElement(w + "tblPr", styleGrid ?? throw new InvalidOperationException("The donor must supply table borders.")),
                    CellStyle(Border("bottom", "0F9ED5", "accent4", themed)),
                    new XElement(w + "tblStylePr", new XAttribute(w + "type", "firstRow"),
                        CellStyle(Border("top", "E97132", "accent2", themed)))));
                entry.Delete();
                using var output = zip.CreateEntry("word/styles.xml").Open();
                styles.Save(output);
            });
        }

        void AddCellBorder(XElement cell, XElement border) =>
            cell.Element(w + "tcPr")!.Element(w + "tcW")!.AddAfterSelf(new XElement(w + "tcBorders", border));

        XElement CellStyle(XElement border) => new(w + "tcPr", new XElement(w + "tcBorders", border));

        XElement Border(string edge, string literal, string role, bool themed,
            bool preserveLiteral = false, string? adjustment = null)
        {
            var border = new XElement(w + edge, new XAttribute(w + "val", "single"), new XAttribute(w + "sz", "4"));
            SetColor(border, literal, role, themed, preserveLiteral, adjustment);
            return border;
        }

        void SetColor(XElement border, string literal, string role, bool themed,
            bool preserveLiteral = false, string? adjustment = null)
        {
            border.SetAttributeValue(w + "color", themed && !preserveLiteral ? "FFFFFF" : literal);
            if (!themed) return;
            border.SetAttributeValue(w + "themeColor", role);
            if (adjustment is not null) border.SetAttributeValue(w + adjustment, "80");
        }
    }

    public static void DocxAutomaticColorPaintsSupportedShadingOwnershipInBothModes()
    {
        using var oracle = JsonDocument.Parse(File.ReadAllText(Path.Combine(Cases, "office.json")));
        foreach (var control in oracle.RootElement.GetProperty("Controls").EnumerateArray())
        {
            string input = Path.Combine(Cases, control.GetProperty("Input").GetString()!);
            TestAssert.Equal(control.GetProperty("InputSha256").GetString(), Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(input))));
            var samples = control.GetProperty("Colors").EnumerateArray().Where(sample => sample.GetProperty("Supported").GetBoolean()).ToArray();
            foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
            {
                var document = DocxTests.ReadDocx(input, mode);
                var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(mathFont: true), mode,
                    mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup);
                var found = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (var page in renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable())
                foreach (Match block in Regex.Matches(page.Content, @"(?s)BT\s+(.*?)\s+ET"))
                {
                    var fragment = new PdfPage(page.Width, page.Height, block.Value, page.Fonts);
                    string text = string.Concat(DocxCommentsTests.ReadEmbeddedGlyphTextShows(fragment).Select(show => show.Text));
                    foreach (var sample in samples)
                    {
                        string label = sample.GetProperty("Label").GetString()!;
                        if (!text.Contains(label, StringComparison.Ordinal)) continue;
                        TestAssert.True(found.TryAdd(label, ReadInk(block.Value)), "Each source label must be painted exactly once: " + label);
                    }
                }
                foreach (var sample in samples)
                {
                    string label = sample.GetProperty("Label").GetString()!;
                    TestAssert.True(found.TryGetValue(label, out string? actual), "Supported content must remain present: " + label);
                    TestAssert.Equal(sample.GetProperty("WordColor").GetString(), actual);
                }
            }
        }
    }

    internal static string ReadInk(string block)
    {
        var color = Regex.Match(block, @"(?m)^(?<r>[\d.]+)(?: (?<g>[\d.]+) (?<b>[\d.]+))? (?<op>rg|g)\r?$");
        TestAssert.True(color.Success, "Expected explicit ink in each generated text object.");
        byte Read(string component) => (byte)Math.Round(double.Parse(color.Groups[component].Value, CultureInfo.InvariantCulture) * 255d);
        byte red = Read("r");
        return Hex(color.Groups["op"].Value == "g" ? new(red, red, red) : new(red, Read("g"), Read("b")));
    }

    private static string Hex(RgbColor color) => $"{color.Red:X2}{color.Green:X2}{color.Blue:X2}";
}
