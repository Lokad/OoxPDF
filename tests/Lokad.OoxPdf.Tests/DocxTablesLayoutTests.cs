using System.Globalization;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Lokad.OoxPdf;
using Lokad.OoxPdf.Diagnostics;
using Lokad.OoxPdf.Docx;
using Lokad.OoxPdf.Fonts;
using Lokad.OoxPdf.Ooxml;
using Lokad.OoxPdf.Pdf;

namespace Lokad.OoxPdf.Tests;

internal static class DocxTablesLayoutTests
{
    public static void DocxMergedHeadingUsesCorroboratedTracksWhenItsGridIsShort()
    {
        const string savedTrack = """<w:gridCol w:w="4985"/>""";
        const string explicitGrid = savedTrack + """<w:gridCol w:w="4986"/><w:gridCol w:w="0"/>""";
        foreach (var (mode, geometry) in new[]
        {
            (OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout),
            (OoxPdfDocxMarkupMode.AllMarkup, OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup)
        })
        {
            DocxDocument inferred = Read(3, 4985, savedTrack);
            double[] expectedTracks = [249.25d, 249.3d, 0d];
            TestAssert.True(Tracks(inferred).SequenceEqual(expectedTracks), "The two independent tracks have widths and the trailing span adds no saved width.");
            TestAssert.True(Tracks(Read(2, 4985, savedTrack)).SequenceEqual([249.25d]),
                "A heading ending at the last corroborated track keeps its usual sizing.");
            TestAssert.True(Tracks(Read(3, 12000, savedTrack)).SequenceEqual([249.25d]),
                "The fallback keeps a conflicting authored width.");
            const string fixedTotal = """<w:tblW w:type="dxa" w:w="10000"/>""";
            TestAssert.True(Tracks(Read(3, 4985, savedTrack, fixedTotal)).SequenceEqual([249.25d]),
                "An authored table width still owns the grid.");

            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            PdfPage actual = renderer.RenderPagesAsync(inferred, null, default).ToBlockingEnumerable().Single();
            PdfPage explicitPage = renderer.RenderPagesAsync(Read(3, 4985, explicitGrid), null, default).ToBlockingEnumerable().Single();
            TestAssert.Equal(explicitPage.Content, actual.Content);
            DocxInlineCompositionTests.AssertSourceLabelsPaint(actual, mode, ["HEADING", "LEFT", "RIGHT"], "merged heading tracks");

            DocxDocument Read(int span, int headingWidth, string grid, string tableWidth = "")
            {
                using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/document.xml"] = $$"""
                        <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
                          <w:tbl>
                            <w:tblPr>{{tableWidth}}<w:tblBorders>
                              <w:top w:val="single" w:sz="8"/><w:left w:val="single" w:sz="8"/>
                              <w:bottom w:val="single" w:sz="8"/><w:right w:val="single" w:sz="8"/>
                            </w:tblBorders></w:tblPr>
                            <w:tblGrid>{{grid}}</w:tblGrid>
                            <w:tr><w:tc><w:tcPr><w:tcW w:type="dxa" w:w="{{headingWidth}}"/><w:gridSpan w:val="{{span}}"/></w:tcPr>
                              <w:p><w:r><w:t>HEADING</w:t></w:r></w:p>
                            </w:tc></w:tr>
                            <w:tr>
                              <w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4985"/></w:tcPr><w:p><w:r><w:t>LEFT</w:t></w:r></w:p></w:tc>
                              <w:tc><w:tcPr><w:tcW w:type="dxa" w:w="4986"/></w:tcPr><w:p><w:r><w:t>RIGHT</w:t></w:r></w:p></w:tc>
                            </w:tr>
                          </w:tbl>
                          <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="720" w:right="720"/></w:sectPr>
                        </w:body></w:document>
                        """
                });
                return DocxTests.ReadDocx(input, mode);
            }
        }

        static IReadOnlyList<double> Tracks(DocxDocument doc) => doc.BodyElements.OfType<DocxTableElement>().Single().Table.ColumnWidthsPoints;
    }

    public static void DocxContextualTableSpacingFollowsCellEdgesAndRowMarks()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var compact = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 10);
            var zero = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 0);
            TestAssert.Equal(zero[0].Height, compact[0].Height);
            TestAssert.Equal(zero[0].Cells[1].TextLines[0].BaselineY, compact[0].Cells[1].TextLines[0].BaselineY);
            TestAssert.Equal(zero[1].Height, compact[1].Height);
            TestAssert.Equal(zero[1].Cells[0].TextLines[0].BaselineY, compact[1].Cells[0].TextLines[0].BaselineY);

            var distinct = Rows(leftNeighbor: "T", rowEnd: "S", amount: 10);
            TestAssert.Equal(10d, distinct[0].Height - compact[0].Height);
            TestAssert.Equal(10d, distinct[1].Height - compact[1].Height);
            var modernWithFlag = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 10, allowSameStyle: true);
            TestAssert.Equal(compact[0].Height, modernWithFlag[0].Height);
            TestAssert.Equal(compact[1].Height, modernWithFlag[1].Height);
            var legacyMode = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 10, compatibilityMode: 14);
            TestAssert.Equal(10d, legacyMode[0].Height - compact[0].Height);
            TestAssert.Equal(10d, legacyMode[1].Height - compact[1].Height);

            foreach (int compatibility in new[] { 11, 12, 14, 15 })
            foreach (bool flag in new[] { false, true })
            {
                var inner = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 12, allowSameStyle: flag,
                    compatibilityMode: compatibility, followingParagraphStyle: "Normal");
                var lines = inner[1].Cells[1].TextLines;
                TestAssert.Equal(flag && compatibility != 15 ? 36d : 24d, lines[0].BaselineY - lines[1].BaselineY);
            }

            var merged = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 10, horizontalMerge: true);
            TestAssert.Equal(10d, merged[0].Height - compact[0].Height);

            var nonterminal = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 10, followingParagraphStyle: "T");
            var nonterminalZero = Rows(leftNeighbor: "S", rowEnd: "Normal", amount: 0, followingParagraphStyle: "T");
            TestAssert.Equal(10d, nonterminal[1].Height - nonterminalZero[1].Height);

            DocxTableRowLayout[] Rows(string leftNeighbor, string rowEnd, int amount,
                bool allowSameStyle = false, int compatibilityMode = 15, string? followingParagraphStyle = null,
                bool horizontalMerge = false)
            {
                const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                string final = Paragraph("Second row right", rowEnd, after: amount);
                if (followingParagraphStyle is not null) final += Paragraph("Following paragraph", followingParagraphStyle);
                string rows = $"""
                    <w:tr>{Cell(Paragraph("First row left", leftNeighbor, after: amount))}
                          {Cell(Paragraph("First row right", "S", before: amount), horizontalMerge)}</w:tr>
                    <w:tr>{Cell(Paragraph("Second row left", "Normal", before: amount))}{Cell(final)}</w:tr>
                    """;
                var parts = new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = """
                        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                          <Relationship Id="styles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
                          <Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                        </Relationships>
                        """,
                    ["word/document.xml"] = $"""
                        <w:document xmlns:w="{Word}"><w:body><w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>
                        <w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid>{rows}</w:tbl></w:body></w:document>
                        """,
                    ["word/styles.xml"] = $"""
                        <w:styles xmlns:w="{Word}">
                          <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
                          <w:style w:type="paragraph" w:styleId="S"><w:name w:val="S"/></w:style>
                          <w:style w:type="paragraph" w:styleId="T"><w:name w:val="T"/></w:style>
                        </w:styles>
                        """,
                    ["word/settings.xml"] = $"""
                        <w:settings xmlns:w="{Word}"><w:compat>{(allowSameStyle ? "<w:allowSpaceOfSameStyleInTable/>" : "")}
                          <w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="{compatibilityMode}"/>
                        </w:compat></w:settings>
                        """,
                };
                string input = TestFixtures.WriteTempPackage(".docx", parts);
                try
                {
                    var document = DocxTests.ReadDocx(input, mode);
                    return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                        .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Single().Items
                        .OfType<DocxTableRowLayout>().ToArray();
                }
                finally { File.Delete(input); }
            }
        }

        static string Paragraph(string text, string style, int before = 0, int after = 0) => $"""
            <w:p><w:pPr><w:pStyle w:val="{style}"/><w:contextualSpacing/><w:spacing w:before="{before * 20}" w:after="{after * 20}" w:lineRule="exact" w:line="480"/>
            </w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>
            """;
        static string Cell(string content, bool merge = false) =>
            $"<w:tc>{(merge ? "<w:tcPr><w:hMerge/></w:tcPr>" : "")}{content}</w:tc>";
    }

    public static void DocxBodyTableContextualSpacingRequiresTheSamePhysicalFrame()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        foreach (bool tableFirst in new[] { false, true })
        {
            var compact = Layout(50, true, false);
            var zero = Layout(50, false, false, gap: 0);
            var spaced = Layout(50, false, false);
            TestAssert.Equal(1, compact.Pages.Count);
            TestAssert.Equal(2, spaced.Pages.Count);
            TestAssert.Equal(Geometry(zero), Geometry(compact));

            var overflow = Layout(42, true, false);
            TestAssert.Equal(Geometry(Layout(42, false, false)), Geometry(overflow));
            TestAssert.Equal(2, overflow.Pages.Count);
            var explicitBreak = Layout(200, true, true);
            TestAssert.Equal(Geometry(Layout(200, false, true)), Geometry(explicitBreak));
            TestAssert.Equal(2, explicitBreak.Pages.Count);
            TestAssert.Equal(Geometry(Layout(50, false, false, compatibility: 14)),
                Geometry(Layout(50, true, false, compatibility: 14)));

            DocxLayout Layout(int capacity, bool contextual, bool explicitPageBreak, int gap = 10, int compatibility = 15)
            {
                const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                string prose = Paragraph("Body label", contextual, tableFirst && explicitPageBreak,
                    tableFirst ? gap : 0, tableFirst ? 0 : gap);
                string cell = Paragraph("Table label", false, !tableFirst && explicitPageBreak, 0, 0);
                string table = $"""
                    <w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>
                    <w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>
                    """;
                var parts = new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = """
                        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                          <Relationship Id="settings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                        </Relationships>
                        """,
                    ["word/settings.xml"] = $"""
                        <w:settings xmlns:w="{Word}"><w:compat><w:compatSetting w:name="compatibilityMode"
                            w:uri="http://schemas.microsoft.com/office/word" w:val="{compatibility}"/></w:compat></w:settings>
                        """,
                    ["word/document.xml"] = $"""
                        <w:document xmlns:w="{Word}"><w:body>{(tableFirst ? table + prose : prose + table)}
                        <w:sectPr><w:pgSz w:w="12240" w:h="{(144 + capacity) * 20}"/><w:pgMar
                          w:top="1440" w:bottom="1440" w:left="1440" w:right="1440"/></w:sectPr></w:body></w:document>
                        """,
                };
                string input = TestFixtures.WriteTempPackage(".docx", parts);
                try
                {
                    var document = DocxTests.ReadDocx(input, mode);
                    return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                        .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default);
                }
                finally { File.Delete(input); }
            }
        }

        static string Paragraph(string label, bool contextual, bool pageBreak, int before, int after) => $"""
            <w:p><w:pPr>{(pageBreak ? "<w:pageBreakBefore/>" : "")}{(contextual ? "<w:contextualSpacing/>" : "")}
            <w:spacing w:before="{before * 20}" w:after="{after * 20}" w:lineRule="exact" w:line="480"/>
            </w:pPr><w:r><w:rPr><w:sz w:val="20"/></w:rPr><w:t>{label}</w:t></w:r></w:p>
            """;

        static (int TablePage, double TableY, int ParagraphPage, double ParagraphY, double? AppliedBefore) Geometry(DocxLayout layout)
        {
            var placed = layout.Pages.SelectMany((page, index) => page.Items.Select(item => (index, item))).ToArray();
            var table = placed.Single(p => p.item is DocxTableRowLayout);
            var body = placed.Single(p => p.item is DocxTextLineLayout { Text: var text } &&
                text.StartsWith("Body label", StringComparison.Ordinal));
            var line = (DocxTextLineLayout)body.item;
            return (table.index, ((DocxTableRowLayout)table.item).Y, body.index, line.BaselineY, line.AppliedBeforeSpacing);
        }
    }

    public static void DocxPercentageTableGridAtContainerWidthIncludesOuterCellInsets()
    {
        DocxTable seed = DocxTests.CreateSingleCellTable("Width control", rowHeight: 20d);
        DocxTableRow sourceRow = seed.Rows.Single();
        DocxTableCell sourceCell = sourceRow.Cells.Single();
        DocxTableCell cell = sourceCell with { Margins = sourceCell.Margins with { LeftPoints = 5.4d, RightPoints = 5.4d } };
        foreach ((double authoredWidth, double expectedWidth) in new[] { (179.95d, 190.8d), (180d, 190.8d), (180.05d, 180d) })
        {
            DocxTable table = seed with
            {
                LayoutValue = "fixed",
                ColumnWidthsPoints = [authoredWidth],
                PreferredWidthType = "pct",
                PreferredWidthValue = "5000",
                Rows = [sourceRow with { Cells = [cell] }]
            };
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default);
            var row = layout.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
            TestAssert.True(Math.Abs(row.Table.ResolvedColumnWidths.Single() - expectedWidth) < 0.001d,
                $"The {authoredWidth}pt grid must resolve to {expectedWidth}pt.");
        }
    }

    public static void DocxTableLayoutStageLineFitIgnoresRoundoffAndKeepsActualOverflow()
    {
        foreach (string text in new[] { "Alpha Beta", "Alphabeta", "Alpha-Beta" })
        foreach (double excess in new[] { 0.000000000001d, 0.001d })
        {
            var paragraph = DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d);
            var table = new DocxTable("fixed", [text.Length * 5d + 0.96d - excess], [new DocxTableRow([
                new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], null)]);
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            var row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default).Pages[0].Items.OfType<DocxTableRowLayout>().Single();
            TestAssert.Equal(excess < 0.0000001d ? 1 : 2, row.Cells[0].TextLines.Count);
        }
    }

    public static void DocxTableLayoutStageNaturalAutoWidthMatchesIndependentWordInputVariants()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial)) TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        string original = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "Cases", "AdjacentTables", "adjacent.docx"));
        Dictionary<string, byte[]> parts;
        using (var archive = ZipFile.OpenRead(original))
        {
            parts = archive.Entries.ToDictionary(entry => entry.FullName, entry => {
                using var input = entry.Open();
                using var output = new MemoryStream();
                input.CopyTo(output);
                return output.ToArray();
            });
        }
        XNamespace w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        var font = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(arial)),
            "join-A00 join-A01 join-A10 join-A11 join-B00 join-B01 join-B10 join-B11".EnumerateRunes().Select(rune => rune.Value), default);
        foreach (int gridWidth in new[] { 1920, 3840 })
        foreach (bool explicitAuto in new[] { false, true })
        {
            var xml = XDocument.Parse(Encoding.UTF8.GetString(parts["word/document.xml"]));
            foreach (var table in xml.Descendants(w + "tbl"))
            {
                var properties = table.Element(w + "tblPr")!;
                properties.Elements(w + "tblW").Remove();
                properties.Elements(w + "tblLayout").Remove();
                properties.Add(new XElement(w + "tblLayout", new XAttribute(w + "type", "autofit")));
                if (explicitAuto) properties.Add(new XElement(w + "tblW", new XAttribute(w + "type", "auto"), new XAttribute(w + "w", 0)));
                foreach (var column in table.Element(w + "tblGrid")!.Elements()) column.SetAttributeValue(w + "w", gridWidth);
                table.Descendants(w + "tcW").Remove();
            }
            var copy = new Dictionary<string, byte[]>(parts) { ["word/document.xml"] = Encoding.UTF8.GetBytes(xml.ToString(SaveOptions.DisableFormatting)) };
            string path = TestFixtures.WriteTempPackage(".docx", copy);
            foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
            {
                var document = DocxTests.ReadDocx(path, mode);
                var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                var rows = new DocxLayoutEngine(geometry).Create(document, font, default).Pages.SelectMany(page => page.Items).OfType<DocxTableRowLayout>().ToArray();
                TestAssert.Equal(4, rows.Length);
                // Word 16 PDF controls narrow-auto/wide-auto/explicit-auto:
                // adjacent text origins advance 36.72pt on either grid and mode.
                // C96813D6... (Final narrow-auto) pins the independent reference.
                foreach (var row in rows)
                {
                    TestAssert.True(Math.Abs(row.Cells[1].X - row.Cells[0].X - 36.72d) <= 0.1d,
                        "Missing/auto preferred width must follow Word's natural content width, independently of the grid.");
                    TestAssert.True(row.Cells.All(cell => cell.TextLines.Count == 1), "The content must remain on one line.");
                }
            }
        }
    }

    public static void DocxTableLayoutStageNaturalAutoWidthUsesLayoutInsetsAndIgnoresGrid()
    {
        foreach (double hint in new[] { 100d, 200d })
        foreach (bool authoredMargins in new[] { false, true })
        {
            var margins = authoredMargins
                ? DocxTableCellMargins.Empty with { LeftPoints = 2d, RightPoints = 3d }
                : DocxTableCellMargins.Empty;
            var table = new DocxTable(null, [hint, hint], [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AA", 10d, 12d)], null, null, null, null, [], margins),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AAAAAAAA", 10d, 12d)], null, null, null, null, [], margins)
            ], null)]);
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            var row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default).Pages[0].Items.OfType<DocxTableRowLayout>().Single();
            double inset = authoredMargins ? 5d : 0.96d;
            TestAssert.True(Math.Abs(row.Cells[0].Width - (10d + inset)) < 0.000001d, "Each natural column funds its own layout insets.");
            TestAssert.True(Math.Abs(row.Cells[1].Width - (40d + inset)) < 0.000001d, "Doubling the grid cannot change unconstrained content width.");
            TestAssert.True(row.Cells.All(cell => cell.TextLines.Count == 1), "Intrinsic sizing cannot introduce a wrap by omitting implicit padding.");
        }
    }

    public static void DocxTableLayoutStageNaturalAutoWidthIgnoresEmptyParagraphMarks()
    {
        var paragraph = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 12d);
        var table = new DocxTable(null, [80d], [new DocxTableRow([
            new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty)
        ], null)]);
        var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        var row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default).Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.Equal(80d, row.Cells[0].Width);
        TestAssert.Equal(1, row.Cells[0].TextLines.Count);
    }

    public static void DocxTablePageContentTracksRowsAfterMovingToAFreshFrame()
    {
        foreach ((double rowHeight, int pages) in new[] { (48d, 2), (50d, 3) })
        {
            DocxParagraph filler = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 20d);
            DocxParagraph cellText = DocxTests.CreateDocxLayoutParagraph("Cell", 10d, 12d);
            DocxParagraph following = DocxTests.CreateDocxLayoutParagraph("After", 10d, 12d);
            var cell = new DocxTableCell([cellText], null, null, null, null, [], DocxTableCellMargins.Empty);
            var row = new DocxTableRow([cell], rowHeight) { HeightRuleValue = "exact", CantSplit = true };
            var table = new DocxTable(null, [100d], [row]) { PreferredWidthPoints = 100d };
            DocxDocument document = DocxTests.CreateLayoutTestDocument(
                [new DocxParagraphElement(filler), new DocxTableElement(table), new DocxParagraphElement(following)])
                with { PageHeightPoints = 80d };
            DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
            TestAssert.Equal(pages, layout.Pages.Count);
            TestAssert.True(layout.Pages[1].Items.OfType<DocxTableRowLayout>().Any(), "The row must move from the occupied first frame.");
            TestAssert.True(layout.Pages[^1].Items.OfType<DocxTextLineLayout>().Any(line => line.Text == "After"),
                "Following prose must respect the fresh frame's occupied row rather than the previous page's item count.");
        }
    }

    public static void DocxTableLayoutStageKeepsParagraphWithFollowingTableFirstRow()
    {
        DocxParagraph filler = DocxTests.CreateDocxLayoutParagraph("Filler", 10d, 60d);
        DocxParagraph heading = DocxTests.CreateDocxLayoutParagraph(
            "Heading",
            10d,
            20d,
            DocxParagraphKeepRules.Empty with { KeepNext = true });
        var table = new DocxTable(
            null,
            [60d],
            [new DocxTableRow([new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Cell")], null, null, null, null, [], DocxTableCellMargins.Empty)], 20d)]);
        var document = new DocxDocument(
            100d,
            100d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(filler), new DocxParagraphElement(heading), new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);

        TestAssert.Equal(2, layout.Pages.Count);
        TestAssert.Equal("Filler", layout.Pages[0].Items.OfType<DocxTextLineLayout>().Single().Text);
        TestAssert.Equal("Heading", layout.Pages[1].Items.OfType<DocxTextLineLayout>().Single().Text);
        TestAssert.Equal(1, layout.Pages[1].Items.OfType<DocxTableRowLayout>().Count());
    }

    public static void DocxTableLayoutStageEstimatesKeptTableFirstRowWithResolvedPreferredWidth()
    {
        DocxParagraph filler = DocxTests.CreateDocxLayoutParagraph("Filler", 10d, 40d);
        DocxParagraph heading = DocxTests.CreateDocxLayoutParagraph(
            "Heading",
            10d,
            10d,
            DocxParagraphKeepRules.Empty with { KeepNext = true });
        var table = new DocxTable(
            null,
            [100d],
            [new DocxTableRow([new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("aaaa aaaa aaaa aaaa")], null, null, null, null, [], DocxTableCellMargins.Empty)], null)]) with {PreferredWidthPoints = 25d };
        var document = new DocxDocument(
            100d,
            100d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxParagraphElement(filler), new DocxParagraphElement(heading), new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTableRowLayout keptRow = layout.Pages[1].Items.OfType<DocxTableRowLayout>().Single();

        TestAssert.Equal(2, layout.Pages.Count);
        TestAssert.Equal("Filler", layout.Pages[0].Items.OfType<DocxTextLineLayout>().Single().Text);
        TestAssert.Equal("Heading", layout.Pages[1].Items.OfType<DocxTextLineLayout>().Single().Text);
        TestAssert.Equal(25d, keptRow.Table.ResolvedTableWidth);
        TestAssert.True(keptRow.Height > 30d, "The first-row estimate must use the resolved preferred table width so wrapped cell text contributes to keep-with-next pagination.");
    }

    public static void DocxTableLayoutStageAppliesVerticalMergeGeometry()
    {
        var restart = new DocxTableCell(
            [DocxTests.CreateDocxLayoutParagraph("Merged")],
            null,
            null,
            null,
            null,
            [new DocxTableCellBorder("bottom", "single", "000000", "8")],
            DocxTableCellMargins.Empty) with {HasVerticalMerge = true,VerticalMergeValue = "restart" };
        var continuation = new DocxTableCell(
            [DocxTests.CreateDocxLayoutParagraph("Continuation")],
            null,
            null,
            null,
            null,
            [new DocxTableCellBorder("top", "single", "000000", "8")],
            DocxTableCellMargins.Empty) with {HasVerticalMerge = true };
        var table = new DocxTable(
            null,
            [60d],
            [
                new DocxTableRow([restart], 20d),
                new DocxTableRow([continuation], 30d)
            ]);
        var document = new DocxDocument(
            100d,
            100d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxTableElement(table)]);

        DocxTableRowLayout[] rows = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .ToArray();

        TestAssert.Equal(2, rows.Length);
        TestAssert.True(Math.Abs(rows[0].Cells[0].Y - 38.08d) < 0.001d, $"Expected merged restart y near 38.08pt, got {rows[0].Cells[0].Y.ToString("0.###", CultureInfo.InvariantCulture)}.");
        TestAssert.True(Math.Abs(rows[0].Cells[0].Height - 51.92d) < 0.001d, $"Expected merged restart height near 51.92pt, got {rows[0].Cells[0].Height.ToString("0.###", CultureInfo.InvariantCulture)}.");
        TestAssert.Equal(DocxTableCellVisualOwnership.OwnCell, rows[0].Cells[0].VisualOwnership);
        TestAssert.True(ReferenceEquals(restart, rows[0].Cells[0].VisualCell), "Restart cells should keep themselves as visual cells.");
        TestAssert.True(rows[1].Cells[0].IsVerticalMergeContinuation, "Continuation cell should be layout-visible but skipped by rendering.");
        TestAssert.Equal(DocxTableCellVisualOwnership.VerticalMergeOwner, rows[1].Cells[0].VisualOwnership);
        TestAssert.Equal(0, rows[1].Cells[0].VerticalMergeOwner?.RowIndex ?? -1);
        TestAssert.Equal(0, rows[1].Cells[0].VerticalMergeOwner?.GridColumnIndex ?? -1);
        TestAssert.True(ReferenceEquals(restart, rows[1].Cells[0].VisualCell), "Continuation cells should expose the restart cell as their visual source.");
        TestAssert.True(Math.Abs(rows[1].Cells[0].Y - 38.08d) < 0.001d, $"Expected merge continuation y near 38.08pt, got {rows[1].Cells[0].Y.ToString("0.###", CultureInfo.InvariantCulture)}.");
        TestAssert.True(Math.Abs(rows[1].Cells[0].Height - 30.96d) < 0.001d, $"Expected merge continuation height near 30.96pt, got {rows[1].Cells[0].Height.ToString("0.###", CultureInfo.InvariantCulture)}.");
    }

    public static void DocxTableLayoutStageCarriesVerticalMergeOwnerAcrossPages()
    {
        var filler = new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Filler")], null, null, null, null, [], DocxTableCellMargins.Empty);
        var restart = new DocxTableCell(
            [DocxTests.CreateDocxLayoutParagraph("Merged", 10d, 10d)],
            "D9EAD3",
            "clear",
            "auto",
            null,
            [new DocxTableCellBorder("left", "single", "000000", "8")],
            DocxTableCellMargins.Empty) with {HasVerticalMerge = true,VerticalMergeValue = "restart" };
        var continuation = new DocxTableCell(
            [DocxTests.CreateDocxLayoutParagraph("Continuation")],
            null,
            null,
            null,
            null,
            [],
            DocxTableCellMargins.Empty) with {HasVerticalMerge = true };
        var table = new DocxTable(
            null,
            [60d],
            [
                new DocxTableRow([filler], 60d),
                new DocxTableRow([restart], 20d),
                new DocxTableRow([continuation], 30d)
            ]);
        var document = new DocxDocument(
            100d,
            100d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTableRowLayout restartRow = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single(row => row.RowIndex == 1);
        DocxTableRowLayout continuationRow = layout.Pages[1].Items.OfType<DocxTableRowLayout>().Single(row => row.RowIndex == 2);
        DocxTableCellLayout continuationCell = continuationRow.Cells.Single();

        TestAssert.Equal(2, layout.Pages.Count);
        TestAssert.True(restartRow.Cells[0].Height > restartRow.Height, "The restart row should own the full merged span, even when it crosses the page boundary.");
        TestAssert.Equal(DocxTableCellVisualOwnership.OwnCell, restartRow.Cells[0].VisualOwnership);
        TestAssert.True(continuationCell.IsVerticalMergeContinuation, "The second-page row should remain marked as a merge continuation.");
        TestAssert.Equal(DocxTableCellVisualOwnership.VerticalMergeOwner, continuationCell.VisualOwnership);
        TestAssert.Equal(1, continuationCell.VerticalMergeOwner?.RowIndex ?? -1);
        TestAssert.Equal(0, continuationCell.VerticalMergeOwner?.GridColumnIndex ?? -1);
        TestAssert.True(ReferenceEquals(restart, continuationCell.VisualCell), "Continuation fragments should resolve their visual cell through layout ownership.");
        TestAssert.Equal("D9EAD3", continuationCell.VisualCell.FillHex ?? string.Empty);
        TestAssert.Equal(60d, continuationCell.Y);
        TestAssert.Equal(30d, continuationCell.Height);

        DocxLayoutSnapshot snapshot = DocxLayoutSnapshot.FromLayout(layout);
        DocxTableSnapshot tableSnapshot = snapshot.Tables.Single();
        TestAssert.True(tableSnapshot.HasVerticalMerge, "Table-level snapshots should expose vertical-merge presence.");
        TestAssert.Equal(2, tableSnapshot.AuthoredVerticalMergeCellCount);
        TestAssert.Equal(1, tableSnapshot.AuthoredVerticalMergeRestartCellCount);
        TestAssert.Equal(1, tableSnapshot.AuthoredVerticalMergeContinuationCellCount);
        TestAssert.Equal(1, tableSnapshot.LaidOutVerticalMergeContinuationCellCount);
        TestAssert.Equal(0, tableSnapshot.MissingVerticalMergeOwnerCellCount);

        DocxTableCellSnapshot continuationSnapshot = snapshot.Pages[1].TableRows.Single(row => row.RowIndex == 2).Cells.Single();
        TestAssert.Equal("VerticalMergeOwner", continuationSnapshot.VisualOwnership);
        TestAssert.Equal(1, continuationSnapshot.VerticalMergeOwnerRowIndex ?? -1);
        TestAssert.Equal(0, continuationSnapshot.VerticalMergeOwnerGridColumnIndex ?? -1);
        TestAssert.Equal(6, continuationSnapshot.TextLength);
        TestAssert.Equal(6, continuationSnapshot.VisualTextLength);
        TestAssert.Equal(1, continuationSnapshot.VisualParagraphCount);
        TestAssert.True(continuationCell.TextLines.Count != 0, "A page-crossing merge continuation should carry owner text lines for page-local clipped PDF emission.");
    }

    public static void DocxTableLayoutStageCarriesVerticalMergeOwnerAfterRepeatedHeader()
    {
        var header = new DocxTableRow(
            [new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Header", 10d, 10d)], null, null, null, null, [], DocxTableCellMargins.Empty)],
            10d) with {IsHeader = true };
        var filler = new DocxTableRow(
            [new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Filler", 10d, 10d)], null, null, null, null, [], DocxTableCellMargins.Empty)],
            50d);
        var restart = new DocxTableCell(
            [DocxTests.CreateDocxLayoutParagraph("Merged", 10d, 10d)],
            "D9EAD3",
            "clear",
            "auto",
            null,
            [new DocxTableCellBorder("left", "single", "000000", "8")],
            DocxTableCellMargins.Empty) with {HasVerticalMerge = true,VerticalMergeValue = "restart" };
        var continuation = new DocxTableCell(
            [DocxTests.CreateDocxLayoutParagraph("Continuation")],
            null,
            null,
            null,
            null,
            [],
            DocxTableCellMargins.Empty) with {HasVerticalMerge = true };
        var table = new DocxTable(
            null,
            [60d],
            [
                header,
                filler,
                new DocxTableRow([restart], 20d),
                new DocxTableRow([continuation], 30d)
            ]);
        var document = new DocxDocument(
            100d,
            100d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTableRowLayout[] secondPageRows = layout.Pages[1].Items.OfType<DocxTableRowLayout>().ToArray();
        DocxTableCellLayout continuationCell = secondPageRows.Single(row => row.RowIndex == 3).Cells.Single();

        TestAssert.Equal(2, layout.Pages.Count);
        TestAssert.Equal(2, secondPageRows.Length);
        TestAssert.Equal(0, secondPageRows[0].RowIndex);
        TestAssert.True(secondPageRows[0].IsHeader, "The second page should repeat the table header before the merge continuation.");
        TestAssert.Equal(3, secondPageRows[1].RowIndex);
        TestAssert.True(continuationCell.IsVerticalMergeContinuation, "The row after the repeated header should remain a merge continuation.");
        TestAssert.Equal(DocxTableCellVisualOwnership.VerticalMergeOwner, continuationCell.VisualOwnership);
        TestAssert.Equal(2, continuationCell.VerticalMergeOwner?.RowIndex ?? -1);
        TestAssert.Equal(0, continuationCell.VerticalMergeOwner?.GridColumnIndex ?? -1);
        TestAssert.True(ReferenceEquals(restart, continuationCell.VisualCell), "The repeated header must not become the visual owner of the merge continuation.");
        TestAssert.Equal("D9EAD3", continuationCell.VisualCell.FillHex ?? string.Empty);
        TestAssert.Equal(50d, continuationCell.Y);
        TestAssert.Equal(30d, continuationCell.Height);

        DocxTableCellSnapshot continuationSnapshot = DocxLayoutSnapshot.FromLayout(layout)
            .Pages[1]
            .TableRows
            .Single(row => row.RowIndex == 3)
            .Cells
            .Single();
        TestAssert.Equal("VerticalMergeOwner", continuationSnapshot.VisualOwnership);
        TestAssert.Equal(2, continuationSnapshot.VerticalMergeOwnerRowIndex ?? -1);
        TestAssert.Equal(6, continuationSnapshot.TextLength);
        TestAssert.Equal(6, continuationSnapshot.VisualTextLength);
        TestAssert.True(continuationCell.TextLines.Count != 0, "A merge continuation after a repeated header should carry owner text lines for page-local clipped PDF emission.");
    }

    public static void DocxTableLayoutStagePlacesCellsBeforePdfEmission()
    {
        var table = new DocxTable(
            null,
            [60d, 40d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, embedded: null, cancellationToken: CancellationToken.None);

        DocxTableRowLayout row = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.Equal(170d, row.Y);
        TestAssert.Equal(20d, row.Height);
        TestAssert.Equal(10d, row.Cells[0].X);
        TestAssert.Equal(60d, row.Cells[0].Width);
        TestAssert.Equal(70d, row.Cells[1].X);
        TestAssert.Equal(40d, row.Cells[1].Width);
    }

    public static void DocxTableLayoutStageScalesGridToPreferredWidth()
    {
        var table = new DocxTable(
            null,
            [60d, 60d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]) with {PreferredWidthPoints = 60d };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(30d, row.Cells[0].Width);
        TestAssert.Equal(40d, row.Cells[1].X);
        TestAssert.Equal(30d, row.Cells[1].Width);
    }

    public static void DocxTableLayoutStageDoesNotClampExplicitDxaWidthToBody()
    {
        var table = new DocxTable(
            null,
            [110d, 110d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]) with {PreferredWidthPoints = 220d,PreferredWidthValue = "4400",PreferredWidthType = "dxa" };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(110d, row.Cells[0].Width);
        TestAssert.Equal(120d, row.Cells[1].X);
        TestAssert.Equal(110d, row.Cells[1].Width);
        TestAssert.Equal(220d, row.Table.ResolvedTableWidth);
    }

    public static void DocxTableLayoutStageScalesGridToPercentagePreferredWidth()
    {
        var table = new DocxTable(
            null,
            [60d, 60d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]) with {PreferredWidthValue = "2500",PreferredWidthType = "pct" };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(45d, row.Cells[0].Width);
        TestAssert.Equal(55d, row.Cells[1].X);
        TestAssert.Equal(45d, row.Cells[1].Width);
    }

    public static void DocxTableLayoutStageDistributesMissingGridAcrossAvailableWidth()
    {
        var table = new DocxTable(
            null,
            [72d, 72d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]) with {HasExplicitGrid = false };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.True(!row.Table.HasExplicitGrid, "Layout context should preserve missing-grid provenance after width resolution.");
        TestAssert.Equal(90d, row.Cells[0].Width);
        TestAssert.Equal(100d, row.Cells[1].X);
        TestAssert.Equal(90d, row.Cells[1].Width);
    }

    public static void DocxTableLayoutStageDistributesAutoLayoutByContentWidth()
    {
        // Office A/B (comment-table autofit probes, Word-COM rendered): tables without a
        // fixed layout distribute width by column content instead of the grid, so skewed
        // content yields skewed columns within the authored table width.
        var table = new DocxTable(
            null,
            [100d, 100d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AA", 10d, 12d)], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AAAAAAAA", 10d, 12d)], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], null)]) with { PreferredWidthPoints = 180d, PreferredWidthType = "dxa", PreferredWidthValue = "3600" };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.True(Math.Abs(row.Cells[0].Width - 36d) < 1d, "Auto-layout columns should share width by content. Width0=" + row.Cells[0].Width.ToString(CultureInfo.InvariantCulture));
        TestAssert.True(Math.Abs(row.Cells[1].Width - 144d) < 1d, "Auto-layout columns should share width by content. Width1=" + row.Cells[1].Width.ToString(CultureInfo.InvariantCulture));
    }

    public static void DocxAutomaticTableWidthCombinesCellPreferencesAndIntrinsicMinima()
    {
        const string longToken = "ABCDEFGHIJK";
        var first = new DocxTableRow([Cell("First", 36), Cell("Left", 24)], null);
        var second = new DocxTableRow([Cell("Next", 26), Cell("Right", 44)], null);
        var widerSecond = second with { Cells = [Cell(longToken, 26), second.Cells[1]] };
        var filler = new DocxTableRow([Cell("A B", null), Cell("C D", null)], null);

        foreach (string? mode in new string?[] { null, "autofit" })
        {
            var table = new DocxTable(mode, [72d, 90d], [first, second])
            {
                PreferredWidthType = "auto",
                PreferredWidthValue = "0"
            };
            AssertColumns(Layout(table), 36d, 44d);
            AssertColumns(Layout(table with { Rows = [second, first] }), 36d, 44d);
            AssertColumns(Layout(table with { Rows = [first, widerSecond] }), 59d, 44d);

            var withFiller = Layout(table with { Rows = [first, widerSecond, filler] });
            TestAssert.Equal(3, withFiller.Length);
            AssertColumns(withFiller, 59d, 44d);
            TestAssert.True(withFiller[1].Cells[0].TextLines.Any(line => line.Text.Contains(longToken, StringComparison.Ordinal)),
                "The wider track keeps the complete unbroken token in its authored row and cell.");

            var fixedTableWidth = table with { PreferredWidthPoints = 120d, PreferredWidthType = "dxa", PreferredWidthValue = "2400" };
            AssertColumns(Layout(fixedTableWidth), 72d, 48d);
        }

        static DocxTableCell Cell(string text, int? points) => new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)],
            null, null, null, null, [], DocxTableCellMargins.Empty with { LeftPoints = 2d, RightPoints = 2d },
            PreferredWidthPoints: points,
            PreferredWidthValue: ((points ?? 0) * 20).ToString(CultureInfo.InvariantCulture),
            PreferredWidthType: points.HasValue ? "dxa" : "auto");

        static DocxTableRowLayout[] Layout(DocxTable table) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]), new DocxTests.FamilyWidthTextMeasurer(), default)
            .Pages.Single().Items.OfType<DocxTableRowLayout>().ToArray();

        static void AssertColumns(DocxTableRowLayout[] rows, double left, double right)
        {
            TestAssert.True(rows.Length > 0, "The table has at least one placed row.");
            foreach (var row in rows)
            {
                TestAssert.Equal(2, row.Cells.Count);
                TestAssert.True(Math.Abs(row.Cells[0].Width - left) < .001d && Math.Abs(row.Cells[1].Width - right) < .001d,
                    $"Expected {left}pt and {right}pt columns. Actual widths were {row.Cells[0].Width}pt and {row.Cells[1].Width}pt.");
                TestAssert.True(Math.Abs(row.Cells[1].X - row.Cells[0].X - left) < .001d, "Each row uses the same resolved track boundary.");
            }
        }
    }

    public static void DocxAutomaticTableFullWidthRowsPreserveOrdinaryTracks()
    {
        foreach (var (left, right, spanWidth) in new[] { (60, 80, 200), (50, 150, 300), (60, 80, 110) })
        {
            var first = new DocxTableRow([Cell("Left A", left), Cell("Right A", right)], null);
            var full = new DocxTableRow([Cell("Full row", spanWidth, span: 2)], null);
            var last = new DocxTableRow([Cell("Left B", left), Cell("Right B", right)], null);
            DocxTableRow[][] orders = [[full, first, last], [first, full, last], [first, last, full]];
            double total = Math.Max(left + right, spanWidth);
            foreach (var order in orders)
            {
                var placed = Layout(AutomaticTable([90d, 100d], order));
                TestAssert.Equal(order.Length, placed.Length);
                for (int rowIndex = 0; rowIndex < order.Length; rowIndex++)
                {
                    var row = placed[rowIndex];
                    TestAssert.Equal(total, row.Table.ResolvedTableWidth);
                    TestAssert.True(row.Table.ResolvedColumnWidths.SequenceEqual(new[] { (double)left, total - left }),
                        "The full-width preference grows the last track and leaves the leading ordinary track fixed.");
                    TestAssert.Equal(order[rowIndex].Cells.Count, row.Cells.Count);
                    for (int cellIndex = 0; cellIndex < row.Cells.Count; cellIndex++)
                        TestAssert.Equal(order[rowIndex].Cells[cellIndex].Paragraphs.Single().Runs.Single().Text,
                            row.Cells[cellIndex].TextLines.Single().Text.TrimEnd());

                    TestAssert.Equal(placed[0].Cells[0].X, row.Cells[0].X);
                    if (row.Cells.Count == 1)
                        TestAssert.Equal(total, row.Cells[0].Width);
                    else
                    {
                        TestAssert.Equal((double)left, row.Cells[0].Width);
                        TestAssert.Equal(total - left, row.Cells[1].Width);
                        TestAssert.Equal(row.Cells[0].X + left, row.Cells[1].X);
                    }
                }
            }
        }

        string unbreakable = new('X', 24);
        var equal = new DocxTableRow([Cell("One", 50), Cell("Two", 50)], null);
        var intrinsic = new DocxTableRow([Cell(unbreakable, 0, span: 2)], null);
        var rows = Layout(AutomaticTable([100d, 100d], [equal, intrinsic]));
        TestAssert.True(rows[0].Table.ResolvedColumnWidths.SequenceEqual(new[] { 62d, 62d }),
            "The complete span shares its measured minimum across the equal ordinary tracks.");
        TestAssert.Equal(124d, rows[1].Cells.Single().Width);
        TestAssert.Equal(unbreakable, rows[1].Cells.Single().TextLines.Single().Text.TrimEnd());

        foreach (var fallback in new[]
        {
            AutomaticTable([50d, 50d], [equal, intrinsic]),
            AutomaticTable([100d, 100d], [new DocxTableRow([Cell("One", 40), Cell("Two", 50)], null), intrinsic])
        })
        {
            var ordinary = fallback with { PreferredWidthType = null, PreferredWidthValue = null };
            TestAssert.True(Layout(fallback)[0].Table.ResolvedColumnWidths.SequenceEqual(Layout(ordinary)[0].Table.ResolvedColumnWidths),
                "A span beyond the saved extent or competing unequal preferences retain the conservative widths.");
        }

        static DocxTable AutomaticTable(double[] savedGrid, DocxTableRow[] rows) => new("autofit", savedGrid, rows)
        {
            PreferredWidthType = "auto",
            PreferredWidthValue = "0"
        };

        static DocxTableCell Cell(string text, int width, int span = 1) => new(
            [DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)], null, null, null, null, [],
            DocxTableCellMargins.Empty with { LeftPoints = 2d, RightPoints = 2d },
            PreferredWidthPoints: width, PreferredWidthValue: (width * 20).ToString(CultureInfo.InvariantCulture),
            PreferredWidthType: "dxa", GridSpan: span, GridSpanValue: span == 1 ? null : span.ToString(CultureInfo.InvariantCulture));

        static DocxTableRowLayout[] Layout(DocxTable table) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]) with { PageWidthPoints = 360d },
                new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Single().Items.OfType<DocxTableRowLayout>().ToArray();
    }

    public static void DocxAutomaticTableOverlappingSpanWidthsShareTrackBoundaries()
    {
        var leftSpan = Row(Cell("Left AB", 300, span: 2), Cell("Right C", 100));
        var rightSpan = Row(Cell("Left A", 100), Cell("Right BC", 300, span: 2));
        var regular = Row(Cell("A", 100), Cell("B", 100), Cell("C", 100));
        CheckOrders([80d, 90d, 70d], [100d, 200d, 100d], [regular, leftSpan, rightSpan]);

        var sparseLeft = Row(Cell("Sparse AB", 150, span: 2), Cell("Last C", 50));
        var sparseRight = Row(Cell("First A", 50), Cell("Sparse BC", 250, span: 2));
        CheckOrders([70d, 80d, 90d], [50d, 100d, 150d], [sparseLeft, sparseRight]);

        var omitted = Row(Cell("Only B", 100), Cell("Only C", 100)) with { GridBefore = 1 };
        var paired = Row(Cell("Pair AB", 200, span: 2), Cell("Pair C", 100));
        CheckOrders([50d, 60d, 70d], [50d, 150d, 100d], [omitted, paired]);

        var overwide = Table([80d, 90d, 70d], [regular, Row(Cell("Wide AB", 490, span: 2), Cell("Tail C", 100))]);
        var actual = Layout(overwide);
        var fallback = Layout(overwide with { PreferredWidthType = null, PreferredWidthValue = null });
        TestAssert.True(actual[0].Table.ResolvedColumnWidths.SequenceEqual(fallback[0].Table.ResolvedColumnWidths),
            "An infeasible span retains the ordinary fallback grid.");
        TestAssert.Equal("Wide AB", actual[1].Cells[0].TextLines.Single().Text.TrimEnd());
        TestAssert.Equal("Tail C", actual[1].Cells[1].TextLines.Single().Text.TrimEnd());

        static void CheckOrders(double[] savedGrid, double[] expected, DocxTableRow[] sourceRows)
        {
            foreach (var order in new[] { sourceRows, sourceRows.Reverse().ToArray() })
            {
                var placed = Layout(Table(savedGrid, order));
                TestAssert.Equal(order.Length, placed.Length);
                for (int rowIndex = 0; rowIndex < placed.Length; rowIndex++)
                {
                    var source = order[rowIndex];
                    var row = placed[rowIndex];
                    TestAssert.True(row.Table.ResolvedColumnWidths.SequenceEqual(expected),
                        "All rows use the same resolved track boundaries in either row order.");
                    TestAssert.Equal(expected.Sum(), row.Table.ResolvedTableWidth);
                    TestAssert.Equal(source.Cells.Count, row.Cells.Count);
                    int track = source.GridBefore;
                    for (int index = 0; index < row.Cells.Count; index++)
                    {
                        var cell = row.Cells[index];
                        var original = source.Cells[index];
                        TestAssert.Equal(row.Table.TableX + expected.Take(track).Sum(), cell.X);
                        TestAssert.Equal(expected.Skip(track).Take(original.GridSpan).Sum(), cell.Width);
                        TestAssert.Equal(original.Paragraphs.Single().Runs.Single().Text, cell.TextLines.Single().Text.TrimEnd());
                        track += original.GridSpan;
                    }
                }
            }
        }

        static DocxTableRow Row(params DocxTableCell[] cells) => new(cells, null);

        static DocxTableCell Cell(string text, int width, int span = 1) => new(
            [DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)], null, null, null, null, [],
            DocxTableCellMargins.Empty with { LeftPoints = 2d, RightPoints = 2d },
            PreferredWidthPoints: width, PreferredWidthValue: (width * 20).ToString(CultureInfo.InvariantCulture),
            PreferredWidthType: "dxa", GridSpan: span, GridSpanValue: span == 1 ? null : span.ToString(CultureInfo.InvariantCulture));

        static DocxTable Table(double[] savedGrid, DocxTableRow[] rows) => new("autofit", savedGrid, rows)
        { PreferredWidthType = "auto", PreferredWidthValue = "0" };

        static DocxTableRowLayout[] Layout(DocxTable table) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]) with { PageWidthPoints = 500d },
                new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Single().Items.OfType<DocxTableRowLayout>().ToArray();
    }

    public static void DocxAutomaticTableWithOnlyFullWidthRowsUsesOccupiedWidth()
    {
        const double pictureWidth = 120d;
        const double pictureHeight = 30d;
        const double padding = .5d;
        const double tolerance = .001d;
        var shortLabel = DocxTests.CreateDocxLayoutParagraph("Short row", 10d, 12d);
        var wideLabel = DocxTests.CreateDocxLayoutParagraph("Wide row", 10d, 12d);
        var authored = AutomaticTable([50d, 50d], [Span(shortLabel, 80, 2), Span(wideLabel, 300, 2)]);
        var labelRows = Layout(authored);
        AssertSpans(labelRows, 300d, [150d, 150d]);
        TestAssert.Equal("Short row", labelRows[0].Cells.Single().TextLines.Single().Text.TrimEnd());
        TestAssert.Equal("Wide row", labelRows[1].Cells.Single().TextLines.Single().Text.TrimEnd());

        var picture = new DocxInlineImage(pictureWidth, pictureHeight, "image/png", TestFixtures.CreateTinyStoredRgbPng(), "span.png")
        { SourceRunIndex = 0 };
        var pictureParagraph = new DocxParagraph([], [picture], null, DocxTextAlignment.Left, null, 0d, 0d, 1d,
            null, DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, null)
        { InlineContent = [new DocxInlinePicture(picture)] };
        var occupied = AutomaticTable([20d, 30d, 50d], [Span(pictureParagraph, 50, 3)]);
        var pictureRows = Layout(occupied);
        AssertSpans(pictureRows, pictureWidth + 2 * padding, [24.2d, 36.3d, 60.5d]);
        var cell = pictureRows.Single().Cells.Single();
        var placed = cell.InlineImages.Single();
        TestAssert.Equal(pictureWidth, placed.Width);
        TestAssert.Equal(pictureHeight, placed.Height);
        TestAssert.True(placed.X >= cell.X + cell.ContentPaddingLeft - tolerance &&
            placed.X + placed.Width <= cell.X + cell.Width - cell.ContentPaddingRight + tolerance,
            "The whole authored picture fits within the widened span's padded frame.");

        var overwide = AutomaticTable([50d, 50d], [Span(wideLabel, 360, 2)]);
        var fallback = Layout(overwide with { PreferredWidthType = null, PreferredWidthValue = null });
        var refusedWidth = Layout(overwide);
        TestAssert.True(refusedWidth.Single().Table.ResolvedColumnWidths.SequenceEqual(fallback.Single().Table.ResolvedColumnWidths),
            "A whole span wider than the body retains the previous grid.");
        TestAssert.Equal("Wide row", refusedWidth.Single().Cells.Single().TextLines.Single().Text.TrimEnd());

        static DocxTable AutomaticTable(double[] savedGrid, DocxTableRow[] rows) => new("autofit", savedGrid, rows)
        { PreferredWidthType = "auto", PreferredWidthValue = "0" };

        static DocxTableRow Span(DocxParagraph paragraph, int width, int span) => new(
        [
            new DocxTableCell([paragraph], null, null, null, null, [],
                DocxTableCellMargins.Empty with { LeftPoints = padding, RightPoints = padding },
                PreferredWidthPoints: width, PreferredWidthValue: (width * 20).ToString(CultureInfo.InvariantCulture),
                PreferredWidthType: "dxa", GridSpan: span, GridSpanValue: span.ToString(CultureInfo.InvariantCulture))
        ], null);

        static DocxTableRowLayout[] Layout(DocxTable table) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]) with { PageWidthPoints = 360d },
                new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Single().Items.OfType<DocxTableRowLayout>().ToArray();

        static void AssertSpans(DocxTableRowLayout[] rows, double total, double[] expectedTracks)
        {
            TestAssert.True(rows.Length > 0, "The full-width rows are placed.");
            foreach (var row in rows)
            {
                TestAssert.True(Math.Abs(row.Table.ResolvedTableWidth - total) < tolerance &&
                    Math.Abs(row.Cells.Single().Width - total) < tolerance, "The whole cell spans the resolved table width.");
                TestAssert.Equal(expectedTracks.Length, row.Table.ResolvedColumnWidths.Count);
                for (int index = 0; index < expectedTracks.Length; index++)
                    TestAssert.True(row.Table.ResolvedColumnWidths[index] > 0d &&
                        Math.Abs(row.Table.ResolvedColumnWidths[index] - expectedTracks[index]) < tolerance,
                        "Each saved subdivision keeps its share of the resolved table width.");
            }
        }
    }

    public static void DocxAutomaticTableCompressionKeepsFixedNestedTableAndWholeWord()
    {
        const string wholeWord = "ABCDEFGHIJKLMN";
        const double cellPadding = 3d;
        const double rightIndent = 10d;
        const double nestedWidth = 80d;
        const double wordWidth = 70d; // FamilyWidthTextMeasurer advances each of the 14 letters by five points.
        const double bodyWidth = 180d;
        const double tolerance = .001d;
        var noMargins = DocxTableCellMargins.Empty with { LeftPoints = 0d, RightPoints = 0d };
        var margins = noMargins with { LeftPoints = cellPadding, RightPoints = cellPadding };
        var child = new DocxTable("fixed", [35d, 45d],
            [new DocxTableRow([Cell("LEFT", 35d, noMargins), Cell("RIGHT", 45d, noMargins)], null)])
        {
            PreferredWidthType = "dxa",
            PreferredWidthValue = "1600",
            PreferredWidthPoints = nestedWidth
        };
        var left = Cell("", 100d, margins) with
        {
            BodyElements = [new DocxTableElement(child)],
            GridAnchorMargins = noMargins
        };
        var center = Cell(wholeWord, 90d, margins, DocxParagraphIndent.Empty with { RightPoints = rightIndent, RightValue = "200" });
        var empty = Cell("", 50d, margins);
        var table = new DocxTable("autofit", [62d, 98d, 60d], [new DocxTableRow([left, center, empty], null)])
        {
            PreferredWidthType = "auto",
            PreferredWidthValue = "0"
        };

        var (page, row) = Layout(table, bodyWidth);
        TestAssert.True(Math.Abs(row.Table.ResolvedTableWidth - bodyWidth) < tolerance, "The compressed tracks fill the body width.");
        TestAssert.True(row.Cells[0].Width >= nestedWidth + 2 * cellPadding - tolerance, "The first track keeps the nested table and both cell insets.");
        TestAssert.True(row.Cells[1].Width >= wordWidth + rightIndent + 2 * cellPadding - tolerance, "The second track keeps the whole word, indent and cell insets.");
        TestAssert.True(row.Cells[2].Width >= 1d + 2 * cellPadding - tolerance, "The empty track keeps its insets and a positive content frame.");
        TestAssert.True(Math.Abs(row.Cells[2].X + row.Cells[2].Width - (page.Width - page.MarginRight)) < tolerance,
            "The right table edge meets the body margin.");

        var nested = row.Cells[0].NestedRows.Single();
        TestAssert.True(nested.Table.ResolvedColumnWidths.SequenceEqual(new[] { 35d, 45d }), "The explicit nested grid retains both tracks.");
        TestAssert.True(nested.Table.TableX >= row.Cells[0].X + cellPadding - tolerance &&
            nested.Table.TableX + nested.Table.ResolvedTableWidth <= row.Cells[0].X + row.Cells[0].Width - cellPadding + tolerance,
            "The nested grid lies within the first cell's padded frame.");
        for (int index = 0; index < nested.Cells.Count; index++)
        {
            var cell = nested.Cells[index];
            var text = cell.TextLines.Single();
            TestAssert.Equal(index == 0 ? "LEFT" : "RIGHT", text.Text.TrimEnd());
            TestAssert.True(text.X >= cell.X - tolerance && text.X + text.Width <= cell.X + cell.Width + tolerance,
                "Each nested label lies inside its authored track.");
        }

        var wordLine = row.Cells[1].TextLines.Single();
        TestAssert.Equal(wholeWord, wordLine.Text.TrimEnd());
        TestAssert.True(wordLine.X >= row.Cells[1].X + cellPadding - tolerance &&
            wordLine.X + wordLine.Width + rightIndent <= row.Cells[1].X + row.Cells[1].Width - cellPadding + tolerance,
            "The complete word and its right indent fit inside the second cell's padding.");
        TestAssert.True(row.Cells[2].TextLines.All(line => string.IsNullOrWhiteSpace(line.Text)), "The third cell remains empty.");

        var impossible = Layout(table, 170d).Row;
        var fallback = Layout(table with { PreferredWidthType = null, PreferredWidthValue = null }, 170d).Row;
        TestAssert.True(impossible.Table.ResolvedColumnWidths.SequenceEqual(fallback.Table.ResolvedColumnWidths),
            "When the occupied floors exceed the body, the table retains the ordinary fallback grid.");

        static DocxTableCell Cell(string text, double width, DocxTableCellMargins cellMargins, DocxParagraphIndent? indent = null) =>
            new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d, indent: indent)], null, null, null, null, [], cellMargins,
                PreferredWidthPoints: width, PreferredWidthValue: (width * 20d).ToString(CultureInfo.InvariantCulture), PreferredWidthType: "dxa");

        static (DocxLayoutPage Page, DocxTableRowLayout Row) Layout(DocxTable table, double bodyWidth)
        {
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]) with { PageWidthPoints = bodyWidth + 20d };
            var page = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Single();
            return (page, page.Items.OfType<DocxTableRowLayout>().Single());
        }
    }

    public static void DocxFittingExplicitAutoFitTableReservesContentBeforeTransferringSlack()
    {
        const string leftWord = "LEFTEND";
        const string wholeWord = "ABCDEFGHIJK";
        const string rightWord = "RIGHT";
        const double leftWidth = 39d;
        const double preferredMiddleWidth = 50d;
        const double preferredRightWidth = 60d;
        const double tableWidth = leftWidth + preferredMiddleWidth + preferredRightWidth;
        const double tolerance = .001d;
        foreach (int rightIndent in new[] { 0, 10 })
        {
            var table = new DocxTable("autofit", [45d, 45d, 59d],
                [new DocxTableRow([Cell(leftWord, leftWidth), Cell(wholeWord, preferredMiddleWidth, rightIndent),
                    Cell(rightWord, preferredRightWidth)], null)])
            {
                PreferredWidthType = "dxa",
                PreferredWidthValue = "2980",
                PreferredWidthPoints = tableWidth
            };

            var fitted = Layout(table);
            // Eleven five-point glyphs and two two-point insets occupy the middle track.
            double middleWidth = 59d + rightIndent;
            double rightWidth = preferredRightWidth - (middleWidth - preferredMiddleWidth);
            AssertWidths(fitted, [leftWidth, middleWidth, rightWidth]);
            CheckWord(fitted.Cells[0], leftWord);
            CheckWord(fitted.Cells[1], wholeWord, rightIndent);
            CheckWord(fitted.Cells[2], rightWord);

            var fixedRow = Layout(table with { LayoutValue = "fixed" });
            AssertWidths(fixedRow, [leftWidth, preferredMiddleWidth, preferredRightWidth]);
            TestAssert.True(fixedRow.Cells[1].TextLines.Count > 1, "A fixed grid keeps its preferred width and wraps the same word.");
        }

        static DocxTableCell Cell(string text, double width, int rightIndent = 0)
        {
            var indent = DocxParagraphIndent.Empty with
            {
                RightPoints = rightIndent,
                RightValue = (rightIndent * 20).ToString(CultureInfo.InvariantCulture)
            };
            return new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d, indent: indent)], null, null, null, null, [],
                DocxTableCellMargins.Empty with { LeftPoints = 2d, RightPoints = 2d },
                PreferredWidthPoints: width, PreferredWidthValue: (width * 20d).ToString(CultureInfo.InvariantCulture), PreferredWidthType: "dxa");
        }

        static DocxTableRowLayout Layout(DocxTable table) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]), new DocxTests.FamilyWidthTextMeasurer(), default)
            .Pages.Single().Items.OfType<DocxTableRowLayout>().Single();

        static void AssertWidths(DocxTableRowLayout row, double[] expected)
        {
            TestAssert.True(Math.Abs(row.Table.ResolvedTableWidth - tableWidth) < tolerance, "The authored total width stays fixed.");
            TestAssert.Equal(expected.Length, row.Cells.Count);
            for (int index = 0; index < expected.Length; index++)
                TestAssert.True(Math.Abs(row.Cells[index].Width - expected[index]) < tolerance,
                    $"Track {index + 1} must be {expected[index]}pt wide. Actual width was {row.Cells[index].Width}pt.");
        }

        static void CheckWord(DocxTableCellLayout cell, string word, double rightIndent = 0d)
        {
            var line = cell.TextLines.Single();
            TestAssert.Equal(word, line.Text.TrimEnd());
            TestAssert.True(line.X >= cell.X + 2d - tolerance && line.X + line.Width + rightIndent <= cell.X + cell.Width - 2d + tolerance,
                "The entire word and any right indent fit between the cell insets.");
        }
    }

    public static void DocxAbsoluteAutoFitTableUsesSavedGridToKeepContentTogether()
    {
        const string token = "ABCDEFGHIJKL";
        var first = new DocxTableRow([Cell("First", 64d), Cell(token, 56d)], null);
        var second = new DocxTableRow([Cell("Second", 64d), Cell("Right", 56d)], null);
        var table = new DocxTable("autofit", [38d, 82d], [first, second])
        {
            PreferredWidthPoints = 120d, PreferredWidthType = "dxa", PreferredWidthValue = "2400"
        };
        foreach (string? mode in new string?[] { null, "autofit" })
        {
            var regularFirst = first with { Cells = [first.Cells[0], Cell("Short", 56d)] };
            var regularRow = Layout(table with { LayoutValue = mode, Rows = [regularFirst, second] }, canvasWidth: 200d)[0];
            TestAssert.Equal(64d, regularRow.Cells[0].Width);
            TestAssert.Equal(56d, regularRow.Cells[1].Width);
            var rows = Layout(table with { LayoutValue = mode }, canvasWidth: 115d);
            TestAssert.Equal(2, rows.Length);
            foreach (var row in rows)
            {
                TestAssert.Equal(38d, row.Cells[0].Width);
                TestAssert.Equal(82d, row.Cells[1].Width);
                TestAssert.Equal(38d, row.Cells[1].X - row.Cells[0].X);
            }
            TestAssert.Equal(token, rows[0].Cells[1].TextLines.Single().Text.TrimEnd());
        }

        var fixedRow = Layout(table with { LayoutValue = "fixed" }, canvasWidth: 115d)[0];
        TestAssert.Equal(64d, fixedRow.Cells[0].Width);
        TestAssert.Equal(56d, fixedRow.Cells[1].Width);
        TestAssert.True(fixedRow.Cells[1].TextLines.Count > 1, "The narrower fixed track wraps the token.");

        static DocxTableCell Cell(string text, double width) =>
            new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)], null, null, null, null, [],
                DocxTableCellMargins.Empty with { LeftPoints = 2d, RightPoints = 2d },
                PreferredWidthPoints: width, PreferredWidthValue: (width * 20d).ToString(CultureInfo.InvariantCulture),
                PreferredWidthType: "dxa");

        static DocxTableRowLayout[] Layout(DocxTable input, double canvasWidth) =>
            new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(DocxTests.CreateLayoutTestDocument([new DocxTableElement(input)]) with { PageWidthPoints = canvasWidth },
                    new DocxTests.FamilyWidthTextMeasurer(), default)
                .Pages.Single().Items.OfType<DocxTableRowLayout>().ToArray();
    }

    public static void DocxAutoFitTableMeasuresZeroAdvanceFallbackOncePerGrid()
    {
        const int rowCount = 12;
        DocxTableCell Cell(string text) => new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)],
            null, null, null, null, [], DocxTableCellMargins.Empty);
        DocxTableRow[] rows = Enumerable.Range(0, rowCount)
            .Select(_ => new DocxTableRow([Cell("A"), Cell("B")], 12d)).ToArray();

        int fixedMeasurements = Layout("fixed");
        int autoMeasurements = Layout("autofit");
        int intrinsicMeasurements = autoMeasurements - fixedMeasurements;
        // Body pagination can request the grid again. The bound covers those
        // requests while rejecting a full content measurement inside each row
        // of a single grid resolution.
        TestAssert.True(intrinsicMeasurements > 0 && intrinsicMeasurements <= 8 * rowCount * rowCount,
            $"AutoFit should measure the fallback once per grid. It measured {intrinsicMeasurements} extra slices.");

        int Layout(string mode)
        {
            var table = new DocxTable(mode, [60d, 90d], rows);
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            var measurer = new ZeroAdvanceMeasurer();
            var placedRows = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, measurer, CancellationToken.None)
                .Pages.SelectMany(page => page.Items).OfType<DocxTableRowLayout>().ToArray();
            TestAssert.Equal(rowCount, placedRows.Length);
            foreach (var row in placedRows)
            {
                TestAssert.Equal(60d, row.Cells[0].Width);
                TestAssert.Equal(90d, row.Cells[1].Width);
            }
            return measurer.Calls;
        }
    }

    private sealed class ZeroAdvanceMeasurer : IDocxTextMeasurer
    {
        public int Calls { get; private set; }

        public double MeasureText(DocxTextRun? run, string text, double fontSize)
        {
            Calls++;
            return 0d;
        }
    }

    public static void DocxTableLayoutStageKeepsFixedLayoutGridWidths()
    {
        // Companion guard: explicit fixed layout keeps grid widths regardless of content.
        var table = new DocxTable(
            "fixed",
            [100d, 100d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AA", 10d, 12d)], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AAAAAAAA", 10d, 12d)], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.True(Math.Abs(row.Cells[0].Width - 90d) < 1d, "Fixed-layout columns should keep grid widths. Width0=" + row.Cells[0].Width.ToString(CultureInfo.InvariantCulture));
        TestAssert.True(Math.Abs(row.Cells[1].Width - 90d) < 1d, "Fixed-layout columns should keep grid widths. Width1=" + row.Cells[1].Width.ToString(CultureInfo.InvariantCulture));
    }

    public static void DocxAutoFitTableAlignsTheResolvedGrid()
    {
        DocxTableCell Cell(string text) => new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)],
            null, null, null, null, [], DocxTableCellMargins.Empty);

        var rows = new[] { new DocxTableRow([Cell("AA"), Cell("AAAA")], null) };
        foreach (var alignment in new[] { DocxTextAlignment.Left, DocxTextAlignment.Center, DocxTextAlignment.Right })
        {
            var table = new DocxTable(null, [75d, 75d], rows) { Alignment = alignment };
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            var page = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), default).Pages.Single();
            var cells = page.Items.OfType<DocxTableRowLayout>().Single().Cells;
            double left = cells[0].X;
            double right = cells[^1].X + cells[^1].Width;
            TestAssert.True(right - left < 150d, "AutoFit must shrink the saved grid before alignment.");
            double error = alignment switch
            {
                DocxTextAlignment.Center => (left + right) / 2d - page.Width / 2d,
                DocxTextAlignment.Right => right - (page.Width - page.MarginRight),
                _ => left - page.MarginLeft
            };
            TestAssert.True(Math.Abs(error) < .001d, "The resolved grid is aligned in the body frame.");
        }
    }

    public static void DocxTableLayoutStageKeepsAutoPreferredCellWidths()
    {
        // Companion guard: explicit preferred cell widths win over measured content.
        DocxTableCell wideCell = new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AA", 10d, 12d)], null, null, null, null, [], DocxTableCellMargins.Empty) with
        {
            PreferredWidthPoints = 150d
        };
        DocxTableCell narrowCell = new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("AAAAAAAA", 10d, 12d)], null, null, null, null, [], DocxTableCellMargins.Empty) with
        {
            PreferredWidthPoints = 30d
        };
        var table = new DocxTable(
            null,
            [100d, 100d],
            [new DocxTableRow([
                wideCell,
                narrowCell
            ], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.True(row.Cells[0].Width > row.Cells[1].Width, "Preferred cell widths should survive auto layout. Width0=" + row.Cells[0].Width.ToString(CultureInfo.InvariantCulture) + " Width1=" + row.Cells[1].Width.ToString(CultureInfo.InvariantCulture));
    }

    public static void DocxTableAutofitHonorsNoWrapWidthFloorsWithinNeighborMinima()
    {
        DocxTableCell Cell(string text) => new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)],
            null, null, null, null, [], DocxTableCellMargins.Empty, PreferredWidthPoints: 110d,
            PreferredWidthType: "dxa");

        DocxTableCell left = Cell("Left");
        DocxTableCell right = Cell("Firstword Secondword");
        var ordinary = new DocxTableRow([left, right], null);
        var withFloor = new DocxTableRow([left with { NoWrap = true }, right], null);
        var noRoom = new DocxTableRow([left, Cell(new string('A', 16))], null);
        var table = new DocxTable("autofit", [90d, 90d], [ordinary])
        {
            PreferredWidthPoints = 180d,
            PreferredWidthType = "dxa"
        };

        AssertColumns([ordinary], 90d, 90d);
        AssertColumns([ordinary, withFloor], 110d, 70d);
        AssertColumns([withFloor, noRoom], 90d, 90d);
        AssertColumns([ordinary, withFloor], 90d, 90d, measureText: false);

        void AssertColumns(IReadOnlyList<DocxTableRow> rows, double leftWidth, double rightWidth, bool measureText = true)
        {
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table with { Rows = rows })]);
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, measureText ? new DocxTests.FamilyWidthTextMeasurer() : null, default).Pages
                .SelectMany(page => page.Items).OfType<DocxTableRowLayout>().ToArray();
            TestAssert.Equal(rows.Count, layout.Length);
            foreach (DocxTableRowLayout row in layout)
            {
                TestAssert.Equal(leftWidth, row.Cells[0].Width);
                TestAssert.Equal(rightWidth, row.Cells[1].Width);
                TestAssert.Equal(row.Cells[0].X + leftWidth, row.Cells[1].X);
            }
        }
    }

    public static void DocxTableAutofitPreservesPartialSpansWhenHonoringNoWrapWidthFloors()
    {
        DocxTableCell Cell(string text, int span = 1) => new([DocxTests.CreateDocxLayoutParagraph(text, 10d, 12d)],
            null, null, null, null, [], DocxTableCellMargins.Empty,
            PreferredWidthPoints: span == 1 ? 130d : null, PreferredWidthType: "dxa") { GridSpan = span };
        var first = new DocxTableRow([Cell("") with { NoWrap = true }, Cell(" "), Cell(""), Cell("")], null);
        Check([Cell(""), Cell(""), Cell("Merged", 2)], [130d, 50d, 90d, 90d], [130d, 50d, 180d]);
        Check([Cell(""), Cell("Merged", 3)], [90d, 90d, 90d, 90d], [90d, 270d]);
        Check([Cell("Merged", 2), Cell(""), Cell("")], [90d, 90d, 90d, 90d], [180d, 90d, 90d]);

        void Check(IReadOnlyList<DocxTableCell> second, double[] firstWidths, double[] secondWidths)
        {
            var table = new DocxTable("autofit", [130d, 130d, 130d, 130d], [first, new DocxTableRow(second, null)])
            {
                PreferredWidthPoints = 360d,
                PreferredWidthType = "dxa"
            };
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            var rows = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, textMeasurer: null, cancellationToken: default).Pages
                .SelectMany(page => page.Items).OfType<DocxTableRowLayout>().ToArray();
            TestAssert.Equal(2, rows.Length);
            AssertRow(rows[0], firstWidths);
            AssertRow(rows[1], secondWidths);
        }

        static void AssertRow(DocxTableRowLayout row, double[] widths)
        {
            TestAssert.Equal(widths.Length, row.Cells.Count);
            double x = row.Cells[0].X;
            for (int i = 0; i < widths.Length; i++)
            {
                TestAssert.True(Math.Abs(row.Cells[i].Width - widths[i]) < .001d && Math.Abs(row.Cells[i].X - x) < .001d,
                    "Independent columns can fund the width floor while the partial span keeps its full width.");
                x += widths[i];
            }
        }
    }

    public static void DocxTableLayoutStageDistributesMissingGridWithSpansAcrossLogicalColumns() =>
        AssertMissingGridColumnGeometry([72d, 72d, 72d]);

    public static void DocxTableLayoutStageInfersEmptyMissingGridFromRowSpans() =>
        AssertMissingGridColumnGeometry([]);

    private static void AssertMissingGridColumnGeometry(IReadOnlyList<double> columns)
    {
        var table = new DocxTable(
            null,
            columns,
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("wide")], null, null, null, null, [], DocxTableCellMargins.Empty) with {GridSpan = 2,GridSpanValue = "2" },
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("tail")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]) with {HasExplicitGrid = false };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(120d, row.Cells[0].Width);
        TestAssert.Equal(130d, row.Cells[1].X);
        TestAssert.Equal(60d, row.Cells[1].Width);
    }

    public static void DocxTableLayoutStageUsesFirstRowCellPreferredWidths()
    {
        var table = new DocxTable(
            null,
            [60d, 60d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty) with {PreferredWidthPoints = 40d },
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty) with {PreferredWidthPoints = 80d }
            ], 20d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(40d, row.Cells[0].Width);
        TestAssert.Equal(50d, row.Cells[1].X);
        TestAssert.Equal(80d, row.Cells[1].Width);
    }

    public static void DocxTableLayoutStageUsesLaterRowCellPreferredWidths()
    {
        var table = new DocxTable(
            null,
            [60d, 60d],
            [
                new DocxTableRow([
                    new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("span")], null, null, null, null, [], DocxTableCellMargins.Empty) with {GridSpan = 2,GridSpanValue = "2" }
                ], 20d),
                new DocxTableRow([
                    new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty) with {PreferredWidthPoints = 40d },
                    new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty) with {PreferredWidthPoints = 80d }
                ], 20d)
            ]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout[] rows = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .ToArray();

        TestAssert.Equal(2, rows.Length);
        TestAssert.Equal(120d, rows[0].Cells[0].Width);
        TestAssert.Equal(40d, rows[1].Cells[0].Width);
        TestAssert.Equal(50d, rows[1].Cells[1].X);
        TestAssert.Equal(80d, rows[1].Cells[1].Width);
    }

    public static void DocxTableLayoutStageUsesPercentageCellPreferredWidths()
    {
        foreach (var (left, right) in new[] { ("1250", "3750"), ("25.0%", "75.00%") })
        {
            var table = new DocxTable(
                null,
                [100d, 100d],
                [new DocxTableRow([
                    new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty) with
                        { PreferredWidthValue = left, PreferredWidthType = "pct" },
                    new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty) with
                        { PreferredWidthValue = right, PreferredWidthType = "pct" }
                ], 20d)]);
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

            DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, embedded: null, cancellationToken: CancellationToken.None)
                .Pages[0]
                .Items
                .OfType<DocxTableRowLayout>()
                .Single();

            TestAssert.Equal(45d, row.Cells[0].Width);
            TestAssert.Equal(55d, row.Cells[1].X);
            TestAssert.Equal(135d, row.Cells[1].Width);
        }
    }

    public static void DocxTableLayoutStageAppliesGridSpanWidths()
    {
        var table = new DocxTable(
            null,
            [40d, 60d, 80d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("wide")], null, null, null, null, [], DocxTableCellMargins.Empty) with {GridSpan = 2,GridSpanValue = "2" },
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("tail")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(10d, row.Cells[0].X);
        TestAssert.Equal(100d, row.Cells[0].Width);
        TestAssert.Equal(110d, row.Cells[1].X);
        TestAssert.Equal(80d, row.Cells[1].Width);
    }

    public static void DocxTableLayoutStageAppliesTableIndent()
    {
        var table = new DocxTable(
            null,
            [40d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("indented")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]) with {IndentPoints = 18d,IndentValue = "360",IndentType = "dxa" };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        // Office A/B (w66/w68 indent probes): tblInd pins TEXT at the indent origin, so the grid hangs left by max(borderHalf, margin) = 0.48 here (borderless, unset margins).
        TestAssert.Equal(27.52d, row.Cells[0].X);
        TestAssert.Equal(40d, row.Cells[0].Width);
    }

    public static void DocxTableLayoutStageAppliesCellSpacing()
    {
        var table = new DocxTable(
            null,
            [40d, 60d],
            [new DocxTableRow([
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("left")], null, null, null, null, [], DocxTableCellMargins.Empty),
                new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("right")], null, null, null, null, [], DocxTableCellMargins.Empty)
            ], 20d)]) with {CellSpacingPoints = 6d,CellSpacingValue = "120",CellSpacingType = "dxa" };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(10d, row.Cells[0].X);
        TestAssert.Equal(40d, row.Cells[0].Width);
        TestAssert.Equal(56d, row.Cells[1].X);
        TestAssert.Equal(60d, row.Cells[1].Width);
    }

    public static void DocxSeparatedTableBordersShareCellGeometryAndPageAdmission()
    {
        var measurer = new DocxTests.FamilyWidthTextMeasurer();
        var resolver = new PortableRenderingTests.PinnedResolver();
        const double borderWidth = .48d;
        const double gap = 4.48d;
        foreach (var (type, value, extraWidth) in new[] { ("auto", "0", 12d), ("dxa", "2000", 0d), ("pct", "2500", 0d) })
        {
            var ordinary = Layout(Read(type, value, 0)).Pages[0].Items.OfType<DocxTableRowLayout>().Single();
            var document = Read(type, value, 40);
            var page = Layout(document).Pages.Single();
            var row = page.Items.OfType<DocxTableRowLayout>().Single();
            var first = row.Cells[0];
            var last = row.Cells[1];
            TestAssert.Equal(gap, Math.Round(row.Y + row.Height - first.Y - first.Height, 6));
            TestAssert.Equal(gap, Math.Round(first.Y - row.Y, 6));
            TestAssert.Equal(gap, Math.Round(last.X - first.X - first.Width, 6));
            TestAssert.Equal(extraWidth, Math.Round(row.Table.ResolvedTableWidth - ordinary.Table.ResolvedTableWidth, 6));
            TestAssert.Equal(2d * gap, Math.Round(row.Height - ordinary.Height, 6));
            TestAssert.Equal(gap, Math.Round(ordinary.Cells[0].TextLines[0].BaselineY - first.TextLines[0].BaselineY, 6));
            TestAssert.Equal("Left", first.TextLines[0].Text);
            TestAssert.Equal("Right", last.TextLines[0].Text);

            var rendered = new DocxRenderer(resolver, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            var strips = Regex.Matches(rendered.Content, @"(?m)^[\d.]+ ([\d.]+) [\d.]+ 0\.48 re f\b")
                .Select(match => double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture)).ToArray();
            TestAssert.Equal(8, strips.Length);
            TestAssert.Equal(4, strips.Distinct().Count());
            TestAssert.True(strips.All(y => strips.Count(other => other == y) == 2),
                "Each horizontal layer paints once per cell interval.");
            TestAssert.True(first.X > row.Table.TableX + borderWidth, "The cell begins inside the outside rule.");
        }

        var zero = Layout(Read("auto", "0", 0, pageHeight: 720, preceding: true));
        TestAssert.Equal(1, zero.Pages[0].Items.OfType<DocxTableRowLayout>().Count());
        var spaced = Layout(Read("auto", "0", 40, pageHeight: 720, preceding: true));
        TestAssert.True(!spaced.Pages[0].Items.OfType<DocxTableRowLayout>().Any(),
            "The border clearance participates in row admission.");
        TestAssert.Equal(1, spaced.Pages[1].Items.OfType<DocxTableRowLayout>().Single().FragmentCount);
        var tooShort = Layout(Read("auto", "0", 40, pageHeight: 580));
        TestAssert.True(tooShort.Pages[0].Items.OfType<DocxTableRowLayout>().Single().Table.SeparatedBorder is null,
            "A row without room for the perimeter falls back to the existing cell flow.");

        var nestedDocument = Read("auto", "0", 40, nested: true);
        var nestedParent = Layout(nestedDocument).Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        var nestedCell = nestedParent.Cells.Single();
        var child = nestedCell.NestedRows.Single();
        var ordinaryParent = Layout(Read("auto", "0", 0, nested: true, childSpacing: 0)).Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.True(nestedParent.Table.SeparatedBorder is not null && child.Table.SeparatedBorder is not null,
            "The complete parent and child own their border clearances.");
        TestAssert.Equal(4d * gap, Math.Round(nestedParent.Height - ordinaryParent.Height, 6));
        TestAssert.Equal(gap, Math.Round(ordinaryParent.Cells[0].TextLines[0].BaselineY - nestedCell.TextLines[0].BaselineY, 6));
        TestAssert.Equal(Math.Round(3d * gap, 6), Math.Round(ordinaryParent.Cells[0].TextLines[1].BaselineY - nestedCell.TextLines[1].BaselineY, 6));
        double childLeft = child.Table.TableX - borderWidth / 2d;
        double childRight = child.Table.TableX + child.Table.ResolvedTableWidth + borderWidth / 2d;
        TestAssert.Equal(Math.Round(nestedCell.X + nestedCell.ContentPaddingLeft, 6), Math.Round(childLeft, 6));
        TestAssert.Equal(Math.Round(nestedCell.X + nestedCell.Width - nestedCell.ContentPaddingRight, 6), Math.Round(childRight, 6));
        var nestedPaint = new DocxRenderer(resolver, OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .RenderPagesAsync(nestedDocument, null, default).ToBlockingEnumerable().Single();
        var nestedLevels = Regex.Matches(nestedPaint.Content, @"(?m)^[\d.]+ ([\d.]+) [\d.]+ 0\.48 re f\b")
            .Select(match => match.Groups[1].Value).Distinct().Count();
        TestAssert.Equal(8, nestedLevels);

        var nestedFallback = Layout(Read("auto", "0", 40, pageHeight: 1200, nested: true))
            .Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.True(nestedFallback.Table.SeparatedBorder is null &&
            nestedFallback.Cells[0].NestedRows.Single().Table.SeparatedBorder is null,
            "When the parent cannot fit its measured perimeter, both levels return to ordinary layout.");
        var zeroChild = Layout(Read("auto", "0", 40, nested: true, childSpacing: 0))
            .Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.True(zeroChild.Table.SeparatedBorder is null && zeroChild.Cells[0].NestedRows.Single().Table.SeparatedBorder is null,
            "A collapsed nested table keeps the previous mixed-border fallback.");
        var narrowChild = Layout(Read("auto", "0", 40, nested: true, childWidth: "100"))
            .Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.True(narrowChild.Table.SeparatedBorder is null && narrowChild.Cells[0].NestedRows.Single().Table.SeparatedBorder is null,
            "The layout keeps the previous geometry when the child admits no separate border frame.");

        DocxLayout Layout(DocxDocument document) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, measurer, CancellationToken.None);

        static DocxDocument Read(string widthType, string width, int spacing, int pageHeight = 6000, bool preceding = false,
            bool nested = false, int childSpacing = 40, string childWidth = "5000")
        {
            string borders = string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }
                .Select(edge => $"""<w:{edge} w:val="single" w:sz="4" w:color="000000"/>"""));
            string Table(string type, string preferred, int gapTwips, string grid, string cells) => $"""
                <w:tbl><w:tblPr><w:tblW w:w="{preferred}" w:type="{type}"/>
                  <w:tblCellSpacing w:w="{gapTwips}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders>
                </w:tblPr><w:tblGrid>{grid}</w:tblGrid><w:tr>{cells}</w:tr></w:tbl>
                """;
            static string Cell(int widthTwips, string content) =>
                $"""<w:tc><w:tcPr><w:tcW w:w="{widthTwips}" w:type="dxa"/></w:tcPr>{content}</w:tc>""";
            const string twoColumns = """<w:gridCol w:w="800"/><w:gridCol w:w="1200"/>""";
            string twoCells = Cell(800, Paragraph("Left")) + Cell(1200, Paragraph("Right"));
            string table = nested
                ? Table(widthType, width, spacing, """<w:gridCol w:w="2400"/>""", Cell(2400,
                    Paragraph("Before child") + Table("pct", childWidth, childSpacing, twoColumns, twoCells) + Paragraph("After child")))
                : Table(widthType, width, spacing, twoColumns, twoCells);
            string body = (preceding ? Paragraph("Before") : "") + table + Paragraph("After");
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = $"""
                    <w:document xmlns:w="{OoxNamespaces.WordprocessingNamespace}"><w:body>{body}
                      <w:sectPr><w:pgSz w:w="4200" w:h="{pageHeight}"/>
                        <w:pgMar w:top="100" w:bottom="100" w:left="100" w:right="100"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """
            };
            string path = TestFixtures.WriteTempPackage(".docx", parts);
            try { return DocxTests.ReadDocx(path, OoxPdfDocxMarkupMode.Final); }
            finally { File.Delete(path); }
        }

        static string Paragraph(string text) => $"""
            <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:lineRule="exact" w:line="240"/></w:pPr>
              <w:r><w:t>{text}</w:t></w:r>
            </w:p>
            """;
    }

    public static void DocxSeparatedMergedTablePlacesWholeRowsAndOwnsPageEdges()
    {
        var source = Read(40);
        var layout = Layout(source);
        var measured = layout.Pages.Select(page => page.Items.OfType<DocxTableRowLayout>().ToArray()).ToArray();
        TestAssert.True(measured.Select(rows => rows.Length).SequenceEqual([3, 3, 2]),
            "The closing rule reserves space before each page admits its last complete row.");
        var rows = measured.SelectMany(page => page).ToArray();
        TestAssert.True(rows.Select((row, i) => row.FragmentCount == 1 && row.Cells[1].TextLines.Single().Text == $"Row {i + 1}").All(value => value),
            "Each right cell remains whole and appears once.");
        TestAssert.Equal("Merged", rows[0].Cells[0].TextLines.Single().Text);
        TestAssert.True(rows.Skip(1).All(row => row.Cells[0].TextLines.All(line => string.IsNullOrWhiteSpace(line.Text))),
            "The restart keeps ownership of the merged text.");
        TestAssert.Equal(16.96d, Math.Round(rows[0].Cells[1].TextLines[0].BaselineY - rows[1].Cells[1].TextLines[0].BaselineY, 6));
        TestAssert.Equal(2d, Math.Round(rows[3].Cells[1].TextLines[0].BaselineY - rows[0].Cells[1].TextLines[0].BaselineY, 6));

        var pdf = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), OoxPdfDocxMarkupMode.Final,
            OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).RenderPagesAsync(source, null, default)
            .ToBlockingEnumerable().ToArray();
        var stripCounts = pdf.Select(page => Regex.Matches(page.Content, @"(?m)^[\d.]+ [\d.]+ [\d.]+ 0\.48 re f\b").Count);
        TestAssert.True(stripCounts.SequenceEqual([12, 11, 9]),
            "The renderer paints every right ring, with perimeter rules only at physical edges and one merged top rule.");
        TestAssert.True(pdf.All(page => Regex.Matches(page.Content, @"(?m)^0\.071 0\.749 0\.847 rg\b").Count == 1),
            "Each fragment paints the cyan merge as one continuous fill.");

        foreach (var fallback in new[] { Read(0), Read(40, rowOverride: true) })
            TestAssert.True(Layout(fallback).Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
                .All(row => row.Table.SeparatedBorder is null), "Zero or row-specific spacing retains the previous layout.");

        static DocxLayout Layout(DocxDocument source) => new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(source, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);

        static DocxDocument Read(int spacing, bool rowOverride = false)
        {
            string borders = string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }
                .Select(edge => $"""<w:{edge} w:val="single" w:sz="4" w:color="000000"/>"""));
            string rows = string.Concat(Enumerable.Range(1, 8).Select(i =>
            {
                string properties = i == 2 && rowOverride
                    ? """<w:trPr><w:tblCellSpacing w:w="0" w:type="dxa"/></w:trPr>""" : string.Empty;
                string merge = i == 1 ? """<w:vMerge w:val="restart"/><w:shd w:val="clear" w:fill="12BFD8"/>""" : "<w:vMerge/>";
                return $"""
                    <w:tr>{properties}
                       <w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/>{merge}</w:tcPr>{Paragraph(i == 1 ? "Merged" : "")}</w:tc>
                       <w:tc><w:tcPr><w:tcW w:w="2400" w:type="dxa"/></w:tcPr>{Paragraph($"Row {i}")}</w:tc>
                    </w:tr>
                    """;
            }));
            var parts = new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = $"""
                    <w:document xmlns:w="{OoxNamespaces.WordprocessingNamespace}"><w:body>
                      <w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>
                        <w:tblCellSpacing w:w="{spacing}" w:type="dxa"/><w:tblBorders>{borders}</w:tblBorders>
                      </w:tblPr><w:tblGrid><w:gridCol w:w="1600"/><w:gridCol w:w="2400"/></w:tblGrid>{rows}</w:tbl>
                      <w:sectPr><w:pgSz w:w="4900" w:h="1480"/>
                        <w:pgMar w:top="100" w:bottom="100" w:left="100" w:right="100"/>
                      </w:sectPr>
                    </w:body></w:document>
                    """
            };
            string path = TestFixtures.WriteTempPackage(".docx", parts);
            try { return DocxTests.ReadDocx(path, OoxPdfDocxMarkupMode.Final); }
            finally { File.Delete(path); }
        }

        static string Paragraph(string text) => $"""
            <w:p><w:pPr><w:spacing w:before="0" w:after="0" w:lineRule="exact" w:line="240"/></w:pPr>
              <w:r><w:t>{text}</w:t></w:r>
            </w:p>
            """;
    }

    public static void DocxTableLayoutStageBuildsParagraphTextLinesInsideCells()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        var firstParagraph = new DocxParagraph(
            [new DocxTextRun("Alpha", 11d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var secondParagraph = new DocxParagraph(
            [
                new DocxTextRun("B", 14d, "336699", false, true, false, null, null),
                new DocxTextRun("G", 14d, "993333", true, false, false, null, null)
            ],
            [],
            null,
            DocxTextAlignment.Center,
            "center",
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([firstParagraph, secondParagraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], 44d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(arial)), "Alpha BG".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, embedded, CancellationToken.None);

        DocxTableCellLayout cellLayout = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single().Cells.Single();
        TestAssert.Equal(2, cellLayout.TextLines.Count);
        TestAssert.Equal("Alpha", cellLayout.TextLines[0].Text);
        TestAssert.Equal(11d, cellLayout.TextLines[0].FontSize);
        TestAssert.Equal("BG", cellLayout.TextLines[1].Text);
        TestAssert.Equal(14d, cellLayout.TextLines[1].FontSize);
        TestAssert.Equal("336699", cellLayout.TextLines[1].StyleRun.ColorHex ?? string.Empty);
        TestAssert.Equal(2, cellLayout.TextLines[1].Segments.Count);
        TestAssert.Equal("B", cellLayout.TextLines[1].Segments[0].Text);
        TestAssert.Equal("336699", cellLayout.TextLines[1].Segments[0].StyleRun.ColorHex ?? string.Empty);
        TestAssert.Equal("G", cellLayout.TextLines[1].Segments[1].Text);
        TestAssert.Equal("993333", cellLayout.TextLines[1].Segments[1].StyleRun.ColorHex ?? string.Empty);
        TestAssert.True(cellLayout.TextLines[1].Segments[1].X > cellLayout.TextLines[1].Segments[0].X, "Second table-cell run segment should be positioned after the first segment.");
        TestAssert.True(cellLayout.TextLines[1].X > cellLayout.TextLines[0].X, "Centered table-cell paragraph text should be positioned from line width, not flattened at the left inset.");
        TestAssert.True(cellLayout.TextLines[1].BaselineY < cellLayout.TextLines[0].BaselineY, "Separate table-cell paragraphs should produce separate baselines.");
    }

    public static void DocxTableLayoutStageUsesCellBodyElementsForInlineImages()
    {
        var image = new DocxInlineImage(18d, 12d, "image/png", [1, 2, 3], "/word/media/image1.png");
        var paragraph = new DocxParagraph(
            [],
            [image],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements = [new DocxParagraphElement(paragraph)]
        };
        var table = new DocxTable(null, [60d], [new DocxTableRow([cell], 36d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded: null, cancellationToken: CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single();

        TestAssert.Equal(1, cellLayout.InlineImages.Count);
        TestAssert.Equal(18d, cellLayout.InlineImages[0].Width);
        TestAssert.Equal(12d, cellLayout.InlineImages[0].Height);
    }

    public static void DocxTableLayoutStageLaysOutNestedTableCellBodies()
    {
        byte[] fontBytes = TestFontBuilder.CreateTestFont();
        OpenTypeFont font = OpenTypeFont.Load(fontBytes);

        DocxParagraph nestedParagraph = DocxTests.CreateDocxLayoutParagraph("Nested", 10d, 10d);
        var nestedCell = new DocxTableCell([nestedParagraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var nestedTable = new DocxTable(null, [50d], [new DocxTableRow([nestedCell], null)]);
        var outerCell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements = [new DocxTableElement(nestedTable)]
        };
        var outerTable = new DocxTable(null, [80d], [new DocxTableRow([outerCell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(outerTable)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(font, "Nested".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, embedded, CancellationToken.None);
        DocxTableRowLayout outerRow = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        DocxTableCellLayout outerCellLayout = outerRow.Cells.Single();
        DocxTableRowLayout nestedRow = outerCellLayout.NestedRows.Single();
        DocxTextLineLayout nestedLine = nestedRow.Cells.Single().TextLines.Single();
        DocxLayoutSnapshot snapshot = DocxLayoutSnapshot.FromLayout(layout);
        var renderer = new DocxRenderer(new DocxTests.SingleResolutionFontResolver(new FontFaceResolution(
            "TestFont", font.FamilyName, new FontStyleKey(), new MemoryFontProgramSource("test:nested-cell-layout", fontBytes), IsFallback: false)), OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout);
        DocxTextEmissionLineSnapshot[] emissionLines = renderer.InspectTextEmission(document).Lines
            .Where(line => !line.IsStaticStory)
            .ToArray();

        TestAssert.Equal("Nested", nestedLine.Text);
        TestAssert.True(outerRow.Height >= nestedRow.Height, "Outer table row height should include nested table content height.");
        TestAssert.True(nestedRow.Y >= outerCellLayout.Y && nestedRow.Y + nestedRow.Height <= outerCellLayout.Y + outerCellLayout.Height + 0.001d, "Nested table row should be placed inside the parent cell fragment.");
        TestAssert.Equal("Nested".Length, snapshot.Pages.Single().TableRows.Single().TextLength);
        TestAssert.True(emissionLines.Single().TextLength >= "Nested".Length, "Nested table-cell text should participate in renderer text-emission enumeration.");
    }

    public static void DocxNestedAutomaticFixedGridKeepsAuthoredTracksUnderParentClip()
    {
        const double parentWidth = 140d;
        const double leftTrack = 65d;
        const double rightTrack = 110d;
        var left = FixedCell("POSTAL", leftTrack);
        var right = FixedCell("101-0001", rightTrack);
        var child = new DocxTable("fixed", [leftTrack, rightTrack], [new DocxTableRow([left, right], null)])
        { PreferredWidthType = "auto", PreferredWidthValue = "0" };
        var explicitWidth = child with
        {
            PreferredWidthType = "dxa", PreferredWidthValue = "3500", PreferredWidthPoints = leftTrack + rightTrack
        };

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            PdfPage expected = Render(renderer, explicitWidth);
            PdfPage actual = Render(renderer, child);
            TestAssert.Equal(expected.Content, actual.Content);
            DocxInlineCompositionTests.AssertSourceLabelsPaint(actual, mode, ["POSTAL", "101-0001"], "authored nested grid");

            if (mode == OoxPdfDocxMarkupMode.Final)
            {
                TestAssert.True(DocxNoteClippingTests.ReadPhysicalPaintFrames(actual).Any(frame =>
                    Math.Abs(frame.Clip.X - (10d + leftTrack)) < .01d &&
                    Math.Abs(frame.Clip.Width - (parentWidth - leftTrack)) < .01d),
                    "The right track starts at the authored divider and paints only through the parent edge.");
            }
        }

        static DocxTableCell FixedCell(string text, double width) => new(
            [DocxTests.CreateDocxLayoutParagraph(text, 10d, 10d)], null, null, null, null, [],
            DocxTableCellMargins.Empty with { LeftPoints = 0d, RightPoints = 0d },
            PreferredWidthPoints: width, PreferredWidthType: "dxa")
        { UsesFixedRowLayout = true };

        static PdfPage Render(DocxRenderer renderer, DocxTable nested)
        {
            var parentCell = FixedCell("", parentWidth) with { BodyElements = [new DocxTableElement(nested)] };
            var parent = new DocxTable("fixed", [parentWidth], [new DocxTableRow([parentCell], null)]);
            return renderer.RenderPagesAsync(DocxTests.CreateLayoutTestDocument([new DocxTableElement(parent)]), null, default)
                .ToBlockingEnumerable().Single();
        }
    }

    public static void DocxNestedPercentageCellKeepsPictureSizeWithinParentWidth()
    {
        foreach (double pictureWidth in new[] { 48d, 120d, 240d })
        {
            var picture = new DocxInlineImage(pictureWidth, pictureWidth / 2d, "image/png", null, "plot.png")
            { SourceRunIndex = 0 };
            var paragraph = new DocxParagraph([], [picture], null, DocxTextAlignment.Center, null,
                0d, 0d, 1d, null, DocxParagraphSpacing.Empty, DocxParagraphKeepRules.Empty, null);
            var nestedCell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
            var nestedTable = new DocxTable("fixed", [80d], [new DocxTableRow([nestedCell], null)])
            { PreferredWidthType = "pct", PreferredWidthValue = "2000" };
            var outerCell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
            { BodyElements = [new DocxTableElement(nestedTable)] };
            var outerTable = new DocxTable("fixed", [200d], [new DocxTableRow([outerCell], null)]);
            var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(outerTable)]);
            var layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, embedded: null, cancellationToken: default);
            var parent = layout.Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
            var row = parent.Cells.Single().NestedRows.Single();
            var cell = row.Cells.Single();
            var image = cell.InlineImages.Single();

            double contentWidth = cell.Width - cell.ContentPaddingLeft - cell.ContentPaddingRight;
            double expectedWidth = pictureWidth <= 200d ? pictureWidth : contentWidth;
            TestAssert.True(Math.Abs(image.Width - expectedWidth) < .001d, "Picture width follows the owning layout frame.");
            TestAssert.True(Math.Abs(image.Height - expectedWidth / 2d) < .001d, "Picture height preserves the authored aspect ratio.");
            TestAssert.True(row.Height + .001d >= image.Height && parent.Height + .001d >= row.Height,
                "Both row measurements include the picture's occupied height.");
            if (pictureWidth == 120d)
            {
                TestAssert.True(image.X + image.Width > cell.X + cell.Width,
                    "The cell boundary clips the image without resizing it.");

                var automaticTable = outerTable with { LayoutValue = null, Alignment = DocxTextAlignment.Center };
                var automaticDocument = DocxTests.CreateLayoutTestDocument([new DocxTableElement(automaticTable)]);
                PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(), ['A'], default);
                var page = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                    .Create(automaticDocument, embedded, default).Pages.Single();
                var automaticParent = page.Items.OfType<DocxTableRowLayout>().Single().Cells.Single();
                var automaticChild = automaticParent.NestedRows.Single().Cells.Single();
                var automaticImage = automaticChild.InlineImages.Single();
                TestAssert.True(automaticParent.Width < parent.Cells.Single().Width,
                    "AutoFit sizes the parent from the measurable nested block.");
                TestAssert.True(Math.Abs(automaticImage.X + automaticImage.Width / 2d - page.Width / 2d) < .001d,
                    "The parent centers its measured width in the page.");
                TestAssert.True(Math.Abs(automaticImage.Width - image.Width) < .001d &&
                    automaticImage.X + automaticImage.Width <= automaticChild.X + automaticChild.Width + .001d,
                    "The natural nested width admits the full authored picture.");
            }
        }
    }


    public static void DocxFixedCellClipsStandalonePictureWithoutScalingItsRow()
    {
        const double pictureWidth = 160d;
        const double pictureHeight = 48d;
        byte[] png = TestFixtures.CreateTinyStoredRgbPng();
        byte[] jpeg = TestFixtures.CreateGrayscaleBaselineJpeg();
        var neighbor = DocxTests.CreateDocxLayoutParagraph("NEIGHBOR", 10d, 12d);
        var successor = DocxTests.CreateDocxLayoutParagraph("NEXT ROW", 10d, 12d);

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            PdfPage fitting = Render(180d, "image/png", png);
            PdfPage clipped = Render(80d, "image/png", png);
            var fittingPaint = ReadPicture(fitting);
            var clippedPaint = ReadPicture(clipped);

            TestAssert.Equal((float)pictureWidth, clippedPaint.Transform.M11);
            TestAssert.Equal((float)pictureHeight, clippedPaint.Transform.M22);
            TestAssert.Equal(fittingPaint.Transform, clippedPaint.Transform);
            TestAssert.True(clippedPaint.Clip.X + clippedPaint.Clip.Width <
                clippedPaint.Transform.M31 + pictureWidth, "The narrow fixed track clips the picture before the neighbor.");
            TestAssert.True(fittingPaint.Clip.X + fittingPaint.Clip.Width + .001d >=
                fittingPaint.Transform.M31 + pictureWidth,
                $"The fitting control shows the full width: {fittingPaint.Clip}, {fittingPaint.Transform}.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(fitting, "NEXT ROW")
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(clipped, "NEXT ROW")),
                "The next row keeps the same painted origins in both tracks.");
            PortableRenderingTests.ReadPaintedSourceLabel(clipped, "NEIGHBOR");

            PdfPage clippedJpeg = Render(80d, "image/jpeg", jpeg);
            TestAssert.Equal(clippedPaint.Transform, ReadPicture(clippedJpeg).Transform);
            TestAssert.Equal(clipped.Content, Render(80d, "IMAGE/PNG", png).Content);
            TestAssert.Equal(clippedJpeg.Content, Render(80d, "IMAGE/JPEG", jpeg).Content);
            TestAssert.Equal(clippedJpeg.Content, Render(80d, "image/jpg", jpeg).Content);

            PdfPage Render(double firstTrack, string mediaType, byte[] bytes)
            {
                var image = new DocxInlineImage(pictureWidth, pictureHeight, mediaType, bytes, "plot")
                    { SourceRunIndex = 0 };
                var picture = new DocxParagraph([], [image], null, DocxTextAlignment.Left, null, 0d, 0d, 1d, null,
                    DocxParagraphSpacing.Empty with { AfterValue = "0", LineValue = "240", LineRuleValue = "auto" },
                    DocxParagraphKeepRules.Empty, null)
                { InlineContent = [new DocxInlinePicture(image)] };
                var table = new DocxTable("fixed", [firstTrack, 100d],
                    [new DocxTableRow([Cell(picture), Cell(neighbor)], null),
                     new DocxTableRow([Cell(successor), Cell(neighbor with { Runs = [] })], null)]);
                var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]) with
                { PageWidthPoints = 420d, MarkupMode = mode };
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            }
        }

        static DocxTableCell Cell(DocxParagraph paragraph) =>
            new([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty) { UsesFixedRowLayout = true };

        static DocxNoteClippingTests.PhysicalPaintFrame ReadPicture(PdfPage page) =>
            DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Single(frame => frame.Block == "/" + page.Images.Single().ResourceName + " Do");
    }

    public static void DocxNestedClippedPictureKeepsAutomaticLineAdvance()
    {
        const double pictureWidth = 100d;
        const double pictureHeight = 50d;
        var picture = new DocxInlineImage(pictureWidth, pictureHeight, "image/png", TestFixtures.CreateTinyStoredRgbPng(), "plot.png")
        { SourceRunIndex = 0 };
        var paragraph = new DocxParagraph([], [picture], null, DocxTextAlignment.Center, null,
            0d, 0d, 1.5d, null, DocxParagraphSpacing.Empty with { AfterValue = "0", LineValue = "360", LineRuleValue = "auto" },
            DocxParagraphKeepRules.Empty, null)
        { InlineContent = [new DocxInlinePicture(picture)] };
        var inner = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var nested = new DocxTable("fixed", [56d], [new DocxTableRow([inner], null)])
        { PreferredWidthType = "pct", PreferredWidthValue = "2000" };
        var outer = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
        { BodyElements = [new DocxTableElement(nested)] };
        var automatic = new DocxTable(null, [140d], [new DocxTableRow([outer], null)])
        { PreferredWidthType = "auto", PreferredWidthValue = "0", Alignment = DocxTextAlignment.Center };
        var fixedWidth = automatic with { LayoutValue = "fixed", PreferredWidthType = "dxa",
            PreferredWidthValue = "2800", PreferredWidthPoints = 140d };
        var successor = new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("END CONTROL", 10d, 12d));

        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var geometry = mode == OoxPdfDocxMarkupMode.Final
                ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
                : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
            var renderer = new DocxRenderer(new PortableRenderingTests.PinnedResolver(), mode, geometry);
            PdfPage autoPage = Render(automatic);
            PdfPage fixedPage = Render(fixedWidth);
            var autoPicture = ReadPicture(autoPage);
            var fixedPicture = ReadPicture(fixedPage);
            TestAssert.Equal(autoPicture.Transform.M32, fixedPicture.Transform.M32);
            TestAssert.Equal(pictureWidth, (double)fixedPicture.Transform.M11);
            TestAssert.Equal(pictureHeight, (double)fixedPicture.Transform.M22);
            TestAssert.True(autoPicture.Clip.X + autoPicture.Clip.Width + .001d >=
                autoPicture.Transform.M31 + pictureWidth, "AutoFit admits the full picture.");
            TestAssert.True(fixedPicture.Clip.X + fixedPicture.Clip.Width + .001d <
                fixedPicture.Transform.M31 + pictureWidth, "The fixed child retains the horizontal clip.");
            TestAssert.True(PortableRenderingTests.ReadPaintedSourceLabel(autoPage, "END CONTROL")
                .SequenceEqual(PortableRenderingTests.ReadPaintedSourceLabel(fixedPage, "END CONTROL")),
                "The picture's automatic line advance is the same at both track widths.");

            PdfPage Render(DocxTable table)
            {
                var document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table), successor]) with { MarkupMode = mode };
                return renderer.RenderPagesAsync(document, null, default).ToBlockingEnumerable().Single();
            }
        }

        static DocxNoteClippingTests.PhysicalPaintFrame ReadPicture(PdfPage page) =>
            DocxNoteClippingTests.ReadPhysicalPaintFrames(page)
                .Single(frame => frame.Block == "/" + page.Images.Single().ResourceName + " Do");
    }

    public static void DocxTableLayoutStagePreservesMixedCellBodyOrderAroundNestedTables()
    {
        OpenTypeFont font = TestFontBuilder.LoadTestFont();

        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d);
        DocxParagraph nestedParagraph = DocxTests.CreateDocxLayoutParagraph("Nested", 10d, 10d);
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph("After", 10d, 10d);
        var nestedCell = new DocxTableCell([nestedParagraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var nestedTable = new DocxTable(null, [50d], [new DocxTableRow([nestedCell], null)]);
        var outerCell = new DocxTableCell([before, after], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements = [new DocxParagraphElement(before), new DocxTableElement(nestedTable), new DocxParagraphElement(after)]
        };
        var outerTable = new DocxTable(null, [90d], [new DocxTableRow([outerCell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(outerTable)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(font, "BeforeNestedAfter".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxTableCellLayout outerCellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded, CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single();
        DocxTextLineLayout[] outerLines = outerCellLayout.TextLines.ToArray();
        DocxTableRowLayout nestedRow = outerCellLayout.NestedRows.Single();

        TestAssert.Equal(2, outerLines.Length);
        TestAssert.Equal("Before", outerLines[0].Text);
        TestAssert.Equal("After", outerLines[1].Text);
        TestAssert.True(
            outerLines[0].BaselineY >= nestedRow.Y + nestedRow.Height,
            $"Paragraph before the nested table should remain above the nested table block. BeforeBaseline={outerLines[0].BaselineY}, NestedTop={nestedRow.Y + nestedRow.Height}, NestedBottom={nestedRow.Y}.");
        TestAssert.True(
            outerLines[1].BaselineY < nestedRow.Y,
            $"Paragraph after the nested table should be laid out below the nested table block. AfterBaseline={outerLines[1].BaselineY}, NestedTop={nestedRow.Y + nestedRow.Height}, NestedBottom={nestedRow.Y}.");
    }

    public static void DocxTableCellPageBreakBeforeKeepsContentOnSamePage()
    {
        using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = """
                <Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
                  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
                  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
                </Types>
                """,
            ["_rels/.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
                </Relationships>
                """,
            ["word/document.xml"] = """
                <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:body>
                    <w:tbl><w:tblGrid><w:gridCol w:w="1800"/></w:tblGrid><w:tr><w:tc>
                      <w:p><w:r><w:t>Cell before</w:t></w:r></w:p>
                      <w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Cell after</w:t></w:r></w:p>
                    </w:tc></w:tr></w:tbl>
                    <w:p><w:pPr><w:pageBreakBefore/></w:pPr><w:r><w:t>Body after</w:t></w:r></w:p>
                  </w:body>
                </w:document>
                """
        });
        using OoxPackage package = OoxPackage.Open(input, CancellationToken.None);
        DocxDocument document = new DocxReader().Read(package, null, CancellationToken.None, OoxPdfDocxMarkupMode.Final);
        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);

        TestAssert.Equal(2, layout.Pages.Count);
        DocxTableRowLayout row = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single();
        TestAssert.Equal(1, row.FragmentCount);
        TestAssert.Equal("Cell before|Cell after", string.Join("|", row.Cells.Single().TextLines.Select(line => line.Text)));
        TestAssert.Equal("Body after", layout.Pages[1].Items.OfType<DocxTextLineLayout>().Single().Text);
    }

    public static void DocxTableCellPageBreakIgnoresEmptyLiteralText()
    {
        foreach (bool review in new[] { false, true })
        {
            var mode = review ? OoxPdfDocxMarkupMode.AllMarkup : OoxPdfDocxMarkupMode.Final;
            var geometry = review ? OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup
                : OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout;
            var expected = Measure(Read(string.Empty, mode), geometry);
            string cellText = string.Join("|", expected.Rows.Select(row => row.Text));
            TestAssert.Contains("Cell before", cellText);
            TestAssert.Contains("Cell after", cellText);

            foreach (string text in new[] { "<w:t/>", "<w:t></w:t>" })
            {
                var document = Read(text, mode);
                TestAssert.Equal(1, document.Tables.Single().Rows.Single().Cells.Single().BodyElements.OfType<DocxPageBreakElement>().Count());
                var actual = Measure(document, geometry);
                TestAssert.True(expected.Rows.SequenceEqual(actual.Rows), "The authored break retains every cell fragment and its page.");
                TestAssert.Equal(expected.Body, actual.Body);
            }

            // Authored whitespace still separates this case from a break-only paragraph.
            var space = Read("""<w:t xml:space="preserve"> </w:t>""", mode);
            TestAssert.True(!space.Tables.Single().Rows.Single().Cells.Single().BodyElements.OfType<DocxPageBreakElement>().Any(),
                "A preserved space keeps the run out of the break-only path.");
        }

        static DocxDocument Read(string text, OoxPdfDocxMarkupMode mode)
        {
            using var input = TestFixtures.CreateZipPackage(new Dictionary<string, string>
            {
                ["[Content_Types].xml"] = TestFixtures.DocxContentTypes,
                ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                ["word/document.xml"] = $$"""
                    <w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
                      <w:tbl><w:tblGrid><w:gridCol w:w="4400"/></w:tblGrid><w:tr><w:tc>
                        <w:p><w:r><w:t>Cell before</w:t></w:r></w:p>
                        <w:p><w:r>{{text}}<w:br w:type="page"/></w:r></w:p>
                        <w:p><w:r><w:t>Cell after</w:t></w:r></w:p>
                      </w:tc></w:tr></w:tbl>
                      <w:p><w:r><w:t>Body after</w:t></w:r></w:p>
                      <w:sectPr><w:pgSz w:w="12240" w:h="4320"/></w:sectPr>
                    </w:body></w:document>
                    """
            });
            return DocxTests.ReadDocx(input, mode);
        }

        static ((int Page, double Height, string Text)[] Rows, (int Page, double Baseline) Body) Measure(
            DocxDocument document, OoxPdfDocxMarkupGeometryMode geometry)
        {
            var layout = new DocxLayoutEngine(geometry).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
            var rows = layout.Pages.SelectMany((page, index) => page.Items.OfType<DocxTableRowLayout>()
                .Select(row => (index, row.Height, string.Join("|", row.Cells.Single().TextLines.Select(line => line.Text))))).ToArray();
            var body = layout.Pages.SelectMany((page, index) => page.Items.OfType<DocxTextLineLayout>()
                .Where(line => line.Text == "Body after").Select(line => (index, line.BaselineY))).Single();
            return (rows, body);
        }
    }

    public static void DocxTableContinuationKeepsItsAuthoredMinimumWithoutMovingItsText()
    {
        const double tolerance = 0.001d;
        var baseline = Measure(30);
        var baselineFirst = Row(baseline, 0, 0);
        var baselineContinuation = Row(baseline, 1, 0);
        var baselineNext = Row(baseline, 1, 1);
        var baselineAfter = BodyAfter(baseline);
        TestAssert.Equal(2, baseline.Pages.Count);
        TestAssert.Equal(0, baselineFirst.FragmentIndex);
        TestAssert.Equal(1, baselineContinuation.FragmentIndex);
        TestAssert.Equal(2, baselineContinuation.FragmentCount);
        TestAssert.True(baselineContinuation.Height > 30d && baselineContinuation.Height < 40d,
            "The 30pt floor leaves the three natural continuation lines unchanged.");
        TestAssert.True(Text(baselineFirst.Cells[0]).SequenceEqual(Labels("left", 1, 9)) &&
            Text(baselineFirst.Cells[1]).SequenceEqual(Labels("right", 1, 6)),
            "The first fragment owns nine left lines and all six right lines.");
        TestAssert.True(Text(baselineContinuation.Cells[0]).SequenceEqual(Labels("left", 10, 3)) &&
            baselineContinuation.Cells[1].TextLines.Count == 0,
            "The continuation owns only the three remaining left lines.");
        TestAssert.True(Text(baselineNext.Cells[0]).SequenceEqual(Labels("next", 1, 2)) &&
            Text(baselineNext.Cells[1]).SequenceEqual(Labels("beside", 1, 1)),
            "The following row stays complete.");

        var implicitMinimum = Measure(100);
        var explicitMinimum = Measure(100, "atLeast");
        foreach (var (height, layout) in new[] { (60, Measure(60)), (100, implicitMinimum), (100, explicitMinimum) })
        {
            TestAssert.Equal(2, layout.Pages.Count);
            var first = Row(layout, 0, 0);
            var continuation = Row(layout, 1, 0);
            var next = Row(layout, 1, 1);
            TestAssert.Equal(baselineFirst.Height, first.Height);
            TestAssert.True(Anchors(baselineFirst).SequenceEqual(Anchors(first)) &&
                Anchors(baselineContinuation).SequenceEqual(Anchors(continuation)),
                "The minimum changes the physical continuation box while the admitted lines keep their positions and owners.");
            TestAssert.True(continuation.Height >= height - tolerance && continuation.Height <= height + 1d + tolerance,
                $"The continuation must honor the {height}pt minimum and its border allowance.");
            TestAssert.True(Math.Abs(continuation.Y + continuation.Height - baselineContinuation.Y - baselineContinuation.Height) < tolerance,
                "The continuation grows down from the same top.");
            double advance = continuation.Height - baselineContinuation.Height;
            TestAssert.True(Math.Abs(next.Y + advance - baselineNext.Y) < tolerance &&
                Math.Abs(BodyAfter(layout).BaselineY + advance - baselineAfter.BaselineY) < tolerance,
                "The following row and body paragraph move by the added continuation height.");
            TestAssert.True(Anchors(baselineNext).SequenceEqual(Anchors(next, advance)),
                "The following row retains its visible text and relative baselines.");
        }
        var implicitContinuation = Row(implicitMinimum, 1, 0);
        var explicitContinuation = Row(explicitMinimum, 1, 0);
        TestAssert.Equal(implicitContinuation.Height, explicitContinuation.Height);
        TestAssert.Equal(implicitContinuation.Y, explicitContinuation.Y);

        var exact = Measure(100, "exact");
        var exactRow = exact.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .Single(row => row.RowIndex == 0);
        TestAssert.Equal(1, exactRow.FragmentCount);
        TestAssert.Equal("exact", exactRow.HeightRuleValue);
        TestAssert.True(Math.Abs(exactRow.Height - 100d) <= 1d + tolerance,
            "An exact row keeps its existing fixed geometry.");
        TestAssert.Equal(1, exact.Pages.SelectMany(page => page.Items.OfType<DocxTextLineLayout>()).Count(line => line.Text.Trim() == "after"));

        static DocxTableRowLayout Row(DocxLayout layout, int page, int row) =>
            layout.Pages[page].Items.OfType<DocxTableRowLayout>().Single(candidate => candidate.RowIndex == row);
        static DocxTextLineLayout BodyAfter(DocxLayout layout) =>
            layout.Pages[1].Items.OfType<DocxTextLineLayout>().Single(line => line.Text.Trim() == "after");
        static IEnumerable<string> Text(DocxTableCellLayout cell) => cell.TextLines.Select(line => line.Text.Trim());
        static IEnumerable<(int Cell, string Text, double X, double Y)> Anchors(DocxTableRowLayout row, double dy = 0d) =>
            row.Cells.SelectMany((cell, index) => cell.TextLines.Select(line =>
                (index, line.Text, line.X, Math.Round(line.BaselineY + dy, 3))));
        static IEnumerable<string> Labels(string prefix, int start, int count) =>
            Enumerable.Range(start, count).Select(index => prefix + index.ToString("D2", CultureInfo.InvariantCulture));

        static DocxLayout Measure(int height, string? rule = null)
        {
            XNamespace w = OoxNamespaces.WordprocessingNamespace;
            return LayoutWordTablePaginationProbe(17, 2,
                new XElement(w + "tr", new XElement(w + "trPr", new XElement(w + "trHeight",
                    new XAttribute(w + "val", height * 20), rule is null ? null : new XAttribute(w + "hRule", rule))),
                    Cell("left", 12), Cell("right", 6)),
                new XElement(w + "tr", Cell("next", 2), Cell("beside", 1)));

            XElement Cell(string prefix, int count) => WordTablePaginationProbeCell(4800, null,
                Labels(prefix, 1, count).Select(label => WordTablePaginationProbeParagraph([label])));
        }
    }

    public static void DocxSplitAutoRowAlignsTheTextRetainedOnItsFirstPage()
    {
        const double tolerance = 0.001d;
        const double linePitch = 11.5d;
        var aligned = Measure();
        TestAssert.Equal(2, aligned.Pages.Count);
        var prefixes = new[] { "top", "mid", "low" };
        int[][] counts = [[17, 15, 15], [23, 21, 21]];
        double[][] shifts = [[0d, 11.5d, 23d], [0d, 0d, 0d]];
        var expectedStart = new[] { 1, 1, 1 };
        for (int page = 0; page < 2; page++)
        {
            var alignedRow = aligned.Pages[page].Items.OfType<DocxTableRowLayout>().Single();
            TestAssert.Equal(page, alignedRow.FragmentIndex);
            TestAssert.Equal(2, alignedRow.FragmentCount);
            double topBaseline = alignedRow.Cells[0].TextLines[0].BaselineY;
            TestAssert.True(Math.Abs(alignedRow.Y + alignedRow.Height - topBaseline - 9.9d) < 0.1d,
                $"Page {page + 1} must anchor its top-aligned cell at the fragment's starting baseline.");
            for (int cell = 0; cell < prefixes.Length; cell++)
            {
                var alignedLines = alignedRow.Cells[cell].TextLines;
                string[] expected = Labels(prefixes[cell], expectedStart[cell], counts[page][cell]).ToArray();
                TestAssert.True(expected.SequenceEqual(alignedLines.Select(line => line.Text)),
                    $"Page {page + 1}, cell {cell + 1} must retain every admitted source line in order.");
                for (int line = 0; line < alignedLines.Count; line++)
                {
                    double expectedBaseline = topBaseline - shifts[page][cell] - line * linePitch;
                    TestAssert.True(Math.Abs(alignedLines[line].BaselineY - expectedBaseline) < tolerance,
                        $"Page {page + 1}, cell {cell + 1} line {line + 1} must apply the Word alignment to its retained text.");
                }
                expectedStart[cell] += expected.Length;
            }
        }

        var continuation = aligned.Pages[1].Items.OfType<DocxTableRowLayout>().Single();
        var after = aligned.Pages[1].Items.OfType<DocxTextLineLayout>().Single(line => line.Text == "after");
        TestAssert.True(Math.Abs(aligned.Pages[1].Height - after.BaselineY - 331.7d) < 1d &&
            after.BaselineY < continuation.Y &&
            !aligned.Pages[0].Items.OfType<DocxTextLineLayout>().Any(line => line.Text == "after"),
            "The following paragraph starts immediately after the continuation on page two.");
        TestAssert.True(Enumerable.Range(1, 9).Select(index => "before" + index.ToString(CultureInfo.InvariantCulture))
            .SequenceEqual(aligned.Pages[0].Items.OfType<DocxTextLineLayout>().Select(line => line.Text)),
            "The nine preceding body lines stay on page one.");

        static DocxLayout Measure()
        {
            XNamespace w = OoxNamespaces.WordprocessingNamespace;
            return LayoutWordTablePaginationProbe(9, 3,
                new XElement(w + "tr",
                    WordTablePaginationProbeCell(3200, null, Labels("top", 1, 40).Select(label => WordTablePaginationProbeParagraph([label]))),
                    WordTablePaginationProbeCell(3200, "center", Labels("mid", 1, 36).Chunk(3).Select(lines => WordTablePaginationProbeParagraph(lines))),
                    WordTablePaginationProbeCell(3200, "bottom", Labels("low", 1, 36).Chunk(3).Select(lines => WordTablePaginationProbeParagraph(lines)))));
        }

        static IEnumerable<string> Labels(string prefix, int start, int count) =>
            Enumerable.Range(start, count).Select(index => prefix + index.ToString("D2", CultureInfo.InvariantCulture));
    }

    public static void DocxTableRowMinimumMustFitBeforeTheFirstSplit()
    {
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            TestAssert.Equal("before|cell1|cell2|cell3 / cell4|cell5|after", Owners(null, bordered: false));
            TestAssert.Equal("before / cell1|cell2|cell3|cell4|cell5|after", Owners(900, bordered: false));
            TestAssert.Equal("before|cell1|cell2|cell3 / cell4|cell5|after", Owners(740, bordered: false));
            TestAssert.Equal("before|cell1|cell2|cell3 / cell4|cell5|after", Owners(720, bordered: true));
            TestAssert.Equal("before / cell1|cell2|cell3|cell4|cell5|after", Owners(740, bordered: true));
            TestAssert.Equal("cell1|cell2|cell3|cell4|cell5|after", Owners(900, bordered: false, occupied: false));

            string Owners(int? minimumTwips, bool bordered, bool occupied = true)
            {
                XNamespace w = OoxNamespaces.WordprocessingNamespace;
                XElement WithExactLine(XElement paragraph, int heightTwips)
                {
                    var spacing = paragraph.Element(w + "pPr")!.Element(w + "spacing")!;
                    spacing.SetAttributeValue(w + "line", heightTwips);
                    spacing.SetAttributeValue(w + "lineRule", "exact");
                    return paragraph;
                }

                // Recreate the measured first split with exactly 37.8 pt left
                // above the bottom margin, independent of the installed font.
                XElement[] prefix = occupied
                    ? [WithExactLine(WordTablePaginationProbeParagraph(["before"]), 240),
                       WithExactLine(WordTablePaginationProbeParagraph([]), 8419 - 2 * 1134 - 240 - 756)]
                    : [];
                var row = new XElement(w + "tr",
                    minimumTwips is int height ? new XElement(w + "trPr",
                        new XElement(w + "trHeight", new XAttribute(w + "val", height))) : null,
                    WordTablePaginationProbeCell(9600, null,
                        Enumerable.Range(1, 5).Select(i => WordTablePaginationProbeParagraph(["cell" + i]))));
                var source = WordTablePaginationProbeDocument(prefix, 1, [row],
                    bordered ? WordTablePaginationProbeBorders() : new XElement(w + "tblBorders"));
                var layout = LayoutWordTablePaginationProbe(source, mode);
                return string.Join(" / ", layout.Pages.Select(page => string.Join("|", page.Items.SelectMany(item => item switch
                {
                    DocxTableRowLayout placed => placed.Cells.SelectMany(cell => cell.TextLines).Select(line => line.Text),
                    DocxTextLineLayout line when !string.IsNullOrWhiteSpace(line.Text) => [line.Text],
                    _ => []
                }))));
            }
        }
    }

    public static void DocxSplitMinimumRowStartsBelowTheFirstPageHeaderOnAFreshPage()
    {
        string[] continuationLabels = Enumerable.Range(1, 60)
            .Select(index => "Continuation" + index.ToString("D2", CultureInfo.InvariantCulture)).ToArray();
        IEnumerable<string> expectedLabels = new[] { "Header", "Before", "Minimum", "Second" }.Concat(continuationLabels);
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var shifted = Read(minimum: true);
            TestAssert.True(Read(minimum: true, explicitPageBreak: true).SequenceEqual(shifted),
                "The automatic admission shares the explicit fresh-page owners for every line.");
            TestAssert.Equal("Header|Before", shifted[0]);
            TestAssert.True(shifted[1].StartsWith("Minimum|Second|", StringComparison.Ordinal),
                "The full row head starts in the fresh frame.");
            TestAssert.True(expectedLabels.SequenceEqual(shifted.SelectMany(page => page.Split('|'))),
                "Every source label is emitted exactly once and in source order.");
            TestAssert.True(Read(minimum: false)[0].StartsWith("Header|Before|Minimum|Second|", StringComparison.Ordinal),
                "An automatic row can split on the first frame.");
            TestAssert.True(Read(minimum: true, tallHeader: false)[0].StartsWith("Header|Before|Minimum|Second|", StringComparison.Ordinal),
                "A first frame tall enough for the declared minimum can still split there.");

            string[] Read(bool minimum, bool explicitPageBreak = false, bool tallHeader = true)
            {
                const string Word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
                const string Relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                string rowProperties = minimum ? """<w:trPr><w:trHeight w:val="7000"/></w:trPr>""" : "";
                string cell = Para("Minimum", explicitPageBreak) + Para("Second") +
                    string.Concat(continuationLabels.Select(label => Para(label)));
                var parts = new Dictionary<string, string>
                {
                    ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>",
                        """<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>""",
                        StringComparison.Ordinal),
                    ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
                    ["word/_rels/document.xml.rels"] = $"""
                        <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                          <Relationship Id="rId1" Type="{Relationships}/header" Target="header1.xml"/>
                        </Relationships>
                        """,
                    ["word/header1.xml"] = $"""
                        <w:hdr xmlns:w="{Word}"><w:p><w:pPr><w:spacing w:before="0" w:after="0"
                            w:line="{(tallHeader ? 3200 : 240)}" w:lineRule="exact"/></w:pPr><w:r><w:t>Header</w:t></w:r></w:p></w:hdr>
                        """,
                    ["word/document.xml"] = $"""
                        <w:document xmlns:w="{Word}" xmlns:r="{Relationships}"><w:body>{Para("Before")}
                          <w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="8000"/></w:tblGrid>
                            <w:tr>{rowProperties}<w:tc>{cell}</w:tc></w:tr>
                          </w:tbl><w:sectPr><w:headerReference w:type="first" r:id="rId1"/>
                            <w:pgSz w:w="10000" w:h="10000"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720"
                              w:header="120" w:footer="120"/><w:titlePg/>
                          </w:sectPr>
                        </w:body></w:document>
                        """,
                };
                string path = TestFixtures.WriteTempPackage(".docx", parts);
                try
                {
                    var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout :
                        OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
                    return new DocxRenderer(new TestFaceFontResolver(), mode, geometry)
                        .RenderPagesAsync(DocxTests.ReadDocx(path, mode), null, default).ToBlockingEnumerable()
                        .Select(page => string.Join('|', DocxCommentsTests.ReadEmbeddedGlyphTextShows(page, usePageCoordinates: true)
                            .OrderByDescending(show => show.Y).Select(show => show.Text.Trim()).Where(text => text.Length != 0))).ToArray();
                }
                finally { File.Delete(path); }
            }
        }

        static string Para(string text, bool pageBreak = false) => $"""
            <w:p><w:pPr>{(pageBreak ? "<w:pageBreakBefore/>" : "")}<w:spacing w:before="0" w:after="0"/></w:pPr>
              <w:r><w:rPr><w:sz w:val="24"/></w:rPr><w:t>{text}</w:t></w:r></w:p>
            """;
    }

    public static void DocxSplitMinimumRowKeepsShortAlignedCellsOnTheFirstPage()
    {
        // WordCraft #6645: the first row part keeps the short cells and
        // aligns them inside its authored minimum. P05/P06 omit that minimum.
        foreach (var (lineCount, room, minimumTwips, terminalRow, centerLong, centerShort, bottomShort) in new[]
        {
            (2, 17.5d, 255, false, 1.80d, 1.80d, 3.60d),
            (4, 33d, 600, false, 1.20d, 10.44d, 20.76d),
            (4, 36d, 600, true, 1.20d, 10.44d, 20.76d),
            (2, 17.5d, 0, false, 0d, 0d, 0d),
            (4, 33d, 0, false, 0d, 9.24d, 18.36d)
        })
        {
            XNamespace w = OoxNamespaces.WordprocessingNamespace;
            XElement filler = WordTablePaginationProbeParagraph([]);
            XElement spacing = filler.Element(w + "pPr")!.Element(w + "spacing")!;
            // Same free space as the published A4 cases in this shared A5 frame.
            spacing.SetAttributeValue(w + "line", 8419 - 2 * 1134 - 240 - (int)(room * 20d));
            spacing.SetAttributeValue(w + "lineRule", "exact");
            XElement label = WordTablePaginationProbeParagraph(["before"]);
            XElement labelSpacing = label.Element(w + "pPr")!.Element(w + "spacing")!;
            labelSpacing.SetAttributeValue(w + "lineRule", "exact");
            XElement? minimum = minimumTwips == 0 ? null : new XElement(w + "trPr",
                new XElement(w + "trHeight", new XAttribute(w + "val", minimumTwips),
                    terminalRow ? new XAttribute(w + "hRule", "atLeast") : null));

            var splitRow = new XElement(w + "tr", minimum, Cell("a", null, lineCount), Cell("b", "center", lineCount),
                Cell("c", "center", 1), Cell("d", "bottom", 1));
            DocxLayout layout = LayoutWordTablePaginationProbe([label, filler], 4, terminalRow ? [splitRow] :
                [splitRow, new XElement(w + "tr", Cell("w", null, 1), Cell("x", null, 1), Cell("y", null, 1), Cell("z", null, 1))]);
            TestAssert.Equal(2, layout.Pages.Count);
            var first = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single();
            var secondPage = layout.Pages[1].Items.OfType<DocxTableRowLayout>().ToArray();
            TestAssert.Equal(terminalRow ? 1 : 2, secondPage.Length);
            var continuation = secondPage[0];
            TestAssert.Equal(0, first.FragmentIndex);
            TestAssert.Equal(1, continuation.FragmentIndex);
            if (!terminalRow) TestAssert.Equal(1, secondPage[1].RowIndex);
            TestAssert.True(layout.Pages[1].Items.OfType<DocxTextLineLayout>().Any(line => line.Text == "after"),
                "The following paragraph remains on the continuation page.");

            double topBaseline = first.Cells[0].TextLines[0].BaselineY;
            double[] expectedOffsets = [0d, centerLong, centerShort, bottomShort];
            for (int cell = 0; cell < expectedOffsets.Length; cell++)
            {
                string prefix = ((char)('a' + cell)).ToString();
                int firstCount = cell < 2 ? lineCount - 1 : 1;
                TestAssert.True(Enumerable.Range(0, firstCount).Select(index => prefix + index)
                    .SequenceEqual(first.Cells[cell].TextLines.Select(line => line.Text)),
                    $"The first fragment keeps the published lines in cell {prefix} for minimum {minimumTwips}.");
                TestAssert.True(Math.Abs(topBaseline - first.Cells[cell].TextLines[0].BaselineY - expectedOffsets[cell]) < .16d,
                    $"Cell {prefix} aligns within the retained first fragment for minimum {minimumTwips}.");
                if (cell < 2)
                    TestAssert.Equal(prefix + firstCount, continuation.Cells[cell].TextLines.Single().Text);
                else
                    TestAssert.Equal(0, continuation.Cells[cell].TextLines.Count);
            }
            if (minimumTwips > 0)
            {
                TestAssert.True(first.Height >= minimumTwips / 20d && first.Height <= minimumTwips / 20d + 1.25d,
                    "The first fragment reserves the authored minimum and its border bands.");
                if (terminalRow)
                    TestAssert.True(Math.Abs(continuation.Height - minimumTwips / 20d - 1d) < .1d,
                        $"The terminal continuation keeps its authored minimum and both exterior bands, got {continuation.Height}pt.");
            }

            XElement Cell(string prefix, string? alignment, int count) => WordTablePaginationProbeCell(2400, alignment,
                Enumerable.Range(0, count).Select(index => WordTablePaginationProbeParagraph([prefix + index], 16)));
        }
    }

    public static void DocxSplitRowKeepsTallNestedRowAndFollowingTextTogetherOnContinuation()
    {
        // WordCraft #6638 R06/R07: 120pt remain on page one. The long left
        // paragraph starts there, but the complete 300pt right row starts page two.
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        string[] words = Enumerable.Range(0, 260).Select(index => "w" + index.ToString("D3", CultureInfo.InvariantCulture)).ToArray();
        foreach (string rule in new[] { "exact", "atLeast" })
        {
            var inner = WordNestedTablePaginationProbeTable([3000], [new XElement(w + "tr",
                new XElement(w + "trPr", new XElement(w + "trHeight", new XAttribute(w + "val", 6000), new XAttribute(w + "hRule", rule))),
                WordTablePaginationProbeCell(3000, null, [WordNestedTablePaginationProbeParagraph("nested")]))]);
            var outer = WordNestedTablePaginationProbeTable([5021, 4900], [new XElement(w + "tr",
                WordTablePaginationProbeCell(5021, null, [WordNestedTablePaginationProbeParagraph(string.Join(' ', words))]),
                WordTablePaginationProbeCell(4900, null, [inner, WordNestedTablePaginationProbeParagraph("under")]))]);
            DocxLayout layout = LayoutWordNestedTablePaginationProbe(outer, 2400);
            TestAssert.Equal(2, layout.Pages.Count);
            var first = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single();
            var continuation = layout.Pages[1].Items.OfType<DocxTableRowLayout>().Single();
            TestAssert.Equal(0, first.Cells[1].NestedRows.Count);
            TestAssert.Equal(0, first.Cells[1].TextLines.Count);
            var leftLines = first.Cells[0].TextLines.Concat(continuation.Cells[0].TextLines);
            TestAssert.True(first.Cells[0].TextLines.Count > 0 && continuation.Cells[0].TextLines.Count > 0 &&
                words.SequenceEqual(leftLines.SelectMany(line => line.Text.Split(' ', StringSplitOptions.RemoveEmptyEntries))),
                "Each neighboring word remains on one of the two pages in its source order.");

            var right = continuation.Cells[1];
            TestAssert.True(right.OwnsCompleteNestedRows, "The right cell's continuation owns the complete bordered source row.");
            var child = right.NestedRows.Single();
            TestAssert.Equal("nested", child.Cells.Single().TextLines.Single().Text);
            double top = layout.Pages[1].Height - child.Y - child.Height;
            double bottom = layout.Pages[1].Height - child.Y;
            double wordBottom = rule == "exact" ? 357.3d : 357.8d;
            TestAssert.True(Math.Abs(top - 57.2d) < .75d && Math.Abs(bottom - wordBottom) < .75d &&
                child.Y >= right.Y - .001d && child.Y + child.Height <= right.Y + right.Height + .001d,
                $"The complete {rule} child must occupy the measured continuation frame (actual {top}–{bottom}pt from page top).");
            var under = right.TextLines.Single();
            TestAssert.Equal("under", under.Text);
            var after = layout.Pages[1].Items.OfType<DocxTextLineLayout>().Single(line => line.Text == "after");
            TestAssert.True(under.BaselineY < child.Y && under.BaselineY > continuation.Y && after.BaselineY < continuation.Y,
                "The right-cell text follows the whole bordered child before the outer table ends.");
            if (rule == "exact")
                TestAssert.True(Math.Abs(layout.Pages[1].Height - under.BaselineY - 365.2d) < .75d,
                    "The right cell's next baseline follows the complete 300pt child, including the terminal edge.");
        }
    }

    public static void DocxSplitRowAdmitsCompleteNestedRowsWithClosingBorders()
    {
        // WordCraft #6638 R01/R02 differ by 0.2pt of remaining space. R05
        // leaves room for a third row's first line, but both lines stay together.
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        foreach (var (room, linesPerRow, openingCount) in new[] { (956, 1, 2), (960, 1, 3), (1056, 2, 2) })
        {
            int pitch = linesPerRow == 1 ? 300 : 200;
            string[] Labels(int row) => linesPerRow == 1 ? [$"row{row}"] : [$"row{row}", $"more{row}"];
            var childRows = Enumerable.Range(0, 6).Select(index => new XElement(w + "tr", WordTablePaginationProbeCell(4000,
                null, Labels(index).Select(label => WordNestedTablePaginationProbeParagraph(label, pitch)))));
            var child = WordNestedTablePaginationProbeTable([4000], childRows);
            var outer = WordNestedTablePaginationProbeTable([9921], [new XElement(w + "tr", WordTablePaginationProbeCell(9921,
                null, [child, WordNestedTablePaginationProbeParagraph(null, 240)]))]);
            DocxLayout layout = LayoutWordNestedTablePaginationProbe(outer, room);
            TestAssert.Equal(2, layout.Pages.Count);
            var first = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single();
            var continuation = layout.Pages[1].Items.OfType<DocxTableRowLayout>().Single();
            AssertFragment(first, 0, openingCount);
            AssertFragment(continuation, openingCount, 6 - openingCount);
            double belowLastChild = first.Cells.Single().NestedRows[^1].Y - first.Y;
            TestAssert.True(first.Height <= room / 20d + .001d && belowLastChild >= .48d - .001d,
                "The complete child frame fits in the original remainder with room for the parent's closing border.");
            var after = layout.Pages[1].Items.OfType<DocxTextLineLayout>().Single(line => line.Text == "after");
            TestAssert.True(after.BaselineY < continuation.Y,
                "The following body paragraph stays below the child rows and terminal mark on page two.");

            void AssertFragment(DocxTableRowLayout fragment, int start, int count)
            {
                var cell = fragment.Cells.Single();
                TestAssert.True(cell.OwnsCompleteNestedRows, "The physical fragment has a complete child row window.");
                TestAssert.Equal(count, cell.NestedRows.Count);
                for (int index = 0; index < count; index++)
                {
                    var row = cell.NestedRows[index];
                    TestAssert.Equal(start + index, row.RowIndex);
                    TestAssert.True(Labels(start + index).SequenceEqual(row.Cells.Single().TextLines.Select(line => line.Text)) &&
                        row.Height + .001d >= pitch * linesPerRow / 20d && row.Y >= cell.Y - .001d &&
                        row.Y + row.Height <= cell.Y + cell.Height + .001d,
                        $"Room {room / 20d}pt: row {start + index} retains its full measured frame and all labels.");
                }
            }
        }
    }

    public static void DocxPageOpeningBodyTableRowsUseExteriorTopBorder()
    {
        // WordCraft #6592: both A5 tables cross a page. An interior separator
        // is not the start edge of the newly exposed row.
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        foreach (var (top, between, opening, baseline) in new[] { (0, 24, 9, 66d), (24, 4, 11, 69d) })
        {
            var preceding = Enumerable.Range(1, 16).Select(index => WordTablePaginationProbeParagraph([$"before{index}"]));
            var rows = Enumerable.Range(1, 16).Select(index => new XElement(w + "tr",
                WordTablePaginationProbeCell(4800, null, [WordTablePaginationProbeParagraph([Label(index)])]),
                WordTablePaginationProbeCell(4800, null, [WordTablePaginationProbeParagraph(["beside"])]))).ToArray();
            var borders = new XElement(w + "tblBorders", Border("top", top), Border("left", 0), Border("bottom", 0),
                Border("right", 0), Border("insideH", between), Border("insideV", 4));
            DocxLayout layout = LayoutWordTablePaginationProbe(WordTablePaginationProbeDocument(preceding, 2, rows, borders));
            TestAssert.Equal(2, layout.Pages.Count);
            var first = layout.Pages[0].Items.OfType<DocxTableRowLayout>().ToArray();
            var continuation = layout.Pages[1].Items.OfType<DocxTableRowLayout>().ToArray();
            TestAssert.True(Enumerable.Range(1, opening - 1).Select(Label).SequenceEqual(first.Select(LeftText)) &&
                Enumerable.Range(opening, 17 - opening).Select(Label).SequenceEqual(continuation.Select(LeftText)),
                $"The table with exterior width {top / 8d}pt keeps the published row owners on both pages.");
            double actual = layout.Pages[1].Height - continuation[0].Cells[0].TextLines.Single().BaselineY;
            TestAssert.True(Math.Abs(actual - baseline) < .35d,
                $"The page-opening row baseline is {actual}pt from the top, expected {baseline}pt.");
            double outerWidth = top == 0 ? 0d : 2.88d;
            double insideWidth = between == 24 ? 2.88d : .48d;
            TestAssert.True(continuation[0].Cells.All(cell => Math.Abs(TopWidth(cell) - outerWidth) < .001d),
                "Both visual cells select the exterior top edge at the physical page opening.");
            TestAssert.True(first[1].Cells.Concat(continuation[1].Cells).All(cell => Math.Abs(TopWidth(cell) - insideWidth) < .001d),
                "Ordinary same-page rows on both pages retain the interior edge.");

            if (top == 0) continue;
            XElement firstCellProperties = rows[opening - 1].Element(w + "tc")!.Element(w + "tcPr")!;
            firstCellProperties.Add(new XElement(w + "tcBorders", new XElement(w + "top", new XAttribute(w + "val", "nil"))));
            var explicitTop = LayoutWordTablePaginationProbe(WordTablePaginationProbeDocument(preceding, 2, rows, borders));
            var explicitOpening = explicitTop.Pages[1].Items.OfType<DocxTableRowLayout>().First();
            TestAssert.Equal(Label(opening), LeftText(explicitOpening));
            TestAssert.True(TopWidth(explicitOpening.Cells[0]) == 0d && Math.Abs(TopWidth(explicitOpening.Cells[1]) - outerWidth) < .001d,
                "An explicit nil top stays suppressed while its neighboring cell opens with the table edge.");

            rows[0].AddFirst(new XElement(w + "trPr", new XElement(w + "tblHeader")));
            var repeated = LayoutWordTablePaginationProbe(WordTablePaginationProbeDocument(preceding, 2, rows, borders));
            var repeatedRows = repeated.Pages[1].Items.OfType<DocxTableRowLayout>().Take(2).ToArray();
            TestAssert.True(repeatedRows is [{ IsRepeatedHeader: true }, { IsRepeatedHeader: false }],
                "A repeated header precedes the first body row on the second page.");
            TestAssert.True(Math.Abs(TopWidth(repeatedRows[1].Cells[1]) - insideWidth) < .001d,
                "The actual repeated header and the following body row retain their shared interior edge.");
        }

        static string Label(int index) => "row" + index.ToString("D2", CultureInfo.InvariantCulture);
        static string LeftText(DocxTableRowLayout row) => row.Cells[0].TextLines.Single().Text;
        static double TopWidth(DocxTableCellLayout cell) =>
            DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(cell.VisualCell.Borders, "top"));
        XElement Border(string edge, int eighths) => new(w + edge,
            new XAttribute(w + "val", eighths == 0 ? "none" : "single"), new XAttribute(w + "sz", eighths),
            new XAttribute(w + "space", 0), new XAttribute(w + "color", eighths == 0 ? "auto" : "000000"));
    }

    public static void DocxPageClosingBodyTableRowsReserveAndPaintExteriorBottomBorder()
    {
        // WordCraft #6544 A–H, Word for Windows 16.0.20625. Each section
        // leaves a measured remainder just below the sixth one-line row.
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        var cases = new (string Name, int Inside, int Outer, int RoomTwips, int OpeningCount)[]
        {
            ("A", 4, 24, 70, 6), ("B", 4, 24, 40, 5), ("C", 24, 4, 40, 6), ("D", 24, 4, 20, 6),
            ("E", 4, 0, 5, 6), ("F", 24, 0, 30, 6), ("G", 4, 4, 15, 6), ("H", 4, 4, 5, 5),
            // These controls exercise a first row that already pays its top.
            ("I", 0, 24, 70, 6), ("J", 0, 24, 40, 5)
        };
        var source = new XElement(w + "document", new XElement(w + "body", cases.SelectMany(CreateSection), Section(nextPage: false)));
        DocxLayout layout = LayoutWordTablePaginationProbe(source);
        TestAssert.Equal(cases.Length * 2, layout.Pages.Count);
        for (int index = 0; index < cases.Length; index++)
        {
            var (name, inside, outer, _, count) = cases[index];
            var first = layout.Pages[index * 2].Items.OfType<DocxTableRowLayout>().ToArray();
            var secondPage = layout.Pages[index * 2 + 1];
            var continuation = secondPage.Items.OfType<DocxTableRowLayout>().ToArray();
            TestAssert.True(Enumerable.Range(1, count).Select(number => Label(name, number)).SequenceEqual(first.Select(Text)) &&
                Enumerable.Range(count + 1, 8 - count).Select(number => Label(name, number)).SequenceEqual(continuation.Select(Text)),
                $"Case {name} has {count} opening rows and {8 - count} continuation rows.");

            double outerWidth = outer / 8d * .96d;
            double insideWidth = inside / 8d * .96d;
            TestAssert.True(Math.Abs(BottomWidth(first[^1]) - outerWidth) < .001d && Math.Abs(BottomWidth(continuation[^1]) - outerWidth) < .001d,
                $"Case {name} closes the page and the table with the same authored exterior edge.");
            var closingLine = first[^1].Cells.Single().TextLines.Single();
            TestAssert.True(DocxInlineLineGeometry.TryGetOccupiedBounds(closingLine, out double occupiedBottom, out _) &&
                occupiedBottom >= first[^1].Y + outerWidth - .001d,
                $"Case {name} leaves the closing row's complete line above its exterior edge.");
            TestAssert.True(first.Take(first.Length - 1).Concat(continuation.Take(continuation.Length - 1))
                .All(row => Math.Abs(BottomWidth(row) - insideWidth) < .001d),
                $"Case {name} retains its authored interior edge between ordinary rows on each page.");
            var after = secondPage.Items.OfType<DocxTextLineLayout>().Single(line => line.Text == ".");
            TestAssert.True(after.BaselineY < continuation[^1].Y, $"Case {name} keeps the section-ending paragraph below the table.");
        }

        XElement[] CreateSection((string Name, int Inside, int Outer, int RoomTwips, int OpeningCount) probe)
        {
            var (name, inside, outer, room, _) = probe;
            int sixRowsAndLeadingBorders = 6 * 230 + 5 * inside * 20 / 8 + outer * 20 / 8;
            var filler = WordTablePaginationProbeParagraph([name]);
            var spacing = filler.Element(w + "pPr")!.Element(w + "spacing")!;
            spacing.SetAttributeValue(w + "line", 13958 - sixRowsAndLeadingBorders - room);
            spacing.SetAttributeValue(w + "lineRule", "exact");
            var borders = new XElement(w + "tblBorders", new[] { "top", "left", "bottom", "right" }.Select(edge => Border(edge, outer)),
                Border("insideH", inside), Border("insideV", inside));
            var table = new XElement(w + "tbl", new XElement(w + "tblPr",
                new XElement(w + "tblW", new XAttribute(w + "w", 4000), new XAttribute(w + "type", "dxa")), borders),
                new XElement(w + "tblGrid", new XElement(w + "gridCol", new XAttribute(w + "w", 4000))),
                Enumerable.Range(1, 8).Select(number => new XElement(w + "tr",
                    WordTablePaginationProbeCell(4000, null, [WordTablePaginationProbeParagraph([Label(name, number)])]))));
            var after = WordTablePaginationProbeParagraph(["."], 4);
            after.Element(w + "pPr")!.Add(Section(nextPage: true));
            return [filler, table, after];
        }

        XElement Section(bool nextPage) => new(w + "sectPr", nextPage ? new XElement(w + "type", new XAttribute(w + "val", "nextPage")) : null,
            new XElement(w + "pgSz", new XAttribute(w + "w", 11906), new XAttribute(w + "h", 16838)),
            new XElement(w + "pgMar", new[] { "top", "right", "bottom", "left" }.Select(edge => new XAttribute(w + edge, 1440)),
                nextPage ? new[] { new XAttribute(w + "header", 709), new XAttribute(w + "footer", 709), new XAttribute(w + "gutter", 0) } : null));
        XElement Border(string edge, int eighths) => eighths == 0 ? new(w + edge, new XAttribute(w + "val", "nil")) :
            new(w + edge, new XAttribute(w + "val", "single"), new XAttribute(w + "sz", eighths),
                new XAttribute(w + "space", 0), new XAttribute(w + "color", "000000"));
        static string Label(string name, int number) => name + "row" + number.ToString(CultureInfo.InvariantCulture);
        static string Text(DocxTableRowLayout row) => row.Cells.Single().TextLines.Single().Text;
        static double BottomWidth(DocxTableRowLayout row) =>
            DocxTableBorderGeometry.ResolveVisibleWidth(DocxTableBorderGeometry.Find(row.Cells.Single().VisualCell.Borders, "bottom"));
    }

    public static void DocxAdjacentPositionedTableClearBreakRetainsOneParagraphMark()
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var adjacent = Layout(mode, positioned: true);
            TestAssert.Equal(1, adjacent.BreakLines.Length);
            var mark = adjacent.BreakLines.Single();
            TestAssert.Equal("\n", mark.SourceParagraph!.Runs.Single().Text);
            TestAssert.Equal(16d, mark.LineHeight!.Value);
            TestAssert.Equal(4d, mark.ParagraphBeforeSpacing!.Value);
            TestAssert.Equal(6d, mark.ParagraphAfterSpacing!.Value);

            var inline = Layout(mode, positioned: false);
            var ordinaryBreak = Layout(mode, positioned: true, clear: false);
            var separated = Layout(mode, positioned: true, spacer: true);
            var twice = Layout(mode, positioned: true, count: 2);
            foreach (var control in new[] { inline, ordinaryBreak, separated })
                TestAssert.Equal(2, control.BreakLines.Length);
            TestAssert.Equal(3, twice.BreakLines.Length);
            TestAssert.True(Math.Abs(adjacent.Following - inline.Following - 16d) < .001d,
                "The already consumed positioned-table fallback must cost exactly one less clear-only line.");
            TestAssert.Equal(inline.Following, ordinaryBreak.Following);

            // The tab belongs to the slot beside the positioned table. Its
            // first clear has already been paid for by the flow fallback.
            for (int clearCount = 1; clearCount <= 2; clearCount++)
            {
                var tabClear = Layout(mode, positioned: true, count: clearCount, leadingTab: true);
                var declared = Layout(mode, positioned: true, count: clearCount, leadingTab: true, declareTabNamespace: true);
                var noFloat = Layout(mode, positioned: false, count: clearCount, leadingTab: true);
                TestAssert.Equal(clearCount, tabClear.BreakLines.Length);
                TestAssert.Equal((tabClear.BreakLines.Length, tabClear.FollowingPage, tabClear.Following),
                    (declared.BreakLines.Length, declared.FollowingPage, declared.Following));
                foreach (bool storeTable in new[] { false, true })
                {
                    var stored = Layout(mode, positioned: true, count: clearCount, leadingTab: true,
                        storeTable: storeTable, storeCarrier: !storeTable);
                    TestAssert.Equal((tabClear.BreakLines.Length, tabClear.FollowingPage, tabClear.Following),
                        (stored.BreakLines.Length, stored.FollowingPage, stored.Following));
                }
                TestAssert.Equal(clearCount + 1, noFloat.BreakLines.Length);
                TestAssert.Equal(16d, tabClear.Following - noFloat.Following);
                TestAssert.Equal("", tabClear.BreakLines[^1].Text);
            }
            var packedContinuation = Layout(mode, positioned: true, count: 2, leadingTab: true, packed: true, text: "GREETING");
            TestAssert.Equal(2, packedContinuation.BreakLines.Length);
            TestAssert.Equal("GREETING", packedContinuation.BreakLines[^1].Text);
            TestAssert.Equal(3, packedContinuation.BreakLines[^1].Segments.Single().SourceTextOffsetInRun);
            var visiblePrefix = Layout(mode, positioned: true, count: 2, leadingTab: true, leadingText: "KEEP");
            TestAssert.Equal(3, visiblePrefix.BreakLines.Length);
            TestAssert.True(visiblePrefix.BreakLines[0].Text.Contains("KEEP", StringComparison.Ordinal),
                "A painted prefix still needs its own line.");
            TestAssert.Equal(3, Layout(mode, positioned: true, count: 2, leadingTab: true, spacer: true).BreakLines.Length);
            TestAssert.Equal(3, Layout(mode, positioned: true, count: 2, leadingTab: true, tableOffset: 240).BreakLines.Length);
            TestAssert.Equal(3, Layout(mode, positioned: true, count: 2, leadingTab: true, tableGap: 8000).BreakLines.Length);
            TestAssert.Equal(3, Layout(mode, positioned: true, count: 2, leadingTab: true, clear: false).BreakLines.Length);

            const int shortPageHeight = 4520;
            var shortPage = Layout(mode, positioned: true, count: 2, leadingTab: true, pageHeight: shortPageHeight);
            var equivalent = Layout(mode, positioned: true, count: 2, leadingTab: true, pageHeight: shortPageHeight,
                changePosition: position =>
                {
                    position.SetAttributeValue(w + "tblpY", "01");
                    position.SetAttributeValue(w + "tblpX", "+0");
                    position.SetAttributeValue(w + "topFromText", "00");
                    position.SetAttributeValue(w + "bottomFromText", "+0");
                });
            TestAssert.Equal(1, shortPage.FollowingPage);
            TestAssert.Equal(shortPage.FollowingPage, equivalent.FollowingPage);
            TestAssert.Equal(shortPage.Following, equivalent.Following);
            TestAssert.Equal(shortPage.BreakLines.Length, equivalent.BreakLines.Length);
            var differentOffset = Layout(mode, positioned: true, count: 2, leadingTab: true, pageHeight: shortPageHeight,
                tableOffset: 2);
            var invalidOffset = Layout(mode, positioned: true, count: 2, leadingTab: true, pageHeight: shortPageHeight,
                changePosition: position => position.SetAttributeValue(w + "tblpY", "invalid"));
            TestAssert.Equal(2, differentOffset.FollowingPage);
            TestAssert.Equal(differentOffset.FollowingPage, invalidOffset.FollowingPage);
            TestAssert.Equal(differentOffset.Following, invalidOffset.Following);

            foreach (string text in new[] { "GREETING", "   " })
            {
                var opening = Layout(mode, positioned: true, text: text);
                var inlineOpening = Layout(mode, positioned: false, text: text);
                var openingWithoutClear = Layout(mode, positioned: true, clear: false, text: text);
                var trailing = Layout(mode, positioned: true, text: text, trailingClear: true);
                var retained = opening.BreakLines.Single();
                var continuation = inlineOpening.BreakLines[1];
                TestAssert.Equal(2, inlineOpening.BreakLines.Length);
                TestAssert.Equal(2, openingWithoutClear.BreakLines.Length);
                TestAssert.Equal(2, trailing.BreakLines.Length);
                TestAssert.Equal("\n" + text, string.Concat(retained.SourceParagraph!.Runs.Select(run => run.Text)));
                TestAssert.Equal(continuation.Text, retained.Text);
                TestAssert.Equal(continuation.X, retained.X);
                TestAssert.True(retained.Segments.Select(segment => (segment.Text, segment.X, segment.SourceTextOffsetInRun))
                    .SequenceEqual(continuation.Segments.Select(segment => (segment.Text, segment.X, segment.SourceTextOffsetInRun))),
                    "Skipping the opening slot preserves the continuation's painted segments and source offsets.");
                TestAssert.True(Math.Abs(opening.Following - inlineOpening.Following - 16d) < .001d,
                    "The visible continuation and following paragraph advance by the consumed line only.");
            }
        }

        (DocxTextLineLayout[] BreakLines, double Following, int FollowingPage) Layout(
            OoxPdfDocxMarkupMode mode, bool positioned, bool clear = true, bool spacer = false,
            int count = 1, string? text = null, bool trailingClear = false, bool leadingTab = false,
            bool packed = false, string? leadingText = null, int tableOffset = 1, int tableGap = 0,
            int? pageHeight = null, Action<XElement>? changePosition = null, bool declareTabNamespace = false,
            bool storeTable = false, bool storeCarrier = false)
        {
            const int tableWidth = 4820;
            var table = WordNestedTablePaginationProbeTable([tableWidth],
            [
                new XElement(w + "tr", WordTablePaginationProbeCell(tableWidth, null,
                    [WordNestedTablePaginationProbeParagraph("TABLE CONTENT", 320)]))
            ]);
            if (positioned)
            {
                var position = new XElement(w + "tblpPr", new XAttribute(w + "vertAnchor", "text"),
                    new XAttribute(w + "tblpY", tableOffset), new XAttribute(w + "rightFromText", tableGap));
                changePosition?.Invoke(position);
                table.Element(w + "tblPr")!.AddFirst(position);
            }

            var paragraph = WordNestedTablePaginationProbeParagraph(null, 320);
            XElement properties = paragraph.Element(w + "pPr")!;
            properties.Add(new XElement(w + "ind", new XAttribute(w + "left", 160), new XAttribute(w + "firstLine", 400)));
            XElement spacing = properties.Element(w + "spacing")!;
            spacing.SetAttributeValue(w + "before", 80);
            spacing.SetAttributeValue(w + "after", 120);
            var run = new XElement(w + "r");
            if (leadingText is not null) run.Add(new XElement(w + "t", leadingText));
            if (leadingTab)
                run.Add(new XElement(w + "tab",
                    declareTabNamespace ? new XAttribute(XNamespace.Xmlns + "unused", "urn:lokad:unused") : null));
            if (run.HasElements) paragraph.Add(run);
            for (int i = 0; i < count; i++)
            {
                if (!packed)
                {
                    run = new XElement(w + "r");
                    paragraph.Add(run);
                }
                run.Add(new XElement(w + "br", new XAttribute(w + "type", "textWrapping"),
                    clear ? new XAttribute(w + "clear", "all") : null));
            }
            if (text is not null)
            {
                run = paragraph.Element(w + "r")!;
                var content = new XElement(w + "t", new XAttribute(XNamespace.Xml + "space", "preserve"), text);
                if (trailingClear) run.AddFirst(content);
                else run.Add(content);
            }
            XElement? section = pageHeight is int height ? new XElement(w + "sectPr",
                new XElement(w + "pgSz", new XAttribute(w + "w", 12240), new XAttribute(w + "h", height)),
                new XElement(w + "pgMar", new XAttribute(w + "top", 1440), new XAttribute(w + "bottom", 1440),
                    new XAttribute(w + "left", 1440), new XAttribute(w + "right", 1440))) : null;
            var storedTable = storeTable ? new XElement(w + "customXml", new XAttribute(w + "element", "table"), table) : table;
            var storedCarrier = storeCarrier ? new XElement(w + "sdt", new XElement(w + "sdtContent", paragraph)) : paragraph;
            var layout = LayoutWordTablePaginationProbe(new XElement(w + "document", new XElement(w + "body",
                storedTable, spacer ? WordNestedTablePaginationProbeParagraph(null, 320) : null,
                storedCarrier, WordNestedTablePaginationProbeParagraph("FOLLOWING", 320), section)), mode);
            var row = layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single();
            TestAssert.Equal("TABLE CONTENT", row.Cells.Single().TextLines.Single().Text);
            var body = layout.Pages.SelectMany((page, index) =>
                page.Items.OfType<DocxTextLineLayout>().Select(line => (Line: line, Page: index + 1))).ToArray();
            int clearBlock = spacer ? 2 : 1;
            var following = body.Single(item => item.Line.Text == "FOLLOWING");
            return (body.Select(item => item.Line).Where(line => line.SourceBlockIndex == clearBlock).ToArray(),
                following.Line.BaselineY, following.Page);
        }
    }

    public static void DocxPositionedTableClearOnlyContinuousCarrierKeepsSectionBoundary()
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        foreach (var mode in new[] { OoxPdfDocxMarkupMode.Final, OoxPdfDocxMarkupMode.AllMarkup })
        {
            var continuous = Layout(mode, "continuous");
            var withoutCarrier = Layout(mode, null, includeClear: false);
            var ordinary = Layout(mode, null);
            TestAssert.Equal(1, continuous.Pages.Count);
            TestAssert.Equal(0, BodyLines(continuous.Pages[0]).Count(line => line.Text.Length == 0));
            TestAssert.Equal(1, BodyLines(ordinary.Pages.Single()).Count(line => line.Text.Length == 0));
            var following = BodyLines(continuous.Pages[0]).Single(line => line.Text == "FOLLOWING");
            var ordinaryFollowing = BodyLines(ordinary.Pages[0]).Single(line => line.Text == "FOLLOWING");
            var noCarrierFollowing = BodyLines(withoutCarrier.Pages.Single()).Single(line => line.Text == "FOLLOWING");
            TestAssert.Equal(noCarrierFollowing.BaselineY, following.BaselineY);
            TestAssert.Equal(noCarrierFollowing.X, following.X);
            foreach (bool storeTable in new[] { false, true })
            {
                var stored = Layout(mode, "continuous", storeTable: storeTable, storeCarrier: !storeTable);
                var line = BodyLines(stored.Pages.Single()).Single();
                TestAssert.Equal(("FOLLOWING", following.X, following.BaselineY), (line.Text, line.X, line.BaselineY));
            }
            TestAssert.True(ordinaryFollowing.BaselineY < following.BaselineY, "The ordinary clear-only paragraph keeps its mark.");
            foreach (var fallback in new[] { Layout(mode, "nextPage"), Layout(mode, "continuous", incomingLeftMargin: 2400) })
            {
                TestAssert.Equal(2, fallback.Pages.Count);
                TestAssert.Equal(2, BodyLines(fallback.Pages[0]).Count(line => line.Text.Length == 0));
                TestAssert.Equal("FOLLOWING", BodyLines(fallback.Pages[1]).Single().Text);
            }
            TestAssert.Equal(2, BodyLines(Layout(mode, "continuous", positionY: 240).Pages.Single())
                .Count(line => line.Text.Length == 0));
        }

        static IEnumerable<DocxTextLineLayout> BodyLines(DocxLayoutPage page) => page.Items.OfType<DocxTextLineLayout>();

        DocxLayout Layout(OoxPdfDocxMarkupMode mode, string? incomingType, bool includeClear = true,
            int incomingLeftMargin = 1800, int positionY = 1, bool storeTable = false, bool storeCarrier = false)
        {
            const int tableWidth = 4000;
            var table = WordNestedTablePaginationProbeTable([tableWidth],
            [
                new XElement(w + "tr", WordTablePaginationProbeCell(tableWidth, null,
                    [WordNestedTablePaginationProbeParagraph("TABLE CONTENT", 320)]))
            ]);
            table.Element(w + "tblPr")!.AddFirst(new XElement(w + "tblpPr", new XAttribute(w + "vertAnchor", "text"),
                new XAttribute(w + "horzAnchor", "margin"), new XAttribute(w + "tblpY", positionY)));
            XElement? clear = includeClear ? new XElement(w + "p",
                incomingType is null ? null : new XElement(w + "pPr", Section(null, 1800)),
                new XElement(w + "r", new XElement(w + "br", new XAttribute(w + "clear", "all")))) : null;
            var storedTable = storeTable ? new XElement(w + "customXml", new XAttribute(w + "element", "table"), table) : table;
            var storedCarrier = storeCarrier ? new XElement(w + "sdt", new XElement(w + "sdtContent", clear)) : clear;
            var layout = LayoutWordTablePaginationProbe(new XElement(w + "document", new XElement(w + "body", storedTable, storedCarrier,
                WordNestedTablePaginationProbeParagraph("FOLLOWING", 320), Section(incomingType, incomingLeftMargin))), mode, zeroDefaultAfter: true);
            TestAssert.Equal("TABLE CONTENT", layout.Pages[0].Items.OfType<DocxTableRowLayout>().Single().Cells.Single()
                .TextLines.Single().Text);
            return layout;
        }

        XElement Section(string? type, int leftMargin) => new(w + "sectPr",
            type is null ? null : new XElement(w + "type", new XAttribute(w + "val", type)),
            new XElement(w + "pgSz", new XAttribute(w + "w", 12240), new XAttribute(w + "h", 15840)),
            new XElement(w + "pgMar", new XAttribute(w + "left", leftMargin), new XAttribute(w + "right", 1800),
                new XAttribute(w + "top", 1440), new XAttribute(w + "bottom", 1440)));
    }

    private static XElement WordNestedTablePaginationProbeParagraph(string? label, int? line = null)
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XElement result = WordTablePaginationProbeParagraph(label is null ? [] : [label], 16);
        if (line is { } exact)
        {
            XElement spacing = result.Element(w + "pPr")!.Element(w + "spacing")!;
            spacing.SetAttributeValue(w + "line", exact);
            spacing.SetAttributeValue(w + "lineRule", "exact");
        }
        return result;
    }

    private static XElement WordNestedTablePaginationProbeTable(int[] widths, IEnumerable<XElement> rows)
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        return new XElement(w + "tbl",
            new XElement(w + "tblPr", new XElement(w + "tblW", new XAttribute(w + "w", widths.Sum()), new XAttribute(w + "type", "dxa")),
                WordTablePaginationProbeBorders(), new XElement(w + "tblLayout", new XAttribute(w + "type", "fixed")),
                new XElement(w + "tblCellMar", new[] { "top", "left", "bottom", "right" }.Select(side => new XElement(w + side,
                    new XAttribute(w + "w", side is "left" or "right" ? 108 : 0), new XAttribute(w + "type", "dxa"))))),
            new XElement(w + "tblGrid", widths.Select(width => new XElement(w + "gridCol", new XAttribute(w + "w", width)))), rows);
    }

    private static DocxLayout LayoutWordNestedTablePaginationProbe(XElement table, int room)
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        return LayoutWordTablePaginationProbe(new XElement(w + "document", new XElement(w + "body",
            WordNestedTablePaginationProbeParagraph("before", 240), WordNestedTablePaginationProbeParagraph(null, 16838 - 2 * 1134 - 240 - room),
            table, WordNestedTablePaginationProbeParagraph("after"),
            new XElement(w + "sectPr",
                new XElement(w + "pgSz", new XAttribute(w + "w", 11906), new XAttribute(w + "h", 16838)),
                new XElement(w + "pgMar", new XAttribute(w + "top", 1134), new XAttribute(w + "bottom", 1134),
                    new XAttribute(w + "left", 1134), new XAttribute(w + "right", 851),
                    new XAttribute(w + "header", 567), new XAttribute(w + "footer", 567), new XAttribute(w + "gutter", 0))))));
    }

    private static XElement WordTablePaginationProbeParagraph(string[] textLines, int fontHalfPoints = 20)
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        XElement RunProperties() => new(w + "rPr",
            new XElement(w + "rFonts", new XAttribute(w + "ascii", "Arial"), new XAttribute(w + "hAnsi", "Arial"),
                new XAttribute(w + "cs", "Arial")),
            new XElement(w + "sz", new XAttribute(w + "val", fontHalfPoints)), new XElement(w + "szCs", new XAttribute(w + "val", fontHalfPoints)));
        return new XElement(w + "p",
            new XElement(w + "pPr", new XElement(w + "spacing", new XAttribute(w + "before", 0), new XAttribute(w + "after", 0),
                new XAttribute(w + "line", 240), new XAttribute(w + "lineRule", "auto")), RunProperties()),
            Runs());

        IEnumerable<XElement> Runs()
        {
            for (int index = 0; index < textLines.Length; index++)
            {
                if (index != 0) yield return new XElement(w + "r", RunProperties(), new XElement(w + "br"));
                yield return new XElement(w + "r", RunProperties(), new XElement(w + "t", textLines[index]));
            }
        }
    }

    private static XElement WordTablePaginationProbeCell(int twips, string? alignment, IEnumerable<XElement> paragraphs)
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        return new XElement(w + "tc", new XElement(w + "tcPr",
            new XElement(w + "tcW", new XAttribute(w + "w", twips), new XAttribute(w + "type", "dxa")),
            alignment is null ? null : new XElement(w + "vAlign", new XAttribute(w + "val", alignment))), paragraphs);
    }

    private static DocxLayout LayoutWordTablePaginationProbe(int precedingCount, int columns, params XElement[] rows)
        => LayoutWordTablePaginationProbe(Enumerable.Range(1, precedingCount).Select(index =>
            WordTablePaginationProbeParagraph(["before" + index.ToString(CultureInfo.InvariantCulture)])), columns, rows);

    private static DocxLayout LayoutWordTablePaginationProbe(IEnumerable<XElement> preceding, int columns, params XElement[] rows)
        => LayoutWordTablePaginationProbe(WordTablePaginationProbeDocument(preceding, columns, rows, WordTablePaginationProbeBorders()));

    private static XElement WordTablePaginationProbeDocument(IEnumerable<XElement> preceding, int columns,
        IEnumerable<XElement> rows, XElement borders)
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        return new XElement(w + "document", new XElement(w + "body",
            preceding,
            new XElement(w + "tbl",
                new XElement(w + "tblPr", new XElement(w + "tblW", new XAttribute(w + "w", 9600), new XAttribute(w + "type", "dxa")),
                    borders),
                new XElement(w + "tblGrid", Enumerable.Repeat(9600 / columns, columns).Select(width =>
                    new XElement(w + "gridCol", new XAttribute(w + "w", width)))),
                rows),
            WordTablePaginationProbeParagraph(["after"]),
            new XElement(w + "sectPr",
                new XElement(w + "pgSz", new XAttribute(w + "w", 11906), new XAttribute(w + "h", 8419),
                    new XAttribute(w + "orient", "landscape")),
                new XElement(w + "pgMar", new[] { "top", "bottom", "left", "right" }.Select(side => new XAttribute(w + side, 1134)),
                    new XAttribute(w + "header", 709), new XAttribute(w + "footer", 709), new XAttribute(w + "gutter", 0)))));
    }

    private static XElement WordTablePaginationProbeBorders()
    {
        XNamespace w = OoxNamespaces.WordprocessingNamespace;
        return new XElement(w + "tblBorders", new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(side =>
            new XElement(w + side, new XAttribute(w + "val", "single"), new XAttribute(w + "sz", 4),
                new XAttribute(w + "space", 0), new XAttribute(w + "color", "000000"))));
    }

    private static DocxLayout LayoutWordTablePaginationProbe(XElement source,
        OoxPdfDocxMarkupMode mode = OoxPdfDocxMarkupMode.Final, bool zeroDefaultAfter = false)
    {
        var parts = new Dictionary<string, string>
        {
            ["[Content_Types].xml"] = TestFixtures.DocxContentTypes.Replace("</Types>",
                """<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>""",
                StringComparison.Ordinal),
            ["_rels/.rels"] = TestFixtures.DocxPackageRelationships,
            ["word/_rels/document.xml.rels"] = """
                <Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
                  <Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>
                </Relationships>
                """,
            ["word/settings.xml"] = """
                <w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>
                </w:settings>
                """,
            ["word/document.xml"] = source.ToString(SaveOptions.DisableFormatting)
        };
        if (zeroDefaultAfter)
        {
            parts["word/_rels/document.xml.rels"] = parts["word/_rels/document.xml.rels"].Replace("</Relationships>",
                """<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>""",
                StringComparison.Ordinal);
            parts["word/styles.xml"] = """
                <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
                  <w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults>
                </w:styles>
                """;
        }
        using var input = TestFixtures.CreateZipPackage(parts);
        var document = DocxTests.ReadDocx(input, mode);
        var geometry = mode == OoxPdfDocxMarkupMode.Final ? OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout
            : OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup;
        return new DocxLayoutEngine(geometry, wordCompatiblePrintScale: 1d)
            .Create(document, new WordTablePaginationProbeMeasurer(), CancellationToken.None);
    }

    // The independently measured paragraph has a single-spaced 11.5pt
    // line box at 10pt. These short labels need only deterministic advances.
    private sealed class WordTablePaginationProbeMeasurer : IDocxTextMeasurer, IDocxLineMetricsProvider
    {
        public double MeasureText(DocxTextRun? run, string text, double fontSize) => text.Length * fontSize / 2d;
        public double MeasureSingleLineHeight(DocxTextRun? run, double fontSize) => fontSize * 1.15d;
    }

    public static void DocxTableLayoutStageMovesCellPageBreakSplitToNextPageWhenFirstFragmentDoesNotFit()
    {
        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 20d);
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph("After", 10d, 10d);
        var fillerCell = new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Filler", 10d, 10d)], null, null, null, null, [], DocxTableCellMargins.Empty);
        var splitCell = new DocxTableCell([before, after], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxParagraphElement(before),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxParagraphElement(after)
            ]
        };
        DocxTable table = new(null, [90d], [new DocxTableRow([fillerCell], 70d), new DocxTableRow([splitCell], null)]);
        var document = new DocxDocument(
            100d,
            100d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTableRowLayout[] rowFragments = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();
        DocxTableRowLayout[] firstPageRows = layout.Pages[0].Items.OfType<DocxTableRowLayout>().ToArray();

        // RV06 cellbreak probe: run breaks flow through without fragmenting rows.
        TestAssert.True(rowFragments.Length >= 1, "Flowing rows should still lay out across natural overflow.");
        TestAssert.Equal("Filler", firstPageRows[0].Cells.Single().TextLines.Single().Text);
        string[] splitTexts = layout.Pages
            .SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .Where(row => row.RowIndex == 1)
            .SelectMany(row => row.Cells.Single().TextLines)
            .Select(line => line.Text)
            .ToArray();
        TestAssert.Equal("Before| |After", string.Join("|", splitTexts));
    }

    public static void DocxTableLayoutStageSplitsOversizedCellPageBreakFragmentAcrossFreshPages()
    {
        DocxParagraph[] beforeParagraphs = Enumerable.Range(1, 10)
            .Select(index => DocxTests.CreateDocxLayoutParagraph("Before" + index.ToString(CultureInfo.InvariantCulture), 10d, 10d))
            .ToArray();
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph("After", 10d, 10d);
        var splitCell = new DocxTableCell(beforeParagraphs.Append(after).ToArray(), null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements = beforeParagraphs
                .Select<DocxParagraph, DocxBodyElement>(paragraph => new DocxParagraphElement(paragraph))
                .Append(new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null))
                .Append(new DocxParagraphElement(after))
                .ToArray()
        };
        DocxTable table = new(null, [90d], [new DocxTableRow([splitCell], null)]);
        var document = new DocxDocument(
            100d,
            100d,
            10d,
            10d,
            10d,
            10d,
            DocxPageSettings.Empty,
            [],
            [],
            [],
            [new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout).Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        DocxTableRowLayout[] rowFragments = layout.Pages.SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();

        // RV06 cellbreak probe: run breaks flow through; rows split only by natural
        // overflow, never for the break. All content stays present in order with the
        // spill row after the break.
        TestAssert.True(rowFragments.Length >= 1, "Flowing rows should still lay out across natural overflow.");
        string[] oversizedTexts = rowFragments
            .SelectMany(fragment => fragment.Cells.Single().TextLines)
            .Select(line => line.Text)
            .ToArray();
        TestAssert.Equal("Before1|Before2|Before3|Before4|Before5|Before6|Before7|Before8|Before9|Before10| |After", string.Join("|", oversizedTexts));
    }

    public static void DocxTableLayoutStageUsesEarliestCellPageBreakAsRowBoundary()
    {
        DocxParagraph earlyBefore = DocxTests.CreateDocxLayoutParagraph("EarlyBefore", 10d, 10d);
        DocxParagraph earlyAfter = DocxTests.CreateDocxLayoutParagraph("EarlyAfter", 10d, 10d);
        DocxParagraph laterFirst = DocxTests.CreateDocxLayoutParagraph("LaterFirst", 10d, 10d);
        DocxParagraph laterMiddle = DocxTests.CreateDocxLayoutParagraph("LaterMiddle", 10d, 10d);
        DocxParagraph laterAfter = DocxTests.CreateDocxLayoutParagraph("LaterAfter", 10d, 10d);
        var earlyCell = new DocxTableCell([earlyBefore, earlyAfter], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxParagraphElement(earlyBefore),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxParagraphElement(earlyAfter)
            ]
        };
        var laterCell = new DocxTableCell([laterFirst, laterMiddle, laterAfter], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxParagraphElement(laterFirst),
                new DocxParagraphElement(laterMiddle),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxParagraphElement(laterAfter)
            ]
        };
        DocxTable table = new(null, [60d, 60d], [new DocxTableRow([earlyCell, laterCell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout[] rowFragments = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages
            .SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .ToArray();

        // RV06 cellbreak probe: run breaks flow through without fragmenting rows.
        TestAssert.Equal(1, rowFragments.Length);
        TestAssert.Equal("EarlyBefore| |EarlyAfter", string.Join("|", rowFragments[0].Cells[0].TextLines.Select(line => line.Text)));
        TestAssert.Equal("LaterFirst|LaterMiddle| |LaterAfter", string.Join("|", rowFragments[0].Cells[1].TextLines.Select(line => line.Text)));
    }

    public static void DocxTableLayoutStageKeepsCellImagesOnAuthoredSideOfPageBreak()
    {
        var beforeImage = new DocxInlineImage(12d, 8d, "image/png", [1, 2, 3], "/word/media/before.png");
        var afterImage = new DocxInlineImage(10d, 6d, "image/png", [4, 5, 6], "/word/media/after.png");
        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d) with { Images = [beforeImage] };
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d) with { Images = [afterImage] };
        var cell = new DocxTableCell([before, after], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxParagraphElement(before),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxParagraphElement(after)
            ]
        };
        DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout[] rowFragments = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages
            .SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .ToArray();

        // RV06 cellbreak probe: run breaks flow through without fragmenting rows.
        TestAssert.Equal(1, rowFragments.Length);
        DocxInlineImageLayout[] images = rowFragments[0].Cells.Single().InlineImages.ToArray();
        TestAssert.Equal(2, images.Length);
        TestAssert.Equal(0, images[0].SourceParagraphIndex ?? -1);
        TestAssert.Equal(1, images[1].SourceParagraphIndex ?? -1);
        TestAssert.True(images[0].Image == beforeImage, "The single row should keep the image before the authored page break.");
        TestAssert.True(images[1].Image == afterImage, "The single row should keep the image after the authored page break.");
    }

    public static void DocxTableRowHeightCountsBreakSpillAfterMixedParagraph()
    {
        // RV06 cellbreak probe: the height estimate must reserve the spill row
        // whenever the previous paragraph emitted text lines, including a mixed
        // paragraph that also carries a block image. A run break reserves exactly
        // one laid-out line, like an empty paragraph does.
        static double MeasureCellRowHeight(params DocxBodyElement[] elements)
        {
            var cell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
            {
                BodyElements = elements
            };
            DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().FullRowHeight;
        }

        var blockImage = new DocxInlineImage(10d, 6d, "image/png", [7, 8, 9], "/word/media/block.png");
        DocxParagraph mixed = DocxTests.CreateDocxLayoutParagraph("Mixed", 10d, 10d) with { Images = [blockImage] };
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph("After", 10d, 10d);
        DocxParagraph empty = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d);
        // The break para is style-less, so it carries the document-default 8pt after
        // (edge-t4, Word 16.0); the explicitly unspaced surroundings do not suppress it.
        TestAssert.Equal(
            50d,
            MeasureCellRowHeight(new DocxParagraphElement(mixed), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxParagraphElement(after)));
        TestAssert.Equal(
            MeasureCellRowHeight(new DocxParagraphElement(mixed), new DocxParagraphElement(empty), new DocxParagraphElement(after)),
            42d);
    }

    public static void DocxTableLayoutStagePlacesCellBlockImageBelowBreakSpillRow()
    {
        // RV06 cellbreak probe: the images walk mirrors the text walk at in-cell
        // breaks, so a block image after the break sits exactly where it would after
        // an empty default paragraph. The reference empty models the style-less break
        // para with the document-default 8pt after (edge-t4, Word 16.0).
        static double MeasureBlockImageY(params DocxBodyElement[] elements)
        {
            var cell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
            {
                BodyElements = elements
            };
            DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().Cells.Single().InlineImages.Single().Y;
        }

        var afterImage = new DocxInlineImage(10d, 6d, "image/png", [4, 5, 6], "/word/media/after.png");
        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d);
        DocxParagraph imageOnly = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d) with { Images = [afterImage] };
        DocxParagraph breakModel = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d) with { SpacingAfterPoints = 8d };
        double emptyY = MeasureBlockImageY(new DocxParagraphElement(before), new DocxParagraphElement(breakModel), new DocxParagraphElement(imageOnly));
        double breakY = MeasureBlockImageY(new DocxParagraphElement(before), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxParagraphElement(imageOnly));
        TestAssert.True(
            Math.Abs(breakY - emptyY) < 1e-9d,
            $"The block image after an in-cell break should sit where it would after an empty line. breakY={breakY} emptyY={emptyY}.");
    }

    public static void DocxTableRowHeightCountsBreakSpillAfterEmptyParagraph()
    {
        // RV06 cellbreak probe (edge-t1, Word 16.0): an empty paragraph before an
        // in-cell break still yields its line, and the break still spills one row
        // after it, so the break reserves exactly what an empty paragraph does.
        static double MeasureCellRowHeight(params DocxBodyElement[] elements)
        {
            var cell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
            {
                BodyElements = elements
            };
            DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().FullRowHeight;
        }

        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d);
        DocxParagraph empty = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d);
        // The break para is style-less, so the reference empty models it with the
        // document-default 8pt after (edge-t4, Word 16.0).
        DocxParagraph breakModel = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d) with { SpacingAfterPoints = 8d };
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph("After", 10d, 10d);
        TestAssert.Equal(
            MeasureCellRowHeight(new DocxParagraphElement(before), new DocxParagraphElement(empty), new DocxParagraphElement(breakModel), new DocxParagraphElement(after)),
            MeasureCellRowHeight(new DocxParagraphElement(before), new DocxParagraphElement(empty), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxParagraphElement(after)));
    }

    public static void DocxTableRowHeightFlowsSpacingAcrossInCellBreak()
    {
        // RV06 cellbreak probe (edge-t0, Word 16.0): style-less rows pitch 25pt =
        // 17pt line plus 8pt after, so an in-cell break behaves as an empty default
        // paragraph: pending after-spacing is consumed before the spill row and the
        // default after-spacing applies after it (resetting would pitch 17pt).
        static double MeasureCellRowHeight(params DocxBodyElement[] elements)
        {
            var cell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
            {
                BodyElements = elements
            };
            DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().FullRowHeight;
        }

        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d) with { SpacingAfterPoints = 8d };
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph("After", 10d, 10d);
        TestAssert.Equal(
            46d,
            MeasureCellRowHeight(new DocxParagraphElement(before), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxParagraphElement(after)));
    }

    public static void DocxTableLayoutStagePlacesNestedTableBelowBreakSpillRow()
    {
        // RV06 cellbreak probe (edge-t3, Word 16.0): a nested table after an in-cell
        // break sits where it would after an empty paragraph line, below the previous
        // line plus one spill row. Pre-fix the nested walk skipped the break and the
        // table floated one line too high.
        static double MeasureNestedTop(DocxTable nested, params DocxBodyElement[] elements)
        {
            var cell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
            {
                BodyElements = elements
            };
            DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
            return new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().Cells.Single().NestedRows.Single().Y;
        }

        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d);
        // The break para is style-less, so the reference empty models it with the
        // document-default 8pt after (edge-t4, Word 16.0).
        DocxParagraph breakModel = DocxTests.CreateDocxLayoutParagraph(string.Empty, 10d, 10d) with { SpacingAfterPoints = 8d };
        DocxTable probe = DocxTests.CreateSingleCellTable("Inside", 12d);
        double emptyTop = MeasureNestedTop(probe, new DocxParagraphElement(before), new DocxParagraphElement(breakModel), new DocxTableElement(probe));
        double breakTop = MeasureNestedTop(probe, new DocxParagraphElement(before), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxTableElement(probe));
        TestAssert.True(
            Math.Abs(breakTop - emptyTop) < 1e-9d,
            $"The nested table after an in-cell break should sit where it would after an empty line. breakTop={breakTop} emptyTop={emptyTop}.");
        DocxParagraph spaced = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d) with { SpacingAfterPoints = 8d };
        double spacedEmptyTop = MeasureNestedTop(probe, new DocxParagraphElement(spaced), new DocxParagraphElement(breakModel), new DocxTableElement(probe));
        double spacedBreakTop = MeasureNestedTop(probe, new DocxParagraphElement(spaced), new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null), new DocxTableElement(probe));
        TestAssert.True(
            Math.Abs(spacedBreakTop - spacedEmptyTop) < 1e-9d,
            $"The nested table after an in-cell break should flow spacing like an empty line. breakTop={spacedBreakTop} emptyTop={spacedEmptyTop}.");
    }

    public static void DocxTableCellBreakSpillStaysLeftAlignedInCenteredCells()
    {
        // RV06 cellbreak probe (edge-t2, Word 16.0): Office left-aligns the spill
        // space even in centered cells; the spill uses the continuation text offset.
        // Characterization lock: centering the spill would fail this.
        DocxParagraph before = DocxTests.CreateDocxLayoutParagraph("Before", 10d, 10d) with { Alignment = DocxTextAlignment.Center };
        DocxParagraph after = DocxTests.CreateDocxLayoutParagraph("After", 10d, 10d) with { Alignment = DocxTextAlignment.Center };
        var cell = new DocxTableCell([before, after], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxParagraphElement(before),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxParagraphElement(after)
            ]
        };
        // Alignment needs spare width; this test owns an explicit 90pt frame.
        DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]) { LayoutValue = "fixed" };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableCellLayout laidCell = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().Cells.Single();
        DocxTextLineLayout[] cellLines = laidCell.TextLines.ToArray();
        TestAssert.Equal(3, cellLines.Length);
        TestAssert.True(cellLines[0].X > laidCell.X, "The centered line should start past the cell edge.");
        TestAssert.True(
            cellLines[1].X < cellLines[0].X,
            $"The spill space should stay left-aligned in centered cells. spillX={cellLines[1].X} centeredX={cellLines[0].X}.");
    }

    public static void DocxTableSplitFragmentsFitWholeLinesOnly()
    {
        // RV06 pagination probe (edge-page-auto, Word 16.0): a split fragment keeps
        // only whole lines that fit its height (floor capacity); a line whose box
        // crosses the fragment bottom belongs to the continuation, even when its
        // baseline clears the edge. Pre-fix the packer kept baseline-clearing lines
        // and overfilled by one line on fractional remainders.
        DocxParagraph[] headParas = Enumerable.Range(1, 2)
            .Select(index => DocxTests.CreateDocxLayoutParagraph("Head " + index.ToString(CultureInfo.InvariantCulture), 10d, 10d))
            .ToArray();
        DocxParagraph[] tallParas = Enumerable.Range(1, 10)
            .Select(index => DocxTests.CreateDocxLayoutParagraph("Tall line " + index.ToString(CultureInfo.InvariantCulture), 10d, 10d))
            .ToArray();
        var rows = new List<DocxTableRow>();
        rows.Add(new DocxTableRow([new DocxTableCell([headParas[0]], null, null, null, null, [], DocxTableCellMargins.Empty)], 130.5d));
        rows.Add(new DocxTableRow([new DocxTableCell([headParas[1]], null, null, null, null, [], DocxTableCellMargins.Empty)], null));
        rows.Add(new DocxTableRow([new DocxTableCell(tallParas, null, null, null, null, [], DocxTableCellMargins.Empty)], null));
        DocxTable table = new(null, [90d], rows);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.Equal(2, layout.Pages.Count);
        DocxTableRowLayout[] firstPageRows = layout.Pages[0].Items.OfType<DocxTableRowLayout>().ToArray();
        DocxTableRowLayout[] secondPageRows = layout.Pages[1].Items.OfType<DocxTableRowLayout>().ToArray();
        TestAssert.Equal(3, firstPageRows.Length);
        TestAssert.Equal(3, firstPageRows[2].Cells[0].TextLines.Count);
        TestAssert.Equal(7, secondPageRows[0].Cells[0].TextLines.Count);
        TestAssert.Equal(10, firstPageRows[2].Cells[0].TextLines.Count + secondPageRows[0].Cells[0].TextLines.Count);
    }

    public static void DocxOversizedCantSplitRowUsesFreshFrameAndKeepsContents()
    {
        string[] labels = Enumerable.Range(1, 24)
            .Select(index => "Tall line " + index.ToString(CultureInfo.InvariantCulture)).ToArray();
        DocxParagraph[] paragraphs = labels.Select(label => DocxTests.CreateDocxLayoutParagraph(label, 10d, 10d)).ToArray();
        var cell = new DocxTableCell(paragraphs, null, null, null, null, [], DocxTableCellMargins.Empty);
        var row = new DocxTableRow([cell], null) { CantSplit = true, CantSplitValue = "1" };
        var table = new DocxTable(null, [90d], [row]);
        var prefix = new DocxParagraphElement(DocxTests.CreateDocxLayoutParagraph("Opening prose", 10d, 50d));
        DocxDocument document = DocxTests.CreateLayoutTestDocument([prefix, new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.True(!layout.Pages[0].Items.OfType<DocxTableRowLayout>().Any(), "A kept row starts on the fresh frame.");
        var fragments = layout.Pages.Skip(1).SelectMany(page => page.Items.OfType<DocxTableRowLayout>()).ToArray();
        TestAssert.Equal(2, fragments.Length);
        TestAssert.True(fragments.SelectMany(fragment => fragment.Cells.Single().TextLines.Select(line => line.Text))
            .SequenceEqual(labels), "All source lines survive an impossible row keep in order.");

        var headingCell = new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Repeating heading")],
            null, null, null, null, [], DocxTableCellMargins.Empty);
        var heading = new DocxTableRow([headingCell], null) { IsHeader = true };
        var withHeading = new DocxTableElement(table with { Rows = [heading, row] });
        var headedLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(DocxTests.CreateLayoutTestDocument([withHeading]), new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.Equal(2, headedLayout.Pages.Count);
        foreach (DocxLayoutPage page in headedLayout.Pages)
        {
            var pageRows = page.Items.OfType<DocxTableRowLayout>().ToArray();
            TestAssert.Equal(2, pageRows.Length);
            TestAssert.Equal("Repeating heading", pageRows[0].Cells.Single().TextLines.Single().Text);
            TestAssert.True(pageRows[1].Cells.Single().TextLines.Count > 0, "A heading shares its fresh frame with its first body fragment.");
        }
    }

    public static void DocxTableCellExactFirstBaselineFollowsOfficeRatio()
    {
        // RV06 pagination probe (edge-page-ex36/ex48, Word 16.0): Office drops the
        // first baseline of exact-spaced in-cell text to 0.8 x the exact line height
        // below the content top (ex36: 28.8; ex48: 38.4), independent of the font
        // ascent the renderer currently applies (12pt x 0.94 = 11.28). Pre-fix the
        // first baseline sits at the auto-rule inset for both heights.
        foreach ((double lineHeight, double expectedInset) in new[] { (36d, 28.8d), (48d, 38.4d) })
        {
            DocxParagraph paragraph = DocxTests.CreateDocxLayoutParagraph("Probe", 12d, lineHeight) with
            {
                Spacing = new DocxParagraphSpacing(null, null, null, null, null, null, null, "exact", null)
            };
            var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
            DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

            double baselineY = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().Cells.Single().TextLines.Single().BaselineY;
            TestAssert.True(
                Math.Abs(baselineY - (190d - expectedInset)) < 0.001d,
                $"Exact-{lineHeight}pt first baseline should sit {expectedInset}pt below the content top. baselineY={baselineY}.");
        }

        // Partial metric providers retain the characterized auto-rule inset.
        // The Office-qualified minimum placement requires the full metric quartet.
        DocxParagraph atLeast = DocxTests.CreateDocxLayoutParagraph("Probe", 12d, 48d) with
        {
            Spacing = new DocxParagraphSpacing(null, null, null, null, null, null, null, "atLeast", null)
        };
        var atLeastCell = new DocxTableCell([atLeast], null, null, null, null, [], DocxTableCellMargins.Empty);
        DocxTable atLeastTable = new(null, [90d], [new DocxTableRow([atLeastCell], null)]);
        DocxDocument atLeastDocument = DocxTests.CreateLayoutTestDocument([new DocxTableElement(atLeastTable)]);
        double atLeastBaselineY = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(atLeastDocument, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().Cells.Single().TextLines.Single().BaselineY;
        TestAssert.True(
            Math.Abs(atLeastBaselineY - (190d - 12d * 0.94d)) < 0.001d,
            $"AtLeast first baseline should keep the auto-rule inset. baselineY={atLeastBaselineY}.");
    }

    public static void DocxTableCellMixedSizeTransitionAppliesFontOffset()
    {
        // RV06 pagination probe (edge-mixedcell, Word 16.0): Office stacks cell
        // baselines with per-line font-size offsets (12->15 pitch carries +2.82),
        // while the renderer stacks pure line heights (middle baseline 2.77 high
        // at scale 1.0). Pre-fix the scaled layout matches the preserve control
        // on both pitches.
        double TransitionDelta(OoxPdfDocxMarkupGeometryMode mode, double scale)
        {
            DocxParagraph SizedLine(string text, double fontSize)
            {
                return DocxTests.CreateDocxLayoutParagraph(text, fontSize, 12d) with
                {
                    LineSpacingPoints = null
                };
            }

            double FirstPitch(IReadOnlyList<DocxParagraph> paras)
            {
                var cell = new DocxTableCell(paras, null, null, null, null, [], DocxTableCellMargins.Empty);
                DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
                DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
                DocxTextLineLayout[] lines = new DocxLayoutEngine(mode, scale)
                    .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                    .Pages.Single().Items.OfType<DocxTableRowLayout>().Single().Cells.Single().TextLines.ToArray();
                TestAssert.Equal(2, lines.Length);
                return lines[0].BaselineY - lines[1].BaselineY;
            }

            double control = FirstPitch([SizedLine("Alpha", 12d), SizedLine("Zeta", 12d)]);
            double mixed = FirstPitch([SizedLine("Alpha", 12d), SizedLine("Beta", 15d)]);
            return mixed - control;
        }

        TestAssert.True(
            Math.Abs(TransitionDelta(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout, 1d) - 2.82d) < 0.001d,
            "Cell 12->15 pitch should carry the full font-size transition at scale 1.0.");
        TestAssert.True(
            Math.Abs(TransitionDelta(OoxPdfDocxMarkupGeometryMode.WordCompatibleAllMarkup, 0.75d) - 2.82d * 0.75d) < 0.001d,
            "Cell 12->15 pitch should carry the scaled font-size transition.");
    }

    public static void DocxTableExactTallRowSplitsNineAndOneLikeOffice()
    {
        // Word 16.0 edge-page-ex48: two short lines precede the 9/1 split of the tall row.
        // The unfloored split gate previously moved the entire tall row to page two.
        AssertExactTallRowPageContents(792d);
    }

    public static void DocxTableExactRowSplitsWhenBoundaryClearsLastBaseline()
    {
        // Word 16.0 edge-page-ex48-r550: 550pt remain for a 560pt row. The boundary
        // clears the final baseline but still falls inside the row. Nine tall lines fit.
        AssertExactTallRowPageContents(806d);
    }

    private static void AssertExactTallRowPageContents(double pageHeight)
    {
        static DocxParagraph ExactLine(string text) => DocxTests.CreateDocxLayoutParagraph(text, 12d, 48d) with
        {
            SpacingAfterPoints = 8d,
            Spacing = new DocxParagraphSpacing(null, null, null, null, null, null, null, "exact", null)
        };

        string[] shortLines = ["Short 1", "Short 2"];
        string[] tallLines = Enumerable.Range(1, 10)
            .Select(index => "Exact tall line " + index.ToString(CultureInfo.InvariantCulture) + " padding words").ToArray();
        var firstCell = new DocxTableCell(shortLines.Select(ExactLine).ToArray(), null, null, null, null, [], DocxTableCellMargins.Empty);
        var secondCell = new DocxTableCell(tallLines.Select(ExactLine).ToArray(), null, null, null, null, [], DocxTableCellMargins.Empty);
        DocxTable table = new(null, [468d], [new DocxTableRow([firstCell], null), new DocxTableRow([secondCell], null)]);
        DocxDocument document = new(
            612d, pageHeight, 72d, 72d, 72d, 72d, DocxPageSettings.Empty, [], [], [],
            [new DocxTableElement(table)]);

        DocxLayout layout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None);
        TestAssert.Equal(2, layout.Pages.Count);

        static string ReadCellLines(DocxLayoutPage page) => string.Join('\n', page.Items.OfType<DocxTableRowLayout>()
            .SelectMany(row => row.Cells).SelectMany(cell => cell.TextLines).Select(line => line.Text));

        TestAssert.Equal(string.Join('\n', shortLines.Concat(tallLines.Take(9))), ReadCellLines(layout.Pages[0]));
        TestAssert.Equal(tallLines[^1], ReadCellLines(layout.Pages[1]));
    }

    public static void DocxTableLayoutStageKeepsNestedTablesOnAuthoredSideOfPageBreak()
    {
        DocxTable beforeNestedTable = DocxTests.CreateSingleCellTable("Before", 12d);
        DocxTable afterNestedTable = DocxTests.CreateSingleCellTable("After", 12d);
        var cell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxTableElement(beforeNestedTable),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxTableElement(afterNestedTable)
            ]
        };
        DocxTable table = new(null, [90d], [new DocxTableRow([cell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout[] rowFragments = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages
            .SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .ToArray();

        // RV06 cellbreak probe: run breaks flow through without fragmenting rows.
        TestAssert.Equal(1, rowFragments.Length);
        DocxTableRowLayout[] nestedRows = rowFragments[0].Cells.Single().NestedRows.ToArray();
        TestAssert.Equal(2, nestedRows.Length);
        TestAssert.Equal(0, nestedRows[0].Table.TableIndex);
        TestAssert.Equal(1, nestedRows[1].Table.TableIndex);
        TestAssert.Equal("Before", nestedRows[0].Cells.Single().TextLines.Single().Text);
        TestAssert.Equal("After", nestedRows[1].Cells.Single().TextLines.Single().Text);
    }

    public static void DocxTableLayoutStageKeepsTableCellColumnBreakInline()
    {
        // Exercise the actual cell reader; production no longer manufactures
        // a manual-column block and a second text-only paragraph interpretation.
        DocxDocument document = DocxCellColumnBreakTests.Read("plain");

        DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages
            .SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .Single()
            .Cells
            .Single();

        TestAssert.Equal(1, cellLayout.TextLines.Count);
        TestAssert.Equal("LeftRight", cellLayout.TextLines.Single().Text);
    }

    public static void DocxTableLayoutStagePartitionsNestedTablesAcrossCompetingCellPageBreaks()
    {
        DocxParagraph earlyBefore = DocxTests.CreateDocxLayoutParagraph("EarlyBefore", 8d, 12d);
        DocxParagraph earlyAfter = DocxTests.CreateDocxLayoutParagraph("EarlyAfter", 8d, 12d);
        DocxTable beforeNestedTable = DocxTests.CreateSingleCellTable("Before", 12d);
        DocxTable middleNestedTable = DocxTests.CreateSingleCellTable("Middle", 12d);
        DocxTable afterNestedTable = DocxTests.CreateSingleCellTable("After", 10d);
        var earlyCell = new DocxTableCell([earlyBefore, earlyAfter], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxParagraphElement(earlyBefore),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxParagraphElement(earlyAfter)
            ]
        };
        var nestedCell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxTableElement(beforeNestedTable),
                new DocxTableElement(middleNestedTable),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxTableElement(afterNestedTable)
            ]
        };
        DocxTable table = new(null, [60d, 90d], [new DocxTableRow([earlyCell, nestedCell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout[] rowFragments = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages
            .SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .ToArray();

        // RV06 cellbreak probe: run breaks flow through without fragmenting rows.
        TestAssert.Equal(1, rowFragments.Length);
        TestAssert.Equal("EarlyBefore| |EarlyAfter", string.Join("|", rowFragments[0].Cells[0].TextLines.Select(line => line.Text)));
        DocxTableRowLayout[] nestedRows = rowFragments[0].Cells[1].NestedRows.ToArray();
        TestAssert.Equal(3, nestedRows.Length);
        TestAssert.Equal("Before", nestedRows[0].Cells.Single().TextLines.Single().Text);
        TestAssert.Equal("Middle", nestedRows[1].Cells.Single().TextLines.Single().Text);
        TestAssert.Equal("After", nestedRows[2].Cells.Single().TextLines.Single().Text);
        TestAssert.Equal(0, nestedRows[0].Table.TableIndex);
        TestAssert.Equal(1, nestedRows[1].Table.TableIndex);
        TestAssert.Equal(2, nestedRows[2].Table.TableIndex);
    }

    public static void DocxTableLayoutStageSplitsNestedTableRowsAcrossCompetingCellPageBreak()
    {
        DocxParagraph earlyBefore = DocxTests.CreateDocxLayoutParagraph("EarlyBefore", 10d, 20d);
        DocxParagraph earlyAfter = DocxTests.CreateDocxLayoutParagraph("EarlyAfter", 10d, 10d);
        DocxTableRow[] nestedRows = Enumerable.Range(1, 6)
            .Select(index => new DocxTableRow(
                [new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("Nested" + index.ToString(CultureInfo.InvariantCulture), 10d, 10d)], null, null, null, null, [], DocxTableCellMargins.Empty)],
                10d))
            .ToArray();
        DocxTable nestedTable = new(null, [60d], nestedRows);
        var earlyCell = new DocxTableCell([earlyBefore, earlyAfter], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements =
            [
                new DocxParagraphElement(earlyBefore),
                new DocxPageBreakElement(DocxBreakSourceKind.RunBreak, "page", null),
                new DocxParagraphElement(earlyAfter)
            ]
        };
        var nestedCell = new DocxTableCell([], null, null, null, null, [], DocxTableCellMargins.Empty)
        {
            BodyElements = [new DocxTableElement(nestedTable)]
        };
        DocxTable table = new(null, [60d, 90d], [new DocxTableRow([earlyCell, nestedCell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout[] rowFragments = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages
            .SelectMany(page => page.Items.OfType<DocxTableRowLayout>())
            .ToArray();

        // RV06 cellbreak probe: run breaks flow through; nested rows split only by
        // natural overflow, never for the break. All content stays present in order.
        TestAssert.True(rowFragments.Length >= 1, "Flowing rows should still lay out across natural overflow.");
        TestAssert.Equal("EarlyBefore| |EarlyAfter", string.Join("|", rowFragments.SelectMany(fragment => fragment.Cells[0].TextLines).Select(line => line.Text)));
        string[] nestedTexts = rowFragments
            .SelectMany(fragment => fragment.Cells[1].NestedRows)
            .Select(row => row.Cells.Single().TextLines.Single().Text)
            .ToArray();
        TestAssert.Equal("Nested1|Nested2|Nested3|Nested4|Nested5|Nested6", string.Join("|", nestedTexts));
    }

    public static void DocxTableLayoutStageUsesCellMarginsForTextBox()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        var paragraph = new DocxParagraph(
            [new DocxTextRun("Inset", 11d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var margins = new DocxTableCellMargins(3d, 8d, null, 12d, "60", "160", null, "240");
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], margins);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], 30d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(arial)), "Inset".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded, CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single();

        TestAssert.Equal(cellLayout.X + 12d, cellLayout.TextLines[0].X);
        TestAssert.Equal(cellLayout.Y + cellLayout.Height - 11d * 0.94d - 3d, cellLayout.TextLines[0].BaselineY);
    }

    public static void DocxTableLayoutStageAppliesDefaultHorizontalCellMargin()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        var paragraph = new DocxParagraph(
            [new DocxTextRun("Flush", 12d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], 30d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(arial)), "Flush".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded, CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single();

        // Office A/B (w65 nil probe N): unset margins default to 0.48pt, so borderless text starts at grid + 0.48; explicit-0 restores the edge (w64).
        TestAssert.Equal(cellLayout.X + 0.48d, cellLayout.TextLines[0].X);
        TestAssert.Equal(cellLayout.Y + cellLayout.Height - 12d * 0.94d, cellLayout.TextLines[0].BaselineY);
    }

    public static void DocxTableLayoutStageStartsTextInsideVisibleCellBorder()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        var paragraph = new DocxParagraph(
            [new DocxTextRun("Bordered", 12d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var borders = new[]
        {
            new DocxTableCellBorder("left", "single", "auto", "4"),
            new DocxTableCellBorder("right", "single", "auto", "4")
        };
        var cell = new DocxTableCell([paragraph], null, null, null, null, borders, DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], 30d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(arial)), "Bordered".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded, CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single();

        // Office A/B (w63 sz4 probe): unset margins default to 0.48pt which dominates the 0.24pt border half, so text starts at grid + 0.48.
        TestAssert.Equal(cellLayout.X + 0.48d, cellLayout.TextLines[0].X);
    }

    public static void DocxTableLayoutStageDoesNotInventDefaultRowMinimumForAutoRows()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("A", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            10d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(10d, row.Height);
    }

    public static void DocxTableLayoutStageQuantizesAutoLineHeightToTwips()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("Alpha Beta", 9d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable("fixed", [30d], [new DocxTableRow([cell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTextLineLayout[] lines = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FractionalLineHeightTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single()
            .TextLines
            .ToArray();

        TestAssert.Equal(2, lines.Length);
        TestAssert.Equal(12d, Math.Round(lines[0].BaselineY - lines[1].BaselineY, 6));
    }

    public static void DocxTableLayoutStageIncludesCollapsedHorizontalBorderAdvanceForContentRows()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("A", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            10d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var borders = new[]
        {
            new DocxTableCellBorder("bottom", "single", "auto", "4")
        };
        var cell = new DocxTableCell([paragraph], null, null, null, null, borders, DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        // Table terminus (w7 doc-start probe): single-row bottom border hangs below
        // content, so height is content plus collapsed advance plus terminus width.
        TestAssert.Equal(10.96d, row.Height);
    }

    public static void DocxTableLayoutStageLetsTablePropertyExceptionRowsUseContentHeight()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("A", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            10d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var rowExceptionMargins = new DocxTableCellMargins(0d, null, 0d, null, "0", null, "0", null);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], null) with {TablePropertyExceptionCellMargins = rowExceptionMargins }]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(10d, row.Height);
    }

    public static void DocxTableLayoutStageExpandsAtLeastRowsByAuthoredTopCellMargin()
    {
        var defaultCell = new DocxTableCell([DocxTests.CreateDocxLayoutParagraph("A")], null, null, null, null, [], DocxTableCellMargins.Empty);
        var topMarginCell = new DocxTableCell(
            [DocxTests.CreateDocxLayoutParagraph("B")],
            null,
            null,
            null,
            null,
            [],
            new DocxTableCellMargins(12d, null, null, null, "240", null, null, null));
        var table = new DocxTable(null, [40d, 40d], [new DocxTableRow([defaultCell, topMarginCell], 30d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(42d, row.Height);
    }

    public static void DocxTableLayoutStageIncludesParagraphBeforeSpacingInCellHeight()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("A", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            12d,
            0d,
            1d,
            10d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(22d, row.Height);
    }

    public static void DocxTableLayoutStageConsumesEmptyCellParagraphLineBox()
    {
        DocxParagraph first = DocxTests.CreateDocxLayoutParagraph("A", 10d, 10d);
        var empty = new DocxParagraph(
            [],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            10d,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        DocxParagraph second = DocxTests.CreateDocxLayoutParagraph("B", 10d, 10d);
        var cell = new DocxTableCell([first, empty, second], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [80d], [new DocxTableRow([cell], null)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.Equal(30d, row.Height);
        TestAssert.Equal(2, row.Cells[0].TextLines.Count);
        TestAssert.Equal(20d, Math.Round(row.Cells[0].TextLines[0].BaselineY - row.Cells[0].TextLines[1].BaselineY, 3));
    }

    public static void DocxTableLayoutStageAppliesCellVerticalAlignment()
    {

        var paragraph = new DocxParagraph(
            [new DocxTextRun("V", 11d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var topCell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var centerCell = new DocxTableCell([paragraph], null, null, null, "center", [], DocxTableCellMargins.Empty);
        var bottomCell = new DocxTableCell([paragraph], null, null, null, "bottom", [], DocxTableCellMargins.Empty);
        var table = new DocxTable(null, [40d, 40d, 40d], [new DocxTableRow([topCell, centerCell, bottomCell], 60d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(TestFontBuilder.LoadTestFont(), "V".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded, CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        double topBaseline = row.Cells[0].TextLines[0].BaselineY;
        double centerBaseline = row.Cells[1].TextLines[0].BaselineY;
        double bottomBaseline = row.Cells[2].TextLines[0].BaselineY;
        TestAssert.True(centerBaseline < topBaseline, "Center-aligned cell text should move downward from the top baseline.");
        TestAssert.True(bottomBaseline < centerBaseline, "Bottom-aligned cell text should move below centered cell text.");
    }

    public static void DocxTableVerticalAlignmentOwnsTheFullPaddedCellSpace()
    {
        DocxParagraph paragraph = DocxTests.CreateDocxLayoutParagraph("Cell", 10d, 12d);
        var top = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var center = top with { VerticalAlignmentValue = "center" };
        var bottom = top with { VerticalAlignmentValue = "bottom" };
        var table = new DocxTable(null, [40d, 40d, 40d], [new DocxTableRow([top, center, bottom], 60d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
        double topBaseline = row.Cells[0].TextLines.Single().BaselineY;
        double extra = row.Cells[0].Height - row.Cells[0].TextLines.Single().LineHeight!.Value;
        TestAssert.True(Math.Abs(row.Cells[1].TextLines.Single().BaselineY - (topBaseline - extra / 2d)) < 0.001d,
            "Center alignment should consume half of the unused padded cell space.");
        TestAssert.True(Math.Abs(row.Cells[2].TextLines.Single().BaselineY - (topBaseline - extra)) < 0.001d,
            "Bottom alignment should consume all unused padded cell space, without another baseline-inset deduction.");
    }

    public static void DocxTableVerticalAlignmentKeepsMinimumLeadingHeadroom()
    {
        DocxParagraph paragraph = DocxTests.CreateDocxLayoutParagraph("Cell", 10d, 24d) with
        {
            Spacing = DocxParagraphSpacing.Empty with { LineRuleValue = "atLeast" }
        };
        var top = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var bottom = top with { VerticalAlignmentValue = "bottom" };
        var table = new DocxTable(null, [40d, 40d], [new DocxTableRow([top, bottom], 60d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages.Single().Items.OfType<DocxTableRowLayout>().Single();
        double fullUnusedSpace = row.Cells[0].Height - row.Cells[0].TextLines.Single().LineHeight!.Value;
        double shift = row.Cells[0].TextLines.Single().BaselineY - row.Cells[1].TextLines.Single().BaselineY;
        TestAssert.True(shift > 0d && shift < fullUnusedSpace - 0.001d,
            "Declared minimum leading must retain its reserved baseline headroom during alignment.");
    }

    public static void DocxTableLayoutStageExpandsRowsToCellContent()
    {
        string arial = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Fonts", "arial.ttf");
        if (!File.Exists(arial))
        {
            TestAssert.Skip("Environmental precondition not met: (!File.Exists(arial))");
        }

        var paragraph = new DocxParagraph(
            [new DocxTextRun("First Second", 11d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        var table = new DocxTable("fixed", [34d], [new DocxTableRow([cell], 10d)]);
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);
        PdfEmbeddedFont embedded = PdfEmbeddedFont.Create(OpenTypeFont.Load(File.ReadAllBytes(arial)), "First Second".EnumerateRunes().Select(rune => rune.Value), CancellationToken.None);

        DocxTableRowLayout row = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, embedded, CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single();

        TestAssert.True(row.Height > 10d, "DOCX table rows should expand beyond a too-small declared height when cell text wraps.");
        TestAssert.True(row.Cells[0].TextLines.Count >= 2, "Expected the narrow cell to wrap content into multiple layout-owned text lines.");
    }

    public static void DocxTableLayoutStageHonorsCellNoWrap()
    {
        const string text = "First Second Third";
        var paragraph = new DocxParagraph(
            [new DocxTextRun(text, 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty) with {NoWrap = true };
        var table = new DocxTable(
            null,
            [34d],
            [new DocxTableRow([cell], 10d)]) with {PreferredWidthPoints = 34d };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single();

        DocxTextLineLayout line = cellLayout.TextLines.Single();
        TestAssert.Equal(text, line.Text);
        TestAssert.True(line.Width > cellLayout.Width + 0.001d, "No-wrap cell text should remain on one overwide line instead of splitting to fit the cell frame.");
    }

    public static void DocxTableLayoutStageFitsCellTextToWidth()
    {
        const string text = "First Second Third";
        const double leftIndent = 5d, firstLineIndent = 4d, rightIndent = 3d;
        foreach ((double columnWidth, bool expand) in new[] { (34d, false), (468d, true) })
        foreach (var alignment in new[] { DocxTextAlignment.Left, DocxTextAlignment.Center, DocxTextAlignment.Right })
        {
            var paragraph = DocxTests.CreateDocxLayoutParagraph(text, 10d) with
            {
                Alignment = alignment,
                Indent = DocxParagraphIndent.Empty with
                    { LeftPoints = leftIndent, FirstLinePoints = firstLineIndent, RightPoints = rightIndent }
            };
            var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty) with { FitText = true };
            var table = new DocxTable("fixed", [columnWidth], [new DocxTableRow([cell], 10d)])
                { PreferredWidthPoints = columnWidth };
            DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

            DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
                .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
                .Pages[0].Items.OfType<DocxTableRowLayout>().Single().Cells.Single();

            DocxTextLineLayout line = cellLayout.TextLines.Single();
            DocxTextSegmentLayout segment = line.Segments.Single();
            double left = cellLayout.X + cellLayout.ContentPaddingLeft + leftIndent + firstLineIndent;
            double right = cellLayout.X + cellLayout.Width - cellLayout.ContentPaddingRight - rightIndent;
            TestAssert.Equal(text, line.Text);
            TestAssert.Equal(text, segment.Text);
            TestAssert.True(Math.Abs(line.X - left) < 0.001d && Math.Abs(segment.X - left) < 0.001d,
                $"{alignment}: fitted text should start at its inset origin.");
            TestAssert.True(Math.Abs(line.X + line.Width - right) < 0.001d &&
                Math.Abs(segment.X + segment.Width - right) < 0.001d,
                $"{alignment}: the fitted line and its text must end at the right inset.");
            TestAssert.Equal(10d, line.FontSize);
            TestAssert.True(expand ? segment.PdfCharacterSpacing > 0d : segment.PdfCharacterSpacing < 0d,
                $"{alignment}: fit-text adjusts inter-character spacing.");
            TestAssert.Equal(DocxTextStateCharacterSpacingSource.AdvanceTarget, segment.PdfCharacterSpacingSource);
            TestAssert.True(!segment.CompensatePdfCharacterSpacing, "Fit-text advance targets should add a text-state spacing delta instead of compensating it away.");
        }
    }

    public static void DocxTableLayoutStageSplitsOverwideCellTokensAtSafeCharacterBoundaries()
    {
        var paragraph = new DocxParagraph(
            [new DocxTextRun("ABCDEFGHIJ", 10d, null, false, false, false, null, null)],
            [],
            null,
            DocxTextAlignment.Left,
            null,
            0d,
            0d,
            1d,
            null,
            DocxParagraphSpacing.Empty,
            DocxParagraphKeepRules.Empty,
            null);
        var cell = new DocxTableCell([paragraph], null, null, null, null, [], DocxTableCellMargins.Empty);
        // Fix the cell frame: autofit may grow to the word minimum.
        var table = new DocxTable(
            "fixed",
            [16d],
            [new DocxTableRow([cell], 10d)]) with {PreferredWidthPoints = 16d };
        DocxDocument document = DocxTests.CreateLayoutTestDocument([new DocxTableElement(table)]);

        DocxTableCellLayout cellLayout = new DocxLayoutEngine(OoxPdfDocxMarkupGeometryMode.PreserveDocumentLayout)
            .Create(document, new DocxTests.FamilyWidthTextMeasurer(), CancellationToken.None)
            .Pages[0]
            .Items
            .OfType<DocxTableRowLayout>()
            .Single()
            .Cells
            .Single();

        TestAssert.True(cellLayout.TextLines.Count >= 3, "Expected an overwide table-cell token to split into fitting line fragments.");
        TestAssert.Equal("ABC", cellLayout.TextLines[0].Text);
        TestAssert.Equal("DEF", cellLayout.TextLines[1].Text);
        TestAssert.Equal("GHI", cellLayout.TextLines[2].Text);
        TestAssert.True(cellLayout.TextLines[0].EndsWithIntraTokenBreak, "The layout model should preserve that this line ended inside an overwide token.");
        TestAssert.True(cellLayout.TextLines[1].EndsWithIntraTokenBreak, "Subsequent split fragments should keep their intra-token break reason.");
        TestAssert.True(cellLayout.TextLines[2].EndsWithIntraTokenBreak, "Every non-final split fragment should keep its intra-token break reason.");
        TestAssert.True(!cellLayout.TextLines.Last().EndsWithIntraTokenBreak, "The final token fragment should not be marked as a line-end intra-token break.");
        TestAssert.True(cellLayout.TextLines.All(line => line.Width <= cellLayout.Width + 0.001d), "Split token fragments should stay inside the cell frame.");
    }
}
